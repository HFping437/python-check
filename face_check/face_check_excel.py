# -*- coding: utf-8 -*-
"""
face_check_excel.py

功能：
1. 从 Excel / WPS 表格中按“图1”列读取 https 图片地址并下载（打卡照片）
2. 从备案照片文件夹中按“姓名”查找备案照
3. 使用 insightface 做人脸检测与比对
4. 将结果回写到表格并另存为新文件

适用前提：
- 表格中有“姓名”列
- 表格中有“图1”列（列中是https的图片地址）
- 一行对应一张打卡图片
- 备案照片文件夹中的文件名按姓名命名，如 张三.jpg / 张三.png

运行示例：
python face_check_excel.py ^
  --input "D:\\input\\考勤表.xlsx" ^
  --record-dir "D:\\input\\备案照片" ^
  --output "D:\\output\\考勤表_比对结果.xlsx" ^
  --sheet "Sheet1"

可选参数：
--threshold 0.70
--review-threshold 0.65
--header-row 1
"""

import argparse
import os
import re
import shutil
import sys
import tempfile
import zipfile
from pathlib import Path
from typing import Dict, List, Optional, Tuple
import xml.etree.ElementTree as ET
import urllib.parse
import urllib.request

try:
    import cv2
except ModuleNotFoundError as e:
    raise ModuleNotFoundError(
        "缺少依赖 cv2(opencv)。请先安装：pip install opencv-python"
    ) from e
import numpy as np
from openpyxl import load_workbook
from openpyxl.worksheet.worksheet import Worksheet
try:
    from insightface.app import FaceAnalysis
except ModuleNotFoundError as e:
    raise ModuleNotFoundError(
        "缺少依赖 insightface。请先安装：pip install insightface onnxruntime"
    ) from e


# =========================
# 配置
# =========================

SUPPORTED_IMAGE_EXTS = [".jpg", ".jpeg", ".png", ".bmp", ".webp"]

NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pkgrel": "http://schemas.openxmlformats.org/package/2006/relationships",
    "xdr": "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
    "a": "http://schemas.openxmlformats.org/drawingml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


# =========================
# 工具函数
# =========================

def log(msg: str) -> None:
    print(msg, flush=True)


def normalize_text(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def normalize_name(value) -> str:
    if value is None:
        return ""
    return str(value).strip()


def normalize_employee_id(value) -> str:
    """
    将工号标准化：
    - 去空白
    - 处理 10001.0 -> 10001
    """
    if value is None:
        return ""
    s = str(value).strip()
    if not s:
        return ""
    # 处理 Excel 数字显示为 10001.0 的情况
    if re.fullmatch(r"\d+\.0+", s):
        s = s.split(".")[0]
    return s


def safe_float_str(x: Optional[float], digits: int = 4) -> str:
    if x is None:
        return ""
    return f"{x:.{digits}f}"


def ensure_dir(path: str) -> None:
    os.makedirs(path, exist_ok=True)


def col_name_from_index(col_idx: int) -> str:
    """1-based column index -> Excel column name"""
    result = ""
    while col_idx > 0:
        col_idx, rem = divmod(col_idx - 1, 26)
        result = chr(65 + rem) + result
    return result


def resolve_zip_target(base_path: str, target: str) -> str:
    """
    将 OOXML rels 中的 Target 解析成 zip 内的标准路径
    例如：
    base_path = 'xl/worksheets/sheet1.xml'
    target = '../drawings/drawing1.xml'
    -> 'xl/drawings/drawing1.xml'
    """
    base_dir = os.path.dirname(base_path)
    combined = os.path.normpath(os.path.join(base_dir, target)).replace("\\", "/")
    return combined


def find_record_image(record_dir: str, employee_id: str) -> Optional[str]:
    """
    在备案照片目录中按工号查找图片
    支持：10001.jpg / 10001.jpeg / 10001.png ...
    """
    if not employee_id:
        return None

    for ext in SUPPORTED_IMAGE_EXTS:
        p = os.path.join(record_dir, employee_id + ext)
        if os.path.exists(p):
            return p

    # 再做一次不区分大小写扩展名的兜底扫描
    record_path = Path(record_dir)
    if not record_path.exists():
        return None

    for f in record_path.iterdir():
        if f.is_file() and f.stem == employee_id and f.suffix.lower() in SUPPORTED_IMAGE_EXTS:
            return str(f)

    return None


def find_record_image_by_name(record_dir: str, name: str) -> Optional[str]:
    if not name:
        return None

    for ext in SUPPORTED_IMAGE_EXTS:
        p = os.path.join(record_dir, name + ext)
        if os.path.exists(p):
            return p

    record_path = Path(record_dir)
    if not record_path.exists():
        return None

    for f in record_path.iterdir():
        if f.is_file() and f.stem == name and f.suffix.lower() in SUPPORTED_IMAGE_EXTS:
            return str(f)

    return None


def guess_image_ext_from_url(url: str) -> str:
    try:
        parsed = urllib.parse.urlparse(url)
        ext = Path(parsed.path).suffix.lower()
    except Exception:
        ext = ""
    if ext in SUPPORTED_IMAGE_EXTS:
        return ext
    return ".jpg"


def download_image_to_path(url: str, out_path: str, timeout_seconds: int = 20) -> None:
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": "Mozilla/5.0",
        },
    )
    with urllib.request.urlopen(req, timeout=timeout_seconds) as resp:
        data = resp.read()
    with open(out_path, "wb") as f:
        f.write(data)


# =========================
# Excel / WPS 图片提取
# =========================

class ExcelImageExtractor:
    """
    解析 xlsx/xlsm 内嵌图片，并建立 “sheet_name + row_number -> image_path” 映射
    """

    def __init__(self, workbook_path: str, temp_dir: str):
        self.workbook_path = workbook_path
        self.temp_dir = temp_dir

    def extract_images_for_sheet(self, sheet_name: str) -> Dict[int, str]:
        """
        返回:
            { row_number(Excel 1-based): exported_image_file_path }
        """
        ensure_dir(self.temp_dir)

        with zipfile.ZipFile(self.workbook_path, "r") as zf:
            workbook_xml = self._read_xml(zf, "xl/workbook.xml")
            workbook_rels_xml = self._read_xml(zf, "xl/_rels/workbook.xml.rels")

            sheet_part_path = self._get_sheet_xml_path(sheet_name, workbook_xml, workbook_rels_xml)
            if not sheet_part_path:
                raise ValueError(f"未找到工作表：{sheet_name}")

            drawing_part_path = self._get_drawing_xml_path(zf, sheet_part_path)
            if not drawing_part_path:
                log(f"[提示] 工作表 {sheet_name} 没有关联 drawing，可能没有嵌入图片。")
                return {}

            drawing_rels_path = self._get_drawing_rels_path(drawing_part_path)

            drawing_xml = self._read_xml(zf, drawing_part_path)
            drawing_rels_xml = self._read_xml(zf, drawing_rels_path)

            row_to_img = self._parse_drawing_and_export_images(
                zf=zf,
                sheet_name=sheet_name,
                drawing_xml=drawing_xml,
                drawing_part_path=drawing_part_path,
                drawing_rels_xml=drawing_rels_xml,
            )
            return row_to_img

    def _read_xml(self, zf: zipfile.ZipFile, inner_path: str) -> ET.Element:
        try:
            data = zf.read(inner_path)
        except KeyError:
            raise FileNotFoundError(f"压缩包内未找到文件：{inner_path}")
        return ET.fromstring(data)

    def _get_sheet_xml_path(
        self,
        sheet_name: str,
        workbook_xml: ET.Element,
        workbook_rels_xml: ET.Element,
    ) -> Optional[str]:
        """
        从 workbook.xml + workbook.xml.rels 找到指定 sheet_name 对应的 sheet xml 路径
        """
        sheet_rid = None
        sheets = workbook_xml.find("main:sheets", NS)
        if sheets is None:
            return None

        for s in sheets.findall("main:sheet", NS):
            if s.attrib.get("name") == sheet_name:
                sheet_rid = s.attrib.get(f"{{{NS['r']}}}id")
                break

        if not sheet_rid:
            return None

        for rel in workbook_rels_xml.findall("pkgrel:Relationship", NS):
            if rel.attrib.get("Id") == sheet_rid:
                target = rel.attrib.get("Target")
                if not target:
                    return None
                return resolve_zip_target("xl/workbook.xml", target)

        return None

    def _get_drawing_xml_path(self, zf: zipfile.ZipFile, sheet_part_path: str) -> Optional[str]:
        """
        从 sheet xml 和其 rels 中获取 drawing xml 路径
        """
        sheet_xml = self._read_xml(zf, sheet_part_path)

        drawing_node = sheet_xml.find("main:drawing", NS)
        if drawing_node is None:
            return None

        drawing_rid = drawing_node.attrib.get(f"{{{NS['r']}}}id")
        if not drawing_rid:
            return None

        sheet_rels_path = self._get_sheet_rels_path(sheet_part_path)
        sheet_rels_xml = self._read_xml(zf, sheet_rels_path)

        for rel in sheet_rels_xml.findall("pkgrel:Relationship", NS):
            if rel.attrib.get("Id") == drawing_rid:
                target = rel.attrib.get("Target")
                if not target:
                    return None
                return resolve_zip_target(sheet_part_path, target)

        return None

    def _get_sheet_rels_path(self, sheet_part_path: str) -> str:
        dirname = os.path.dirname(sheet_part_path)
        basename = os.path.basename(sheet_part_path)
        return f"{dirname}/_rels/{basename}.rels"

    def _get_drawing_rels_path(self, drawing_part_path: str) -> str:
        dirname = os.path.dirname(drawing_part_path)
        basename = os.path.basename(drawing_part_path)
        return f"{dirname}/_rels/{basename}.rels"

    def _parse_drawing_and_export_images(
        self,
        zf: zipfile.ZipFile,
        sheet_name: str,
        drawing_xml: ET.Element,
        drawing_part_path: str,
        drawing_rels_xml: ET.Element,
    ) -> Dict[int, str]:
        """
        解析 drawing xml 中的 oneCellAnchor / twoCellAnchor，导出图片
        返回：
            { excel_row_number: image_file_path }
        """
        rel_map = {}
        for rel in drawing_rels_xml.findall("pkgrel:Relationship", NS):
            rid = rel.attrib.get("Id")
            target = rel.attrib.get("Target")
            if rid and target:
                rel_map[rid] = resolve_zip_target(drawing_part_path, target)

        row_to_img: Dict[int, str] = {}

        anchors = []
        anchors.extend(drawing_xml.findall("xdr:oneCellAnchor", NS))
        anchors.extend(drawing_xml.findall("xdr:twoCellAnchor", NS))

        image_counter = 0

        for anchor in anchors:
            from_node = anchor.find("xdr:from", NS)
            pic_node = anchor.find("xdr:pic", NS)

            if from_node is None or pic_node is None:
                continue

            row_node = from_node.find("xdr:row", NS)
            col_node = from_node.find("xdr:col", NS)
            if row_node is None or col_node is None:
                continue

            try:
                # OOXML 内部是 0-based，Excel 行号是 1-based
                row_idx = int(row_node.text) + 1
                col_idx = int(col_node.text) + 1
            except Exception:
                continue

            blip = pic_node.find(".//a:blip", NS)
            if blip is None:
                continue

            embed_rid = blip.attrib.get(f"{{{NS['r']}}}embed")
            if not embed_rid:
                continue

            media_path = rel_map.get(embed_rid)
            if not media_path:
                continue

            try:
                img_bytes = zf.read(media_path)
            except KeyError:
                continue

            ext = Path(media_path).suffix or ".png"
            image_counter += 1
            out_name = f"{Path(sheet_name).stem}_row_{row_idx}_col_{col_idx}_{image_counter}{ext}"
            out_path = os.path.join(self.temp_dir, out_name)

            with open(out_path, "wb") as f:
                f.write(img_bytes)

            # 一行一张图：如果同一行有多张，优先保留第一张
            if row_idx not in row_to_img:
                row_to_img[row_idx] = out_path

        return row_to_img


# =========================
# 人脸引擎
# =========================

class FaceEngine:
    def __init__(self, det_size: Tuple[int, int] = (640, 640)):
        # CPU 推理
        self.app = FaceAnalysis(
            name="buffalo_l",
            providers=["CPUExecutionProvider"],
        )
        self.app.prepare(ctx_id=-1, det_size=det_size)

    @staticmethod
    def _read_image(image_path: str) -> np.ndarray:
        """
        用 cv2 读取图片，兼容中文路径
        """
        data = np.fromfile(image_path, dtype=np.uint8)
        img = cv2.imdecode(data, cv2.IMREAD_COLOR)
        if img is None:
            raise ValueError(f"无法读取图片：{image_path}")
        return img

    def detect_faces(self, image_path: str) -> List[dict]:
        img = self._read_image(image_path)
        faces = self.app.get(img)

        results = []
        for face in faces:
            emb = getattr(face, "normed_embedding", None)
            if emb is None:
                emb = getattr(face, "embedding", None)
                if emb is not None:
                    norm = np.linalg.norm(emb)
                    if norm > 0:
                        emb = emb / norm

            box = getattr(face, "bbox", None)
            results.append({
                "embedding": emb,
                "bbox": box,
            })

        return results

    @staticmethod
    def cosine_similarity(emb1: np.ndarray, emb2: np.ndarray) -> float:
        if emb1 is None or emb2 is None:
            return -1.0
        denom = np.linalg.norm(emb1) * np.linalg.norm(emb2)
        if denom == 0:
            return -1.0
        return float(np.dot(emb1, emb2) / denom)


# =========================
# 表格处理
# =========================

def get_headers(ws: Worksheet, header_row: int) -> Dict[str, int]:
    headers: Dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        v = ws.cell(header_row, col).value
        name = normalize_text(v)
        if name:
            headers[name] = col
    return headers


def ensure_output_columns(ws: Worksheet, header_row: int, headers: Dict[str, int]) -> Dict[str, int]:
    """
    确保存在以下列：
    - 比对结果
    - 相似度
    - 人脸数
    - 备注
    """
    required = ["比对结果", "相似度", "人脸数", "备注"]

    current_max_col = ws.max_column
    for name in required:
        if name not in headers:
            current_max_col += 1
            ws.cell(header_row, current_max_col).value = name
            headers[name] = current_max_col

    return headers


def write_result(
    ws: Worksheet,
    row_idx: int,
    headers: Dict[str, int],
    result: str,
    score: Optional[float],
    face_count: Optional[int],
    remark: str,
) -> None:
    ws.cell(row_idx, headers["比对结果"]).value = result
    ws.cell(row_idx, headers["相似度"]).value = None if score is None else round(float(score), 4)
    ws.cell(row_idx, headers["人脸数"]).value = face_count
    ws.cell(row_idx, headers["备注"]).value = remark


def evaluate_face_match(
    record_faces: List[dict],
    clock_faces: List[dict],
    threshold: float,
    review_threshold: float,
    engine: FaceEngine,
) -> Tuple[str, Optional[float], int, str]:
    """
    返回：
    (比对结果, 最大相似度, 打卡照人脸数, 备注)
    """
    # 备案照必须恰好 1 张脸
    if len(record_faces) == 0:
        return "备案照异常", None, 0, "备案照未检测到人脸"
    if len(record_faces) > 1:
        return "备案照异常", None, len(record_faces), "备案照检测到多人脸"

    clock_face_count = len(clock_faces)

    if clock_face_count == 0:
        return "无人脸", None, 0, "打卡照未检测到人脸"

    record_emb = record_faces[0]["embedding"]
    if record_emb is None:
        return "备案照异常", None, 1, "备案照人脸特征提取失败"

    scores = []
    for face in clock_faces:
        emb = face["embedding"]
        score = engine.cosine_similarity(record_emb, emb)
        scores.append(score)

    if not scores:
        return "无法识别", None, clock_face_count, "打卡照人脸特征提取失败"

    max_score = max(scores)

    if clock_face_count == 1:
        if max_score >= threshold:
            return "本人", max_score, 1, "通过"
        elif max_score >= review_threshold:
            return "本人", max_score, 1, "需复核"
        else:
            return "非本人", max_score, 1, "疑似代打卡"

    # 多人脸
    if max_score >= threshold:
        return "本人与他人合照", max_score, clock_face_count, "需复核"
    elif max_score >= review_threshold:
        return "本人与他人合照", max_score, clock_face_count, "高风险需复核"
    else:
        return "非本人", max_score, clock_face_count, "多人照片但无本人"


# =========================
# 主流程
# =========================

def process_workbook(
    input_path: str,
    record_dir: str,
    output_path: str,
    sheet_name: Optional[str],
    header_row: int,
    threshold: float,
    review_threshold: float,
) -> None:
    if not os.path.exists(input_path):
        raise FileNotFoundError(f"输入文件不存在：{input_path}")
    if not os.path.isdir(record_dir):
        raise NotADirectoryError(f"备案照片目录不存在：{record_dir}")

    input_ext = Path(input_path).suffix.lower()
    keep_vba = input_ext == ".xlsm"

    log("正在加载工作簿...")
    wb = load_workbook(input_path, keep_vba=keep_vba)

    if sheet_name:
        if sheet_name not in wb.sheetnames:
            raise ValueError(f"工作表不存在：{sheet_name}，可选：{wb.sheetnames}")
        ws = wb[sheet_name]
    else:
        ws = wb[wb.sheetnames[0]]
        sheet_name = ws.title

    log(f"使用工作表：{sheet_name}")

    headers = get_headers(ws, header_row)
    if "姓名" not in headers:
        raise ValueError("表头中未找到“姓名”列")
    if "图1" not in headers:
        raise ValueError("表头中未找到“图1”列（https 图片地址）")

    headers = ensure_output_columns(ws, header_row, headers)

    # 建临时目录，存放打卡图下载文件
    temp_root = tempfile.mkdtemp(prefix="face_check_")
    temp_img_dir = os.path.join(temp_root, "clock_images")
    ensure_dir(temp_img_dir)

    try:
        log("正在初始化人脸模型（首次可能稍慢）...")
        engine = FaceEngine()

        name_col = headers["姓名"]
        url_col = headers["图1"]

        start_row = header_row + 1
        end_row = ws.max_row

        processed = 0
        for row_idx in range(start_row, end_row + 1):
            name = normalize_name(ws.cell(row_idx, name_col).value)
            url = normalize_text(ws.cell(row_idx, url_col).value)

            if not name:
                write_result(
                    ws, row_idx, headers,
                    result="无法识别",
                    score=None,
                    face_count=None,
                    remark="姓名为空",
                )
                log(f"[第 {row_idx} 行] 姓名为空，已跳过")
                continue

            record_img = find_record_image_by_name(record_dir, name)

            if not record_img:
                write_result(
                    ws, row_idx, headers,
                    result="缺少备案照",
                    score=None,
                    face_count=None,
                    remark="备案照片不存在",
                )
                log(f"[第 {row_idx} 行][姓名 {name}] 缺少备案照")
                continue

            if not url or not re.match(r"^https?://", url, flags=re.IGNORECASE):
                write_result(
                    ws, row_idx, headers,
                    result="打卡照缺图",
                    score=None,
                    face_count=None,
                    remark="图1 不是有效的 http/https 图片地址",
                )
                log(f"[第 {row_idx} 行][姓名 {name}] 图1 无有效图片地址")
                continue

            clock_ext = guess_image_ext_from_url(url)
            clock_img = os.path.join(temp_img_dir, f"row_{row_idx}_{name}{clock_ext}")
            try:
                download_image_to_path(url, clock_img)
            except Exception as e:
                write_result(
                    ws, row_idx, headers,
                    result="打卡照缺图",
                    score=None,
                    face_count=None,
                    remark=f"下载打卡照失败: {e}",
                )
                log(f"[第 {row_idx} 行][姓名 {name}] 下载打卡照失败：{e}")
                continue

            try:
                record_faces = engine.detect_faces(record_img)
            except Exception as e:
                write_result(
                    ws, row_idx, headers,
                    result="备案照异常",
                    score=None,
                    face_count=None,
                    remark=f"备案照读取/识别失败: {e}",
                )
                log(f"[第 {row_idx} 行][姓名 {name}] 备案照异常：{e}")
                continue

            try:
                clock_faces = engine.detect_faces(clock_img)
            except Exception as e:
                write_result(
                    ws, row_idx, headers,
                    result="无法识别",
                    score=None,
                    face_count=None,
                    remark=f"打卡照读取/识别失败: {e}",
                )
                log(f"[第 {row_idx} 行][姓名 {name}] 打卡照异常：{e}")
                continue

            result, max_score, face_count, remark = evaluate_face_match(
                record_faces=record_faces,
                clock_faces=clock_faces,
                threshold=threshold,
                review_threshold=review_threshold,
                engine=engine,
            )

            write_result(
                ws, row_idx, headers,
                result=result,
                score=max_score,
                face_count=face_count,
                remark=remark,
            )

            processed += 1
            log(
                f"[第 {row_idx} 行][姓名 {name}] "
                f"结果={result} 相似度={safe_float_str(max_score)} 人脸数={face_count} 备注={remark}"
            )

        ensure_dir(os.path.dirname(output_path) or ".")
        wb.save(output_path)
        log("")
        log("处理完成")
        log(f"总处理行数：{end_row - start_row + 1}")
        log(f"成功进入识别流程的行数：{processed}")
        log(f"输出文件：{output_path}")

    finally:
        # 保留临时目录便于排查时，可改成注释掉删除
        shutil.rmtree(temp_root, ignore_errors=True)


# =========================
# 命令行入口
# =========================

def build_arg_parser():
    parser = argparse.ArgumentParser(description="WPS/Excel 打卡照 vs 备案照 人脸比对工具")
    parser.add_argument("--input", required=True, help="输入的 xlsx/xlsm 文件路径")
    parser.add_argument("--record-dir", required=True, help="备案照片文件夹路径（按姓名命名）")
    parser.add_argument("--output", required=True, help="输出文件路径")
    parser.add_argument("--sheet", default=None, help="工作表名称，不传则默认第一个")
    parser.add_argument("--header-row", type=int, default=1, help="表头所在行号，默认 1")
    parser.add_argument("--threshold", type=float, default=0.70, help="正式匹配阈值，默认 0.70")
    parser.add_argument("--review-threshold", type=float, default=0.65, help="人工复核阈值，默认 0.65")
    return parser


def main():
    parser = build_arg_parser()
    args = parser.parse_args()

    try:
        process_workbook(
            input_path=args.input,
            record_dir=args.record_dir,
            output_path=args.output,
            sheet_name=args.sheet,
            header_row=args.header_row,
            threshold=args.threshold,
            review_threshold=args.review_threshold,
        )
    except Exception as e:
        log("")
        log("程序执行失败")
        log(str(e))
        sys.exit(1)


if __name__ == "__main__":
    main()
