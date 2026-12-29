"""读取用户指定的上一阶段工作表。"""
from pathlib import Path
import pandas as pd
from openpyxl import load_workbook
from .ingest import UNIFIED_COLS
from .stage_ops import CAS_COLS, PERSON_COLS, DECISION, NOTE
from .grade import GRADE_COLS


def sheets(path):
    path = Path(path)
    if path.suffix.lower() == ".xlsx":
        book = load_workbook(path, read_only=True)
        try:
            return book.sheetnames
        finally:
            book.close()
    if path.suffix.lower() == ".xls":
        with pd.ExcelFile(path, engine="calamine") as book:
            return list(book.sheet_names)
    raise ValueError("请选择 .xls 或 .xlsx 工作簿。")


def required_columns(step):
    required = list(UNIFIED_COLS)
    if step in ("05b", "06", "07"):
        required += PERSON_COLS
    if step in ("06", "07"):
        required += CAS_COLS
    if step == "07":
        required += GRADE_COLS
    return required


def external_table(path, sheet, step):
    if not sheet:
        raise ValueError("请选择输入工作表。")
    if Path(path).suffix.lower() == ".xlsx":
        book = load_workbook(path, read_only=True)
        try:
            ws = book[sheet]
            headers = [cell.value for cell in next(ws.iter_rows(), ())]
            if None in headers or len(set(headers)) != len(headers):
                raise ValueError("所选表的表头为空或重复，请检查。")
            if any(cell.data_type in ("e", "f") for row in ws.iter_rows(min_row=2) for cell in row):
                raise ValueError("输入表含公式或错误单元格，请在 Excel 中修正并粘贴为值。")
        finally:
            book.close()
    frame = pd.read_excel(path, sheet_name=sheet, dtype=str, keep_default_na=False,
                          engine="calamine" if Path(path).suffix.lower() == ".xls" else "openpyxl")
    required = required_columns(step)
    frame.columns = [str(c).strip() for c in frame.columns]
    missing = [key for key in required if key not in frame]
    if missing:
        raise ValueError("所选工作表缺少本阶段的明细字段：" + "、".join(missing) + "。请选择上一步的完整明细或核验主表。")
    ids = frame["记录ID"].str.strip()
    if ids.eq("").any() or ids.duplicated().any():
        raise ValueError("输入表的记录 ID 有空值或重复，请修正。")
    if DECISION in frame:
        if not frame[DECISION].isin(["保留", "剔除"]).all():
            raise ValueError("输入表的审核决定有空值或无效值。")
        frame = frame.loc[frame[DECISION].eq("保留")]
    if step == "06" and any(col in frame for col in GRADE_COLS):
        raise ValueError("所选表已经含定级结果，请选择定级前的标注明细。")
    return frame.drop(columns=[DECISION, NOTE, "本步建议依据"], errors="ignore").reset_index(drop=True)
