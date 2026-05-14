"""OP 성적서 → SPC 성적서 변환 엔진.

- 모델별 메타(mapping_meta.yaml)에서 양식 layout 정보만 받아 cell 좌표를 자동 계산.
- 단일 파일 변환(convert) + 폴더 일괄 변환(batch_convert) 모두 지원.
- 파일명 패턴 `SPSCE<model_code>.<sub>(<lot>).xlsx` 에서 모델 코드 자동 추출.
"""
from __future__ import annotations
import re
import shutil
import time
from pathlib import Path
from typing import Optional

import openpyxl
import yaml
from openpyxl.styles import PatternFill
from openpyxl.utils import column_index_from_string, get_column_letter

ROOT = Path(__file__).parent
META_PATH = ROOT / "mapping_meta.yaml"
DATA_DIR = ROOT / "sample_data"
OP_DIR = DATA_DIR / "OP_archive"
SPC_TEMPLATE_DIR = DATA_DIR / "SPC_templates"
SPC_OUTPUT_DIR = DATA_DIR / "SPC_output"

HIGHLIGHT_FILL = PatternFill("solid", fgColor="FFF2CC")  # 자동 채워진 셀

OP_FILENAME_RE = re.compile(r"^SPSCE([0-9A-Z]+)(?:\.[\w]+)?\((.+)\)\.xlsx$")


# ---------- meta ----------

def load_meta() -> dict:
    with open(META_PATH, encoding="utf-8") as f:
        return yaml.safe_load(f)


def list_models() -> list[str]:
    return list(load_meta()["models"].keys())


def get_model_meta(model: str) -> dict:
    return load_meta()["models"][model]


def compute_cells(meta: dict) -> list[dict]:
    """meta에서 T-Code별 SPC cell + OP 시작 행 자동 계산."""
    n_t = meta["n_tcodes"]
    n_p = meta["n_points"]
    header_row = meta["spc_header_row"]
    first_col = column_index_from_string(meta["spc_first_data_col"])

    result = []
    for t in range(n_t):
        top_row = header_row + 1 + t * 2  # Top/Bottom 교대
        bot_row = top_row + 1
        top_cells = [f"{get_column_letter(first_col + p)}{top_row}" for p in range(n_p)]
        bot_cells = [f"{get_column_letter(first_col + p)}{bot_row}" for p in range(n_p)]
        op_start_row = 2 + t * n_p
        result.append({
            "id": f"T-{t+1:03d}",
            "spc_top_cells": top_cells,
            "spc_bot_cells": bot_cells,
            "op_start_row": op_start_row,
        })
    return result


def parse_filename(filename: str) -> Optional[dict]:
    """SPSCE<model_code>.<sub>(<lot>).xlsx → {model_code, lot}."""
    m = OP_FILENAME_RE.match(filename)
    if not m:
        return None
    return {"model_code": m.group(1), "lot": m.group(2)}


# ---------- preview ----------

def preview_mapping(model: str) -> list[dict]:
    """매핑 미리보기 표용."""
    meta = get_model_meta(model)
    rows = []
    for tc in compute_cells(meta):
        rows.append({
            "T-Code": tc["id"],
            "OP 측정 시작행": tc["op_start_row"],
            "OP 사용 행수": meta["n_points"],
            "SPC Top 셀": ", ".join(tc["spc_top_cells"]),
            "SPC Bottom 셀": ", ".join(tc["spc_bot_cells"]),
        })
    return rows


def load_op_rows(op_excel_path: Path, model: str) -> list[dict]:
    """OP 엑셀을 화면 표시용 행 리스트로."""
    meta = get_model_meta(model)
    top_idx = column_index_from_string(meta["op_top_col"])
    bot_idx = column_index_from_string(meta["op_bot_col"])

    row_to_tag: dict[int, tuple[str, int]] = {}
    for tc in compute_cells(meta):
        for i in range(meta["n_points"]):
            row_to_tag[tc["op_start_row"] + i] = (tc["id"], i + 1)

    wb = openpyxl.load_workbook(op_excel_path, data_only=False)
    ws = wb.active
    rows: list[dict] = []
    for r in range(2, ws.max_row + 1):
        tcode, point = row_to_tag.get(r, ("-", 0))
        rows.append({
            "T-Code": tcode,
            "Point": f"P{point}" if point else "-",
            "Idx": ws.cell(r, 1).value,
            "Top size": ws.cell(r, top_idx).value,
            "Bottom size": ws.cell(r, bot_idx).value,
        })
    wb.close()
    return rows


def load_spc_rows(spc_excel_path: Path, model: str) -> list[dict]:
    """변환된 SPC 엑셀을 화면 표시용 행 리스트로."""
    meta = get_model_meta(model)
    wb = openpyxl.load_workbook(spc_excel_path, data_only=False)
    ws = wb[meta["spc_sheet"]]
    rows: list[dict] = []
    n_p = meta["n_points"]
    for tc in compute_cells(meta):
        for label, cells in (("Top", tc["spc_top_cells"]),
                             ("Bottom", tc["spc_bot_cells"])):
            row = {"T-Code": tc["id"], "구분": label}
            for i in range(n_p):
                row[f"P{i + 1}"] = ws[cells[i]].value
            rows.append(row)
    wb.close()
    return rows


# ---------- core convert ----------

def convert(op_excel_path: Path, model: str,
            output_path: Optional[Path] = None) -> tuple[Path, dict]:
    """OP 1개 + 모델 → SPC 1개 생성."""
    meta = get_model_meta(model)
    template = SPC_TEMPLATE_DIR / meta["customer_folder"] / meta["spc_template"]
    if not template.exists():
        raise FileNotFoundError(f"SPC 템플릿 없음: {template}")

    if output_path is None:
        ts = time.strftime("%Y%m%d_%H%M%S")
        output_path = SPC_OUTPUT_DIR / meta["customer_folder"] / f"SPC_{model}_{ts}.xlsx"
    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy(template, output_path)

    op_top_col = meta["op_top_col"]
    op_bot_col = meta["op_bot_col"]

    op_wb = openpyxl.load_workbook(op_excel_path, data_only=False)
    op_ws = op_wb.active
    spc_wb = openpyxl.load_workbook(output_path)
    spc_ws = spc_wb[meta["spc_sheet"]]

    filled = 0
    cells_info = compute_cells(meta)
    for tc in cells_info:
        for i in range(meta["n_points"]):
            op_row = tc["op_start_row"] + i
            top_val = op_ws[f"{op_top_col}{op_row}"].value
            bot_val = op_ws[f"{op_bot_col}{op_row}"].value
            if top_val is not None:
                spc_ws[tc["spc_top_cells"][i]] = top_val
                spc_ws[tc["spc_top_cells"][i]].fill = HIGHLIGHT_FILL
                filled += 1
            if bot_val is not None:
                spc_ws[tc["spc_bot_cells"][i]] = bot_val
                spc_ws[tc["spc_bot_cells"][i]].fill = HIGHLIGHT_FILL
                filled += 1

    spc_wb.save(output_path)
    op_wb.close()
    spc_wb.close()

    return output_path, {
        "model": model,
        "tcodes": len(cells_info),
        "filled_cells": filled,
        "output": str(output_path),
    }


# ---------- batch convert ----------

def batch_convert(op_folder: Path,
                  out_root: Optional[Path] = None,
                  month: Optional[str] = None) -> dict:
    """폴더 안의 모든 OP 엑셀을 → 고객사별 SPC 폴더로 일괄 변환.

    month: '2026-03' 등 월 prefix. 지정 시 해당 월 폴더 안만 변환.
    """
    if out_root is None:
        out_root = SPC_OUTPUT_DIR
    # 깨끗이 시작 — 단 setup_initial_state가 만든 고객사 폴더 골격은 유지
    out_root.mkdir(parents=True, exist_ok=True)
    for cust in out_root.iterdir():
        if cust.is_dir():
            for f in cust.iterdir():
                if f.is_file():
                    f.unlink()

    meta_all = load_meta()["models"]
    results = []
    start_total = time.time()

    scan_root = op_folder / month if month else op_folder
    if not scan_root.exists():
        return {"results": [], "total_ms": 0, "n_ok": 0, "n_failed": 0,
                "out_root": str(out_root), "month": month}

    for op_file in sorted(scan_root.rglob("*.xlsx")):
        rel = op_file.relative_to(op_folder)
        info = parse_filename(op_file.name)
        if not info:
            results.append({"file": str(rel), "status": "skipped (파일명 패턴 불일치)"})
            continue
        model = info["model_code"]
        if model not in meta_all:
            results.append({"file": str(rel), "model": model,
                            "status": "unmapped (메타 없음)"})
            continue

        meta = meta_all[model]
        out_dir = out_root / meta["customer_folder"]
        out_path = out_dir / f"SPC_{model}_{info['lot']}.xlsx"

        t0 = time.time()
        _, summary = convert(op_file, model, output_path=out_path)
        elapsed_ms = (time.time() - t0) * 1000

        results.append({
            "file": str(rel),
            "model": model,
            "customer": meta["customer"],
            "customer_folder": meta["customer_folder"],
            "out": str(out_path.relative_to(out_root)),
            "out_abs": str(out_path),
            "filled_cells": summary["filled_cells"],
            "elapsed_ms": elapsed_ms,
            "status": "ok",
        })

    return {
        "results": results,
        "total_ms": (time.time() - start_total) * 1000,
        "n_ok": sum(1 for r in results if r.get("status") == "ok"),
        "n_failed": sum(1 for r in results if r.get("status") != "ok"),
        "out_root": str(out_root),
    }


if __name__ == "__main__":
    import sys
    if len(sys.argv) > 1 and sys.argv[1] == "batch":
        result = batch_convert(OP_DIR)
        print(f"처리 완료 {result['n_ok']}/{result['n_ok']+result['n_failed']} "
              f"({result['total_ms']:.0f} ms)")
        for r in result["results"][:5]:
            print(" ", r)
    else:
        if len(sys.argv) < 3:
            print("usage: python converter.py <op.xlsx> <model>  |  python converter.py batch")
            sys.exit(1)
        out, summary = convert(Path(sys.argv[1]), sys.argv[2])
        print(summary)
