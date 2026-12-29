"""Excel (.xlsx) 与 CSV 表格检视、无损改数、多表合并与编码安全互转引擎。"""

from __future__ import annotations

import copy
import csv
import io
import re
from datetime import date, datetime, time
from decimal import Decimal
from pathlib import Path
from typing import Any

from gsdoc.security import PathGuard, resolve_output_dir, resolve_output_path
from gsdoc.types import ActionResult, EngineMissingError, GsdocError, file_size, total_size

INVALID_SHEET_CHARS_RE = re.compile(r"[\\/*?:\[\]]")
INVALID_FILENAME_CHARS_RE = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
SAFE_INT_RE = re.compile(r"^-?(?:0|[1-9]\d{0,14})$")
SAFE_FLOAT_RE = re.compile(r"^-?(?:0|[1-9]\d{0,11})\.\d{1,10}$")


def _import_openpyxl() -> tuple[Any, Any, Any, Any]:
    try:
        import openpyxl
        from openpyxl.styles import Alignment, Font, PatternFill
        from openpyxl.utils import get_column_letter
    except ImportError as exc:
        raise EngineMissingError(
            "未安装 openpyxl，无法处理 Excel (.xlsx) 文档。请运行: uv pip install openpyxl",
            details={"package": "openpyxl", "install_hint": "uv pip install openpyxl"},
        ) from exc
    return openpyxl, get_column_letter, (Font, PatternFill, Alignment), copy


def _validate_input_file(input_path: str | Path, guard: PathGuard | None) -> tuple[Path, PathGuard]:
    active_guard = guard or PathGuard.unrestricted()
    src = active_guard.check_path(input_path, label="输入文件")
    if not src.exists() or not src.is_file():
        raise GsdocError(f"输入文件不存在: {src}", code="INPUT_NOT_FOUND")
    return src, active_guard


def _json_safe_cell(value: Any) -> Any:
    if value is None:
        return None
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    if isinstance(value, Decimal):
        return float(value)
    if isinstance(value, (int, float, bool, str)):
        return value
    return str(value)


def _csv_cell_str(value: Any) -> str:
    if value is None:
        return ""
    if isinstance(value, (datetime, date, time)):
        return value.isoformat()
    return str(value)


def _display_width(text: str) -> int:
    width = 0
    for ch in text:
        width += 2 if ord(ch) > 127 else 1
    return width


def _sanitize_sheet_name(name: str, existing: set[str] | None = None) -> str:
    cleaned = INVALID_SHEET_CHARS_RE.sub("_", (name or "Sheet").strip()).strip("'")
    if not cleaned:
        cleaned = "Sheet"
    base = cleaned[:31]
    if existing is None:
        return base

    existing_lower = {s.lower() for s in existing}
    if base.lower() not in existing_lower:
        return base

    idx = 2
    while True:
        suffix = f"_{idx}"
        candidate = f"{cleaned[: 31 - len(suffix)]}{suffix}"
        if candidate.lower() not in existing_lower:
            return candidate
        idx += 1


def _sanitize_filename_part(name: str) -> str:
    cleaned = INVALID_FILENAME_CHARS_RE.sub("_", (name or "sheet").strip())
    return cleaned or "sheet"


def _autofit_columns(ws: Any, get_column_letter: Any, *, max_width: int = 42) -> None:
    col_widths: dict[int, int] = {}
    for row in ws.iter_rows(values_only=True):
        for col_idx, val in enumerate(row, start=1):
            if val is None:
                continue
            w = _display_width(str(val).splitlines()[0][:60]) + 3
            if w > col_widths.get(col_idx, 0):
                col_widths[col_idx] = w
    for col_idx, width in col_widths.items():
        ws.column_dimensions[get_column_letter(col_idx)].width = min(max(width, 10), max_width)


def _trim_trailing_none(row: tuple[Any, ...] | list[Any]) -> list[Any]:
    items = list(row)
    while items and items[-1] is None:
        items.pop()
    return items


def _read_sheet_rows(path: Path, sheet_name: str | None = None) -> tuple[str, list[list[Any]]]:
    openpyxl, _, _, _ = _import_openpyxl()
    wb_val = openpyxl.load_workbook(str(path), data_only=True, read_only=True)
    wb_raw = openpyxl.load_workbook(str(path), data_only=False, read_only=True)
    try:
        if sheet_name:
            if sheet_name not in wb_val.sheetnames:
                raise GsdocError(
                    f"工作簿 {path.name} 中不存在工作表 '{sheet_name}'，可用工作表: {', '.join(wb_val.sheetnames)}",
                    code="SHEET_NOT_FOUND",
                )
            target_name = sheet_name
        else:
            target_name = wb_val.sheetnames[0]

        ws_val = wb_val[target_name]
        ws_raw = wb_raw[target_name]
        rows: list[list[Any]] = []
        for r_val, r_raw in zip(
            ws_val.iter_rows(values_only=True),
            ws_raw.iter_rows(values_only=True),
            strict=False,
        ):
            merged_row: list[Any] = []
            max_len = max(len(r_val), len(r_raw))
            for idx in range(max_len):
                v = r_val[idx] if idx < len(r_val) else None
                raw_v = r_raw[idx] if idx < len(r_raw) else None
                if v is None and isinstance(raw_v, str) and raw_v.startswith("="):
                    merged_row.append(raw_v)
                else:
                    merged_row.append(v)
            trimmed = _trim_trailing_none(merged_row)
            if any(cell is not None and str(cell).strip() != "" for cell in trimmed):
                rows.append(trimmed)
        return target_name, rows
    finally:
        wb_val.close()
        wb_raw.close()


def _copy_worksheet_contents(src_ws: Any, dst_ws: Any, copy_mod: Any) -> None:
    for row in src_ws.iter_rows():
        for cell in row:
            dst_cell = dst_ws.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                if cell.font:
                    dst_cell.font = copy_mod.copy(cell.font)
                if cell.fill:
                    dst_cell.fill = copy_mod.copy(cell.fill)
                if cell.border:
                    dst_cell.border = copy_mod.copy(cell.border)
                if cell.alignment:
                    dst_cell.alignment = copy_mod.copy(cell.alignment)
                dst_cell.number_format = cell.number_format

    for col_letter, dim in src_ws.column_dimensions.items():
        if dim.width is not None:
            dst_ws.column_dimensions[col_letter].width = dim.width

    for row_idx, dim in src_ws.row_dimensions.items():
        if dim.height is not None:
            dst_ws.row_dimensions[row_idx].height = dim.height

    for merged_range in src_ws.merged_cells.ranges:
        dst_ws.merge_cells(str(merged_range))


def xlsx_inspect(
    input_path: str | Path,
    *,
    sheet: str | None = None,
    max_rows: int = 30,
    guard: PathGuard | None = None,
) -> ActionResult:
    """检视 Excel (.xlsx) 工作表名称、行列维度、前 N 行预览与公式单元格统计。"""
    openpyxl, _, _, _ = _import_openpyxl()
    src, _ = _validate_input_file(input_path, guard)

    wb_raw = openpyxl.load_workbook(str(src), data_only=False, read_only=True)
    wb_val = openpyxl.load_workbook(str(src), data_only=True, read_only=True)
    try:
        all_sheets = list(wb_raw.sheetnames)
        if sheet is not None:
            if sheet not in all_sheets:
                raise GsdocError(
                    f"工作表不存在: {sheet}。可用工作表: {', '.join(all_sheets)}",
                    code="SHEET_NOT_FOUND",
                )
            target_sheets = [sheet]
        else:
            target_sheets = all_sheets

        sheets_info: list[dict[str, Any]] = []
        total_formulas = 0

        for name in target_sheets:
            ws_raw = wb_raw[name]
            ws_val = wb_val[name]
            formula_count = 0
            preview_rows: list[list[Any]] = []
            headers: list[Any] = []
            non_empty_rows = 0
            max_row_seen = 0
            max_col_seen = 0

            val_iter = ws_val.iter_rows(values_only=True)
            for row_idx, raw_row in enumerate(ws_raw.iter_rows(values_only=True), start=1):
                val_row = next(val_iter, ())
                row_has_data = False
                for col_idx, raw_cell in enumerate(raw_row, start=1):
                    if isinstance(raw_cell, str) and raw_cell.startswith("="):
                        formula_count += 1
                    if raw_cell is not None:
                        row_has_data = True
                        if col_idx > max_col_seen:
                            max_col_seen = col_idx
                if row_has_data:
                    non_empty_rows += 1
                    max_row_seen = row_idx
                if len(preview_rows) < max_rows:
                    row_preview: list[Any] = []
                    width = max(len(raw_row), len(val_row))
                    for idx in range(width):
                        v = val_row[idx] if idx < len(val_row) else None
                        rv = raw_row[idx] if idx < len(raw_row) else None
                        chosen = rv if (v is None and isinstance(rv, str) and rv.startswith("=")) else v
                        row_preview.append(_json_safe_cell(chosen))
                    trimmed = _trim_trailing_none(row_preview)
                    if trimmed or row_has_data:
                        preview_rows.append(trimmed)
                        if not headers and trimmed:
                            headers = trimmed

            max_r = max(ws_raw.max_row or 0, max_row_seen)
            max_c = max(ws_raw.max_column or 0, max_col_seen)
            total_formulas += formula_count
            sheets_info.append(
                {
                    "name": name,
                    "max_row": max_r,
                    "max_column": max_c,
                    "dimensions": f"{max_r}x{max_c}",
                    "non_empty_rows": non_empty_rows,
                    "formula_count": formula_count,
                    "headers": headers,
                    "preview_rows": preview_rows,
                }
            )
    finally:
        wb_raw.close()
        wb_val.close()

    summary = (
        f"Excel 检视完成：共 {len(all_sheets)} 个工作表（已检视 {len(sheets_info)} 个），"
        f"包含 {total_formulas} 个公式单元格"
    )
    return ActionResult(
        ok=True,
        action="xlsx_inspect",
        inputs=[str(src)],
        input_bytes=file_size(src),
        summary=summary,
        details={
            "sheet_names": all_sheets,
            "sheet_count": len(all_sheets),
            "total_formula_count": total_formulas,
            "sheets": sheets_info,
        },
    )


def xlsx_update_cells(
    input_path: str | Path,
    updates: list[dict[str, Any]],
    output_path: str | Path | None = None,
    *,
    append_rows: list[dict[str, Any]] | None = None,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """无损修改 Excel 单元格数值或追加行（data_only=False 完整保留原公式与样式）。"""
    openpyxl, _, _, _ = _import_openpyxl()
    src, active_guard = _validate_input_file(input_path, guard)
    out = resolve_output_path(
        src,
        output_path,
        suffix="_updated",
        ext=".xlsx",
        force=force,
        guard=active_guard,
    )

    wb = openpyxl.load_workbook(str(src), data_only=False)
    updated_count = 0
    appended_count = 0
    touched_sheets: list[str] = []

    def _get_sheet(name: str | None, *, create_if_missing: bool = False) -> Any:
        target = name or wb.active.title
        if target not in wb.sheetnames:
            if create_if_missing:
                ws_new = wb.create_sheet(title=_sanitize_sheet_name(target, set(wb.sheetnames)))
                if ws_new.title not in touched_sheets:
                    touched_sheets.append(ws_new.title)
                return ws_new
            raise GsdocError(
                f"工作表不存在: {target}。可用工作表: {', '.join(wb.sheetnames)}",
                code="SHEET_NOT_FOUND",
            )
        if target not in touched_sheets:
            touched_sheets.append(target)
        return wb[target]

    try:
        for item in updates or []:
            if not isinstance(item, dict):
                raise GsdocError(f"更新项格式错误，需要字典: {item!r}", code="INVALID_UPDATE")
            sheet_name = item.get("sheet")
            create_missing = bool(item.get("create_sheet", False))

            if "rows" in item or "append_rows" in item:
                ws = _get_sheet(sheet_name, create_if_missing=create_missing)
                rows_to_add = item.get("rows") or item.get("append_rows") or []
                for row in rows_to_add:
                    ws.append(list(row))
                    appended_count += 1
                continue

            cell_ref = item.get("cell")
            if not cell_ref:
                raise GsdocError(f"更新项缺少 cell 字段: {item!r}", code="INVALID_UPDATE")
            ws = _get_sheet(sheet_name, create_if_missing=create_missing)
            ws[str(cell_ref).strip().upper()].value = item.get("value")
            updated_count += 1

        for block in append_rows or []:
            if not isinstance(block, dict):
                raise GsdocError(f"append_rows 项格式错误: {block!r}", code="INVALID_UPDATE")
            ws = _get_sheet(block.get("sheet"), create_if_missing=bool(block.get("create_sheet", False)))
            for row in block.get("rows") or []:
                ws.append(list(row))
                appended_count += 1

        wb.save(str(out))
    finally:
        wb.close()

    summary = (
        f"Excel 更新完成：修改 {updated_count} 个单元格，追加 {appended_count} 行"
        f"（涉及工作表: {', '.join(touched_sheets) or '无'}，原有公式与样式已保留）"
    )
    return ActionResult(
        ok=True,
        action="xlsx_update_cells",
        inputs=[str(src)],
        outputs=[str(out)],
        input_bytes=file_size(src),
        output_bytes=file_size(out),
        summary=summary,
        details={
            "updated_cells": updated_count,
            "appended_rows": appended_count,
            "touched_sheets": touched_sheets,
        },
    )


def xlsx_append_rows(
    input_path: str | Path,
    rows: list[list[Any]],
    output_path: str | Path | None = None,
    *,
    sheet: str | None = None,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """向指定工作表末尾无损追加多行数据（保留已有公式与单元格样式）。"""
    result = xlsx_update_cells(
        input_path,
        updates=[],
        output_path=output_path,
        append_rows=[{"sheet": sheet, "rows": rows}],
        force=force,
        guard=guard,
    )
    result.action = "xlsx_append_rows"
    return result


def xlsx_merge(
    input_paths: list[str | Path],
    output_path: str | Path | None = None,
    *,
    mode: str = "append_rows",
    sheet_name: str | None = None,
    add_source_column: bool | None = None,
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """合并多个 Excel 工作簿：支持按表头对齐纵向追加（append_rows）或分工作表汇总（separate_sheets）。"""
    openpyxl, get_column_letter, (Font, PatternFill, Alignment), copy_mod = _import_openpyxl()
    if not input_paths:
        raise GsdocError("合并列表不能为空，请至少提供 1 个 Excel 文件。", code="EMPTY_INPUTS")
    if mode not in ("append_rows", "separate_sheets"):
        raise GsdocError(
            f"不支持的合并模式: {mode}，可选: append_rows, separate_sheets",
            code="INVALID_MODE",
        )

    active_guard = guard or PathGuard.unrestricted()
    srcs = active_guard.check_paths(input_paths, label="输入文件")
    for src in srcs:
        if not src.exists() or not src.is_file():
            raise GsdocError(f"输入文件不存在: {src}", code="INPUT_NOT_FOUND")

    out = resolve_output_path(
        srcs[0],
        output_path,
        suffix="_merged",
        ext=".xlsx",
        force=force,
        guard=active_guard,
    )

    out_wb = openpyxl.Workbook()
    warnings: list[str] = []

    try:
        if mode == "append_rows":
            per_file_tables: list[tuple[Path, list[str], list[list[Any]]]] = []
            unified_headers: list[str] = []
            seen_headers: set[str] = set()
            header_signatures: set[tuple[str, ...]] = set()

            for src in srcs:
                _, rows = _read_sheet_rows(src, sheet_name=sheet_name)
                if not rows:
                    warnings.append(f"文件 {src.name} 目标工作表为空，已跳过")
                    continue
                raw_header = rows[0]
                file_headers: list[str] = []
                local_seen: dict[str, int] = {}
                for col_idx, cell in enumerate(raw_header, start=1):
                    h = str(cell).strip() if cell is not None and str(cell).strip() else f"Column_{col_idx}"
                    if h in local_seen:
                        local_seen[h] += 1
                        h = f"{h}_{local_seen[h]}"
                    else:
                        local_seen[h] = 1
                    file_headers.append(h)

                header_signatures.add(tuple(file_headers))
                for h in file_headers:
                    if h not in seen_headers:
                        seen_headers.add(h)
                        unified_headers.append(h)
                per_file_tables.append((src, file_headers, rows[1:]))

            headers_differ = len(header_signatures) > 1
            include_source = (
                add_source_column if add_source_column is not None else headers_differ
            )
            final_headers = list(unified_headers)
            if include_source and "_source_file" not in seen_headers:
                final_headers.append("_source_file")

            ws = out_wb.active
            ws.title = _sanitize_sheet_name(sheet_name or "Merged")
            if final_headers:
                ws.append(final_headers)
                header_fill = PatternFill(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid")
                header_font = Font(name="微软雅黑", bold=True)
                for col_idx in range(1, len(final_headers) + 1):
                    c = ws.cell(row=1, column=col_idx)
                    c.font = header_font
                    c.fill = header_fill
                    c.alignment = Alignment(horizontal="center", vertical="center")

            total_data_rows = 0
            for src, file_headers, data_rows in per_file_tables:
                col_index_map = {h: idx for idx, h in enumerate(file_headers)}
                for data_row in data_rows:
                    aligned: list[Any] = []
                    for h in unified_headers:
                        src_idx = col_index_map.get(h)
                        val = data_row[src_idx] if (src_idx is not None and src_idx < len(data_row)) else None
                        aligned.append(val)
                    if include_source and "_source_file" not in seen_headers:
                        aligned.append(src.name)
                    ws.append(aligned)
                    total_data_rows += 1

            _autofit_columns(ws, get_column_letter)
            out_wb.save(str(out))

            summary = (
                f"Excel 纵向合并完成：合并 {len(srcs)} 个文件，共 {total_data_rows} 行数据，"
                f"{len(final_headers)} 列"
            )
            details: dict[str, Any] = {
                "mode": mode,
                "files_merged": len(srcs),
                "sheet_name": ws.title,
                "headers": final_headers,
                "headers_differ": headers_differ,
                "included_source_column": include_source,
                "total_data_rows": total_data_rows,
            }
        else:
            # separate_sheets
            default_ws = out_wb.active
            used_names: set[str] = set()
            copied_sheets: list[dict[str, str]] = []

            for src in srcs:
                src_wb = openpyxl.load_workbook(str(src), data_only=False)
                try:
                    target_names = [sheet_name] if (sheet_name and sheet_name in src_wb.sheetnames) else list(src_wb.sheetnames)
                    if sheet_name and sheet_name not in src_wb.sheetnames:
                        warnings.append(f"文件 {src.name} 中不含工作表 '{sheet_name}'，已跳过")
                        continue
                    for sname in target_names:
                        raw_title = f"{src.stem}_{sname}" if len(srcs) > 1 and len(target_names) == 1 else sname
                        if raw_title.lower() in {u.lower() for u in used_names}:
                            raw_title = f"{src.stem}_{sname}"
                        safe_title = _sanitize_sheet_name(raw_title, used_names)
                        used_names.add(safe_title)
                        dst_ws = out_wb.create_sheet(title=safe_title)
                        _copy_worksheet_contents(src_wb[sname], dst_ws, copy_mod)
                        copied_sheets.append({"source_file": src.name, "source_sheet": sname, "target_sheet": safe_title})
                finally:
                    src_wb.close()

            if copied_sheets and default_ws in out_wb.worksheets:
                out_wb.remove(default_ws)

            out_wb.save(str(out))
            summary = f"Excel 分表汇总完成：合并 {len(srcs)} 个文件，生成 {len(copied_sheets)} 个工作表"
            details = {
                "mode": mode,
                "files_merged": len(srcs),
                "sheet_names": list(out_wb.sheetnames),
                "copied_sheets": copied_sheets,
            }
    finally:
        out_wb.close()

    return ActionResult(
        ok=True,
        action="xlsx_merge",
        inputs=[str(p) for p in srcs],
        outputs=[str(out)],
        input_bytes=total_size(srcs),
        output_bytes=file_size(out),
        summary=summary,
        details=details,
        warnings=warnings,
    )


def xlsx_to_csv(
    input_path: str | Path,
    output_dir: str | Path | None = None,
    *,
    sheet: str | None = None,
    encoding: str = "utf-8-sig",
    guard: PathGuard | None = None,
) -> ActionResult:
    """将 Excel (.xlsx) 工作表导出为 CSV（默认 utf-8-sig 带 BOM，避免 Windows Excel 中文乱码）。"""
    openpyxl, _, _, _ = _import_openpyxl()
    src, active_guard = _validate_input_file(input_path, guard)
    out_dir = resolve_output_dir(src, output_dir, suffix="_csv", guard=active_guard)

    wb = openpyxl.load_workbook(str(src), data_only=True, read_only=True)
    outputs: list[str] = []
    exported_sheets: list[dict[str, Any]] = []

    try:
        if sheet is not None:
            if sheet not in wb.sheetnames:
                raise GsdocError(
                    f"工作表不存在: {sheet}。可用工作表: {', '.join(wb.sheetnames)}",
                    code="SHEET_NOT_FOUND",
                )
            target_sheets = [sheet]
        else:
            target_sheets = list(wb.sheetnames)

        for sname in target_sheets:
            ws = wb[sname]
            safe_sheet = _sanitize_filename_part(sname)
            csv_name = f"{src.stem}.csv" if len(target_sheets) == 1 and sheet is None else f"{src.stem}_{safe_sheet}.csv"
            csv_path = active_guard.check_path(out_dir / csv_name, label="输出 CSV 文件")
            row_count = 0
            with csv_path.open("w", encoding=encoding, newline="") as fh:
                writer = csv.writer(fh)
                for row in ws.iter_rows(values_only=True):
                    trimmed = _trim_trailing_none(row)
                    writer.writerow([_csv_cell_str(v) for v in trimmed])
                    row_count += 1
            outputs.append(str(csv_path))
            exported_sheets.append({"sheet": sname, "path": str(csv_path), "rows": row_count})
    finally:
        wb.close()

    summary = f"Excel 转 CSV 完成：导出 {len(outputs)} 个 CSV 文件（编码: {encoding}）"
    return ActionResult(
        ok=True,
        action="xlsx_to_csv",
        inputs=[str(src)],
        outputs=outputs,
        input_bytes=file_size(src),
        output_bytes=total_size(outputs),
        summary=summary,
        details={
            "output_dir": str(out_dir),
            "encoding": encoding,
            "exported_sheets": exported_sheets,
        },
    )


def _decode_csv_bytes(raw: bytes) -> tuple[str, str, list[str]]:
    warnings: list[str] = []
    if raw.startswith(b"\xef\xbb\xbf"):
        return raw.decode("utf-8-sig"), "utf-8-sig", warnings
    if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw.decode("utf-16"), "utf-16", warnings
    for enc in ("utf-8", "gb18030", "big5"):
        try:
            return raw.decode(enc), enc, warnings
        except UnicodeDecodeError:
            continue
    warnings.append("无法严格识别 CSV 编码，已按 UTF-8 容错替换模式解码")
    return raw.decode("utf-8", errors="replace"), "utf-8-replace", warnings


def _coerce_csv_value(raw_val: str) -> Any:
    text = raw_val.strip()
    if text == "":
        return ""
    if SAFE_INT_RE.match(text):
        try:
            return int(text)
        except ValueError:
            return raw_val
    if SAFE_FLOAT_RE.match(text):
        try:
            return float(text)
        except ValueError:
            return raw_val
    return raw_val


def csv_to_xlsx(
    input_path: str | Path,
    output_path: str | Path | None = None,
    *,
    sheet_name: str = "Sheet1",
    force: bool = False,
    guard: PathGuard | None = None,
) -> ActionResult:
    """将 CSV 转为 Excel (.xlsx)，自动识别 UTF-8-SIG / UTF-8 / GB18030 等中文编码与分隔符。"""
    openpyxl, get_column_letter, (Font, PatternFill, Alignment), _ = _import_openpyxl()
    src, active_guard = _validate_input_file(input_path, guard)
    out = resolve_output_path(
        src,
        output_path,
        suffix="",
        ext=".xlsx",
        force=force,
        guard=active_guard,
    )

    raw_bytes = src.read_bytes()
    text, detected_encoding, warnings = _decode_csv_bytes(raw_bytes)

    delimiter = ","
    sample = "\n".join(text.splitlines()[:10])
    if sample.strip():
        try:
            dialect = csv.Sniffer().sniff(sample, delimiters=",\t;|")
            delimiter = dialect.delimiter
        except csv.Error:
            delimiter = "\t" if "\t" in sample and "," not in sample else ","

    reader = csv.reader(io.StringIO(text), delimiter=delimiter)
    rows = list(reader)

    wb = openpyxl.Workbook()
    try:
        ws = wb.active
        safe_sheet = _sanitize_sheet_name(sheet_name)
        ws.title = safe_sheet

        max_cols = 0
        for row_idx, row in enumerate(rows):
            if len(row) > max_cols:
                max_cols = len(row)
            if row_idx == 0:
                ws.append(row)
            else:
                ws.append([_coerce_csv_value(c) for c in row])

        if rows and max_cols > 0:
            header_fill = PatternFill(start_color="EDF2F7", end_color="EDF2F7", fill_type="solid")
            header_font = Font(name="微软雅黑", bold=True)
            for col_idx in range(1, max_cols + 1):
                c = ws.cell(row=1, column=col_idx)
                c.font = header_font
                c.fill = header_fill
                c.alignment = Alignment(horizontal="center", vertical="center")

        _autofit_columns(ws, get_column_letter)
        wb.save(str(out))
    finally:
        wb.close()

    summary = (
        f"CSV 转 Excel 完成（检测编码: {detected_encoding}）："
        f"写入 {len(rows)} 行 x {max_cols} 列至工作表 '{safe_sheet}'"
    )
    return ActionResult(
        ok=True,
        action="csv_to_xlsx",
        inputs=[str(src)],
        outputs=[str(out)],
        input_bytes=file_size(src),
        output_bytes=file_size(out),
        summary=summary,
        details={
            "detected_encoding": detected_encoding,
            "delimiter": delimiter,
            "sheet_name": safe_sheet,
            "row_count": len(rows),
            "column_count": max_cols,
        },
        warnings=warnings,
    )
