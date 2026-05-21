from __future__ import annotations

from collections import Counter, defaultdict
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
import re

from openpyxl import load_workbook


@dataclass(frozen=True)
class ProcessingResult:
    input_name: str
    output_name: str
    output_path: Path
    sheet_name: str
    rows: int
    groups: int
    filled_rows: int
    hash_rows: int
    filled_groups: int
    bad_filled_groups: int
    mixed_groups: int
    output_header: str
    output_column: int


def norm(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value)).strip()
    return str(value).strip()


def to_decimal(value) -> Decimal | None:
    if value is None or value == "":
        return None
    try:
        return Decimal(str(value))
    except InvalidOperation:
        return None


def split_apn(value) -> tuple[str, ...]:
    return tuple(part.strip() for part in re.split(r"[,/]", norm(value)) if part.strip())


def header_map(ws) -> dict[str, int]:
    return {norm(ws.cell(1, col).value): col for col in range(1, ws.max_column + 1)}


def pick(headers: dict[str, int], names: list[str]) -> int:
    for name in names:
        if name in headers:
            return headers[name]
    raise ValueError(f"文件缺少必要列：{' / '.join(names)}")


def output_column(headers: dict[str, int], ws) -> tuple[int, str]:
    for name in ("New%", "比例"):
        if name in headers:
            return headers[name], name

    col = ws.max_column + 1
    ws.cell(1, col).value = "New%"
    return col, "New%"


def safe_output_name(input_name: str, index: int | None = None) -> str:
    stem = Path(input_name).stem or "allocation"
    suffix = f"_{index}" if index is not None else ""
    cleaned = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", stem).strip().rstrip(".")
    if not cleaned:
        cleaned = "allocation"
    return f"{cleaned}{suffix}_已填比例.xlsx"


def build_source_indexes(source_path: str | Path):
    wb = load_workbook(source_path, data_only=True, read_only=True)
    try:
        ws = wb.active
        header_values = next(ws.iter_rows(min_row=1, max_row=1, values_only=True), None)
        if not header_values:
            raise ValueError("原表为空")
        headers = {norm(value): index for index, value in enumerate(header_values)}
        model_col = pick(headers, ["机种", "J"])
        group_col = pick(headers, ["分组", "Group"])
        apn_col = pick(headers, ["APN"])
        ratio_col = pick(headers, ["比例", "New%"])

        source_groups = defaultdict(lambda: defaultdict(set))
        needed_cols = [model_col, group_col, apn_col, ratio_col]
        max_needed_col = max(needed_cols) + 1
        for row in ws.iter_rows(min_row=2, max_col=max_needed_col, values_only=True):
            model = norm(row[model_col] if model_col < len(row) else None)
            group = norm(row[group_col] if group_col < len(row) else None)
            apn = norm(row[apn_col] if apn_col < len(row) else None)
            ratio = to_decimal(row[ratio_col] if ratio_col < len(row) else None)
            if not model or not group or not apn or ratio is None:
                continue
            if ratio > 1:
                ratio = ratio / Decimal(100)
            source_groups[(model, group)][apn].add(ratio)
    finally:
        wb.close()

    valid_source_by_model_set = defaultdict(list)
    valid_source_by_model_apn = defaultdict(list)
    for (model, source_group), apn_map in source_groups.items():
        if any(len(values) != 1 for values in apn_map.values()):
            continue

        ratios = {apn: next(iter(values)) for apn, values in apn_map.items()}
        if sum(ratios.values(), Decimal(0)) != Decimal("1"):
            continue

        apn_set = tuple(sorted(ratios.keys()))
        record = {
            "model": model,
            "source_group": source_group,
            "apn_set": apn_set,
            "ratios": ratios,
        }
        valid_source_by_model_set[(model, apn_set)].append(record)
        for apn in apn_set:
            valid_source_by_model_apn[(model, apn)].append(record)

    return valid_source_by_model_set, valid_source_by_model_apn


def choose_group_values(model: str, rows: list[dict], valid_source_by_model_set, valid_source_by_model_apn):
    expanded_apn_set = tuple(sorted({part for item in rows for part in split_apn(item["apn"])}))
    candidates = valid_source_by_model_set.get((model, expanded_apn_set), [])

    signatures = {}
    for candidate in candidates:
        signature = tuple((apn, candidate["ratios"][apn]) for apn in candidate["apn_set"])
        signatures.setdefault(signature, []).append(candidate["source_group"])

    if len(signatures) == 1:
        signature, _source_groups = next(iter(signatures.items()))
        ratio_map = dict(signature)
        values = []
        can_fill = True

        for item in rows:
            matched_parts = [part for part in split_apn(item["apn"]) if part in ratio_map]
            if not matched_parts:
                can_fill = False
                values.append(None)
                continue
            values.append(sum((ratio_map[part] for part in matched_parts), Decimal(0)))

        if can_fill and sum((value or Decimal(0)) for value in values) == Decimal("1"):
            return values

    fallback_values = []
    for item in rows:
        candidate_values = set()
        for part in split_apn(item["apn"]):
            for candidate in valid_source_by_model_apn.get((model, part), []):
                candidate_values.add(candidate["ratios"][part])
        fallback_values.append(next(iter(candidate_values)) if len(candidate_values) == 1 else None)

    if all(value is not None for value in fallback_values) and sum(fallback_values, Decimal(0)) == Decimal("1"):
        return fallback_values

    return None


def decimal_to_percent_value(value: Decimal):
    pct = value * Decimal(100)
    return float(pct) if pct % 1 else int(pct)


def process_allocation_file(source_path: str | Path, allocation_path: str | Path, output_path: str | Path) -> ProcessingResult:
    valid_source_by_model_set, valid_source_by_model_apn = build_source_indexes(source_path)
    return process_allocation_with_indexes(
        allocation_path,
        output_path,
        valid_source_by_model_set,
        valid_source_by_model_apn,
    )


def process_allocation_with_indexes(
    allocation_path: str | Path,
    output_path: str | Path,
    valid_source_by_model_set,
    valid_source_by_model_apn,
) -> ProcessingResult:
    allocation_path = Path(allocation_path)
    output_path = Path(output_path)
    wb = load_workbook(allocation_path)
    read_wb = load_workbook(allocation_path, data_only=True, read_only=True)
    try:
        ws = wb.active
        read_ws = read_wb.active
        headers = header_map(ws)

        model_col = pick(headers, ["机种", "J"])
        component_col = pick(headers, ["Componment", "Component"])
        material_col = pick(headers, ["Material"])
        group_col = pick(headers, ["分组", "Group"])
        apn_col = pick(headers, ["APN"])
        out_col, out_header = output_column(headers, ws)

        target_groups = read_target_groups(read_ws, model_col, component_col, material_col, group_col, apn_col)

        summary = Counter()
        for group_key, rows in target_groups.items():
            values = choose_group_values(group_key[0], rows, valid_source_by_model_set, valid_source_by_model_apn)
            if values is None:
                for item in rows:
                    ws.cell(item["row"], out_col).value = "#"
                summary["hash"] += len(rows)
                continue

            for item, value in zip(rows, values):
                ws.cell(item["row"], out_col).value = decimal_to_percent_value(value)
            summary["filled"] += len(rows)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(output_path)

        filled_groups, bad_filled_groups, mixed_groups = validate_output_groups(ws, model_col, component_col, material_col, group_col, out_col)

        return ProcessingResult(
            input_name=allocation_path.name,
            output_name=output_path.name,
            output_path=output_path,
            sheet_name=ws.title,
            rows=max(ws.max_row - 1, 0),
            groups=len(target_groups),
            filled_rows=summary["filled"],
            hash_rows=summary["hash"],
            filled_groups=filled_groups,
            bad_filled_groups=bad_filled_groups,
            mixed_groups=mixed_groups,
            output_header=out_header,
            output_column=out_col,
        )
    finally:
        read_wb.close()


def read_target_groups(read_ws, model_col: int, component_col: int, material_col: int, group_col: int, apn_col: int):
    target_groups = defaultdict(list)
    needed_cols = [model_col, component_col, material_col, group_col, apn_col]
    max_needed_col = max(needed_cols)
    for row_num, row in enumerate(read_ws.iter_rows(min_row=2, max_col=max_needed_col, values_only=True), start=2):
        group_key = (
            norm(row[model_col - 1] if model_col - 1 < len(row) else None),
            norm(row[component_col - 1] if component_col - 1 < len(row) else None),
            norm(row[material_col - 1] if material_col - 1 < len(row) else None),
            norm(row[group_col - 1] if group_col - 1 < len(row) else None),
        )
        target_groups[group_key].append({"row": row_num, "apn": norm(row[apn_col - 1] if apn_col - 1 < len(row) else None)})
    return target_groups


def validate_output_groups(ws, model_col: int, component_col: int, material_col: int, group_col: int, out_col: int):
    groups = defaultdict(list)
    for row_num in range(2, ws.max_row + 1):
        group_key = (
            norm(ws.cell(row_num, model_col).value),
            norm(ws.cell(row_num, component_col).value),
            norm(ws.cell(row_num, material_col).value),
            norm(ws.cell(row_num, group_col).value),
        )
        groups[group_key].append(ws.cell(row_num, out_col).value)

    filled_groups = 0
    bad_filled_groups = 0
    mixed_groups = 0
    for values in groups.values():
        if all(isinstance(value, (int, float)) for value in values):
            filled_groups += 1
            total = sum(Decimal(str(value)) for value in values)
            if total != Decimal("100"):
                bad_filled_groups += 1
        elif any(isinstance(value, (int, float)) for value in values):
            mixed_groups += 1

    return filled_groups, bad_filled_groups, mixed_groups
