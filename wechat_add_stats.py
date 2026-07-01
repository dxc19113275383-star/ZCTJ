from __future__ import annotations

import argparse
import os
import re
import shutil
import sys
import zipfile
import xml.etree.ElementTree as ET
from collections import Counter, defaultdict
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from pathlib import Path
from typing import Iterable

PROJECT_DIR = Path(__file__).resolve().parent
VENDOR_DIR = PROJECT_DIR / "vendor"
if VENDOR_DIR.exists():
    sys.path.insert(0, str(VENDOR_DIR))

try:
    import openpyxl
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter
except ImportError as exc:
    raise SystemExit("缺少 openpyxl，请先安装：pip install openpyxl") from exc


if sys.stdout and hasattr(sys.stdout, "reconfigure"):
    sys.stdout.reconfigure(encoding="utf-8")

DETAIL_SHEET = "匹配明细"
SUMMARY_SHEET = "统计汇总"
ISSUE_SHEET = "异常检查"

# 取车地址命中这些关键词时，该订单不计入应添加。
# 需要排除新的地址类型时，直接在列表里新增关键词，例如："机场柜台"。
EXCLUDED_PICKUP_ADDRESS_KEYWORDS: list[str] = []
CHINA_MOBILE_RE = re.compile(r"^1[3-9]\d{9}$")


@dataclass
class ScrmRecord:
    row_number: int
    contact_name: str
    friend_remark: str
    phone: str
    owner: str
    creator: str
    created_at: str
    acquired_at: datetime | None
    raw: dict[str, str]


@dataclass
class OrderMatch:
    order_no: str
    store: str
    operator: str
    customer_name: str
    order_phone: str
    pickup_address: str
    included: bool
    exclusion_reason: str
    matched: bool
    qualified: bool
    suspicious_added: bool
    pending_confirmation: bool
    manual_confirmed: bool
    match_type: str
    confidence: int
    suspicious: bool
    scrm_contact_name: str
    scrm_phone: str
    scrm_acquired_at: str
    scrm_owner: str
    scrm_creator: str
    scrm_row_number: int | None


@dataclass
class ManualMatch:
    order_no: str
    customer_name: str
    scrm_contact_name: str
    scrm_row_number: int | None


@dataclass
class Config:
    excluded_pickup_address_keywords: list[str]
    employee_names: set[str]
    manual_matches: dict[str, ManualMatch]


@dataclass
class StatsContext:
    total_orders: int = 0
    included_orders: int = 0
    historical_excluded: int = 0
    employee_excluded: int = 0
    address_excluded: int = 0
    non_stats_date_excluded: int = 0
    exact_matches: int = 0
    contains_matches: int = 0
    suspicious_matches: int = 0
    unmatched: int = 0
    invalid_mobile: int = 0
    scrm_time_invalid: int = 0
    operator_not_in_stats: int = 0


@dataclass
class MatchResult:
    record: ScrmRecord | None
    match_type: str
    confidence: int
    suspicious: bool = False


def cell_text(value) -> str:
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def normalize_header(value: str) -> str:
    return re.sub(r"\s+", "", cell_text(value))


def normalize_text(value: str) -> str:
    value = cell_text(value).lower()
    return re.sub(r"\s+", "", value)


def normalize_phone(value: str) -> str:
    text = cell_text(value)
    if re.fullmatch(r"\d+\.0", text):
        text = text[:-2]
    return re.sub(r"\D", "", text)


def is_valid_china_mobile(value: str) -> bool:
    return bool(CHINA_MOBILE_RE.fullmatch(normalize_phone(value)))


def phone_matches(left: str, right: str) -> bool:
    left_digits = normalize_phone(left)
    right_digits = normalize_phone(right)
    if not left_digits or not right_digits:
        return False
    if left_digits == right_digits:
        return True
    return len(left_digits) >= 8 and len(right_digits) >= 8 and (
        left_digits.endswith(right_digits[-8:]) or right_digits.endswith(left_digits[-8:])
    )


def parse_datetime_value(value) -> datetime | None:
    if isinstance(value, datetime):
        return value
    if isinstance(value, date):
        return datetime.combine(value, time.min)

    text = cell_text(value)
    if not text:
        return None
    text = text.replace("T", " ").strip()
    # 先去掉时分秒后面的小数部分（毫秒/微秒），避免被下面的日期点号替换破坏。
    text = re.sub(r"(\d{1,2}:\d{2}(?::\d{2})?)\.\d+", r"\1", text)
    # 只把日期分隔用的点号换成短横线，例如 2026.6.30。
    text = text.replace(".", "-")
    text = re.sub(r"\s+", " ", text)
    for fmt in (
        "%Y-%m-%d %H:%M:%S",
        "%Y/%m/%d %H:%M:%S",
        "%Y-%m-%d %H:%M",
        "%Y/%m/%d %H:%M",
        "%Y-%m-%d",
        "%Y/%m/%d",
    ):
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def column_number(cell_ref: str) -> int:
    letters = "".join(ch for ch in cell_ref if ch.isalpha())
    number = 0
    for ch in letters:
        number = number * 26 + ord(ch.upper()) - ord("A") + 1
    return number


def row_number(cell_ref: str) -> int:
    digits = "".join(ch for ch in cell_ref if ch.isdigit())
    return int(digits or "0")


def read_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []
    ns = {"a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    values = []
    for item in root.findall("a:si", ns):
        values.append("".join(t.text or "" for t in item.findall(".//a:t", ns)).strip())
    return values


def cell_xml_value(cell: ET.Element, shared_strings: list[str], ns: dict[str, str]) -> str:
    cell_type = cell.attrib.get("t", "")
    if cell_type == "inlineStr":
        inline = cell.find("a:is", ns)
        if inline is None:
            return ""
        return "".join(t.text or "" for t in inline.findall(".//a:t", ns)).strip()

    value_el = cell.find("a:v", ns)
    value = value_el.text if value_el is not None else ""
    if cell_type == "s" and value.isdigit():
        idx = int(value)
        if idx < len(shared_strings):
            return shared_strings[idx]
    return cell_text(value)


def read_xlsx_xml_table(path: Path) -> list[list[str]]:
    ns = {"a": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
    with zipfile.ZipFile(path) as zf:
        shared_strings = read_shared_strings(zf)
        sheet_names = [name for name in zf.namelist() if name.startswith("xl/worksheets/sheet")]
        if not sheet_names:
            return []
        root = ET.fromstring(zf.read(sheet_names[0]))

    cells: dict[tuple[int, int], str] = {}
    max_row = 0
    max_col = 0
    for cell in root.findall(".//a:c", ns):
        ref = cell.attrib.get("r", "")
        if not ref:
            continue
        row = row_number(ref)
        col = column_number(ref)
        cells[(row, col)] = cell_xml_value(cell, shared_strings, ns)
        max_row = max(max_row, row)
        max_col = max(max_col, col)

    return [[cells.get((r, c), "") for c in range(1, max_col + 1)] for r in range(1, max_row + 1)]


def read_xlsx_table(path: Path, required_headers: Iterable[str] | None = None) -> list[list[str]]:
    required = {normalize_header(h) for h in required_headers or []}
    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=False)
        ws = wb.worksheets[0]
        table = [[cell_text(v) for v in row] for row in ws.iter_rows(values_only=True)]
        table = trim_empty_rows(table)
        if not required or (table and required.issubset({normalize_header(h) for h in table[0]})):
            return table
    except Exception:
        pass

    table = trim_empty_rows(read_xlsx_xml_table(path))
    if required and (not table or not required.issubset({normalize_header(h) for h in table[0]})):
        missing = sorted(required - {normalize_header(h) for h in (table[0] if table else [])})
        raise ValueError(f"{path.name} 缺少必要字段：{', '.join(missing)}")
    return table


def trim_empty_rows(table: list[list[str]]) -> list[list[str]]:
    return [row for row in table if any(cell_text(cell) for cell in row)]


def header_map(headers: list[str]) -> dict[str, int]:
    return {normalize_header(header): idx for idx, header in enumerate(headers)}


def pick_column(headers: dict[str, int], candidates: Iterable[str], required: bool = True) -> int | None:
    for candidate in candidates:
        key = normalize_header(candidate)
        if key in headers:
            return headers[key]
    if required:
        raise ValueError(f"缺少字段：{' / '.join(candidates)}")
    return None


def is_enabled(value) -> bool:
    text = normalize_text(value)
    if text in {"", "是", "启用", "yes", "y", "true", "1"}:
        return True
    return text not in {"否", "停用", "禁用", "no", "n", "false", "0"}


def is_confirmed(value) -> bool:
    text = normalize_text(value)
    return text in {"是", "确认", "已确认", "yes", "y", "true", "1"}


def parse_stats_date_arg(value: str | None) -> date | None:
    if not value:
        return None
    text = value.strip().replace(".", "-").replace("/", "-")
    try:
        return datetime.strptime(text, "%Y-%m-%d").date()
    except ValueError as exc:
        raise ValueError("--date 请使用 YYYY-MM-DD 格式，例如 2026-06-30") from exc


def find_phone_column(headers: list[str]) -> int | None:
    for idx, header in enumerate(headers):
        key = normalize_header(header)
        if ("手机" in key or "电话" in key) and "外呼" not in key:
            return idx
    return None


def read_config(path: Path | None) -> Config:
    config = Config([], set(), {})
    if path is None:
        return config
    if not path.exists():
        raise FileNotFoundError(path)

    wb = openpyxl.load_workbook(path, data_only=True, read_only=True)
    if "排除地址" in wb.sheetnames:
        ws = wb["排除地址"]
        headers = [normalize_header(cell.value) for cell in next(ws.iter_rows(min_row=1, max_row=1))]
        hmap = header_map(headers)
        keyword_idx = pick_column(hmap, ["关键词"])
        enabled_idx = pick_column(hmap, ["是否启用"], required=False)
        for row in ws.iter_rows(min_row=2, values_only=True):
            keyword = cell_text(row[keyword_idx]) if keyword_idx < len(row) else ""
            enabled = row[enabled_idx] if enabled_idx is not None and enabled_idx < len(row) else "是"
            if keyword and is_enabled(enabled):
                config.excluded_pickup_address_keywords.append(keyword)

    if "员工名单" in wb.sheetnames:
        ws = wb["员工名单"]
        headers = [normalize_header(cell.value) for cell in next(ws.iter_rows(min_row=1, max_row=1))]
        hmap = header_map(headers)
        name_idx = pick_column(hmap, ["员工姓名"])
        enabled_idx = pick_column(hmap, ["是否启用"], required=False)
        for row in ws.iter_rows(min_row=2, values_only=True):
            name = normalize_header(row[name_idx] if name_idx < len(row) else "")
            enabled = row[enabled_idx] if enabled_idx is not None and enabled_idx < len(row) else "是"
            if name and is_enabled(enabled):
                config.employee_names.add(name)

    if "人工匹配" in wb.sheetnames:
        ws = wb["人工匹配"]
        headers = [normalize_header(cell.value) for cell in next(ws.iter_rows(min_row=1, max_row=1))]
        hmap = header_map(headers)
        order_idx = pick_column(hmap, ["订单号"])
        customer_idx = pick_column(hmap, ["ERP客户姓名"], required=False)
        contact_idx = pick_column(hmap, ["SCRM联系人名称"], required=False)
        row_idx = pick_column(hmap, ["SCRM行号"], required=False)
        confirmed_idx = pick_column(hmap, ["是否确认"])
        for row in ws.iter_rows(min_row=2, values_only=True):
            order_no = cell_text(row[order_idx] if order_idx < len(row) else "")
            confirmed = row[confirmed_idx] if confirmed_idx < len(row) else ""
            if not order_no or not is_confirmed(confirmed):
                continue
            scrm_row_text = cell_text(row[row_idx] if row_idx is not None and row_idx < len(row) else "")
            scrm_row_number = int(scrm_row_text) if scrm_row_text.isdigit() else None
            config.manual_matches[order_no] = ManualMatch(
                order_no=order_no,
                customer_name=cell_text(row[customer_idx] if customer_idx is not None and customer_idx < len(row) else ""),
                scrm_contact_name=cell_text(row[contact_idx] if contact_idx is not None and contact_idx < len(row) else ""),
                scrm_row_number=scrm_row_number,
            )
    return config


def load_scrm_records(path: Path) -> list[ScrmRecord]:
    table = read_xlsx_table(path, required_headers=["联系人名称"])
    headers = [normalize_header(h) for h in table[0]]
    hmap = header_map(headers)
    name_idx = pick_column(hmap, ["联系人名称"])
    remark_idx = pick_column(hmap, ["好友备注"], required=False)
    phone_idx = pick_column(hmap, ["电话", "手机号", "手机"], required=False)
    if phone_idx is None:
        # 表头是“客户电话/联系电话”等非精确写法时，退回模糊查找，口径与订单侧一致。
        phone_idx = find_phone_column(headers)
    owner_idx = pick_column(hmap, ["跟进人"], required=False)
    creator_idx = pick_column(hmap, ["创建人"], required=False)
    acquired_idx = pick_column(hmap, ["获取联系人时间"], required=False)

    records = []
    for excel_row, row in enumerate(table[1:], start=2):
        raw = {headers[i]: row[i] if i < len(row) else "" for i in range(len(headers))}
        acquired_at_text = row[acquired_idx] if acquired_idx is not None and acquired_idx < len(row) else ""
        records.append(
            ScrmRecord(
                row_number=excel_row,
                contact_name=row[name_idx] if name_idx < len(row) else "",
                friend_remark=row[remark_idx] if remark_idx is not None and remark_idx < len(row) else "",
                phone=row[phone_idx] if phone_idx is not None and phone_idx < len(row) else "",
                owner=row[owner_idx] if owner_idx is not None and owner_idx < len(row) else "",
                creator=row[creator_idx] if creator_idx is not None and creator_idx < len(row) else "",
                created_at=acquired_at_text,
                acquired_at=parse_datetime_value(acquired_at_text),
                raw=raw,
            )
        )
    return records


def load_order_rows(path: Path) -> tuple[list[str], list[list[str]]]:
    table = read_xlsx_table(path, required_headers=["订单号", "客户姓名", "取车操作人"])
    headers = [normalize_header(h) for h in table[0]]
    return headers, table[1:]


def name_match_score(customer_name: str, record: ScrmRecord) -> tuple[int, str]:
    customer_key = normalize_text(customer_name)
    if not customer_key:
        return 0, ""

    best_score = 0
    best_type = ""
    for field_name, field_value in (("联系人名称", record.contact_name), ("好友备注", record.friend_remark)):
        field_key = normalize_text(field_value)
        if not field_key:
            continue
        if field_key == customer_key:
            score = 100
            match_type = f"{field_name}精确匹配"
        elif len(customer_key) >= 2 and customer_key in field_key:
            score = 80
            match_type = f"{field_name}包含客户姓名"
        else:
            score = 0
            match_type = ""
        if score > best_score:
            best_score = score
            best_type = match_type
    return best_score, best_type


def best_named_match(customer_name: str, records: list[ScrmRecord], used_rows: set[int] | None = None) -> MatchResult:
    used_rows = used_rows or set()
    best: tuple[int, ScrmRecord, str] | None = None
    for record in records:
        if record.row_number in used_rows:
            continue
        score, match_type = name_match_score(customer_name, record)
        if score and (best is None or score > best[0]):
            best = (score, record, match_type)
    if best is None:
        return MatchResult(None, "", 0)
    return MatchResult(best[1], best[2], best[0])


def best_operator_suspicious_match(
    operator: str,
    today_records: list[ScrmRecord],
    used_rows: set[int],
) -> MatchResult:
    operator_key = normalize_header(operator)
    if not operator_key:
        return MatchResult(None, "", 0)
    for record in today_records:
        if record.row_number in used_rows:
            continue
        if operator_key in {normalize_header(record.owner), normalize_header(record.creator)}:
            return MatchResult(record, "同取车操作人当天新增疑似匹配", 50, suspicious=True)
    return MatchResult(None, "", 0)


def format_stats_date(value: date | None) -> str:
    if value is None:
        return ""
    return f"{value.year}.{value.month}.{value.day}"


def parse_order_date(headers: list[str], rows: list[list[str]]) -> date | None:
    hmap = header_map(headers)
    idx = pick_column(hmap, ["实际取车时间", "订单日期", "起租时间"], required=False)
    if idx is None:
        return None

    dates: list[date] = []
    for row in rows:
        value = row[idx] if idx < len(row) else ""
        dt = parse_datetime_value(value)
        if dt:
            dates.append(dt.date())
    if not dates:
        return None
    return Counter(dates).most_common(1)[0][0]


def find_manual_record(manual: ManualMatch | None, records: list[ScrmRecord]) -> ScrmRecord | None:
    if manual is None:
        return None
    if manual.scrm_row_number is not None:
        for record in records:
            if record.row_number == manual.scrm_row_number:
                return record
    contact_key = normalize_text(manual.scrm_contact_name)
    if contact_key:
        for record in records:
            if normalize_text(record.contact_name) == contact_key:
                return record
    return None


def best_phone_match(order_phone: str, records: list[ScrmRecord], used_rows: set[int] | None = None) -> MatchResult:
    used_rows = used_rows or set()
    if not normalize_phone(order_phone):
        return MatchResult(None, "", 0)
    for record in records:
        if record.row_number in used_rows:
            continue
        if phone_matches(order_phone, record.phone):
            return MatchResult(record, "手机号匹配", 95)
    return MatchResult(None, "", 0)


def order_effective_datetime(row: list[str], actual_idx: int | None, rent_idx: int | None) -> datetime | None:
    actual_value = row[actual_idx] if actual_idx is not None and actual_idx < len(row) else ""
    actual_dt = parse_datetime_value(actual_value)
    if actual_dt:
        return actual_dt
    rent_value = row[rent_idx] if rent_idx is not None and rent_idx < len(row) else ""
    return parse_datetime_value(rent_value)


def build_matches(
    order_path: Path,
    added_path: Path,
    employee_names: set[str],
    excluded_pickup_address_keywords: Iterable[str] | None = None,
    manual_matches: dict[str, ManualMatch] | None = None,
    stats_date: date | None = None,
    count_suspicious: bool = False,
) -> tuple[list[OrderMatch], dict[tuple[str, str], dict[str, int]], str, StatsContext]:
    order_headers, order_rows = load_order_rows(order_path)
    hmap = header_map(order_headers)
    order_no_idx = pick_column(hmap, ["订单号"])
    store_idx = pick_column(hmap, ["取车门店", "所属门店"])
    operator_idx = pick_column(hmap, ["取车操作人"])
    customer_idx = pick_column(hmap, ["客户姓名"])
    pickup_address_idx = pick_column(hmap, ["取车地址"], required=False)
    actual_pickup_idx = pick_column(hmap, ["实际取车时间"], required=False)
    rent_start_idx = pick_column(hmap, ["起租时间"], required=False)
    phone_idx = find_phone_column(order_headers)
    records = load_scrm_records(added_path)
    stats_date = stats_date or parse_order_date(order_headers, order_rows)
    order_date_text = format_stats_date(stats_date)
    if stats_date is None:
        raise ValueError("无法从订单表识别统计日期，请检查“实际取车时间/订单日期/起租时间”字段。")

    day_start = datetime.combine(stats_date, time.min)
    next_day = day_start + timedelta(days=1)
    historical_records = [record for record in records if record.acquired_at and record.acquired_at < day_start]
    today_records = [record for record in records if record.acquired_at and day_start <= record.acquired_at < next_day]
    invalid_time_records = [record for record in records if not record.acquired_at]
    excluded_keywords = [normalize_text(keyword) for keyword in (excluded_pickup_address_keywords or []) if normalize_text(keyword)]
    employee_keys = {normalize_header(name) for name in employee_names if normalize_header(name)}
    manual_matches = manual_matches or {}
    used_today_rows: set[int] = set()

    matches: list[OrderMatch] = []
    summary: dict[tuple[str, str], dict[str, int]] = defaultdict(
        lambda: {"应添加数量": 0, "实际添加": 0, "合格数": 0, "疑似添加": 0, "待人工确认": 0}
    )
    context = StatsContext(total_orders=len(order_rows), scrm_time_invalid=len(invalid_time_records))

    for row in order_rows:
        order_no = row[order_no_idx] if order_no_idx < len(row) else ""
        store = row[store_idx] if store_idx < len(row) else ""
        operator = row[operator_idx] if operator_idx < len(row) else ""
        customer_name = row[customer_idx] if customer_idx < len(row) else ""
        pickup_address = row[pickup_address_idx] if pickup_address_idx is not None and pickup_address_idx < len(row) else ""
        order_phone = row[phone_idx] if phone_idx is not None and phone_idx < len(row) else ""
        if not operator and not customer_name:
            continue

        exclusion_reasons = []
        manual_record = find_manual_record(manual_matches.get(order_no), records)
        order_dt = order_effective_datetime(row, actual_pickup_idx, rent_start_idx)
        if not order_dt or order_dt.date() != stats_date:
            exclusion_reasons.append("不属于统计日期排除")
            context.non_stats_date_excluded += 1

        historical_match = best_phone_match(order_phone, historical_records)
        if not historical_match.record:
            historical_match = best_named_match(customer_name, historical_records)
        record = historical_match.record
        match_type = historical_match.match_type
        confidence = historical_match.confidence
        suspicious = False

        if record and not manual_record:
            exclusion_reasons.append(f"历史已添加客户（获取联系人时间：{record.created_at}）")
            context.historical_excluded += 1
        if any(keyword in normalize_text(pickup_address) for keyword in excluded_keywords):
            exclusion_reasons.append("取车地址命中排除关键词")
            context.address_excluded += 1
        if normalize_header(customer_name) in employee_keys:
            exclusion_reasons.append("员工本人订单")
            context.employee_excluded += 1
        if normalize_header(operator) not in employee_keys:
            context.operator_not_in_stats += 1

        included = not exclusion_reasons
        matched = False
        qualified = False
        suspicious_added = False
        pending_confirmation = False
        manual_confirmed = False

        if included:
            if manual_record:
                today_match = MatchResult(manual_record, "人工确认匹配", 110)
                manual_confirmed = True
            else:
                today_match = best_phone_match(order_phone, today_records, used_today_rows)
                if not today_match.record:
                    today_match = best_named_match(customer_name, today_records, used_today_rows)
            record = today_match.record
            match_type = today_match.match_type if record else "未匹配当天新增"
            confidence = today_match.confidence
            suspicious = today_match.suspicious
            matched = record is not None
            qualified = bool(record and is_valid_china_mobile(record.phone))
            if record:
                used_today_rows.add(record.row_number)
                if "精确匹配" in match_type or "人工确认" in match_type or "手机号匹配" in match_type:
                    context.exact_matches += 1
                elif "包含" in match_type:
                    context.contains_matches += 1
                if not qualified:
                    context.invalid_mobile += 1
        elif not record:
            match_type = "已排除"
            confidence = 0

        matches.append(
            OrderMatch(
                order_no=order_no,
                store=store,
                operator=operator,
                customer_name=customer_name,
                order_phone=order_phone,
                pickup_address=pickup_address,
                included=included,
                exclusion_reason="；".join(exclusion_reasons),
                matched=matched,
                qualified=qualified,
                suspicious_added=suspicious_added,
                pending_confirmation=pending_confirmation,
                manual_confirmed=manual_confirmed,
                match_type=match_type,
                confidence=confidence,
                suspicious=suspicious,
                scrm_contact_name=record.contact_name if record else "",
                scrm_phone=record.phone if record else "",
                scrm_acquired_at=record.created_at if record else "",
                scrm_owner=record.owner if record else "",
                scrm_creator=record.creator if record else "",
                scrm_row_number=record.row_number if record else None,
            )
        )

    for item in matches:
        if not item.included or item.matched:
            continue
        suspicious_match = best_operator_suspicious_match(item.operator, today_records, used_today_rows)
        record = suspicious_match.record
        if not record:
            continue
        used_today_rows.add(record.row_number)
        item.suspicious_added = True
        item.pending_confirmation = not count_suspicious
        item.matched = count_suspicious
        item.qualified = count_suspicious and is_valid_china_mobile(record.phone)
        item.match_type = suspicious_match.match_type
        item.confidence = suspicious_match.confidence
        item.suspicious = True
        item.scrm_contact_name = record.contact_name
        item.scrm_phone = record.phone
        item.scrm_acquired_at = record.created_at
        item.scrm_owner = record.owner
        item.scrm_creator = record.creator
        item.scrm_row_number = record.row_number
        context.suspicious_matches += 1
        if count_suspicious and not item.qualified:
            context.invalid_mobile += 1

    for item in matches:
        if not item.included:
            continue
        context.included_orders += 1
        if not item.matched and not item.suspicious_added:
            context.unmatched += 1
        key = (normalize_header(item.store), normalize_header(item.operator))
        summary[key]["应添加数量"] += 1
        summary[key]["实际添加"] += int(item.matched)
        summary[key]["合格数"] += int(item.qualified)
        summary[key]["疑似添加"] += int(item.suspicious_added)
        summary[key]["待人工确认"] += int(item.pending_confirmation)

    return matches, summary, order_date_text, context


def find_stats_header_row(ws) -> tuple[int, dict[str, int]]:
    required = {"员工姓名", "应添加数量", "实际添加", "合格数"}
    for row_idx in range(1, min(ws.max_row, 30) + 1):
        values = [normalize_header(ws.cell(row_idx, col_idx).value) for col_idx in range(1, ws.max_column + 1)]
        if required.issubset(set(values)):
            return row_idx, {value: idx + 1 for idx, value in enumerate(values) if value}
    raise ValueError("统计表里找不到包含“员工姓名/应添加数量/实际添加/合格数”的表头行")


def extract_employee_names(ws) -> set[str]:
    header_row, columns = find_stats_header_row(ws)
    operator_col = columns["员工姓名"]
    employees = set()
    for row_idx in range(header_row + 1, ws.max_row + 1):
        name = normalize_header(ws.cell(row_idx, operator_col).value)
        if name and name != "合计":
            employees.add(name)
    return employees


def set_rate_formula(ws, row_idx: int, rate_col: int, numerator_col: int, denominator_col: int) -> None:
    numerator = f"{get_column_letter(numerator_col)}{row_idx}"
    denominator = f"{get_column_letter(denominator_col)}{row_idx}"
    ws.cell(row_idx, rate_col).value = f"=IFERROR({numerator}/{denominator},0)"


def update_stats_sheet(ws, summary: dict[tuple[str, str], dict[str, int]], order_date: str) -> None:
    header_row, columns = find_stats_header_row(ws)
    date_col = columns.get("日期")
    store_col = columns.get("门店")
    operator_col = columns["员工姓名"]
    need_col = columns["应添加数量"]
    actual_col = columns["实际添加"]
    actual_rate_col = columns.get("添加率")
    qualified_col = columns["合格数"]
    qualified_rate_col = columns.get("合格率")

    if order_date and date_col:
        ws.cell(header_row + 1, date_col).value = order_date

    block_start = header_row + 1
    last_store = ""

    for row_idx in range(header_row + 1, ws.max_row + 1):
        store = normalize_header(ws.cell(row_idx, store_col).value) if store_col else ""
        operator = normalize_header(ws.cell(row_idx, operator_col).value)
        if store:
            last_store = store

        if store == "合计":
            if row_idx > block_start:
                for col in (need_col, actual_col, qualified_col):
                    letter = get_column_letter(col)
                    ws.cell(row_idx, col).value = f"=SUM({letter}{block_start}:{letter}{row_idx - 1})"
                if actual_rate_col:
                    set_rate_formula(ws, row_idx, actual_rate_col, actual_col, need_col)
                if qualified_rate_col:
                    set_rate_formula(ws, row_idx, qualified_rate_col, qualified_col, need_col)
            block_start = row_idx + 1
            continue

        if not operator:
            continue

        values = summary.get((last_store, operator))
        values = values or {"应添加数量": 0, "实际添加": 0, "合格数": 0}
        ws.cell(row_idx, need_col).value = values["应添加数量"]
        ws.cell(row_idx, actual_col).value = values["实际添加"]
        ws.cell(row_idx, qualified_col).value = values["合格数"]
        if actual_rate_col:
            set_rate_formula(ws, row_idx, actual_rate_col, actual_col, need_col)
        if qualified_rate_col:
            set_rate_formula(ws, row_idx, qualified_rate_col, qualified_col, need_col)


def clear_sheet_if_exists(wb, sheet_name: str) -> None:
    if sheet_name in wb.sheetnames:
        wb.remove(wb[sheet_name])


def style_header(ws, row_idx: int, max_col: int) -> None:
    fill = PatternFill("solid", fgColor="D9EAF7")
    for col_idx in range(1, max_col + 1):
        cell = ws.cell(row_idx, col_idx)
        cell.font = Font(bold=True)
        cell.fill = fill
        cell.alignment = Alignment(horizontal="center", vertical="center")


def autofit(ws, max_width: int = 28) -> None:
    for col_idx in range(1, ws.max_column + 1):
        letter = get_column_letter(col_idx)
        longest = 8
        for row_idx in range(1, ws.max_row + 1):
            longest = max(longest, len(cell_text(ws.cell(row_idx, col_idx).value)))
        ws.column_dimensions[letter].width = min(longest + 2, max_width)


def add_detail_sheets(
    wb,
    matches: list[OrderMatch],
    summary: dict[tuple[str, str], dict[str, int]],
    context: StatsContext,
) -> None:
    clear_sheet_if_exists(wb, DETAIL_SHEET)
    clear_sheet_if_exists(wb, SUMMARY_SHEET)
    clear_sheet_if_exists(wb, ISSUE_SHEET)

    detail = wb.create_sheet(DETAIL_SHEET)
    detail_headers = [
        "订单号",
        "门店",
        "取车操作人",
        "客户姓名",
        "取车地址",
        "订单手机号",
        "是否计入应添加",
        "排除原因",
        "是否实际添加",
        "是否合格",
        "是否疑似添加",
        "待人工确认",
        "是否人工确认",
        "匹配方式",
        "匹配置信度",
        "是否疑似匹配",
        "SCRM联系人名称",
        "SCRM电话",
        "SCRM获取联系人时间",
        "SCRM跟进人",
        "SCRM创建人",
        "SCRM行号",
        "说明",
    ]
    detail.append(detail_headers)
    for item in matches:
        if not item.included:
            note = "已排除，不计入应添加/实际添加/合格数"
        elif item.suspicious_added and item.pending_confirmation:
            note = "疑似匹配，需人工确认；默认不计入实际添加/合格数"
        elif item.matched:
            note = "计入应添加，已匹配当天新增SCRM记录"
        else:
            note = "计入应添加，但未匹配到当天新增SCRM记录"
        detail.append(
            [
                item.order_no,
                item.store,
                item.operator,
                item.customer_name,
                item.pickup_address,
                item.order_phone,
                "是" if item.included else "否",
                item.exclusion_reason,
                "是" if item.matched else "否",
                "是" if item.qualified else "否",
                "是" if item.suspicious_added else "否",
                "是" if item.pending_confirmation else "否",
                "是" if item.manual_confirmed else "否",
                item.match_type,
                item.confidence,
                "是" if item.suspicious else "否",
                item.scrm_contact_name,
                item.scrm_phone,
                item.scrm_acquired_at,
                item.scrm_owner,
                item.scrm_creator,
                item.scrm_row_number or "",
                note,
            ]
        )
    style_header(detail, 1, len(detail_headers))
    detail.freeze_panes = "A2"
    detail.auto_filter.ref = detail.dimensions
    autofit(detail)

    summary_ws = wb.create_sheet(SUMMARY_SHEET)
    summary_headers = ["门店", "取车操作人", "应添加数量", "实际添加", "添加率", "合格数", "合格率", "疑似添加", "待人工确认"]
    summary_ws.append(summary_headers)
    for (store, operator), values in sorted(summary.items()):
        need = values["应添加数量"]
        actual = values["实际添加"]
        qualified = values["合格数"]
        summary_ws.append(
            [
                store,
                operator,
                need,
                actual,
                actual / need if need else 0,
                qualified,
                qualified / need if need else 0,
                values.get("疑似添加", 0),
                values.get("待人工确认", 0),
            ]
        )
    style_header(summary_ws, 1, len(summary_headers))
    for row in range(2, summary_ws.max_row + 1):
        summary_ws.cell(row, 5).number_format = "0.0%"
        summary_ws.cell(row, 7).number_format = "0.0%"
    summary_ws.freeze_panes = "A2"
    summary_ws.auto_filter.ref = summary_ws.dimensions
    autofit(summary_ws)

    issue_ws = wb.create_sheet(ISSUE_SHEET)
    issue_ws.append(["项目", "数量"])
    issue_rows = [
        ("总订单数", context.total_orders),
        ("计入应添加订单数", context.included_orders),
        ("历史客户排除数", context.historical_excluded),
        ("员工本人订单排除数", context.employee_excluded),
        ("取车地址排除数", context.address_excluded),
        ("非统计日期排除数", context.non_stats_date_excluded),
        ("精确匹配数", context.exact_matches),
        ("包含匹配数", context.contains_matches),
        ("疑似匹配数", context.suspicious_matches),
        ("未匹配数", context.unmatched),
        ("无有效手机号数", context.invalid_mobile),
        ("SCRM时间为空/无法解析数量", context.scrm_time_invalid),
        ("订单员工不在统计表数量", context.operator_not_in_stats),
    ]
    for row in issue_rows:
        issue_ws.append(row)
    style_header(issue_ws, 1, 2)
    autofit(issue_ws)


def make_default_output(template_path: Path, report_mode: str = "boss") -> Path:
    output_dir = Path.cwd() / "outputs"
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    suffix = "上级版" if report_mode == "boss" else "内部核对版"
    return output_dir / f"{template_path.stem}_{suffix}_{timestamp}{template_path.suffix}"


def run(
    order_path: Path,
    added_path: Path,
    template_path: Path,
    output_path: Path | None,
    sheet_name: str | None,
    excluded_pickup_address_keywords: Iterable[str] | None = None,
    report_mode: str = "boss",
    count_suspicious: bool = False,
    config_path: Path | None = None,
    stats_date: date | None = None,
) -> Path:
    for path in (order_path, added_path, template_path):
        if not path.exists():
            raise FileNotFoundError(path)

    if report_mode not in {"boss", "internal"}:
        raise ValueError("--report-mode 只能是 boss 或 internal")

    config = read_config(config_path)
    output_path = output_path or make_default_output(template_path, report_mode)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    shutil.copy2(template_path, output_path)
    os.chmod(output_path, 0o666)

    wb = openpyxl.load_workbook(output_path)
    if sheet_name:
        if sheet_name not in wb.sheetnames:
            raise ValueError(
                f"统计模板里没有名为「{sheet_name}」的工作表。"
                f"请把界面上的「要更新的 sheet」改成下列之一，或清空以更新第一个：{'、'.join(wb.sheetnames)}"
            )
        ws = wb[sheet_name]
    else:
        ws = wb.worksheets[0]
    employee_names = extract_employee_names(ws) | config.employee_names
    excluded_keywords = list(EXCLUDED_PICKUP_ADDRESS_KEYWORDS)
    excluded_keywords.extend(excluded_pickup_address_keywords or [])
    excluded_keywords.extend(config.excluded_pickup_address_keywords)
    matches, summary, order_date, context = build_matches(
        order_path,
        added_path,
        employee_names,
        excluded_keywords,
        config.manual_matches,
        stats_date,
        count_suspicious,
    )
    update_stats_sheet(ws, summary, order_date)
    if report_mode == "internal":
        add_detail_sheets(wb, matches, summary, context)
    else:
        clear_sheet_if_exists(wb, DETAIL_SHEET)
        clear_sheet_if_exists(wb, SUMMARY_SHEET)
        clear_sheet_if_exists(wb, ISSUE_SHEET)
    wb.save(output_path)
    return output_path


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="根据 ERP 订单表和 SCRM 已添加表，更新企业微信添加统计表。")
    parser.add_argument("--orders", required=True, help="ERP 导出的当天订单详情 xlsx")
    parser.add_argument("--added", required=True, help="SCRM 导出的全部已添加 xlsx")
    parser.add_argument("--template", required=True, help="企业微信添加统计模板 xlsx")
    parser.add_argument("--output", help="输出文件路径；不填则自动保存到 outputs 文件夹")
    parser.add_argument("--sheet", help="要更新的统计表 sheet 名；不填则更新第一个 sheet")
    parser.add_argument("--report-mode", choices=["boss", "internal"], default="boss", help="boss=上级版，不新增sheet；internal=内部核对版，新增明细sheet。")
    parser.add_argument("--count-suspicious", action="store_true", help="显式传入后，疑似匹配才计入实际添加和合格数。")
    parser.add_argument("--date", help="统计日期，格式 YYYY-MM-DD；不填则从订单表自动识别。")
    parser.add_argument("--config", help="配置文件 xlsx，可包含 排除地址、员工名单、人工匹配 sheet。")
    parser.add_argument(
        "--exclude-pickup-address-keyword",
        action="append",
        default=[],
        help="取车地址排除关键词，可重复传入多个。",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    output = run(
        order_path=Path(args.orders),
        added_path=Path(args.added),
        template_path=Path(args.template),
        output_path=Path(args.output) if args.output else None,
        sheet_name=args.sheet,
        excluded_pickup_address_keywords=args.exclude_pickup_address_keyword or EXCLUDED_PICKUP_ADDRESS_KEYWORDS,
        report_mode=args.report_mode,
        count_suspicious=args.count_suspicious,
        config_path=Path(args.config) if args.config else None,
        stats_date=parse_stats_date_arg(args.date),
    )
    print(f"已生成：{output}")


if __name__ == "__main__":
    main()
