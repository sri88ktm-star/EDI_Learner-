#!/usr/bin/env python3
"""Generate HIPAA 5010 X12 834 enrollment files from an Excel source (.xlsx)."""

from __future__ import annotations

import argparse
import datetime as dt
import logging
import re
import zipfile
from pathlib import Path
from typing import Dict, List, Sequence
from xml.etree import ElementTree as ET

SEG_TERM = "~"
ELEM_SEP = "*"
COMP_SEP = ":"

DEFAULTS: Dict[str, str] = {
    "sender_id": "SENDERID",
    "receiver_id": "RECEIVERID",
    "group": "DEFAULTGRP",
    "plan": "DEFAULTPLAN",
    "product": "HMO",
    "ssn": "000000000",
    "ins_indicator": "Y",
    "relationship_code": "18",
    "maintenance_type": "021",
    "maintenance_reason": "XN",
    "last_name": "UNKNOWN",
    "first_name": "UNKNOWN",
    "middle_name": "",
    "address1": "UNKNOWN ADDRESS",
    "address2": "",
    "city": "UNKNOWN",
    "state": "NA",
    "zip": "00000",
    "dob": "19000101",
    "eligibility_date": dt.date.today().strftime("%Y%m%d"),
    "subscriber_dependent": "Subscriber",
    "phone": "5555555555",
    "email": "unknown@example.com",
    "provider_last_name": "PROVIDER",
    "provider_first_name": "DEFAULT",
    "provider_npi": "9999999999",
}

COLUMN_ALIASES: Dict[str, List[str]] = {
    "sender_id": ["sender id", "sender_id", "submitter_id"],
    "receiver_id": ["receiver id", "receiver_id", "payer_id"],
    "group": ["group", "group id", "group_number"],
    "plan": ["plan", "plan id", "plan_code"],
    "product": ["product", "product_type", "line_of_business"],
    "ssn": ["ssn", "subscriber ssn", "member_ssn"],
    "ins_indicator": ["insurance indicator", "ins_indicator", "subscriber_indicator"],
    "relationship_code": ["relationship code", "relationship_code", "rel_code"],
    "maintenance_type": ["maintenance type", "maintenance_type", "ins03"],
    "maintenance_reason": ["maintenance reason", "maintenance_reason", "ins04"],
    "last_name": ["last name", "lname", "member_last_name"],
    "first_name": ["first name", "fname", "member_first_name"],
    "middle_name": ["middle name", "mname", "member_middle_name"],
    "address1": ["address1", "address 1", "street1"],
    "address2": ["address2", "address 2", "street2"],
    "city": ["city"],
    "state": ["state", "province"],
    "zip": ["zip", "postal", "postal_code"],
    "dob": ["dob", "date of birth", "birth_date"],
    "eligibility_date": ["eligibility date", "eligibility_date", "dtp348"],
    "subscriber_dependent": ["subscriber or dependent", "subscriber_dependent", "member_type"],
    "phone": ["phone", "phone_number"],
    "email": ["email", "email_address"],
    "provider_last_name": ["provider last name", "provider_lname"],
    "provider_first_name": ["provider first name", "provider_fname"],
    "provider_npi": ["provider npi", "npi", "provider_id"],
}


def _strip_ns(tag: str) -> str:
    return tag.split("}", 1)[-1]


def _col_to_idx(col_ref: str) -> int:
    idx = 0
    for ch in col_ref:
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def read_xlsx_rows(path: Path, sheet_ref: str | int = 0) -> List[List[str]]:
    """Read rows from XLSX using stdlib only; returns grid-like list of rows."""
    with zipfile.ZipFile(path) as zf:
        workbook = ET.fromstring(zf.read("xl/workbook.xml"))
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))

        shared: List[str] = []
        if "xl/sharedStrings.xml" in zf.namelist():
            sst = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in sst:
                text = "".join(t.text or "" for t in si.iter() if _strip_ns(t.tag) == "t")
                shared.append(text)

        sheets = [s for s in workbook.iter() if _strip_ns(s.tag) == "sheet"]
        if not sheets:
            raise ValueError("Workbook contains no sheets")

        if isinstance(sheet_ref, int) or str(sheet_ref).isdigit():
            idx = int(sheet_ref)
            if idx < 0 or idx >= len(sheets):
                raise ValueError(f"Sheet index {sheet_ref} out of range")
            chosen = sheets[idx]
        else:
            wanted = str(sheet_ref).strip().lower()
            chosen = next((s for s in sheets if (s.attrib.get("name", "").strip().lower() == wanted)), None)
            if chosen is None:
                raise ValueError(f"Sheet name not found: {sheet_ref}")

        rid = chosen.attrib.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id")
        target = None
        for rel in rels:
            if rel.attrib.get("Id") == rid:
                target = rel.attrib.get("Target")
                break
        if not target:
            raise ValueError("Unable to resolve worksheet relationship target")

        sheet_xml = ET.fromstring(zf.read("xl/" + target))
        sheet_data = next((e for e in sheet_xml.iter() if _strip_ns(e.tag) == "sheetData"), None)
        if sheet_data is None:
            return []

        rows: List[List[str]] = []
        for row in sheet_data:
            if _strip_ns(row.tag) != "row":
                continue
            parsed: Dict[int, str] = {}
            for cell in row:
                if _strip_ns(cell.tag) != "c":
                    continue
                ref = cell.attrib.get("r", "")
                letters = "".join(ch for ch in ref if ch.isalpha())
                col = _col_to_idx(letters) if letters else 0
                ctype = cell.attrib.get("t", "")
                v_node = next((n for n in cell if _strip_ns(n.tag) == "v"), None)
                if v_node is None or v_node.text is None:
                    value = ""
                elif ctype == "s":
                    value = shared[int(v_node.text)] if v_node.text.isdigit() else ""
                else:
                    value = v_node.text
                parsed[col] = value.strip()

            if not parsed:
                continue
            width = max(parsed) + 1
            built = [parsed.get(i, "") for i in range(width)]
            rows.append(built)
        return rows


def canonicalize_headers(headers: Sequence[str]) -> Dict[int, str]:
    alias_lookup = {alias: field for field, aliases in COLUMN_ALIASES.items() for alias in aliases}
    mapping: Dict[int, str] = {}
    for i, h in enumerate(headers):
        normalized = (h or "").strip().lower()
        if normalized in alias_lookup:
            mapping[i] = alias_lookup[normalized]
    return mapping


def normalize_date(value: str, fallback: str, rownum: int, field: str, logger: logging.Logger) -> str:
    digits = "".join(ch for ch in value if ch.isdigit())
    if len(digits) == 8:
        return digits

    for fmt in ("%Y-%m-%d", "%m/%d/%Y", "%m-%d-%Y", "%Y/%m/%d"):
        try:
            return dt.datetime.strptime(value, fmt).strftime("%Y%m%d")
        except ValueError:
            pass

    logger.warning("Row %s invalid %s (%s); defaulting to %s", rownum, field, value, fallback)
    return fallback


def normalize_record(record: Dict[str, str], rownum: int, logger: logging.Logger) -> Dict[str, str]:
    normalized: Dict[str, str] = {}
    for field, default in DEFAULTS.items():
        raw = (record.get(field, "") or "").strip()
        if raw == "":
            logger.warning("Row %s missing %s; defaulting to %s", rownum, field, default)
            raw = default
        normalized[field] = raw

    normalized["ssn"] = re.sub(r"\D", "", normalized["ssn"])[:9].ljust(9, "0")
    normalized["zip"] = re.sub(r"\D", "", normalized["zip"])[:9] or DEFAULTS["zip"]
    normalized["dob"] = normalize_date(normalized["dob"], DEFAULTS["dob"], rownum, "dob", logger)
    normalized["eligibility_date"] = normalize_date(
        normalized["eligibility_date"], DEFAULTS["eligibility_date"], rownum, "eligibility_date", logger
    )

    if normalized["subscriber_dependent"].lower().startswith("dep"):
        normalized["ins_indicator"] = "N"

    return normalized


def to_records(rows: List[List[str]], logger: logging.Logger) -> List[Dict[str, str]]:
    if not rows:
        raise ValueError("Input sheet has no rows")
    header = rows[0]
    mapping = canonicalize_headers(header)
    if not mapping:
        logger.warning("No known headers found; defaults will be used for all fields")

    records: List[Dict[str, str]] = []
    for i, row in enumerate(rows[1:], start=2):
        rec: Dict[str, str] = {}
        for idx, field in mapping.items():
            rec[field] = row[idx] if idx < len(row) else ""
        records.append(normalize_record(rec, i, logger))
    if not records:
        raise ValueError("Input sheet has headers but no member rows")
    return records


def seg(*elements: str) -> str:
    return ELEM_SEP.join(elements) + SEG_TERM


def run_snip_checks(segments: List[str], member_count: int, logger: logging.Logger) -> None:
    mandatory_prefixes = ["ISA", "GS", "ST", "BGN", "INS", "SE", "GE", "IEA"]
    for prefix in mandatory_prefixes:
        if not any(s.startswith(prefix + ELEM_SEP) for s in segments):
            logger.error("SNIP check failed: missing mandatory segment %s", prefix)

    st = next((s for s in segments if s.startswith("ST*")), "")
    se = next((s for s in segments if s.startswith("SE*")), "")
    if st and se and st.split(ELEM_SEP)[2].rstrip(SEG_TERM) != se.split(ELEM_SEP)[2].rstrip(SEG_TERM):
        logger.error("SNIP check failed: ST02 and SE02 mismatch")

    ins_count = sum(1 for s in segments if s.startswith("INS*"))
    if ins_count != member_count:
        logger.error("SNIP check failed: INS count %s != input members %s", ins_count, member_count)

    logger.info("SNIP levels 1-2 checks complete; use a certified validator for levels 3-7.")


def build_transaction(rows: List[Dict[str, str]], logger: logging.Logger) -> str:
    now = dt.datetime.now()
    ctrl = now.strftime("%H%M%S")
    date_yy = now.strftime("%y%m%d")
    date_ccyy = now.strftime("%Y%m%d")
    time_hhmm = now.strftime("%H%M")

    first = rows[0]
    segments: List[str] = [
        seg("ISA", "00", "".ljust(10), "00", "".ljust(10), "ZZ", first["sender_id"].ljust(15), "ZZ", first["receiver_id"].ljust(15), date_yy, time_hhmm, "^", "00501", ctrl.zfill(9), "0", "P", COMP_SEP),
        seg("GS", "BE", first["sender_id"], first["receiver_id"], date_ccyy, time_hhmm, ctrl, "X", "005010X220A1"),
        seg("ST", "834", ctrl),
        seg("BGN", "00", ctrl, date_ccyy, time_hhmm, "", "", "4"),
        seg("REF", "38", first["group"]),
        seg("DTP", "007", "D8", date_ccyy),
        seg("N1", "P5", first["group"], "FI", "999999999"),
        seg("N1", "IN", first["receiver_id"], "FI", "999999998"),
    ]

    for idx, m in enumerate(rows, start=1):
        is_sub = m["ins_indicator"].upper().startswith("Y")
        relationship = "18" if is_sub else m["relationship_code"]

        segments.extend(
            [
                seg("INS", m["ins_indicator"], "", m["maintenance_type"], m["maintenance_reason"], "", "", "", "", "FT"),
                seg("REF", "0F", m["ssn"]),
                seg("NM1", "IL", "1", m["last_name"], m["first_name"], m["middle_name"], "", "", "34", m["ssn"]),
                seg("PER", "IP", m["first_name"], "TE", m["phone"], "EM", m["email"]),
                seg("N3", m["address1"], m["address2"]),
                seg("N4", m["city"], m["state"], m["zip"]),
                seg("DMG", "D8", m["dob"], "U"),
                seg("HD", "030", "", m["plan"], m["product"], relationship),
                seg("DTP", "348", "D8", m["eligibility_date"]),
                seg("LX", str(idx)),
                seg("NM1", "P3", "1", m["provider_last_name"], m["provider_first_name"], "", "", "", "XX", m["provider_npi"]),
            ]
        )

    segments.append(seg("SE", str(len(segments) + 1), ctrl))
    segments.extend([seg("GE", "1", ctrl), seg("IEA", "1", ctrl.zfill(9))])

    run_snip_checks(segments, len(rows), logger)
    return "".join(segments)


def find_input_file(input_dir: Path, explicit_file: str | None) -> Path:
    if explicit_file:
        candidate = input_dir / explicit_file
        if not candidate.exists():
            raise FileNotFoundError(f"Input file not found: {candidate}")
        return candidate

    candidates = sorted(input_dir.glob("*.xlsx"))
    if not candidates:
        raise FileNotFoundError(f"No .xlsx files found in {input_dir}")
    return candidates[0]


def configure_logging(log_path: Path) -> logging.Logger:
    log_path.parent.mkdir(parents=True, exist_ok=True)
    logger = logging.getLogger("edi834")
    logger.setLevel(logging.INFO)
    logger.handlers.clear()

    formatter = logging.Formatter("%(asctime)s | %(levelname)s | %(message)s")
    file_handler = logging.FileHandler(log_path)
    file_handler.setFormatter(formatter)
    logger.addHandler(file_handler)

    stream_handler = logging.StreamHandler()
    stream_handler.setFormatter(formatter)
    logger.addHandler(stream_handler)
    return logger


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Generate HIPAA 5010 834 EDI file from Excel")
    parser.add_argument("--input-dir", required=True, help="Directory containing source Excel file")
    parser.add_argument("--input-file", help="Specific XLSX file in --input-dir")
    parser.add_argument("--sheet", default="0", help="Worksheet name or zero-based index")
    parser.add_argument("--output", default="output/benefit_enrollment_834.edi", help="Output EDI file path")
    parser.add_argument("--log", default="output/edi834_generation.log", help="Log file path")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    input_dir = Path(args.input_dir).expanduser().resolve()
    output_path = Path(args.output).expanduser().resolve()
    log_path = Path(args.log).expanduser().resolve()
    sheet_ref: str | int = int(args.sheet) if str(args.sheet).isdigit() else args.sheet

    logger = configure_logging(log_path)

    try:
        excel_path = find_input_file(input_dir, args.input_file)
        logger.info("Reading input workbook: %s", excel_path)
        rows = read_xlsx_rows(excel_path, sheet_ref=sheet_ref)
        members = to_records(rows, logger)
        edi = build_transaction(members, logger)

        output_path.parent.mkdir(parents=True, exist_ok=True)
        output_path.write_text(edi, encoding="utf-8")
        logger.info("EDI 834 generated successfully: %s", output_path)
        return 0
    except Exception as exc:
        logger.exception("Failed to generate EDI 834: %s", exc)
        return 1


if __name__ == "__main__":
    raise SystemExit(main())
