# EDI 834 Generator (HIPAA 5010)

This repository contains a Python CLI that reads enrollment data from Excel and generates an ANSI X12 834 benefit enrollment file aligned to the 005010X220A1 implementation guide structure.

## Features

- Reads source data from a provided directory (`.xlsx`).
- Supports required fields and common aliases:
  - Sender ID, Receiver ID, Group, Plan, Product, SSN
  - INS details (subscriber/dependent, relationship code, maintenance type/reason)
  - Address details (N3, N4), DOB (DMG), Eligibility date (DTP*348)
  - Provider loop fields (2310)
- Generates envelope and transaction loops including:
  - 1000A/1000B (Sponsor/Payer)
  - 2000 (INS)
  - 2100A/2100B/2100C (member name/address/demographic)
  - 2310 (provider info)
- Fills missing fields with defaults and logs warnings.
- Runs lightweight SNIP level 1-2 style checks (structure/control checks).

## Setup

```bash
python --version
```

The script is stdlib-only and does not require third-party package installation.

## Usage

```bash
python generate_edi834.py \
  --input-dir /path/to/inbound \
  --input-file members.xlsx \
  --sheet 0 \
  --output output/benefit_enrollment_834.edi \
  --log output/edi834_generation.log
```

If `--input-file` is omitted, the script uses the first Excel file found in `--input-dir`.

## Input column names

The script accepts friendly aliases and maps them to canonical fields. Examples:

- `Sender ID`, `sender_id`
- `Receiver ID`, `receiver_id`
- `Insurance indicator`, `ins_indicator`
- `Relationship Code`, `Maintenance Type`, `Maintenance Reason`
- `Address1`, `Address2`, `City`, `State`, `ZIP`
- `DOB`, `Eligibility Date`
- `Subscriber or Dependent`

## Validation notes

- Includes built-in checks for:
  - required segment presence
  - ST/SE control number matching
  - INS count consistency
- For full HIPAA/SNIP level 3-7 validation, run the output through a certified external validator.
