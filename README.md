# Simple Penalty Scoring

Automated helper for scoring submission penalty items from submitted report, originality, Turnitin, and timestamp files.

The script reads submission folders under `
downloads/row_*`, checks the configured penalty criteria, applies documented manual overrides, and writes:

- `output/penalties_scoring_checked.xlsx`
- `output/audit_report.md`

Manual review notes and evidence are kept in `output/check_item_verification.md` and `output/rendered_checks/`.

## Setup

```bash
python -m venv venv
source venv/bin/activate
pip install -r requirements.txt
```

## Usage

Place submissions in this structure:

```text
stockquest_downloads/
  row_1/
    report.pdf
    turnitin.pdf
    surat_pernyataan_orisinalitas.pdf
    timestamp.txt
```

Then run:

```bash
python check.py
```

The deadline, valid tickers, penalty columns, team names, and manual overrides are configured near the top of `check.py`.

## Notes

Some checks are intentionally conservative and may output `CHECK` when PDF extraction cannot prove the requirement, especially for alignment, line spacing, cover template usage, and embedded font metadata.

