# HRVBP-HyperNet — Participant Index Scorer

Computes PSS-10 stress, PSQI sleep, and a provisional nutrition index for every
participant in a Google Form response export.

## Structure

```
hrvbp-participant-scorer/
├── README.md
├── web/
│   └── index.html              standalone browser tool — upload xlsx, view results, download xlsx
├── python/
│   └── batch_score_participants.py   command-line version, same scoring logic
└── docs/
    └── scoring_reference.md    condition values / cutoffs used by both versions
```

## Usage

### Web tool (no install needed)
Open `web/index.html` directly in any browser (double-click it). Drop in the
participant response `.xlsx`, review the table, search by participant ID, and
download the results as `.xlsx`. Runs entirely client-side — nothing is uploaded.

### Python script
```bash
pip install openpyxl
python python/batch_score_participants.py
```
Edit the `SRC` path at the top of the script to point at your response file.
Writes `participant_health_indices.xlsx` next to wherever you set `OUT`.

## Notes

- Both versions use identical scoring logic (see `docs/scoring_reference.md`).
- The nutrition index is provisional — the source data has no fruit/vegetable
  columns, so it scores discretionary-food frequency vs. protein-quality food
  frequency instead. Swap in the real formula once the nutrition paper is available.
- Column detection for PSS/PSQI is header-text based (`PSS Q1.`, `PSQI Q2.`, etc.),
  so it tolerates the sheet's columns moving around, as long as headers keep this
  wording. Food/FFQ columns are auto-detected by matching their answer values
  against the 9 standard FFQ frequency bands.
