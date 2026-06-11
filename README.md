# The Project That Refuses to Ship

An opinion piece and supporting quantitative analysis on **Star Citizen** (Cloud Imperium Games, 2012 to present), examining what happens when a software project with a defined start, unique deliverable, and finite funding never actually ends.

## Thesis

Star Citizen satisfies every standard definition of a project. It has subverted the one trait that separates a project from an ongoing operation: a finite end. Cloud Imperium has, whether by accident or by design, turned the act of never finishing into a sustainable business model, dissolving the project-versus-operations boundary. The piece closes on an unresolved question: when the funding never stops, does a project ever have to end?

## Repository layout

```
.
├── README.md
├── requirements.txt                Python build dependencies (pinned)
├── scripts/
│   ├── build_workbook.py           Builds output/star_citizen_analysis.xlsx
│   ├── make_figures.py             Renders output/figures/*.png
│   ├── build_docx.py               Assembles the Word report
│   ├── renumber_refs.py            Re-orders references to IEEE numbered sequence
│   └── audit_check.py             Runs the self-audit checklist
└── output/
    ├── star_citizen_analysis.xlsx  Workbook: every derived number is a live formula
    └── figures/                    fig1–fig7 (PNG)
```

## Reproducing the output

Run from the repository root, in order:

```bash
pip install -r requirements.txt
python scripts/build_workbook.py
python scripts/make_figures.py
python scripts/build_docx.py
```

## Data integrity

- All derived numbers in the workbook are live formulas, not hardcoded values.
- Earned value is run against the 2012 Kickstarter baseline and labelled illustrative throughout — the original plan was never frozen as a real baseline, and that absence is itself the finding.
