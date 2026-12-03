# Makaan.ai — BOQ Generator

A Windows desktop application that converts a room and openings schedule into a preliminary Bill of Quantities (BOQ), with quantity summaries, cost sections and a four-chart dashboard.

## Windows: easiest way to use it

1. Open https://github.com/shaikadnan53-ship-it/Makaan.ai/releases/latest
2. Download **BOQ_Generator_Windows.zip** under Assets.
3. Right-click the ZIP and choose **Extract All**.
4. Double-click **BOQ_Generator.exe** in the extracted folder.
5. Click **Save blank input template**. Fill in the blue cells in Excel and save the workbook.
6. In BOQ Generator, click **Browse**, select the completed workbook, then click **Generate BOQ** and choose where to save the result.

No Python, GitHub account, command prompt or installation is needed to run the Windows application. Windows may display a SmartScreen warning because this independently built application is not code-signed. Only run a copy downloaded from this repository's Releases page.

## Included in the Windows ZIP

- `BOQ_Generator.exe` — standalone Windows desktop application.
- `BOQ_input_template.xlsx` — editable room, openings, settings and rate sheets.
- `Sample_BOQ_output.xlsx` — example output workbook.
- `QUICK_START_README.md` — this guide.

## Developer setup

Requires Python 3.10+.

```bash
python -m pip install -r requirements.txt
python boq_tool.py
```

Generate a workbook from an input template:

```bash
python boq_tool.py BOQ_input_template.xlsx -o BOQ_output.xlsx
```

## Estimating limitations

Rates are illustrative placeholders, not official or current Hyderabad/Telangana SOR/DSR rates. Replace them in the Rates sheet with current rates. Wall lengths, opening quantities and several allowances are approximate and must be checked against dimensioned drawings. RCC frame, foundations and structural design are excluded. Confirm applicable tax treatment for the project. A qualified quantity surveyor/engineer must review and approve the BOQ before tendering, procurement or construction.
