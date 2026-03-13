## Backfilling Tool (Client Serial vs System Status)

This web app generates **Final file for backfilling.xlsx** by using:

1. **bACKFILLING RAW FILE** (from client)
2. **Backfilling - CurrentDevice status** (from your system)

The output format now generates all reviewed target sheets in one workbook:

- **DELETE DEVICES**
- **ASN MULTI UOM**
- **Device tracking**
- **Device box status**
- **Device status**
- **WH entry**

### 1. Requirements

- Python 3.10+
- pip

### 2. Setup

```bash
python -m venv .venv
.venv\Scripts\activate
pip install -r requirements.txt
```

### 3. Run

```bash
python app.py
```

Open: http://127.0.0.1:5000/

### 4. Expected input schema

The app validates these required columns.

Raw file (**bACKFILLING RAW FILE**):

- `Serial ID`
- `Current Owner`

Status file (**Backfilling - CurrentDevice status**):

- `SerialID`
- `ItemNo`
- `Status`

Supported upload types: `.xlsx`, `.xls`, `.csv`

### 5. Transformation logic implemented

- Client raw file is treated as the source of truth for SKU and serial details.
- Normalize serial numbers for matching (remove formatting and leading zero padding).
- Build **DELETE DEVICES** from raw rows, excluding only devices whose current system status is NULL/blank.
- Exclude from **DELETE DEVICES** when current status + location code from system file already matches raw status + raw current owner.
- Exclude from the **entire backfilling process** when current status + location code from system file matches raw status + current owner.
- Add raw detail columns into **DELETE DEVICES**: `Current Owner`, `Product`, `Date`, `Type`, `Refurb`, `Warehouse (from shipped)`.
- Build the other five sheets from raw rows enriched with status details and backend-compatible default fields.
- If raw `Status` is `Deployed`, that device is excluded from `ASN MULTI UOM` and `WH entry` only.
- Output workbook contains all six sheets in the same structure as your provided final file.
- DELETE DEVICES excludes rows where system current status is NULL/blank.
- `LotNo` in generated sheets is created as `Lot-DDMMYY` using current date.
- In `Device tracking`, `Device box status`, and `Device status`, `Status` is sourced from the client raw file.
- In `Device tracking` and `Device status`, `Action` is derived from the fixed state-machine mapping using raw `Status` as `NewState`.
- `ActionOn` and `CreatedOn` are generated using current datetime in format `DD-MM-YYYY HH.MM`.
- In `WH entry`, `ZoneCode`, `BinCode`, and `BinTypeCode` are mapped from `LocationCode` using the provided location master.

### 6. Example files location on your machine

Based on your current setup, sample files were reviewed from:

- `C:\Users\rstra\Downloads\bACKFILLING RAW FILE.xlsx`
- `C:\Users\rstra\Downloads\Backfilling - CurrentDevice status.xlsx`
- `C:\Users\rstra\Downloads\Final file for backfilling.xlsx`

