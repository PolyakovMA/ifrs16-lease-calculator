# IFRS 16 Lease Calculator

A project to calculate lease liabilities and finance expenses according to **IFRS 16**.

## Features
- Reads payment schedules from Excel files.
- Calculates discounted payment amounts.
- Determines short-term and long-term lease liabilities for a given date.
- Computes finance expenses for the period.
- Generates an Excel report wivth schedules and adjustments for all contracts.
- Logs invalid contracts separately.

## How to Run

1. Install dependencies:
```bash
pip install -r requirements.txt
```

2. Prepare the input Excel file:
- `Rates` sheet with monthly interest rates.
- Other sheets represent contracts, each with columns: `Date`, `Payment`, `Counterparty`, `Contract` 
as showed in `Data\IFRS_16.xlsx`.

3. Run the script
```bash
python IFRS_16.py
```

4. Script input parameters:
- input_file — path to the Excel file with schedules.
- output — path to save the resulting Excel.
- start_date — calculation start date (DD.MM.YYYY).
- adj_date — adjustment date (DD.MM.YYYY).

## Project Structure
```arduino
IFRS16_Lease_Calculator/
├── IFRS_16.py           # main calculation script
├── requirements.txt     # project dependencies
├── README.md            # project description
└── data/
    ├── IFRS_16.xlsx
    └── Output_example.xlsx
```

## Dependencies
- pandas >= 2.0
- numpy >= 1.24
- openpyxl >= 3.1

## Output Example

The output is an Excel file consisting of two sheets:

1. **Chart** — contains all discounted payment schedules and calculated obligations for each contract.  
2. **Invalid_contracts** — lists contracts that do not fall within the `adj_date` range.
