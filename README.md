# 📊 SAP PDD Processor

A desktop application developed in Python to automate the preparation of standardized credit risk datasets from SAP financial exports.

The application combines accounting information, template workbooks and cash flow references into a single Excel file while preserving formulas, formatting and business logic.

---

## Features

- Import SAP Excel exports
- Import reference workbook
- Import cash flow workbook
- Automatic column mapping
- Formula replication
- Dynamic workbook references
- Excel formatting preservation
- Automatic reference date generation
- Desktop graphical interface

---

## Technologies

- Python
- OpenPyXL
- Tkinter
- Excel Automation

---

## Workflow

```

Reference Workbook
↓
SAP Export
↓
Cash Flow Workbook
↓
Column Mapping
↓
Formula Replication
↓
Reference Update
↓
Formatted Output Workbook

```

---

## Main Components

### User Interface

- File selection
- Reference month input
- One-click processing

### Processing Engine

- Column mapping
- Excel formatting replication
- Formula translation
- Dynamic workbook references
- Reference date generation

---

## Business Logic

The application automatically:

- Maps SAP fields into a standardized template
- Preserves workbook formatting
- Replicates Excel formulas
- Updates external workbook references
- Calculates the reference month
- Generates a ready-to-use financial dataset

---

## Output

The generated workbook contains:

- Standardized financial records
- Updated formulas
- Preserved formatting
- Dynamic cash flow references
- Complete credit risk dataset

---

## Future Improvements

- Batch processing
- Logging system
- Configuration file
- Support for multiple SAP layouts
- Performance optimization for large datasets

---

## License

MIT
