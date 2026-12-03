# ⚡ Antigravity Enterprise Toolkit Pro

**Architected & Developed by:** Om Patel  
**Email:** [ompatel4423@gmail.com](mailto:ompatel4423@gmail.com)  
**Mobile:** +91 9629813371  
**License:** Enterprise Lifetime Edition (100% Offline, Local DPDP Compliant)

---

## 🚀 Overview

The **Antigravity Enterprise Toolkit** is a publication-grade productivity and tax suite designed for corporate finance teams, auditors, accountants, and IT professionals. It brings together a high-precision **Universal PDF-to-Excel engine** (capable of parsing any bank statement or capital gains schedule with 100% mathematical zero-leakage parity) alongside all 30 reverse-engineered tools from the enterprise toolkit suite.

The entire interface is built following modern **Mesa Editorial Design System** (Warm Cream `#F3EEE3`, Deep Ink Black `#111111`, Burnt Orange `#D9541E`) and **taste-skill principles**—featuring a native Windows desktop software window (no terminal console, zero external browser popups), responsive scrollable sidebar navigation, fluid drag-and-drop dropzones, interactive live data table previews, instant metric cards, and zero external cloud dependencies.

---

## 🛠️ Complete Feature Matrix (31 Enterprise Tools)

### 📊 1. Universal PDF to Excel Master Engine
- **Universal Bank Statement Parser:** Strict 5-column clean ledger (`Date`, `Description`, `Debit`, `Credit`, `Balance`) + 7-column master ledger + Automated math reconciliation audit card.
- **Universal Multi-Column Financial Parser:** 21-column mutual fund capital gains statements (ICICI MF, CAMS, Karvy), Demat holdings, brokerage trade books, and multi-line invoices.
- **Deep-Learning Offline OCR Fallback:** RapidOCR deep learning engine for scanned documents, zero cloud API calls.
- **Visuals & Charts Extractor:** Automatically extracts high-resolution embedded charts, company logos, and signature seals.
- **Document Text & Paragraph Parser:** Extracts freeform text paragraphs, articles, contracts, and section headers into structured rows.

### 🏛️ 2. GST Tax & Compliance Suite
- **5-Stage Automated Purchase Register (PR) vs GSTR-2A/2B Reconciler:**
  - Stage 1: Exact 3-Way Match (GSTIN + Invoice No + Date + Tax within tolerance).
  - Stage 2: Exact Invoice Number & Tax Match.
  - Stage 3: Normalized / Fuzzy Invoice Match (stripping `/`, `-`, leading zeros).
  - Stage 4: Probable Tax Match (GSTIN + Tax Amount).
  - Stage 5: Unmatched PR (ITC at risk) & Unmatched Portal records.
- **GSTR JSON to Multi-Sheet Excel Converter:** Converts GSTR-1 and GSTR-2B government JSON dumps into structured Excel tabs (B2B, B2CL, B2CS, CDNR, EXP, AT, HSN, DOCS).
- **Consolidate Monthly GSTR-2A:** Merges 12+ months of GSTR-2A portal downloads into a single master sheet with column alignment.
- **Consolidate Monthly GSTR-2B:** Consolidates monthly GSTR-2B returns with automated ITC eligibility flags.

### 📈 3. Spreadsheet & Excel/CSV Suite
- **Encoding-Safe CSV Merger:** Merges multiple CSV files with auto-detection of encodings (UTF-8, Latin-1, CP1252) and delimiters (comma, semicolon, tab).
- **Combine Multiple Excel Workbooks:** Consolidates the first sheet or matching sheets from dozens of workbooks.
- **Combine All Sheets in a Workbook:** Combines multiple tabs into one master dataset with sheet tag column.
- **Split Excel by Column Value:** Splits master ledger into separate files by State, Vendor, Month, or Branch.
- **Split Excel by Row Count:** Chunks large datasets into batches of N rows.
- **Batch CSV to Modern XLSX Converter:** High-speed format conversion with OpenPyXL auto-formatting.
- **Batch XLSX to CSV Converter:** Extracts all sheets to clean CSV files.
- **Legacy XLS to XLSX Converter:** Converts older Excel 97-2003 `.xls` files into modern `.xlsx`.
- **Mail Merge (Excel to Word DOCX):** Replaces `{{tags}}` in Word templates using records from Excel.
- **Combine Text / Log Files to Excel:** Ingests raw text and server logs into an Excel table.

### 📄 4. PDF Utility Suite
- **Split PDF (5 Modes):** Every single page, custom page ranges (`1-3, 5, 8-12`), chunks of N pages, odd/even split, and cumulative sequences.
- **Duplex-Aware PDF Merger:** Merges multiple PDFs with automatic blank page insertion for odd-page documents to prevent double-sided print misalignment.
- **AES-256 PDF Encryptor:** Password-protects sensitive financial files.
- **PDF Unlocker / Decryptor:** Removes passwords and restrictions from secured PDFs.
- **PDF Page Rotator:** Rotates portrait/landscape pages by 90°, 180°, or 270°.

### 📁 5. File Explorer & Disk Automation
- **Directory Inventory Walker:** Traverses folder trees and outputs full Excel catalog of filenames, paths, sizes, dates, and hashes.
- **Bulk Folder Creator:** Instantly generates nested directory trees from a text list.
- **Bulk File Renamer:** Batch file renaming with prefix, suffix, numbering, find-replace, and date stamps.
- **Smart Auto-Sort:** Automatically organizes messy folders into 14 extension categories (Documents, Spreadsheets, Media, Archives, Code, etc.).
- **Duplicate File Finder:** Scans directories using MD5 hash byte matching, reports duplicates, and calculates reclaimable disk space in Excel.

### 📝 6. Word Document Utilities
- **Word (.docx) Merger:** Consolidates multiple Word documents into a single master document with clean page breaks and preserved formatting.

---

## ⚡ Quick Start

### Option A: Double-Click Launcher (Windows)
Double-click `start_toolkit.bat` or `start_toolkit.ps1` in this folder.  
The application will launch and automatically open your default browser to `http://127.0.0.1:5000`.

### Option B: Command Line
```bash
python run_toolkit.py
```

---

## 🔒 Security & Privacy Guarantee
All operations run strictly on your local machine using Python standard libraries, PyMuPDF, OpenPyXL, and Pandas. **Zero data leaves your computer.** Fully compliant with corporate data protection policies and DPDP regulations.
