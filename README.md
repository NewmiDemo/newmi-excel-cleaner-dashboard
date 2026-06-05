# Newmi Data Cleaner MVP - Phase 1

This is the production-ready MVP for the **Newmi Data Cleaner** web application. It operates entirely locally in the browser to ingest 5 source Excel sheets, perform advanced simultaneous row explosions and column cleaning, validate the processed outputs against strict fidelity metrics, and download the unified workbook `Cleaned_Output.xlsx`.

---

## ⚡ Tech Stack & Architecture
1. **Core Framework**: React 18 + Vite (configured for rapid SPA performance).
2. **Spreadsheet Ingestion**: SheetJS (`xlsx`) for highly compatible in-browser binary Excel parsing.
3. **High-Fidelity Exporter**: `ExcelJS` to programmatically build a styled multi-sheet workbook `Cleaned_Output.xlsx` complete with column auto-widths, colored headings, and thin borders.
4. **Data Security**: 100% Client-side. File data never leaves your computer.

---

## 🚀 How to Run Locally

### 1. Install Dependencies
Navigate to the project root directory in your terminal and run:
```bash
npm install
```

### 2. Run the Development Server
Start the local server. The page will automatically open at [http://localhost:3000](http://localhost:3000) (as configured in `vite.config.js`):
```bash
npm run dev
```

### 3. Build for Production
To package the single-page application into an optimized static bundle (stored inside the `/dist` folder):
```bash
npm run build
```

---

## 🧪 Testing with Mock Data
To verify the complex row explosion rules immediately, a set of 5 sample Excel files has been pre-generated for you under the `/mock_data` folder:
* **Slot 1 (Sheet1)**: `mock_sheet1_consultations.xlsx`
* **Slot 2 (Sheet2)**: `mock_sheet2_groupsessions.xlsx`
* **Slot 3 (Sheet3)**: `mock_sheet3_profiles1.xlsx`
* **Slot 4 (Sheet4)**: `mock_sheet4_laborders.xlsx`
* **Slot 5 (Sheet5)**: `mock_sheet5_profiles2.xlsx`

Simply drag and drop these 5 files onto the upload area in your browser to view the validation counts and live tabular grid previews!
