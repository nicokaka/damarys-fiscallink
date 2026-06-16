# Damarys FiscalLink

Damarys FiscalLink is an offline-first, client-side utility designed to parse financial Excel spreadsheets and generate formatted import lines for GNRE (Guia Nacional de Recolhimento de Tributos Estaduais) systems.

It was built to automate repetitive tax compliance workflows for pharmaceutical distribution, cutting manual data entry by **~80%** while ensuring absolute data privacy by processing all spreadsheet binaries locally in the browser.

---

## 🎯 The Problem & The Solution

* **The Challenge**: Brazilian regional tax regulations require combining DIFAL (Diferencial de Alíquota) and FCP (Fundo de Combate à Pobreza) into a single consolidated layout for specific states (`AP, AM, BA, ES, MG, PR, RJ, SP`), while maintaining individual note-by-note records for others. Manually sorting, calculating, and typing these records is slow and error-prone.
* **The Solution**: A single-page web utility that runs 100% client-side. It ingests Excel reports, dynamically maps and handles shifted/merged spreadsheet columns, applies the state-specific consolidation rules, and outputs copy-ready pipe-delimited lines that match the GNRE validator requirements.

---

## ⚡ Technical Architecture

### 1. In-Browser Spreadsheet Parsing
The tool uses a lightweight client-side integration of **SheetJS** (`xlsx.full.min.js`). Because parsing is handled entirely within the browser sandbox, **no financial data is ever transmitted to an external server**. This satisfies strict data governance and confidentiality policies.

### 2. Tax Consolidation Engine
* **Consolidated States**: Generates a single line per state with DIG `000`. If FCP exists (e.g. Rio de Janeiro), the engine adds the FCP amount to the DIFAL total (3rd field) and injects the individual FCP value into the 9th field (the standard NF field), omitting separate FCP lines.
* **Individual States**: Generates note-by-note lines with standard DIG codes (`003` for DIFAL, `005` for FCP) and retains the NF number in the 9th field.
* **Resilience**: The parser includes a shift-detection mechanism (`parseNumberRobust`) to handle Excel layout variations, merged cells, and different number formats (comma vs. dot decimals).

### 3. Offline Clipboard Fallback
To ensure the copy buttons work on local `file:///` protocols (where modern browser `navigator.clipboard` APIs are often blocked due to secure-context restrictions), the utility includes a programmatic fallback that generates temporary text-area elements to execute `document.execCommand('copy')` locally.

### 4. Single-File Bundler
The source code is modularized for clean development. A Node.js compiler script (`build.js`) compiles, minifies, and inlines the HTML, CSS, and the SheetJS library into a single, self-contained HTML file (`gerador_gnre.html`) for the accounting end-user.

---

## 📂 Project Structure

* `src/index.html` – Structural UI layout and inputs.
* `src/styles.css` – CSS variables, theme classes (Dark/Light), and layout styling.
* `src/app.js` – Business logic, spreadsheet parsing, normalisation, and line templates.
* `build.js` – Node.js build script to compile and bundle the standalone app.
* `Instrucoes_de_Uso.txt` – Setup manual for the end-user (in Portuguese).

---

## 🚀 How to Build & Run

1. Clone the repository.
2. Bundle the modular files into the standalone executable:
   ```bash
   node build.js
   ```
3. Open `gerador_gnre.html` in any browser to use the application.
