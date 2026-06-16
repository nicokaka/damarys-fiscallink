# Damarys FiscalLink

Damarys FiscalLink is an offline-ready, client-side Single Page Application (SPA) utility designed to parse Excel financial spreadsheets and format tax data for Brazilian SPED and GNRE (Guia Nacional de Recolhimento de Tributos Estaduais) imports.

Developed to automate repetitive accounting workflows, this utility reduces manual data entry and human typing errors by **approximately 80%**.

---

## 🚀 Key Features

* **Drag-and-Drop Excel Parser**: Powered by a lightweight, client-side integration of SheetJS to read binary sheets directly in the browser (zero server-side processing, ensuring 100% data privacy).
* **Dual Parameter Configuration**: Fully configurable input settings allowing users to customize Registro codes, Imposto codes, and DIG settings independently for both consolidated and individual states.
* **Automatic Tax Consolidation**:
  * Implements dynamic tax combining for specific Brazilian states (`AP, AM, BA, ES, MG, PR, RJ, SP`).
  * Merges DIFAL (Diferencial de Alíquota) and FCP (Fundo de Combate à Pobreza) into a single line, summing their values in the main amount field.
  * Correctly formats the layout to position individual FCP amounts in the 9th field (the standard NF field).
* **Data Preview Grid**: Displays an interactive preview table of parsed Excel data showing statuses (Paid vs. Pending) and raw values before generating the final text rows.
* **Robust Clipboard Integration**: Implements secure-context clipboards with programmatic text-area fallbacks to guarantee copy-to-clipboard functionality works seamlessly even when running offline via local `file:///` protocols.
* **Premium Themeable UI**: Sleek, modern Dark/Light mode theme system with responsive layouts optimized to stack input fields elegantly on mobile and tablet screens.

---

## 🛠️ Project Structure

The project is modularized to ensure code legibility and ease of maintenance:

* `src/index.html`: Defines the layout structure, inputs, and components.
* `src/styles.css`: Contains CSS variables, glassmorphic layout tokens, and dark/light mode classes.
* `src/app.js`: Core business logic, spreadsheet mapping, normalisation algorithms, and validation checks.
* `lib/xlsx.full.min.js`: The SheetJS binary parsing library.
* `build.js`: A lightweight Node.js script that compiles, inlines, and bundles the HTML, CSS, and SheetJS library into a single self-contained file.
* `Instrucoes_de_Uso.txt`: Manual for end-users explaining setup and workflows (in Portuguese).

---

## 📦 How to Build

To compile the modular source files into the final self-contained HTML page:

1. Clone the repository.
2. Run the Node.js compiler:
   ```bash
   node build.js
   ```
3. The compiled and bundled standalone file will be generated in the root directory as `gerador_gnre.html`.

---

## 🖥️ How to Use

1. Double-click `gerador_gnre.html` to open it in any modern web browser.
2. Enter the Competência (period) and customize the Registro/DIG codes as needed.
3. Drag and drop your Apuração Excel spreadsheet into the upload zone.
4. Verify the imported rows in the **Preview Grid**.
5. Click **Gerar Linhas** to generate the formatted strings grouped by state, ready for import.
