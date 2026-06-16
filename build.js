const fs = require('fs');
const path = require('path');

try {
  console.log("Iniciando build do Gerador GNRE...");

  const srcDir = path.join(__dirname, 'src');
  const libDir = path.join(__dirname, 'lib');
  const outPath = path.join(__dirname, 'gerador_gnre.html');

  // Ler os arquivos originais
  let html = fs.readFileSync(path.join(srcDir, 'index.html'), 'utf8');
  const css = fs.readFileSync(path.join(srcDir, 'styles.css'), 'utf8');
  const xlsx = fs.readFileSync(path.join(libDir, 'xlsx.full.min.js'), 'utf8');
  const app = fs.readFileSync(path.join(srcDir, 'app.js'), 'utf8');

  // Injetar o CSS
  console.log("Injetando estilos CSS...");
  html = html.replace('<link rel="stylesheet" href="styles.css">', () => `<style>\n${css}\n</style>`);

  // Injetar as bibliotecas
  console.log("Injetando biblioteca SheetJS...");
  html = html.replace('<script src="../lib/xlsx.full.min.js"></script>', () => `<script>\n${xlsx}\n</script>`);

  // Injetar o código da aplicação
  console.log("Injetando código da aplicação...");
  html = html.replace('<script src="app.js"></script>', () => `<script>\n${app}\n</script>`);

  // Gravar arquivo compilado na raiz
  fs.writeFileSync(outPath, html, 'utf8');
  console.log(`Sucesso! Arquivo compilado gerado em: ${outPath} (${(fs.statSync(outPath).size / 1024).toFixed(1)} KB)`);
} catch (err) {
  console.error("Erro durante o build:", err.message);
  process.exit(1);
}
