// ─── Theme Initialization ────────────────────────────────
    (function () {
      const savedTheme = localStorage.getItem('gnre-theme');
      if (savedTheme) {
        document.documentElement.setAttribute('data-theme', savedTheme);
      } else if (window.matchMedia && window.matchMedia('(prefers-color-scheme: light)').matches) {
        document.documentElement.setAttribute('data-theme', 'light');
      }
    })();

    // ─── State ───────────────────────────────────────────────
    const CONSOLIDATED_STATES = ['AP', 'AM', 'BA', 'ES', 'MG', 'PR', 'RJ', 'SP'];
    let workbook = null;
    let parsedRows = [];
    let parsedFcpRows = [];
    let hasFcp = false;
    let stateOutputData = {};

    // ─── DOM refs ────────────────────────────────────────────
    const themeToggle = document.getElementById('theme-toggle');
    const dropZone = document.getElementById('drop-zone');
    const fileInput = document.getElementById('file-input');
    const fileNameEl = document.getElementById('file-name');
    const fileNameTxt = document.getElementById('file-name-text');
    const btnGenerate = document.getElementById('btn-generate');
    const alertError = document.getElementById('alert-error');
    const alertWarn = document.getElementById('alert-warn');
    const outputArea = document.getElementById('output-area');
    const outputCard = document.getElementById('output-card');
    const statsBar = document.getElementById('stats-bar');
    const previewCard = document.getElementById('preview-card');
    const previewTbl = document.getElementById('preview-table');
    const fcpParamsCard = document.getElementById('fcp-params-card');
    const fcpBadge = document.getElementById('fcp-badge');

    // ─── Theme handler ───────────────────────────────────────
    themeToggle.addEventListener('click', () => {
      const currentTheme = document.documentElement.getAttribute('data-theme') || 'dark';
      const newTheme = currentTheme === 'light' ? 'dark' : 'light';
      document.documentElement.setAttribute('data-theme', newTheme);
      localStorage.setItem('gnre-theme', newTheme);
    });

    // ─── File handling ───────────────────────────────────────
    dropZone.addEventListener('dragover', e => { e.preventDefault(); dropZone.classList.add('drag-over'); });
    dropZone.addEventListener('dragleave', () => dropZone.classList.remove('drag-over'));
    dropZone.addEventListener('drop', e => {
      e.preventDefault();
      dropZone.classList.remove('drag-over');
      const f = e.dataTransfer.files[0];
      if (f) handleFile(f);
    });
    fileInput.addEventListener('change', e => {
      if (e.target.files[0]) handleFile(e.target.files[0]);
    });

    function setLoading(loading, msg) {
      if (loading) {
        dropZone.classList.add('is-loading');
        dropZone.querySelector('.loading-text').textContent = msg || 'Lendo planilha...';
      } else {
        dropZone.classList.remove('is-loading');
      }
    }

    function handleFile(file) {
      clearAlerts();
      fileInput.value = '';
      const ext = file.name.split('.').pop().toLowerCase();
      if (!['xlsx', 'xls'].includes(ext)) {
        showError('Arquivo inválido. Use .xlsx ou .xls');
        return;
      }
      fileNameTxt.textContent = file.name;
      fileNameEl.style.display = 'block';
      setLoading(true, 'Lendo planilha...');

      const reader = new FileReader();
      reader.onload = e => {
        try {
          setLoading(true, 'Processando abas...');
          workbook = XLSX.read(e.target.result, { type: 'array' });
          detectAndParseSheet();
        } catch (err) {
          showError('Erro ao ler o arquivo: ' + err.message);
        } finally {
          setLoading(false);
        }
      };
      reader.onerror = () => {
        showError('Falha ao ler o arquivo. Tente novamente.');
        setLoading(false);
      };
      reader.readAsArrayBuffer(file);
    }

    // ─── Sheet Detection ─────────────────────────────────────
    function detectAndParseSheet() {
      clearAlerts();
      parsedRows = [];
      parsedFcpRows = [];
      hasFcp = false;

      // BUG FIX #3: Reset all UI sections when a new file is loaded
      outputCard.style.display = 'none';
      statsBar.style.display = 'none';
      previewCard.style.display = 'none';
      fcpParamsCard.style.display = 'none';
      fcpBadge.style.display = 'none';
      document.getElementById('output-states-container').innerHTML = '';
      outputArea.textContent = '';
      btnGenerate.disabled = true;

      const badge = document.getElementById('sheet-type-badge');
      badge.style.display = 'none';

      const nameGuias = workbook.SheetNames.find(n => n.trim().toUpperCase() === 'GUIAS');
      const nameIcmss = workbook.SheetNames.find(n => n.trim().toUpperCase() === 'ICMSS');
      const nameFcp = workbook.SheetNames.find(n => n.trim().toUpperCase() === 'FCP');

      if (nameIcmss) {
        showSheetBadge('🔵 Aba ICMSS (ICMS ST) detectada', '#4f7cff');
        parseIcmss(nameIcmss);
        renderPreview();
        btnGenerate.disabled = false;
      } else if (nameGuias) {
        showSheetBadge('🟢 Aba GUIAS (EC 87) detectada', '#22c55e');
        parseGuias(nameGuias);
        if (nameFcp) {
          hasFcp = true;
          fcpBadge.style.display = 'inline-block';
          fcpParamsCard.style.display = 'block';
          parseFcp(nameFcp);
        }
        if (parsedFcpRows.length > 0) {
          hasFcp = true;
          fcpBadge.style.display = 'inline-block';
          fcpParamsCard.style.display = 'block';
        }
        renderPreview();
        btnGenerate.disabled = false;
      } else {
        showError('Nenhuma aba válida encontrada ("GUIAS" ou "ICMSS"). Abas disponíveis: ' + workbook.SheetNames.join(', '));
      }
    }

    function showSheetBadge(text, color) {
      const badge = document.getElementById('sheet-type-badge');
      badge.textContent = text;
      badge.style.color = color;
      badge.style.borderColor = color;
      badge.style.display = 'inline-block';
    }

    // ─── Parse GUIAS sheet ───────────────────────────────────
    function parseGuias(sheetName) {
      const ws = workbook.Sheets[sheetName];
      // Convert to array of arrays (raw)
      const data = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });

      // Find header row: look for a row containing 'COD_NF' or 'VALOR' etc.
      let headerRowIdx = -1;
      let colMap = {};

      for (let r = 0; r < Math.min(10, data.length); r++) {
        const row = data[r];
        if (!row) continue;
        const rowStr = row.map(c => c == null ? '' : String(c).trim().toUpperCase()).join('|');
        if (rowStr.includes('COD_NF') || rowStr.includes('COD_IMPOSTO') || (rowStr.includes('VALOR') && rowStr.includes('NF'))) {
          headerRowIdx = r;
          // Map columns by name
          row.forEach((cell, idx) => {
            if (cell == null) return;
            const name = String(cell).trim().toUpperCase();
            colMap[name] = idx;
          });
          break;
        }
      }

      // If no header found, fallback to fixed columns based on sample analysis:
      // D(3)=NF, F(5)=VALOR, I(8)=COD_IMPOSTO, L(11)=DATA_PAG
      let useFixed = false;
      if (headerRowIdx === -1) {
        showWarn('Cabeçalho padrão não encontrado. Usando posição fixa das colunas (D, F, I, L).');
        headerRowIdx = 2; // 0-indexed row 2 = Excel row 3
        useFixed = true;
      }

      const getCol = (name, fallback) => useFixed ? fallback : (colMap[name] !== undefined ? colMap[name] : fallback);

      const colNF = getCol('COD_NF', 3);      // D
      const colValor = getCol('VALOR', 5);         // F
      const colUF = getCol('COD_UF', 6);           // G
      const colImposto = getCol('COD_IMPOSTO', 8);   // I
      const colDataPag = getCol('DATA PG', 11);       // L  — col L = index 11

      const dataStart = headerRowIdx + 1;

      // Also detect col D index (full NF string like "NF277206") — it's always one col before COD_NF
      // In the raw file: col C(2)=GNRE+num, col D(3)=NF+num
      const colNFfull = 3; // D — always index 3 in this report format

      for (let r = dataStart; r < data.length; r++) {
        const row = data[r];
        if (!row || row.every(c => c == null)) continue; // skip empty rows

        // Try col D first (NF277206 format), fallback to COD_NF col (E)
        let rawNFfull = row[colNFfull];
        const rawNFcode = row[colNF];

        // Determine NF string to use
        let nfStr = null;
        if (rawNFfull != null && /^NF\d+$/i.test(String(rawNFfull).trim())) {
          nfStr = String(rawNFfull).trim().toUpperCase();
        } else if (rawNFcode != null && String(rawNFcode).trim() !== '' && /^\d+$/.test(String(rawNFcode).trim())) {
          nfStr = 'NF' + String(rawNFcode).trim();
        }

        // Skip rows without a valid NF number (e.g. rows with just 'NF' or totals)
        if (!nfStr) continue;

        const rawValor = row[colValor];
        const rawUF = row[colUF];
        const rawDataPg = row[colDataPag]; // col L — already DDMMYYYY string
        const rawImposto = row[colImposto];

        const valor = rawValor != null ? formatValor(rawValor) : '';
        const uf = rawUF != null && String(rawUF).trim() !== '' ? String(rawUF).trim().toUpperCase() : 'OUTROS';
        const dataPag = rawDataPg != null ? formatData(rawDataPg) : '';
        // Clean #N/A and other Excel errors from imposto
        const impostoRaw = rawImposto != null ? String(rawImposto).trim() : '';
        const imposto = impostoRaw.startsWith('#') ? '' : impostoRaw;

        // Skip individual rows for consolidated states
        if (CONSOLIDATED_STATES.includes(uf)) {
          continue;
        }

        parsedRows.push({ nf: nfStr, uf, valor, dataPag, imposto });
      }

      // Scan for summary table
      let summaryHeaderIdx = -1;
      for (let r = 0; r < data.length; r++) {
        const row = data[r];
        if (row && row.length > 2) {
          const val0 = row[0] != null ? String(row[0]).trim().toUpperCase() : '';
          const val2 = row[2] != null ? String(row[2]).trim().toUpperCase() : '';
          if (val0 === 'IE' && val2 === 'UF') {
            summaryHeaderIdx = r;
            break;
          }
        }
      }

      if (summaryHeaderIdx !== -1) {
        // Map columns dynamically
        const headerRow = data[summaryHeaderIdx];
        let colSumUFHeader = -1;
        let colSumDifalHeader = -1;
        let colSumFecopHeader = -1;
        let colSumVencHeader = -1;
        let colSumCodigoHeader = -1;

        headerRow.forEach((cell, idx) => {
          if (cell == null) return;
          const text = String(cell).trim().toUpperCase();
          if (text === 'UF') colSumUFHeader = idx;
          else if (text === 'A PAGAR DIFAL') colSumDifalHeader = idx;
          else if (text === 'A PAGAR FECOP') colSumFecopHeader = idx;
          else if (text === 'VENCIMENTO') colSumVencHeader = idx;
          else if (text === 'CODIGO') colSumCodigoHeader = idx;
        });

        const colSumUF = colSumUFHeader !== -1 ? colSumUFHeader : 2;

        let shift = -1; // Default
        if (colSumDifalHeader !== -1) {
          for (let r = summaryHeaderIdx + 1; r < data.length; r++) {
            const dataRow = data[r];
            if (!dataRow || dataRow.length <= colSumDifalHeader) continue;
            const ufVal = dataRow[colSumUF];
            if (!ufVal || String(ufVal).trim() === '') continue;

            const valAtHeader = dataRow[colSumDifalHeader];
            const valAtShifted = dataRow[colSumDifalHeader - 1];

            const numAtHeader = parseNumberRobust(valAtHeader);
            const numAtShifted = parseNumberRobust(valAtShifted);

            if (numAtHeader > 0) {
              shift = 0;
              break;
            }
            if (numAtShifted > 0) {
              shift = -1;
              break;
            }
          }
        }

        const colSumDifal = colSumDifalHeader !== -1 ? colSumDifalHeader + shift : 8;
        const colSumFecop = colSumFecopHeader !== -1 ? colSumFecopHeader + shift : 9;
        const colSumVenc = colSumVencHeader !== -1 ? colSumVencHeader + shift : 10;
        const colSumCodigo = colSumCodigoHeader !== -1 ? colSumCodigoHeader + shift : 12;

        for (let r = summaryHeaderIdx + 1; r < data.length; r++) {
          const row = data[r];
          if (!row) continue;

          // If we hit another header row, stop parsing to avoid duplicates
          if (row[0] != null && String(row[0]).trim().toUpperCase() === 'IE') {
            break;
          }

          const rawUF = row[colSumUF];
          if (rawUF == null) continue;
          const uf = String(rawUF).trim().toUpperCase();

          if (CONSOLIDATED_STATES.includes(uf)) {
            const rawDifal = row[colSumDifal];
            const rawFecop = row[colSumFecop];
            const rawVenc = row[colSumVenc];
            const rawCodigo = row[colSumCodigo];

            const difalVal = parseNumberRobust(rawDifal);
            const fecopVal = parseNumberRobust(rawFecop);

            const dataPag = rawVenc != null ? formatData(rawVenc) : '';
            const codigo = rawCodigo != null && String(rawCodigo).trim() !== '' && !String(rawCodigo).startsWith('#') ? String(rawCodigo).trim() : '100110';

            if (difalVal > 0 || fecopVal > 0) {
              const totalVal = difalVal + fecopVal;
              if (fecopVal > 0) {
                hasFcp = true;
              }
              parsedRows.push({
                nf: '',
                uf: uf,
                valor: formatValor(totalVal),
                dataPag: dataPag,
                imposto: codigo,
                isConsolidated: true,
                fecopValor: fecopVal > 0 ? formatValor(fecopVal) : ''
              });
            }
          }
        }
      }

      if (parsedRows.length === 0) {
        showError('Nenhuma linha de dados encontrada na aba GUIAS. Verifique o arquivo.');
        return;
      }
    }

    // ─── Parse FCP sheet ─────────────────────────────────────
    function parseFcp(sheetName) {
      const ws = workbook.Sheets[sheetName];
      const data = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });

      const dataStart = 1; // Row 2 (index 1)

      for (let r = dataStart; r < data.length; r++) {
        const row = data[r];
        if (!row || row.every(c => c == null)) continue;

        const rawNFcode = row[1]; // Col B
        let nfStr = null;
        if (rawNFcode != null && String(rawNFcode).trim() !== '' && /^\d+$/.test(String(rawNFcode).trim())) {
          nfStr = 'NF' + String(rawNFcode).trim();
        } else if (rawNFcode != null && /^NF\d+$/i.test(String(rawNFcode).trim())) {
          nfStr = String(rawNFcode).trim().toUpperCase();
        }

        if (!nfStr) continue;

        const rawValor = row[2]; // Col C
        const rawUF = row[3];    // Col D
        const rawEmissao = row[5]; // Col F (fallback date)
        const rawDataPg = row[9];  // Col J (serial date)
        const rawImposto = row[10]; // Col K

        const impostoRaw = rawImposto != null ? String(rawImposto).trim() : '';
        const imposto = impostoRaw && !impostoRaw.startsWith('#') ? impostoRaw : '100129';

        const valor = rawValor != null ? formatValor(rawValor) : '';
        const uf = rawUF != null && String(rawUF).trim() !== '' ? String(rawUF).trim().toUpperCase() : 'OUTROS';

        // Skip individual FCP rows for consolidated states
        if (CONSOLIDATED_STATES.includes(uf)) {
          continue;
        }

        // Data pag logic: Prefer col J (serial), fallback to col F (DD/MM/YYYY)
        let dataPag = '';
        if (rawDataPg != null && rawDataPg !== '') {
          dataPag = formatData(rawDataPg);
        } else if (rawEmissao != null && rawEmissao !== '') {
          dataPag = formatData(rawEmissao);
        }

        parsedFcpRows.push({ nf: nfStr, uf, valor, dataPag, imposto, type: 'FCP' });
      }
    }

    // ─── Parse ICMSS sheet ───────────────────────────────────
    function parseIcmss(sheetName) {
      const ws = workbook.Sheets[sheetName];
      const data = XLSX.utils.sheet_to_json(ws, { header: 1, raw: true, defval: null });

      // In ICMSS, header is on row 1 (index 0).
      // Fixed columns as mapped: F(5)=NF, C(2)=COD_NF, D(3)=VALOR, G(6)=UF, H(7)=IMPOSTO, M(12)=DATA PAG
      const colNFfull = 5; // F
      const colNFcode = 2; // C
      const colValor = 3;  // D
      const colUF = 6;     // G
      const colImposto = 7;// H
      const colDataPag = 12;// M

      const dataStart = 1; // Row 2

      for (let r = dataStart; r < data.length; r++) {
        const row = data[r];
        if (!row || row.every(c => c == null)) continue; // skip empty rows

        let rawNFfull = row[colNFfull];
        const rawNFcode = row[colNFcode];

        let nfStr = null;
        if (rawNFfull != null && /^NF\d+$/i.test(String(rawNFfull).trim())) {
          nfStr = String(rawNFfull).trim().toUpperCase();
        } else if (rawNFcode != null && String(rawNFcode).trim() !== '' && /^\d+$/.test(String(rawNFcode).trim())) {
          nfStr = 'NF' + String(rawNFcode).trim();
        }

        // Skip rows without a valid NF number
        if (!nfStr) continue;

        const rawValor = row[colValor];
        const rawUF = row[colUF];
        const rawDataPg = row[colDataPag];
        const rawImposto = row[colImposto];

        const valor = formatValorIcmss(rawValor);
        const uf = rawUF != null && String(rawUF).trim() !== '' ? String(rawUF).trim().toUpperCase() : 'OUTROS';
        const dataPag = rawDataPg != null ? formatData(rawDataPg) : '';

        const impostoRaw = rawImposto != null ? String(rawImposto).trim() : '';
        const imposto = impostoRaw.startsWith('#') ? '' : impostoRaw;

        parsedRows.push({ nf: nfStr, uf, valor, dataPag, imposto });
      }

      if (parsedRows.length === 0) {
        showError('Nenhuma linha de dados encontrada na aba ICMSS.');
        return;
      }

      renderPreview();
      btnGenerate.disabled = false;
    }

    // ─── Format helpers ──────────────────────────────────────
    function parseNumberRobust(v) {
      if (v == null) return 0;
      if (typeof v === 'number') return isNaN(v) ? 0 : v;
      let s = String(v).trim();
      if (s === '') return 0;
      if (s.includes(',') && s.includes('.')) {
        s = s.replace(/\./g, '').replace(',', '.');
      } else if (s.includes(',')) {
        s = s.replace(',', '.');
      }
      const num = parseFloat(s);
      return isNaN(num) ? 0 : num;
    }

    function formatValor(v) {
      if (v == null || v === '') return '';
      // If it's already a JS number (from XLSX raw:true), just format directly
      if (typeof v === 'number') {
        if (isNaN(v)) return '';
        return v.toFixed(2).replace('.', ',');
      }
      // It's a string — handle Brazilian locale (e.g. "1.234,56") or plain decimal
      let s = String(v).trim();
      if (s === '') return '';
      // If it has both dot and comma, treat dot as thousand separator
      if (s.includes(',') && s.includes('.')) {
        s = s.replace(/\./g, '').replace(',', '.');
      } else if (s.includes(',')) {
        // Only comma — treat as decimal separator (Brazilian "89,05")
        s = s.replace(',', '.');
      }
      // Otherwise treat as plain float string (e.g. "89.05")
      const num = parseFloat(s);
      if (isNaN(num)) return '';
      return num.toFixed(2).replace('.', ',');
    }

    function formatValorIcmss(v) {
      if (v == null || v === '') return '';
      if (typeof v === 'number') {
        if (isNaN(v)) return '';
        return v.toFixed(2).replace('.', ',');
      }
      let s = String(v).trim();
      if (s === '') return '';
      // ICMSS has Brazilian string format: "3.178,95" -> remove dot, change comma to dot
      s = s.replace(/\./g, '').replace(',', '.');
      const num = parseFloat(s);
      if (isNaN(num)) return '';
      return num.toFixed(2).replace('.', ',');
    }

    function formatData(v) {
      if (v == null || v === '') return '';
      if (v instanceof Date) {
        const day = String(v.getDate()).padStart(2, '0');
        const month = String(v.getMonth() + 1).padStart(2, '0');
        const year = v.getFullYear();
        return day + month + year;
      }
      const s = String(v).trim();
      // Invalid/unpaid sentinel from this report system
      if (s === '00011900' || s === '0' || s === '') return '';
      // Already DDMMYYYY format (8 digits)
      if (/^\d{8}$/.test(s)) return s;
      // ISO datetime string: "2026-04-14 00:00:00" or "2026-04-14T00:00:00"
      const isoMatch = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
      if (isoMatch) return isoMatch[3] + isoMatch[2] + isoMatch[1];
      // Date string DD/MM/YYYY
      const brMatch = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
      if (brMatch) return brMatch[1].padStart(2, '0') + brMatch[2].padStart(2, '0') + brMatch[3];
      // Excel serial number
      if (/^\d+$/.test(s)) {
        const serial = parseInt(s);
        if (serial === 0) return '';
        const d = XLSX.SSF.parse_date_code(serial);
        if (d) return String(d.d).padStart(2, '0') + String(d.m).padStart(2, '0') + String(d.y);
      }
      return '';
    }

    // ─── Preview table ───────────────────────────────────────
    function renderPreview() {
      previewTbl.innerHTML = '';
      const thead = document.createElement('thead');
      const hrow = document.createElement('tr');
      const headers = hasFcp ? ['TIPO', 'UF', 'NF', 'VALOR', 'DATA PAG', 'COD RECEITA', 'STATUS'] : ['UF', 'NF', 'VALOR', 'DATA PAG', 'COD RECEITA', 'STATUS'];
      headers.forEach(h => {
        const th = document.createElement('th');
        th.textContent = h;
        hrow.appendChild(th);
      });
      thead.appendChild(hrow);
      previewTbl.appendChild(thead);

      const allRows = [...parsedRows.map(r => ({ ...r, type: hasFcp ? 'GUIAS' : (workbook.SheetNames.find(n => n.trim().toUpperCase() === 'ICMSS') ? 'ICMSS' : 'GUIAS') })), ...parsedFcpRows];

      const tbody = document.createElement('tbody');
      allRows.slice(0, 100).forEach(row => {
        const tr = document.createElement('tr');
        const pago = row.valor && row.dataPag;

        // Tipo badge
        if (hasFcp) {
          const tdType = document.createElement('td');
          const badge = document.createElement('span');
          badge.className = 'state-badge';
          badge.textContent = row.type;
          badge.style.color = row.type === 'FCP' ? '#f59e0b' : (row.type === 'ICMSS' ? '#4f7cff' : '#22c55e');
          badge.style.borderColor = badge.style.color;
          tdType.appendChild(badge);
          tr.appendChild(tdType);
        }

        [row.uf, row.nf, row.valor || '—', row.dataPag || '—', row.imposto || '—'].forEach(val => {
          const td = document.createElement('td');
          td.textContent = val;
          tr.appendChild(td);
        });
        const tdStatus = document.createElement('td');
        tdStatus.textContent = pago ? '✅ Pago' : '⏳ Pendente';
        tdStatus.style.color = pago ? '#22c55e' : '#f59e0b';
        tdStatus.style.fontWeight = '500';
        tr.appendChild(tdStatus);
        tbody.appendChild(tr);
      });
      previewTbl.appendChild(tbody);

      previewCard.style.display = 'block';
      if (allRows.length > 100) showWarn('Mostrando primeiras 100 linhas no preview. Todas as ' + allRows.length + ' linhas serão geradas.');
    }

    // ─── Generate ────────────────────────────────────────────
    btnGenerate.addEventListener('click', () => {
      const registroCons = document.getElementById('inp-registro-cons').value.trim();
      const digCons = document.getElementById('inp-dig-cons').value.trim();
      const registroIndiv = document.getElementById('inp-registro-indiv').value.trim();
      const digIndiv = document.getElementById('inp-dig-indiv').value.trim();
      const comp = document.getElementById('inp-comp').value.trim();
      const digFcp = document.getElementById('inp-dig-fcp') ? document.getElementById('inp-dig-fcp').value.trim() : '';

      clearAlerts();

      if (!registroCons) { showError('Preencha o Código do Registro para Estados Consolidados (ex: E316)'); return; }
      if (!digCons) { showError('Preencha o Tipo do Imposto (DIG) para Estados Consolidados (ex: 000)'); return; }
      if (!registroIndiv) { showError('Preencha o Código do Registro para Demais Estados (ex: E316)'); return; }
      if (!digIndiv) { showError('Preencha o Tipo do Imposto (DIG) para Demais Estados (ex: 003)'); return; }
      if (!comp) { showError('Preencha a Competência (ex: 042026)'); return; }
      if (!/^\d{6}$/.test(comp)) { showError('A Competência deve ter 6 dígitos (MMAAAA)'); return; }
      const mes = parseInt(comp.substring(0, 2), 10);
      if (mes < 1 || mes > 12) { showError('Mês da Competência inválido.'); return; }
      if (hasFcp && !digFcp) {
        const hasIndividualFcp = parsedFcpRows.some(row => !row.isConsolidated);
        if (hasIndividualFcp) {
          showError('Preencha o Tipo do Imposto FCP (DIG) (ex: 005)');
          return;
        }
      }
      if (parsedRows.length === 0) {
        showError('Importe um arquivo Excel primeiro.');
        return;
      }

      btnGenerate.disabled = true;
      btnGenerate.textContent = 'Gerando...';

      setTimeout(() => {
        let comValor = 0, semValor = 0;
        const groupedByUF = {};
        stateOutputData = {};

        parsedRows.forEach(row => {
          if (row.valor && row.dataPag) comValor++; else semValor++;
          const line = row.isConsolidated
            ? `|${registroCons}|${digCons}|${row.valor}|${row.dataPag}|${row.imposto}||||${row.fecopValor || ''}|${comp}|`
            : `|${registroIndiv}|${digIndiv}|${row.valor}|${row.dataPag}|${row.imposto}||||${row.nf}|${comp}|`;
          if (!groupedByUF[row.uf]) groupedByUF[row.uf] = { guias: [], fcp: [] };
          groupedByUF[row.uf].guias.push(line);
        });

        if (hasFcp) {
          parsedFcpRows.forEach(row => {
            if (row.valor && row.dataPag) comValor++; else semValor++;
            const line = row.isConsolidated
              ? `|${registroCons}|${digCons}|${row.valor}|${row.dataPag}|${row.imposto}||||${row.fecopValor || ''}|${comp}|`
              : `|${registroIndiv}|${digFcp}|${row.valor}|${row.dataPag}|${row.imposto}||||${row.nf}|${comp}|`;
            if (!groupedByUF[row.uf]) groupedByUF[row.uf] = { guias: [], fcp: [] };
            groupedByUF[row.uf].fcp.push(line);
          });
        }

        const container = document.getElementById('output-states-container');
        container.innerHTML = '';

        const sortedUFs = Object.keys(groupedByUF).sort();
        let allLines = [];

        sortedUFs.forEach(uf => {
          const ufData = groupedByUF[uf];
          const ufLines = [...ufData.guias, ...ufData.fcp];
          allLines = allLines.concat(ufLines);

          const stateGroup = document.createElement('div');
          stateGroup.className = 'state-group';

          const textToCopy = ufLines.join('\n');
          stateOutputData[uf] = textToCopy;

          stateGroup.innerHTML = `
          <div class="state-header">
            <div class="state-title">
              Estado: ${uf} <span class="state-badge">${ufLines.length} guias</span>
            </div>
            <button class="btn-copy-state" onclick="copyStateOutput(this)" data-uf="${uf}">📋 Copiar ${uf}</button>
          </div>
        `;

          if (hasFcp) {
            if (ufData.guias.length > 0) {
              const div1 = document.createElement('div');
              div1.className = 'section-divider';
              div1.textContent = 'GUIAS (EC 87)';
              stateGroup.appendChild(div1);
              const body1 = document.createElement('div');
              body1.className = 'state-textarea';
              body1.textContent = ufData.guias.join('\n');
              stateGroup.appendChild(body1);
            }
            if (ufData.fcp.length > 0) {
              const div2 = document.createElement('div');
              div2.className = 'section-divider';
              div2.textContent = 'FCP';
              stateGroup.appendChild(div2);
              const body2 = document.createElement('div');
              body2.className = 'state-textarea';
              body2.textContent = ufData.fcp.join('\n');
              stateGroup.appendChild(body2);
            }
          } else {
            const body = document.createElement('div');
            body.className = 'state-textarea';
            body.textContent = ufData.guias.join('\n');
            stateGroup.appendChild(body);
          }

          container.appendChild(stateGroup);
        });

        outputArea.textContent = allLines.join('\n');
        outputCard.style.display = 'block';

        // Show "Copy All" button only if there are multiple states
        document.getElementById('btn-copy').style.display = sortedUFs.length > 1 ? 'flex' : 'none';

        document.getElementById('stat-total').textContent = allLines.length;
        document.getElementById('stat-com-valor').textContent = comValor;
        document.getElementById('stat-sem-valor').textContent = semValor;
        statsBar.style.display = 'flex';

        outputCard.scrollIntoView({ behavior: 'smooth', block: 'start' });

        btnGenerate.disabled = false;
        btnGenerate.textContent = 'Gerar Linhas';
      }, 50);
    });

    // ─── Copy ────────────────────────────────────────────────
    function fallbackCopyTextToClipboard(text) {
      const textArea = document.createElement("textarea");
      textArea.value = text;
      // Avoid scrolling to bottom
      textArea.style.top = "0";
      textArea.style.left = "0";
      textArea.style.position = "fixed";
      document.body.appendChild(textArea);
      textArea.focus();
      textArea.select();
      try {
        document.execCommand('copy');
      } catch (err) {
        console.error('Fallback copy failed', err);
      }
      document.body.removeChild(textArea);
    }

    function copyTextRobust(text) {
      return new Promise((resolve) => {
        if (navigator.clipboard && window.isSecureContext) {
          navigator.clipboard.writeText(text)
            .then(resolve)
            .catch(() => {
              fallbackCopyTextToClipboard(text);
              resolve();
            });
        } else {
          fallbackCopyTextToClipboard(text);
          resolve();
        }
      });
    }

    function copyAllOutput() {
      const text = outputArea.textContent;
      if (!text) return;
      copyTextRobust(text).then(() => {
        const btn = document.getElementById('btn-copy');
        btn.textContent = '✅ Copiado!';
        btn.classList.add('copied');
        setTimeout(() => {
          btn.textContent = '📋 Copiar Tudo';
          btn.classList.remove('copied');
        }, 2000);
      });
    }

    // State-specific copy function: gets data from stateOutputData map
    function copyStateOutput(btn) {
      const uf = btn.getAttribute('data-uf');
      const text = stateOutputData[uf];
      if (!text) return;
      copyTextRobust(text).then(() => {
        const originalText = btn.textContent;
        btn.textContent = '✅ Copiado!';
        btn.style.borderColor = 'var(--success)';
        btn.style.color = 'var(--success)';
        setTimeout(() => {
          btn.textContent = originalText;
          btn.style.borderColor = '';
          btn.style.color = '';
        }, 2000);
      });
    }

    // ─── Alert helpers ───────────────────────────────────────
    function showError(msg) {
      alertError.textContent = '❌ ' + msg;
      alertError.style.display = 'block';
    }
    function showWarn(msg) {
      alertWarn.textContent = '⚠️ ' + msg;
      alertWarn.style.display = 'block';
    }
    function clearAlerts() {
      alertError.style.display = 'none';
      alertWarn.style.display = 'none';
    }