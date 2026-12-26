(() => {
  const dropzone = document.getElementById('dropzone');
  const fileInput = document.getElementById('fileInput');
  const fileInfo = document.getElementById('fileInfo');
  const controls = document.getElementById('controls');
  const hasHeadersCheckbox = document.getElementById('hasHeaders');
  const columnSelect = document.getElementById('columnSelect');
  const titleInput = document.getElementById('titleInput');
  const priceInput = document.getElementById('priceInput');
  const durationInput = document.getElementById('durationInput');
  const perRowSelect = document.getElementById('perRow');
  const cardSizeSelect = document.getElementById('cardSize');
  const showExtraColsCheckbox = document.getElementById('showExtraCols');
  const numberVouchersCheckbox = document.getElementById('numberVouchers');
  const pageNumbersCheckbox = document.getElementById('pageNumbers');
  const pdfFilenameInput = document.getElementById('pdfFilenameInput');
  const cardArea = document.getElementById('cardArea');
  const cardGrid = document.getElementById('cardGrid');
  const emptyState = document.getElementById('emptyState');
  const printBtn = document.getElementById('printBtn');
  const pdfBtn = document.getElementById('pdfBtn');
  const resetBtn = document.getElementById('resetBtn');

  const STORAGE_KEY = 'voucher-generator-prefs';

  let headers = [];
  let rows = [];
  let rawSheetRows = [];
  let currentFileName = '';

  function loadPrefs() {
    try {
      const raw = localStorage.getItem(STORAGE_KEY);
      if (!raw) return;
      const prefs = JSON.parse(raw);
      if (prefs.title) titleInput.value = prefs.title;
      if (prefs.price) priceInput.value = prefs.price;
      if (prefs.duration) durationInput.value = prefs.duration;
      if (typeof prefs.numberVouchers === 'boolean') numberVouchersCheckbox.checked = prefs.numberVouchers;
      if (typeof prefs.pageNumbers === 'boolean') pageNumbersCheckbox.checked = prefs.pageNumbers;
    } catch (err) {
      console.warn('Could not load saved preferences', err);
    }
  }

  function savePrefs() {
    try {
      localStorage.setItem(STORAGE_KEY, JSON.stringify({
        title: titleInput.value.trim(),
        price: priceInput.value.trim(),
        duration: durationInput.value.trim(),
        numberVouchers: numberVouchersCheckbox.checked,
        pageNumbers: pageNumbersCheckbox.checked,
      }));
    } catch (err) {
      console.warn('Could not save preferences', err);
    }
  }

  function resetState() {
    headers = [];
    rows = [];
    rawSheetRows = [];
    currentFileName = '';
    fileInput.value = '';
    pdfFilenameInput.placeholder = 'vouchers';
    fileInfo.classList.add('hidden');
    controls.classList.add('hidden');
    cardArea.classList.add('hidden');
    emptyState.classList.remove('hidden');
    cardGrid.innerHTML = '';
  }

  function handleFile(file) {
    if (!file) return;
    const reader = new FileReader();
    reader.onload = (e) => {
      try {
        const data = new Uint8Array(e.target.result);
        const workbook = XLSX.read(data, { type: 'array' });
        const firstSheetName = workbook.SheetNames[0];
        const sheet = workbook.Sheets[firstSheetName];
        const json = XLSX.utils.sheet_to_json(sheet, { header: 1, raw: false, defval: '' });

        if (!json.length) {
          alert('The file appears to be empty.');
          return;
        }

        rawSheetRows = json.filter(r => r.some(cell => String(cell).trim() !== ''));
        currentFileName = file.name;

        if (!rawSheetRows.length) {
          alert('No data rows found in this file.');
          return;
        }

        applyHeaderMode();
        onDataLoaded(currentFileName);
      } catch (err) {
        console.error(err);
        alert('Could not read this file. Please make sure it is a valid CSV or Excel file.');
      }
    };
    reader.readAsArrayBuffer(file);
  }

  function applyHeaderMode() {
    if (hasHeadersCheckbox.checked) {
      headers = rawSheetRows[0].map((h, i) => (h === '' || h == null ? `Column ${i + 1}` : String(h)));
      rows = rawSheetRows.slice(1);
    } else {
      const columnCount = rawSheetRows[0].length;
      headers = Array.from({ length: columnCount }, (_, i) => `Column ${i + 1}`);
      rows = rawSheetRows;
    }
  }

  function guessVoucherColumn() {
    const keywords = ['voucher', 'code', 'coupon', 'pin', 'password', 'key', 'ticket'];
    for (let i = 0; i < headers.length; i++) {
      const h = headers[i].toLowerCase();
      if (keywords.some(k => h.includes(k))) return i;
    }
    return 0;
  }

  function onDataLoaded(fileName) {
    if (!rows.length) {
      alert('No data rows found below the header. Uncheck "File has a header row" if your file has no header.');
      return;
    }

    fileInfo.textContent = `${fileName} — ${rows.length} record${rows.length === 1 ? '' : 's'}, ${headers.length} column${headers.length === 1 ? '' : 's'}`;
    fileInfo.classList.remove('hidden');
    pdfFilenameInput.placeholder = defaultPdfFilename();

    const previousColIndex = columnSelect.value;
    columnSelect.innerHTML = headers
      .map((h, i) => `<option value="${i}">${escapeHtml(h)}</option>`)
      .join('');
    const stillValid = previousColIndex !== '' && Number(previousColIndex) < headers.length;
    columnSelect.value = stillValid ? previousColIndex : String(guessVoucherColumn());

    controls.classList.remove('hidden');
    emptyState.classList.add('hidden');

    renderCards();
  }

  function onHeaderModeChanged() {
    if (!rawSheetRows.length) return;
    applyHeaderMode();
    onDataLoaded(currentFileName);
  }

  function escapeHtml(str) {
    const div = document.createElement('div');
    div.textContent = str;
    return div.innerHTML;
  }

  function renderCards() {
    const colIndex = Number(columnSelect.value);
    const title = titleInput.value.trim();
    const priceRaw = priceInput.value.trim();
    const price = priceRaw ? `GH₵${priceRaw}` : '';
    const duration = durationInput.value.trim();
    const perRow = perRowSelect.value;
    const size = cardSizeSelect.value;
    const showExtra = showExtraColsCheckbox.checked;
    const numbered = numberVouchersCheckbox.checked;

    cardGrid.style.setProperty('--per-row', perRow);
    cardArea.dataset.size = size;

    const extraHeaders = headers
      .map((h, i) => ({ h, i }))
      .filter(({ i }) => i !== colIndex);

    const html = rows.map((row, index) => {
      const code = row[colIndex] != null ? String(row[colIndex]) : '';
      let extraHtml = '';
      if (showExtra && extraHeaders.length) {
        extraHtml = extraHeaders
          .map(({ h, i }) => {
            const val = row[i] != null ? String(row[i]).trim() : '';
            return val ? `<p class="card-extra">${escapeHtml(h)}: ${escapeHtml(val)}</p>` : '';
          })
          .join('');
      }
      const titleHtml = title ? `<p class="card-title">${escapeHtml(title)}</p>` : '';
      const priceHtml = price ? `<p class="card-price">${escapeHtml(price)}</p>` : '';
      const durationHtml = duration ? `<p class="card-duration">${escapeHtml(duration)}</p>` : '';
      const numberHtml = numbered ? `<span class="card-number">${index + 1}</span>` : '';
      return `<div class="voucher-card">${numberHtml}${titleHtml}<p class="card-code">${escapeHtml(code)}</p>${priceHtml}${durationHtml}${extraHtml}</div>`;
    }).join('');

    cardGrid.innerHTML = html;
    cardArea.classList.remove('hidden');
    fitCardText();
    savePrefs();
  }

  // Card text must never wrap: shrink any line that is too wide for the card.
  // Sizes are written as min(<base>px, <n>cqw) so a line that was shrunk stays
  // shrunk by the same proportion if the card is laid out at another width
  // (print is wider than the on-screen preview), and never grows past the
  // size the stylesheet asked for.
  // Reads and writes are batched into three passes (clear → measure → apply)
  // so the whole grid costs one layout instead of one per line.
  const MIN_FONT_PX = 5;

  function fitCardText() {
    const cards = cardGrid.querySelectorAll('.voucher-card');
    if (!cards.length) return;

    const lineEls = cardGrid.querySelectorAll('.voucher-card p');
    lineEls.forEach(el => { el.style.fontSize = ''; });

    const sample = cards[0];
    const sampleStyle = getComputedStyle(sample);
    const innerWidth = sample.clientWidth
      - parseFloat(sampleStyle.paddingLeft)
      - parseFloat(sampleStyle.paddingRight);
    if (!(innerWidth > 0)) return;

    const measured = [];
    lineEls.forEach(el => {
      measured.push({
        el,
        basePx: parseFloat(getComputedStyle(el).fontSize),
        width: el.getBoundingClientRect().width,
      });
    });

    measured.forEach(({ el, basePx, width }) => {
      if (!width || width <= innerWidth) return;
      const fittedPx = Math.max(MIN_FONT_PX, basePx * (innerWidth / width));
      const cqw = (fittedPx / innerWidth) * 100;
      el.style.fontSize = `min(${basePx.toFixed(2)}px, ${cqw.toFixed(3)}cqw)`;
    });
  }

  let resizeTimer = null;
  window.addEventListener('resize', () => {
    window.clearTimeout(resizeTimer);
    resizeTimer = window.setTimeout(fitCardText, 150);
  });

  // --- File input wiring ---
  dropzone.addEventListener('click', () => fileInput.click());
  dropzone.addEventListener('dragover', (e) => {
    e.preventDefault();
    dropzone.classList.add('dragover');
  });
  dropzone.addEventListener('dragleave', () => dropzone.classList.remove('dragover'));
  dropzone.addEventListener('drop', (e) => {
    e.preventDefault();
    dropzone.classList.remove('dragover');
    const file = e.dataTransfer.files[0];
    if (file) handleFile(file);
  });
  fileInput.addEventListener('change', (e) => handleFile(e.target.files[0]));

  // --- Controls wiring ---
  hasHeadersCheckbox.addEventListener('change', onHeaderModeChanged);
  columnSelect.addEventListener('change', renderCards);
  titleInput.addEventListener('input', renderCards);
  priceInput.addEventListener('input', renderCards);
  durationInput.addEventListener('input', renderCards);
  perRowSelect.addEventListener('change', renderCards);
  cardSizeSelect.addEventListener('change', renderCards);
  showExtraColsCheckbox.addEventListener('change', renderCards);
  numberVouchersCheckbox.addEventListener('change', renderCards);
  pageNumbersCheckbox.addEventListener('change', savePrefs);
  resetBtn.addEventListener('click', resetState);

  // --- Print ---
  printBtn.addEventListener('click', () => window.print());

  function sanitizeFilename(name) {
    return name.replace(/[\\/:*?"<>|]/g, '').trim();
  }

  // Name from the uploaded file (minus its extension) when the user hasn't
  // typed one, so "wifi-batch-7.xlsx" downloads as "wifi-batch-7.pdf".
  function defaultPdfFilename() {
    const base = currentFileName.replace(/\.(csv|xlsx|xls)$/i, '');
    return sanitizeFilename(base) || 'vouchers';
  }

  function getPdfFilename() {
    const typed = sanitizeFilename(pdfFilenameInput.value.trim().replace(/\.pdf$/i, ''));
    return typed || defaultPdfFilename();
  }

  // --- Download as PDF ---
  // Draws cards natively with jsPDF (vector lines + text) instead of
  // rasterizing the DOM with html2canvas. This is dramatically faster
  // (no per-band screenshot/encode cost) and produces sharper text at a
  // smaller file size, especially for large voucher lists.
  // Sizes mirror the CSS min-heights (compact 120px/normal 160px/tall 220px
  // at 96dpi, converted to mm) with tight padding/gaps — not padded further,
  // since the CSS values already are the real rendered box heights.
  const CARD_SIZE_SPEC = {
    compact: { minHeightMm: 31.75, padXMm: 2.6, padYMm: 1.1, gapMm: 0, lineSpacing: 1 },
    normal: { minHeightMm: 42.3, padXMm: 4.2, padYMm: 2.1, gapMm: 0.5, lineSpacing: 1 },
    tall: { minHeightMm: 58.2, padXMm: 5.8, padYMm: 4.8, gapMm: 2.6, lineSpacing: 1.15 },
  };

  // Cedi sign (U+20B5) has no glyph in jsPDF's standard WinAnsi fonts, so
  // it renders as garbage; use the plain-text abbreviation in the PDF.
  function pdfSafeText(str) {
    return str.replace(/GH₵|₵/g, 'GHS ');
  }

  function buildCardLines(row, colIndex, extraHeaders, opts) {
    const lines = [];
    const code = row[colIndex] != null ? String(row[colIndex]) : '';
    if (opts.title) lines.push({ text: opts.title, font: 'helvetica', style: 'bold', sizePt: 11, upper: true });
    lines.push({ text: code, font: 'courier', style: 'bold', sizePt: 20, upper: false });
    if (opts.price) lines.push({ text: pdfSafeText(opts.price), font: 'helvetica', style: 'bold', sizePt: 12 });
    if (opts.duration) lines.push({ text: opts.duration, font: 'helvetica', style: 'bold', sizePt: 12 });
    if (opts.showExtra && extraHeaders.length) {
      extraHeaders.forEach(({ h, i }) => {
        const val = row[i] != null ? String(row[i]).trim() : '';
        if (val) lines.push({ text: `${h}: ${val}`, font: 'helvetica', style: 'bold', sizePt: 9.5 });
      });
    }
    return lines;
  }

  function ptToMm(pt) { return pt * 0.352778; }

  pdfBtn.addEventListener('click', async () => {
    if (!rows.length) return;
    const originalLabel = pdfBtn.textContent;
    pdfBtn.textContent = 'Generating PDF…';
    pdfBtn.disabled = true;

    // Let the UI repaint the disabled/label state before the synchronous
    // PDF build runs (still fast, but keeps the button feedback visible).
    await new Promise(requestAnimationFrame);

    try {
      const { jsPDF } = window.jspdf;
      const pdf = new jsPDF({ unit: 'mm', format: 'a4', orientation: 'portrait' });
      const pageWidth = pdf.internal.pageSize.getWidth();
      const pageHeight = pdf.internal.pageSize.getHeight();
      const margin = 10;
      const withPageNumbers = pageNumbersCheckbox.checked;
      const numberVouchers = numberVouchersCheckbox.checked;
      const footerMm = withPageNumbers ? 6 : 0;
      const contentWidth = pageWidth - margin * 2;
      const contentHeight = pageHeight - margin * 2 - footerMm;

      const colIndex = Number(columnSelect.value);
      const perRow = Number(perRowSelect.value);
      const size = cardSizeSelect.value;
      const spec = CARD_SIZE_SPEC[size] || CARD_SIZE_SPEC.normal;
      const cardWidth = contentWidth / perRow;

      const opts = {
        title: titleInput.value.trim(),
        price: priceInput.value.trim() ? `GH₵${priceInput.value.trim()}` : '',
        duration: durationInput.value.trim(),
        showExtra: showExtraColsCheckbox.checked,
      };
      const extraHeaders = headers
        .map((h, i) => ({ h, i }))
        .filter(({ i }) => i !== colIndex);

      // Pre-measure every card's text block so all cards share one
      // uniform row height (matches the CSS grid's equal-height rows).
      // Line height uses the CSS line-height (1.15) with no extra padding
      // stacked on top of the size preset's min-height, since that preset
      // already mirrors the real rendered CSS box for typical content.
      const measureLineHeight = (lines) => lines.reduce((sum, l) => sum + ptToMm(l.sizePt) * 1.15, 0)
        + spec.gapMm * Math.max(0, lines.length - 1);

      pdf.setFont('helvetica', 'bold');
      const perCardLines = rows.map(row => buildCardLines(row, colIndex, extraHeaders, opts));

      // The tallest card's text plus its vertical padding — the absolute
      // floor below which a card would clip its own content.
      let textFloor = 0;
      perCardLines.forEach(lines => {
        textFloor = Math.max(textFloor, measureLineHeight(lines) + spec.padYMm * 2);
      });

      let cardHeight = Math.max(spec.minHeightMm, textFloor);
      // Page balancing may trim the card height, but only so far: never into
      // the text, and never more than SHRINK_LIMIT below the chosen preset,
      // so a long job still looks like the card size the user picked.
      const SHRINK_LIMIT = 0.12;
      const minCardHeight = Math.max(textFloor, cardHeight * (1 - SHRINK_LIMIT));
      let rowsPerPage = Math.max(1, Math.floor(contentHeight / cardHeight));
      const totalCardRows = Math.ceil(rows.length / perRow);

      // Avoid a page holding only a stray row or two: if trimming the card
      // height (never below minCardHeight) lets the whole job fit in fewer
      // pages, do it. 100 compact cards at 4/row is 25 rows, which would
      // otherwise land 8+8+8+1 across four pages; this packs it as 9+9+7.
      let pageCount = Math.ceil(totalCardRows / rowsPerPage);
      while (pageCount > 1) {
        const targetRowsPerPage = Math.ceil(totalCardRows / (pageCount - 1));
        const neededHeight = contentHeight / targetRowsPerPage;
        if (neededHeight < minCardHeight) break;
        cardHeight = Math.min(cardHeight, neededHeight);
        rowsPerPage = Math.max(1, Math.floor(contentHeight / cardHeight));
        const nextPageCount = Math.ceil(totalCardRows / rowsPerPage);
        if (nextPageCount >= pageCount) break;
        pageCount = nextPageCount;
      }

      pdf.setLineDashPattern([0.6, 0.6], 0);
      pdf.setDrawColor(20, 20, 20);
      pdf.setTextColor(0, 0, 0);

      for (let cardRow = 0; cardRow < totalCardRows; cardRow++) {
        const pageRow = cardRow % rowsPerPage;
        if (cardRow > 0 && pageRow === 0) pdf.addPage();

        const y = margin + pageRow * cardHeight;
        const rowStart = cardRow * perRow;
        const rowEnd = Math.min(rowStart + perRow, rows.length);

        for (let idx = rowStart; idx < rowEnd; idx++) {
          const col = idx - rowStart;
          const x = margin + col * cardWidth;
          const lines = perCardLines[idx];

          // Grid borders: right + bottom, plus top/left only on the
          // outer edge, so shared borders between cells don't double up.
          if (cardRow === 0) pdf.line(x, y, x + cardWidth, y);
          if (col === 0) pdf.line(x, y, x, y + cardHeight);
          pdf.line(x + cardWidth, y, x + cardWidth, y + cardHeight);
          pdf.line(x, y + cardHeight, x + cardWidth, y + cardHeight);

          if (numberVouchers) {
            pdf.setFont('helvetica', 'bold');
            pdf.setFontSize(7);
            pdf.text(String(idx + 1), x + 1.8, y + 3.4);
          }

          const textHeight = measureLineHeight(lines);
          let cursorY = y + (cardHeight - textHeight) / 2;
          const centerX = x + cardWidth / 2;

          lines.forEach(line => {
            const lineHeightMm = ptToMm(line.sizePt) * 1.15;
            pdf.setFont(line.font, line.style);
            pdf.setFontSize(line.sizePt);
            const text = line.upper ? line.text.toUpperCase() : line.text;
            const maxWidth = cardWidth - spec.padXMm * 2;

            // Shrink to fit rather than wrap. lineHeightMm stays based on the
            // stylesheet size so every card keeps the same uniform height.
            const textWidth = pdf.getTextWidth(text);
            if (textWidth > maxWidth && textWidth > 0) {
              pdf.setFontSize(Math.max(4, line.sizePt * (maxWidth / textWidth)));
            }

            cursorY += lineHeightMm;
            pdf.text(text, centerX, cursorY - lineHeightMm * 0.22, { align: 'center' });
            cursorY += spec.gapMm;
          });
        }
      }

      if (withPageNumbers) {
        const totalPages = pdf.getNumberOfPages();
        for (let page = 1; page <= totalPages; page++) {
          pdf.setPage(page);
          pdf.setFont('helvetica', 'normal');
          pdf.setFontSize(9);
          pdf.setTextColor(90, 90, 90);
          pdf.text(`Page ${page} of ${totalPages}`, pageWidth / 2, pageHeight - margin / 2, { align: 'center' });
        }
      }

      pdf.save(`${getPdfFilename()}.pdf`);
    } catch (err) {
      console.error(err);
      alert('Something went wrong generating the PDF. Try Print instead and save as PDF from the print dialog.');
    } finally {
      pdfBtn.textContent = originalLabel;
      pdfBtn.disabled = false;
    }
  });

  loadPrefs();
  resetState();
})();
