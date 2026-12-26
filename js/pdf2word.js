(function () {
  'use strict';
  var MAX_BYTES = 50 * 1024 * 1024;
  var dropZone = document.getElementById('drop-zone');
  var chooseBtn = document.getElementById('choose-btn');
  var fileInput = document.getElementById('file-input');
  var fileInfo = document.getElementById('file-info');
  var errorBox = document.getElementById('error-box');
  var progressLabel = document.getElementById('progress-label');
  var progressBar = document.getElementById('progress-bar');
  var downloadBtn = document.getElementById('download-btn');
  var ocrOption = document.getElementById('ocr-option');
  var downloadUrl = null;
  var downloadName = 'tai-lieu.docx';
  var busy = false;

  if (window.pdfjsLib) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc =
      'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  }

  function setProgress(pct, label) {
    progressBar.style.width = Math.max(0, Math.min(100, pct)) + '%';
    if (label) progressLabel.textContent = label;
  }
  function showError(msg) {
    errorBox.textContent = msg;
    errorBox.hidden = !msg;
  }
  function fmtSize(bytes) {
    if (bytes < 1024) return bytes + ' B';
    if (bytes < 1024 * 1024) return (bytes / 1024).toFixed(1) + ' KB';
    return (bytes / 1024 / 1024).toFixed(2) + ' MB';
  }

  // Gom các mảnh chữ của một trang thành từng dòng theo tọa độ.
  function pageToLines(items) {
    var clean = items.filter(function (it) { return it.str && it.str.trim(); });
    clean.sort(function (a, b) {
      var dy = b.transform[5] - a.transform[5];
      return Math.abs(dy) > 2 ? dy : a.transform[4] - b.transform[4];
    });
    var lines = [];
    clean.forEach(function (it) {
      var y = it.transform[5];
      var h = it.height || Math.abs(it.transform[3]) || 12;
      var line = null;
      for (var i = lines.length - 1; i >= 0; i--) {
        if (Math.abs(lines[i].y - y) <= Math.max(2, h * 0.5)) { line = lines[i]; break; }
      }
      if (!line) { line = { y: y, height: h, parts: [] }; lines.push(line); }
      line.height = Math.max(line.height, h);
      line.parts.push({ x: it.transform[4], width: it.width || 0, str: it.str, font: it.fontName || '' });
    });
    lines.sort(function (a, b) { return b.y - a.y; });
    return lines.map(function (line) {
      line.parts.sort(function (a, b) { return a.x - b.x; });
      var text = '';
      var prevEnd = null;
      line.parts.forEach(function (p) {
        if (prevEnd !== null && p.x - prevEnd > line.height * 0.22 && text && !/\s$/.test(text)) text += ' ';
        text += p.str;
        prevEnd = p.x + p.width;
      });
      return {
        text: text.replace(/\s+/g, ' ').trim(),
        height: line.height,
        y: line.y,
        bold: line.parts.some(function (p) { return /bold/i.test(p.font); })
      };
    }).filter(function (l) { return l.text; });
  }

  // Gộp dòng liên tiếp thành đoạn; dòng chữ lớn, ngắn thành tiêu đề.
  function linesToBlocks(lines) {
    if (!lines.length) return [];
    var heights = lines.map(function (l) { return l.height; }).sort(function (a, b) { return a - b; });
    var median = heights[Math.floor(heights.length / 2)] || 12;
    var blocks = [];
    var para = null;
    lines.forEach(function (line, idx) {
      var isHeading = line.height >= median * 1.35 && line.text.length <= 120;
      if (isHeading) {
        if (para) { blocks.push(para); para = null; }
        blocks.push({ type: 'heading', text: line.text, level: line.height >= median * 1.8 ? 1 : 2 });
        return;
      }
      var prev = lines[idx - 1];
      var gapBreak = prev && (prev.y - line.y) > line.height * 1.9;
      if (!para || gapBreak) {
        if (para) blocks.push(para);
        para = { type: 'paragraph', text: line.text, bold: line.bold };
      } else {
        para.text += ' ' + line.text;
      }
    });
    if (para) blocks.push(para);
    return blocks;
  }

  // --- OCR (Tesseract.js, tiếng Việt + tiếng Anh) ---
  var ocrWorkerPromise = null;
  var ocrProgressCtx = null; // {page, totalPages, basePct, spanPct}

  function loadTesseract() {
    if (window.Tesseract) return Promise.resolve(window.Tesseract);
    return new Promise(function (resolve, reject) {
      var s = document.createElement('script');
      s.src = 'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js';
      s.onload = function () {
        if (window.Tesseract) resolve(window.Tesseract);
        else reject(new Error('ocr-lib-missing'));
      };
      s.onerror = function () { reject(new Error('ocr-lib-load-failed')); };
      document.head.appendChild(s);
    });
  }

  function getOcrWorker() {
    if (!ocrWorkerPromise) {
      ocrWorkerPromise = loadTesseract().then(function (Tesseract) {
        return Tesseract.createWorker('vie+eng', 1, {
          logger: function (m) {
            if (!ocrProgressCtx) return;
            var ctx = ocrProgressCtx;
            if (m.status === 'recognizing text') {
              var pct = ctx.basePct + Math.round((m.progress || 0) * ctx.spanPct);
              setProgress(pct, 'Đang OCR trang ' + ctx.page + '/' + ctx.totalPages +
                '… ' + Math.round((m.progress || 0) * 100) + '% · OCR lâu hơn chuyển thường, bạn chờ chút nhé');
            } else if (m.status && /loading|initializing|downloading/i.test(m.status)) {
              setProgress(ctx.basePct, 'Đang tải bộ OCR tiếng Việt… lần đầu sẽ lâu hơn một chút');
            }
          }
        });
      }).catch(function (err) {
        ocrWorkerPromise = null;
        var e = new Error('ocr-init-failed: ' + String((err && err.message) || err));
        e.isOcrError = true;
        throw e;
      });
    }
    return ocrWorkerPromise;
  }

  async function renderPageCanvas(page) {
    var base = page.getViewport({ scale: 1 });
    var scale = Math.min(3, Math.max(2, 2000 / base.width));
    var viewport = page.getViewport({ scale: scale });
    var canvas = document.createElement('canvas');
    canvas.width = Math.floor(viewport.width);
    canvas.height = Math.floor(viewport.height);
    var ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: viewport }).promise;
    return canvas;
  }

  function ocrTextToBlocks(text) {
    var paras = String(text || '')
      .split(/\n\s*\n/)
      .map(function (p) { return p.replace(/\s+/g, ' ').trim(); })
      .filter(function (p) { return p.length > 1; });
    return paras.map(function (p) { return { type: 'paragraph', text: p, bold: false }; });
  }

  async function ocrPage(page, pageNum, totalPages, basePct, spanPct) {
    setProgress(basePct, 'Đang OCR trang ' + pageNum + '/' + totalPages + '… OCR lâu hơn chuyển thường, bạn chờ chút nhé');
    var worker = await getOcrWorker();
    var canvas = await renderPageCanvas(page);
    ocrProgressCtx = { page: pageNum, totalPages: totalPages, basePct: basePct, spanPct: spanPct };
    try {
      var result = await worker.recognize(canvas);
      return ocrTextToBlocks(result && result.data && result.data.text);
    } catch (err) {
      var e = new Error('ocr-recognize-failed: ' + String((err && err.message) || err));
      e.isOcrError = true;
      throw e;
    } finally {
      ocrProgressCtx = null;
      canvas.width = 0;
      canvas.height = 0;
    }
  }

  function buildDocx(pagesBlocks) {
    var d = window.docx;
    var children = [];
    pagesBlocks.forEach(function (blocks, pageIdx) {
      if (pageIdx > 0) children.push(new d.Paragraph({ children: [new d.PageBreak()] }));
      blocks.forEach(function (b) {
        if (b.type === 'heading') {
          children.push(new d.Paragraph({
            heading: b.level === 1 ? d.HeadingLevel.HEADING_1 : d.HeadingLevel.HEADING_2,
            children: [new d.TextRun({ text: b.text, bold: true })]
          }));
        } else {
          children.push(new d.Paragraph({
            spacing: { after: 160, line: 360 },
            children: [new d.TextRun({ text: b.text, bold: !!b.bold, size: 24 })]
          }));
        }
      });
    });
    var doc = new d.Document({ sections: [{ children: children }] });
    return d.Packer.toBlob(doc);
  }

  async function convert(file) {
    if (busy) return;
    showError('');
    downloadBtn.disabled = true;
    if (downloadUrl) { URL.revokeObjectURL(downloadUrl); downloadUrl = null; }

    if (!/\.pdf$/i.test(file.name) && file.type !== 'application/pdf') {
      showError('File này không phải PDF bạn nhé. Bạn chọn file có đuôi .pdf giúp mình.');
      setProgress(0, 'Chưa chọn file');
      return;
    }
    if (file.size > MAX_BYTES) {
      showError('File nặng hơn 50 MB rồi bạn ạ. Bạn chọn file nhẹ hơn giúp mình nhé.');
      setProgress(0, 'Chưa chọn file');
      return;
    }
    if (!window.pdfjsLib || !window.docx) {
      showError('Thư viện chuyển đổi chưa tải xong. Bạn kiểm tra mạng rồi tải lại trang giúp mình nhé.');
      return;
    }

    busy = true;
    fileInfo.hidden = false;
    fileInfo.textContent = 'Đã chọn: ' + file.name + ' (' + fmtSize(file.size) + ')';
    setProgress(4, 'Đang đọc file PDF…');
    try {
      var buf = await file.arrayBuffer();
      var pdf = await window.pdfjsLib.getDocument({ data: buf }).promise;
      fileInfo.textContent = 'Đã chọn: ' + file.name + ' (' + fmtSize(file.size) + ') · ' + pdf.numPages + ' trang';
      var forceOcr = !!(ocrOption && ocrOption.checked);
      var pagesBlocks = [];
      var totalChars = 0;
      var ocrPages = 0;
      for (var p = 1; p <= pdf.numPages; p++) {
        var page = await pdf.getPage(p);
        var tc = await page.getTextContent();
        var blocks = linesToBlocks(pageToLines(tc.items));
        var pageChars = 0;
        blocks.forEach(function (b) { pageChars += b.text.length; });
        var basePct = 4 + Math.round(((p - 1) / pdf.numPages) * 86);
        var spanPct = Math.max(1, Math.round(86 / pdf.numPages));
        // Trang scan không có lớp chữ thì tự OCR; tick ô OCR thì OCR mọi trang.
        if (forceOcr || pageChars < 20) {
          var ocrBlocks = await ocrPage(page, p, pdf.numPages, basePct, spanPct);
          var ocrChars = 0;
          ocrBlocks.forEach(function (b) { ocrChars += b.text.length; });
          if (ocrChars > pageChars) {
            blocks = ocrBlocks;
            pageChars = ocrChars;
            ocrPages++;
          }
        }
        totalChars += pageChars;
        pagesBlocks.push(blocks);
        setProgress(4 + Math.round((p / pdf.numPages) * 86),
          'Đang chuyển đổi… trang ' + p + '/' + pdf.numPages);
      }
      if (totalChars < 10) {
        showError('Mình chưa đọc được chữ nào trong PDF này, kể cả bằng OCR. Ảnh scan có thể quá mờ hoặc quá nhỏ, bạn thử file rõ hơn giúp mình nhé.');
        setProgress(0, 'Chưa chuyển được');
        return;
      }
      setProgress(94, 'Đang tạo file Word…');
      var blob = await buildDocx(pagesBlocks);
      downloadUrl = URL.createObjectURL(blob);
      downloadName = file.name.replace(/\.pdf$/i, '') + '.docx';
      downloadBtn.disabled = false;
      setProgress(100, 'Chuyển đổi xong · ' + pdf.numPages + ' trang' +
        (ocrPages ? ' · đã OCR ' + ocrPages + ' trang' : ''));
    } catch (err) {
      if (window.console && console.error) console.error('pdf2word convert error:', err);
      var msg = String((err && err.message) || err || '');
      if (err && err.isOcrError) {
        showError('OCR chưa chạy được bạn ạ, có thể do mạng chưa tải được bộ nhận diện tiếng Việt. Bạn kiểm tra mạng rồi thử lại giúp mình nhé.');
      } else if (/password/i.test(msg)) {
        showError('PDF này có mật khẩu nên mình chưa mở được bạn ạ.');
      } else {
        showError('Mình chưa đọc được file PDF này, file có thể bị hỏng. Bạn thử file khác giúp mình nhé.');
      }
      setProgress(0, 'Chưa chuyển được');
    } finally {
      busy = false;
    }
  }

  chooseBtn.addEventListener('click', function (e) { e.stopPropagation(); fileInput.click(); });
  dropZone.addEventListener('click', function () { fileInput.click(); });
  dropZone.addEventListener('keydown', function (e) {
    if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fileInput.click(); }
  });
  fileInput.addEventListener('change', function () {
    if (fileInput.files && fileInput.files[0]) convert(fileInput.files[0]);
    fileInput.value = '';
  });
  ['dragenter', 'dragover'].forEach(function (ev) {
    dropZone.addEventListener(ev, function (e) { e.preventDefault(); dropZone.classList.add('dragging'); });
  });
  ['dragleave', 'drop'].forEach(function (ev) {
    dropZone.addEventListener(ev, function (e) { e.preventDefault(); dropZone.classList.remove('dragging'); });
  });
  dropZone.addEventListener('drop', function (e) {
    var f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    if (f) convert(f);
  });
  downloadBtn.addEventListener('click', function () {
    if (!downloadUrl) return;
    var a = document.createElement('a');
    a.href = downloadUrl;
    a.download = downloadName;
    document.body.appendChild(a);
    a.click();
    a.remove();
  });
})();
