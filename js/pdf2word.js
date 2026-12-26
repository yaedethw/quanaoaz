(function () {
  'use strict';
  var MAX_BYTES = 50 * 1024 * 1024;
  var dropZone = document.getElementById('drop-zone');
  var chooseBtn = document.getElementById('choose-btn');
  var fileInput = document.getElementById('file-input');
  var fileInfo = document.getElementById('file-info');
  var errorBox = document.getElementById('error-box');
  var progressLabel = document.getElementById('progress-label');
  var progressDetail = document.getElementById('progress-detail');
  var progressBar = document.getElementById('progress-bar');
  var downloadBtn = document.getElementById('download-btn');
  var downloadList = document.getElementById('download-list');
  var ocrOption = document.getElementById('ocr-option');
  var imageOption = document.getElementById('image-option');
  var tableOption = document.getElementById('table-option');
  var cropOption = document.getElementById('crop-option');
  var preprocessOption = document.getElementById('preprocess-option');
  var mergeOption = document.getElementById('merge-option');
  var modeExact = document.getElementById('mode-exact');
  var modeText = document.getElementById('mode-text');
  var textOptions = document.getElementById('text-options');
  var previewSection = document.getElementById('preview-section');
  var previewBody = document.getElementById('preview-body');
  var previewNote = document.getElementById('preview-note');
  var latexInput = document.getElementById('latex-input');
  var latexPreview = document.getElementById('latex-preview');
  var latexError = document.getElementById('latex-error');
  var latexStatus = document.getElementById('latex-status');
  var latexInsertBtn = document.getElementById('latex-insert-btn');
  var latexOnlyBtn = document.getElementById('latex-only-btn');
  var results = [];
  var previewUrls = [];
  var lastCaret = null;
  var busy = false;

  if (window.pdfjsLib) {
    window.pdfjsLib.GlobalWorkerOptions.workerSrc =
      window.P2W_PDF_WORKER ||
      'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
  }

  function setProgress(pct, label, detail) {
    progressBar.style.width = Math.max(0, Math.min(100, pct)) + '%';
    if (label) progressLabel.textContent = label;
    if (detail !== undefined && progressDetail) progressDetail.textContent = detail;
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
  function clearResults() {
    results.forEach(function (r) { if (r.url) URL.revokeObjectURL(r.url); });
    previewUrls.forEach(function (u) { URL.revokeObjectURL(u); });
    results = [];
    previewUrls = [];
    lastCaret = null;
    if (previewBody) previewBody.innerHTML = '';
    if (previewSection) previewSection.hidden = true;
    if (downloadList) { downloadList.innerHTML = ''; downloadList.hidden = true; }
    downloadBtn.disabled = true;
    downloadBtn.textContent = 'Tải file Word';
  }

  // Làm sạch một dòng: tách đáp án A. B. C. D. cho dễ đọc.
  function cleanLineText(text) {
    var t = String(text || '').replace(/[ \u00a0]+/g, ' ').trim();
    if (/\bA\./.test(t) && /\bB\./.test(t)) {
      t = t.replace(/([^\s])([BCD]\.)/g, '$1  $2');
      t = t.replace(/\s+([ABCD]\.)/g, '  $1').trim();
    }
    return t;
  }

  // Gom các mảnh chữ của một trang thành từng dòng theo tọa độ y/x.
  // Khoảng trống ngang lớn (hai cột tiêu đề, cột bảng) thành dấu tab để giữ các phía.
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
        if (prevEnd !== null && text && !/\s$/.test(text)) {
          var gap = p.x - prevEnd;
          if (gap > Math.max(42, line.height * 3.2)) text += '\t';
          else if (gap > line.height * 0.22) text += ' ';
        }
        text += p.str;
        prevEnd = p.x + p.width;
      });
      var xMin = line.parts.length ? line.parts[0].x : 0;
      var xMax = prevEnd || xMin;
      return {
        text: cleanLineText(text),
        height: line.height,
        y: line.y,
        xMin: xMin,
        xMax: xMax,
        bold: line.parts.some(function (p) { return /bold/i.test(p.font); })
      };
    }).filter(function (l) { return l.text; });
  }

  // Tách "Câu 2." / "PHẦN II" nằm giữa dòng thành dòng mới riêng.
  // Tiêu đề hai cột bị OCR gộp một dòng cũng tách lại: Sở | Kiểm tra, Trường | Thời gian.
  function splitMarkerLines(lines) {
    var out = [];
    lines.forEach(function (line) {
      if (line.crop || line.garbage) { out.push(line); return; }
      var text = line.text
        .replace(/\s+((?:KIỂM TRA|KIEM TRA)\s)/, '\n$1')
        .replace(/\s+((?:MÔN|MON)\s*:)/, '\n$1')
        .replace(/\s+(Thời gian làm bài)/, '\n$1')
        .replace(/\s+(ĐỀ CHÍNH THỨC)/, '\n$1')
        .replace(/\s+(Mã đề\s*\d+)/, '\n$1');
      var rawParts = [];
      text.split('\n').forEach(function (seg) {
        var re = /\s(?=(?:Câu\s+\d+\s*[.:]|PHẦN\s+[IVX]+\b|Phần\s+[IVX]+\b))/g;
        var last = 0, m;
        while ((m = re.exec(seg)) !== null) {
          var before = seg.slice(last, m.index);
          if (/(đến|đền|từ)\s*$/.test(before)) continue;
          rawParts.push(seg.slice(last, m.index));
          last = m.index + 1;
        }
        rawParts.push(seg.slice(last));
      });
      rawParts.forEach(function (part, i) {
        var t = part.trim();
        if (!t) return;
        out.push({
          text: t, height: line.height, y: line.y - i * 0.01,
          xMin: i === 0 ? line.xMin : 0, xMax: line.xMax, bold: line.bold,
          note: line.note
        });
      });
    });
    return out;
  }

  function isCapsLine(text) {
    var letters = text.replace(/[^A-Za-zÀ-ỹ]/g, '');
    if (letters.length < 6) return false;
    var upper = letters.replace(/[^A-ZÀ-Ỹ]/g, '').length;
    return upper / letters.length > 0.75;
  }

  // Giữ từng dòng riêng (ngắt dòng trong đoạn), không dồn thành một đoạn dài.
  function linesToBlocks(rawLines, pageWidth) {
    var lines = splitMarkerLines(rawLines);
    if (!lines.length) return [];
    var heights = lines.map(function (l) { return l.height; }).sort(function (a, b) { return a - b; });
    var median = heights[Math.floor(heights.length / 2)] || 12;
    var blocks = [];
    var para = null;
    function flush() { if (para) { blocks.push(para); para = null; } }
    lines.forEach(function (line, idx) {
      if (line.crop) {
        flush();
        blocks.push({ type: 'crop', crop: line.crop, y: line.y });
        return;
      }
      var centered = pageWidth && line.xMin > pageWidth * 0.2 &&
        line.xMax < pageWidth * 0.92 && line.text.length <= 90;
      var isPart = /^(PHẦN|Phần|PHAN)\s+[IVX]+\b/.test(line.text);
      var isHeading = isPart ||
        (line.height >= median * 1.3 && line.text.length <= 120) ||
        ((line.bold || isCapsLine(line.text)) && line.text.length <= 90 &&
          /^(SỞ|TRƯỜNG|ĐỀ|KIỂM TRA|PHÒNG|UBND|BỘ)\b/.test(line.text));
      if (isHeading && !line.note) {
        flush();
        blocks.push({
          type: 'heading', text: line.text, y: line.y,
          level: line.height >= median * 1.7 ? 1 : 2,
          align: centered || isPart ? 'center' : 'left'
        });
        return;
      }
      var prev = lines[idx - 1];
      var gapBreak = prev && (prev.y - line.y) > Math.max(line.height, median) * 1.85;
      var questionStart = /^Câu\s+\d+\s*[.:]/.test(line.text) &&
        !(prev && /(đến|đền|từ)\s*$/.test(prev.text));
      if (!para || gapBreak || questionStart) {
        flush();
        para = { type: 'paragraph', y: line.y, lines: [] };
      }
      para.lines.push({
        text: line.text, bold: line.bold || questionStart,
        align: centered ? 'center' : 'left', note: !!line.note
      });
    });
    flush();
    return blocks;
  }

  function blocksTextLength(blocks) {
    var n = 0;
    blocks.forEach(function (b) {
      if (b.text) n += b.text.length;
      if (b.lines) b.lines.forEach(function (l) { n += l.text.length; });
      if (b.rows) b.rows.forEach(function (r) {
        r.forEach(function (c) { n += String(c).length; });
      });
    });
    return n;
  }

  // --- Nhận diện bảng đơn giản thành bảng Word thật ---
  function cellsFromLine(text) {
    var t = String(text || '').trim();
    if (!t || t.length > 220) return null;
    if (/\bA\./.test(t) && /\bB\./.test(t)) return null; // dòng đáp án, không phải bảng
    if (/^Câu\s+\d+/.test(t)) return null;
    if (t.indexOf('|') !== -1) {
      var pipeParts = t.split('|').map(function (s) { return s.trim(); }).filter(Boolean);
      if (pipeParts.length >= 3) return pipeParts;
    }
    if (t.indexOf('\t') !== -1) {
      var tabParts = t.split('\t').map(function (s) { return s.trim(); }).filter(Boolean);
      if (tabParts.length >= 3) return tabParts;
    }
    var brackets = t.match(/\[[^\]]*[\)\]]/g);
    if (brackets && brackets.length >= 3) {
      var prefix = t.slice(0, t.indexOf(brackets[0])).trim();
      return [prefix].concat(brackets.map(function (b) { return b.trim(); }));
    }
    var numRow = t.match(/^(.+?)\s+((?:-?\d+(?:[.,]\d+)?\s+){2,}-?\d+(?:[.,]\d+)?)$/);
    if (numRow) {
      var nums = numRow[2].trim().split(/\s+/);
      if (nums.length >= 3 && numRow[1].length <= 40) return [numRow[1].trim()].concat(nums);
    }
    var spaceParts = t.split(/\s{2,}/).map(function (s) { return s.trim(); }).filter(Boolean);
    if (spaceParts.length >= 3 && spaceParts.every(function (s) { return s.length <= 42; })) {
      return spaceParts;
    }
    return null;
  }

  function detectTablesInBlocks(blocks) {
    var items = [];
    blocks.forEach(function (b, bi) {
      if (b.type === 'paragraph') {
        b.lines.forEach(function (line) {
          items.push({ kind: 'line', line: line, para: bi, y: b.y });
        });
      } else {
        items.push({ kind: 'block', block: b, y: b.y });
      }
    });
    var out = [];
    var pending = [];
    var pendingPara = -1;
    function flushPending() {
      if (!pending.length) return;
      out.push({ type: 'paragraph', y: pending[0].y,
        lines: pending.map(function (it) { return it.line; }) });
      pending = [];
      pendingPara = -1;
    }
    var i = 0;
    while (i < items.length) {
      var item = items[i];
      if (item.kind === 'block') {
        flushPending();
        out.push(item.block);
        i++;
        continue;
      }
      var cells = item.line.note ? null : cellsFromLine(item.line.text);
      if (cells) {
        var rows = [cells];
        var j = i + 1;
        while (j < items.length && items[j].kind === 'line' && !items[j].line.note) {
          var nextCells = cellsFromLine(items[j].line.text);
          if (!nextCells || Math.abs(nextCells.length - cells.length) > 1) break;
          rows.push(nextCells);
          j++;
        }
        if (rows.length >= 2) {
          flushPending();
          var cols = Math.max.apply(null, rows.map(function (r) { return r.length; }));
          rows = rows.map(function (r) {
            var row = r.slice();
            while (row.length < cols) row.push('');
            return row;
          });
          out.push({ type: 'table', rows: rows, y: item.y });
          i = j;
          continue;
        }
      }
      if (pending.length && item.para !== pendingPara) flushPending();
      pending.push(item);
      pendingPara = item.para;
      i++;
    }
    flushPending();
    return out;
  }

  // --- Trích ảnh nhúng trong PDF (hình vẽ, bảng biến thiên dạng ảnh, ảnh scan) ---
  function multiplyMatrix(m1, m2) {
    return [
      m1[0] * m2[0] + m1[1] * m2[2],
      m1[0] * m2[1] + m1[1] * m2[3],
      m1[2] * m2[0] + m1[3] * m2[2],
      m1[2] * m2[1] + m1[3] * m2[3],
      m1[4] * m2[0] + m1[5] * m2[2] + m2[4],
      m1[4] * m2[1] + m1[5] * m2[3] + m2[5]
    ];
  }

  function canvasToJpegData(canvas, quality) {
    return new Promise(function (resolve) {
      canvas.toBlob(function (blob) {
        if (!blob) return resolve(null);
        blob.arrayBuffer().then(function (buf) {
          resolve(new Uint8Array(buf));
        }).catch(function () { resolve(null); });
      }, 'image/jpeg', quality || 0.88);
    });
  }

  function pdfImageToPng(img) {
    return new Promise(function (resolve) {
      try {
        if (!img || !img.width || !img.height || (!img.data && !img.bitmap)) return resolve(null);
        var w = img.width, h = img.height;
        var canvas = document.createElement('canvas');
        canvas.width = w; canvas.height = h;
        var ctx = canvas.getContext('2d');
        if (img.bitmap && !img.data) {
          ctx.fillStyle = '#ffffff';
          ctx.fillRect(0, 0, w, h);
          ctx.drawImage(img.bitmap, 0, 0);
          var maxWb = 1300;
          var outB = document.createElement('canvas');
          outB.width = Math.min(w, maxWb);
          outB.height = Math.round(h * outB.width / w);
          var octxB = outB.getContext('2d');
          octxB.fillStyle = '#ffffff';
          octxB.fillRect(0, 0, outB.width, outB.height);
          octxB.drawImage(canvas, 0, 0, outB.width, outB.height);
          canvasToJpegData(outB, 0.85).then(function (data) {
            if (!data) return resolve(null);
            resolve({ data: data, width: outB.width, height: outB.height });
          });
          return;
        }
        var imageData = ctx.createImageData(w, h);
        var src = img.data, dst = imageData.data;
        var kind = img.kind;
        if (kind === 3) {
          dst.set(src.subarray(0, w * h * 4));
        } else if (kind === 2) {
          for (var i = 0, j = 0; i < w * h; i++, j += 3) {
            dst[i * 4] = src[j]; dst[i * 4 + 1] = src[j + 1];
            dst[i * 4 + 2] = src[j + 2]; dst[i * 4 + 3] = 255;
          }
        } else if (kind === 1) {
          var rowBytes = Math.ceil(w / 8);
          for (var y = 0; y < h; y++) {
            for (var x = 0; x < w; x++) {
              var byte = src[y * rowBytes + (x >> 3)];
              var bit = (byte >> (7 - (x & 7))) & 1;
              var v = bit ? 255 : 0;
              var o = (y * w + x) * 4;
              dst[o] = v; dst[o + 1] = v; dst[o + 2] = v; dst[o + 3] = 255;
            }
          }
        } else if (src.length >= w * h * 4) {
          dst.set(src.subarray(0, w * h * 4));
        } else if (src.length >= w * h * 3) {
          for (var i2 = 0, j2 = 0; i2 < w * h; i2++, j2 += 3) {
            dst[i2 * 4] = src[j2]; dst[i2 * 4 + 1] = src[j2 + 1];
            dst[i2 * 4 + 2] = src[j2 + 2]; dst[i2 * 4 + 3] = 255;
          }
        } else {
          return resolve(null);
        }
        ctx.putImageData(imageData, 0, 0);
        var maxW = 1300;
        var out = document.createElement('canvas');
        out.width = Math.min(w, maxW);
        out.height = Math.round(h * out.width / w);
        var octx = out.getContext('2d');
        octx.fillStyle = '#ffffff';
        octx.fillRect(0, 0, out.width, out.height);
        octx.drawImage(canvas, 0, 0, out.width, out.height);
        canvasToJpegData(out, 0.85).then(function (data) {
          if (!data) return resolve(null);
          resolve({ data: data, width: out.width, height: out.height });
        });
      } catch (e) {
        resolve(null);
      }
    });
  }

  async function extractPageImages(page) {
    var OPS = window.pdfjsLib.OPS;
    var viewport = page.getViewport({ scale: 1 });
    var pageW = viewport.width, pageH = viewport.height;
    var opList;
    try {
      opList = await page.getOperatorList();
    } catch (e) {
      return [];
    }
    var ctm = [1, 0, 0, 1, 0, 0];
    var stack = [];
    var found = [];
    var seen = {};
    for (var i = 0; i < opList.fnArray.length; i++) {
      var fn = opList.fnArray[i];
      var args = opList.argsArray[i];
      if (fn === OPS.save) {
        stack.push(ctm.slice());
      } else if (fn === OPS.restore) {
        ctm = stack.pop() || [1, 0, 0, 1, 0, 0];
      } else if (fn === OPS.transform) {
        ctm = multiplyMatrix(args, ctm);
      } else if (fn === OPS.paintImageXObject || fn === OPS.paintInlineImageXObject ||
                 fn === OPS.paintImageXObjectRepeat) {
        var name = args && args[0];
        var dispW = Math.hypot(ctm[0], ctm[1]);
        var dispH = Math.hypot(ctm[2], ctm[3]);
        var x = ctm[4];
        var yTop = ctm[5] + Math.abs(ctm[3]);
        if (dispW < 28 || dispH < 20) continue;
        var key = String(name) + '@' + Math.round(x) + ',' + Math.round(yTop);
        if (seen[key]) continue;
        seen[key] = true;
        found.push({ name: name, inline: fn === OPS.paintInlineImageXObject ? args[0] : null,
          dispW: dispW, dispH: dispH, x: x, yTop: yTop });
      }
    }
    var blocks = [];
    for (var k = 0; k < found.length; k++) {
      var f = found[k];
      var img = f.inline;
      if (!img) {
        img = await new Promise(function (resolve) {
          try {
            page.objs.get(f.name, function (obj) { resolve(obj); });
          } catch (e) { resolve(null); }
        });
      }
      var png = await pdfImageToPng(img);
      if (!png) continue;
      var fullPage = f.dispW > pageW * 0.72 && f.dispH > pageH * 0.5;
      var docW = fullPage ? 540 : Math.max(120, Math.min(560, Math.round(f.dispW * 1.25)));
      blocks.push({
        type: 'image', data: png.data, fullPage: fullPage, y: f.yTop,
        width: docW, height: Math.round(docW * png.height / png.width)
      });
    }
    return blocks;
  }

  // Chèn ảnh nhỏ đúng vị trí tương đối; ảnh scan cả trang để cuối trang kèm chú thích
  // để công thức/bảng biến thiên còn nguyên dạng ảnh mà không chen giữa chữ OCR.
  function mergeImages(blocks, images, pageNum) {
    if (!images.length) return blocks;
    var inline = images.filter(function (im) { return !im.fullPage; });
    var full = images.filter(function (im) { return im.fullPage; });
    var merged = blocks.slice();
    inline.forEach(function (im) {
      var idx = merged.findIndex(function (b) { return (b.y || 0) < im.y; });
      if (idx === -1) merged.push(im); else merged.splice(idx, 0, im);
    });
    full.forEach(function (im) {
      merged.push({ type: 'note', y: -1,
        text: 'Ảnh trang gốc ' + pageNum + ' (giữ nguyên công thức, hình vẽ và bảng biến thiên):' });
      merged.push(im);
    });
    return merged;
  }

  // --- OCR (Tesseract.js, tiếng Việt + tiếng Anh), giữ từng dòng theo tọa độ ---
  var ocrWorkerPromise = null;
  var ocrProgressCtx = null;

  function loadTesseract() {
    if (window.Tesseract) return Promise.resolve(window.Tesseract);
    return new Promise(function (resolve, reject) {
      var s = document.createElement('script');
      s.src = window.P2W_TESSERACT_SRC ||
        'https://cdn.jsdelivr.net/npm/tesseract.js@5/dist/tesseract.min.js';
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
        var paths = window.P2W_TESSERACT_PATHS || {};
        var options = {
          logger: function (m) {
            if (!ocrProgressCtx) return;
            var ctx = ocrProgressCtx;
            if (m.status === 'recognizing text') {
              var pct = ctx.basePct + Math.round((m.progress || 0) * ctx.spanPct);
              setProgress(pct, 'Đang OCR trang ' + ctx.page + '/' + ctx.totalPages +
                '… ' + Math.round((m.progress || 0) * 100) + '%',
                ctx.detailPrefix + 'OCR lâu hơn chuyển thường, bạn chờ chút nhé.');
            } else if (m.status && /loading|initializing|downloading/i.test(m.status)) {
              setProgress(ctx.basePct, 'Đang tải bộ OCR tiếng Việt…',
                ctx.detailPrefix + 'Lần đầu sẽ lâu hơn một chút.');
            }
          }
        };
        if (paths.workerPath) options.workerPath = paths.workerPath;
        if (paths.corePath) options.corePath = paths.corePath;
        if (paths.langPath) options.langPath = paths.langPath;
        if (paths.gzip !== undefined) options.gzip = paths.gzip;
        return Tesseract.createWorker('vie+eng', 1, options);
      }).then(function (worker) {
        if (worker.setParameters) {
          return worker.setParameters({ preserve_interword_spaces: '1' })
            .then(function () { return worker; })
            .catch(function () { return worker; });
        }
        return worker;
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
    var scale = Math.min(3.5, Math.max(2.2, 2400 / base.width));
    var viewport = page.getViewport({ scale: scale });
    var canvas = document.createElement('canvas');
    canvas.width = Math.floor(viewport.width);
    canvas.height = Math.floor(viewport.height);
    var ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: viewport }).promise;
    return { canvas: canvas, scale: scale, pageWidth: base.width, pageHeight: base.height };
  }

  // Tiền xử lý ảnh trước OCR: xám hóa, kéo tương phản theo phân vị, làm nét nhẹ.
  // Giúp OCR đọc dấu tiếng Việt và nét mảnh tốt hơn trên bản scan mờ.
  function preprocessCanvas(src) {
    var w = src.width, h = src.height;
    var out = document.createElement('canvas');
    out.width = w; out.height = h;
    var ctx = out.getContext('2d');
    ctx.drawImage(src, 0, 0);
    var img = ctx.getImageData(0, 0, w, h);
    var d = img.data;
    var gray = new Uint8ClampedArray(w * h);
    var hist = new Uint32Array(256);
    for (var i = 0, p = 0; i < d.length; i += 4, p++) {
      var g = (d[i] * 0.299 + d[i + 1] * 0.587 + d[i + 2] * 0.114) | 0;
      gray[p] = g;
      hist[g]++;
    }
    var total = w * h;
    var lo = 0, hi = 255, acc = 0;
    for (var v = 0; v < 256; v++) {
      acc += hist[v];
      if (acc >= total * 0.005) { lo = v; break; }
    }
    acc = 0;
    for (var v2 = 255; v2 >= 0; v2--) {
      acc += hist[v2];
      if (acc >= total * 0.005) { hi = v2; break; }
    }
    if (hi - lo < 40) { lo = Math.max(0, lo - 20); hi = Math.min(255, hi + 20); }
    var scale = 255 / Math.max(1, hi - lo);
    var stretched = new Uint8ClampedArray(w * h);
    for (var q = 0; q < total; q++) {
      stretched[q] = (gray[q] - lo) * scale;
    }
    // Làm nét nhẹ (unsharp 3x3) để nét chữ và dấu thanh rõ hơn.
    for (var y = 1; y < h - 1; y++) {
      var row = y * w;
      for (var x = 1; x < w - 1; x++) {
        var idx = row + x;
        var val = stretched[idx] * 2.2 -
          (stretched[idx - 1] + stretched[idx + 1] +
           stretched[idx - w] + stretched[idx + w]) * 0.3;
        var o = idx * 4;
        d[o] = val; d[o + 1] = val; d[o + 2] = val; d[o + 3] = 255;
      }
    }
    for (var e = 0; e < total; e++) {
      if (e < w || e >= total - w || e % w === 0 || e % w === w - 1) {
        var oe = e * 4;
        d[oe] = stretched[e]; d[oe + 1] = stretched[e];
        d[oe + 2] = stretched[e]; d[oe + 3] = 255;
      }
    }
    ctx.putImageData(img, 0, 0);
    return out;
  }

  // Dòng OCR toàn ký hiệu (công thức/bảng biến thiên đọc không tin cậy) -> không để chữ rác,
  // cắt riêng vùng đó thành ảnh chèn đúng vị trí.
  function isGarbageLine(text, confidence) {
    var t = String(text || '').trim();
    if (t.length < 2) return true;
    if (/\bA\./.test(t) && /\bB\./.test(t)) return false;
    var alnum = (t.match(/[0-9A-Za-zÀ-ỹ]/g) || []).length;
    var ratio = alnum / t.length;
    if (ratio < 0.35) return true;
    var symbols = (t.match(/[=<>^√∫∑π∞±×÷≤≥≠→↗↘|\\\/{}[\]()]/g) || []).length;
    if (symbols / t.length > 0.32 && ratio < 0.62) return true;
    if (typeof confidence === 'number' && confidence < 25 && ratio < 0.6) return true;
    if (t.indexOf('|') !== -1) return false; // hàng bảng, giữ để nhận diện bảng
    if (/^(Câu\s+\d+|[A-D]\.)/.test(t)) return false;
    if (typeof confidence === 'number' && confidence < 58 && t.length <= 14 &&
        !/[À-ỹ]{3,}/.test(t)) return true;
    return false;
  }

  function ocrDataToLines(data, scale, pageHeight) {
    var lines = [];
    if (data && Array.isArray(data.lines) && data.lines.length) {
      data.lines.forEach(function (ln) {
        var text = cleanLineText(ln.text || '');
        var bbox = ln.bbox || { x0: 0, y0: 0, x1: 0, y1: 12 };
        var y = pageHeight - bbox.y0 / scale;
        var height = Math.max(8, (bbox.y1 - bbox.y0) / scale);
        if (!text) return;
        lines.push({
          text: text, height: height, y: y,
          xMin: bbox.x0 / scale, xMax: bbox.x1 / scale,
          bold: isCapsLine(text),
          garbage: isGarbageLine(text, ln.confidence),
          bboxPx: { x0: bbox.x0, y0: bbox.y0, x1: bbox.x1, y1: bbox.y1 }
        });
      });
      return lines;
    }
    return String((data && data.text) || '').split('\n')
      .map(function (t, i) {
        return { text: cleanLineText(t), height: 12, y: pageHeight - i * 16,
          xMin: 0, xMax: 0, bold: false, garbage: false, bboxPx: null };
      })
      .filter(function (l) { return l.text && !isGarbageLine(l.text, 100); });
  }

  // Gom các dòng rác liên tiếp (công thức, bảng biến thiên) thành một vùng cắt ảnh.
  // Cho phép nối qua một dòng ngắn ở giữa (ví dụ hàng x của bảng biến thiên).
  function clusterGarbageLines(lines, cropEnabled) {
    var out = [];
    var i = 0;
    while (i < lines.length) {
      var line = lines[i];
      if (!line.garbage) { out.push(line); i++; continue; }
      var cluster = [line];
      var j = i + 1;
      while (j < lines.length) {
        if (lines[j].garbage) { cluster.push(lines[j]); j++; continue; }
        if (lines[j].text.length <= 42 && j + 1 < lines.length && lines[j + 1].garbage) {
          cluster.push(lines[j]);
          j++;
          continue;
        }
        break;
      }
      if (cropEnabled && cluster[0].bboxPx) {
        var x0 = Infinity, y0 = Infinity, x1 = -Infinity, y1 = -Infinity;
        cluster.forEach(function (l) {
          if (!l.bboxPx) return;
          x0 = Math.min(x0, l.bboxPx.x0); y0 = Math.min(y0, l.bboxPx.y0);
          x1 = Math.max(x1, l.bboxPx.x1); y1 = Math.max(y1, l.bboxPx.y1);
        });
        out.push({
          text: '[Ảnh công thức / bảng]', note: true,
          height: cluster[0].height, y: cluster[0].y,
          xMin: cluster[0].xMin, xMax: cluster[0].xMax, bold: false,
          crop: { x0: x0, y0: y0, x1: x1, y1: y1 }
        });
      } else {
        out.push({
          text: '[Công thức / bảng — xem ảnh trang gốc ở cuối trang]', note: true,
          height: cluster[0].height, y: cluster[0].y,
          xMin: cluster[0].xMin, xMax: cluster[0].xMax, bold: false
        });
      }
      i = j;
    }
    return out;
  }

  async function cropRegionToImageBlock(sourceCanvas, crop) {
    var padX = 36, padTop = 240, padBottom = 26;
    var x0 = Math.max(0, Math.floor(crop.x0 - padX));
    var y0 = Math.max(0, Math.floor(crop.y0 - padTop));
    var x1 = Math.min(sourceCanvas.width, Math.ceil(crop.x1 + padX));
    var y1 = Math.min(sourceCanvas.height, Math.ceil(crop.y1 + padBottom));
    var w = Math.max(20, x1 - x0);
    var h = Math.max(16, y1 - y0);
    var out = document.createElement('canvas');
    out.width = w; out.height = h;
    var ctx = out.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, w, h);
    ctx.drawImage(sourceCanvas, x0, y0, w, h, 0, 0, w, h);
    var data = await canvasToJpegData(out, 0.92);
    out.width = 0; out.height = 0;
    if (!data) return null;
    var frac = w / sourceCanvas.width;
    var docW = Math.round(Math.max(190, Math.min(580, frac * 640)));
    return {
      type: 'image', data: data, cropImage: true,
      width: docW, height: Math.round(docW * h / w)
    };
  }

  async function ocrPage(page, pageNum, totalPages, basePct, spanPct, detailPrefix, stats) {
    setProgress(basePct, 'Đang OCR trang ' + pageNum + '/' + totalPages + '…',
      detailPrefix + 'OCR lâu hơn chuyển thường, bạn chờ chút nhé.');
    var worker = await getOcrWorker();
    var rendered = await renderPageCanvas(page);
    var ocrCanvas = rendered.canvas;
    var preprocessed = null;
    if (!preprocessOption || preprocessOption.checked) {
      setProgress(basePct, 'Đang tiền xử lý ảnh trang ' + pageNum + '/' + totalPages + '…',
        detailPrefix + 'Phóng nét, tăng tương phản và khử nhiễu trước khi OCR.');
      // Nhường một nhịp cho giao diện cập nhật trước vòng lặp ảnh nặng.
      await new Promise(function (r) { setTimeout(r, 30); });
      preprocessed = preprocessCanvas(rendered.canvas);
      ocrCanvas = preprocessed;
    }
    ocrProgressCtx = { page: pageNum, totalPages: totalPages,
      basePct: basePct, spanPct: spanPct, detailPrefix: detailPrefix };
    try {
      var result = await worker.recognize(ocrCanvas);
      var rawLines = ocrDataToLines(result && result.data, rendered.scale, rendered.pageHeight);
      var lines = clusterGarbageLines(rawLines, !cropOption || cropOption.checked);
      var blocks = linesToBlocks(lines, rendered.pageWidth);
      // Thay khối crop bằng ảnh cắt thật từ trang gốc.
      var finalBlocks = [];
      for (var i = 0; i < blocks.length; i++) {
        var b = blocks[i];
        if (b.type === 'crop') {
          var imgBlock = await cropRegionToImageBlock(rendered.canvas, b.crop);
          if (imgBlock) {
            imgBlock.y = b.y;
            finalBlocks.push(imgBlock);
            if (stats) stats.crops++;
            continue;
          }
          finalBlocks.push({ type: 'note', y: b.y,
            text: '[Công thức / bảng — xem ảnh trang gốc ở cuối trang]' });
        } else {
          finalBlocks.push(b);
        }
      }
      return finalBlocks;
    } catch (err) {
      var e = new Error('ocr-recognize-failed: ' + String((err && err.message) || err));
      e.isOcrError = true;
      throw e;
    } finally {
      ocrProgressCtx = null;
      rendered.canvas.width = 0;
      rendered.canvas.height = 0;
      if (preprocessed) { preprocessed.width = 0; preprocessed.height = 0; }
    }
  }

  function lineRuns(d, line, size) {
    var runs = [];
    var segments = String(line.text).split('\t');
    segments.forEach(function (seg, i) {
      if (i > 0) runs.push(new d.TextRun({ children: [new d.Tab()] }));
      if (seg) runs.push(new d.TextRun({
        text: seg, bold: !!line.bold, italics: !!line.note,
        size: size || 26, font: 'Times New Roman'
      }));
    });
    return runs;
  }

  // --- Chế độ Giữ nguyên văn: mỗi trang PDF thành một ảnh nét cao phủ kín trang Word ---
  async function renderPageExactImage(page) {
    var base = page.getViewport({ scale: 1 });
    var scale = Math.min(3.2, Math.max(2, 1900 / base.width));
    var viewport = page.getViewport({ scale: scale });
    var canvas = document.createElement('canvas');
    canvas.width = Math.floor(viewport.width);
    canvas.height = Math.floor(viewport.height);
    var ctx = canvas.getContext('2d');
    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    await page.render({ canvasContext: ctx, viewport: viewport }).promise;
    var data = await canvasToJpegData(canvas, 0.92);
    canvas.width = 0;
    canvas.height = 0;
    if (!data) throw new Error('exact-render-failed');
    return { data: data, widthPt: base.width, heightPt: base.height };
  }

  function buildExactDocx(pages) {
    var d = window.docx;
    var sections = pages.map(function (pg) {
      var imgW = Math.round(pg.widthPt * 96 / 72);
      var imgH = Math.max(1, Math.round(pg.heightPt * 96 / 72) - 2);
      return {
        properties: {
          page: {
            size: {
              width: Math.round(pg.widthPt * 20),
              height: Math.round(pg.heightPt * 20)
            },
            margin: { top: 0, bottom: 0, left: 0, right: 0, header: 0, footer: 0 }
          }
        },
        children: [new d.Paragraph({
          alignment: d.AlignmentType.CENTER,
          spacing: { before: 0, after: 0, line: 240, lineRule: d.LineRuleType.AUTO },
          children: [new d.ImageRun({
            data: pg.data, type: 'jpg',
            transformation: { width: imgW, height: imgH }
          })]
        })]
      };
    });
    var doc = new d.Document({ sections: sections });
    return d.Packer.toBlob(doc);
  }

  function buildTableBlock(d, block) {
    var border = { style: d.BorderStyle.SINGLE, size: 6, color: '8A7A63' };
    var borders = { top: border, bottom: border, left: border, right: border,
      insideHorizontal: border, insideVertical: border };
    var rows = block.rows.map(function (row, ri) {
      return new d.TableRow({
        children: row.map(function (cell) {
          return new d.TableCell({
            shading: ri === 0 ? { fill: 'F3E9D7' } : undefined,
            verticalAlign: d.VerticalAlign.CENTER,
            children: [new d.Paragraph({
              alignment: d.AlignmentType.CENTER,
              spacing: { before: 40, after: 40 },
              children: [new d.TextRun({
                text: String(cell || ''), bold: ri === 0,
                size: 24, font: 'Times New Roman'
              })]
            })]
          });
        })
      });
    });
    return new d.Table({
      rows: rows,
      width: { size: 100, type: d.WidthType.PERCENTAGE },
      borders: borders,
      alignment: d.AlignmentType.CENTER
    });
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
            alignment: b.align === 'center' ? d.AlignmentType.CENTER : d.AlignmentType.LEFT,
            spacing: { before: 140, after: 90 },
            tabStops: [{ type: d.TabStopType.RIGHT, position: 10050 }],
            children: lineRuns(d, { text: b.text, bold: true }, b.level === 1 ? 30 : 27)
          }));
        } else if (b.type === 'table') {
          children.push(buildTableBlock(d, b));
          children.push(new d.Paragraph({ spacing: { after: 60 }, children: [] }));
        } else if (b.type === 'image') {
          children.push(new d.Paragraph({
            alignment: d.AlignmentType.CENTER,
            spacing: { before: 80, after: 120 },
            children: [new d.ImageRun({
              data: b.data, type: 'jpg',
              transformation: { width: b.width, height: b.height }
            })]
          }));
        } else if (b.type === 'note') {
          children.push(new d.Paragraph({
            spacing: { before: 160, after: 60 },
            children: [new d.TextRun({
              text: b.text, italics: true, size: 23, font: 'Times New Roman', color: '74300A'
            })]
          }));
        } else {
          var runs = [];
          (b.lines || []).forEach(function (line, i) {
            if (i > 0) runs.push(new d.TextRun({ break: 1 }));
            if (line.segments && line.segments.length) {
              line.segments.forEach(function (seg) {
                if (seg.latex) {
                  runs.push(new d.Math({
                    children: window.P2W_Latex.parseToMath(seg.latex, d)
                  }));
                } else if (seg.text) {
                  lineRuns(d, { text: seg.text, bold: line.bold, note: line.note }, 26)
                    .forEach(function (r) { runs.push(r); });
                }
              });
            } else {
              lineRuns(d, line, 26).forEach(function (r) { runs.push(r); });
            }
          });
          var allCenter = (b.lines || []).length > 0 &&
            (b.lines || []).every(function (l) { return l.align === 'center'; });
          children.push(new d.Paragraph({
            alignment: allCenter ? d.AlignmentType.CENTER : d.AlignmentType.LEFT,
            spacing: { after: 90, line: 330 },
            tabStops: [{ type: d.TabStopType.RIGHT, position: 10050 }],
            children: runs
          }));
        }
      });
    });
    var doc = new d.Document({
      styles: {
        default: {
          document: {
            run: { font: 'Times New Roman', size: 26 },
            paragraph: { spacing: { after: 90 } }
          },
          heading1: {
            run: { font: 'Times New Roman', size: 30, bold: true, color: '2B1D12' },
            paragraph: { spacing: { before: 200, after: 110 } }
          },
          heading2: {
            run: { font: 'Times New Roman', size: 27, bold: true, color: '2B1D12' },
            paragraph: { spacing: { before: 160, after: 90 } }
          }
        }
      },
      sections: [{
        properties: {
          page: {
            size: { width: 11906, height: 16838 },
            margin: { top: 720, bottom: 720, left: 900, right: 900 }
          }
        },
        children: children
      }]
    });
    return d.Packer.toBlob(doc);
  }

  // --- Xem trước nội dung, sửa chữ trực tiếp trước khi tải ---
  function imageUrl(data) {
    var url = URL.createObjectURL(new Blob([data], { type: 'image/jpeg' }));
    previewUrls.push(url);
    return url;
  }

  function renderPreview() {
    if (!previewSection || !previewBody) return;
    previewUrls.forEach(function (u) { URL.revokeObjectURL(u); });
    previewUrls = [];
    previewBody.innerHTML = '';
    if (!results.length) { previewSection.hidden = true; return; }
    var exact = results[0].mode === 'exact';
    if (previewNote) {
      previewNote.textContent = exact
        ? 'Chế độ Giữ nguyên văn: mỗi trang là ảnh giống gốc 100%, không sửa chữ được. Muốn sửa chữ, bạn chọn chế độ Chữ sửa được rồi chọn lại file nhé.'
        : 'Bạn bấm vào chữ để sửa trực tiếp. Muốn thêm công thức sửa được, đặt con trỏ vào đoạn chữ rồi dùng khung LaTeX ở trên. Ảnh công thức và bảng biến thiên trong PDF giữ nguyên dạng ảnh.';
    }
    results.forEach(function (result, ri) {
      if (results.length > 1) {
        var fh = document.createElement('h3');
        fh.className = 'p2w-preview-file';
        fh.textContent = result.name;
        previewBody.appendChild(fh);
      }
      var pages = result.mode === 'exact' ? result.exactPages : result.pagesBlocks;
      pages.forEach(function (page, pi) {
        var pageEl = document.createElement('div');
        pageEl.className = 'p2w-preview-page';
        var label = document.createElement('p');
        label.className = 'p2w-preview-page-label';
        label.textContent = 'Trang ' + (pi + 1) + '/' + pages.length;
        pageEl.appendChild(label);
        if (result.mode === 'exact') {
          var img = document.createElement('img');
          img.src = imageUrl(page.data);
          img.alt = 'Trang ' + (pi + 1) + ' giữ nguyên văn';
          pageEl.appendChild(img);
        } else {
          page.forEach(function (b, bi) {
            var el = null;
            if (b.type === 'heading') {
              el = document.createElement(b.level === 1 ? 'h3' : 'h4');
              if (b.align === 'center') el.className = 'center';
              el.textContent = b.text;
              el.contentEditable = 'true';
            } else if (b.type === 'table') {
              el = document.createElement('table');
              b.rows.forEach(function (row, rowIdx) {
                var tr = document.createElement('tr');
                row.forEach(function (cell, ci) {
                  var td = document.createElement(rowIdx === 0 ? 'th' : 'td');
                  td.textContent = cell;
                  td.contentEditable = 'true';
                  td.dataset.r = ri; td.dataset.p = pi; td.dataset.b = bi;
                  td.dataset.row = rowIdx; td.dataset.cell = ci;
                  tr.appendChild(td);
                });
                el.appendChild(tr);
              });
            } else if (b.type === 'image') {
              el = document.createElement('img');
              el.src = imageUrl(b.data);
              el.alt = b.cropImage ? 'Ảnh công thức / bảng cắt từ bản gốc' : 'Ảnh giữ từ bản gốc';
              el.style.width = Math.min(100, Math.round(b.width / 6)) + '%';
            } else if (b.type === 'note') {
              el = document.createElement('p');
              el.className = 'pv-note';
              el.textContent = b.text;
              el.contentEditable = 'true';
            } else {
              el = document.createElement('p');
              var allCenter = (b.lines || []).length > 0 &&
                (b.lines || []).every(function (l) { return l.align === 'center'; });
              if (allCenter) el.className = 'center';
              (b.lines || []).forEach(function (l, li) {
                if (li > 0) el.appendChild(document.createElement('br'));
                if (l.segments && l.segments.length) {
                  l.segments.forEach(function (seg) {
                    if (seg.latex) el.appendChild(makeFormulaSpan(seg.latex));
                    else if (seg.text) {
                      el.appendChild(document.createTextNode(seg.text.replace(/\t/g, '    ')));
                    }
                  });
                } else {
                  el.appendChild(document.createTextNode((l.text || '').replace(/\t/g, '    ')));
                }
              });
              el.contentEditable = 'true';
            }
            if (el) {
              if (b.type !== 'table') {
                el.dataset.r = ri; el.dataset.p = pi; el.dataset.b = bi;
                el.dataset.bt = b.type;
              }
              pageEl.appendChild(el);
            }
          });
        }
        previewBody.appendChild(pageEl);
      });
    });
    previewSection.hidden = false;
    previewBody.querySelectorAll('[contenteditable="true"]').forEach(function (el) {
      el.addEventListener('input', function () {
        var r = results[Number(el.dataset.r)];
        if (r) {
          r.dirty = true;
          if (results.length === 1) downloadBtn.textContent = 'Tải file Word (bản đã sửa)';
        }
      });
    });
  }

  // Đọc lại chữ người dùng đã sửa trong khung xem trước vào dữ liệu khối.
  function syncPreviewEdits(result, ri) {
    if (!previewBody || result.mode !== 'text') return;
    previewBody.querySelectorAll('[data-r="' + ri + '"]').forEach(function (el) {
      var page = result.pagesBlocks[Number(el.dataset.p)];
      if (!page) return;
      var block = page[Number(el.dataset.b)];
      if (!block) return;
      if (block.type === 'table') {
        var row = block.rows[Number(el.dataset.row)];
        if (row) row[Number(el.dataset.cell)] = el.textContent.trim();
      } else if (block.type === 'heading' || block.type === 'note') {
        block.text = el.innerText.trim();
      } else if (block.type === 'paragraph') {
        var domLines = domToLines(el);
        block.lines = domLines.map(function (segments, i) {
          var old = block.lines[i] || {};
          return {
            text: segments.map(function (seg) { return seg.text || ''; }).join(''),
            segments: segments,
            bold: !!old.bold, align: old.align || 'left', note: !!old.note
          };
        }).filter(function (l, i, arr) {
          return l.text.trim() ||
            l.segments.some(function (seg) { return !!seg.latex; }) ||
            (i > 0 && i < arr.length - 1);
        });
      }
    });
  }

  async function ensureResultBlob(result, ri) {
    if (result.blob && !result.dirty) return result.blob;
    if (result.mode === 'text') syncPreviewEdits(result, ri);
    result.blob = result.mode === 'exact'
      ? await buildExactDocx(result.exactPages)
      : await buildDocx(result.pagesBlocks);
    if (result.url) URL.revokeObjectURL(result.url);
    result.url = URL.createObjectURL(result.blob);
    result.dirty = false;
    return result.blob;
  }

  async function downloadResult(result, ri) {
    await ensureResultBlob(result, ri);
    var a = document.createElement('a');
    a.href = result.url;
    a.download = result.name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    if (results.length === 1) downloadBtn.textContent = 'Tải file Word';
  }

  function renderDownloadList() {
    if (!downloadList) return;
    downloadList.innerHTML = '';
    if (results.length <= 1) { downloadList.hidden = true; return; }
    results.forEach(function (result, ri) {
      var btn = document.createElement('button');
      btn.type = 'button';
      btn.className = 'p2w-download-item';
      btn.textContent = 'Tải ' + result.name;
      btn.addEventListener('click', function () { downloadResult(result, ri); });
      downloadList.appendChild(btn);
    });
    downloadList.hidden = false;
  }

  async function convertFiles(fileList) {
    if (busy || !fileList || !fileList.length) return;
    var files = Array.prototype.slice.call(fileList);
    showError('');
    clearResults();

    var valid = [];
    var rejected = [];
    files.forEach(function (file) {
      if (!/\.pdf$/i.test(file.name) && file.type !== 'application/pdf') {
        rejected.push(file.name + ' (không phải PDF)');
      } else if (file.size > MAX_BYTES) {
        rejected.push(file.name + ' (nặng hơn 50 MB)');
      } else {
        valid.push(file);
      }
    });
    if (rejected.length) {
      showError('Mình bỏ qua file chưa hợp lệ: ' + rejected.join(', ') + '.');
    }
    if (!valid.length) {
      setProgress(0, 'Chưa chọn file', '');
      return;
    }
    if (!window.pdfjsLib || !window.docx) {
      showError('Thư viện chuyển đổi chưa tải xong. Bạn kiểm tra mạng rồi tải lại trang giúp mình nhé.');
      return;
    }

    busy = true;
    var exactMode = !modeText || !modeText.checked;
    var merge = !mergeOption || mergeOption.checked || valid.length === 1;
    fileInfo.hidden = false;
    fileInfo.textContent = valid.length === 1
      ? 'Đã chọn: ' + valid[0].name + ' (' + fmtSize(valid[0].size) + ')'
      : 'Đã chọn ' + valid.length + ' file PDF' + (merge ? ', sẽ gộp thành một file Word.' : ', mỗi file một Word riêng.');
    setProgress(3, 'Đang đọc file PDF…', '');
    try {
      // Mở trước tất cả để biết tổng số trang, tiến trình chạy đều và rõ.
      var docs = [];
      var totalPagesAll = 0;
      for (var fi = 0; fi < valid.length; fi++) {
        var buf = await valid[fi].arrayBuffer();
        var pdf = await window.pdfjsLib.getDocument({ data: buf }).promise;
        docs.push({ file: valid[fi], pdf: pdf });
        totalPagesAll += pdf.numPages;
      }
      if (valid.length === 1) {
        fileInfo.textContent = 'Đã chọn: ' + valid[0].name + ' (' +
          fmtSize(valid[0].size) + ') · ' + totalPagesAll + ' trang';
      } else {
        fileInfo.textContent = 'Đã chọn ' + valid.length + ' file PDF · tổng ' +
          totalPagesAll + ' trang' + (merge ? ' · gộp thành một file Word' : ' · mỗi file một Word riêng');
      }

      var stats = { ocrPages: 0, images: 0, tables: 0, crops: 0, chars: 0 };
      var donePages = 0;
      var perFile = [];
      for (var di = 0; di < docs.length; di++) {
        var doc = docs[di];
        var detailPrefix = docs.length > 1
          ? 'File ' + (di + 1) + '/' + docs.length + ' · ' + doc.file.name + ' · '
          : '';
        if (exactMode) {
          var exactPages = [];
          for (var ep = 1; ep <= doc.pdf.numPages; ep++) {
            var pctE = 3 + Math.round((donePages / totalPagesAll) * 88);
            setProgress(pctE, 'Đang giữ nguyên văn… trang ' + ep + '/' + doc.pdf.numPages,
              detailPrefix + 'Mỗi trang thành ảnh nét cao phủ kín trang Word.');
            var exactPage = await doc.pdf.getPage(ep);
            exactPages.push(await renderPageExactImage(exactPage));
            donePages++;
            setProgress(3 + Math.round((donePages / totalPagesAll) * 88),
              'Đang giữ nguyên văn… trang ' + ep + '/' + doc.pdf.numPages, detailPrefix);
          }
          perFile.push({ file: doc.file, exactPages: exactPages });
        } else {
          var forceOcr = !!(ocrOption && ocrOption.checked);
          var keepImages = !imageOption || imageOption.checked;
          var keepTables = !tableOption || tableOption.checked;
          var pagesBlocks = [];
          for (var p = 1; p <= doc.pdf.numPages; p++) {
            var basePct = 3 + Math.round((donePages / totalPagesAll) * 88);
            var spanPct = Math.max(1, Math.round(88 / totalPagesAll));
            setProgress(basePct, 'Đang chuyển đổi… trang ' + p + '/' + doc.pdf.numPages, detailPrefix);
            var page = await doc.pdf.getPage(p);
            var viewport = page.getViewport({ scale: 1 });
            var tc = await page.getTextContent();
            var blocks = linesToBlocks(pageToLines(tc.items), viewport.width);
            var pageChars = blocksTextLength(blocks);
            if (forceOcr || pageChars < 20) {
              var ocrBlocks = await ocrPage(page, p, doc.pdf.numPages,
                basePct, spanPct, detailPrefix, stats);
              var ocrChars = blocksTextLength(ocrBlocks);
              if (ocrChars > pageChars) {
                blocks = ocrBlocks;
                pageChars = ocrChars;
                stats.ocrPages++;
              }
            }
            if (keepTables) {
              blocks = detectTablesInBlocks(blocks);
              stats.tables += blocks.filter(function (b) { return b.type === 'table'; }).length;
            }
            if (keepImages) {
              var images = await extractPageImages(page);
              stats.images += images.length;
              blocks = mergeImages(blocks, images, p);
            }
            stats.chars += pageChars;
            pagesBlocks.push(blocks);
            donePages++;
            setProgress(3 + Math.round((donePages / totalPagesAll) * 88),
              'Đang chuyển đổi… trang ' + p + '/' + doc.pdf.numPages, detailPrefix);
          }
          perFile.push({ file: doc.file, pagesBlocks: pagesBlocks });
        }
      }

      if (!exactMode && stats.chars < 10 && stats.images === 0 && stats.crops === 0) {
        showError('Mình chưa đọc được chữ nào trong PDF này, kể cả bằng OCR. Ảnh scan có thể quá mờ hoặc quá nhỏ, bạn thử file rõ hơn giúp mình nhé.');
        setProgress(0, 'Chưa chuyển được', '');
        return;
      }

      setProgress(94, 'Đang tạo file Word…', 'Đang đóng gói .docx và dựng khung xem trước.');
      if (merge) {
        var mergedName = valid.length === 1
          ? valid[0].name.replace(/\.pdf$/i, '') + '.docx'
          : valid[0].name.replace(/\.pdf$/i, '') + '-va-' + (valid.length - 1) + '-file-gop.docx';
        if (exactMode) {
          var allExact = [];
          perFile.forEach(function (pf) { allExact = allExact.concat(pf.exactPages); });
          results = [{ name: mergedName, mode: 'exact', exactPages: allExact, blob: null, url: null, dirty: false }];
        } else {
          var allBlocks = [];
          perFile.forEach(function (pf) {
            if (perFile.length > 1) {
              allBlocks.push([{ type: 'heading', level: 1, align: 'center',
                text: pf.file.name.replace(/\.pdf$/i, ''), y: 0 }]);
            }
            allBlocks = allBlocks.concat(pf.pagesBlocks);
          });
          results = [{ name: mergedName, mode: 'text', pagesBlocks: allBlocks, blob: null, url: null, dirty: false }];
        }
      } else {
        results = perFile.map(function (pf) {
          return exactMode
            ? { name: pf.file.name.replace(/\.pdf$/i, '') + '.docx', mode: 'exact',
                exactPages: pf.exactPages, blob: null, url: null, dirty: false }
            : { name: pf.file.name.replace(/\.pdf$/i, '') + '.docx', mode: 'text',
                pagesBlocks: pf.pagesBlocks, blob: null, url: null, dirty: false };
        });
      }
      for (var ri = 0; ri < results.length; ri++) {
        await ensureResultBlob(results[ri], ri);
      }
      renderPreview();
      renderDownloadList();
      downloadBtn.disabled = false;
      downloadBtn.textContent = results.length > 1 ? 'Tải tất cả file Word' : 'Tải file Word';
      var summary = exactMode
        ? 'Giữ nguyên văn xong · ' + totalPagesAll + ' trang · giống gốc 100%, không sửa chữ được'
        : 'Chuyển đổi xong · ' + totalPagesAll + ' trang' +
          (stats.ocrPages ? ' · OCR ' + stats.ocrPages + ' trang' : '') +
          (stats.tables ? ' · ' + stats.tables + ' bảng thật' : '') +
          (stats.crops ? ' · ' + stats.crops + ' ảnh công thức/bảng' : '') +
          (stats.images ? ' · giữ ' + stats.images + ' ảnh' : '');
      setProgress(100, summary,
        exactMode ? 'Xem trước ở dưới rồi bấm Tải file Word nhé.'
                  : 'Xem trước và sửa chữ ở dưới, xong bấm Tải file Word nhé.');
      if (previewSection && previewSection.scrollIntoView) {
        previewSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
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
      setProgress(0, 'Chưa chuyển được', '');
    } finally {
      busy = false;
    }
  }

  function syncModeUI() {
    var exact = !modeText || !modeText.checked;
    if (textOptions) {
      textOptions.classList.toggle('is-disabled', exact);
      [imageOption, tableOption, cropOption, ocrOption, preprocessOption]
        .forEach(function (input) { if (input) input.disabled = exact; });
      if (mergeOption) mergeOption.disabled = false;
    }
  }
  function invalidateOnChange() {
    if (!busy && results.length) {
      clearResults();
      setProgress(0, 'Đã đổi tùy chọn, bạn chọn lại file PDF giúp mình nhé', '');
    }
  }
  [modeExact, modeText].forEach(function (radio) {
    if (!radio) return;
    radio.addEventListener('change', function () {
      syncModeUI();
      invalidateOnChange();
    });
  });
  [imageOption, tableOption, cropOption, ocrOption, preprocessOption, mergeOption]
    .forEach(function (input) {
      if (input) input.addEventListener('change', invalidateOnChange);
    });
  syncModeUI();

  chooseBtn.addEventListener('click', function (e) { e.stopPropagation(); fileInput.click(); });
  dropZone.addEventListener('click', function () { fileInput.click(); });
  dropZone.addEventListener('keydown', function (e) {
    if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); fileInput.click(); }
  });
  fileInput.addEventListener('change', function () {
    if (fileInput.files && fileInput.files.length) convertFiles(fileInput.files);
    fileInput.value = '';
  });
  ['dragenter', 'dragover'].forEach(function (ev) {
    dropZone.addEventListener(ev, function (e) { e.preventDefault(); dropZone.classList.add('dragging'); });
  });
  ['dragleave', 'drop'].forEach(function (ev) {
    dropZone.addEventListener(ev, function (e) { e.preventDefault(); dropZone.classList.remove('dragging'); });
  });
  dropZone.addEventListener('drop', function (e) {
    var f = e.dataTransfer && e.dataTransfer.files;
    if (f && f.length) convertFiles(f);
  });
  downloadBtn.addEventListener('click', async function () {
    if (!results.length) return;
    for (var i = 0; i < results.length; i++) {
      await downloadResult(results[i], i);
      if (i + 1 < results.length) {
        await new Promise(function (r) { setTimeout(r, 450); });
      }
    }
  });

  // --- Khung LaTeX: xem trước, chèn vào nội dung, tải Word công thức sửa được ---
  function makeFormulaSpan(latex) {
    var span = document.createElement('span');
    span.className = 'p2w-formula';
    span.contentEditable = 'false';
    span.dataset.latex = latex;
    span.title = 'Công thức LaTeX: ' + latex;
    if (window.katex) {
      try {
        window.katex.render(latex, span, { throwOnError: true });
        return span;
      } catch (e) { /* rơi xuống hiện mã thô */ }
    }
    span.textContent = latex;
    return span;
  }

  // Đọc một đoạn xem trước thành các dòng gồm đoạn chữ và công thức LaTeX.
  function domToLines(el) {
    var lines = [[]];
    function cur() { return lines[lines.length - 1]; }
    function pushText(text) {
      String(text).replace(/\r/g, '').split('\n').forEach(function (part, i) {
        if (i > 0) lines.push([]);
        if (!part) return;
        var segs = cur();
        var last = segs[segs.length - 1];
        if (last && typeof last.text === 'string') last.text += part;
        else segs.push({ text: part });
      });
    }
    function walk(node) {
      if (node.nodeType === 3) { pushText(node.nodeValue); return; }
      if (node.nodeType !== 1) return;
      if (node.classList && node.classList.contains('p2w-formula')) {
        cur().push({ latex: node.dataset.latex || '' });
        return;
      }
      if (node.tagName === 'BR') { lines.push([]); return; }
      var blocky = /^(DIV|P|LI)$/.test(node.tagName);
      if (blocky && cur().length) lines.push([]);
      Array.prototype.forEach.call(node.childNodes, walk);
      if (blocky) lines.push([]);
    }
    Array.prototype.forEach.call(el.childNodes, walk);
    while (lines.length > 1 && !lines[0].length) lines.shift();
    while (lines.length > 1 && !lines[lines.length - 1].length) lines.pop();
    return lines;
  }

  function latexShowError(msg) {
    if (!latexError) return;
    latexError.textContent = msg || '';
    latexError.hidden = !msg;
  }
  function latexShowStatus(msg) {
    if (!latexStatus) return;
    latexStatus.textContent = msg || '';
    latexStatus.hidden = !msg;
  }
  function currentLatex() {
    return latexInput ? latexInput.value.trim()
      .replace(/^\$\$?/, '').replace(/\$\$?$/, '').trim() : '';
  }
  function updateLatexPreview() {
    if (!latexPreview) return;
    var latex = currentLatex();
    latexShowStatus('');
    if (!latex) {
      latexPreview.textContent = 'Công thức sẽ hiện ở đây';
      latexShowError('');
      return;
    }
    try {
      if (!window.P2W_Latex) throw new Error('Bộ chuyển LaTeX chưa tải xong, bạn chờ ít giây rồi thử lại nhé.');
      window.P2W_Latex.validate(latex);
    } catch (e) {
      latexPreview.textContent = 'Công thức chưa đúng, bạn xem dòng báo lỗi bên dưới nhé';
      latexShowError(e.message);
      return;
    }
    latexShowError('');
    if (window.katex) {
      try {
        window.katex.render(latex, latexPreview, { throwOnError: true, displayMode: true });
        return;
      } catch (e) {
        latexPreview.textContent = latex;
        latexShowError('Mã LaTeX này xem trước chưa vẽ được, bạn kiểm tra lại dấu ngoặc và tên lệnh nhé.');
        return;
      }
    }
    latexPreview.textContent = latex;
  }

  function markResultDirty(result) {
    result.dirty = true;
    if (results.length === 1) downloadBtn.textContent = 'Tải file Word (bản đã sửa)';
  }

  function insertLatex() {
    var latex = currentLatex();
    latexShowStatus('');
    try {
      if (!window.P2W_Latex) throw new Error('Bộ chuyển LaTeX chưa tải xong, bạn chờ ít giây rồi thử lại nhé.');
      window.P2W_Latex.validate(latex);
    } catch (e) {
      latexShowError(e.message);
      if (latexInput) latexInput.focus();
      return;
    }
    latexShowError('');

    // 1) Chèn đúng vị trí con trỏ trong đoạn xem trước.
    if (lastCaret && lastCaret.el && document.contains(lastCaret.el) &&
        results[lastCaret.r] && results[lastCaret.r].mode === 'text') {
      var range = lastCaret.range;
      range.deleteContents();
      var span = makeFormulaSpan(latex);
      range.insertNode(span);
      var after = document.createTextNode(' ');
      span.parentNode.insertBefore(after, span.nextSibling);
      var sel = window.getSelection();
      if (sel) {
        var r2 = document.createRange();
        r2.setStartAfter(after);
        r2.collapse(true);
        sel.removeAllRanges();
        sel.addRange(r2);
        lastCaret = { el: lastCaret.el, r: lastCaret.r, range: r2.cloneRange() };
      }
      markResultDirty(results[lastCaret.r]);
      latexShowStatus('Đã chèn công thức vào đúng chỗ con trỏ. Bạn bấm Tải file Word là công thức sửa được nằm trong file.');
      return;
    }

    // 2) Đang ở chế độ Giữ nguyên văn thì không chèn vào ảnh được.
    if (results.length && results[0].mode === 'exact') {
      latexShowError('Bạn đang ở chế độ Giữ nguyên văn nên chưa chèn công thức vào ảnh được. ' +
        'Bạn chọn chế độ Chữ sửa được rồi chọn lại file, hoặc bấm "Tải Word chỉ chứa công thức".');
      return;
    }

    // 3) Chưa có nội dung: tạo tài liệu mới chỉ chứa công thức.
    if (!results.length) {
      results = [{
        name: 'cong-thuc-latex.docx', mode: 'text', dirty: true,
        pagesBlocks: [[{
          type: 'paragraph',
          lines: [{ text: '', segments: [{ latex: latex }], align: 'center' }]
        }]]
      }];
      renderPreview();
      renderDownloadList();
      downloadBtn.disabled = false;
      downloadBtn.textContent = 'Tải file Word';
      latexShowStatus('Đã tạo tài liệu mới chứa công thức ở khung xem trước bên dưới. Bạn chèn thêm hoặc bấm Tải file Word nhé.');
      if (previewSection && previewSection.scrollIntoView) {
        previewSection.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }
      return;
    }

    // 4) Có nội dung chữ sửa được: thêm đoạn công thức ở cuối tài liệu.
    var result = results[results.length - 1];
    var lastPage = result.pagesBlocks[result.pagesBlocks.length - 1];
    lastPage.push({
      type: 'paragraph',
      lines: [{ text: '', segments: [{ latex: latex }], align: 'center' }]
    });
    markResultDirty(result);
    renderPreview();
    latexShowStatus('Đã thêm công thức ở cuối tài liệu trong khung xem trước. Muốn chèn giữa đoạn, bạn đặt con trỏ vào đoạn chữ rồi chèn lại nhé.');
  }

  async function downloadLatexOnly() {
    var latex = currentLatex();
    latexShowStatus('');
    try {
      if (!window.P2W_Latex) throw new Error('Bộ chuyển LaTeX chưa tải xong, bạn chờ ít giây rồi thử lại nhé.');
      window.P2W_Latex.validate(latex);
      if (!window.docx) throw new Error('Thư viện Word chưa tải xong, bạn kiểm tra mạng rồi thử lại nhé.');
    } catch (e) {
      latexShowError(e.message);
      if (latexInput) latexInput.focus();
      return;
    }
    latexShowError('');
    var blob = await buildDocx([[{
      type: 'paragraph',
      lines: [{ text: '', segments: [{ latex: latex }], align: 'center' }]
    }]]);
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url;
    a.download = 'cong-thuc-latex.docx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
    latexShowStatus('Đã tải file Word chỉ chứa công thức. Mở bằng Word, bấm vào công thức là sửa được.');
  }

  if (latexInput) {
    latexInput.addEventListener('input', updateLatexPreview);
    latexInput.addEventListener('keydown', function (e) {
      if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) {
        e.preventDefault();
        insertLatex();
      }
    });
  }
  document.querySelectorAll('.p2w-latex-chips button').forEach(function (btn) {
    btn.addEventListener('click', function () {
      if (!latexInput) return;
      latexInput.value = btn.dataset.latex || '';
      updateLatexPreview();
      latexInput.focus();
    });
  });
  if (latexInsertBtn) latexInsertBtn.addEventListener('click', insertLatex);
  if (latexOnlyBtn) latexOnlyBtn.addEventListener('click', downloadLatexOnly);

  // Nhớ vị trí con trỏ trong đoạn xem trước để chèn đúng chỗ.
  document.addEventListener('selectionchange', function () {
    var sel = window.getSelection();
    if (!sel || !sel.rangeCount || !previewBody) return;
    var node = sel.anchorNode;
    var el = node && node.nodeType === 1 ? node : (node && node.parentElement);
    var para = el && el.closest ? el.closest('[data-bt="paragraph"]') : null;
    if (para && previewBody.contains(para)) {
      lastCaret = {
        el: para,
        r: Number(para.dataset.r),
        range: sel.getRangeAt(0).cloneRange()
      };
    }
  });

})();
