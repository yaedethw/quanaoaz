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
  var imageOption = document.getElementById('image-option');
  var modeExact = document.getElementById('mode-exact');
  var modeText = document.getElementById('mode-text');
  var textOptions = document.getElementById('text-options');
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
  // Khoảng trống ngang lớn (hai cột tiêu đề) thành dấu tab để giữ hai phía.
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
      var text = line.text
        .replace(/\s+(KIỂM TRA\s)/, '\n$1')
        .replace(/\s+(MÔN\s*:)/, '\n$1')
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
      var parts = rawParts;
      parts.forEach(function (part, i) {
        var text = part.trim();
        if (!text) return;
        out.push({
          text: text, height: line.height, y: line.y - i * 0.01,
          xMin: i === 0 ? line.xMin : 0, xMax: line.xMax, bold: line.bold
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
      var centered = pageWidth && line.xMin > pageWidth * 0.2 &&
        line.xMax < pageWidth * 0.92 && line.text.length <= 90;
      var isPart = /^(PHẦN|Phần|PHAN)\s+[IVX]+\b/.test(line.text);
      var isHeading = isPart ||
        (line.height >= median * 1.3 && line.text.length <= 120) ||
        ((line.bold || isCapsLine(line.text)) && line.text.length <= 90 &&
          /^(SỞ|TRƯỜNG|ĐỀ|KIỂM TRA|PHÒNG|UBND|BỘ)\b/.test(line.text));
      if (isHeading) {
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
        align: centered ? 'center' : 'left'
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
    });
    return n;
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

  function pdfImageToPng(img) {
    return new Promise(function (resolve) {
      try {
        if (!img || !img.width || !img.height || !img.data) return resolve(null);
        var w = img.width, h = img.height;
        var canvas = document.createElement('canvas');
        canvas.width = w; canvas.height = h;
        var ctx = canvas.getContext('2d');
        var imageData = ctx.createImageData(w, h);
        var src = img.data, dst = imageData.data;
        var kind = img.kind;
        if (kind === 3) { // RGBA
          dst.set(src.subarray(0, w * h * 4));
        } else if (kind === 2) { // RGB
          for (var i = 0, j = 0; i < w * h; i++, j += 3) {
            dst[i * 4] = src[j]; dst[i * 4 + 1] = src[j + 1];
            dst[i * 4 + 2] = src[j + 2]; dst[i * 4 + 3] = 255;
          }
        } else if (kind === 1) { // grayscale 1bpp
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
        // Thu nhỏ + nén JPEG cho file Word nhẹ, nền trắng cho ảnh trong suốt.
        var maxW = 1300;
        var out = document.createElement('canvas');
        out.width = Math.min(w, maxW);
        out.height = Math.round(h * out.width / w);
        var octx = out.getContext('2d');
        octx.fillStyle = '#ffffff';
        octx.fillRect(0, 0, out.width, out.height);
        octx.drawImage(canvas, 0, 0, out.width, out.height);
        out.toBlob(function (blob) {
          if (!blob) return resolve(null);
          blob.arrayBuffer().then(function (buf) {
            resolve({ data: new Uint8Array(buf), width: out.width, height: out.height });
          }).catch(function () { resolve(null); });
        }, 'image/jpeg', 0.85);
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
        if (dispW < 28 || dispH < 20) continue; // bỏ icon/trang trí quá nhỏ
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
    var scale = Math.min(3, Math.max(2, 2000 / base.width));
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

  // Dòng OCR toàn ký hiệu (công thức/bảng biến thiên đọc không tin cậy) -> bỏ chữ rác,
  // thay bằng một ghi chú trỏ tới ảnh trang gốc.
  function isGarbageLine(text, confidence) {
    var t = String(text || '').trim();
    if (t.length < 2) return true;
    if (/\bA\./.test(t) && /\bB\./.test(t)) return false; // dòng đáp án, giữ lại
    var alnum = (t.match(/[0-9A-Za-zÀ-ỹ]/g) || []).length;
    var ratio = alnum / t.length;
    if (ratio < 0.35) return true;
    if (typeof confidence === 'number' && confidence < 25 && ratio < 0.6) return true;
    return false;
  }

  function ocrDataToLines(data, scale, pageHeight) {
    var lines = [];
    var garbageRun = false;
    if (data && Array.isArray(data.lines) && data.lines.length) {
      data.lines.forEach(function (ln) {
        var text = cleanLineText(ln.text || '');
        var bbox = ln.bbox || { x0: 0, y0: 0, x1: 0, y1: 12 };
        var y = pageHeight - bbox.y0 / scale;
        var height = Math.max(8, (bbox.y1 - bbox.y0) / scale);
        if (!text) return;
        if (isGarbageLine(text, ln.confidence)) {
          if (!garbageRun) {
            lines.push({ text: '[Công thức / bảng — xem ảnh trang gốc ở cuối trang]',
              height: height, y: y, xMin: bbox.x0 / scale, xMax: bbox.x1 / scale,
              bold: false, note: true });
            garbageRun = true;
          }
          return;
        }
        garbageRun = false;
        lines.push({
          text: text, height: height, y: y,
          xMin: bbox.x0 / scale, xMax: bbox.x1 / scale,
          bold: isCapsLine(text)
        });
      });
      return lines;
    }
    // Dự phòng: không có dữ liệu dòng thì giữ ngắt dòng của văn bản OCR.
    return String((data && data.text) || '').split('\n')
      .map(function (t, i) {
        return { text: cleanLineText(t), height: 12, y: pageHeight - i * 16,
          xMin: 0, xMax: 0, bold: false };
      })
      .filter(function (l) { return l.text && !isGarbageLine(l.text, 100); });
  }

  async function ocrPage(page, pageNum, totalPages, basePct, spanPct) {
    setProgress(basePct, 'Đang OCR trang ' + pageNum + '/' + totalPages + '… OCR lâu hơn chuyển thường, bạn chờ chút nhé');
    var worker = await getOcrWorker();
    var rendered = await renderPageCanvas(page);
    ocrProgressCtx = { page: pageNum, totalPages: totalPages, basePct: basePct, spanPct: spanPct };
    try {
      var result = await worker.recognize(rendered.canvas);
      var lines = ocrDataToLines(result && result.data, rendered.scale, rendered.pageHeight);
      return linesToBlocks(lines, rendered.pageWidth);
    } catch (err) {
      var e = new Error('ocr-recognize-failed: ' + String((err && err.message) || err));
      e.isOcrError = true;
      throw e;
    } finally {
      ocrProgressCtx = null;
      rendered.canvas.width = 0;
      rendered.canvas.height = 0;
    }
  }

  function lineRuns(d, line, size) {
    var runs = [];
    var segments = String(line.text).split('\t');
    segments.forEach(function (seg, i) {
      if (i > 0) runs.push(new d.TextRun({ children: [new d.Tab()] }));
      if (seg) runs.push(new d.TextRun({
        text: seg, bold: !!line.bold, size: size || 26, font: 'Times New Roman'
      }));
    });
    return runs;
  }

  // --- Chế độ Giữ nguyên văn: mỗi trang PDF thành một ảnh nét cao phủ kín trang Word ---
  // Giống gốc 100% (công thức, bảng biến thiên, bố cục), đổi lại không sửa chữ được.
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
    var blob = await new Promise(function (resolve) {
      canvas.toBlob(resolve, 'image/jpeg', 0.92);
    });
    canvas.width = 0;
    canvas.height = 0;
    if (!blob) throw new Error('exact-render-failed');
    var buf = await blob.arrayBuffer();
    return { data: new Uint8Array(buf), widthPt: base.width, heightPt: base.height };
  }

  function buildExactDocx(pages) {
    var d = window.docx;
    var sections = pages.map(function (pg) {
      // Kích thước trang Word khớp đúng trang PDF, lề 0, ảnh phủ kín trang.
      // Trừ 2px chiều cao để ảnh không tràn sang trang trống kế tiếp.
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

  function buildDocx(pagesBlocks) {
    var d = window.docx;
    var children = [];
    pagesBlocks.forEach(function (blocks, pageIdx) {
      if (pageIdx > 0) children.push(new d.Paragraph({ children: [new d.PageBreak()] }));
      blocks.forEach(function (b) {
        if (b.type === 'heading') {
          children.push(new d.Paragraph({
            alignment: b.align === 'center' ? d.AlignmentType.CENTER : d.AlignmentType.LEFT,
            spacing: { before: 120, after: 80 },
            tabStops: [{ type: d.TabStopType.RIGHT, position: 9350 }],
            children: lineRuns(d, { text: b.text, bold: true }, b.level === 1 ? 30 : 27)
          }));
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
            lineRuns(d, line, 26).forEach(function (r) { runs.push(r); });
          });
          var allCenter = (b.lines || []).every(function (l) { return l.align === 'center'; });
          children.push(new d.Paragraph({
            alignment: allCenter ? d.AlignmentType.CENTER : d.AlignmentType.LEFT,
            spacing: { after: 90, line: 330 },
            tabStops: [{ type: d.TabStopType.RIGHT, position: 9350 }],
            children: runs
          }));
        }
      });
    });
    var doc = new d.Document({
      sections: [{
        properties: {
          page: { margin: { top: 640, bottom: 640, left: 720, right: 720 } }
        },
        children: children
      }]
    });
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
      var exactMode = !modeText || !modeText.checked;
      if (exactMode) {
        var exactPages = [];
        for (var ep = 1; ep <= pdf.numPages; ep++) {
          setProgress(4 + Math.round(((ep - 1) / pdf.numPages) * 86),
            'Đang giữ nguyên văn… trang ' + ep + '/' + pdf.numPages);
          var exactPage = await pdf.getPage(ep);
          exactPages.push(await renderPageExactImage(exactPage));
          setProgress(4 + Math.round((ep / pdf.numPages) * 86),
            'Đang giữ nguyên văn… trang ' + ep + '/' + pdf.numPages);
        }
        setProgress(94, 'Đang tạo file Word…');
        var exactBlob = await buildExactDocx(exactPages);
        downloadUrl = URL.createObjectURL(exactBlob);
        downloadName = file.name.replace(/\.pdf$/i, '') + '.docx';
        downloadBtn.disabled = false;
        setProgress(100, 'Giữ nguyên văn xong · ' + pdf.numPages +
          ' trang · giống gốc 100%, không sửa chữ được');
        return;
      }
      var forceOcr = !!(ocrOption && ocrOption.checked);
      var keepImages = !imageOption || imageOption.checked;
      var pagesBlocks = [];
      var totalChars = 0;
      var ocrPages = 0;
      var imageCount = 0;
      for (var p = 1; p <= pdf.numPages; p++) {
        var page = await pdf.getPage(p);
        var viewport = page.getViewport({ scale: 1 });
        var tc = await page.getTextContent();
        var blocks = linesToBlocks(pageToLines(tc.items), viewport.width);
        var pageChars = blocksTextLength(blocks);
        var basePct = 4 + Math.round(((p - 1) / pdf.numPages) * 86);
        var spanPct = Math.max(1, Math.round(86 / pdf.numPages));
        if (forceOcr || pageChars < 20) {
          var ocrBlocks = await ocrPage(page, p, pdf.numPages, basePct, spanPct);
          var ocrChars = blocksTextLength(ocrBlocks);
          if (ocrChars > pageChars) {
            blocks = ocrBlocks;
            pageChars = ocrChars;
            ocrPages++;
          }
        }
        if (keepImages) {
          var images = await extractPageImages(page);
          imageCount += images.length;
          blocks = mergeImages(blocks, images, p);
        }
        totalChars += pageChars;
        pagesBlocks.push(blocks);
        setProgress(4 + Math.round((p / pdf.numPages) * 86),
          'Đang chuyển đổi… trang ' + p + '/' + pdf.numPages);
      }
      if (totalChars < 10 && imageCount === 0) {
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
        (ocrPages ? ' · đã OCR ' + ocrPages + ' trang' : '') +
        (imageCount ? ' · đã giữ ' + imageCount + ' ảnh' : ''));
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

  function syncModeUI() {
    var exact = !modeText || !modeText.checked;
    if (textOptions) {
      textOptions.classList.toggle('is-disabled', exact);
      var inputs = textOptions.querySelectorAll('input');
      inputs.forEach(function (input) {
        // Ô "Giữ bảng biểu" luôn khóa (sắp có); hai ô còn lại chỉ dùng ở chế độ chữ.
        if (input === imageOption || input === ocrOption) input.disabled = exact;
      });
    }
  }
  [modeExact, modeText].forEach(function (radio) {
    if (!radio) return;
    radio.addEventListener('change', function () {
      syncModeUI();
      if (!busy && downloadUrl) {
        // Đổi chế độ thì file Word cũ không còn đúng kiểu đã chọn, cần chọn lại PDF.
        URL.revokeObjectURL(downloadUrl);
        downloadUrl = null;
        downloadBtn.disabled = true;
        setProgress(0, 'Đã đổi chế độ, bạn chọn lại file PDF giúp mình nhé');
      }
    });
  });
  syncModeUI();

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
