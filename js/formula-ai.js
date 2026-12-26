/* AI đọc ảnh công thức ra LaTeX, chạy ngay trong trình duyệt.
   Mô hình mã nguồn mở Pix2Text MFR 1.5 (breezedeus, giấy phép MIT),
   bản ONNX có bộ nhớ đệm tải từ Hugging Face khi người dùng bấm dùng lần đầu (~76 MB),
   sau đó trình duyệt nhớ lại. Ảnh công thức không gửi đi đâu. */
(function () {
  'use strict';

  var MODEL_BASE = 'https://huggingface.co/strangelab/pix2text-mfr-1.5-onnx-cache-fp16-storage/resolve/main/';
  var ORT_CDN = 'https://cdn.jsdelivr.net/npm/onnxruntime-web@1.22.0/dist/';
  var FILES = [
    { name: 'encoder_model.onnx', label: 'bộ đọc ảnh', size: 43908677 },
    { name: 'decoder_model_merged.onnx', label: 'bộ viết LaTeX', size: 32196694 },
    { name: 'tokenizer.json', label: 'từ điển', size: 113168 }
  ];
  var TOTAL = FILES.reduce(function (s, f) { return s + f.size; }, 0);

  var drop = document.getElementById('formula-ai-drop');
  if (!drop) return;
  var fileInput = document.getElementById('formula-ai-file');
  var thumb = document.getElementById('formula-ai-thumb');
  var runBtn = document.getElementById('formula-ai-run');
  var statusEl = document.getElementById('formula-ai-status');
  var latexInput = document.getElementById('latex-input');

  var currentFile = null;
  var sessions = null;
  var vocab = null;
  var busy = false;

  function setStatus(msg, isError) {
    if (!statusEl) return;
    statusEl.textContent = msg || '';
    statusEl.hidden = !msg;
    statusEl.classList.toggle('is-error', !!isError);
  }

  function pickFile(file) {
    if (!file) return;
    if (!/^image\//.test(file.type)) {
      setStatus('File này không phải ảnh. Bạn chọn ảnh chụp hoặc ảnh cắt công thức nhé.', true);
      return;
    }
    currentFile = file;
    if (thumb) {
      thumb.src = URL.createObjectURL(file);
      thumb.hidden = false;
    }
    drop.classList.add('has-image');
    if (runBtn) runBtn.disabled = false;
    setStatus('Đã nhận ảnh công thức. Bấm AI đọc công thức nhé. Lần đầu web tải mô hình AI khoảng 76 MB nên hơi lâu, các lần sau nhanh hơn.');
  }

  drop.addEventListener('click', function () { if (fileInput) fileInput.click(); });
  drop.addEventListener('keydown', function (e) {
    if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); if (fileInput) fileInput.click(); }
  });
  ['dragenter', 'dragover'].forEach(function (ev) {
    drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.add('dragging'); });
  });
  ['dragleave', 'drop'].forEach(function (ev) {
    drop.addEventListener(ev, function (e) { e.preventDefault(); drop.classList.remove('dragging'); });
  });
  drop.addEventListener('drop', function (e) {
    var f = e.dataTransfer && e.dataTransfer.files && e.dataTransfer.files[0];
    pickFile(f);
  });
  if (fileInput) fileInput.addEventListener('change', function () { pickFile(fileInput.files[0]); });
  document.addEventListener('paste', function (e) {
    var items = e.clipboardData && e.clipboardData.items;
    if (!items) return;
    for (var i = 0; i < items.length; i++) {
      if (/^image\//.test(items[i].type)) { pickFile(items[i].getAsFile()); break; }
    }
  });

  function loadScript(src) {
    return new Promise(function (resolve, reject) {
      var s = document.createElement('script');
      s.src = src;
      s.onload = resolve;
      s.onerror = function () { reject(new Error('Không tải được thư viện AI, bạn kiểm tra mạng rồi thử lại nhé.')); };
      document.head.appendChild(s);
    });
  }

  /* Tải file mô hình có báo phần trăm, nhớ vào bộ nhớ trình duyệt nếu được. */
  function fetchWithProgress(url, onBytes) {
    var cacheName = 'p2w-formula-ai-v1';
    function fromNetwork() {
      return fetch(url).then(function (res) {
        if (!res.ok) throw new Error('Không tải được mô hình AI (lỗi ' + res.status + '), bạn thử lại sau nhé.');
        var reader = res.body.getReader();
        var chunks = [];
        var received = 0;
        function step() {
          return reader.read().then(function (r) {
            if (r.done) return new Blob(chunks);
            chunks.push(r.value);
            received += r.value.length;
            onBytes(r.value.length);
            return step();
          });
        }
        return step().then(function (blob) {
          if (window.caches) {
            caches.open(cacheName).then(function (c) {
              return c.put(url, new Response(blob.slice(0)));
            }).catch(function () { /* bộ nhớ đầy thì bỏ qua */ });
          }
          return blob.arrayBuffer();
        });
      });
    }
    if (window.caches) {
      return caches.match(url).then(function (hit) {
        if (hit) {
          return hit.arrayBuffer().then(function (buf) { onBytes(buf.byteLength); return buf; });
        }
        return fromNetwork();
      }).catch(fromNetwork);
    }
    return fromNetwork();
  }

  function loadModel() {
    if (sessions) return Promise.resolve(sessions);
    var done = 0;
    function progress(n) {
      done += n;
      var pct = Math.min(100, Math.round(done / TOTAL * 100));
      setStatus('Đang tải mô hình AI lần đầu: ' + pct + '% (khoảng 76 MB, chỉ tải một lần). Bạn chờ chút nhé…');
    }
    var ortReady = window.ort ? Promise.resolve() : loadScript(ORT_CDN + 'ort.min.js');
    return ortReady.then(function () {
      window.ort.env.wasm.wasmPaths = ORT_CDN;
      window.ort.env.wasm.numThreads = 1;
      var buffers = {};
      var chain = Promise.resolve();
      FILES.forEach(function (f) {
        chain = chain.then(function () {
          return fetchWithProgress(MODEL_BASE + f.name, progress).then(function (buf) {
            buffers[f.name] = buf;
          });
        });
      });
      return chain.then(function () {
        setStatus('Tải xong, đang khởi động AI…');
        var tok = JSON.parse(new TextDecoder().decode(buffers['tokenizer.json']));
        vocab = [];
        Object.keys(tok.model.vocab).forEach(function (token) {
          vocab[tok.model.vocab[token]] = token;
        });
        return Promise.all([
          window.ort.InferenceSession.create(buffers['encoder_model.onnx'], { executionProviders: ['wasm'] }),
          window.ort.InferenceSession.create(buffers['decoder_model_merged.onnx'], { executionProviders: ['wasm'] })
        ]).then(function (pair) {
          sessions = { encoder: pair[0], decoder: pair[1] };
          return sessions;
        });
      });
    });
  }

  /* Ảnh -> tensor 384x384 chuẩn hóa như mô hình yêu cầu. */
  function imageToTensor(file) {
    return createImageBitmap(file).then(function (bmp) {
      var canvas = document.createElement('canvas');
      canvas.width = 384; canvas.height = 384;
      var ctx = canvas.getContext('2d');
      ctx.fillStyle = '#ffffff';
      ctx.fillRect(0, 0, 384, 384);
      ctx.drawImage(bmp, 0, 0, 384, 384);
      var data = ctx.getImageData(0, 0, 384, 384).data;
      var size = 384 * 384;
      var out = new Float32Array(3 * size);
      for (var i = 0; i < size; i++) {
        out[i] = (data[i * 4] / 255 - 0.5) / 0.5;
        out[size + i] = (data[i * 4 + 1] / 255 - 0.5) / 0.5;
        out[2 * size + i] = (data[i * 4 + 2] / 255 - 0.5) / 0.5;
      }
      return new window.ort.Tensor('float32', out, [1, 3, 384, 384]);
    });
  }

  /* Giải mã BPE byte-level của tokenizer thành chuỗi LaTeX. */
  var byteDecoder = null;
  function buildByteDecoder() {
    var bs = [];
    var i;
    for (i = 33; i <= 126; i++) bs.push(i);
    for (i = 161; i <= 172; i++) bs.push(i);
    for (i = 174; i <= 255; i++) bs.push(i);
    var cs = bs.slice();
    var n = 0;
    for (i = 0; i < 256; i++) {
      if (bs.indexOf(i) === -1) { bs.push(i); cs.push(256 + n); n++; }
    }
    var map = {};
    cs.forEach(function (c, idx) { map[String.fromCharCode(c)] = bs[idx]; });
    return map;
  }
  function decodeIds(ids) {
    if (!byteDecoder) byteDecoder = buildByteDecoder();
    var bytes = [];
    ids.forEach(function (id) {
      var token = vocab[id] || '';
      for (var i = 0; i < token.length; i++) {
        var b = byteDecoder[token[i]];
        if (b !== undefined) bytes.push(b);
      }
    });
    return new TextDecoder('utf-8').decode(new Uint8Array(bytes));
  }

  /* Dọn mã AI trả ra: bỏ lệnh in đậm/kích cỡ thừa, giữ nguyên nội dung. */
  function cleanLatex(s) {
    var out = String(s || '').trim();
    out = out.replace(/\\boldsymbol\s*\{([^{}]*)\}/g, '$1');
    out = out.replace(/\{\\bf\s*([^{}]*)\}/g, '$1');
    out = out.replace(/\\bf\b/g, '');
    out = out.replace(/\\(?:Bigg|bigg|Big|big|Bigl|Bigr|bigl|bigr|Biggl|Biggr)\b/g, '');
    out = out.replace(/\s+/g, ' ').trim();
    return out;
  }

  function recognize(file) {
    return loadModel().then(function (s) {
      setStatus('AI đang đọc công thức…');
      return imageToTensor(file).then(function (tensor) {
        return s.encoder.run({ pixel_values: tensor });
      }).then(function (encOut) {
        var hidden = encOut.last_hidden_state;
        var ids = [1];
        var cur = 1;
        var stepNo = 0;
        /* Bộ nhớ đệm của decoder: mỗi bước chỉ tính ký hiệu mới. */
        var past = {};
        for (var layer = 0; layer < 6; layer++) {
          ['decoder', 'encoder'].forEach(function (kind) {
            ['key', 'value'].forEach(function (kv) {
              past['past_key_values.' + layer + '.' + kind + '.' + kv] =
                new window.ort.Tensor('float32', new Float32Array(0), [1, 8, 0, 32]);
            });
          });
        }
        function step() {
          if (ids.length > 180) return Promise.resolve(ids);
          var feeds = {
            input_ids: new window.ort.Tensor('int64', BigInt64Array.from([BigInt(cur)]), [1, 1]),
            encoder_hidden_states: hidden,
            use_cache_branch: new window.ort.Tensor('bool', new Uint8Array([stepNo > 0 ? 1 : 0]), [1])
          };
          Object.keys(past).forEach(function (k) { feeds[k] = past[k]; });
          return s.decoder.run(feeds).then(function (decOut) {
            Object.keys(decOut).forEach(function (name) {
              if (name.indexOf('present.') !== 0) return;
              /* Khóa ảnh chỉ tính ở bước đầu, các bước sau giữ nguyên. */
              if (name.indexOf('.encoder.') >= 0 && stepNo > 0) return;
              past['past_key_values' + name.slice('present'.length)] = decOut[name];
            });
            var logits = decOut.logits;
            var vocabSize = logits.dims[2];
            var best = 0, bestVal = -Infinity;
            for (var i = 0; i < vocabSize; i++) {
              var v = logits.data[i];
              if (v > bestVal) { bestVal = v; best = i; }
            }
            stepNo++;
            if (best === 2) return ids;
            ids.push(best);
            cur = best;
            if (ids.length % 12 === 0) {
              setStatus('AI đang đọc công thức… đã viết ' + (ids.length - 1) + ' ký hiệu.');
            }
            return step();
          });
        }
        return step();
      }).then(function (ids) {
        return cleanLatex(decodeIds(ids.slice(1)));
      });
    });
  }

  if (runBtn) runBtn.addEventListener('click', function () {
    if (busy || !currentFile) return;
    busy = true;
    runBtn.disabled = true;
    var t0 = Date.now();
    recognize(currentFile).then(function (latex) {
      busy = false;
      runBtn.disabled = false;
      if (!latex) {
        setStatus('AI chưa đọc ra công thức từ ảnh này. Bạn cắt sát công thức hơn, ảnh rõ nét rồi thử lại nhé.', true);
        return;
      }
      if (latexInput) {
        latexInput.value = latex;
        latexInput.dispatchEvent(new Event('input', { bubbles: true }));
        latexInput.focus();
      }
      var secs = Math.max(1, Math.round((Date.now() - t0) / 1000));
      setStatus('AI đọc xong trong ' + secs + ' giây, mã LaTeX đã điền vào ô bên dưới. Bạn xem trước, sửa nếu cần rồi bấm Chèn vào nội dung nhé.');
    }).catch(function (err) {
      busy = false;
      runBtn.disabled = false;
      setStatus(err && err.message ? err.message :
        'AI đọc công thức chưa thành công, bạn thử lại giúp mình nhé.', true);
    });
  });
})();
