/* Chuyển LaTeX phổ biến thành công thức Word (OMML) qua thư viện docx.
   Hỗ trợ: phân số, căn, lũy thừa, chỉ số, vectơ/dấu mũ, tích phân, tổng,
   tích, giới hạn, ngoặc, chữ Hy Lạp và ký hiệu Toán phổ thông.
   Lỗi ném ra bằng tiếng Việt để giao diện hiện cho người dùng. */
(function (global) {
  'use strict';

  var SYMBOLS = {
    alpha: 'α', beta: 'β', gamma: 'γ', delta: 'δ', epsilon: 'ε', varepsilon: 'ϵ',
    zeta: 'ζ', eta: 'η', theta: 'θ', vartheta: 'ϑ', iota: 'ι', kappa: 'κ',
    lambda: 'λ', mu: 'μ', nu: 'ν', xi: 'ξ', pi: 'π', rho: 'ρ', sigma: 'σ',
    tau: 'τ', upsilon: 'υ', phi: 'φ', varphi: 'φ', chi: 'χ', psi: 'ψ', omega: 'ω',
    Gamma: 'Γ', Delta: 'Δ', Theta: 'Θ', Lambda: 'Λ', Xi: 'Ξ', Pi: 'Π',
    Sigma: 'Σ', Upsilon: 'Υ', Phi: 'Φ', Psi: 'Ψ', Omega: 'Ω',
    infty: '∞', to: '→', rightarrow: '→', leftarrow: '←', Rightarrow: '⇒',
    Leftarrow: '⇐', Leftrightarrow: '⇔', leftrightarrow: '↔', uparrow: '↑',
    downarrow: '↓', mapsto: '↦', le: '≤', leq: '≤', leqslant: '≤', ge: '≥',
    geq: '≥', geqslant: '≥', ne: '≠', neq: '≠', approx: '≈', equiv: '≡',
    sim: '∼', simeq: '≃', cong: '≅', propto: '∝', cdot: '·', times: '×',
    div: '÷', pm: '±', mp: '∓', ast: '∗', star: '⋆', circ: '∘', bullet: '•',
    in: '∈', notin: '∉', ni: '∋', subset: '⊂', subseteq: '⊆', supset: '⊃',
    supseteq: '⊇', cup: '∪', cap: '∩', setminus: '∖', emptyset: '∅',
    forall: '∀', exists: '∃', nexists: '∄', partial: '∂', nabla: '∇',
    perp: '⊥', parallel: '∥', angle: '∠', triangle: '△', square: '□',
    degree: '°', prime: '′', ldots: '…', cdots: '⋯', dots: '…', vdots: '⋮',
    ddots: '⋱', vert: '|', Vert: '‖', langle: '⟨', rangle: '⟩',
    lfloor: '⌊', rfloor: '⌋', lceil: '⌈', rceil: '⌉', ll: '≪', gg: '≫',
    prec: '≺', succ: '≻', oplus: '⊕', otimes: '⊗', odot: '⊙',
    wedge: '∧', vee: '∨', neg: '¬', therefore: '∴', because: '∵',
    ell: 'ℓ', Re: 'ℜ', Im: 'ℑ', aleph: 'ℵ', hbar: 'ℏ'
  };
  var FUNCTIONS = ['sin', 'cos', 'tan', 'cot', 'sec', 'csc', 'sinh', 'cosh',
    'tanh', 'arcsin', 'arccos', 'arctan', 'log', 'ln', 'exp', 'min', 'max',
    'det', 'gcd', 'lcm', 'dim', 'ker', 'deg', 'arg', 'sup', 'inf'];
  var ACCENTS = {
    vec: '⃗', overrightarrow: '⃗', overleftarrow: '⃖', hat: '̂',
    widehat: '̂', bar: '̄', overline: '‾', tilde: '̃', widetilde: '̃',
    dot: '̇', ddot: '̈', check: '̌', breve: '̆', acute: '́', grave: '̀'
  };
  var BLACKBOARD = { R: 'ℝ', N: 'ℕ', Z: 'ℤ', Q: 'ℚ', C: 'ℂ', P: 'ℙ', H: 'ℍ' };

  function err(msg) { var e = new Error(msg); e.isLatexError = true; return e; }

  /* --- Phần tử OMML tự dựng cho vectơ, giới hạn, tích (docx chưa có sẵn) --- */
  function el(d, key, children) {
    class E extends d.XmlComponent {
      constructor() {
        super(key);
        (children || []).forEach((c) => this.root.push(c));
      }
    }
    return new E();
  }
  function valAttr(d, val) {
    class Attr extends d.XmlAttributeComponent {
      constructor() { super({ 'm:val': val }); }
    }
    return new Attr();
  }
  function accent(d, chr, children) {
    return el(d, 'm:acc', [
      el(d, 'm:accPr', [new d.MathAccentCharacter(chr)]),
      el(d, 'm:e', children)
    ]);
  }
  function underline(d, children) {
    return el(d, 'm:bar', [
      el(d, 'm:barPr', [el(d, 'm:pos', [valAttr(d, 'bot')])]),
      el(d, 'm:e', children)
    ]);
  }
  function limLow(d, name, sub) {
    return el(d, 'm:limLow', [
      el(d, 'm:e', [new d.MathRun(name)]),
      el(d, 'm:lim', sub)
    ]);
  }
  function nary(d, chr, sub, sup, children) {
    var pr = [new d.MathAccentCharacter(chr)];
    if (!sub) pr.push(el(d, 'm:subHide', [valAttr(d, '1')]));
    if (!sup) pr.push(el(d, 'm:supHide', [valAttr(d, '1')]));
    return el(d, 'm:nary', [
      el(d, 'm:naryPr', pr),
      el(d, 'm:sub', sub || []),
      el(d, 'm:sup', sup || []),
      el(d, 'm:e', children)
    ]);
  }

  /* --- Bộ phân tích LaTeX --- */
  function tokenize(src) {
    var tokens = [];
    var i = 0;
    while (i < src.length) {
      var c = src[i];
      if (c === '\\') {
        var m = /^\\([a-zA-Z]+|.)/.exec(src.slice(i));
        if (!m) throw err('Dấu \\ ở cuối công thức chưa có lệnh đi kèm.');
        tokens.push({ t: 'cmd', v: m[1] });
        i += m[0].length;
      } else if ('{}^_[]'.indexOf(c) >= 0) {
        tokens.push({ t: c, v: c });
        i++;
      } else if (/\s/.test(c)) {
        i++;
      } else {
        tokens.push({ t: 'char', v: c });
        i++;
      }
    }
    return tokens;
  }

  function Parser(d, src) {
    this.d = d;
    this.tokens = tokenize(src);
    this.pos = 0;
  }
  Parser.prototype.peek = function () { return this.tokens[this.pos] || null; };
  Parser.prototype.next = function () { return this.tokens[this.pos++] || null; };
  Parser.prototype.run = function (text) { return new this.d.MathRun(text); };

  // Đọc một dãy cho tới dấu đóng (} hoặc ]) hoặc hết chuỗi.
  Parser.prototype.parseExpr = function (stop) {
    var out = [];
    var plain = '';
    var self = this;
    function flush() {
      if (plain) { out.push(self.run(plain)); plain = ''; }
    }
    while (this.pos < this.tokens.length) {
      var tok = this.peek();
      if (stop && tok.t === stop) break;
      if (tok.t === '}' || tok.t === ']') {
        throw err('Thừa dấu đóng "' + tok.v + '" trong công thức, bạn kiểm tra lại nhé.');
      }
      if (tok.t === 'char' && /^[A-Za-z0-9.,;:!?+\-=<>()|/'"@#%&*~]$/.test(tok.v) &&
          !(this.tokens[this.pos + 1] &&
            (this.tokens[this.pos + 1].t === '^' || this.tokens[this.pos + 1].t === '_'))) {
        // Gộp chữ thường liên tiếp thành một run, trừ khi ký tự sau mang mũ/chỉ số.
        plain += tok.v;
        this.pos++;
        continue;
      }
      flush();
      var term = this.parseTerm();
      if (Array.isArray(term)) out = out.concat(term);
      else if (term) out.push(term);
    }
    flush();
    return out;
  };

  // Một đối số: { ... } hoặc một ký tự/lệnh đơn.
  Parser.prototype.parseArg = function (what) {
    var tok = this.peek();
    if (!tok) throw err('Thiếu ' + what + ' trong công thức.');
    if (tok.t === '{') {
      this.next();
      var inner = this.parseExpr('}');
      if (!this.peek() || this.peek().t !== '}') {
        throw err('Thiếu dấu } đóng ' + what + '.');
      }
      this.next();
      return inner;
    }
    var term = this.parseAtom();
    return Array.isArray(term) ? term : [term];
  };

  Parser.prototype.parseScripts = function () {
    var sub = null, sup = null;
    for (var k = 0; k < 2; k++) {
      var tok = this.peek();
      if (!tok || (tok.t !== '^' && tok.t !== '_')) break;
      this.next();
      var arg = this.parseArg(tok.t === '^' ? 'số mũ sau dấu ^' : 'chỉ số sau dấu _');
      if (tok.t === '^') {
        if (sup) throw err('Công thức có hai số mũ chồng nhau, bạn gộp bằng dấu { } nhé.');
        sup = arg;
      } else {
        if (sub) throw err('Công thức có hai chỉ số chồng nhau, bạn gộp bằng dấu { } nhé.');
        sub = arg;
      }
    }
    return { sub: sub, sup: sup };
  };

  Parser.prototype.parseTerm = function () {
    var atom = this.parseAtom();
    if (atom && atom.__nary) return atom.node;
    if (atom && atom.__lim) {
      var sc = this.parseScripts();
      if (sc.sub) return limLow(this.d, atom.__lim, sc.sub);
      var parts = [this.run(atom.__lim)];
      if (sc.sup) {
        parts = [new this.d.MathSuperScript({ children: parts, superScript: sc.sup })];
      }
      return parts;
    }
    var scripts = this.parseScripts();
    if (!scripts.sub && !scripts.sup) return atom;
    var base = Array.isArray(atom) ? atom : [atom];
    if (scripts.sub && scripts.sup) {
      return new this.d.MathSubSuperScript({
        children: base, subScript: scripts.sub, superScript: scripts.sup
      });
    }
    if (scripts.sup) {
      return new this.d.MathSuperScript({ children: base, superScript: scripts.sup });
    }
    return new this.d.MathSubScript({ children: base, subScript: scripts.sub });
  };

  Parser.prototype.parseBracket = function (open, close) {
    // Đã ăn dấu mở; đọc tới dấu đóng tương ứng ở cùng cấp.
    var inner = [];
    var depth = 0;
    var start = this.pos;
    while (this.pos < this.tokens.length) {
      var tok = this.peek();
      if (tok.t === 'char' && tok.v === open) depth++;
      if (tok.t === 'char' && tok.v === close) {
        if (depth === 0) break;
        depth--;
      }
      if (tok.t === 'cmd' && tok.v === 'right') break;
      this.pos++;
    }
    var slice = this.tokens.slice(start, this.pos);
    var sub = new Parser(this.d, '');
    sub.tokens = slice;
    inner = sub.parseExpr(null);
    var tok2 = this.peek();
    if (tok2 && tok2.t === 'char' && tok2.v === close) this.next();
    else if (tok2 && tok2.t === 'cmd' && tok2.v === 'right') {
      this.next();
      var delim = this.next();
      if (!delim) throw err('Thiếu dấu ngoặc sau \\right.');
    } else {
      throw err('Thiếu dấu đóng "' + close + '" trong công thức.');
    }
    if (open === '(') return new this.d.MathRoundBrackets({ children: inner });
    if (open === '[') return new this.d.MathSquareBrackets({ children: inner });
    if (open === '{') return new this.d.MathCurlyBrackets({ children: inner });
    return [this.run(open)].concat(inner, [this.run(close)]);
  };

  Parser.prototype.parseAtom = function () {
    var d = this.d;
    var tok = this.next();
    if (!tok) throw err('Công thức bị cụt, thiếu phần ở cuối.');
    if (tok.t === '{') {
      var inner = this.parseExpr('}');
      if (!this.peek() || this.peek().t !== '}') throw err('Thiếu dấu } trong công thức.');
      this.next();
      return inner;
    }
    if (tok.t === 'char') {
      if (tok.v === '(') return this.parseBracket('(', ')');
      if (tok.v === '[') return this.parseBracket('[', ']');
      return this.run(tok.v);
    }
    if (tok.t !== 'cmd') {
      throw err('Dấu "' + tok.v + '" đặt chưa đúng chỗ trong công thức.');
    }
    var name = tok.v;
    if (name === 'frac' || name === 'dfrac' || name === 'tfrac' || name === 'cfrac') {
      var num = this.parseArg('tử số của \\frac');
      var den = this.parseArg('mẫu số của \\frac');
      return new d.MathFraction({ numerator: num, denominator: den });
    }
    if (name === 'binom') {
      var bn = this.parseArg('số trên của \\binom');
      var bk = this.parseArg('số dưới của \\binom');
      return new d.MathRoundBrackets({
        children: [new d.MathFraction({ numerator: bn, denominator: bk })]
      });
    }
    if (name === 'sqrt') {
      var degree = null;
      if (this.peek() && this.peek().t === '[') {
        this.next();
        degree = this.parseExpr(']');
        if (!this.peek() || this.peek().t !== ']') throw err('Thiếu dấu ] sau bậc căn.');
        this.next();
      }
      var radicand = this.parseArg('phần trong căn \\sqrt');
      return degree
        ? new d.MathRadical({ children: radicand, degree: degree })
        : new d.MathRadical({ children: radicand });
    }
    if (ACCENTS[name]) {
      return accent(d, ACCENTS[name], this.parseArg('phần dưới dấu của \\' + name));
    }
    if (name === 'underline') {
      return underline(d, this.parseArg('phần gạch chân'));
    }
    if (name === 'sum' || name === 'prod' || name === 'int' || name === 'iint' ||
        name === 'oint' || name === 'bigcup' || name === 'bigcap') {
      var sc = this.parseScripts();
      // Phần thân của tổng/tích phân là phần còn lại trong nhóm hiện tại;
      // muốn giới hạn phạm vi, người dùng bọc cả cụm trong { }.
      var body = [];
      while (this.pos < this.tokens.length) {
        var t2 = this.peek();
        if (t2.t === '}' || t2.t === ']') break;
        if (t2.t === 'cmd' && t2.v === 'right') break;
        var term = this.parseTerm();
        if (Array.isArray(term)) body = body.concat(term);
        else if (term) body.push(term);
      }
      var node;
      if (name === 'sum') {
        node = new d.MathSum({ children: body, subScript: sc.sub || undefined, superScript: sc.sup || undefined });
      } else if (name === 'int') {
        node = new d.MathIntegral({ children: body, subScript: sc.sub || undefined, superScript: sc.sup || undefined });
      } else {
        var chr = { prod: '∏', iint: '∬', oint: '∮', bigcup: '⋃', bigcap: '⋂' }[name];
        node = nary(d, chr, sc.sub, sc.sup, body);
      }
      return { __nary: true, node: node };
    }
    if (name === 'lim' || name === 'limsup' || name === 'liminf') {
      return { __lim: name };
    }
    if (FUNCTIONS.indexOf(name) >= 0) return this.run(name);
    if (SYMBOLS[name]) return this.run(SYMBOLS[name]);
    if (name === 'text' || name === 'mathrm' || name === 'textbf' ||
        name === 'textit' || name === 'operatorname' || name === 'mathbf' ||
        name === 'mathit' || name === 'mathcal' || name === 'mathbb' ||
        name === 'boldsymbol') {
      var raw = this.parseRawArg(name);
      if (name === 'mathbb' && BLACKBOARD[raw]) return this.run(BLACKBOARD[raw]);
      return this.run(raw);
    }
    if (name === 'left') {
      var openTok = this.next();
      if (!openTok) throw err('Thiếu dấu ngoặc sau \\left.');
      var open = openTok.t === 'cmd' ? (openTok.v === '{' ? '{' : openTok.v) : openTok.v;
      if (open === '.') {
        // \left. ... \right| : bỏ dấu mở, đọc tới \right
        var innerL = [];
        while (this.pos < this.tokens.length &&
               !(this.peek().t === 'cmd' && this.peek().v === 'right')) {
          var tm = this.parseTerm();
          if (Array.isArray(tm)) innerL = innerL.concat(tm);
          else if (tm) innerL.push(tm);
        }
        if (this.peek()) { this.next(); this.next(); }
        return innerL;
      }
      var closeMap = { '(': ')', '[': ']', '{': '}', '|': '|', '<': '>' };
      if (!closeMap[open]) throw err('Dấu ngoặc sau \\left chưa hỗ trợ: ' + open);
      return this.parseBracket(open, closeMap[open]);
    }
    if (name === 'right') throw err('Thừa \\right mà chưa có \\left đi kèm.');
    if (name === '{') return this.parseBracket('{', '}');
    if (name === '}' || name === '%' || name === '$' || name === '&' || name === '#') {
      return this.run(name);
    }
    if (name === ',' || name === ';' || name === ':' || name === ' ' ||
        name === 'quad' || name === 'qquad' || name === '!') {
      return this.run(name === '!' ? '' : ' ');
    }
    if (name === '\\') return this.run(' ');
    if (name === 'displaystyle' || name === 'textstyle' || name === 'limits' ||
        name === 'nolimits' || name === 'limits') {
      return this.parseAtom();
    }
    if (name === 'bf' || name === 'rm' || name === 'it' || name === 'displaystyle') {
      return this.parseAtom();
    }
    if (name === 'big' || name === 'Big' || name === 'bigg' || name === 'Bigg' ||
        name === 'bigl' || name === 'bigr' || name === 'Bigl' || name === 'Bigr' ||
        name === 'biggl' || name === 'biggr' || name === 'Biggl' || name === 'Biggr') {
      var nxt = this.peek();
      if (nxt && nxt.t === 'char' && '()[]|'.indexOf(nxt.v) >= 0) {
        this.next();
        return this.run(nxt.v);
      }
      return this.parseAtom();
    }
    throw err('Lệnh LaTeX \\' + name + ' chưa được hỗ trợ. Bạn thử viết theo cách phổ biến hơn, ' +
      'ví dụ \\frac, \\sqrt, \\overrightarrow, \\int, \\sum, \\lim.');
  };

  // Đọc đối số dạng chữ thô cho \text{...} (giữ nguyên khoảng trắng bên trong).
  Parser.prototype.parseRawArg = function (name) {
    var tok = this.peek();
    if (!tok) throw err('Thiếu nội dung sau \\' + name + '.');
    if (tok.t !== '{') {
      var single = this.next();
      return single.v;
    }
    this.next();
    var depth = 1;
    var out = '';
    while (this.pos < this.tokens.length) {
      var t = this.next();
      if (t.t === '{') { depth++; out += '{'; }
      else if (t.t === '}') {
        depth--;
        if (depth === 0) break;
        out += '}';
      } else if (t.t === 'cmd') out += '\\' + t.v;
      else out += t.v;
    }
    if (depth !== 0) throw err('Thiếu dấu } đóng \\' + name + '{...}.');
    return out;
  };

  function parseToMath(latex, docxLib) {
    var src = String(latex || '').trim()
      .replace(/^\$\$?/, '').replace(/\$\$?$/, '').trim();
    if (!src) throw err('Bạn chưa nhập công thức LaTeX.');
    if (!docxLib || !docxLib.MathRun) throw err('Thư viện Word chưa tải xong, bạn thử lại sau ít giây nhé.');
    var parser = new Parser(docxLib, src);
    var children = parser.parseExpr(null);
    if (parser.pos < parser.tokens.length) {
      throw err('Phần cuối công thức chưa đọc được, bạn kiểm tra lại dấu ngoặc nhé.');
    }
    if (!children.length) throw err('Công thức trống, bạn nhập nội dung giúp mình nhé.');
    return children;
  }

  // Kiểm tra nhanh không cần thư viện Word (dùng stub tối thiểu).
  function validate(latex) {
    var stub = makeStub();
    parseToMath(latex, stub);
    return true;
  }
  function makeStub() {
    function C() { this.root = []; }
    function comp() { return {}; }
    var names = ['MathRun', 'MathFraction', 'MathRadical', 'MathSum', 'MathIntegral',
      'MathSuperScript', 'MathSubScript', 'MathSubSuperScript', 'MathRoundBrackets',
      'MathSquareBrackets', 'MathCurlyBrackets', 'MathAccentCharacter'];
    var stub = { XmlComponent: C, XmlAttributeComponent: C };
    names.forEach(function (n) { stub[n] = comp; });
    return stub;
  }

  var api = { parseToMath: parseToMath, validate: validate };
  global.P2W_Latex = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : globalThis);
