/* 論文交件檢查：檢查核心。全部在瀏覽器內執行，不連網。 */
(function (root) {
  'use strict';

  // 介面語言：每句話中英文寫在一起，改字時兩邊一起改
  let lang = 'zh';
  const L = (zh, en) => (lang === 'en' ? en : zh);
  const K = (kind) => L(kind, kind === '圖' ? 'Figure' : 'Table');
  const more = (list, max) => list.length > max ? L(' 等', ', …') : '';

  // ---------- 讀 docx（docx 其實是 zip） ----------
  async function inflate(bytes) {
    if (typeof DecompressionStream === 'undefined') throw new Error(L('瀏覽器太舊，請更新 Chrome、Edge、Firefox 或 Safari 後再試。', 'Your browser is too old. Please update Chrome, Edge, Firefox or Safari and try again.'));
    const s = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(s).arrayBuffer());
  }

  async function readZip(buf, wanted) {
    const v = new DataView(buf), u = new Uint8Array(buf);
    if (u[0] === 0xD0 && u[1] === 0xCF) throw new Error(L('這是舊版 .doc，或是有設密碼的檔案。請用 Word 另存成沒有密碼的 .docx。', 'This is an old .doc file, or it is password-protected. In Word, save it as a .docx without a password.'));
    if (u[0] !== 0x50 || u[1] !== 0x4B) throw new Error(L('這不是 Word 的 .docx 檔。', 'This is not a Word .docx file.'));
    let e = u.length - 22;
    while (e >= 0 && v.getUint32(e, true) !== 0x06054b50) e--;
    if (e < 0) throw new Error(L('檔案不完整，請重新下載或另存一次。', 'The file is incomplete. Download it again or save a new copy.'));
    const n = v.getUint16(e + 10, true);
    let p = v.getUint32(e + 16, true);
    const out = {}, dec = new TextDecoder();
    for (let i = 0; i < n; i++) {
      const method = v.getUint16(p + 10, true), size = v.getUint32(p + 20, true);
      const nl = v.getUint16(p + 28, true), xl = v.getUint16(p + 30, true), cl = v.getUint16(p + 32, true);
      const off = v.getUint32(p + 42, true);
      const name = dec.decode(u.subarray(p + 46, p + 46 + nl));
      if (wanted.includes(name)) {
        const start = off + 30 + v.getUint16(off + 26, true) + v.getUint16(off + 28, true);
        const raw = u.subarray(start, start + size);
        out[name] = dec.decode(method === 0 ? raw : await inflate(raw));
      }
      p += 46 + nl + xl + cl;
    }
    return out;
  }

  const kids = (n) => Array.from(n.childNodes).filter((c) => c.nodeType === 1);
  const child = (n, name) => n && kids(n).find((c) => c.localName === name);
  const attr = (n, name) => {
    if (!n) return null;
    for (const a of Array.from(n.attributes)) if (a.localName === name || a.name === 'w:' + name) return a.value;
    return null;
  };

  function numPrOf(pPr) {
    const np = child(pPr, 'numPr');
    if (!np) return null;
    return { id: attr(child(np, 'numId'), 'val'), lvl: attr(child(np, 'ilvl'), 'val') || '0' };
  }

  function readStyles(doc) {
    const raw = {};
    if (doc) for (const s of kids(doc.documentElement)) {
      if (s.localName !== 'style') continue;
      const pPr = child(s, 'pPr');
      raw[attr(s, 'styleId')] = {
        name: (attr(child(s, 'name'), 'val') || '').toLowerCase(),
        base: attr(child(s, 'basedOn'), 'val'),
        num: numPrOf(pPr), outline: attr(child(pPr, 'outlineLvl'), 'val')
      };
    }
    return (id) => {
      const r = { names: [], num: null, outline: null };
      for (let i = 0; id && raw[id] && i < 12; i++) {
        const s = raw[id];
        r.names.push(s.name);
        if (!r.num && s.num) r.num = s.num;
        if (r.outline === null && s.outline !== null) r.outline = s.outline;
        id = s.base;
      }
      return r;
    };
  }

  function readNumbering(doc) {
    const abs = {}, num = {};
    if (doc) for (const n of kids(doc.documentElement)) {
      if (n.localName === 'abstractNum') {
        const m = abs[attr(n, 'abstractNumId')] = {};
        for (const l of kids(n)) if (l.localName === 'lvl')
          m[attr(l, 'ilvl')] = { fmt: attr(child(l, 'numFmt'), 'val'), start: +(attr(child(l, 'start'), 'val') || 1) };
      } else if (n.localName === 'num') num[attr(n, 'numId')] = attr(child(n, 'abstractNumId'), 'val');
    }
    return (id, lvl) => (abs[num[id]] || {})[lvl] || null;
  }

  function readParas(doc, styleOf, numOf) {
    const out = [];
    const SKIP = new Set(['pPr', 'rPr', 'del', 'moveFrom', 'Fallback', 'delText']);
    function para(p, inToc) {
      const nested = [];
      let text = '', seq = false, math = '';
      (function walk(n) {
        for (const c of kids(n)) {
          const t = c.localName;
          if (t === 'p' && c.prefix === n.prefix || t === 'txbxContent') { nested.push(c); continue; }
          if (SKIP.has(t)) continue;
          if (t === 'oMath' || t === 'oMathPara') { text += '\uFFFC'; math += Array.from(c.getElementsByTagName('m:t')).map((x) => x.textContent).join('') + ' '; continue; }
          if (t === 't') text += c.textContent;
          else if (t === 'tab') text += '\t';
          else if (t === 'br' || t === 'cr') text += ' ';
          else if (t === 'noBreakHyphen') text += '-';
          else if (t === 'instrText') { if (/\bSEQ\b/.test(c.textContent)) seq = true; }
          else {
            if (t === 'fldSimple' && /\bSEQ\b/.test(attr(c, 'instr') || '')) seq = true;
            walk(c);
          }
        }
      })(p);
      const pPr = child(p, 'pPr');
      const st = styleOf(attr(child(pPr, 'pStyle'), 'val'));
      const np = numPrOf(pPr) || st.num;
      const names = st.names;
      const ol = attr(child(pPr, 'outlineLvl'), 'val') ?? st.outline;
      out.push({
        text, t: norm(text), seq, math: norm(math).trim(),
        heading: names.some((s) => /^(heading|標題) ?\d/.test(s)) || (ol !== null && +ol < 9),
        capStyle: names.some((s) => /caption|標號|圖標|表標|圖名|表名/.test(s)),
        toc: inToc || names.some((s) => /^toc|table of figures|目錄/.test(s)),
        num: np && np.id !== '0' ? { ...np, info: numOf(np.id, np.lvl) } : null
      });
      nested.forEach((x) => (x.localName === 'p' ? para(x, inToc) : block(x, inToc)));
    }
    function block(n, inToc) {
      for (const c of kids(n)) {
        if (c.localName === 'p') para(c, inToc);
        else if (SKIP.has(c.localName)) continue;
        else {
          let toc = inToc;
          if (c.localName === 'sdt') {
            const g = Array.from(c.getElementsByTagName('w:docPartGallery'))[0];
            if (g && /contents|figures/i.test(attr(g, 'val') || '')) toc = true;
          }
          block(c, toc);
        }
      }
    }
    block(doc.documentElement, false);
    return out;
  }

  // ---------- 文字處理 ----------
  // 全形轉半形、各種橫線統一。逐字對應、長度不變，這樣找到的位置才能對回原文。
  function norm(s) {
    return s.replace(/[\uFF01-\uFF5E]/g, (c) => String.fromCharCode(c.charCodeAt(0) - 0xFEE0))
      .replace(/[\u2010-\u2015\u2212\uFE63]/g, '-').replace(/[\u00A0\u3000\u2002-\u200A]/g, ' ')
      .replace(/[〜∼]/g, '~').replace(/[【〔]/g, '[').replace(/[】〕]/g, ']');
  }
  const CN = '一二三四五六七八九十';
  function cnNum(s) {
    if (!/^[一二三四五六七八九十]+$/.test(s)) return s;
    const i = s.indexOf('十');
    if (i < 0) return s.length === 1 ? String(CN.indexOf(s) + 1) : s;
    return String((i ? CN.indexOf(s[0]) + 1 : 1) * 10 + (s[i + 1] ? CN.indexOf(s[i + 1]) + 1 : 0));
  }
  const TAIL = '(?!\\d)(?!\\s?[個種張年月次倍筆項節章%台架])(?!致|般|些|樣|旦|直|份)';
  const NUM = '(?:[IVX]{1,6}(?![A-Za-z\\d.-]*[a-z\\d])|[A-Z][-.]?\\d{1,3}(?:[-.]\\d{1,3})*|(?:\\d{1,3}|[' + CN + ']{1,3})(?:(?:\\s?-\\s?|\\.)\\d{1,3})*)' + TAIL;
  const KIND = '圖|表|Figures?|Figs?\\.?|Tables?';
  const REF = new RegExp('(?:(?<![代發列地報課版構附量外圖年])(圖|表)|\\b(Figures?|Figs?\\.?|Tables?))\\s{0,2}(' + NUM + ')', 'gi');
  const CAP = new RegExp('^\\s*(' + KIND + ')\\s{0,2}(' + NUM + ')', 'i');
  const NEXT = new RegExp('^\\s?(至|到|~|-|、|,\\s?and|,|及|與|和|and|&|through|to)\\s?(' + KIND + ')?\\s{0,2}(' + NUM + ')', 'i');

  const kindOf = (s) => (/^(圖|fig)/i.test(s) ? '圖' : '表');
  // 羅馬數字（IEEE 的 TABLE I、TABLE II）
  const ROMAN = /^X{0,3}(IX|IV|V?I{0,3})$/;
  function roman(s) {
    let n = 0;
    const v = { I: 1, V: 5, X: 10 };
    for (let i = 0; i < s.length; i++) n += v[s[i]] < (v[s[i + 1]] || 0) ? -v[s[i]] : v[s[i]];
    return n;
  }
  const toRoman = (n) => 'X'.repeat(Math.floor(n / 10)) + ['', 'I', 'II', 'III', 'IV', 'V', 'VI', 'VII', 'VIII', 'IX'][n % 10];
  const badNum = (s) => /^[a-z]/.test(s) || (/^[IVX]+$/.test(s) && !ROMAN.test(s));
  function parseNum(s) {
    s = s.replace(/\s/g, '');
    if (/^[IVX]+$/.test(s)) return { parts: [String(roman(s))], id: String(roman(s)), sep: '', raw: s, rom: true };
    const letter = s.match(/^([A-Z])[-.]?(.*)$/);
    const parts = letter ? [letter[1], ...letter[2].split(/[-.]/)] : s.split(/[-.]/);
    parts[0] = cnNum(parts[0]);
    return { parts, id: parts.map((x) => (/^\d+$/.test(x) ? String(+x) : x)).join('-'), sep: (s.match(/[-.]/) || [''])[0], raw: s };
  }
  const TOC_TAIL = /(\t|\.{3,}|…+|·{3,}|\s{2,})\s*[ivxlc\d]+\s*$/i;
  const squash = (s) => s.replace(/\s/g, '');

  // ---------- 主流程 ----------
  function analyze(paras, notes) {
    const F = [];
    const add = (group, level, title, detail, p, mark) => F.push({
      group, level, title, detail,
      where: p ? p.sec : '', ...(p ? excerpt(p, mark) : {})
    });

    // 標出目錄、所在章節、參考文獻範圍
    let sec = '', inToc = false, inRef = false, refHead = -1;
    paras.forEach((p, i) => {
      const s = squash(p.t);
      if (/^(圖|表|圖表)?目[錄次]$|^(tableof)?contents$|^listof(figures|tables)$/i.test(s)) { inToc = true; p.toc = true; return; }
      if (TOC_TAIL.test(p.t) && p.t.length < 160) p.toc = true;
      const chap = /^第[\d一二三四五六七八九十]+章/.test(s) && s.length < 40;
      if (inToc && !p.toc) { if (s && (p.heading || (chap && !/\d$/.test(s)))) inToc = false; else p.toc = true; }
      if (!p.toc && isRefHead(s)) refHead = i;
    });
    const refs = [];
    paras.forEach((p, i) => {
      const s = squash(p.t);
      if (!p.toc && s && s.length < 60 && (p.heading || /^第[\d一二三四五六七八九十]+章/.test(s))) sec = p.text.trim();
      p.sec = sec || L('第一章之前', 'Before the first chapter');
      if (i === refHead) { inRef = true; p.skip = true; sec = p.text.trim(); return; }
      if (inRef) {
        const sub = /(文獻|部分|資料|書籍|期刊|網站)$/.test(s) && s.length < 12;
        if (sub) { p.skip = true; return; }
        if (p.heading && s || /^(附錄|appendix|作者簡介|自傳|簡歷|個人簡歷|vita)/i.test(s) && s.length < 60) { inRef = false; sec = p.text.trim(); p.sec = sec; }
        else { p.inRef = true; if (s) refs.push(p); }
      }
    });
    const body = paras.filter((p) => !p.toc && !p.inRef && !p.skip && p.t.trim());
    // 註腳裡的引用也算，排在內文之後，不影響出現順序的判斷
    for (const p of notes || []) if (p.t.trim()) { p.sec = L('註腳', 'Footnotes'); body.push(p); }

    // 交叉參照壞掉
    let broken = 0;
    for (const p of body) {
      const m = p.t.match(/錯誤! ?(找不到參照來源|尚未定義書籤)[。.]?|Error! (Reference source not found|Bookmark not defined)\.?/);
      if (m) { broken++; add('figure', 'fix', L('交叉參照壞掉了', 'Broken cross-reference'), L('印出來會直接出現這行錯誤訊息，要重新插入交叉參照。', 'This error message will be printed as is. Insert the cross-reference again.'), p, [m.index, m[0].length]); }
    }

    // 圖表目錄的文字，用來確認「寫得像句子的標題」真的是標題
    const listed = new Set(paras.filter((p) => p.toc).map((p) => capKey(p.t.replace(/[\s.…·]*[ivxlc\d]*\s*$/i, ''))));
    const fig = checkFigures(body, add, listed);
    const eq = checkCross(body, add);
    const ref = checkRefs(body, refs, refHead, add);
    return { findings: F, stats: { ...fig, ...eq, ...ref, broken } };
  }

  const isRefHead = (s) => /^(第[\d一二三四五六七八九十]+章|[\d一二三四五六七八九十]+[.、]?)?(參考文獻|參考資料|引用文獻|參考書目|references?|referencelist|literaturecited|workscited|bibliography)$/i.test(s);

  function excerpt(p, mark) {
    if (!mark) return { before: p.text.trim().slice(0, 60), hit: '', after: p.text.trim().length > 60 ? '…' : '' };
    const [a, n] = mark, s = Math.max(0, a - 18), e = Math.min(p.text.length, a + n + 24);
    const c = (x) => x.replace(/\uFFFC/g, L('〔公式〕', '[equation]')).replace(/\s+/g, ' ');
    return { before: (s ? '…' : '') + c(p.text.slice(s, a)), hit: c(p.text.slice(a, a + n)), after: c(p.text.slice(a + n, e)) + (e < p.text.length ? '…' : '') };
  }

  // ---------- 圖表 ----------
  const capKey = (t) => squash(t).toLowerCase().slice(0, 30);
  function checkFigures(body, add, listed) {
    const caps = [], uses = [];
    for (const p of body) {
      const m = p.t.match(CAP);
      let from = 0;
      if (m && !badNum(m[2])) {
        const rest = p.t.slice(m[0].length);
        const sentence = /^\s*(為|是(?!否)|所示|顯示|呈現|說明|描述|列出|表示|中[,可的]|可以|可見|可知|的|則|[、,]\s*(?:圖|表|\d)|至圖|至表|(?:\([a-h]\)\s*)?(?:shows?|illustrates?|presents?|outlines?|depicts?|displays?|describes?|examines?|compares|demonstrates?|provides?|summari[sz]es?|lists|gives|plots|reports|indicates?|reveals?|explains?|highlights?|is|are|was|were|and|in|of|to|through|can|has|have)\b)/i.test(rest);
        // 有些人把標題樣式套在內文段落上，所以光看樣式不夠，句子一律不算標題
        if (p.seq || (p.t.length <= 200 && squash(p.t).length > 12 && listed.has(capKey(p.t.replace(/[\s.。]+$/, '')))) || (!sentence && p.capStyle) || (!sentence && p.t.length <= 120 && !/。\s*$/.test(p.t))) {
          const n = parseNum(m[2]);
          const sf = rest.match(/^\(?([a-h])\)?(?![A-Za-z])/);
          caps.push({ kind: kindOf(m[1]), ...n, key: n.id + (sf ? sf[1] : ''), p, mark: [m.index + m[0].search(/\S/), m[0].trim().length], cont: /[(\[]\s*(續|cont)[^)\]]{0,8}[)\]]/i.test(p.t) || /^\s*[、:.]?\s*續\s*$/.test(rest) }); // 「延續」「連續」不是續表
          from = m[0].length;
        }
      }
      REF.lastIndex = from;
      let r;
      while ((r = REF.exec(p.t))) {
        if (badNum(r[3])) continue;
        const word = r[1] || r[2], kind = kindOf(word), plural = /s\.?$/i.test(word);
        let cur = parseNum(r[3]), end = r.index + r[0].length;
        // 「Table 5.7.4-1 in 3GPP TS 23.501」「Fig. 3 of [12]」指的是別人文件裡的圖表
        if (/^\s*(?:in|of|from)\s+(?:the\s+)?(?:\[\d|3GPP|TS\s?\d|RFC|ITU|ETSI|IEEE)/i.test(p.t.slice(end))) continue;
        uses.push({ kind, ...cur, p, mark: [r.index, r[0].length] });
        for (let x; (x = p.t.slice(end).match(NEXT));) {
          if (badNum(x[3])) break;
          const nx = parseNum(x[3]);
          const range = /^(至|到|~|-|to|through)$/i.test(x[1]);
          if (x[2] && kindOf(x[2]) !== kind) break;
          if (!x[2]) {
            if (x[1] === '-' || nx.parts.length !== cur.parts.length || nx.sep !== cur.sep) break;
            if (cur.parts.length === 1 && !range && !plural) break;
          }
          if (range && nx.parts.length === cur.parts.length && nx.parts.slice(0, -1).join() === cur.parts.slice(0, -1).join()) {
            const a = +cur.parts.at(-1), b = +nx.parts.at(-1);
            if (b - a < 60) for (let k = a + 1; k < b; k++) uses.push({ kind, id: [...cur.parts.slice(0, -1), k].join('-'), silent: true });
          }
          const lead = x[0].length - x[0].trimStart().length + x[1].length;
          const off = lead + x[0].slice(lead).search(/\S/);
          uses.push({ kind, ...nx, p, mark: [end + off, x[0].length - off] });
          end += x[0].length; cur = nx;
        }
        REF.lastIndex = end;
      }
    }

    for (const kind of ['圖', '表']) {
      const C = caps.filter((c) => c.kind === kind && !c.cont), U = uses.filter((u) => u.kind === kind);
      if (!C.length) {
        const n = U.filter((u) => !u.silent).length;
        if (n) add('figure', 'check', L(`內文提到${kind} ${n} 次，但找不到任何${kind}標題`, `The text mentions ${K(kind).toLowerCase()}s ${n} times, but no ${K(kind).toLowerCase()} captions were found`), L(`可能是標題做在圖片裡，或用 Word 自動編號產生「${kind}」字。這部分沒有檢查，請自己核對。`, `The captions may be inside pictures, or Word may number the word "${K(kind)}" automatically. This part was not checked.`));
        continue;
      }
      const seen = new Map();
      for (const c of C) {
        if (seen.has(c.key)) add('figure', 'fix', L(`${kind} ${c.raw} 用了兩次`, `${K(kind)} ${c.raw} is used twice`), L(`另一個在「${seen.get(c.key).p.sec}」：`, `The other one is in "${seen.get(c.key).p.sec}": `) + seen.get(c.key).p.text.trim().slice(0, 40), c.p, c.mark);
        else seen.set(c.key, c);
      }
      const groups = new Map();
      for (const c of C) {
        const g = c.parts.slice(0, -1).join('-');
        if (!groups.has(g)) groups.set(g, []);
        groups.get(g).push(c);
      }
      for (const [, list] of groups) {
        const nums = list.map((c) => +c.parts.at(-1));
        const have = new Set(nums), max = Math.max(...nums), miss = [];
        for (let k = 1; k <= max; k++) if (!have.has(k)) miss.push(k);
        const show = (k) => { const c = list[0]; return `${K(kind)} ` + (c.rom ? toRoman(k) : [...c.parts.slice(0, -1), k].join(c.sep || '-')); };
        if (miss.length) {
          const next = list.find((c) => +c.parts.at(-1) > miss[0]);
          add('figure', 'fix', L('跳號：少了', 'Gap in numbering: missing ') + miss.slice(0, 6).map(show).join(L('、', ', ')) + more(miss, 6), L(`這一組編到${show(max)}，中間有缺。`, `This group runs up to ${show(max)}, with numbers missing in between.`), next.p, next.mark);
        }
        for (let i = 1; i < list.length; i++) if (nums[i] < nums[i - 1]) {
          add('figure', 'check', L(`${show(nums[i])} 排在 ${show(nums[i - 1])} 後面`, `${show(nums[i])} comes after ${show(nums[i - 1])}`), L('順序顛倒了。如果標題放在文字方塊裡，也可能是讀取順序造成的。', 'The order is reversed. If the captions are in text boxes, the reading order may be the cause.'), list[i].p, list[i].mark); break;
        }
      }
      const ids = new Set(caps.filter((c) => c.kind === kind).map((c) => c.id)), told = new Map();
      for (const u of U) if (!u.silent && !ids.has(u.id)) {
        if (told.has(u.id)) told.get(u.id).n++; else told.set(u.id, { u, n: 1 });
      }
      for (const { u, n } of told.values())
        add('figure', 'fix', L(`內文提到${kind} ${u.raw}，但沒有這張${kind}`, `The text mentions ${K(kind)} ${u.raw}, but it does not exist`), n > 1 ? L(`全文共提到 ${n} 次，這是第一次。`, `It is mentioned ${n} times. This is the first.`) : L('可能是編號改過，內文沒跟著改。', 'The numbering may have changed without the text being updated.'), u.p, u.mark);
      const used = new Set(U.map((u) => u.id)), quiet = new Set();
      for (const c of C) if (!used.has(c.id) && !quiet.has(c.id)) {
        quiet.add(c.id);
        add('figure', 'fix', L(`${kind} ${c.raw} 內文沒有提到`, `${K(kind)} ${c.raw} is never mentioned in the text`), L(`每張${kind}都要在內文說明到，例如「如${kind} ${c.raw} 所示」。`, `Refer to every ${K(kind).toLowerCase()} in the text, e.g. "as shown in ${K(kind)} ${c.raw}".`), c.p, c.mark);
      }
      const seps = [...new Set(C.map((c) => c.sep).filter(Boolean))];
      if (seps.length > 1) {
        const few = seps.sort((a, b) => C.filter((c) => c.sep === a).length - C.filter((c) => c.sep === b).length)[0];
        const c = C.find((x) => x.sep === few);
        add('figure', 'check', L(`${kind}號寫法不一致`, `${K(kind)} numbers use mixed styles`), L('有的用「-」，有的用「.」，選一種統一。', 'Some use "-" and some use ".". Pick one.'), c.p, c.mark);
      }
    }
    return { figures: caps.filter((c) => c.kind === '圖' && !c.cont).length, tables: caps.filter((c) => c.kind === '表' && !c.cont).length };
  }

  // ---------- 公式與章節 ----------
  function checkCross(body, add) {
    // 公式：只看 (3-5)、(3.5) 這種含章號的編號；單獨的 (1) 分不出是公式還是條列
    const defs = [], uses = [], N = /\((\d{1,2})([-.])(\d{1,3})([a-z]?)\)/g;
    for (const p of body) {
      const own = p.math !== undefined && p.math.match(/#?\((\d{1,2})([-.])(\d{1,3})([a-z]?)\)$/);
      const all = [...p.t.matchAll(N)], last = all.at(-1);
      const atEnd = last && !p.t.slice(last.index + last[0].length).trim();
      const rest = last ? p.t.slice(0, last.index).replace(/\uFFFC/g, '') : '';
      // 整段就是編號（公式放在表格裡），或前面是公式而幾乎沒有中文敘述
      const isDef = atEnd && (!p.t.slice(0, last.index).trim() || (p.t.includes('\uFFFC') && (rest.match(/[\u4e00-\u9fff]/g) || []).length <= 4 && !/[A-Za-z]{4,} [a-z]{2,} /.test(rest)));
      if (own) defs.push({ ch: own[1], n: +own[3], s: own[4], sep: own[2], p });
      else if (isDef) defs.push({ ch: last[1], n: +last[3], s: last[4], sep: last[2], p, mark: [last.index, last[0].length] });
      for (const m of all) if (!(isDef && m === last)) uses.push({ ch: m[1], n: +m[3], s: m[4], sep: m[2], p, mark: [m.index, m[0].length], raw: m[0] });
    }
    if (defs.length >= 3) {
      const have = new Set(defs.map((d) => `${d.ch}-${d.n}`)), chs = new Map(), seen = new Set(), told = new Set();
      for (const d of defs) {
        const k = `${d.ch}-${d.n}${d.s}`, show = `(${d.ch}${d.sep}${d.n}${d.s})`;
        if (seen.has(k)) add('cross', 'fix', L(`公式 ${show} 用了兩次`, `Equation ${show} is used twice`), L('兩條公式編了同一個號碼。', 'Two equations share the same number.'), d.p, d.mark);
        seen.add(k);
        if (!chs.has(d.ch)) chs.set(d.ch, []);
        chs.get(d.ch).push(d);
      }
      for (const [ch, list] of chs) {
        const max = Math.max(...list.map((d) => d.n)), miss = [];
        for (let k = 1; k <= max; k++) if (!have.has(`${ch}-${k}`)) miss.push(`(${ch}${list[0].sep}${k})`);
        const at = list.find((d) => miss.length && d.n > +miss[0].match(/(\d+)\)/)[1]);
        if (miss.length) add('cross', 'fix', L('公式跳號：少了 ', 'Gap in equation numbering: missing ') + miss.slice(0, 6).join(L('、', ', ')) + more(miss, 6), L('也可能是那條公式的編號做成了圖片。', 'The number may also be inside a picture.'), at.p, at.mark);
      }
      for (const u of uses) {
        const k = `${u.ch}-${u.n}`;
        if (have.has(k) || told.has(k) || !chs.has(u.ch)) continue;
        told.add(k);
        const top = `(${u.ch}${chs.get(u.ch)[0].sep}${Math.max(...chs.get(u.ch).map((d) => d.n))})`;
        add('cross', 'fix', L(`內文提到公式 ${u.raw}，但沒有這條公式`, `The text mentions Equation ${u.raw}, but it does not exist`), L(`這一章的公式只編到 ${top}。前後文引用的其他公式也要一起核對。`, `Equations in this chapter only go up to ${top}. Check the other equations cited nearby too.`), u.p, u.mark);
      }
    }
    // 章節：標題的號碼是手打的才核對，Word 自動編號的標題讀不到號碼
    const heads = new Set();
    for (const p of body) { const m = p.t.match(/^\s*(\d{1,2}(?:\.\d{1,2})+)\.?\s*\S/); if (m && p.t.length < 90 && p.heading) heads.add(m[1]); }
    if (heads.size >= 3) {
      const told = new Set();
      for (const p of body) for (const m of p.t.matchAll(/(?<![\d.])(\d{1,2}(?:\.\d{1,2})+)\s*(?:小)?節(?!點|省|約)|\bSections?\s+(\d{1,2}(?:\.\d{1,2})+)/g)) {
        const id = m[1] || m[2];
        if (heads.has(id) || told.has(id) || p.heading) continue;
        told.add(id);
        add('cross', 'fix', L(`內文提到 ${id} 節，但沒有這一節`, `The text mentions Section ${id}, but it does not exist`), L('章節可能調整過，內文沒跟著改。', 'Sections may have been moved without the text being updated.'), p, [m.index, m[0].length]);
      }
    }
    return { equations: defs.length };
  }

  // ---------- 參考文獻 ----------
  function checkRefs(body, refs, refHead, add) {
    if (refHead < 0 || !refs.length) {
      add('ref', 'check', L('找不到參考文獻', 'No reference list found'), L('要有單獨一行的「參考文獻」或「References」當標題，才知道從哪裡開始讀。', 'The list needs a heading on its own line, such as "References" or "Bibliography".'));
      return { entries: 0, cites: 0 };
    }
    // 編號：手打的 [1]、1. 或 Word 自動編號
    const manual = refs.map((p) => p.t.match(/^\s*\[\s*(\d{1,3})\s*\]/) || p.t.match(/^\s*(\d{1,3})[.、)](?!\d)/));
    const auto = refs.filter((p) => p.num && p.num.info && p.num.info.fmt !== 'bullet').length;
    let entries = [];
    const nm = manual.filter(Boolean).length;
    if (nm && nm >= auto) entries = refs.map((p, i) => manual[i] && { p, n: +manual[i][1], body: p.t.slice(manual[i][0].length).trim() }).filter(Boolean);
    else if (auto) {
      const cnt = {};
      for (const p of refs) if (p.num && p.num.info && p.num.info.fmt !== 'bullet') {
        const k = p.num.id + '/' + p.num.lvl;
        cnt[k] = cnt[k] === undefined ? p.num.info.start : cnt[k] + 1;
        entries.push({ p, n: cnt[k], body: p.t.trim(), auto: true });
      }
    }
    const numbered = entries.length > 0;
    if (!numbered) entries = refs.map((p) => ({ p, body: p.t.trim() })).filter((e) => /(19|20)\d{2}/.test(e.body));

    // 重複的文獻
    const dup = new Map();
    for (const e of entries) {
      const k = e.body.toLowerCase().replace(/[^\p{L}\p{N}]/gu, '').slice(0, 90);
      if (k.length < 20) continue;
      if (dup.has(k)) add('ref', 'check', L('同一篇文獻好像列了兩次', 'The same reference seems to be listed twice'), e.n ? L(`第 ${dup.get(k).n} 筆和第 ${e.n} 筆開頭幾乎一樣。`, `Entries ${dup.get(k).n} and ${e.n} start almost identically.`) : L('兩筆的開頭幾乎一樣。', 'Two entries start almost identically.'), e.p);
      else dup.set(k, e);
    }

    // 內文的 [1]、[1, 3]、[2-5]、[1]-[3]
    const cites = [], last = Math.max(0, ...entries.map((e) => e.n || 0));
    if (numbered) for (const p of body) {
      const re = /\[\s*(\d{1,3}(?:\s*[,、;~-]\s*\d{1,3})*)\s*(?:[,;]\s*(?:pp?\.|頁|第)[^\]]*)?\]/g;
      let m, prev = null;
      while ((m = re.exec(p.t))) {
        const nums = [], mark = [m.index, m[0].length];
        for (const part of m[1].split(/[,、;]/)) {
          const [a, b] = part.split(/[~-]/).map((x) => +x);
          if (b && b > a && b - a < 100) for (let k = a; k <= b; k++) nums.push(k); else { nums.push(a); if (b) nums.push(b); }
        }
        // [100, 50, 25, 10] 這類參數陣列：三個以上、超出清單，而且不是由小到大或超出很多
        const over = nums.some((x) => x > last), up = nums.every((x, i) => !i || x > nums[i - 1]);
        if (nums.length >= 3 && over && (!up || Math.max(...nums) > last * 2 + 10)) { prev = null; continue; }
        // 「M = [30, 300]」「範圍 [5, 40]」是數值範圍
        if (nums.length === 2 && over && /([=∈]|\b(range|ranges|ranging|within|between|interval)|範圍|區間|介於)\s*(為|是|in|of|from)?\s*$/i.test(p.t.slice(0, m.index))) { prev = null; continue; }
        if (nums.includes(0)) { prev = null; continue; } // [0, 1] 是區間，不是引用
        if (prev && /^\s*[-~至到]\s*$/.test(p.t.slice(prev.end, m.index)) && nums[0] - prev.last < 100)
          for (let k = prev.last + 1; k < nums[0]; k++) cites.push({ n: k, p, mark });
        nums.forEach((n) => cites.push({ n, p, mark }));
        prev = { end: m.index + m[0].length, last: nums.at(-1) };
      }
    }
    if (numbered && cites.length) {
      const have = new Map();
      for (const e of entries) {
        if (have.has(e.n)) add('ref', 'fix', L(`文獻編號 [${e.n}] 用了兩次`, `Reference number [${e.n}] is used twice`), L('後面的引用會不知道指哪一篇。', 'Readers cannot tell which one a citation means.'), e.p);
        else have.set(e.n, e);
      }
      const max = Math.max(...have.keys()), miss = [];
      for (let k = 1; k <= max; k++) if (!have.has(k)) miss.push(k);
      if (miss.length) add('ref', 'fix', L('文獻清單跳號：少了 ', 'Gap in the reference list: missing ') + miss.slice(0, 8).map((k) => `[${k}]`).join(L('、', ', ')) + more(miss, 8), L(`清單編到 [${max}]，中間有缺。`, `The list runs up to [${max}], with numbers missing in between.`), entries.find((e) => e.n > miss[0]).p);
      const cited = new Set(cites.map((c) => c.n)), told = new Set();
      for (const c of cites) if (!have.has(c.n) && !told.has(c.n)) {
        told.add(c.n);
        add('ref', 'fix', L(`引用了 [${c.n}]，但清單裡沒有`, `[${c.n}] is cited but not in the list`), L('漏列文獻，或編號寫錯。', 'A reference is missing, or the number is wrong.'), c.p, c.mark);
      }
      for (const e of have.values()) if (!cited.has(e.n))
        add('ref', 'fix', L(`[${e.n}] 列在清單裡，但內文沒引用`, `[${e.n}] is in the list but never cited`), L('補上引用，或從清單刪掉。如果引用寫在圖片裡（例如貼成圖的比較表），工具讀不到，請自己看一下。', 'Cite it or remove it. Citations inside pictures, such as a comparison table pasted as an image, cannot be read, so check those yourself.'), e.p);
      let top = 0;
      for (const c of cites) {
        if (c.n > top + 1 && have.has(c.n)) {
          add('ref', 'check', L(`[${c.n}] 比 [${top + 1}] 先出現`, `[${c.n}] appears before [${top + 1}]`), L('IEEE 格式要照內文出現的順序編號。你的系所若不用這種格式，可以不理。', 'IEEE style numbers references in order of first citation. Ignore this if your department uses another style.'), c.p, c.mark); break;
        }
        top = Math.max(top, c.n);
      }
      return { entries: entries.length, cites: cites.length };
    }

    // 作者年份式（APA 等）。人名寫法變化多，一律只列「請確認」。
    const list = entries.map((e) => {
      const y = e.body.match(/\(((?:19|20)\d{2})/) || e.body.match(/((?:19|20)\d{2})/);
      let a = '';
      const zh = e.body.match(/^[\u4e00-\u9fff]{2,12}/);
      if (zh) a = zh[0];
      else { const first = e.body.split(/[,(]/)[0].trim(); a = first.split(/\s+/).pop() || ''; if (/^[A-Z]\.?$/.test(a)) a = first.split(/\s+/)[0]; }
      return { ...e, a: a.toLowerCase(), y: y ? y[1] : '' };
    }).filter((e) => e.a && e.y);
    const spots = [];
    for (const p of body) for (const m of p.t.matchAll(/(?<!\d)(?:19|20)\d{2}(?!\d)/g))
      spots.push({ y: m[0], before: p.t.slice(Math.max(0, m.index - 60), m.index).toLowerCase() });
    const hit = list.filter((e) => spots.some((s) => s.y === e.y && s.before.includes(e.a)));
    if (!hit.length) {
      add('ref', 'check', L('讀不到內文的引用', 'No citations could be read'), L('清單有文獻，但內文找不到 [1] 或（作者, 年份）這類寫法，所以沒有核對。上標數字、沒加括號的寫法目前看不懂。', 'There is a reference list, but no citations like [1] or (Author, Year) were found, so nothing was compared. Superscript numbers without brackets are not supported.'));
      return { entries: entries.length, cites: 0 };
    }
    for (const e of list) if (!hit.includes(e)) add('ref', 'check', L('這篇好像沒被引用', 'This entry may not be cited'), L(`內文找不到「${e.a}」和 ${e.y} 一起出現。`, `"${e.a}" and ${e.y} never appear together in the text.`), e.p);
    const told = new Set(); let n = 0;
    const EN = /(?<![A-Za-z])([A-Z][\p{L}'-]+)(?:\s+et\s+al\.?|\s+(?:and|&)\s+[A-Z][\p{L}'-]+|等人?)?\s*(?:,\s*|\(\s*)((?:19|20)\d{2})[a-z]?(?=[);,])/gu;
    const ZH = /\(([\u4e00-\u9fff]{2,4}?)(?:等人?|[、與及][\u4e00-\u9fff]{2,4})?,\s*((?:19|20)\d{2})[a-z]?(?=[);,])/g;
    for (const p of body) for (const re of [EN, ZH]) for (const m of p.t.matchAll(re)) {
      if (/^(January|February|March|April|May|June|July|August|September|October|November|December)$/.test(m[1])) continue;
      n++;
      const pre = p.t.slice(Math.max(0, m.index - 40), m.index + m[0].length).toLowerCase();
      if (list.some((e) => e.y === m[2] && pre.includes(e.a))) continue;
      const k = m[1] + m[2];
      if (told.has(k)) continue;
      told.add(k);
      add('ref', 'check', L(`清單裡好像沒有 ${m[1]} ${m[2]}`, `${m[1]} ${m[2]} may be missing from the list`), L('可能漏列，或年份、人名拼法和清單不同。', 'It may be missing, or the year or spelling may differ from the list.'), p, [m.index, m[0].length]);
    }
    return { entries: entries.length, cites: n };
  }

  async function check(buf, language) {
    lang = language === 'en' ? 'en' : 'zh';
    const f = await readZip(buf, ['word/document.xml', 'word/styles.xml', 'word/numbering.xml', 'word/footnotes.xml', 'word/endnotes.xml']);
    if (!f['word/document.xml']) throw new Error(L('檔案裡找不到 Word 內文，請用 Word 另存成 .docx 再試。', 'No Word text was found in this file. Save it as .docx in Word and try again.'));
    const parse = (s) => (s ? new DOMParser().parseFromString(s, 'application/xml') : null);
    const styleOf = readStyles(parse(f['word/styles.xml'])), numOf = readNumbering(parse(f['word/numbering.xml']));
    const paras = readParas(parse(f['word/document.xml']), styleOf, numOf);
    const notes = ['word/footnotes.xml', 'word/endnotes.xml'].flatMap((k) => (f[k] ? readParas(parse(f[k]), styleOf, numOf) : []));
    // 整份都是圖片（例如投影片貼進 Word、掃描檔）時直接說明，不要給一份空的檢查結果
    const chars = paras.reduce((n, p) => n + squash(p.t).length, 0);
    const pics = (f['word/document.xml'].match(/<a:blip\b|<v:imagedata\b/g) || []).length;
    if (!chars && !pics) throw new Error(L('這份檔案裡沒有內容。', 'This file is empty.'));
    if (chars < 200 && pics) throw new Error(L(`這份 Word 裡是 ${pics} 張圖片，${chars ? '幾乎沒有文字' : '沒有任何文字'}，所以沒辦法檢查。請改用論文本文的 Word 檔。`,
      `This file holds ${pics} pictures and ${chars ? 'almost no' : 'no'} text, so it cannot be checked. Use the Word file with the thesis text.`));
    return analyze(paras, notes);
  }

  root.ThesisChecker = { check, analyze, norm };
})(typeof window !== 'undefined' ? window : globalThis);
