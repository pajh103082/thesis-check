'use strict';
// 要顯示贊助與原始碼連結，把網址填在這裡；留空就不顯示。
const KOFI_URL = 'https://ko-fi.com/sagiriben';
const REPO_URL = 'https://github.com/pajh103082/thesis-check';

const TEXT = {
  zh: {
    title: '論文交件檢查', switch: 'English',
    lead: '找出 Word 論文裡圖表跳號、提到卻不存在的圖，還有對不起來的參考文獻。',
    drop: '把 .docx 拖進來，或按這裡選檔案', safe: '檔案只在你的瀏覽器裡讀取，不會上傳。',
    aboutTitle: '會檢查什麼',
    about1: '圖表：跳號、重複編號、順序顛倒、內文提到但沒有的圖表、有圖表但內文沒提到、壞掉的交叉參照。',
    about2: '公式與章節：跳號、重複編號、內文提到但沒有的公式或小節。公式要編成 (3-5) 這種含章號的寫法才會檢查。',
    about3: '參考文獻：引用了沒列、列了沒引用、清單跳號、重複列出。支援 [1] 編號式；作者年份式人名寫法多，只會提醒你確認。',
    limitTitle: '看不到什麼',
    limit: '只核對號碼在不在，不會判斷內容對不對：引用的表存在但指錯張，要自己看。做成圖片的標題、上標數字的引用、PDF 和舊版 .doc 都讀不到。沒列出問題不代表完全沒錯，交件前還是要自己看過一次。',
    copy: '複製清單', copied: '已複製', busy: '檢查中…', kofi: '覺得有用，請我喝杯咖啡', repo: '看原始碼、回報問題',
    fix: '要修', check: '請確認', figure: '圖表', cross: '公式與章節', ref: '參考文獻',
    pdf: 'PDF 讀不到編號資訊，請改用 Word 的 .docx 檔。', bad: '讀不了這個檔案，請用 Word 另存一次再試。',
    none: '沒有找到問題', head: (f, c) => `${f} 個地方要修，${c} 個請你確認`,
    stats: (s) => `讀到圖 ${s.figures} 張、表 ${s.tables} 張、公式 ${s.equations} 條、文獻 ${s.entries} 筆、引用 ${s.cites} 次。數字和你的論文差很多的話，代表有些內容沒讀到。`,
    where: '位置：', colon: '：', paren: (w) => `（${w}）`, gap: '　'
  },
  en: {
    title: 'Thesis Check', switch: '中文',
    lead: 'Find gaps in figure numbers, figures that do not exist, and references that do not match in a Word thesis.',
    drop: 'Drop a .docx here, or click to choose a file', safe: 'The file is read in your browser only. It is never uploaded.',
    aboutTitle: 'What it checks',
    about1: 'Figures and tables: gaps, repeated numbers, wrong order, mentions of figures that do not exist, figures never mentioned, and broken cross-references.',
    about2: 'Equations and sections: gaps, repeated numbers, and mentions of equations or sections that do not exist. Equations are checked only when numbered with the chapter, like (3-5) or (3.5).',
    about3: 'References: cited but not listed, listed but not cited, gaps in the list, and entries listed twice. Works with [1] style. Author–year styles vary a lot, so those results only ask you to double-check.',
    limitTitle: 'What it cannot see',
    limit: 'It checks whether a number exists, not whether it is the right one: if the text points to the wrong table, you have to spot it. It cannot read captions inside pictures, superscript citations, PDF or old .doc files. A clean result does not mean there are no mistakes, so read through your thesis once more before you submit.',
    copy: 'Copy list', copied: 'Copied', busy: 'Checking…', kofi: 'Useful? Buy me a coffee', repo: 'Source code and bug reports',
    fix: 'Fix', check: 'Check', figure: 'Figures and tables', cross: 'Equations and sections', ref: 'References',
    pdf: 'Numbering cannot be read from a PDF. Use the Word .docx file.', bad: 'This file could not be read. Save a new copy in Word and try again.',
    none: 'No problems found', head: (f, c) => `${f} to fix, ${c} to double-check`,
    stats: (s) => `Read ${s.figures} figures, ${s.tables} tables, ${s.equations} equations, ${s.entries} references and ${s.cites} citations. If these are far from your thesis, some content was not read.`,
    where: 'Location: ', colon: ': ', paren: (w) => ` (${w})`, gap: ': '
  }
};

const $ = (id) => document.getElementById(id);
const el = (tag, cls, text) => { const n = document.createElement(tag); if (cls) n.className = cls; if (text) n.textContent = text; return n; };
// 語言：網址的 ?lang=en 優先，再來是上次選的，最後看瀏覽器語言
const store = { get: () => { try { return localStorage.getItem('lang'); } catch { return null; } }, set: (v) => { try { localStorage.setItem('lang', v); } catch { /* 無痕模式存不了就算了 */ } } };
const pick = [new URLSearchParams(location.search).get('lang'), store.get(), /^zh/i.test(navigator.language) ? 'zh' : 'en'].find((x) => TEXT[x]);
let lang = pick, T = TEXT[lang], report = '', last = null, turn = 0;

function paint() {
  T = TEXT[lang];
  document.documentElement.lang = lang === 'zh' ? 'zh-Hant-TW' : 'en';
  document.title = T.title;
  document.querySelectorAll('[data-t]').forEach((n) => { n.textContent = T[n.dataset.t]; });
  $('title').setAttribute('aria-label', T.title);
  $('title').className = lang;
  $('title').replaceChildren(...(lang === 'zh' ? [...T.title].map((c) => el('span', '', c)) : [T.title]));
  $('lang').textContent = T.switch;
  $('lang').lang = lang === 'zh' ? 'en' : 'zh-Hant-TW';
  $('foot').replaceChildren();
  for (const [url, text, cls] of [[KOFI_URL, T.kofi, 'kofi'], [REPO_URL, T.repo, '']]) if (url) {
    const a = el('a', cls, text); a.href = url; a.rel = 'noopener'; a.target = '_blank'; $('foot').append(a);
  }
}

async function run(file, focus = true) {
  if (!file) return;
  const me = ++turn;
  $('result').hidden = true;
  $('status').className = '';
  $('status').textContent = T.busy;
  try {
    if (/\.pdf$/i.test(file.name)) { last = file; throw new Error(T.pdf); }
    last = file;
    const r = await ThesisChecker.check(await file.arrayBuffer(), lang);
    if (me !== turn) return;
    show(r, file.name, focus);
    $('status').textContent = '';
  } catch (e) {
    if (me !== turn) return;
    $('status').className = 'bad';
    $('status').textContent = e.message || T.bad;
  }
}

function show({ findings, stats }, name, focus) {
  const fix = findings.filter((f) => f.level === 'fix').length, chk = findings.length - fix;
  const head = findings.length ? T.head(fix, chk) : T.none, st = T.stats(stats);
  $('headline').textContent = head;
  $('stats').textContent = st;
  const lines = [name + T.colon + head, st], box = $('lists');
  box.replaceChildren();
  for (const g of ['figure', 'cross', 'ref']) {
    const fs = findings.filter((f) => f.group === g).sort((a, b) => (a.level === 'fix' ? 0 : 1) - (b.level === 'fix' ? 0 : 1));
    if (!fs.length) continue;
    box.append(el('h3', '', T[g]));
    lines.push('', T[g]);
    const ul = el('ul');
    for (const f of fs) {
      const li = el('li', f.level), t = el('p', 't');
      t.append(el('span', 'lv', T[f.level]), el('span', 'tt', f.title));
      li.append(t, el('p', 'd', f.detail));
      if (f.before || f.hit) {
        const x = el('p', 'x');
        x.append(f.before); if (f.hit) x.append(el('mark', '', f.hit)); x.append(f.after);
        li.append(x, el('p', 'd w', T.where + f.where));
      }
      ul.append(li);
      lines.push(T[f.level] + T.gap + f.title + (f.where ? T.paren(f.where) : '') + (f.hit ? T.colon + f.before + f.hit + f.after : ''));
    }
    box.append(ul);
  }
  report = lines.join('\n');
  $('copy').textContent = T.copy;
  $('result').hidden = false;
  if (focus) $('headline').focus();
}

paint();
$('lang').addEventListener('click', () => { lang = lang === 'zh' ? 'en' : 'zh'; store.set(lang); paint(); $('status').textContent = ''; if (last) run(last, false); });
$('file').addEventListener('change', (e) => { run(e.target.files[0]); e.target.value = ''; });
for (const t of ['dragover', 'drop']) window.addEventListener(t, (e) => {
  e.preventDefault();
  $('drop').classList.toggle('over', t === 'dragover');
  if (t === 'drop') run(e.dataTransfer.files[0]);
});
window.addEventListener('dragleave', () => $('drop').classList.remove('over'));
$('copy').addEventListener('click', async () => {
  try { await navigator.clipboard.writeText(report); }
  catch { const a = el('textarea'); a.value = report; document.body.append(a); a.select(); document.execCommand('copy'); a.remove(); }
  $('copy').textContent = T.copied;
});
