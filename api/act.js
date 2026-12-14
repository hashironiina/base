const { db, auth } = require('./_lib');
const chk = (r) => { if (r.error) throw r.error; return r; };

// ---- Выгрузка результатов тестов: Word (.docx) и Excel (.csv) без внешних библиотек ----
const CRC_T = (() => {
  const t = [];
  for (let n = 0; n < 256; n++) {
    let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0;
  }
  return t;
})();
function crc32(buf) {
  let crc = 0xffffffff;
  for (let i = 0; i < buf.length; i++) crc = CRC_T[(crc ^ buf[i]) & 0xff] ^ (crc >>> 8);
  return (crc ^ 0xffffffff) >>> 0;
}
// Простейший zip (без сжатия): docx — это zip с XML-файлами
function zipStore(files) {
  const locals = [];
  const centrals = [];
  let off = 0;
  for (const f of files) {
    const name = Buffer.from(f.name, 'utf8');
    const data = f.data;
    const crc = crc32(data);
    const lh = Buffer.alloc(30);
    lh.writeUInt32LE(0x04034b50, 0); lh.writeUInt16LE(20, 4); lh.writeUInt16LE(0x0800, 6);
    lh.writeUInt16LE(0, 8); lh.writeUInt16LE(0, 10); lh.writeUInt16LE(0x21, 12);
    lh.writeUInt32LE(crc, 14); lh.writeUInt32LE(data.length, 18); lh.writeUInt32LE(data.length, 22);
    lh.writeUInt16LE(name.length, 26); lh.writeUInt16LE(0, 28);
    locals.push(lh, name, data);
    const ch = Buffer.alloc(46);
    ch.writeUInt32LE(0x02014b50, 0); ch.writeUInt16LE(20, 4); ch.writeUInt16LE(20, 6); ch.writeUInt16LE(0x0800, 8);
    ch.writeUInt16LE(0, 10); ch.writeUInt16LE(0, 12); ch.writeUInt16LE(0x21, 14);
    ch.writeUInt32LE(crc, 16); ch.writeUInt32LE(data.length, 20); ch.writeUInt32LE(data.length, 24);
    ch.writeUInt16LE(name.length, 28); ch.writeUInt32LE(off, 42);
    centrals.push(ch, name);
    off += 30 + name.length + data.length;
  }
  const cd = Buffer.concat(centrals);
  const end = Buffer.alloc(22);
  end.writeUInt32LE(0x06054b50, 0); end.writeUInt16LE(files.length, 8); end.writeUInt16LE(files.length, 10);
  end.writeUInt32LE(cd.length, 12); end.writeUInt32LE(off, 16);
  return Buffer.concat([...locals, cd, end]);
}

const wx = (s) => String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const wrun = (t, o = {}) => '<w:r><w:rPr>' + (o.b ? '<w:b/>' : '') + (o.i ? '<w:i/>' : '') + (o.s ? '<w:strike/>' : '') + (o.sz ? '<w:sz w:val="' + o.sz + '"/>' : '') + (o.u ? '<w:u w:val="single"/>' : '') +
  '</w:rPr><w:t xml:space="preserve">' + wx(t) + '</w:t></w:r>';
const wpara = (t, o = {}) => '<w:p><w:pPr><w:spacing w:before="' + (o.before || 0) + '" w:after="' + (o.after == null ? 120 : o.after) + '"/></w:pPr>' + wrun(t, o) + '</w:p>';
const wcell = (t, w, hdr) => '<w:tc><w:tcPr><w:tcW w:w="' + w + '" w:type="dxa"/>' + (hdr ? '<w:shd w:val="clear" w:color="auto" w:fill="E9E2D8"/>' : '') + '</w:tcPr>' +
  String(t == null ? '' : t).split('\n').map((l) => '<w:p>' + wrun(l, { b: hdr }) + '</w:p>').join('') + '</w:tc>';
const wtable = (rows, widths) => '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblBorders>' +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => '<w:' + s + ' w:val="single" w:sz="4" w:space="0" w:color="999999"/>').join('') +
  '</w:tblBorders></w:tblPr><w:tblGrid>' + widths.map((w) => '<w:gridCol w:w="' + w + '"/>').join('') + '</w:tblGrid>' +
  rows.map((r, i) => '<w:tr>' + r.map((c, j) => wcell(c, widths[j], i === 0)).join('') + '</w:tr>').join('') + '</w:tbl><w:p/>';

function buildExport({ att, names, format, tz }) {
  const zone = typeof tz === 'string' && tz.length < 60 ? tz : 'Europe/Moscow';
  const fmt = (v) => {
    try { return new Date(v).toLocaleString('ru-RU', { timeZone: zone, day: '2-digit', month: '2-digit', year: 'numeric', hour: '2-digit', minute: '2-digit' }); }
    catch (e) { return String(v); }
  };
  const nm = (id) => names[id] || ('ID ' + id);
  const by = {};
  att.forEach((a) => { (by[a.telegram_id] = by[a.telegram_id] || []).push(a); });
  const ids = Object.keys(by).sort((a, b) => nm(a).localeCompare(nm(b), 'ru'));
  const stamp = new Date().toISOString().slice(0, 10);
  const wrongOf = (a) => (a.detail || []).filter((m) => !m.ok);

  if (format === 'csv') {
    const q = (v) => '"' + String(v == null ? '' : v).replace(/"/g, '""') + '"';
    const rows = [['Стажёр', 'Этап', 'Дата', 'Результат, %', 'Итог', 'Ошибки']];
    ids.forEach((id) => by[id].forEach((a) => rows.push([
      nm(id), a.stage, fmt(a.created_at), a.score, a.passed ? 'сдан' : 'не сдан',
      a.detail ? wrongOf(a).map((m) => m.q + ' — ответил: ' + m.chosen + '; правильно: ' + m.correct).join('\n') : 'детали не сохранены',
    ])));
    return {
      buffer: Buffer.from('\ufeff' + rows.map((r) => r.map(q).join(';')).join('\r\n'), 'utf8'),
      filename: 'test-results-' + stamp + '.csv',
      mime: 'text/csv',
    };
  }

  let body = wpara('Результаты тестов стажёров', { b: 1, sz: 36, after: 80 }) + wpara('Выгрузка от ' + fmt(new Date()), { i: 1, after: 240 });
  body += wpara('Сводка', { b: 1, sz: 28, before: 120 });
  const sum = [['Стажёр', 'Этап', 'Попыток', 'Лучший результат', 'Итог']];
  ids.forEach((id) => {
    [...new Set(by[id].map((a) => a.stage))].sort((a, b) => a - b).forEach((g) => {
      const a = by[id].filter((x) => x.stage === g);
      const okA = a.find((x) => x.passed);
      sum.push([nm(id), String(g), String(a.length), Math.max(...a.map((x) => x.score)) + '%', okA ? 'сдан ' + fmt(okA.created_at) : 'не сдан']);
    });
  });
  body += wtable(sum, [2400, 800, 1100, 1700, 3000]);
  ids.forEach((id) => {
    body += wpara(nm(id), { b: 1, sz: 28, before: 240 });
    by[id].forEach((a) => {
      body += wpara('Этап ' + a.stage + ' — ' + fmt(a.created_at) + ' — ' + a.score + '% (' + (a.passed ? 'сдан' : 'не сдан') + ')', { b: 1, before: 120, after: 80 });
      if (!a.detail) body += wpara('Детали этой попытки не сохранились.', { i: 1 });
      else if (!wrongOf(a).length) body += wpara('Ошибок нет.');
      else body += wtable([['Вопрос', 'Ответ стажёра', 'Правильный ответ']].concat(wrongOf(a).map((m) => [m.q, m.chosen, m.correct])), [4200, 2400, 2400]);
    });
  });
  const doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + body +
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr></w:body></w:document>';
  const types = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>';
  const rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
  return {
    buffer: zipStore([
      { name: '[Content_Types].xml', data: Buffer.from(types, 'utf8') },
      { name: '_rels/.rels', data: Buffer.from(rels, 'utf8') },
      { name: 'word/document.xml', data: Buffer.from(doc, 'utf8') },
    ]),
    filename: 'test-results-' + stamp + '.docx',
    mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  };
}

// ---- Выгрузка всей базы знаний в Word (.docx) ----
const HX = (s) => String(s == null ? '' : s)
  .replace(/&nbsp;/g, ' ').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&#39;|&#x27;/g, "'")
  .replace(/&#(\d+);/g, (_, n) => String.fromCodePoint(Number(n))).replace(/&amp;/g, '&');
// Разбираем простой HTML статьи в дерево
function parseHtml(html) {
  const root = { tag: 'root', cls: '', children: [] };
  const stack = [root];
  const VOID = new Set(['br', 'hr', 'img', 'col']);
  const re = /<(\/?)([a-zA-Z0-9]+)([^>]*)>|([^<]+)/g;
  let m;
  while ((m = re.exec(String(html || '')))) {
    const cur = stack[stack.length - 1];
    if (m[4] != null) { cur.children.push({ text: HX(m[4]) }); continue; }
    const tag = m[2].toLowerCase();
    const attrs = m[3] || '';
    if (m[1] === '/') {
      for (let i = stack.length - 1; i > 0; i--) if (stack[i].tag === tag) { stack.length = i; break; }
      continue;
    }
    const node = { tag, cls: (attrs.match(/class="([^"]*)"/) || [])[1] || '', children: [] };
    cur.children.push(node);
    if (!VOID.has(tag) && !/\/\s*$/.test(attrs)) stack.push(node);
  }
  return root;
}
const rr = (t, o = {}) => wrun(t, o);
const pp = (runs, o = {}) => '<w:p><w:pPr>' + (o.style ? '<w:pStyle w:val="' + o.style + '"/>' : '') +
  (o.border ? '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="999999"/></w:pBdr>' : '') +
  (o.shade ? '<w:shd w:val="clear" w:color="auto" w:fill="' + o.shade + '"/>' : '') +
  (o.after != null || o.before != null ? '<w:spacing w:before="' + (o.before || 0) + '" w:after="' + (o.after == null ? 120 : o.after) + '"/>' : '') +
  (o.ind ? '<w:ind w:left="' + o.ind + '"' + (o.hang ? ' w:hanging="' + o.hang + '"' : '') + '/>' : '') +
  '</w:pPr>' + (Array.isArray(runs) ? runs.join('') : runs) + '</w:p>';
function textOf(nodes) {
  let s = '';
  for (const n of nodes) {
    if (n.text != null) s += n.text;
    else if (n.tag === 'br') s += '\n';
    else { s += textOf(n.children); if (['p', 'li', 'tr'].includes(n.tag)) s += '\n'; }
  }
  return s;
}
function inl(nodes, f, out) {
  for (const n of nodes) {
    if (n.text != null) { if (n.text) out.push(rr(n.text, f)); continue; }
    if (n.tag === 'br') { out.push('<w:r><w:br/></w:r>'); continue; }
    const g = { ...f };
    if (n.tag === 'strong' || n.tag === 'b') g.b = 1;
    if (n.tag === 'em' || n.tag === 'i') g.i = 1;
    if (n.tag === 'u' || n.tag === 'a') g.u = 1;
    if (n.tag === 's' || n.tag === 'strike') g.s = 1;
    inl(n.children, g, out);
  }
  return out;
}
const BLK = new Set(['p', 'h1', 'h2', 'h3', 'ul', 'ol', 'blockquote', 'div', 'table', 'hr', 'li', 'thead', 'tbody', 'tr']);
function listOut(n, ctx, out, depth) {
  let i = 0;
  const check = n.cls.includes('chk');
  for (const li of n.children.filter((c) => c.tag === 'li')) {
    i++;
    const mark = check ? '☐ ' : n.tag === 'ol' ? i + '. ' : '• ';
    const kids = li.children.filter((c) => c.text != null || (c.tag !== 'ul' && c.tag !== 'ol'));
    out.push(pp([rr(mark, {})].concat(inl(kids, {}, [])), { ind: (ctx.ind || 0) + 360 + depth * 360, hang: 260, after: 60, shade: ctx.shade }));
    li.children.filter((c) => c.tag === 'ul' || c.tag === 'ol').forEach((sub) => listOut(sub, ctx, out, depth + 1));
  }
}
function tableOut(n) {
  const rows = [];
  (function find(nodes) {
    for (const c of nodes) {
      if (c.tag === 'tr') rows.push(c.children.filter((x) => x.tag === 'td' || x.tag === 'th').map((x) => textOf(x.children).trim()));
      else if (c.children) find(c.children);
    }
  })(n.children);
  const cols = Math.max(1, ...rows.map((r) => r.length));
  if (!rows.length) return '';
  const w = Math.floor(9400 / cols);
  return wtable(rows.map((r) => { const x = r.slice(); while (x.length < cols) x.push(''); return x; }), new Array(cols).fill(w));
}
function blocks(nodes, ctx, out) {
  let buf = [];
  const flush = () => {
    if (buf.length && textOf(buf).trim()) out.push(pp(inl(buf, {}, []), { ind: ctx.ind, shade: ctx.shade }));
    buf = [];
  };
  for (const n of nodes) {
    if (n.text != null || !BLK.has(n.tag)) { buf.push(n); continue; }
    flush();
    const t = n.tag;
    if (t === 'p') { if (textOf(n.children).trim()) out.push(pp(inl(n.children, {}, []), { ind: ctx.ind, shade: ctx.shade })); }
    else if (t === 'h1' || t === 'h2') out.push(pp(inl(n.children, {}, []), { style: 'Heading3' }));
    else if (t === 'h3') out.push(pp(inl(n.children, {}, []), { style: 'Heading4' }));
    else if (t === 'ul' || t === 'ol') listOut(n, ctx, out, 0);
    else if (t === 'blockquote') blocks(n.children, { ...ctx, ind: (ctx.ind || 0) + 400 }, out);
    else if (t === 'div') blocks(n.children, n.cls.includes('note') ? { ...ctx, shade: 'F3E5DA' } : ctx, out);
    else if (t === 'hr') out.push(pp('', { border: 1 }));
    else if (t === 'table') out.push(tableOut(n));
    else blocks(n.children, ctx, out);
  }
  flush();
}
const STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
  '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/></w:rPr></w:rPrDefault>' +
  '<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="264" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
  '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
  [['Heading1', 'heading 1', 0, 36, '<w:pageBreakBefore/>', 360], ['Heading2', 'heading 2', 1, 28, '', 240], ['Heading3', 'heading 3', 2, 24, '', 200], ['Heading4', 'heading 4', 3, 22, '', 160]].map(
    ([id, name, lvl, sz, extra, before]) => '<w:style w:type="paragraph" w:styleId="' + id + '"><w:name w:val="' + name + '"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/><w:pPr><w:keepNext/>' + extra +
      '<w:spacing w:before="' + before + '" w:after="120"/><w:outlineLvl w:val="' + lvl + '"/></w:pPr><w:rPr><w:b/><w:sz w:val="' + sz + '"/></w:rPr></w:style>').join('') +
  '</w:styles>';

function buildKnowledgeDoc({ sections, articles, tz }) {
  const zone = typeof tz === 'string' && tz.length < 60 ? tz : 'Europe/Moscow';
  let when;
  try { when = new Date().toLocaleDateString('ru-RU', { timeZone: zone, day: '2-digit', month: '2-digit', year: 'numeric' }); } catch (e) { when = new Date().toISOString().slice(0, 10); }
  const secs = sections.filter((s) => articles.some((a) => a.section_id === s.id));
  const inSec = (s) => articles.filter((a) => a.section_id === s.id);
  let body = pp([rr('База знаний', { b: 1, sz: 44 })], { after: 80 }) +
    pp([rr('Версия от ' + when + '. Без черновиков и материалов для партнёров.', { i: 1 })], { after: 240 }) +
    pp([rr('Содержание', { b: 1, sz: 28 })], { before: 120 });
  secs.forEach((s) => {
    body += pp([rr(s.title, { b: 1 })], { before: 120, after: 40 });
    inSec(s).forEach((a) => { body += pp([rr('• ' + a.title, {})], { ind: 360, after: 20 }); });
  });
  secs.forEach((s) => {
    body += pp([rr(s.title, {})], { style: 'Heading1' });
    inSec(s).forEach((a) => {
      body += pp([rr(a.title, {})], { style: 'Heading2' });
      const out = [];
      if (a.body_html) blocks(parseHtml(a.body_html).children, {}, out);
      else String(a.body || '').split('\n').forEach((l) => { if (l.trim()) out.push(pp([rr(l, {})])); });
      body += out.join('');
      if ((a.files || []).length) body += pp([rr('Прикреплённые файлы: ' + a.files.map((f) => f.title).join(', '), { i: 1 })], { before: 120 });
      if ((a.images || []).length) body += pp([rr('Фото: ' + a.images.length + ' шт. (смотри в приложении)', { i: 1 })]);
    });
  });
  const doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + body +
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="709" w:footer="709" w:gutter="0"/></w:sectPr></w:body></w:document>';
  const types = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>';
  const rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>';
  const drels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/></Relationships>';
  return {
    buffer: zipStore([
      { name: '[Content_Types].xml', data: Buffer.from(types, 'utf8') },
      { name: '_rels/.rels', data: Buffer.from(rels, 'utf8') },
      { name: 'word/document.xml', data: Buffer.from(doc, 'utf8') },
      { name: 'word/styles.xml', data: Buffer.from(STYLES, 'utf8') },
      { name: 'word/_rels/document.xml.rels', data: Buffer.from(drels, 'utf8') },
    ]),
    filename: 'knowledge-base-' + new Date().toISOString().slice(0, 10) + '.docx',
    mime: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  };
}

// Все локации старшего бариста: основная и дополнительные
async function myLocIds(me) {
  const ids = me.location_id ? [me.location_id] : [];
  const r = await db.from('user_locations').select('location_id').eq('telegram_id', me.telegram_id);
  if (!r.error) r.data.forEach((x) => { if (!ids.includes(x.location_id)) ids.push(x.location_id); });
  return ids;
}

// Снимок текущей версии статьи для истории
const snapRow = (cur, me) => ({
  article_id: cur.id, replaced_by: me.telegram_id, section_id: cur.section_id, title: cur.title,
  body: cur.body || '', body_html: cur.body_html == null ? null : cur.body_html, access: cur.access,
  stage: cur.stage || 0, draft: !!cur.draft, images: cur.images || [], files: cur.files || [],
});
// Доставка файла редактору: сначала в чат с ботом, запасной путь — ссылка
async function deliverFile(me, f, caption) {
  if (await tgSendDoc(me.telegram_id, f.filename, f.buffer, f.mime, caption)) return { sent: true };
  try {
    const old = await db.storage.from('images').list('exports', { limit: 100 });
    const dead = (old.data || []).filter((x) => Date.now() - new Date(x.created_at).getTime() > 3600e3).map((x) => 'exports/' + x.name);
    if (dead.length) await db.storage.from('images').remove(dead);
    const path = 'exports/' + Date.now() + '-' + f.filename;
    chk(await db.storage.from('images').upload(path, f.buffer, { contentType: f.mime }));
    const sg = await db.storage.from('images').createSignedUrl(path, 600, { download: f.filename });
    if (sg.error) throw sg.error;
    return { url: sg.data.signedUrl };
  } catch (e) {
    throw new Error('Не получилось отправить файл. Открой чат с ботом, нажми Start и повтори');
  }
}

// Отправка файла в личный чат с ботом (надёжнее, чем ссылка из приложения)
async function tgSendDoc(chatId, filename, buffer, mime, caption) {
  try {
    const fd = new FormData();
    fd.append('chat_id', String(chatId));
    if (caption) fd.append('caption', caption);
    fd.append('document', new Blob([buffer], { type: mime }), filename);
    const r = await fetch('https://api.telegram.org/bot' + process.env.BOT_TOKEN + '/sendDocument', { method: 'POST', body: fd });
    const j = await r.json();
    return !!j.ok;
  } catch (e) { return false; }
}



// Отправка сообщения человеку от имени бота (кнопка открывает приложение)
async function tgSend(chatId, text, appUrl) {
  const body = { chat_id: chatId, text };
  if (appUrl) body.reply_markup = { inline_keyboard: [[{ text: 'Открыть базу знаний', web_app: { url: appUrl } }]] };
  try {
    const r = await fetch('https://api.telegram.org/bot' + process.env.BOT_TOKEN + '/sendMessage', {
      method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body),
    });
    const j = await r.json();
    return !!j.ok;
  } catch (e) { return false; }
}
// Рассылка пачками по 15, чтобы не упереться в лимиты Telegram
async function broadcast(users, text, appUrl) {
  const failed = [];
  let sent = 0;
  for (let i = 0; i < users.length; i += 15) {
    const part = users.slice(i, i + 15);
    const rs = await Promise.all(part.map((u) => tgSend(u.telegram_id, text, appUrl)));
    rs.forEach((ok, k) => { if (ok) sent++; else failed.push(part[k].name); });
  }
  return { sent, failed };
}

// Уведомление старшим бариста локации (основной или дополнительной), на которой работает человек
async function notifySeniors(person, text, appUrl) {
  if (!person.location_id) return;
  const ids = new Set();
  const list = [];
  const add = (u) => { if (!ids.has(u.telegram_id)) { ids.add(u.telegram_id); list.push(u); } };
  chk(await db.from('users').select('telegram_id,name').eq('role', 'senior').eq('location_id', person.location_id)).data.forEach(add);
  const ur = await db.from('user_locations').select('telegram_id').eq('location_id', person.location_id);
  if (!ur.error && ur.data.length) {
    chk(await db.from('users').select('telegram_id,name').eq('role', 'senior').in('telegram_id', ur.data.map((x) => x.telegram_id))).data.forEach(add);
  }
  if (!list.length) return;
  const l = chk(await db.from('locations').select('name').eq('id', person.location_id)).data[0];
  await broadcast(list, text.replace('{loc}', l ? ' на локации «' + l.name + '»' : ''), appUrl);
}

// Если стажёр прошёл последний этап, он автоматически становится бариста
async function promoteIfDone(me, newStage, appUrl) {
  const top = chk(await db.from('articles').select('stage').in('access', ['staff', 'all']).eq('draft', false).is('deleted_at', null)
    .order('stage', { ascending: false }).limit(1)).data;
  const max = (top[0] && top[0].stage) || 0;
  if (!(max > 0 && newStage > max)) return false;
  chk(await db.from('users').update({ role: 'reader' }).eq('telegram_id', me.telegram_id));
  const admins = chk(await db.from('users').select('telegram_id,name').eq('role', 'admin')).data;
  await broadcast(admins, '🎓 ' + me.name + ' прошёл(а) обучение. Роль изменена: стажёр → бариста.', appUrl);
  await tgSend(me.telegram_id, '🎉 Обучение пройдено! Теперь тебе открыты все материалы.', appUrl);
  await notifySeniors(me, '🎓 ' + me.name + '{loc} прошёл(а) обучение и стал(а) бариста', appUrl);
  return true;
}

// Состояние текущего этапа стажёра: сколько статей, все ли открыты, есть ли тест
async function stageState(me) {
  const cur = chk(await db.from('articles').select('id').in('access', ['staff', 'all']).eq('draft', false).is('deleted_at', null).eq('stage', me.stage)).data;
  let readCount = 0;
  if (cur.length) {
    readCount = chk(await db.from('reads').select('article_id')
      .eq('telegram_id', me.telegram_id).in('article_id', cur.map((x) => x.id))).data.length;
  }
  const quiz = chk(await db.from('quizzes').select('*').eq('stage', me.stage)).data[0] || null;
  return {
    count: cur.length,
    allRead: readCount >= cur.length,
    hasQuiz: !!(quiz && (quiz.questions || []).length),
    quiz,
  };
}

module.exports = async (req, res) => {
  const me = await auth(req);
  if (!me) return res.status(403).json({ error: 'no_access' });
  const { action, ...d } = req.body || {};
  const appUrl = 'https://' + (req.headers['x-forwarded-host'] || req.headers.host);

  try {
    // Отметка «прочитано» доступна всем из списка
    if (action === 'read') {
      chk(await db.from('reads').upsert({ telegram_id: me.telegram_id, article_id: d.article_id }));
      let advanced = false;
      let graduated = false;
      // Если у этапа нет теста, он открывается сам, когда стажёр открыл все его статьи
      if (me.role === 'trainee') {
        const s = await stageState(me);
        if (s.count > 0 && s.allRead && !s.hasQuiz) {
          chk(await db.from('users').update({ stage: me.stage + 1 }).eq('telegram_id', me.telegram_id));
          advanced = true;
          graduated = await promoteIfDone(me, me.stage + 1, appUrl);
        }
      }
      return res.json({ ok: 1, advanced, graduated });
    }

    // Тест стажёра: вопросы без правильных ответов, проверка на сервере
    if (action === 'quizGet' || action === 'quizSubmit') {
      // Редактор может «примерить» тест стажёра в режиме просмотра: ответы не сохраняются
      const pv = me.role === 'admin' && Number(d.preview_stage) > 0;
      if (me.role !== 'trainee' && !pv) return res.status(403).json({ error: 'trainee_only' });
      const eff = pv ? { ...me, stage: Number(d.preview_stage) } : me;
      const s = await stageState(eff);
      if (!s.hasQuiz) return res.status(400).json({ error: 'no_quiz' });
      if (!pv && !s.allRead) return res.status(400).json({ error: 'read_first' });
      if (action === 'quizGet') {
        return res.json({
          ok: 1, title: s.quiz.title, pass_percent: s.quiz.pass_percent,
          questions: s.quiz.questions.map((x) => ({ q: x.q, options: x.options })),
        });
      }
      const qs = s.quiz.questions;
      const wrong = [];
      let ok = 0;
      qs.forEach((x, i) => {
        if (Number(d.answers && d.answers[i]) === x.correct) ok++; else wrong.push(i + 1);
      });
      const score = Math.round((ok / qs.length) * 100);
      const passed = score >= s.quiz.pass_percent;
      // Сохраняем, что именно отвечал стажёр (вопрос, его ответ, правильный ответ)
      const detail = qs.map((x, i) => {
        const a = Number(d.answers && d.answers[i]);
        return { q: x.q, chosen: x.options[a] != null ? x.options[a] : '—', correct: x.options[x.correct], ok: a === x.correct };
      });
      let graduated = false;
      if (!pv) {
        chk(await db.from('quiz_attempts').insert({ telegram_id: me.telegram_id, stage: me.stage, score, passed, detail }));
        if (passed) {
          chk(await db.from('users').update({ stage: me.stage + 1 }).eq('telegram_id', me.telegram_id));
          graduated = await promoteIfDone(me, me.stage + 1, appUrl);
        }
      }
      return res.json({ ok: 1, score, passed, wrong, graduated, preview: pv, wrongQ: detail.filter((m) => !m.ok).map((m) => m.q) });
    }

    // Предложения по улучшению: отправлять могут все
    if (action === 'sugCreate') {
      const kinds = { idea: 'Идея', error: 'Ошибка в статье', other: 'Другое' };
      const text = String(d.text || '').trim().slice(0, 2000);
      if (text.length < 5) throw new Error('Опиши предложение подробнее');
      const kind = kinds[d.kind] ? d.kind : 'other';
      const since = new Date(Date.now() - 864e5).toISOString();
      const cnt = chk(await db.from('suggestions').select('id').eq('created_by', me.telegram_id).gte('created_at', since)).data.length;
      if (cnt >= 10) throw new Error('Сегодня уже отправлено много предложений, попробуй завтра');
      const artId = Number(d.article_id) || null;
      const row = chk(await db.from('suggestions').insert({ created_by: me.telegram_id, kind, text, article_id: artId }).select('id')).data[0];
      let art = null;
      if (artId) { const a = chk(await db.from('articles').select('title').eq('id', artId)).data[0]; art = a && a.title; }
      const admins = chk(await db.from('users').select('telegram_id,name').eq('role', 'admin')).data;
      await broadcast(admins, '💡 Предложение №' + row.id + ' (' + kinds[kind] + ')\nот: ' + me.name + (art ? '\nСтатья: «' + art + '»' : '') + '\n\n' + text, appUrl);
      return res.json({ ok: 1 });
    }
    // Свои предложения и ответы на них видит каждый
    if (action === 'sugMine') {
      return res.json({ ok: 1, items: chk(await db.from('suggestions').select('id,kind,text,status,reply,replied_at,created_at')
        .eq('created_by', me.telegram_id).order('created_at', { ascending: false }).limit(30)).data });
    }
    // Всё остальное только для редакторов
    // Старший бариста: только свои действия и только в рамках своей локации
    let scope = null;
    // Режим просмотра: редактор видит данные выбранного старшего бариста (только чтение)
    let actor = me;
    if (me.role === 'admin' && d.preview_senior && ['progress', 'exportResults', 'seniorTrainees'].includes(action)) {
      const t = chk(await db.from('users').select('*').eq('telegram_id', Number(d.preview_senior))).data[0];
      if (!t || t.role !== 'senior') throw new Error('Старший бариста не найден');
      actor = t;
    }
    if (actor.role === 'senior' && ['progress', 'exportResults', 'seniorTrainees', 'seniorAdd', 'seniorDetach', 'seniorDeleteTrainee', 'seniorRename'].includes(action)) {
      const locIds = await myLocIds(actor);
      if (!locIds.length) throw new Error('Тебе пока не назначена локация. Напиши шеф-баристе');
      const people = chk(await db.from('users').select('telegram_id,name,role,stage,location_id').in('location_id', locIds)).data;
      scope = { people, ids: people.map((p) => p.telegram_id), locIds };
    } else if (me.role !== 'admin') return res.status(403).json({ error: 'admin_only' });

    const out = { ok: 1 };
    const save = (t, o) => (d.id ? db.from(t).update(o).eq('id', d.id) : db.from(t).insert(o));

    if (action === 'saveSection') chk(await save('sections', { title: d.title, sort_order: d.sort_order || 0 }));
    else if (action === 'deleteSection') {
      // Защита: раздел удаляется, только когда в нём нет статей (в том числе в корзине)
      const n = chk(await db.from('articles').select('id').eq('section_id', d.id)).data.length;
      if (n > 0) throw new Error('В этом разделе ещё есть статьи (' + n + ', считая корзину). Раздел можно удалить, только когда он пустой: перенеси статьи в другой раздел через «Изменить»');
      chk(await db.from('sections').delete().eq('id', d.id));
    }
    else if (action === 'saveArticle') {
      const row = {
        section_id: d.section_id, title: d.title, body: d.body || '', images: d.images || [],
        body_html: typeof d.body_html === 'string' ? d.body_html.slice(0, 200000) : null,
        access: ['staff', 'partners', 'all'].includes(d.access) ? d.access : 'staff',
        stage: Math.max(0, Math.min(9, Number(d.stage) || 0)),
        draft: !!d.draft,
        updated_at: new Date().toISOString(), updated_by: me.telegram_id,
      };
      // Новая статья встаёт в конец своего раздела
      if (!d.id) {
        const mx = chk(await db.from('articles').select('sort_order').eq('section_id', d.section_id)
          .order('sort_order', { ascending: false }).limit(1)).data;
        row.sort_order = ((mx[0] && mx[0].sort_order) || 0) + 1;
      }
      // История: перед правкой сохраняем прежнюю версию (если что-то изменилось), храним последние 30
      if (d.id) {
        const cur = chk(await db.from('articles').select('*').eq('id', d.id)).data[0];
        if (cur) {
          const same = cur.title === row.title && (cur.body || '') === row.body && (cur.body_html || null) === (row.body_html || null) &&
            cur.access === row.access && (cur.stage || 0) === row.stage && !!cur.draft === row.draft && cur.section_id === row.section_id &&
            JSON.stringify(cur.images || []) === JSON.stringify(row.images) && JSON.stringify(cur.files || []) === JSON.stringify(row.files);
          if (!same) {
            chk(await db.from('article_versions').insert(snapRow(cur, me)));
            const extra = chk(await db.from('article_versions').select('id').eq('article_id', cur.id)
              .order('replaced_at', { ascending: false }).range(30, 300)).data;
            if (extra.length) chk(await db.from('article_versions').delete().in('id', extra.map((x) => x.id)));
          }
        }
      }
      const r = chk(await save('articles', row).select('id'));
      out.id = d.id || (r.data[0] && r.data[0].id);
    }
    else if (action === 'seniorTrainees') {
      if (!scope) throw new Error('Только для старшего бариста');
      out.items = scope.people.filter((p) => p.role === 'trainee');
      out.locations = chk(await db.from('locations').select('id,name').in('id', scope.locIds)).data;
      // Бариста его локаций (только имена и роль, без Telegram ID); старшие с дополнительной локацией тоже включены
      const ur = await db.from('user_locations').select('telegram_id,location_id').in('location_id', scope.locIds);
      const ex = ur.error ? [] : ur.data;
      const staff = scope.people.filter((p) => p.role === 'reader' || p.role === 'senior')
        .map((p) => ({ telegram_id: p.telegram_id, name: p.name, role: p.role, locs: [p.location_id] }));
      if (ex.length) {
        const extraUsers = chk(await db.from('users').select('telegram_id,name,role').in('telegram_id', [...new Set(ex.map((e) => e.telegram_id))])).data;
        extraUsers.forEach((u) => {
          const mine = ex.filter((e) => e.telegram_id === u.telegram_id).map((e) => e.location_id);
          const row = staff.find((x) => x.telegram_id === u.telegram_id);
          if (row) mine.forEach((l) => { if (!row.locs.includes(l)) row.locs.push(l); });
          else if (u.role === 'reader' || u.role === 'senior') staff.push({ telegram_id: u.telegram_id, name: u.name, role: u.role, locs: mine });
        });
      }
      staff.sort((a, b) => (a.role === b.role ? 0 : a.role === 'senior' ? -1 : 1) || a.name.localeCompare(b.name, 'ru'));
      out.staff = staff.map((x) => ({ name: x.name, role: x.role, locs: x.locs, me: x.telegram_id === actor.telegram_id, id: x.role === 'reader' ? x.telegram_id : undefined }));
    }
    else if (action === 'seniorRename') {
      // Старший бариста меняет имя бариста или стажёра своей локации
      if (!scope) throw new Error('Только для старшего бариста');
      const name = String(d.name || '').trim().slice(0, 80);
      if (!name) throw new Error('Впиши имя');
      const t = scope.people.find((p) => p.telegram_id === Number(d.telegram_id) && (p.role === 'reader' || p.role === 'trainee'));
      if (!t) throw new Error('Менять имя можно только бариста и стажёрам твоих локаций');
      chk(await db.from('users').update({ name }).eq('telegram_id', t.telegram_id));
      const admins = chk(await db.from('users').select('telegram_id,name').eq('role', 'admin')).data;
      await broadcast(admins, '✏ ' + me.name + ' (старший бариста) изменил(а) имя «' + t.name + '» на «' + name + '»', appUrl);
    }
    else if (action === 'seniorDeleteTrainee') {
      // Полное удаление стажёра своей локации. Вместе с ним удаляются прогресс и результаты тестов,
      // поэтому перед удалением редакторам отправляется копия результатов; если отправить не удалось, удаление отменяется
      if (!scope) throw new Error('Только для старшего бариста');
      const t = scope.people.find((p) => p.telegram_id === Number(d.telegram_id) && p.role === 'trainee');
      if (!t) throw new Error('Стажёр не найден на твоих локациях');
      const admins = chk(await db.from('users').select('telegram_id,name').eq('role', 'admin')).data;
      const att = chk(await db.from('quiz_attempts').select('telegram_id,stage,score,passed,created_at,detail')
        .eq('telegram_id', t.telegram_id).order('created_at', { ascending: true })).data;
      if (att.length) {
        const f = buildExport({ att, names: { [t.telegram_id]: t.name }, format: 'doc', tz: d.tz });
        let delivered = 0;
        for (const a of admins) {
          if (await tgSendDoc(a.telegram_id, f.filename, f.buffer, f.mime, 'Копия результатов тестов перед удалением стажёра ' + t.name)) delivered++;
        }
        if (!delivered) throw new Error('Не удалось отправить редактору копию результатов, поэтому стажёр не удалён. Напиши шеф-баристе');
      }
      chk(await db.from('users').delete().eq('telegram_id', t.telegram_id));
      const l = chk(await db.from('locations').select('name').eq('id', t.location_id)).data[0];
      await broadcast(admins, '🗑 ' + me.name + ' (старший бариста) удалил(а) стажёра ' + t.name + (l ? ' с локации «' + l.name + '»' : '') + ' из приложения' + (att.length ? '. Копия результатов тестов отправлена выше' : ''), appUrl);
    }
    else if (action === 'seniorDetach') {
      // Старший бариста убирает бариста или стажёра со своей локации. Человек НЕ удаляется:
      // он остаётся в приложении без локации, все его результаты сохраняются
      if (!scope) throw new Error('Только для старшего бариста');
      const t = scope.people.find((p) => p.telegram_id === Number(d.telegram_id) && p.role === 'reader');
      if (!t) throw new Error('Сотрудник не найден на твоих локациях (с локации убирается только бариста, а стажёра можно удалить)');
      chk(await db.from('users').update({ location_id: null }).eq('telegram_id', t.telegram_id));
      const l = chk(await db.from('locations').select('name').eq('id', t.location_id)).data[0];
      const admins = chk(await db.from('users').select('telegram_id,name').eq('role', 'admin')).data;
      await broadcast(admins, '➖ ' + me.name + ' (старший бариста) убрал(а) с локации' + (l ? ' «' + l.name + '»' : '') + ' сотрудника ' + t.name + '. Он остался в приложении без локации', appUrl);
    }
    else if (action === 'seniorAdd') {
      // Старший бариста добавляет стажёров только на свою локацию
      if (!scope) throw new Error('Только для старшего бариста');
      const id = Number(d.telegram_id);
      const name = String(d.name || '').trim().slice(0, 80);
      if (!id || !name) throw new Error('Нужны имя и Telegram ID (число)');
      let locId = Number(d.location_id) || null;
      if (!locId) {
        if (scope.locIds.length === 1) locId = scope.locIds[0];
        else throw new Error('Выбери локацию для стажёра');
      }
      if (!scope.locIds.includes(locId)) throw new Error('Эта локация тебе не назначена');
      const ex = chk(await db.from('users').select('telegram_id,role,location_id').eq('telegram_id', id)).data[0];
      if (ex && ex.role !== 'trainee') throw new Error('Этот человек уже есть в списке с другой ролью');
      if (ex && ex.location_id && !scope.locIds.includes(ex.location_id)) throw new Error('Этот стажёр уже прикреплён к другой локации');
      chk(await db.from('users').upsert({ telegram_id: id, name, role: 'trainee', location_id: locId }));
      const l = chk(await db.from('locations').select('name').eq('id', locId)).data[0];
      const admins = chk(await db.from('users').select('telegram_id,name').eq('role', 'admin')).data;
      await broadcast(admins, '👤 ' + me.name + ' (старший бариста) добавил(а) стажёра ' + name + (l ? ' на локацию «' + l.name + '»' : ''), appUrl);
    }
    else if (action === 'versionList') {
      const items = chk(await db.from('article_versions').select('id,replaced_at,replaced_by,title').eq('article_id', d.article_id)
        .order('replaced_at', { ascending: false }).limit(30)).data;
      const names = {};
      chk(await db.from('users').select('telegram_id,name')).data.forEach((u) => { names[u.telegram_id] = u.name; });
      out.items = items.map((v) => ({ id: v.id, replaced_at: v.replaced_at, title: v.title, by: names[v.replaced_by] || null }));
    }
    else if (action === 'versionGet') {
      const v = chk(await db.from('article_versions').select('title,body').eq('id', d.id)).data[0];
      if (!v) throw new Error('Версия не найдена');
      out.title = v.title;
      out.body = v.body;
    }
    else if (action === 'versionRestore') {
      const v = chk(await db.from('article_versions').select('*').eq('id', d.id)).data[0];
      if (!v) throw new Error('Версия не найдена');
      const cur = chk(await db.from('articles').select('*').eq('id', v.article_id)).data[0];
      if (!cur) throw new Error('Статья не найдена');
      // Текущая версия тоже сохраняется, чтобы возврат можно было отменить
      chk(await db.from('article_versions').insert(snapRow(cur, me)));
      const sec = chk(await db.from('sections').select('id').eq('id', v.section_id)).data[0];
      chk(await db.from('articles').update({
        section_id: sec ? v.section_id : cur.section_id, title: v.title, body: v.body, body_html: v.body_html,
        access: v.access, stage: v.stage, draft: v.draft, images: v.images, files: v.files,
        updated_at: new Date().toISOString(), updated_by: me.telegram_id,
      }).eq('id', cur.id));
    }
    else if (action === 'trashList') {
      // Только показываем список, ничего не удаляя
      out.items = chk(await db.from('articles').select('id,title,deleted_at').not('deleted_at', 'is', null).order('deleted_at', { ascending: false })).data;
    }
    else if (action === 'trashRestore') chk(await db.from('articles').update({ deleted_at: null }).eq('id', d.id));
    else if (action === 'trashPurge') chk(await db.from('articles').delete().eq('id', d.id).not('deleted_at', 'is', null));
    else if (action === 'exportAll') {
      // Вся база знаний в Word: без черновиков, без материалов для партнёров, без удалённых
      const secs = chk(await db.from('sections').select('id,title,sort_order').order('sort_order')).data;
      const arts = chk(await db.from('articles').select('id,section_id,title,body,body_html,images,files')
        .in('access', ['staff', 'all']).eq('draft', false).is('deleted_at', null).order('sort_order').order('id')).data;
      if (!arts.length) out.empty = true;
      else Object.assign(out, await deliverFile(me, buildKnowledgeDoc({ sections: secs, articles: arts, tz: d.tz }), 'База знаний (без черновиков и материалов для партнёров)'));
    }
    else if (action === 'sugList') {
      const items = chk(await db.from('suggestions').select('*').order('created_at', { ascending: false }).limit(100)).data;
      const names = {};
      chk(await db.from('users').select('telegram_id,name')).data.forEach((u) => { names[u.telegram_id] = u.name; });
      const ids = [...new Set(items.map((x) => x.article_id).filter(Boolean))];
      const titles = {};
      if (ids.length) chk(await db.from('articles').select('id,title').in('id', ids)).data.forEach((a) => { titles[a.id] = a.title; });
      out.items = items.map((x) => ({ ...x, art: x.article_id ? titles[x.article_id] || null : null }));
      out.names = names;
    }
    else if (action === 'sugReply') {
      const text = String(d.text || '').trim().slice(0, 2000);
      if (!text) throw new Error('Впиши текст ответа');
      const sg = chk(await db.from('suggestions').select('id,created_by,text,status').eq('id', d.id)).data[0];
      if (!sg) throw new Error('Предложение не найдено');
      chk(await db.from('suggestions').update({ reply: text, replied_at: new Date().toISOString(), status: sg.status === 'new' ? 'seen' : sg.status }).eq('id', d.id));
      const quote = sg.text.length > 120 ? sg.text.slice(0, 120) + '…' : sg.text;
      out.delivered = await tgSend(sg.created_by, '💬 Ответ на твоё предложение №' + sg.id + '\n«' + quote + '»\n\n' + text, appUrl);
    }
    else if (action === 'sugStatus') {
      if (!['new', 'seen', 'done'].includes(d.status)) throw new Error('Неверный статус');
      const sg = chk(await db.from('suggestions').update({ status: d.status }).eq('id', d.id).select('id,created_by')).data[0];
      if (sg && d.status !== 'new' && sg.created_by !== me.telegram_id) {
        await tgSend(sg.created_by, '💡 Твоё предложение №' + sg.id + ': ' + (d.status === 'done' ? 'сделано, спасибо!' : 'рассмотрено'), appUrl);
      }
    }
    else if (action === 'articleFiles') {
      // Прикреплённые файлы сохраняются сразу (без кнопки «Сохранить» у статьи).
      // Сами файлы в хранилище остаются, чтобы «История» могла вернуть старую версию
      const files = (Array.isArray(d.files) ? d.files : [])
        .filter((f) => f && typeof f.path === 'string' && f.path.startsWith('files/'))
        .slice(0, 10)
        .map((f) => ({ path: f.path, title: String(f.title || 'Файл').slice(0, 200), size: Number(f.size) || 0 }));
      chk(await db.from('articles').update({ files, updated_at: new Date().toISOString(), updated_by: me.telegram_id }).eq('id', d.id));
    }
    else if (action === 'fileUrl') {
      // Адрес для прямой загрузки файла в хранилище (в обход лимита размера Vercel)
      const ext = ['.pdf', '.doc', '.docx'].includes(d.ext) ? d.ext : null;
      if (!ext) throw new Error('Подходят только PDF и Word');
      const path = 'files/' + Date.now() + '-' + Math.random().toString(36).slice(2, 8) + ext;
      const r = await db.storage.from('images').createSignedUploadUrl(path);
      if (r.error) throw r.error;
      out.signedUrl = r.data.signedUrl;
      out.path = path;
    }
    else if (action === 'fileUpload') {
      // Запасной путь: файл до ~3 МБ через сервер
      const path = String(d.path || '');
      const ext = (path.match(/\.(pdf|docx?)$/) || [])[0];
      if (!path.startsWith('files/') || !ext) throw new Error('Неверный файл');
      const types = { '.pdf': 'application/pdf', '.doc': 'application/msword', '.docx': 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' };
      chk(await db.storage.from('images').upload(path, Buffer.from(d.data, 'base64'), { contentType: types[ext], upsert: true }));
    }
    else if (action === 'exportResults') {
      // Выгрузка результатов тестов: Word (.docx) с разбором ошибок или Excel (.csv)
      // Выгрузка только по выбранной локации (редактор: любая или «без локации»; старший: в пределах своих)
      let allowIds = scope ? scope.ids : null;
      if (d.location_id) {
        const lf = d.location_id === 'none'
          ? chk(await db.from('users').select('telegram_id').is('location_id', null)).data
          : chk(await db.from('users').select('telegram_id').eq('location_id', Number(d.location_id))).data;
        const ids = lf.map((u) => u.telegram_id);
        allowIds = allowIds ? ids.filter((x) => allowIds.includes(x)) : ids;
      }
      let att = [];
      for (let i = 0; ; i += 1000) {
        let q = db.from('quiz_attempts').select('telegram_id,stage,score,passed,created_at,detail')
          .order('created_at', { ascending: true }).range(i, i + 999);
        if (d.telegram_id) q = q.eq('telegram_id', d.telegram_id);
        if (allowIds) q = q.in('telegram_id', allowIds);
        const x = chk(await q).data;
        att = att.concat(x);
        if (x.length < 1000) break;
      }
      if (!att.length) out.empty = true;
      else {
        const names = {};
        chk(await db.from('users').select('telegram_id,name')).data.forEach((u) => { names[u.telegram_id] = u.name; });
        const f = buildExport({ att, names, format: d.format === 'csv' ? 'csv' : 'doc', tz: d.tz });
        // Основной путь: бот присылает файл в личный чат
        if (await tgSendDoc(me.telegram_id, f.filename, f.buffer, f.mime, 'Результаты тестов стажёров')) out.sent = true;
        else {
          // Запасной путь: ссылка на скачивание
          try {
            const old = await db.storage.from('images').list('exports', { limit: 100 });
            const dead = (old.data || []).filter((x) => Date.now() - new Date(x.created_at).getTime() > 3600e3).map((x) => 'exports/' + x.name);
            if (dead.length) await db.storage.from('images').remove(dead);
            const path = 'exports/' + Date.now() + '-' + f.filename;
            chk(await db.storage.from('images').upload(path, f.buffer, { contentType: f.mime }));
            const sg = await db.storage.from('images').createSignedUrl(path, 600, { download: f.filename });
            if (sg.error) throw sg.error;
            out.url = sg.data.signedUrl;
          } catch (e) {
            throw new Error('Не получилось отправить файл. Открой чат с ботом, нажми Start и повтори');
          }
        }
      }
    }
    else if (action === 'notify') {
      // Уведомление в Telegram: об одной статье или свободное сообщение
      const appUrl = 'https://' + (req.headers['x-forwarded-host'] || req.headers.host);
      const all = chk(await db.from('users').select('telegram_id,name,role,stage').neq('role', 'admin')).data;
      let to, text;
      if (d.article_id) {
        const a = chk(await db.from('articles').select('title,access,stage,section_id,draft').eq('id', d.article_id)).data[0];
        if (!a) throw new Error('Статья не найдена');
        if (a.draft) throw new Error('Статья в черновиках: уведомление не отправлено');
        const sec = chk(await db.from('sections').select('title').eq('id', a.section_id)).data[0];
        const roles = a.access === 'partners' ? ['partner'] : a.access === 'all' ? ['reader', 'trainee', 'partner'] : ['reader', 'trainee'];
        // Стажёр получает уведомление, только если статья уже открыта на его этапе
        to = all.filter((u) => roles.includes(u.role) && (u.role !== 'trainee' || (a.stage >= 1 && u.stage >= a.stage)));
        text = (d.kind === 'new' ? '📚 Новая статья' : '📚 Статья обновлена') + '\n«' + a.title + '»' + (sec ? '\nРаздел: ' + sec.title : '');
      } else {
        const set = { all: ['reader', 'trainee', 'partner'], staff: ['reader', 'trainee'], trainees: ['trainee'], partners: ['partner'] }[d.audience] || ['reader', 'trainee'];
        to = all.filter((u) => set.includes(u.role));
        text = String(d.text || '').trim();
        if (!text) throw new Error('Введи текст сообщения');
      }
      Object.assign(out, await broadcast(to, text.slice(0, 3500), appUrl));
      out.total = to.length;
    }
    else if (action === 'reorder') {
      // Новый порядок статей внутри раздела: ids в нужной очерёдности
      const ids = (d.ids || []).map(Number).filter(Boolean);
      const rs = await Promise.all(ids.map((id, i) => db.from('articles').update({ sort_order: i + 1 }).eq('id', id)));
      rs.forEach(chk);
    }
    else if (action === 'deleteArticle') {
      chk(await db.from('articles').update({ deleted_at: new Date().toISOString() }).eq('id', d.id));
      // Статьи, пролежавшие в корзине больше 30 дней, убираются насовсем
      const lim = new Date(Date.now() - 30 * 864e5).toISOString();
      chk(await db.from('articles').delete().not('deleted_at', 'is', null).lt('deleted_at', lim));
    }
    else if (action === 'upload') {
      const name = Date.now() + '-' + Math.random().toString(36).slice(2, 8) + '.jpg';
      chk(await db.storage.from('images').upload(name, Buffer.from(d.data, 'base64'), { contentType: 'image/jpeg' }));
      out.name = name;
    }
    else if (action === 'listUsers') {
      out.users = chk(await db.from('users').select('*').order('name')).data;
      // Локации (если таблица ещё не создана, список просто пустой)
      const lr = await db.from('locations').select('id,name').order('sort_order').order('name');
      out.locations = lr.error ? [] : lr.data;
      const ur = await db.from('user_locations').select('telegram_id,location_id');
      out.extras = ur.error ? [] : ur.data;
    }
    else if (action === 'saveUser') chk(await db.from('users').upsert({
      telegram_id: Number(d.telegram_id), name: d.name,
      role: ['admin', 'partner', 'trainee', 'senior'].includes(d.role) ? d.role : 'reader',
      ...(Number(d.location_id) ? { location_id: Number(d.location_id) } : {}),
    }));
    else if (action === 'renameUser') {
      const name = String(d.name || '').trim().slice(0, 80);
      if (!name) throw new Error('Впиши имя');
      chk(await db.from('users').update({ name }).eq('telegram_id', d.telegram_id));
    }
    else if (action === 'setLocation') chk(await db.from('users').update({ location_id: Number(d.location_id) || null }).eq('telegram_id', d.telegram_id));
    else if (action === 'userLocAdd') {
      const u = chk(await db.from('users').select('telegram_id,role,location_id').eq('telegram_id', d.telegram_id)).data[0];
      if (!u || u.role !== 'senior') throw new Error('Дополнительные локации можно добавлять только старшему бариста');
      const loc = Number(d.location_id);
      if (!loc) throw new Error('Выбери локацию');
      if (u.location_id === loc) throw new Error('Это уже его основная локация');
      chk(await db.from('user_locations').upsert({ telegram_id: u.telegram_id, location_id: loc }));
    }
    else if (action === 'userLocRemove') chk(await db.from('user_locations').delete().eq('telegram_id', d.telegram_id).eq('location_id', d.location_id));
    else if (action === 'locList') {
      const locs = chk(await db.from('locations').select('id,name,sort_order').order('sort_order').order('name')).data;
      const us = chk(await db.from('users').select('telegram_id,name,location_id')).data;
      const urr = await db.from('user_locations').select('telegram_id,location_id');
      const extra = urr.error ? [] : urr.data;
      out.items = locs.map((l) => ({
        ...l,
        people: us.filter((u) => u.location_id === l.id).map((u) => u.name).concat(
          extra.filter((e) => e.location_id === l.id).map((e) => { const u = us.find((x) => x.telegram_id === e.telegram_id); return u ? u.name + ' (доп.)' : null; }).filter(Boolean)),
      }));
      out.unassigned = us.filter((u) => !u.location_id).length;
    }
    else if (action === 'locSave') {
      const name = String(d.name || '').trim().slice(0, 80);
      if (!name) throw new Error('Впиши название локации');
      let r;
      if (d.id) r = await db.from('locations').update({ name }).eq('id', d.id);
      else {
        const mx = chk(await db.from('locations').select('sort_order').order('sort_order', { ascending: false }).limit(1)).data;
        r = await db.from('locations').insert({ name, sort_order: ((mx[0] && mx[0].sort_order) || 0) + 1 });
      }
      if (r.error) throw new Error(/duplicate|unique/i.test(r.error.message) ? 'Такая локация уже есть' : r.error.message);
    }
    else if (action === 'locDelete') {
      // Защита: нельзя удалить локацию, к которой прикреплены сотрудники
      const n = chk(await db.from('users').select('telegram_id').eq('location_id', d.id)).data.length;
      const exr = await db.from('user_locations').select('telegram_id').eq('location_id', d.id);
      const m = exr.error ? 0 : exr.data.length;
      if (n + m > 0) throw new Error('К этой локации прикреплено сотрудников: ' + (n + m) + '. Сначала переведи их в другую локацию в разделе «Люди»');
      chk(await db.from('locations').delete().eq('id', d.id));
    }
    else if (action === 'setRole') {
      if (Number(d.telegram_id) === me.telegram_id) throw new Error('Свою роль менять нельзя');
      if (!['admin', 'reader', 'partner', 'trainee', 'senior'].includes(d.role)) throw new Error('Неверная роль');
      const was = chk(await db.from('users').select('telegram_id,name,role,location_id').eq('telegram_id', d.telegram_id)).data[0];
      chk(await db.from('users').update({ role: d.role }).eq('telegram_id', d.telegram_id));
      if (was && was.role === 'trainee' && d.role === 'reader') {
        await notifySeniors(was, '🎓 ' + was.name + '{loc} переведён(а) из стажёров в бариста', appUrl);
      }
    }
    else if (action === 'setStage') chk(await db.from('users')
      .update({ stage: Math.max(1, Number(d.stage) || 1) }).eq('telegram_id', d.telegram_id));
    else if (action === 'deleteUser') {
      if (Number(d.telegram_id) === me.telegram_id) throw new Error('Нельзя удалить себя');
      chk(await db.from('users').delete().eq('telegram_id', d.telegram_id));
    }
    else if (action === 'quizList') out.quizzes = chk(await db.from('quizzes').select('*').order('stage')).data;
    else if (action === 'quizSave') {
      const qs = (d.questions || []).map((x, i) => {
        const raw = (x.options || []).map((s) => String(s || '').trim());
        const opts = raw.filter(Boolean);
        const c = raw[x.correct] ? opts.indexOf(raw[x.correct]) : -1;
        if (!String(x.q || '').trim() || opts.length < 2 || c < 0) throw new Error('Вопрос ' + (i + 1) + ' заполнен не полностью');
        return { q: String(x.q).trim(), options: opts, correct: c };
      });
      if (!qs.length) throw new Error('Добавь хотя бы один вопрос');
      const stage = Math.max(1, Number(d.stage) || 1);
      const row = {
        stage, title: d.title || '',
        pass_percent: Math.max(1, Math.min(100, Number(d.pass_percent) || 80)), questions: qs,
      };
      const old = Number(d.old_stage) || 0;
      if (old && old !== stage) {
        // Перенос теста на другой этап: целевой этап должен быть свободен
        const clash = chk(await db.from('quizzes').select('id').eq('stage', stage)).data;
        if (clash.length) throw new Error('На этапе ' + stage + ' уже есть тест. Выбери свободный этап или сначала удали тот тест');
        chk(await db.from('quizzes').update(row).eq('stage', old));
      } else chk(await db.from('quizzes').upsert(row, { onConflict: 'stage' }));
    }
    else if (action === 'quizDelete') chk(await db.from('quizzes').delete().eq('stage', Number(d.stage)));
    else if (action === 'progress') {
      // Кто какие статьи открывал: бариста («читает») и стажёры
      out.users = chk(await db.from('users').select('telegram_id,name').eq('role', 'reader').order('name')).data;
      const nmap = {};
      chk(await db.from('users').select('telegram_id,name')).data.forEach((u) => { nmap[u.telegram_id] = u.name; });
      out.names = nmap;
      const lrows = await db.from('locations').select('id,name');
      out.locmap = lrows.error ? {} : Object.fromEntries(lrows.data.map((l) => [l.id, l.name]));
      out.trainees = chk(await db.from('users').select('telegram_id,name,stage,location_id').eq('role', 'trainee').order('name')).data;
      out.articles = chk(await db.from('articles').select('id,title,stage').in('access', ['staff', 'all']).eq('draft', false).is('deleted_at', null).order('section_id').order('sort_order').order('id')).data;
      let attempts = [];
      for (let i = 0; ; i += 1000) {
        const x = chk(await db.from('quiz_attempts').select('id,telegram_id,stage,score,passed,created_at,detail')
          .order('created_at', { ascending: false }).range(i, i + 999)).data;
        attempts = attempts.concat(x);
        if (x.length < 1000) break;
      }
      out.attempts = attempts;
      let reads = [];
      for (let i = 0; ; i += 1000) {
        const x = chk(await db.from('reads').select('telegram_id,article_id').range(i, i + 999)).data;
        reads = reads.concat(x);
        if (x.length < 1000) break;
      }
      out.reads = reads;
      // Старшему баристе показываем только людей его локации
      if (scope) {
        const ok = new Set(scope.ids);
        out.users = [];
        out.trainees = out.trainees.filter((t) => ok.has(t.telegram_id));
        out.attempts = out.attempts.filter((a) => ok.has(a.telegram_id));
        out.reads = out.reads.filter((r) => ok.has(r.telegram_id));
        const nm = {};
        Object.keys(out.names).forEach((k) => { if (ok.has(Number(k))) nm[k] = out.names[k]; });
        out.names = nm;
      }
    }
    else return res.status(400).json({ error: 'bad_action' });

    res.json(out);
  } catch (e) {
    res.status(500).json({ error: e.message || 'error' });
  }
};
