/** Fill a .docx template (original form layout untouched) — placeholders:
 *  {{key|fallback}}  value or the original dotted line when empty
 *  {{?key|fallback}} empty when key has a value (extra dotted lines), else fallback
 *  {{cb:group.opt}} / {{cb:key}} / {{cb:.field}}  → ☑ / ☐
 *  {{@list}}…{{/list}} repeat paragraph block   ·   {{#list}} repeat table row
 *  inside repeats: {{.field|fb}}  {{.n}} (1-based)
 */
function fillDocxXml_(xml, data) {
  const esc = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  const txt = s => esc(s).split(/\r?\n/).join('</w:t><w:br/><w:t xml:space="preserve">');
  const empty = v => v === undefined || v === null || String(v).trim() === '';
  const list = k => { const a = Array.isArray(data[k]) ? data[k].filter(it => it && Object.keys(it).some(f => !empty(it[f]))) : []; return a.length ? a : [{}]; };
  const checked = (path, item) => {
    if (path.charAt(0) === '.') return !!(item && item[path.slice(1)] && item[path.slice(1)] !== 'false');
    const i = path.indexOf('.'); if (i < 0) return !!data[path] && data[path] !== 'false';
    const g = data[path.slice(0, i)], o = path.slice(i + 1);
    return Array.isArray(g) ? g.indexOf(o) >= 0 : g === o;
  };
  const box = on => on ? '☑' : '☐';
  const fillItem = (seg, it, n) => seg
    .replace(/\{\{\.n\}\}/g, String(n + 1))
    .replace(/\{\{cb:(\.[^{}]+)\}\}/g, (m, p) => box(checked(p, it)))
    .replace(/\{\{\.([^{}|]+)(?:\|([^{}]*))?\}\}/g, (m, f, fb) => empty(it[f]) ? esc(fb || '') : ' ' + txt(it[f]) + ' ');
  xml = xml.replace(/<w:tr\b(?:(?!<w:tr\b)[\s\S])*?\{\{#(\w+)\}\}[\s\S]*?<\/w:tr>/g, (row, key) =>
    list(key).map((it, n) => fillItem(row.replace('{{#' + key + '}}', ''), it, n)).join(''));
  xml = xml.replace(/<w:p\b(?:(?!<w:p\b)[\s\S])*?\{\{@(\w+)\}\}[\s\S]*?\{\{\/\1\}\}[\s\S]*?<\/w:p>/g, (blk, key) => {
    const b = blk.replace('{{@' + key + '}}', '').replace('{{/' + key + '}}', '');
    return list(key).map((it, n) => fillItem(b, it, n)).join('');
  });
  xml = xml.replace(/\{\{cb:([^{}]+)\}\}/g, (m, p) => box(checked(p)));
  xml = xml.replace(/\{\{\?([^{}|]+)\|([^{}]*)\}\}/g, (m, k, fb) => empty(data[k]) ? esc(fb) : '');
  xml = xml.replace(/\{\{([^{}|#@\/.?]+)(?:\|([^{}]*))?\}\}/g, (m, k, fb) => empty(data[k]) ? esc(fb || '') : ' ' + txt(data[k]) + ' ');
  return xml;
}

/** template blob (.docx) + data → filled .docx blob */
function fillDocx_(tplBlob, data, fileName) {
  const parts = Utilities.unzip(tplBlob).map(b => {
    if (b.getName() !== 'word/document.xml') return b;
    return Utilities.newBlob(fillDocxXml_(b.getDataAsString('UTF-8'), data), 'application/xml', 'word/document.xml');
  });
  return Utilities.zip(parts, fileName).setContentType('application/vnd.openxmlformats-officedocument.wordprocessingml.document');
}
