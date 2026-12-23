/* Minimal Word (.docx) form renderer: paragraphs, runs (bold/underline/size/colour), inline pictures, RTL.
 * Used for the yearly odometer form: fill the "label: ____" lines, swap the template's year, render to an image. */
(function (root) {
  'use strict';
  const esc = s => String(s).replace(/[&<>"]/g, c => ({'&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;'}[c]));
  const toB64 = u8 => { let s = ''; for (let i = 0; i < u8.length; i += 0x8000) s += String.fromCharCode.apply(null, u8.subarray(i, i + 0x8000)); return btoa(s); };
  const kids = (el, name) => el ? [...el.children].filter(c => c.localName === name) : [];
  const kid = (el, name) => kids(el, name)[0] || null;
  const attr = (el, name) => el ? (el.getAttribute('w:' + name) ?? el.getAttribute(name)) : null;
  const onOff = el => !!el && !['0', 'false', 'off'].includes(String(attr(el, 'val') ?? 'true'));

  function parse(PizZip, buf) {
    const z = new PizZip(buf), dp = new DOMParser();
    const doc = dp.parseFromString(z.file('word/document.xml').asText(), 'application/xml');
    const rels = {};
    const relXml = z.file('word/_rels/document.xml.rels')?.asText() || '';
    for (const m of relXml.matchAll(/<Relationship\b[^>]*>/g)) {
      const id = /Id="([^"]+)"/.exec(m[0]), t = /Target="([^"]+)"/.exec(m[0]);
      if (id && t) rels[id[1]] = t[1];
    }
    // defaults from styles.xml
    let defSize = 22, defAfter = 160, defLine = 1.08;
    const st = z.file('word/styles.xml')?.asText() || '';
    const dd = /<w:docDefaults>([\s\S]*?)<\/w:docDefaults>/.exec(st);
    if (dd) {
      const sz = /<w:sz w:val="(\d+)"/.exec(dd[1]); if (sz) defSize = +sz[1];
      const sp = /<w:spacing ([^>]*)\/>/.exec(dd[1]);
      if (sp) { const a = /w:after="(\d+)"/.exec(sp[1]), l = /w:line="(\d+)"/.exec(sp[1]); if (a) defAfter = +a[1]; if (l) defLine = +l[1] / 240; }
    }
    const body = doc.getElementsByTagName('w:body')[0];
    const sect = kid(body, 'sectPr');
    const pgSz = kid(sect, 'pgSz'), pgMar = kid(sect, 'pgMar');
    const page = {
      w: +(attr(pgSz, 'w') || 11906) / 15, h: +(attr(pgSz, 'h') || 16838) / 15,
      mt: +(attr(pgMar, 'top') || 1440) / 15, mb: +(attr(pgMar, 'bottom') || 1440) / 15,
      ml: +(attr(pgMar, 'left') || 1440) / 15, mr: +(attr(pgMar, 'right') || 1440) / 15
    };
    const media = target => {
      const p = 'word/' + target.replace(/^\.?\//, ''), f = z.file(p);
      if (!f) return null;
      const ext = (p.split('.').pop() || 'png').toLowerCase();
      return `data:image/${ext === 'jpg' ? 'jpeg' : ext};base64,${toB64(f.asUint8Array())}`;
    };
    const paras = [];
    const walk = el => {
      for (const c of el.children) {
        if (c.localName === 'p') paras.push(para(c));
        else if (c.localName === 'tbl' || c.localName === 'tr' || c.localName === 'tc' || c.localName === 'sdt' || c.localName === 'sdtContent') walk(c);
      }
    };
    const para = p => {
      const pPr = kid(p, 'pPr'), jc = attr(kid(pPr, 'jc'), 'val'), ind = kid(pPr, 'ind'), sp = kid(pPr, 'spacing');
      const out = {
        jc: jc || 'start', runs: [],
        indL: +(attr(ind, 'left') || attr(ind, 'start') || 0) / 15, indR: +(attr(ind, 'right') || attr(ind, 'end') || 0) / 15,
        before: +(attr(sp, 'before') || 0) / 15, after: (attr(sp, 'after') != null ? +attr(sp, 'after') : defAfter) / 15,
        line: attr(sp, 'line') && (attr(sp, 'lineRule') || 'auto') === 'auto' ? +attr(sp, 'line') / 240 : defLine
      };
      const runEls = [];
      const collect = el => { for (const c of el.children) { if (c.localName === 'r') runEls.push(c); else if (['hyperlink', 'smartTag', 'ins', 'sdt', 'sdtContent', 'fldSimple'].includes(c.localName)) collect(c); } };
      collect(p);
      for (const r of runEls) {
        const rPr = kid(r, 'rPr');
        const fmt = {
          b: onOff(kid(rPr, 'b')) || onOff(kid(rPr, 'bCs')),
          u: !!kid(rPr, 'u') && attr(kid(rPr, 'u'), 'val') !== 'none',
          size: +(attr(kid(rPr, 'szCs'), 'val') || attr(kid(rPr, 'sz'), 'val') || defSize) / 2,
          color: attr(kid(rPr, 'color'), 'val')
        };
        for (const c of r.children) {
          if (c.localName === 't') out.runs.push({...fmt, text: c.textContent});
          else if (c.localName === 'tab') out.runs.push({...fmt, text: '\t'});
          else if (c.localName === 'br') out.runs.push({...fmt, br: true});
          else if (c.localName === 'drawing') {
            const ext = c.getElementsByTagName('wp:extent')[0], blip = c.getElementsByTagName('a:blip')[0];
            const id = blip && (blip.getAttribute('r:embed') || blip.getAttribute('embed'));
            const src = id && rels[id] && media(rels[id]);
            if (src) out.runs.push({img: src, w: +(ext?.getAttribute('cx') || 0) / 9525, h: +(ext?.getAttribute('cy') || 0) / 9525});
          }
        }
      }
      return out;
    };
    walk(body);
    return {page, paras};
  }

  const textOf = p => p.runs.map(r => r.text || '').join('');
  // which value a "label:" line asks for
  function fieldKey(label) {
    const l = label.replace(/["'״׳]/g, '');
    if (/חתימ/.test(l)) return 'signature';
    if (/מחזיק/.test(l)) return 'holder';
    if (/נהג/.test(l)) return 'driver';
    if (/סוג/.test(l)) return 'carType';
    if (/מספר|מס\./.test(l)) return 'plate';
    if (/קריאת|קמ|קילומט|אוץ/.test(l)) return 'km';
    if (/תאריך/.test(l)) return 'date';
    return null;
  }

  // regex replace across run boundaries (Word often splits "31.12." and "26" into separate runs), keeping each run's formatting
  function replaceInPara(p, re, fn) {
    const tr = p.runs.filter(r => r.text != null && !r.img);
    const full = tr.map(r => r.text).join('');
    const ms = [...full.matchAll(re)]; if (!ms.length) return;
    const offs = []; let o = 0; for (const r of tr) { offs.push(o); o += r.text.length; }
    const owner = k => { let i = 0; while (i + 1 < offs.length && offs[i + 1] <= k) i++; return i; };
    for (const m of ms.reverse()) {
      const st = m.index, en = st + m[0].length, a = owner(st), b = owner(en - 1), rep = fn(...m);
      const ta = tr[a].text, tb = tr[b].text;
      if (a === b) tr[a].text = ta.slice(0, st - offs[a]) + rep + ta.slice(en - offs[a]);
      else {
        tr[a].text = ta.slice(0, st - offs[a]) + rep;
        for (let k = a + 1; k < b; k++) tr[k].text = '';
        tr[b].text = tb.slice(en - offs[b]);
      }
    }
  }
  /** values: {holder, carType, plate, km, date, driver, signature:{src,w,h}}, year: number */
  function fill(model, values, year) {
    // the template is written for one year (e.g. 31.12.26 / 2026): move every date and year mention to `year`
    let tplYY = null;
    for (const p of model.paras) { const m = /31[./]12[./](\d{2,4})/.exec(textOf(p)); if (m) { tplYY = m[1].slice(-2); break; } }
    const yy = String(year).slice(-2);
    if (tplYY && tplYY !== yy) {
      const reDate = new RegExp(`(\\d{1,2}[./]\\d{1,2}[./])(20)?${tplYY}(?!\\d)`, 'g'), reYear = new RegExp(`20${tplYY}(?!\\d)`, 'g');
      for (const p of model.paras) {
        replaceInPara(p, reDate, (m, a, c) => a + (c ? '20' : '') + yy);
        replaceInPara(p, reYear, () => String(year));
      }
    }
    const filled = {};
    for (const p of model.paras) {
      const t = textOf(p), m = /^(\s*[^:]{2,40}:)([\s_]*|\s*\d{1,2}[./]\d{1,2}[./]\d{2,4}\s*)$/.exec(t);
      if (!m) continue;
      const key = fieldKey(m[1]); if (!key) continue;
      const base = p.runs.find(r => r.text && r.text.trim()) || {size: 11};
      const label = {...base, text: m[1].trimEnd() + ' ', u: false};
      const v = values[key];
      if (key === 'signature') p.runs = v ? [label, {img: v.src, w: v.w, h: v.h, sig: true}] : [label, {...base, b: false, u: false, text: '________________________'}];
      else p.runs = [label, {...base, b: false, u: true, text: v != null && v !== '' ? String(v) : '________________'}];
      filled[key] = true;
    }
    return filled;
  }

  function toHtml(model) {
    const {page} = model;
    const align = jc => ({right: 'left', left: 'right', center: 'center', both: 'justify', distribute: 'justify', end: 'left', start: 'right'}[jc] || 'right');
    let html = `<div xmlns="http://www.w3.org/1999/xhtml" style="width:${page.w}px;height:${page.h}px;box-sizing:border-box;padding:${page.mt}px ${page.mr}px ${page.mb}px ${page.ml}px;background:#fff;font-family:Arial,'Segoe UI',sans-serif;color:#000;direction:rtl;overflow:hidden">`;
    for (const p of model.paras) {
      const firstSize = (p.runs.find(r => r.size) || {size: 11}).size;
      html += `<p dir="rtl" style="margin:${p.before}px 0 ${p.after}px 0;padding-left:${p.indL}px;padding-right:${p.indR}px;text-align:${align(p.jc)};line-height:${p.line};font-size:${(firstSize * 4 / 3).toFixed(1)}px;white-space:pre-wrap;min-height:${(firstSize * 4 / 3 * p.line).toFixed(1)}px">`;
      for (const r of p.runs) {
        if (r.br) { html += '<br/>'; continue; }
        if (r.img) { html += `<img src="${r.img}" style="width:${r.w}px;height:${r.h}px;vertical-align:${r.sig ? 'middle' : 'baseline'}"/>`; continue; }
        const css = [`font-size:${(r.size * 4 / 3).toFixed(1)}px`];
        if (r.b) css.push('font-weight:bold'); if (r.u) css.push('text-decoration:underline'); if (r.color && r.color !== 'auto') css.push('color:#' + r.color);
        html += `<span style="${css.join(';')}">${esc(r.text.replace(/\t/g, '    ')).replace(/\u00a0/g, '&#160;')}</span>`;
      }
      html += '</p>';
    }
    return html + '</div>';
  }
  function toSvg(model) {
    const {w, h} = model.page;
    return {width: w, height: h, svg: `<svg xmlns="http://www.w3.org/2000/svg" width="${w}" height="${h}" viewBox="0 0 ${w} ${h}"><rect width="100%" height="100%" fill="#fff"/><foreignObject x="0" y="0" width="${w}" height="${h}">${toHtml(model)}</foreignObject></svg>`};
  }
  const fieldsOf = model => model.paras.map(p => { const m = /^(\s*[^:]{2,40}):[\s_]*/.exec(textOf(p)); return m ? fieldKey(m[1]) : null; }).filter(Boolean);
  root.DocxForm = {parse, fill, toSvg, fieldsOf};
})(window);
