#!/usr/bin/env node
/**
 * Generador de trabajos académicos con normas APA 7 y la identidad visual de la UNAD.
 *
 * Uso:
 *   node generar_apa.js <trabajo.json> [salida.docx]
 *
 * El JSON describe la portada y una lista de bloques (títulos, párrafos, listas,
 * tablas, figuras, citas en bloque y referencias). Ver ../ejemplos/ejemplo.json
 * y ../SKILL.md para el formato completo.
 */
const fs = require('fs');
const path = require('path');

let docx;
try { docx = require('docx'); }
catch (e) {
  try { docx = require(path.join(__dirname, 'node_modules', 'docx')); }
  catch (e2) {
    console.error('Falta la librería "docx". Instálala con:  npm install --prefix "' + __dirname + '" docx');
    process.exit(2);
  }
}
const {
  Document, Packer, Paragraph, TextRun, ImageRun, Header, Footer, AlignmentType, Table, TableRow, TableCell,
  WidthType, BorderStyle, ShadingType, PageNumber, LevelFormat, HeadingLevel, VerticalAlign, ExternalHyperlink,
  HorizontalPositionRelativeFrom, VerticalPositionRelativeFrom, TableOfContents, PageBreak, TabStopType,
} = docx;

const ASSETS = path.join(__dirname, '..', 'assets');
const asset = (f) => fs.readFileSync(path.join(ASSETS, f));

// ------------------------------------------------------------------ entrada
const inFile = process.argv[2];
if (!inFile) { console.error('Uso: node generar_apa.js <trabajo.json> [salida.docx]'); process.exit(1); }
const rawIn = fs.readFileSync(inFile, 'utf8');
const spec = /\.(md|markdown|txt)$/i.test(inFile) ? desdeMarkdown(rawIn) : JSON.parse(rawIn);

// ------------------------------------------------------------------ Markdown -> spec
// Front matter entre líneas '---' con pares clave: valor (portada y config).
// # / ## / ### ... = niveles APA 1-5; '- ' viñetas; '1. ' numeradas; '> ' cita en bloque.
// Tablas: línea 'Tabla: Título' + tabla con barras | + opcional 'Nota: ...'.
// Figuras: '![Título](ruta.png)' + opcional 'Nota: ...'.
// '# Referencias': cada párrafo siguiente es una referencia. '# Anexo A: Título' crea un anexo.
function desdeMarkdown(md) {
  const CFG_KEYS = ['fuente', 'tamano', 'bandas_unad', 'color_tablas', 'indice', 'titulo_indice'];
  const out = { portada: {}, config: {}, bloques: [] };
  let lines = md.replace(/\r/g, '').split('\n');
  if (lines[0].trim() === '---') {
    const end = lines.indexOf('---', 1);
    for (const l of lines.slice(1, end)) {
      const m = l.match(/^\s*([\w_]+)\s*:\s*(.*)$/); if (!m) continue;
      let v = m[2].trim().replace(/^["']|["']$/g, '');
      if (v === 'true' || v === 'si' || v === 'sí') v = true; else if (v === 'false' || v === 'no') v = false;
      else if (/^\d+(\.\d+)?$/.test(v) && m[1] === 'tamano') v = Number(v);
      if (m[1] === 'autores' || m[1] === 'autor') v = String(v).split(';').map(x => x.trim()).filter(Boolean);
      if (m[1] === 'salida') out.salida = v;
      else if (CFG_KEYS.includes(m[1])) out.config[m[1]] = v;
      else out.portada[m[1] === 'autor' ? 'autores' : m[1]] = v;
    }
    lines = lines.slice(end + 1);
  }
  if (!out.portada.titulo) delete out.portada;
  const B = out.bloques;
  let refs = null, buf = [], pendTabla = null, i = 0;
  const flush = () => { if (buf.length) { const t = buf.join(' ').trim(); if (t) (refs ? refs.referencias.push(t) : B.push({ p: t })); buf = []; } };
  const lastWithNota = () => { const l = B[B.length - 1]; return (l && (l.tabla || l.figura)) ? l : null; };
  while (i < lines.length) {
    const l = lines[i]; const t = l.trim();
    if (!t) { flush(); i++; continue; }
    let m;
    if ((m = t.match(/^(#{1,5})\s+(.*)$/))) {
      flush(); const lvl = m[1].length, txt = m[2].trim();
      if (lvl === 1 && /^(referencias|referencias bibliogr[aá]ficas|bibliograf[ií]a)$/i.test(txt)) { refs = { referencias: [], titulo: 'Referencias' }; B.push(refs); }
      else if (lvl === 1 && (m = txt.match(/^(Anexo\s+[A-Z0-9]+)\s*[:.\-–]?\s*(.*)$/i))) { refs = null; B.push({ anexo: m[1], titulo: m[2] || undefined }); }
      else { refs = null; B.push({ ['h' + lvl]: txt }); }
      i++; continue;
    }
    if (/^nueva[_ ]p[aá]gina$|^\\newpage$|^<!--\s*salto\s*-->$/i.test(t)) { flush(); B.push({ salto_pagina: true }); i++; continue; }
    if ((m = t.match(/^Tabla\s*\d*\s*[:.]\s*(.+)$/i)) && (lines[i + 1] || '').trim().startsWith('|') || (m && !(lines[i + 1] || '').trim() && (lines[i + 2] || '').trim().startsWith('|'))) {
      flush(); pendTabla = m[1].trim(); i++; continue;
    }
    if (t.startsWith('|')) {
      flush(); const rows = [];
      while (i < lines.length && lines[i].trim().startsWith('|')) {
        const r = lines[i].trim().replace(/^\|/, '').replace(/\|$/, '').split('|').map(c => c.trim().replace(/<br\s*\/?>/gi, '\n'));
        if (!r.every(c => /^:?-{2,}:?$/.test(c))) rows.push(r);
        i++;
      }
      B.push({ tabla: { titulo: pendTabla || 'Tabla sin título', columnas: rows[0], filas: rows.slice(1) } }); pendTabla = null; continue;
    }
    if ((m = t.match(/^!\[([^\]]*)\]\(([^)]+)\)(\{[^}]*\})?$/))) {
      flush(); const f = { titulo: m[1], imagen: m[2] };
      const a = (m[3] || '').match(/ancho\s*=\s*([\d.]+)/); if (a) f.ancho_pulgadas = Number(a[1]);
      B.push({ figura: f }); i++; continue;
    }
    if ((m = t.match(/^\*?Nota\.?\*?[:.]?\s+(.*)$/i)) && lastWithNota() && !buf.length) {
      const o = lastWithNota(); (o.tabla || o.figura).nota = m[1]; i++; continue;
    }
    if (!refs && (m = t.match(/^[-*+]\s+(.*)$/))) {
      flush(); const it = [];
      while (i < lines.length && (m = lines[i].trim().match(/^[-*+]\s+(.*)$/))) { it.push(m[1]); i++; }
      B.push({ lista: it }); continue;
    }
    if (!refs && /^\d+[.)]\s+/.test(t)) {
      flush(); const it = [];
      while (i < lines.length && (m = lines[i].trim().match(/^\d+[.)]\s+(.*)$/))) { it.push(m[1]); i++; }
      B.push({ numerada: it }); continue;
    }
    if (t.startsWith('>')) {
      flush(); const q = [];
      while (i < lines.length && lines[i].trim().startsWith('>')) { q.push(lines[i].trim().replace(/^>\s?/, '')); i++; }
      B.push({ cita_bloque: q.join(' ') }); continue;
    }
    buf.push(t); i++;
  }
  flush();
  return out;
}
const baseDir = path.dirname(path.resolve(inFile));
const outFile = process.argv[3] || spec.salida || inFile.replace(/\.(json|md|markdown|txt)$/i, '') + '.docx';

const cfg = Object.assign({
  fuente: 'Times New Roman',
  tamano: null,            // pt; por defecto 12 (TNR/Georgia) u 11 (Calibri/Arial)
  bandas_unad: true,       // franjas institucionales en encabezado y pie
  color_tablas: true,      // encabezado de tabla sombreado y filas alternas
  indice: false,           // tabla de contenido tras la portada
  sangria_listas: true,
}, spec.config || {});
const FONT = cfg.fuente;
const SIZE = (cfg.tamano || (/calibri|arial|lucida/i.test(FONT) ? 11 : 12)) * 2;
const DOUBLE = 480;
const AZUL = '1F5F9F';

// ------------------------------------------------------------------ texto enriquecido
// **negrita**, *cursiva*, ***negrita cursiva***, URLs con enlace automático
function runs(text, base = {}) {
  const out = [];
  const re = /(\*\*\*[^*]+\*\*\*|\*\*[^*]+\*\*|\*[^*]+\*|https?:\/\/[^\s<>()]+[^\s<>().,;:])/g;
  let last = 0, m;
  text = String(text);
  while ((m = re.exec(text))) {
    if (m.index > last) out.push(new TextRun({ text: text.slice(last, m.index), ...base }));
    const t = m[0];
    if (t.startsWith('***')) out.push(new TextRun({ text: t.slice(3, -3), bold: true, italics: true, ...base }));
    else if (t.startsWith('**')) out.push(new TextRun({ text: t.slice(2, -2), bold: true, ...base }));
    else if (t.startsWith('*')) out.push(new TextRun({ text: t.slice(1, -1), italics: true, ...base }));
    else out.push(new ExternalHyperlink({ link: t, children: [new TextRun({ text: t, style: 'Hyperlink', ...base })] }));
    last = m.index + t.length;
  }
  if (last < text.length) out.push(new TextRun({ text: text.slice(last), ...base }));
  return out;
}

// ------------------------------------------------------------------ bloques básicos
const para = (t, o = {}) => new Paragraph({
  children: runs(t), indent: o.sinSangria ? undefined : { firstLine: 720 },
  alignment: o.alinear === 'centro' ? AlignmentType.CENTER : (o.alinear === 'justificado' ? AlignmentType.JUSTIFIED : AlignmentType.LEFT),
  spacing: { line: DOUBLE, lineRule: 'auto', before: 0, after: 0 },
});
const centered = (t, o = {}) => new Paragraph({ alignment: AlignmentType.CENTER, spacing: { line: DOUBLE, lineRule: 'auto' }, children: runs(t, o) });
const blank = () => new Paragraph({ spacing: { line: DOUBLE, lineRule: 'auto' }, children: [] });

const HEADINGS = [HeadingLevel.HEADING_1, HeadingLevel.HEADING_2, HeadingLevel.HEADING_3, HeadingLevel.HEADING_4, HeadingLevel.HEADING_5];
function heading(level, t, nuevaPagina) {
  // Niveles 4 y 5 APA van en línea con el párrafo; aquí se generan como título + párrafo
  // con sangría para mantener compatibilidad con la tabla de contenido.
  const text = String(t);
  const endsWithPunct = /[.:?!]$/.test(text);
  const shown = (level >= 4 && !endsWithPunct) ? text + '.' : text;
  return new Paragraph({ heading: HEADINGS[level - 1], pageBreakBefore: !!nuevaPagina, children: runs(shown) });
}

// ------------------------------------------------------------------ tablas APA
const LINE = { style: BorderStyle.SINGLE, size: 8, color: '000000' };
const THIN = { style: BorderStyle.SINGLE, size: 4, color: 'BFBFBF' };
const NONE = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const HEAD_FILL = 'DCE6F2';
const ALT_FILL = 'F5F8FC';
const SEMAFORO = {
  'alta': 'F8D7D3', 'muy alta': 'F4C2BC', 'critica': 'F4C2BC', 'crítica': 'F4C2BC',
  'media-alta': 'FCE8C8', 'media': 'FFF4CC', 'media-baja': 'E7F2D9', 'baja': 'DDEFD9',
};
const W_TEXT = 9360; // ancho útil: 6.5 in en carta con márgenes de 1 in

function tcell(text, width, o) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    verticalAlign: o.header ? VerticalAlign.CENTER : VerticalAlign.TOP,
    shading: o.fill ? { type: ShadingType.CLEAR, color: 'auto', fill: o.fill } : undefined,
    margins: { top: 70, bottom: 70, left: 100, right: 100 },
    borders: { top: o.header ? LINE : NONE, bottom: o.header || o.last ? LINE : (cfg.color_tablas ? THIN : NONE), left: NONE, right: NONE },
    children: String(text).split('\n').map(line => new Paragraph({
      alignment: o.header || o.center ? AlignmentType.CENTER : AlignmentType.LEFT,
      spacing: { line: 240, lineRule: 'auto', before: 0, after: 0 },
      children: runs(line, { size: Math.max(SIZE - 4, 18), bold: o.header || undefined }),
    })),
  });
}

function tabla(b, n) {
  const cols = b.columnas.length;
  let widths;
  if (b.anchos && b.anchos.length === cols) {
    const s = b.anchos.reduce((a, c) => a + c, 0);
    widths = b.anchos.map(w => Math.round(W_TEXT * w / s));
  } else widths = Array(cols).fill(Math.floor(W_TEXT / cols));
  widths[widths.length - 1] += W_TEXT - widths.reduce((a, c) => a + c, 0);
  const centrar = (b.centrar || []).map(c => typeof c === 'number' ? c : b.columnas.indexOf(c));
  const semCol = b.semaforo === undefined ? -1 : (typeof b.semaforo === 'number' ? b.semaforo : b.columnas.indexOf(b.semaforo));

  const rows = [
    new TableRow({ tableHeader: true, cantSplit: true, children: b.columnas.map((h, i) => tcell(h, widths[i], { header: true, fill: cfg.color_tablas ? HEAD_FILL : undefined })) }),
    ...b.filas.map((r, ri) => new TableRow({
      cantSplit: true,
      children: r.map((c, i) => {
        const sem = (cfg.color_tablas && i === semCol) ? SEMAFORO[String(c).trim().toLowerCase()] : undefined;
        return tcell(c, widths[i], {
          last: ri === b.filas.length - 1,
          fill: sem || (cfg.color_tablas && ri % 2 === 1 ? ALT_FILL : undefined),
          center: centrar.includes(i) || !!sem,
        });
      }),
    })),
  ];
  const out = [
    new Paragraph({ keepNext: true, spacing: { line: DOUBLE, lineRule: 'auto', before: 240 }, children: [new TextRun({ text: `Tabla ${n}`, bold: true })] }),
    new Paragraph({ keepNext: true, spacing: { line: DOUBLE, lineRule: 'auto' }, children: runs(b.titulo, { italics: true }) }),
    new Table({ width: { size: W_TEXT, type: WidthType.DXA }, columnWidths: widths,
      borders: { top: NONE, bottom: NONE, left: NONE, right: NONE, insideHorizontal: NONE, insideVertical: NONE }, rows }),
  ];
  out.push(nota(b.nota, !b.nota));
  return out;
}

function nota(texto, vacia) {
  if (vacia) return new Paragraph({ spacing: { line: 240, after: 240 }, children: [] });
  return new Paragraph({ spacing: { line: DOUBLE, lineRule: 'auto', before: 120, after: 240 },
    children: [new TextRun({ text: 'Nota. ', italics: true }), ...runs(String(texto).replace(/^Nota\.\s*/i, ''))] });
}

// ------------------------------------------------------------------ figuras APA
function figura(b, n) {
  const p = path.isAbsolute(b.imagen) ? b.imagen : path.join(baseDir, b.imagen);
  const data = fs.readFileSync(p);
  const ext = path.extname(p).slice(1).toLowerCase().replace('jpeg', 'jpg');
  let wpx = 0, hpx = 0;
  if (ext === 'png') { wpx = data.readUInt32BE(16); hpx = data.readUInt32BE(20); }
  else if (ext === 'jpg') {
    let i = 2;
    while (i < data.length) {
      if (data[i] !== 0xFF) { i++; continue; }
      const mk = data[i + 1];
      if (mk >= 0xC0 && mk <= 0xC3) { hpx = data.readUInt16BE(i + 5); wpx = data.readUInt16BE(i + 7); break; }
      i += 2 + data.readUInt16BE(i + 2);
    }
  }
  const maxW = (b.ancho_pulgadas || 6) * 96;
  const scale = wpx ? Math.min(1, maxW / wpx) : 1;
  const W = wpx ? Math.round(wpx * scale) : maxW, H = hpx ? Math.round(hpx * scale) : Math.round(maxW * 0.6);
  return [
    new Paragraph({ keepNext: true, spacing: { line: DOUBLE, lineRule: 'auto', before: 240 }, children: [new TextRun({ text: `Figura ${n}`, bold: true })] }),
    new Paragraph({ keepNext: true, spacing: { line: DOUBLE, lineRule: 'auto' }, children: runs(b.titulo, { italics: true }) }),
    new Paragraph({ keepNext: !!b.nota, alignment: AlignmentType.CENTER, spacing: { line: 240, lineRule: 'auto' },
      children: [new ImageRun({ type: ext, data, transformation: { width: W, height: H } })] }),
    nota(b.nota, !b.nota),
  ];
}

// ------------------------------------------------------------------ referencias
function referencias(lista, titulo, ordenar = true) {
  const norm = s => String(s).replace(/[*_]/g, '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase();
  const items = ordenar ? [...lista].sort((a, b) => norm(a).localeCompare(norm(b), 'es')) : lista;
  return [
    heading(1, titulo || 'Referencias', true),
    ...items.map(r => new Paragraph({ spacing: { line: DOUBLE, lineRule: 'auto' }, indent: { left: 720, hanging: 720 }, children: runs(r) })),
  ];
}

// ------------------------------------------------------------------ portada
function portada(p) {
  // Orden APA 7 (trabajo de estudiante): título, autor(es), afiliación, curso, docente, fecha.
  const out = [];
  const L = (t, o) => { if (t) out.push(centered(t, o)); };
  for (let i = 0; i < (p.lineas_arriba ?? 3); i++) out.push(blank());
  out.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { line: DOUBLE, lineRule: 'auto' }, children: runs(p.titulo, { bold: true }) }));
  if (p.subtitulo) out.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { line: DOUBLE, lineRule: 'auto' }, children: runs(p.subtitulo, { bold: true }) }));
  out.push(blank());
  const autores = Array.isArray(p.autores) ? p.autores : (p.autor ? [p.autor] : []);
  autores.forEach(a => L(typeof a === 'string' ? a : (a.nombre + (a.codigo ? ` (código ${a.codigo})` : ''))));
  L([p.escuela, p.universidad || 'Universidad Nacional Abierta y a Distancia (UNAD)'].filter(Boolean).join(', '));
  L(p.programa);
  L([p.curso, p.curso_codigo ? `(${p.curso_codigo})` : null].filter(Boolean).join(' '));
  if (p.grupo) L('Grupo ' + String(p.grupo).replace(/^grupo\s*/i, ''));
  if (p.tutor) L((p.etiqueta_tutor || 'Tutor') + ': ' + p.tutor);
  L([p.ciudad, p.fecha].filter(Boolean).join(', '));
  return out;
}

// ------------------------------------------------------------------ encabezado / pie
const EMU = 9525; // EMU por pixel (96 dpi)
function floatImg(file, type, xEmu, yEmu, wEmu, hEmu, z) {
  return new ImageRun({
    type, data: asset(file),
    transformation: { width: Math.round(wEmu / EMU), height: Math.round(hEmu / EMU) },
    floating: {
      horizontalPosition: { relative: HorizontalPositionRelativeFrom.PAGE, offset: xEmu },
      verticalPosition: { relative: VerticalPositionRelativeFrom.PAGE, offset: yEmu },
      behindDocument: true, allowOverlap: true, zIndex: z,
      wrap: { type: 0 },
    },
  });
}
function encabezado() {
  const kids = [];
  if (cfg.bandas_unad) {
    // Geometría tomada de la plantilla institucional (escalada a tamaño carta).
    kids.push(floatImg('banda_superior.jpg', 'jpg', 96630, 0, 5711910, 670863, 1));
    kids.push(floatImg('curva_naranja.jpg', 'jpg', 6753369, 0, 1019031, 703064, 2));
    kids.push(floatImg('logo_unad.jpg', 'jpg', 5851488, 59045, 805251, 579616, 3));
  }
  kids.push(new TextRun({ children: [PageNumber.CURRENT] }));
  return new Header({ children: [new Paragraph({ alignment: AlignmentType.RIGHT, spacing: { line: 240, before: 0, after: 0 }, children: kids })] });
}
function pie() {
  if (!cfg.bandas_unad) return undefined;
  return new Footer({ children: [new Paragraph({ spacing: { line: 240 }, children: [
    floatImg('banda_inferior.png', 'png', 99314, 9580000, 7577410, 265657, 1)] })] });
}

// ------------------------------------------------------------------ cuerpo
let nTabla = 0, nFig = 0, nLista = 0;
const body = [];
if (spec.portada) body.push(...portada(spec.portada));

if (cfg.indice) {
  body.push(new Paragraph({ pageBreakBefore: true, alignment: AlignmentType.CENTER, spacing: { line: DOUBLE, lineRule: 'auto' },
    children: [new TextRun({ text: cfg.titulo_indice || 'Tabla de contenido', bold: true })] }));
  body.push(new TableOfContents('Tabla de contenido', { hyperlink: true, headingStyleRange: '1-3' }));
}

let primero = true;
for (const raw of spec.bloques || []) {
  const b = typeof raw === 'string' ? { p: raw } : raw;
  const nueva = b.nueva_pagina || (primero && !!spec.portada);
  if (b.h1 !== undefined) { body.push(heading(1, b.h1, nueva)); primero = false; continue; }
  if (b.h2 !== undefined) { body.push(heading(2, b.h2, nueva)); primero = false; continue; }
  if (b.h3 !== undefined) { body.push(heading(3, b.h3, nueva)); primero = false; continue; }
  if (b.h4 !== undefined) { body.push(heading(4, b.h4, nueva)); primero = false; continue; }
  if (b.h5 !== undefined) { body.push(heading(5, b.h5, nueva)); primero = false; continue; }
  if (b.titulo_trabajo !== undefined) {
    body.push(new Paragraph({ alignment: AlignmentType.CENTER, pageBreakBefore: nueva, spacing: { line: DOUBLE, lineRule: 'auto' }, children: runs(b.titulo_trabajo, { bold: true }) }));
    primero = false; continue;
  }
  if (nueva && primero) { body.push(new Paragraph({ children: [new PageBreak()] })); }
  primero = false;
  if (b.p !== undefined) body.push(para(b.p, b));
  else if (b.lista || b.numerada) {
    const numerada = !!b.numerada; const inst = ++nLista;
    (b.lista || b.numerada).forEach(it => body.push(new Paragraph({
      numbering: { reference: numerada ? 'num' : 'vin', level: 0, instance: inst },
      spacing: { line: DOUBLE, lineRule: 'auto' }, children: runs(it) })));
  }
  else if (b.cita_bloque) body.push(new Paragraph({ indent: { left: 720 }, spacing: { line: DOUBLE, lineRule: 'auto' }, children: runs(b.cita_bloque) }));
  else if (b.tabla) body.push(...tabla(b.tabla, ++nTabla));
  else if (b.figura) body.push(...figura(b.figura, ++nFig));
  else if (b.salto_pagina) body.push(new Paragraph({ children: [new PageBreak()] }));
  else if (b.referencias) body.push(...referencias(b.referencias, b.titulo, b.ordenar !== false));
  else if (b.anexo) {
    body.push(new Paragraph({ heading: HeadingLevel.HEADING_1, pageBreakBefore: true, children: runs(b.anexo) }));
    if (b.titulo) body.push(new Paragraph({ alignment: AlignmentType.CENTER, spacing: { line: DOUBLE, lineRule: 'auto' }, children: runs(b.titulo, { bold: true }) }));
  }
  else console.warn('Bloque no reconocido, se omite:', JSON.stringify(b).slice(0, 80));
}

// ------------------------------------------------------------------ estilos
const hStyle = (id, name, lvl, o) => ({
  id, name, basedOn: 'Normal', next: 'Normal', quickFormat: true,
  run: { font: FONT, size: SIZE, bold: true, italics: !!o.italics, color: '000000' },
  paragraph: { alignment: o.center ? AlignmentType.CENTER : AlignmentType.LEFT, indent: o.indent ? { firstLine: 720 } : undefined,
    spacing: { line: DOUBLE, lineRule: 'auto', before: o.before ?? 0, after: 0 }, keepNext: true, keepLines: true, outlineLevel: lvl },
});

const doc = new Document({
  creator: (spec.portada && (Array.isArray(spec.portada.autores) ? spec.portada.autores.map(a => a.nombre || a).join('; ') : spec.portada.autor)) || 'UNAD',
  title: spec.portada ? String(spec.portada.titulo).replace(/[*]/g, '') : 'Trabajo APA',
  features: { updateFields: !!cfg.indice },
  styles: {
    default: { document: { run: { font: FONT, size: SIZE }, paragraph: { spacing: { line: DOUBLE, lineRule: 'auto' } } } },
    paragraphStyles: [
      hStyle('Heading1', 'Heading 1', 0, { center: true, before: 240 }),
      hStyle('Heading2', 'Heading 2', 1, { before: 120 }),
      hStyle('Heading3', 'Heading 3', 2, { italics: true, before: 120 }),
      hStyle('Heading4', 'Heading 4', 3, { indent: true }),
      hStyle('Heading5', 'Heading 5', 4, { indent: true, italics: true }),
    ],
    characterStyles: [{ id: 'Hyperlink', name: 'Hyperlink', basedOn: 'DefaultParagraphFont', run: { color: AZUL, underline: { type: 'single' } } }],
  },
  numbering: { config: [
    { reference: 'num', levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1080, hanging: 360 } } } }] },
    { reference: 'vin', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 1080, hanging: 360 } } } }] },
  ] },
  sections: [{
    properties: { page: {
      size: { width: 12240, height: 15840 },
      margin: { top: cfg.bandas_unad ? 1800 : 1440, bottom: 1440, left: 1440, right: 1440, header: cfg.bandas_unad ? 1100 : 720, footer: 720 },
    } },
    headers: { default: encabezado() },
    footers: pie() ? { default: pie() } : undefined,
    children: body,
  }],
});

Packer.toBuffer(doc).then(buf => {
  fs.writeFileSync(outFile, buf);
  console.log('Documento generado: ' + path.resolve(outFile) + `  (${nTabla} tablas, ${nFig} figuras)`);
});
