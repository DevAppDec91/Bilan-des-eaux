/* Génération d'un document Word (.docx) : titres, paragraphes, légendes, tableaux (en-têtes grisés comme le rapport,
   cellules fusionnées verticalement), images PNG (graphiques). Texte : « ^7 » après « 10 » → exposant. */
'use strict';
const zip = require('./zip');

const x = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
/* runs d'un texte : exposants « ^n » et indices ⁰-⁹ conservés ; gras facultatif */
function runs(texte, { gras = false, taille } = {}) {
  const rpr = (sup) => `<w:rPr>${gras ? '<w:b/>' : ''}${sup ? '<w:vertAlign w:val="superscript"/>' : ''}${taille ? `<w:sz w:val="${taille}"/><w:szCs w:val="${taille}"/>` : ''}</w:rPr>`;
  const out = [];
  const re = /\^(-?\d+)/g; let last = 0, m; const s = String(texte ?? '');
  while ((m = re.exec(s))) {
    if (m.index > last) out.push(`<w:r>${rpr(false)}<w:t xml:space="preserve">${x(s.slice(last, m.index))}</w:t></w:r>`);
    out.push(`<w:r>${rpr(true)}<w:t>${x(m[1])}</w:t></w:r>`);
    last = m.index + m[0].length;
  }
  if (last < s.length || !out.length) out.push(`<w:r>${rpr(false)}<w:t xml:space="preserve">${x(s.slice(last))}</w:t></w:r>`);
  return out.join('');
}
const ST = { Titre: 'Titre', Titre1: 'Titre1', Titre2: 'Titre2', Legende: 'Legende', LegendeFig: 'LegendeFig' };   // styles du document (remplacés par ceux du modèle)
const para = (texte, { style, gras, centre, taille, apres } = {}) =>
  `<w:p><w:pPr>${style ? `<w:pStyle w:val="${style}"/>` : ''}${apres !== undefined ? `<w:spacing w:after="${apres}"/>` : ''}${centre ? '<w:jc w:val="center"/>' : ''}</w:pPr>${runs(texte, { gras, taille })}</w:p>`;

function tableau(t, largeur = 9600) {
  const ent = t.entetes || [], lig = t.lignes || [];
  const nc = Math.max(...ent.concat(lig).map(r => r.length));
  const premiere = Math.round(largeur * (nc > 6 ? 0.22 : 0.32)), autres = Math.round((largeur - premiere) / Math.max(1, nc - 1));
  const larg = [premiere, ...Array(nc - 1).fill(autres)];
  // fusion verticale de la 1re colonne : cellule vide sous un libellé (blocs déclarés dans t.fusion = [[début, fin], …])
  const fus = new Map();
  for (const [a, b] of t.fusion || []) for (let i = a; i <= b; i++) fus.set(i, i === a ? 'restart' : 'continue');
  const span = new Map((t.spans || []).map(([i, j, n]) => [i + '|' + j, n]));
  const cell = (txt, j, { tete, vm, n = 1 } = {}) => `<w:tc><w:tcPr><w:tcW w:w="${larg.slice(j, j + n).reduce((a, b) => a + b, 0)}" w:type="dxa"/>${n > 1 ? `<w:gridSpan w:val="${n}"/>` : ''}${vm ? `<w:vMerge${vm === 'restart' ? ' w:val="restart"' : ''}/>` : ''}${tete ? '<w:shd w:val="clear" w:color="auto" w:fill="C6D9F1"/>' : ''}<w:vAlign w:val="center"/></w:tcPr>${para(vm === 'continue' ? '' : txt, { gras: tete, centre: j > 0 || tete, taille: 18, apres: 0 })}</w:tc>`;
  const rows = [];
  for (const r of ent) rows.push(`<w:tr><w:trPr><w:tblHeader/></w:trPr>${r.map((c, j) => cell(c, j, { tete: true })).join('')}</w:tr>`);
  lig.forEach((r, i) => {
    const cs = []; let j = 0;
    for (; j < r.length; j++) { const n = span.get(i + '|' + j) || 1; cs.push(cell(r[j], j, { vm: j === 0 ? fus.get(i) : null, n })); j += n - 1; }
    for (; j < nc; j++) cs.push(cell('', j));
    rows.push(`<w:tr>${cs.join('')}</w:tr>`);
  });
  const b = v => `<w:${v} w:val="single" w:sz="4" w:space="0" w:color="808080"/>`;
  return `<w:tbl><w:tblPr><w:tblW w:w="${largeur}" w:type="dxa"/><w:jc w:val="center"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(b).join('')}</w:tblBorders><w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="60" w:type="dxa"/><w:right w:w="60" w:type="dxa"/></w:tblCellMar></w:tblPr><w:tblGrid>${larg.map(w => `<w:gridCol w:w="${w}"/>`).join('')}</w:tblGrid>${rows.join('')}</w:tbl>`;
}
function image(rid, n, wpx, hpx, maxW = 6000000) {
  const emu = 9525, cx = Math.min(maxW, Math.round(wpx * emu)), cy = Math.round(cx * hpx / wpx);
  return `<w:p><w:pPr><w:keepNext/><w:jc w:val="center"/></w:pPr><w:r><w:drawing><wp:inline xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" distT="0" distB="0" distL="0" distR="0"><wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${n}" name="Graphique ${n}"/><wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:pic xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"><pic:nvPicPr><pic:cNvPr id="${n}" name="graphique${n}.png"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="${rid}"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>`;
}

/* contenu = { titre, sousTitre, blocs: [{ t: 'h1'|'h2'|'p'|'legende'|'note'|'tableau'|'image'|'saut', texte, tableau, png (base64), w, h }] } */
/* corps du document : paragraphes, tableaux et images ; st = identifiants des styles, largeur = largeur du texte (twips) */
function corpsDe(contenu, st, largeur, prefixeImg) {
  const corps = [], medias = [];
  const P = (texte, o = {}) => para(texte, Object.assign({}, o, { style: o.style ? st[o.style] : undefined }));
  if (contenu.titre) corps.push(P(contenu.titre, { style: 'Titre' }));
  if (contenu.sousTitre) corps.push(P(contenu.sousTitre, { centre: true }));
  for (const b of contenu.blocs || []) {
    if (b.t === 'h1') corps.push(P(b.texte, { style: 'Titre1' }));
    else if (b.t === 'h2') corps.push(P(b.texte, { style: 'Titre2' }));
    else if (b.t === 'legende') corps.push(P(b.texte, { style: 'Legende' }));
    else if (b.t === 'legendeFig') corps.push(P(b.texte, { style: 'LegendeFig' }));
    else if (b.t === 'note') corps.push(P(b.texte, { taille: 16, apres: 40 }));
    else if (b.t === 'tableau') { corps.push(tableau(b.tableau, largeur)); corps.push(P('', { apres: 60 })); }
    else if (b.t === 'image' && b.png) { const n = medias.length + 1; medias.push(Buffer.from(String(b.png).replace(/^data:image\/png;base64,/, ''), 'base64')); corps.push(image(prefixeImg + n, n, b.w || 900, b.h || 450, largeur * 635)); }
    else if (b.t === 'saut') corps.push('<w:p><w:r><w:br w:type="page"/></w:r></w:p>');
    else corps.push(P(b.texte));
  }
  return { corps, medias };
}
/* opts.gabarit : modèle Word du rapport (Buffer) → même mise en page que le rapport (format, marges, en-têtes et pieds
   de page, polices, style des légendes) ; opts.balises : valeurs des balises des en-têtes / pieds de page */
function generer(contenu, opts = {}) {
  if (opts.gabarit) return avecGabarit(contenu, opts.gabarit, opts.balises || {});
  const { corps, medias } = corpsDe(contenu, ST, 9600, 'rIdImg');
  const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"';
  const document = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document ${NS}><w:body>${corps.join('')}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr></w:body></w:document>`;
  const styles = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial" w:eastAsia="Arial"/><w:sz w:val="20"/><w:szCs w:val="20"/><w:lang w:val="fr-FR"/></w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="259" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>
<w:style w:type="paragraph" w:styleId="Titre"><w:name w:val="Title"/><w:basedOn w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:spacing w:after="240"/></w:pPr><w:rPr><w:b/><w:sz w:val="32"/><w:szCs w:val="32"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Titre1"><w:name w:val="heading 1"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/></w:pPr><w:rPr><w:b/><w:caps/><w:color w:val="1F4E79"/><w:sz w:val="26"/><w:szCs w:val="26"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Titre2"><w:name w:val="heading 2"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="1"/></w:pPr><w:rPr><w:b/><w:color w:val="1F4E79"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="Legende"><w:name w:val="caption"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:keepNext/><w:jc w:val="center"/><w:spacing w:before="120" w:after="80"/></w:pPr><w:rPr><w:b/><w:i/><w:color w:val="1F4E79"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>
<w:style w:type="paragraph" w:styleId="LegendeFig"><w:name w:val="Légende graphique"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:pPr><w:jc w:val="center"/><w:spacing w:before="60" w:after="240"/></w:pPr><w:rPr><w:b/><w:i/><w:color w:val="1F4E79"/><w:sz w:val="18"/><w:szCs w:val="18"/></w:rPr></w:style>
</w:styles>`;
  const types = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Default Extension="png" ContentType="image/png"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/><Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/></Types>`;
  const rels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/></Relationships>`;
  const docRels = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdStyles" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>${medias.map((_, i) => `<Relationship Id="rIdImg${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/graphique${i + 1}.png"/>`).join('')}</Relationships>`;
  const now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
  const core = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance"><dc:title>${x(contenu.titre || 'Bilan des eaux')}</dc:title><dc:creator>Bilan des eaux</dc:creator><dcterms:created xsi:type="dcterms:W3CDTF">${now}</dcterms:created></cp:coreProperties>`;
  return zip.creer([
    { nom: '[Content_Types].xml', data: types }, { nom: '_rels/.rels', data: rels }, { nom: 'docProps/core.xml', data: core },
    { nom: 'word/document.xml', data: document }, { nom: 'word/styles.xml', data: styles }, { nom: 'word/_rels/document.xml.rels', data: docRels },
    ...medias.map((m, i) => ({ nom: `word/media/graphique${i + 1}.png`, data: m }))
  ]);
}

/* ---------- exports dans la mise en page du rapport (modèle Word) ---------- */
const attr = (xml, el, a) => { const m = new RegExp('<' + el + '\\b[^>]*\\b' + a + '="([^"]*)"').exec(xml); return m ? m[1] : null; };
function avecGabarit(contenu, gabarit, balises) {
  const modele = require('./modele');
  const f = zip.ouvrir(gabarit);
  const doc = f['word/document.xml'] && f['word/document.xml'].toString('utf8');
  if (!doc) throw new Error('modèle du rapport illisible');
  // dernière section du rapport (pages courantes) : format, marges, en-têtes et pieds de page
  const corpsXml = doc.slice(doc.indexOf('<w:body>') + 8, doc.lastIndexOf('</w:body>'));
  const sects = corpsXml.match(/<w:sectPr\b[\s\S]*?<\/w:sectPr>/g) || [];
  // en-tête et pied de page courants dès la 1re page de l'export (pas ceux de la page de garde)
  const sect = sects.length ? sects[sects.length - 1].replace(/<w:titlePg(?:\s+w:val="(?:1|true|on)")?\s*\/>/, '') : '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="567" w:footer="567" w:gutter="0"/></w:sectPr>';
  const largeur = Math.max(4000, (+attr(sect, 'w:pgSz', 'w:w') || 11906) - (+attr(sect, 'w:pgMar', 'w:left') || 1134) - (+attr(sect, 'w:pgMar', 'w:right') || 1134));
  // styles : légendes du rapport (« caption ») ; titres propres à l'export (sans la numérotation des titres du rapport)
  let styles = (f['word/styles.xml'] || Buffer.from('')).toString('utf8');
  const idDe = nom => { const m = new RegExp('<w:style\\b[^>]*w:styleId="([^"]+)"[^>]*>(?:(?!</w:style>)[\\s\\S])*?<w:name w:val="' + nom + '"').exec(styles); return m ? m[1] : null; };
  const normal = (/<w:style\b[^>]*w:type="paragraph"[^>]*w:default="1"[^>]*w:styleId="([^"]+)"/.exec(styles) || /<w:style\b[^>]*w:styleId="([^"]+)"[^>]*w:default="1"/.exec(styles) || ['', 'Normal'])[1];
  const legende = idDe('caption');
  const st = { Titre: 'BETitre', Titre1: 'BETitre1', Titre2: 'BETitre2', Legende: legende || 'BELegende', LegendeFig: legende || 'BELegendeFig' };
  const def = (id, nom, ppr, rpr) => styles.includes(`w:styleId="${id}"`) ? '' : `<w:style w:type="paragraph" w:customStyle="1" w:styleId="${id}"><w:name w:val="${nom}"/><w:basedOn w:val="${normal}"/><w:next w:val="${normal}"/><w:pPr>${ppr}</w:pPr><w:rPr>${rpr}</w:rPr></w:style>`;
  const ajout = def('BETitre', 'Bilan des eaux - titre', '<w:jc w:val="center"/><w:spacing w:after="240"/>', '<w:b/><w:sz w:val="32"/><w:szCs w:val="32"/>') +
    def('BETitre1', 'Bilan des eaux - titre 1', '<w:keepNext/><w:spacing w:before="360" w:after="120"/><w:outlineLvl w:val="0"/>', '<w:b/><w:caps/><w:sz w:val="24"/><w:szCs w:val="24"/>') +
    def('BETitre2', 'Bilan des eaux - titre 2', '<w:keepNext/><w:spacing w:before="240" w:after="80"/><w:outlineLvl w:val="1"/>', '<w:b/><w:sz w:val="22"/><w:szCs w:val="22"/>') +
    (legende ? '' : def('BELegende', 'Bilan des eaux - légende', '<w:keepNext/><w:jc w:val="center"/><w:spacing w:before="120" w:after="80"/>', '<w:b/><w:i/><w:sz w:val="18"/><w:szCs w:val="18"/>') +
      def('BELegendeFig', 'Bilan des eaux - légende graphique', '<w:jc w:val="center"/><w:spacing w:before="60" w:after="240"/>', '<w:b/><w:i/><w:sz w:val="18"/><w:szCs w:val="18"/>'));
  if (styles && ajout) styles = styles.replace('</w:styles>', ajout + '</w:styles>');
  const { corps, medias } = corpsDe(contenu, st, largeur, 'rIdBEImg');
  f['word/document.xml'] = Buffer.from(doc.slice(0, doc.indexOf('<w:body>') + 8) + corps.join('') + sect + '</w:body></w:document>', 'utf8');
  if (styles) f['word/styles.xml'] = Buffer.from(styles, 'utf8');
  // relations du document : seules celles des pages courantes sont gardées (pas les graphiques, images, commentaires du rapport)
  const GARDER = /\/(styles|stylesWithEffects|settings|webSettings|fontTable|theme|numbering|footnotes|endnotes|header|footer|customXml)$/;
  const relsXml = (f['word/_rels/document.xml.rels'] || Buffer.from('')).toString('utf8');
  const relsGardes = (relsXml.match(/<Relationship\b[^>]*\/>/g) || []).filter(r => GARDER.test(attr(r, 'Relationship', 'Type') || ''));
  medias.forEach((m, i) => { f[`word/media/export_graphique${i + 1}.png`] = m; relsGardes.push(`<Relationship Id="rIdBEImg${i + 1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/image" Target="media/export_graphique${i + 1}.png"/>`); });
  f['word/_rels/document.xml.rels'] = Buffer.from(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${relsGardes.join('')}</Relationships>`, 'utf8');
  // parties encore utilisées : parcours des relations depuis la racine du paquet
  const dossier = p => p.includes('/') ? p.slice(0, p.lastIndexOf('/') + 1) : '';
  const relsDe = p => `${dossier(p)}_rels/${p.slice(dossier(p).length)}.rels`;
  const resoudre = (base, cible) => { const parts = (cible.startsWith('/') ? cible.slice(1) : dossier(base) + cible).split('/'), out = []; for (const x of parts) { if (x === '..') out.pop(); else if (x !== '.') out.push(x); } return out.join('/'); };
  const utilises = new Set(['[Content_Types].xml', '_rels/.rels']), pile = [''];
  while (pile.length) {
    const p = pile.pop(), rf = p ? relsDe(p) : '_rels/.rels';
    if (!f[rf]) continue; utilises.add(rf);
    for (const r of f[rf].toString('utf8').match(/<Relationship\b[^>]*\/>/g) || []) {
      if (/TargetMode="External"/.test(r)) continue;
      const cible = resoudre(p, attr(r, 'Relationship', 'Target') || '');
      if (f[cible] && !utilises.has(cible)) { utilises.add(cible); pile.push(cible); }
    }
  }
  for (const k of Object.keys(f)) if (!utilises.has(k)) delete f[k];
  // types de contenu : parties supprimées retirées, PNG déclaré
  let types = f['[Content_Types].xml'].toString('utf8');
  types = types.replace(/<Override\b[^>]*PartName="\/([^"]+)"[^>]*\/>/g, (all, part) => f[part] ? all : '');
  if (!/Extension="png"/i.test(types)) types = types.replace('<Default ', '<Default Extension="png" ContentType="image/png"/><Default ');
  f['[Content_Types].xml'] = Buffer.from(types, 'utf8');
  // en-têtes / pieds de page : balises remplacées ; propriétés du document : titre de l'export
  for (const k of Object.keys(f)) if (/^word\/(header|footer)\d*\.xml$/.test(k)) f[k] = Buffer.from(modele.remplacerBalisesXml(f[k].toString('utf8'), balises), 'utf8');
  if (f['docProps/core.xml']) f['docProps/core.xml'] = Buffer.from(f['docProps/core.xml'].toString('utf8').replace(/<dc:title>[\s\S]*?<\/dc:title>|<dc:title\/>/, `<dc:title>${x(contenu.titre || 'Bilan des eaux')}</dc:title>`), 'utf8');
  const ordre = ['[Content_Types].xml', '_rels/.rels'];
  return zip.creer(ordre.concat(Object.keys(f).filter(k => !ordre.includes(k))).map(nom => ({ nom, data: f[nom] })));
}
module.exports = { generer, runs };
