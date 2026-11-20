import JSZip from 'jszip';
import { parsePptxProfile } from './pptProfileParser.js';
import { getSaraminFields } from './saraminFields.js';

const P = 'http://schemas.openxmlformats.org/presentationml/2006/main';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const PPTX = 'application/vnd.openxmlformats-officedocument.presentationml.presentation';
const SLIDE = 'ppt/slides/slide1.xml';
const SLIDE_RELS = 'ppt/slides/_rels/slide1.xml.rels';
const LAYOUT = 'ppt/slideLayouts/slideLayout1.xml';
const PRESENTATION = 'ppt/presentation.xml';
const PRES_RELS = 'ppt/_rels/presentation.xml.rels';
const ROOT_RELS = '_rels/.rels';
const CONTENT_TYPES = '[Content_Types].xml';
const PORTRAIT = '52';
const TEXT_SLOTS = ['14', '18', '55', '56', '60', '62', '63', '64', '65', '66', '67', '84'];
const TEMPLATE_PARTS = [
  'ppt/slideMasters/slideMaster1.xml',
  'ppt/slideMasters/_rels/slideMaster1.xml.rels',
  'ppt/slideLayouts/_rels/slideLayout1.xml.rels',
  'ppt/theme/theme1.xml',
  'ppt/media/image1.png',
  'ppt/fonts/font1.fntdata',
  'ppt/fonts/font2.fntdata',
  'ppt/fonts/font3.fntdata',
  'ppt/fonts/font4.fntdata',
];

const elements = (el, ns, tag) => el ? [...el.getElementsByTagNameNS(ns, tag)] : [];
const first = (el, ns, tag) => elements(el, ns, tag)[0];
const child = (el, ns, tag) => [...(el?.children || [])].find((node) => node.namespaceURI === ns && node.localName === tag);
const xml = (doc) => new XMLSerializer().serializeToString(doc);
const invalidTemplate = () => new Error('작성 예시가 아닌, 첫 장이 비어 있는 사람인 프로필 양식 4.2 PPTX를 선택해 주세요.');

const readXml = async (zip, path) => {
  const part = zip.file(path);
  if (!part) return null;
  const text = await part.async('string');
  if (/<!DOCTYPE/i.test(text)) throw new Error('지원하지 않는 PPTX XML입니다.');
  const doc = new DOMParser().parseFromString(text, 'application/xml');
  if (doc.querySelector('parsererror')) throw new Error('PPTX 내부 문서를 읽을 수 없습니다.');
  return doc;
};

const append = (parent, ns, name, attributes = {}) => {
  const node = parent.ownerDocument.createElementNS(ns, name);
  Object.entries(attributes).forEach(([key, value]) => node.setAttribute(key, value));
  return parent.appendChild(node);
};

const placeholderShapes = (doc) => new Map(elements(doc, P, 'sp')
  .map((shape) => [first(shape, P, 'ph')?.getAttribute('idx'), shape])
  .filter(([idx]) => idx));

const retainRelationships = (doc, targets) => {
  elements(doc, PKG, 'Relationship').forEach((rel) => {
    if (!targets.includes(rel.getAttribute('Target')) || rel.hasAttribute('TargetMode')) rel.remove();
  });
};

export const prepareSaraminTemplate = async (file) => {
  const zip = await JSZip.loadAsync(await file.arrayBuffer()).catch(() => { throw invalidTemplate(); });
  const [slide, layout, presentation, presRels, rootRels, slideRels, contentTypes] = await Promise.all(
    [SLIDE, LAYOUT, PRESENTATION, PRES_RELS, ROOT_RELS, SLIDE_RELS, CONTENT_TYPES].map((path) => readXml(zip, path))
  );
  if (![slide, layout, presentation, presRels, rootRels, slideRels, contentTypes].every(Boolean) ||
    !TEMPLATE_PARTS.every((path) => zip.file(path))) throw invalidTemplate();

  const slots = placeholderShapes(slide);
  const layoutSlots = placeholderShapes(layout);
  const labels = elements(slide, A, 't').map((node) => node.textContent).join('');
  if (![...TEXT_SLOTS, PORTRAIT].every((idx) => slots.has(idx) && layoutSlots.has(idx)) ||
    labels.replace(/\s/g, '') !== '[면접][서류]' ||
    elements(slide, P, 'pic').length || elements(slide, P, 'graphicFrame').length) throw invalidTemplate();

  // Build from the blank slide and its layout only. The example slide, photos,
  // thumbnails, document properties and any notes never enter the result.
  retainRelationships(rootRels, [PRESENTATION]);
  retainRelationships(slideRels, ['../slideLayouts/slideLayout1.xml']);
  retainRelationships(presRels, ['slides/slide1.xml', 'slideMasters/slideMaster1.xml',
    'theme/theme1.xml', ...TEMPLATE_PARTS.filter((path) => path.startsWith('ppt/fonts/')).map((path) => path.slice(4))]);
  const slideRelationship = elements(presRels, PKG, 'Relationship')
    .find((rel) => rel.getAttribute('Target') === 'slides/slide1.xml');
  const slideIdList = first(presentation, P, 'sldIdLst');
  const slideId = elements(slideIdList, P, 'sldId')
    .find((id) => id.getAttributeNS(R, 'id') === slideRelationship?.getAttribute('Id'));
  if (!slideId) throw invalidTemplate();
  slideIdList.replaceChildren(slideId);
  for (const tag of ['notesMasterIdLst', 'handoutMasterIdLst', 'extLst']) {
    child(presentation.documentElement, P, tag)?.remove();
  }
  const packagePaths = new Set([SLIDE, LAYOUT, PRESENTATION, ...TEMPLATE_PARTS]);
  elements(contentTypes, CT, 'Override').forEach((entry) => {
    if (!packagePaths.has(entry.getAttribute('PartName').slice(1))) entry.remove();
  });
  const parts = await Promise.all(TEMPLATE_PARTS.map(async (path) => {
    if (!path.endsWith('.rels')) return [path, await zip.file(path).async('uint8array')];
    const rels = await readXml(zip, path);
    retainRelationships(rels, ['../slideMasters/slideMaster1.xml', '../media/image1.png',
      '../theme/theme1.xml', '../slideLayouts/slideLayout1.xml']);
    return [path, xml(rels)];
  }));
  return {
    parts: [...parts, [LAYOUT, xml(layout)], [PRESENTATION, xml(presentation)],
      [PRES_RELS, xml(presRels)], [ROOT_RELS, xml(rootRels)]],
    slide: xml(slide), slideRels: xml(slideRels), contentTypes: xml(contentTypes),
    layoutSlots,
  };
};

const fillText = (shape, layoutShape, value, idx) => {
  if (!value) return;
  const txBody = first(shape, P, 'txBody');
  const oldBody = first(txBody, A, 'bodyPr');
  const layoutBody = first(first(layoutShape, P, 'txBody'), A, 'bodyPr');
  const body = txBody.ownerDocument.importNode(layoutBody, true);
  txBody.replaceChild(body, oldBody);
  for (const node of [...body.children]) {
    if (['noAutofit', 'normAutofit', 'spAutoFit'].includes(node.localName)) node.remove();
  }
  body.setAttribute('wrap', 'square');
  const fit = append(body, A, 'a:normAutofit');
  body.insertBefore(fit, child(body, A, 'scene3d') || child(body, A, 'sp3d') || child(body, A, 'extLst') || null);
  elements(txBody, A, 'p').forEach((p) => p.remove());
  for (const line of value.split(/\n+/).map((item) => item.trim()).filter(Boolean)) {
    const paragraph = append(txBody, A, 'a:p');
    const run = append(paragraph, A, 'a:r');
    append(run, A, 'a:rPr', { lang: 'ko-KR' });
    append(run, A, 'a:t').textContent = idx === '62' ? line.replace(/^[•●▪]\s*/, '') : line;
  }
};

const cellText = (cell) => elements(cell, A, 'p').map((p) =>
  elements(p, A, 't').map((t) => t.textContent).join('').trim()
).filter(Boolean).join('\n');

const extractCredentials = (slides) => {
  const values = new Set();
  for (const slide of slides) {
    for (const row of elements(slide, A, 'tr')) {
      const cells = [...row.children].filter((node) => node.namespaceURI === A && node.localName === 'tc');
      const label = cells[0] && cellText(cells[0]).replace(/\s+/g, '');
      if (!label || !/^(?:기타|자격사항|자격(?:및(?:교육)?이수)?(?:[,·/]*(?:저서|논문))*|자격및저서)$/.test(label)) continue;
      const value = cells.slice(1).map(cellText).filter(Boolean);
      if (value.length === 1) values.add(value[0]);
    }
  }
  return [...values].join('\n');
};

const geometry = (shape) => {
  const xfrm = child(child(shape, P, 'spPr'), A, 'xfrm');
  const off = child(xfrm, A, 'off');
  const ext = child(xfrm, A, 'ext');
  return {
    xfrm,
    x: Number(off?.getAttribute('x')),
    y: Number(off?.getAttribute('y')),
    w: Number(ext?.getAttribute('cx')),
    h: Number(ext?.getAttribute('cy')),
  };
};

const findPortrait = async (zip, slides, paths) => {
  const size = first(await readXml(zip, PRESENTATION), P, 'sldSz');
  const width = Number(size?.getAttribute('cx'));
  const height = Number(size?.getAttribute('cy'));
  if (!width || !height) return null;
  const candidates = [];
  slides.forEach((slide, index) => {
    const tree = first(slide, P, 'spTree');
    for (const shape of tree?.children || []) {
      const { x, y, w, h } = geometry(shape);
      if (!(w >= width * 0.08 && w <= width * 0.3 && h >= height * 0.12 && h <= height * 0.53 &&
          x >= 0 && x <= width * 0.22 && y >= 0 && y <= height * 0.30 && w / h >= 0.45 && w / h <= 1.03)) continue;
      const fill = child(shape, P, 'blipFill') || child(child(shape, P, 'spPr'), A, 'blipFill');
      const id = child(fill, A, 'blip')?.getAttributeNS(R, 'embed');
      if (id) candidates.push({ index, id });
    }
  });
  if (candidates.length !== 1) return null;
  const { index, id } = candidates[0];
  const slideFile = paths[index].split('/').pop();
  const rel = elements(await readXml(zip, 'ppt/slides/_rels/' + slideFile + '.rels'), PKG, 'Relationship')
    .find((item) => item.getAttribute('Id') === id && item.getAttribute('Type') === R + '/image');
  const target = rel?.getAttribute('Target').match(/^(?:\.\.\/media\/|\/ppt\/media\/)([^/\\]+\.(png|jpe?g))$/i);
  if (!target || rel.hasAttribute('TargetMode')) return null;
  const bytes = await zip.file('ppt/media/' + target[1])?.async('uint8array');
  if (!bytes) return null;
  const ext = target[2].toLowerCase() === 'png' ? 'png' : 'jpeg';
  const type = 'image/' + ext;
  const bitmap = await createImageBitmap(new Blob([bytes], { type })).catch(() => null);
  if (!bitmap) return null;
  const ratio = bitmap.width / bitmap.height;
  bitmap.close();
  return { bytes, ext, type, ratio };
};

const addPortrait = (shape, layoutShape, rels, contentTypes, portrait, result) => {
  const path = 'profile-portrait.' + portrait.ext;
  const id = 'rIdSaraminPhoto';
  const { xfrm, w, h } = geometry(layoutShape);
  const parent = shape.parentNode;
  const pic = append(parent, P, 'p:pic');
  const nv = append(pic, P, 'p:nvPicPr');
  append(nv, P, 'p:cNvPr', { id: first(shape, P, 'cNvPr').getAttribute('id'), name: 'Profile portrait' });
  append(nv, P, 'p:cNvPicPr');
  append(nv, P, 'p:nvPr').appendChild(first(shape, P, 'ph').cloneNode(true));
  const fill = append(pic, P, 'p:blipFill');
  append(fill, A, 'a:blip').setAttributeNS(R, 'r:embed', id);
  const cropX = Math.max(0, Math.round((1 - w / h / portrait.ratio) * 50000));
  const cropY = Math.max(0, Math.round((1 - portrait.ratio / (w / h)) * 50000));
  append(fill, A, 'a:srcRect', { l: cropX, r: cropX, t: cropY, b: cropY });
  append(append(fill, A, 'a:stretch'), A, 'a:fillRect');
  const props = append(pic, P, 'p:spPr');
  props.appendChild(pic.ownerDocument.importNode(xfrm, true));
  append(append(props, A, 'a:prstGeom', { prst: 'rect' }), A, 'a:avLst');
  parent.replaceChild(pic, shape);
  append(rels.documentElement, PKG, 'Relationship', { Id: id, Type: R + '/image', Target: '../media/' + path });
  append(contentTypes.documentElement, CT, 'Override', { PartName: '/ppt/media/' + path, ContentType: portrait.type });
  result.file('ppt/media/' + path, portrait.bytes);
};

const outputName = (file) => (
  file.name.replace(/\.pptx$/i, '').replace(/[\p{Cc}<>:"/\\|?*]/gu, '_').slice(0, 140).trim() || '프로필'
) + '_사람인.pptx';

const convert = async (template, upload) => {
  const row = await parsePptxProfile(upload.file, upload.sourceRelativePath);
  if (row.error || row.name === '미상' || row.reviewTags?.includes('양식 이상')) {
    throw new Error('자동 변환에 필요한 프로필 텍스트를 확인하지 못했습니다.');
  }
  const source = await JSZip.loadAsync(await upload.file.arrayBuffer());
  const paths = Object.keys(source.files).filter((path) => /^ppt\/slides\/slide\d+\.xml$/.test(path));
  const slides = await Promise.all(paths.map((path) => readXml(source, path)));
  const { fields, hasUnclassified } = getSaraminFields(row, extractCredentials(slides));
  const parser = new DOMParser();
  const slide = parser.parseFromString(template.slide, 'application/xml');
  const rels = parser.parseFromString(template.slideRels, 'application/xml');
  const contentTypes = parser.parseFromString(template.contentTypes, 'application/xml');
  const result = new JSZip();
  template.parts.forEach(([path, part]) => result.file(path, part));
  const slots = placeholderShapes(slide);
  for (const [idx, value] of Object.entries(fields)) fillText(slots.get(idx), template.layoutSlots.get(idx), value, idx);
  // Avoid showing the layout prompt for an unused English name.
  slots.get('63').remove();
  const portrait = await findPortrait(source, slides, paths);
  if (portrait) addPortrait(slots.get(PORTRAIT), template.layoutSlots.get(PORTRAIT), rels, contentTypes, portrait, result);
  result.file(SLIDE, xml(slide));
  result.file(SLIDE_RELS, xml(rels));
  result.file(CONTENT_TYPES, xml(contentTypes));
  const bytes = await result.generateAsync({ type: 'uint8array', compression: 'DEFLATE' });
  const warnings = [];
  if (!portrait) warnings.push('사진 확인');
  if (hasUnclassified) warnings.push('미분류 평가이력 확인');
  return { name: outputName(upload.file), bytes, warnings };
};

export const buildSaraminDownload = async (template, uploads, onProgress) => {
  const files = [];
  const issues = [];
  for (const [index, upload] of uploads.entries()) {
    onProgress(index + 1);
    const label = upload.sourceRelativePath || upload.file.name;
    try {
      const file = await convert(template, upload);
      files.push(file);
      if (file.warnings.length) issues.push(label + ': ' + file.warnings.join(', '));
    } catch (error) {
      issues.push(label + ': ' + error.message);
    }
  }
  if (files.length === 0) return { count: 0, issues };
  if (uploads.length === 1) {
    return { count: 1, issues, name: files[0].name, blob: new Blob([files[0].bytes], { type: PPTX }) };
  }
  const archive = new JSZip();
  for (const [index, file] of files.entries()) {
    archive.file(String(index + 1).padStart(String(files.length).length, '0') + '_' + file.name, file.bytes);
  }
  return { count: files.length, issues, name: '위원_프로필_사람인.zip', blob: await archive.generateAsync({ type: 'blob' }) };
};
