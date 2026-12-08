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

const compactShapeText = (node) => elements(node, A, 't').map((text) => text.textContent).join('').replace(/\s/g, '');

const hasEvaluationHeadings = (doc) => elements(doc, P, 'sp')
  .filter((shape) => !first(shape, P, 'ph'))
  .map(compactShapeText)
  .filter((text) => text === '[면접]' || text === '[서류]')
  .join('') === '[면접][서류]';

const retainRelationships = (doc, targets) => {
  elements(doc, PKG, 'Relationship').forEach((rel) => {
    if (!targets.includes(rel.getAttribute('Target')) || rel.hasAttribute('TargetMode')) rel.remove();
  });
};

export const prepareSaraminTemplate = async (file) => {
  const bytes = await file.arrayBuffer().catch(() => {
    throw new Error('선택한 PPTX 파일을 읽지 못했습니다. 파일이 이 PC에 저장되어 있는지 확인해 주세요.');
  });
  const zip = await JSZip.loadAsync(bytes).catch(() => { throw invalidTemplate(); });
  const [slide, layout, presentation, presRels, rootRels, slideRels, contentTypes] = await Promise.all(
    [SLIDE, LAYOUT, PRESENTATION, PRES_RELS, ROOT_RELS, SLIDE_RELS, CONTENT_TYPES].map((path) => readXml(zip, path))
  );
  if (![slide, layout, presentation, presRels, rootRels, slideRels, contentTypes].every(Boolean) ||
    !TEMPLATE_PARTS.every((path) => zip.file(path))) throw invalidTemplate();

  const slots = placeholderShapes(slide);
  const layoutSlots = placeholderShapes(layout);
  const labels = compactShapeText(slide);
  const usesExpectedLayout = elements(slideRels, PKG, 'Relationship').some((rel) =>
    rel.getAttribute('Type') === R + '/slideLayout' &&
    rel.getAttribute('Target') === '../slideLayouts/slideLayout1.xml' && !rel.hasAttribute('TargetMode'));
  // Some 4.2 templates keep the two headings in the layout instead of the blank slide.
  const hasBlankSlideHeadings = labels === '[면접][서류]';
  const hasInheritedHeadings = !labels && usesExpectedLayout && hasEvaluationHeadings(layout);
  if (![...TEXT_SLOTS, PORTRAIT].every((idx) => slots.has(idx) && layoutSlots.has(idx)) ||
    (!hasBlankSlideHeadings && !hasInheritedHeadings) ||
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
  [...p.children].map((node) => node.localName === 'br' ? '\n' : first(node, A, 't')?.textContent || '').join('').trim()
).filter(Boolean).join('\n');

const compactLabel = (value) => value.replace(/\s+/g, '');
const rowCells = (row) => [...row.children].filter((node) => node.namespaceURI === A && node.localName === 'tc');
const isMerged = (cell, key) => ['1', 'true'].includes(cell?.getAttribute(key));
const isExtraLabel = (label) => /^(?:기타(?:사항)?|자격(?:증|사항)?(?:(?:및)?(?:교육)?이수)?(?:[,·/]*(?:및)?(?:저서|논문|수상))*|교육이수|저서|논문|수상(?:이력|내역)?)$/.test(label);

const extractCredentials = (sources) => {
  const values = new Set();
  for (const { slide, layout } of sources) {
    for (const table of elements(slide, A, 'tbl')) {
      let mergedRows = 0;
      for (const row of elements(table, A, 'tr')) {
        const [label, ...cells] = rowCells(row);
        const explicit = isExtraLabel(compactLabel(cellText(label)));
        const continued = mergedRows > 0 && isMerged(label, 'vMerge');
        mergedRows = explicit ? Math.max(0, Number(label.getAttribute('rowSpan')) - 1) : continued ? mergedRows - 1 : 0;
        if (!explicit && !continued) continue;
        const payload = cells.filter((cell) => !isMerged(cell, 'hMerge') && !isMerged(cell, 'vMerge')).map(cellText).filter(Boolean);
        if (payload.length === 1 && !isExtraLabel(compactLabel(payload[0]))) values.add(payload[0]);
      }
    }

    const layoutLabels = new Set(elements(layout, A, 'tc').map((cell) => compactLabel(cellText(cell))));
    const layoutSlots = placeholderShapes(layout);
    if (['경력사항', '주요실적', '서류', '면접', '기타', '기타(교육이수및자격등)'].every((label) => layoutLabels.has(label)) &&
      ['20', '21', '22', '23', '24'].every((idx) => layoutSlots.has(idx))) {
      // This layout supplies the labels in the slide layout, not in the slide.
      const slots = placeholderShapes(slide);
      for (const idx of ['24', '22']) {
        const value = cellText(slots.get(idx));
        if (value && !isExtraLabel(compactLabel(value)) && !/^텍스트를 입력하십시오[.]?$/.test(value)) values.add(value);
      }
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

const readSourceSlide = async (zip, path) => {
  const slideFile = path.split('/').pop();
  const rels = elements(await readXml(zip, 'ppt/slides/_rels/' + slideFile + '.rels'), PKG, 'Relationship')
    .filter((rel) => !rel.hasAttribute('TargetMode'));
  const layoutName = rels.find((rel) => rel.getAttribute('Type') === R + '/slideLayout')
    ?.getAttribute('Target')?.match(/^(?:\.\.\/|\/ppt\/)slideLayouts\/(slideLayout\d+\.xml)$/)?.[1];
  const [slide, layout] = await Promise.all([
    readXml(zip, path),
    layoutName ? readXml(zip, 'ppt/slideLayouts/' + layoutName) : null,
  ]);
  return { slide, layout, rels };
};

const embeddedImage = (fill) => child(fill, A, 'blip')?.getAttributeNS(R, 'embed');

const addTablePortraits = (slide, add) => {
  for (const table of elements(slide, A, 'tbl')) {
    for (const row of elements(table, A, 'tr')) {
      const [firstCell, ...others] = rowCells(row);
      if (Number(firstCell?.getAttribute('rowSpan')) < 2 || !firstCell?.hasAttribute('rowSpan')) continue;
      const labels = others.map((cell) => compactLabel(cellText(cell)));
      if (!labels.some((label) => /^(?:이름|성명)$/.test(label)) || !labels.includes('생년월일')) continue;
      const id = embeddedImage(child(child(firstCell, A, 'tcPr'), A, 'blipFill'));
      if (id) add(id, true);
    }
  }
};

const imagePayload = async (source, extension) => {
  const ext = /^jpe?g$/i.test(extension) ? 'jpeg' : extension.toLowerCase();
  const type = 'image/' + ext;
  const bitmap = await createImageBitmap(new Blob([source], { type })).catch(() => null);
  if (!bitmap) return null;
  try {
    const ratio = bitmap.width / bitmap.height;
    if (ext === 'jpeg' || ext === 'png') return { bytes: source, ext, type, ratio };
    const canvas = document.createElement('canvas');
    canvas.width = bitmap.width;
    canvas.height = bitmap.height;
    const context = canvas.getContext('2d');
    if (!context) return null;
    context.drawImage(bitmap, 0, 0);
    const blob = await new Promise((resolve) => canvas.toBlob(resolve, 'image/png'));
    return blob ? { bytes: await blob.arrayBuffer(), ext: 'png', type: 'image/png', ratio } : null;
  } finally {
    bitmap.close();
  }
};

const findPortrait = async (zip, sources) => {
  const size = first(await readXml(zip, PRESENTATION), P, 'sldSz');
  const width = Number(size?.getAttribute('cx'));
  const height = Number(size?.getAttribute('cy'));
  if (!width || !height) return null;
  const candidates = new Map();
  sources.forEach(({ slide, layout, rels }, index) => {
    const add = (id, explicit) => {
      const key = index + ':' + id;
      const rel = rels.find((item) => item.getAttribute('Id') === id && item.getAttribute('Type') === R + '/image');
      if (rel) candidates.set(key, { target: rel.getAttribute('Target'), explicit: explicit || candidates.get(key)?.explicit });
    };
    addTablePortraits(slide, add);
    const layoutSlots = placeholderShapes(layout);
    const tree = first(slide, P, 'spTree');
    for (const shape of tree?.children || []) {
      const fill = child(shape, P, 'blipFill') || child(child(shape, P, 'spPr'), A, 'blipFill');
      const id = embeddedImage(fill);
      if (!id) continue;
      const placeholder = first(shape, P, 'ph');
      const explicit = placeholder?.getAttribute('type') === 'pic';
      const local = geometry(shape);
      const { x, y, w, h } = local.xfrm || !explicit ? local : geometry(layoutSlots.get(placeholder.getAttribute('idx')));
      if (!(w >= width * 0.08 && w <= width * 0.3 && h >= height * 0.12 && h <= height * 0.53 &&
          x >= 0 && x <= width * 0.22 && y >= 0 && y <= height * 0.30 && w / h >= 0.45 && w / h <= (explicit ? 1.30 : 1.03))) continue;
      add(id, explicit);
    }
  });
  const available = [...candidates.values()];
  const marked = available.filter((candidate) => candidate.explicit);
  const selected = marked.length ? marked : available;
  if (selected.length !== 1) return null;
  const target = selected[0].target?.match(/^(?:\.\.\/media\/|\/ppt\/media\/)([^/\\]+\.(png|jpe?g|gif|bmp|webp))$/i);
  if (!target) return null;
  const bytes = await zip.file('ppt/media/' + target[1])?.async('uint8array');
  return bytes ? imagePayload(bytes, target[2]) : null;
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
  const slides = await Promise.all(paths.map((path) => readSourceSlide(source, path)));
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
  const portrait = await findPortrait(source, slides);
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
  const layout = template.parts.find(([path]) => path === LAYOUT)?.[1];
  const layoutSlots = placeholderShapes(new DOMParser().parseFromString(layout, 'application/xml'));
  const files = [];
  const issues = [];
  for (const [index, upload] of uploads.entries()) {
    onProgress(index + 1);
    const label = upload.sourceRelativePath || upload.file.name;
    try {
      const file = await convert({ ...template, layoutSlots }, upload);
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
