// ============== CONSTANTS ==============
const OOXML_CORE_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties";
const OOXML_DC_NS = "http://purl.org/dc/elements/1.1/";
const OOXML_DCTERMS_NS = "http://purl.org/dc/terms/";
const OOXML_XSI_NS = "http://www.w3.org/2001/XMLSchema-instance";
const OOXML_RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
const OOXML_CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
const OOXML_EXTENDED_NS = "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties";
const OOXML_CUSTOM_NS = "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties";
const OOXML_VT_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes";
const CUSTOM_FMTID = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}";
const CORE_REL_TYPE = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties";
const APP_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties";
const CUSTOM_REL_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties";
const CORE_CT = "application/vnd.openxmlformats-package.core-properties+xml";
const APP_CT = "application/vnd.openxmlformats-officedocument.extended-properties+xml";
const CUSTOM_CT = "application/vnd.openxmlformats-officedocument.custom-properties+xml";

const PDF_FIELDS = [
  { key:'title', label:'标题 Title', ph:'例如：项目总结' },
  { key:'author', label:'作者 Author', ph:'例如：张三' },
  { key:'subject', label:'主题 Subject', ph:'例如：财务报表' },
  { key:'keywords', label:'关键词 Keywords', hint:'用逗号/分号分隔', ph:'例如：报销, 2026, 机密' },
  { key:'creationDate', label:'创建时间 CreationDate', type:'datetime-local' },
  { key:'modificationDate', label:'修改时间 ModDate', type:'datetime-local' },
  { key:'creator', label:'Creator（创建工具）', ph:'例如：Microsoft Word' },
  { key:'producer', label:'Producer（生成器）', ph:'例如：Adobe PDF Library' },
];

const OOXML_CORE_FIELDS = [
  { key:'title', label:'标题 Title', ns:OOXML_DC_NS, local:'title' },
  { key:'subject', label:'主题 Subject', ns:OOXML_DC_NS, local:'subject' },
  { key:'creator', label:'作者 Author', ns:OOXML_DC_NS, local:'creator' },
  { key:'lastModifiedBy', label:'最后修改者 LastModifiedBy', ns:OOXML_CORE_NS, local:'lastModifiedBy' },
  { key:'keywords', label:'关键词 Keywords', ns:OOXML_CORE_NS, local:'keywords', hint:'原样写入 core.xml' },
  { key:'description', label:'描述 Description', ns:OOXML_DC_NS, local:'description', textarea:true },
  { key:'category', label:'分类 Category', ns:OOXML_CORE_NS, local:'category' },
  { key:'contentStatus', label:'内容状态 ContentStatus', ns:OOXML_CORE_NS, local:'contentStatus' },
  { key:'revision', label:'修订号 Revision', ns:OOXML_CORE_NS, local:'revision' },
  { key:'identifier', label:'Identifier', ns:OOXML_DC_NS, local:'identifier' },
  { key:'language', label:'语言 Language', ns:OOXML_DC_NS, local:'language', ph:'例如：zh-CN' },
  { key:'version', label:'版本 Version', ns:OOXML_CORE_NS, local:'version' },
  { key:'created', label:'创建时间 Created', ns:OOXML_DCTERMS_NS, local:'created', type:'datetime-local' },
  { key:'modified', label:'修改时间 Modified', ns:OOXML_DCTERMS_NS, local:'modified', type:'datetime-local' },
  { key:'lastPrinted', label:'上次打印 LastPrinted', ns:OOXML_CORE_NS, local:'lastPrinted', type:'datetime-local' },
];

const OOXML_APP_FIELDS = [
  { key:'company', label:'公司 Company' },
  { key:'manager', label:'经理 Manager' },
  { key:'application', label:'Application' },
  { key:'appVersion', label:'AppVersion' },
  { key:'template', label:'Template' },
  { key:'hyperlinkBase', label:'HyperlinkBase' },
];

// ============== STATE ==============
let state = {
  file: null,
  kind: 'unsupported', // 'pdf' | 'ooxml' | 'unsupported'
  subtype: 'unknown',
  bytes: null,
  pdfOriginal: null,
  pdfDraft: null,
  ooxmlDraft: null,
  downloadUrl: null,
  downloadName: 'edited.bin',
  error: null,
  warnings: [],
  showJson: false,
  jsonText: '',
  jsonError: null,
};

// ============== UTILS ==============
function pad2(n) { return String(n).padStart(2, '0'); }
function dateToDatetimeLocal(d) {
  if (!(d instanceof Date) || isNaN(d.getTime())) return '';
  return `${d.getFullYear()}-${pad2(d.getMonth()+1)}-${pad2(d.getDate())}T${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
}
function w3cToDatetimeLocal(v) {
  if (!v || !v.trim()) return '';
  const d = new Date(v.trim());
  return isNaN(d.getTime()) ? '' : dateToDatetimeLocal(d);
}
function datetimeLocalToIso(v) {
  if (!v || !v.trim()) return null;
  const d = new Date(v.trim());
  return isNaN(d.getTime()) ? null : d.toISOString();
}
function safeExt(name) {
  const m = name.toLowerCase().match(/\.([a-z0-9]+)$/);
  return m ? m[1] : '';
}
function detectSubtype(name) {
  const ext = safeExt(name);
  if (ext === 'docx') return 'docx';
  if (ext === 'docm') return 'docm';
  if (ext === 'xlsx') return 'xlsx';
  if (ext === 'xlsm') return 'xlsm';
  if (ext === 'pptx') return 'pptx';
  if (ext === 'pptm') return 'pptm';
  return 'unknown';
}
function detectKind(file) {
  if (!file) return { kind:'unsupported', subtype:'unknown' };
  const lower = file.name.toLowerCase();
  if (file.type === 'application/pdf' || lower.endsWith('.pdf')) return { kind:'pdf', subtype:'unknown' };
  const st = detectSubtype(file.name);
  if (st !== 'unknown') return { kind:'ooxml', subtype:st };
  return { kind:'unsupported', subtype:'unknown' };
}
function mimeForSubtype(st) {
  const map = { docx:'application/vnd.openxmlformats-officedocument.wordprocessingml.document', docm:'application/vnd.ms-word.document.macroEnabled.12', xlsx:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', xlsm:'application/vnd.ms-excel.sheet.macroEnabled.12', pptx:'application/vnd.openxmlformats-officedocument.presentationml.presentation', pptm:'application/vnd.ms-powerpoint.presentation.macroEnabled.12' };
  return map[st] || 'application/octet-stream';
}
function kindLabel(kind, subtype) {
  if (kind === 'pdf') return 'PDF';
  if (kind === 'ooxml') {
    if (subtype === 'docx' || subtype === 'docm') return 'Word';
    if (subtype === 'xlsx' || subtype === 'xlsm') return 'Excel';
    if (subtype === 'pptx' || subtype === 'pptm') return 'PPT';
    return 'Office';
  }
  return '不支持';
}
function buildDownloadName(file, kind) {
  const ext = safeExt(file.name);
  const base = file.name.replace(/\.[^.]+$/, '') || 'document';
  if (kind === 'pdf') return `${base}.meta-edited.pdf`;
  if (kind === 'ooxml' && ext) return `${base}.meta-edited.${ext}`;
  return `${base}.meta-edited.bin`;
}

// ============== XML HELPERS ==============
function parseXml(xml) {
  const parser = new DOMParser();
  const doc = parser.parseFromString(xml, 'application/xml');
  if (doc.getElementsByTagName('parsererror')[0]) throw new Error('XML parse error');
  return doc;
}
function serializeXml(doc) {
  const body = new XMLSerializer().serializeToString(doc);
  const trimmed = body.trimStart();
  return trimmed.startsWith('<?xml') ? body : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${body}`;
}
function getTextNS(doc, ns, localName) {
  const el = doc.getElementsByTagNameNS(ns, localName)[0];
  return (el ? el.textContent || '' : '').trim();
}
function upsertTextElement(doc, ns, qname, localName, value, attrs) {
  const root = doc.documentElement;
  const existing = doc.getElementsByTagNameNS(ns, localName)[0] || null;
  const normalized = (value||'').trim();
  if (!normalized) {
    if (existing && existing.parentNode) existing.parentNode.removeChild(existing);
    return;
  }
  const el = existing || doc.createElementNS(ns, qname);
  el.textContent = value;
  if (attrs) attrs.forEach(a => el.setAttributeNS(a.ns, a.name, a.value));
  if (!existing) root.appendChild(el);
}
function ensureRelationship(relsXml, relType, target) {
  const doc = parseXml(relsXml);
  const items = Array.from(doc.getElementsByTagNameNS(OOXML_RELS_NS, 'Relationship'));
  const existing = items.find(el => (el.getAttribute('Type')||'').trim() === relType);
  if (existing) { existing.setAttribute('Target', target); return serializeXml(doc); }
  let maxId = 0;
  items.forEach(rel => { const id = rel.getAttribute('Id')||''; const m = id.match(/^rId(\d+)$/); if (m) maxId = Math.max(maxId, +m[1]); });
  const rel = doc.createElementNS(OOXML_RELS_NS, 'Relationship');
  rel.setAttribute('Id', `rId${maxId+1}`);
  rel.setAttribute('Type', relType);
  rel.setAttribute('Target', target);
  doc.documentElement.appendChild(rel);
  return serializeXml(doc);
}
function ensureContentTypeOverride(ctXml, partName, contentType) {
  const doc = parseXml(ctXml);
  const overrides = Array.from(doc.getElementsByTagNameNS(OOXML_CT_NS, 'Override'));
  const existing = overrides.find(el => (el.getAttribute('PartName')||'').trim() === partName);
  if (existing) { existing.setAttribute('ContentType', contentType); return serializeXml(doc); }
  const ovr = doc.createElementNS(OOXML_CT_NS, 'Override');
  ovr.setAttribute('PartName', partName);
  ovr.setAttribute('ContentType', contentType);
  doc.documentElement.appendChild(ovr);
  return serializeXml(doc);
}
function emptyOoxmlCoreXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<cp:coreProperties xmlns:cp="${OOXML_CORE_NS}" xmlns:dc="${OOXML_DC_NS}" xmlns:dcterms="${OOXML_DCTERMS_NS}" xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="${OOXML_XSI_NS}"></cp:coreProperties>`;
}
function emptyOoxmlAppXml() {
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Properties xmlns="${OOXML_EXTENDED_NS}" xmlns:vt="${OOXML_VT_NS}"></Properties>`;
}

// ============== PDF ==============
async function parsePdfMetadata(bytes) {
  const doc = await PDFLib.PDFDocument.load(bytes, { ignoreEncryption: false });
  return {
    title: doc.getTitle() || '',
    author: doc.getAuthor() || '',
    subject: doc.getSubject() || '',
    keywords: (doc.getKeywords() || '').split(/[,\n;，；]+/g).map(s=>s.trim()).filter(Boolean).join(', '),
    creator: doc.getCreator() || '',
    producer: doc.getProducer() || '',
    creationDate: doc.getCreationDate() ? dateToDatetimeLocal(doc.getCreationDate()) : '',
    modificationDate: doc.getModificationDate() ? dateToDatetimeLocal(doc.getModificationDate()) : '',
  };
}
async function applyPdfMetadata(bytes, original, draft) {
  const doc = await PDFLib.PDFDocument.load(bytes, { ignoreEncryption: false });
  if (draft.title !== original.title) doc.setTitle(draft.title);
  if (draft.author !== original.author) doc.setAuthor(draft.author);
  if (draft.subject !== original.subject) doc.setSubject(draft.subject);
  if (draft.creator !== original.creator) doc.setCreator(draft.creator);
  if (draft.producer !== original.producer) doc.setProducer(draft.producer);
  if (draft.keywords !== original.keywords) {
    doc.setKeywords(draft.keywords.split(/[,\n;，；]+/g).map(s=>s.trim()).filter(Boolean));
  }
  function setDate(field, orig, val, setFn) {
    if (val !== orig) {
      if (!val.trim()) { if (orig.trim()) setFn.call(doc, new Date(0)); }
      else { const d = new Date(val); if (isNaN(d.getTime())) throw new Error('日期格式无效'); setFn.call(doc, d); }
    }
  }
  setDate('creationDate', original.creationDate, draft.creationDate, doc.setCreationDate);
  setDate('modificationDate', original.modificationDate, draft.modificationDate, doc.setModificationDate);
  return await doc.save();
}

// ============== OOXML ==============
function parseOoxmlCustomProperties(xml) {
  const doc = parseXml(xml);
  const props = Array.from(doc.getElementsByTagNameNS(OOXML_CUSTOM_NS, 'property'));
  const out = [];
  props.forEach(prop => {
    const pidRaw = prop.getAttribute('pid');
    const pid = pidRaw ? parseInt(pidRaw,10) : null;
    const name = (prop.getAttribute('name')||'').trim();
    const valEl = prop.firstElementChild;
    const valText = (valEl ? valEl.textContent||'' : '').trim();
    const valLocal = valEl ? valEl.localName : '';
    const valNs = valEl ? valEl.namespaceURI : '';
    let type = 'text', value = valText;
    if (valNs === OOXML_VT_NS) {
      if (valLocal === 'bool') { type = 'bool'; const n = valText.toLowerCase(); value = (n==='1'||n==='true')?'true':'false'; }
      else if (valLocal === 'filetime') { type = 'date'; value = w3cToDatetimeLocal(valText); }
      else if (['i1','i2','i4','i8','int','r4','r8','decimal'].includes(valLocal)) { type = 'number'; }
    }
    out.push({ id:`${Date.now()}-${Math.random().toString(16).slice(2)}`, pid:Number.isFinite(pid)?pid:null, name, type, value });
  });
  return out;
}
function buildOoxmlCustomXml(custom, warnings) {
  const doc = document.implementation.createDocument(OOXML_CUSTOM_NS, 'Properties', null);
  const root = doc.documentElement;
  root.setAttribute('xmlns:vt', OOXML_VT_NS);
  const cleaned = custom.map(c=>({...c,name:c.name.trim()})).filter(c=>c.name.length>0);
  const used = new Set();
  let maxPid = 1;
  cleaned.forEach(c => { if (c.pid && Number.isFinite(c.pid)) { used.add(c.pid); maxPid = Math.max(maxPid, c.pid); } });
  cleaned.forEach(item => {
    let pid = item.pid;
    if (!pid || used.has(pid)) { maxPid++; pid = maxPid; }
    used.add(pid);
    const prop = doc.createElementNS(OOXML_CUSTOM_NS, 'property');
    prop.setAttribute('fmtid', CUSTOM_FMTID);
    prop.setAttribute('pid', String(pid));
    prop.setAttribute('name', item.name);
    let valEl;
    if (item.type === 'bool') {
      valEl = doc.createElementNS(OOXML_VT_NS, 'vt:bool');
      valEl.textContent = (item.value||'').trim().toLowerCase()==='true'?'true':'false';
    } else if (item.type === 'number') {
      valEl = doc.createElementNS(OOXML_VT_NS, 'vt:r8');
      valEl.textContent = item.value.trim();
    } else if (item.type === 'date') {
      const iso = datetimeLocalToIso(item.value);
      if (!iso) { warnings.push(`自定义属性"${item.name}"日期无效，已忽略`); return; }
      valEl = doc.createElementNS(OOXML_VT_NS, 'vt:filetime');
      valEl.textContent = iso;
    } else {
      valEl = doc.createElementNS(OOXML_VT_NS, 'vt:lpwstr');
      valEl.textContent = item.value;
    }
    prop.appendChild(valEl);
    root.appendChild(prop);
  });
  return serializeXml(doc);
}
function parseOoxmlMetadata(bytes) {
  const entries = fflate.unzipSync(bytes);
  if (entries['EncryptedPackage'] || entries['EncryptionInfo']) throw new Error('检测到加密的 Office 文档，无法在纯前端环境修改其元信息');
  const coreXml = entries['docProps/core.xml'] ? fflate.strFromU8(entries['docProps/core.xml']) : '';
  const appXml = entries['docProps/app.xml'] ? fflate.strFromU8(entries['docProps/app.xml']) : '';
  const customXml = entries['docProps/custom.xml'] ? fflate.strFromU8(entries['docProps/custom.xml']) : '';
  const draft = { core:{}, app:{}, custom:[] };
  OOXML_CORE_FIELDS.forEach(f => { draft.core[f.key] = ''; });
  OOXML_APP_FIELDS.forEach(f => { draft.app[f.key] = ''; });
  if (coreXml) {
    const doc = parseXml(coreXml);
    draft.core.title = getTextNS(doc, OOXML_DC_NS, 'title');
    draft.core.subject = getTextNS(doc, OOXML_DC_NS, 'subject');
    draft.core.creator = getTextNS(doc, OOXML_DC_NS, 'creator');
    draft.core.description = getTextNS(doc, OOXML_DC_NS, 'description');
    draft.core.identifier = getTextNS(doc, OOXML_DC_NS, 'identifier');
    draft.core.language = getTextNS(doc, OOXML_DC_NS, 'language');
    draft.core.keywords = getTextNS(doc, OOXML_CORE_NS, 'keywords');
    draft.core.lastModifiedBy = getTextNS(doc, OOXML_CORE_NS, 'lastModifiedBy');
    draft.core.revision = getTextNS(doc, OOXML_CORE_NS, 'revision');
    draft.core.category = getTextNS(doc, OOXML_CORE_NS, 'category');
    draft.core.contentStatus = getTextNS(doc, OOXML_CORE_NS, 'contentStatus');
    draft.core.version = getTextNS(doc, OOXML_CORE_NS, 'version');
    draft.core.created = w3cToDatetimeLocal(getTextNS(doc, OOXML_DCTERMS_NS, 'created'));
    draft.core.modified = w3cToDatetimeLocal(getTextNS(doc, OOXML_DCTERMS_NS, 'modified'));
    draft.core.lastPrinted = w3cToDatetimeLocal(getTextNS(doc, OOXML_CORE_NS, 'lastPrinted'));
  }
  if (appXml) {
    const doc = parseXml(appXml);
    draft.app.company = getTextNS(doc, OOXML_EXTENDED_NS, 'Company');
    draft.app.manager = getTextNS(doc, OOXML_EXTENDED_NS, 'Manager');
    draft.app.application = getTextNS(doc, OOXML_EXTENDED_NS, 'Application');
    draft.app.appVersion = getTextNS(doc, OOXML_EXTENDED_NS, 'AppVersion');
    draft.app.template = getTextNS(doc, OOXML_EXTENDED_NS, 'Template');
    draft.app.hyperlinkBase = getTextNS(doc, OOXML_EXTENDED_NS, 'HyperlinkBase');
  }
  if (customXml) draft.custom = parseOoxmlCustomProperties(customXml);
  return draft;
}
function applyOoxmlMetadata(bytes, subtype, draft, warnings) {
  const entries = fflate.unzipSync(bytes);
  const relsPath = '_rels/.rels';
  const ctPath = '[Content_Types].xml';
  if (!entries[relsPath] || !entries[ctPath]) throw new Error('无法识别为标准 OOXML 文档');
  const coreXmlRaw = entries['docProps/core.xml'] ? fflate.strFromU8(entries['docProps/core.xml']) : emptyOoxmlCoreXml();
  const appXmlRaw = entries['docProps/app.xml'] ? fflate.strFromU8(entries['docProps/app.xml']) : emptyOoxmlAppXml();
  const coreDoc = parseXml(coreXmlRaw);
  upsertTextElement(coreDoc, OOXML_DC_NS, 'dc:title', 'title', draft.core.title);
  upsertTextElement(coreDoc, OOXML_DC_NS, 'dc:subject', 'subject', draft.core.subject);
  upsertTextElement(coreDoc, OOXML_DC_NS, 'dc:creator', 'creator', draft.core.creator);
  upsertTextElement(coreDoc, OOXML_DC_NS, 'dc:description', 'description', draft.core.description);
  upsertTextElement(coreDoc, OOXML_DC_NS, 'dc:identifier', 'identifier', draft.core.identifier);
  upsertTextElement(coreDoc, OOXML_DC_NS, 'dc:language', 'language', draft.core.language);
  upsertTextElement(coreDoc, OOXML_CORE_NS, 'cp:keywords', 'keywords', draft.core.keywords);
  upsertTextElement(coreDoc, OOXML_CORE_NS, 'cp:lastModifiedBy', 'lastModifiedBy', draft.core.lastModifiedBy);
  upsertTextElement(coreDoc, OOXML_CORE_NS, 'cp:revision', 'revision', draft.core.revision);
  upsertTextElement(coreDoc, OOXML_CORE_NS, 'cp:category', 'category', draft.core.category);
  upsertTextElement(coreDoc, OOXML_CORE_NS, 'cp:contentStatus', 'contentStatus', draft.core.contentStatus);
  upsertTextElement(coreDoc, OOXML_CORE_NS, 'cp:version', 'version', draft.core.version);
  const createdIso = datetimeLocalToIso(draft.core.created);
  upsertTextElement(coreDoc, OOXML_DCTERMS_NS, 'dcterms:created', 'created', createdIso||'', [{ns:OOXML_XSI_NS,name:'xsi:type',value:'dcterms:W3CDTF'}]);
  const modifiedIso = datetimeLocalToIso(draft.core.modified);
  upsertTextElement(coreDoc, OOXML_DCTERMS_NS, 'dcterms:modified', 'modified', modifiedIso||'', [{ns:OOXML_XSI_NS,name:'xsi:type',value:'dcterms:W3CDTF'}]);
  const lpIso = datetimeLocalToIso(draft.core.lastPrinted);
  upsertTextElement(coreDoc, OOXML_CORE_NS, 'cp:lastPrinted', 'lastPrinted', lpIso||'');
  const appDoc = parseXml(appXmlRaw);
  upsertTextElement(appDoc, OOXML_EXTENDED_NS, 'Company', 'Company', draft.app.company);
  upsertTextElement(appDoc, OOXML_EXTENDED_NS, 'Manager', 'Manager', draft.app.manager);
  upsertTextElement(appDoc, OOXML_EXTENDED_NS, 'Application', 'Application', draft.app.application);
  upsertTextElement(appDoc, OOXML_EXTENDED_NS, 'AppVersion', 'AppVersion', draft.app.appVersion);
  upsertTextElement(appDoc, OOXML_EXTENDED_NS, 'Template', 'Template', draft.app.template);
  upsertTextElement(appDoc, OOXML_EXTENDED_NS, 'HyperlinkBase', 'HyperlinkBase', draft.app.hyperlinkBase);
  entries['docProps/core.xml'] = fflate.strToU8(serializeXml(coreDoc));
  entries['docProps/app.xml'] = fflate.strToU8(serializeXml(appDoc));
  if (draft.custom.length > 0) {
    const cw = [];
    entries['docProps/custom.xml'] = fflate.strToU8(buildOoxmlCustomXml(draft.custom, cw));
    cw.forEach(w => warnings.push(w));
  }
  let relsOut = ensureRelationship(fflate.strFromU8(entries[relsPath]), CORE_REL_TYPE, 'docProps/core.xml');
  relsOut = ensureRelationship(relsOut, APP_REL_TYPE, 'docProps/app.xml');
  if (entries['docProps/custom.xml']) relsOut = ensureRelationship(relsOut, CUSTOM_REL_TYPE, 'docProps/custom.xml');
  entries[relsPath] = fflate.strToU8(relsOut);
  let ctOut = ensureContentTypeOverride(fflate.strFromU8(entries[ctPath]), '/docProps/core.xml', CORE_CT);
  ctOut = ensureContentTypeOverride(ctOut, '/docProps/app.xml', APP_CT);
  if (entries['docProps/custom.xml']) ctOut = ensureContentTypeOverride(ctOut, '/docProps/custom.xml', CUSTOM_CT);
  entries[ctPath] = fflate.strToU8(ctOut);
  return fflate.zipSync(entries, { level:6 });
}

// ============== UI ==============
const $ = id => document.getElementById(id);

function showEl(id) { $(id).classList.remove('hidden'); }
function hideEl(id) { $(id).classList.add('hidden'); }

function showError(msg) { state.error = msg; renderMessages(); }
function showWarnings(arr) { state.warnings = arr; renderMessages(); }
function showInfo(msg) { state.info = msg; renderMessages(); }
function clearMessages() { state.error = null; state.warnings = []; state.info = null; state.jsonError = null; renderMessages(); }

function renderMessages() {
  const errEl = $('errorMsg'), warnEl = $('warnMsg'), infoEl = $('infoMsg'), jsonErrEl = $('jsonError');
  if (state.error) { errEl.textContent = state.error; showEl('errorMsg'); } else { errEl.textContent = ''; hideEl('errorMsg'); }
  if (state.warnings.length > 0) {
    warnEl.innerHTML = '<strong>提示</strong><ul style="margin-top:6px;padding-left:18px;">'+state.warnings.map(w=>`<li>${w}</li>`).join('')+'</ul>';
    showEl('warnMsg');
  } else { warnEl.innerHTML = ''; hideEl('warnMsg'); }
  if (state.info) { infoEl.textContent = state.info; showEl('infoMsg'); } else { infoEl.textContent = ''; hideEl('infoMsg'); }
  if (state.jsonError) { jsonErrEl.textContent = state.jsonError; showEl('jsonError'); } else { jsonErrEl.textContent = ''; hideEl('jsonError'); }
}

function resetOutput() {
  clearMessages();
  if (state.downloadUrl) { URL.revokeObjectURL(state.downloadUrl); state.downloadUrl = null; }
  $('btnDownload').classList.add('hidden');
  $('saveStatus').textContent = '';
}

function clearAll() {
  resetOutput();
  state.file = null; state.bytes = null; state.kind = 'unsupported'; state.subtype = 'unknown';
  state.pdfOriginal = null; state.pdfDraft = null; state.ooxmlDraft = null;
  state.jsonText = '';
  $('fileInfo').classList.add('hidden');
  $('fileInput').value = '';
  hideAllSections();
}

function hideAllSections() {
  ['quickSection','pdfSection','ooxmlCoreSection','ooxmlAppSection','ooxmlCustomSection','jsonSection'].forEach(id => hideEl(id));
  $('actionsBar').classList.add('hidden');
}

async function pickFile(file) {
  resetOutput();
  state.file = file;
  const detected = detectKind(file);
  state.kind = detected.kind;
  state.subtype = detected.subtype;
  try {
    const arr = await file.arrayBuffer();
    state.bytes = new Uint8Array(arr);
    if (detected.kind === 'pdf') {
      const draft = await parsePdfMetadata(state.bytes);
      state.pdfOriginal = { ...draft };
      state.pdfDraft = { ...draft };
      state.downloadName = buildDownloadName(file, 'pdf');
    } else if (detected.kind === 'ooxml') {
      const draft = parseOoxmlMetadata(state.bytes);
      state.ooxmlDraft = draft;
      state.downloadName = buildDownloadName(file, 'ooxml');
    } else {
      showInfo('暂仅支持：PDF 与 Office Open XML（.docx/.docm/.xlsx/.xlsm/.pptx/.pptm）。旧版 .doc/.xls 暂不支持。');
    }
  } catch(e) {
    showError(e.message || '解析失败');
  }
  renderUI();
}

function renderUI() {
  hideAllSections();
  if (!state.file) return;
  $('actionsBar').classList.remove('hidden');
  const kb = (state.file.size/1024).toFixed(1);
  $('fileInfo').innerHTML = `<strong>${state.file.name}</strong> <span style="color:#aaa;">(${kb} KB)</span><span class="file-tag">${kindLabel(state.kind, state.subtype)}</span>`;
  $('fileInfo').classList.remove('hidden');
  if (state.kind === 'unsupported') return;
  showEl('quickSection');
  showEl('jsonSection');
  if (state.kind === 'pdf' && state.pdfDraft) {
    showEl('pdfSection');
    renderPdfFields();
  }
  if (state.kind === 'ooxml' && state.ooxmlDraft) {
    showEl('ooxmlCoreSection');
    showEl('ooxmlAppSection');
    showEl('ooxmlCustomSection');
    renderOoxmlCoreFields();
    renderOoxmlAppFields();
    renderCustomFields();
  }
  renderJsonEditor();
}

function renderPdfFields() {
  const container = $('pdfFields');
  container.innerHTML = '';
  PDF_FIELDS.forEach(f => {
    const div = document.createElement('div');
    div.className = 'field';
    div.innerHTML = `<span class="field-label">${f.label}${f.hint?`<span class="field-hint">${f.hint}</span>`:''}</span>`;
    const input = document.createElement('input');
    input.type = f.type || 'text';
    if (f.ph) input.placeholder = f.ph;
    input.value = state.pdfDraft[f.key] || '';
    input.addEventListener('input', e => {
      state.pdfDraft = { ...state.pdfDraft, [f.key]: e.target.value };
    });
    div.appendChild(input);
    container.appendChild(div);
  });
}

function renderOoxmlCoreFields() {
  const container = $('ooxmlCoreFields');
  container.innerHTML = '';
  OOXML_CORE_FIELDS.forEach(f => {
    const div = document.createElement('div');
    div.className = 'field';
    div.innerHTML = `<span class="field-label">${f.label}${f.hint?`<span class="field-hint">${f.hint}</span>`:''}</span>`;
    const el = document.createElement(f.textarea ? 'textarea' : 'input');
    if (f.type) el.type = f.type;
    if (f.ph) el.placeholder = f.ph;
    el.value = state.ooxmlDraft.core[f.key] || '';
    el.addEventListener('input', e => {
      state.ooxmlDraft = { ...state.ooxmlDraft, core:{...state.ooxmlDraft.core, [f.key]:e.target.value} };
    });
    div.appendChild(el);
    container.appendChild(div);
  });
}

function renderOoxmlAppFields() {
  const container = $('ooxmlAppFields');
  container.innerHTML = '';
  OOXML_APP_FIELDS.forEach(f => {
    const div = document.createElement('div');
    div.className = 'field';
    div.innerHTML = `<span class="field-label">${f.label}</span>`;
    const input = document.createElement('input');
    input.value = state.ooxmlDraft.app[f.key] || '';
    input.addEventListener('input', e => {
      state.ooxmlDraft = { ...state.ooxmlDraft, app:{...state.ooxmlDraft.app, [f.key]:e.target.value} };
    });
    div.appendChild(input);
    container.appendChild(div);
  });
}

function renderCustomFields() {
  const tbody = $('customTbody');
  tbody.innerHTML = '';
  if (!state.ooxmlDraft || state.ooxmlDraft.custom.length === 0) {
    tbody.innerHTML = '<tr><td colspan="4" style="color:#bbb;padding:12px 8px;">暂无自定义属性</td></tr>';
    return;
  }
  state.ooxmlDraft.custom.forEach((item, idx) => {
    const tr = document.createElement('tr');
    tr.innerHTML = `<td><input value="${escHtml(item.name)}" data-idx="${idx}" data-field="name" placeholder="例如：Project"></td>
      <td><select data-idx="${idx}" data-field="type">${['text','number','bool','date'].map(t=>`<option value="${t}" ${item.type===t?'selected':''}>${t}</option>`).join('')}</select></td>
      <td>${renderCustomValueCell(item, idx)}</td>
      <td><button class="btn btn-danger" data-idx="${idx}" data-action="remove" style="padding:4px 12px;font-size:0.75rem;">删除</button></td>`;
    tbody.appendChild(tr);
  });
  tbody.addEventListener('input', e => {
    const idx = e.target.dataset.idx;
    const field = e.target.dataset.field;
    if (idx === undefined || !field) return;
    const i = parseInt(idx,10);
    const updated = [...state.ooxmlDraft.custom];
    if (field === 'type') { updated[i] = { ...updated[i], type:e.target.value, value: e.target.value==='bool'?'false':(updated[i].value||'') }; }
    else { updated[i] = { ...updated[i], [field]:e.target.value }; }
    state.ooxmlDraft = { ...state.ooxmlDraft, custom:updated };
    if (field === 'type') renderCustomFields();
  });
  tbody.addEventListener('change', e => {
    const idx = e.target.dataset.idx;
    const field = e.target.dataset.field;
    if (idx === undefined || !field) return;
    if (field === 'type') {
      const i = parseInt(idx,10);
      const updated = [...state.ooxmlDraft.custom];
      updated[i] = { ...updated[i], type:e.target.value, value: e.target.value==='bool'?'false':(updated[i].value||'') };
      state.ooxmlDraft = { ...state.ooxmlDraft, custom:updated };
      renderCustomFields();
    }
  });
  tbody.addEventListener('click', e => {
    if (e.target.dataset.action === 'remove') {
      const idx = parseInt(e.target.dataset.idx,10);
      const updated = state.ooxmlDraft.custom.filter((_,i) => i !== idx);
      state.ooxmlDraft = { ...state.ooxmlDraft, custom:updated };
      renderCustomFields();
    }
  });
}

function renderCustomValueCell(item, idx) {
  if (item.type === 'bool') {
    return `<select data-idx="${idx}" data-field="value"><option value="true" ${item.value==='true'?'selected':''}>true</option><option value="false" ${item.value!=='true'?'selected':''}>false</option></select>`;
  } else if (item.type === 'date') {
    return `<input type="datetime-local" data-idx="${idx}" data-field="value" value="${escHtml(item.value||'')}">`;
  } else {
    return `<input data-idx="${idx}" data-field="value" value="${escHtml(item.value||'')}" placeholder="${item.type==='number'?'例如：123.45':'例如：Alpha'}">`;
  }
}

function escHtml(str) { return (str||'').replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;'); }

function renderJsonEditor() {
  if (state.showJson) {
    showEl('jsonEditor');
    $('btnToggleJson').textContent = '收起';
  } else {
    hideEl('jsonEditor');
    $('btnToggleJson').textContent = '展开';
  }
}

// ============== ACTIONS ==============
async function save() {
  resetOutput();
  if (!state.file || !state.bytes) return;
  $('saveStatus').textContent = '处理中...';
  try {
    const nextWarnings = [];
    let outBytes, mime;
    if (state.kind === 'pdf') {
      if (!state.pdfDraft || !state.pdfOriginal) throw new Error('PDF 元信息未准备好');
      outBytes = await applyPdfMetadata(state.bytes, state.pdfOriginal, state.pdfDraft);
      mime = 'application/pdf';
    } else if (state.kind === 'ooxml') {
      if (!state.ooxmlDraft) throw new Error('Office 元信息未准备好');
      outBytes = applyOoxmlMetadata(state.bytes, state.subtype, state.ooxmlDraft, nextWarnings);
      mime = mimeForSubtype(state.subtype);
    } else { throw new Error('不支持的文件类型'); }
    const blob = new Blob([outBytes], { type:mime });
    state.downloadUrl = URL.createObjectURL(blob);
    state.warnings = nextWarnings;
    const a = $('btnDownload');
    a.href = state.downloadUrl;
    a.download = state.downloadName;
    a.classList.remove('hidden');
    $('saveStatus').textContent = '';
    a.click();
    renderMessages();
  } catch(e) {
    showError(e.message || '生成失败');
    $('saveStatus').textContent = '';
  }
}

function setNow() {
  const now = dateToDatetimeLocal(new Date());
  if (state.kind === 'pdf') {
    state.pdfDraft = { ...state.pdfDraft, creationDate:now, modificationDate:now };
    renderPdfFields();
  } else if (state.kind === 'ooxml') {
    state.ooxmlDraft = { ...state.ooxmlDraft, core:{...state.ooxmlDraft.core, created:now, modified:now} };
    renderOoxmlCoreFields();
  }
}

function clearDates() {
  if (state.kind === 'pdf') {
    state.pdfDraft = { ...state.pdfDraft, creationDate:'', modificationDate:'' };
    renderPdfFields();
  } else if (state.kind === 'ooxml') {
    state.ooxmlDraft = { ...state.ooxmlDraft, core:{...state.ooxmlDraft.core, created:'', modified:'', lastPrinted:''} };
    renderOoxmlCoreFields();
  }
}

function anonymize() {
  if (state.kind === 'pdf') {
    state.pdfDraft = { ...state.pdfDraft, author:'', creator:'', producer:'' };
    renderPdfFields();
  } else if (state.kind === 'ooxml') {
    state.ooxmlDraft = { ...state.ooxmlDraft, core:{...state.ooxmlDraft.core, creator:'', lastModifiedBy:''}, app:{...state.ooxmlDraft.app, company:'', manager:''} };
    renderOoxmlCoreFields();
    renderOoxmlAppFields();
  }
}

function exportJson() {
  state.jsonError = null;
  let payload;
  if (state.kind === 'pdf') payload = { type:'pdf', info:state.pdfDraft };
  else if (state.kind === 'ooxml') payload = { type:'ooxml', ooxml:state.ooxmlDraft };
  else payload = { type:'unsupported' };
  state.jsonText = JSON.stringify(payload, null, 2)+'\n';
  $('jsonText').value = state.jsonText;
  renderMessages();
}

function applyJson() {
  state.jsonError = null;
  try {
    const parsed = JSON.parse(state.jsonText);
    if (!parsed || typeof parsed !== 'object') throw new Error('JSON 不是对象');
    if (state.kind === 'pdf') {
      if (parsed.type !== 'pdf') throw new Error('JSON type 必须为 pdf');
      if (!parsed.info || typeof parsed.info !== 'object') throw new Error('info 字段缺失');
      state.pdfDraft = { ...state.pdfDraft, ...parsed.info };
      renderPdfFields();
    } else if (state.kind === 'ooxml') {
      if (parsed.type !== 'ooxml') throw new Error('JSON type 必须为 ooxml');
      if (!parsed.ooxml || typeof parsed.ooxml !== 'object') throw new Error('ooxml 字段缺失');
      const o = parsed.ooxml;
      state.ooxmlDraft = { core:{...state.ooxmlDraft.core, ...(o.core||{})}, app:{...state.ooxmlDraft.app, ...(o.app||{})}, custom:Array.isArray(o.custom)?o.custom:[] };
      renderOoxmlCoreFields();
      renderOoxmlAppFields();
      renderCustomFields();
    } else { throw new Error('当前文件类型不支持应用 JSON'); }
  } catch(e) {
    state.jsonError = e.message;
  }
  renderMessages();
}

async function copyJson() {
  state.jsonError = null;
  try {
    await navigator.clipboard.writeText(state.jsonText);
  } catch(e) {
    state.jsonError = '复制失败: ' + (e.message||'');
  }
  renderMessages();
}

function addCustomProp() {
  if (!state.ooxmlDraft) return;
  const item = { id:`${Date.now()}-${Math.random().toString(16).slice(2)}`, pid:null, name:'', type:'text', value:'' };
  state.ooxmlDraft = { ...state.ooxmlDraft, custom:[...state.ooxmlDraft.custom, item] };
  renderCustomFields();
}

// ============== EVENT LISTENERS ==============
$('btnPick').addEventListener('click', () => $('fileInput').click());
$('fileInput').addEventListener('change', e => { if (e.target.files[0]) pickFile(e.target.files[0]); });
$('btnClear').addEventListener('click', clearAll);
$('btnSave').addEventListener('click', save);
$('uploadZone').addEventListener('click', () => $('fileInput').click());

const uploadZone = $('uploadZone');
uploadZone.addEventListener('dragover', e => { e.preventDefault(); uploadZone.classList.add('dragover'); });
uploadZone.addEventListener('dragleave', () => { uploadZone.classList.remove('dragover'); });
uploadZone.addEventListener('drop', e => {
  e.preventDefault();
  uploadZone.classList.remove('dragover');
  if (e.dataTransfer.files[0]) pickFile(e.dataTransfer.files[0]);
});

$('btnSetNow').addEventListener('click', setNow);
$('btnClearDates').addEventListener('click', clearDates);
$('btnAnonymize').addEventListener('click', anonymize);

$('btnToggleJson').addEventListener('click', () => { state.showJson = !state.showJson; renderJsonEditor(); });
$('btnJsonFromForm').addEventListener('click', exportJson);
$('btnJsonApply').addEventListener('click', applyJson);
$('btnJsonCopy').addEventListener('click', copyJson);
$('jsonText').addEventListener('input', e => { state.jsonText = e.target.value; });

$('btnAddCustom').addEventListener('click', addCustomProp);

hideAllSections();
