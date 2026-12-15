import { SuperDoc } from 'superdoc';
import 'superdoc/style.css';

const element = (id) => document.getElementById(id);
const xml = element('xml');
const apply = element('apply');
const read = element('read');
const status = element('status');
const fields = [...document.querySelectorAll('[data-xml-name]')];
const storedValues = new Map();
let bindingEnabled = false;
let applying = false;
let refreshTimer;
const applyShared = element('applyShared');
const bindingNamespace = 'urn:audit-checklist-binding-demo';
const storeId = '{7354F4FC-32A9-4DA0-A802-3CBD8AB3DFFE}';
let superdoc;
let doc;

function updateButtons() {
  apply.disabled = !bindingEnabled || applying;
  applyShared.disabled = !bindingEnabled || applying ||
    !fields.some((field) => field.value !== storedValues.get(field));
}

function setBindingEnabled(enabled) {
  bindingEnabled = enabled;
  xml.disabled = read.disabled = !enabled;
  for (const field of fields) field.disabled = !enabled;
  updateButtons();
}

function parseXml(content) {
  return new DOMParser().parseFromString(content, 'application/xml');
}

function fieldNode(parsed, field) {
  return parsed.getElementsByTagNameNS(bindingNamespace, field.dataset.xmlName)[0];
}

function showXml(content, saved = new Map()) {
  xml.value = content;
  const parsed = parseXml(content);
  for (const field of fields) {
    const value = fieldNode(parsed, field)?.textContent ?? '';
    const draft = field.value;
    if (!storedValues.has(field) || draft === storedValues.get(field) || draft === saved.get(field)) {
      field.value = value;
    }
    storedValues.set(field, value);
  }
  updateButtons();
}

async function readXml(saved) {
  const currentDoc = doc;
  const part = await currentDoc.customXml.parts.get({ target: { id: storeId } });
  if (currentDoc === doc) showXml(part?.content ?? '', saved);
  return part;
}

function openDocument(file) {
  setBindingEnabled(false);
  clearTimeout(refreshTimer);
  storedValues.clear();
  for (const field of fields) field.value = '';
  xml.value = '';
  status.textContent = 'Opening ' + file.name + '…';
  superdoc?.destroy();
  superdoc = new SuperDoc({
    selector: '#editor',
    document: { data: file },
    documentMode: 'editing',
    telemetry: { enabled: false },
    onReady: async ({ superdoc: ready }) => {
      try {
        doc = ready.activeEditor.doc;
        const part = await readXml();
        setBindingEnabled(Boolean(part));
        status.textContent = part
          ? 'Checklist ready.'
          : 'The checklist has no matching XML data part.';
      } catch (error) {
        status.textContent = String(error);
      }
    },
    onEditorUpdate: () => {
      clearTimeout(refreshTimer);
      if (bindingEnabled && !applying) {
        refreshTimer = setTimeout(() => void readXml().catch(console.error), 300);
      }
    },
    onContentError: ({ error }) => { status.textContent = String(error); },
  });
}

async function loadChecklist() {
  try {
    const response = await fetch('./audit-checklist-xml-binding-demo.docx');
    if (!response.ok) throw new Error('Could not load the sample checklist.');
    openDocument(new File([await response.blob()], 'audit-checklist-xml-binding-demo.docx'));
  } catch (error) {
    status.textContent = String(error);
  }
}

async function applyXml(makeContent, saved = new Map()) {
  if (applying) return;
  applying = true;
  clearTimeout(refreshTimer);
  updateButtons();
  try {
    const content = await makeContent();
    const patch = await doc.customXml.parts.patch({ target: { id: storeId }, content });
    if (!patch.success && patch.failure.code !== 'NO_OP') throw new Error(patch.failure.code);
    const refreshed = await doc.contentControls.refreshBindings({ storeItemId: storeId });
    if (!refreshed.success) throw new Error(refreshed.failure.code);
    await readXml(saved);
    status.textContent = 'Updated ' + refreshed.updatedCount + ' linked cells.';
  } catch (error) {
    status.textContent = String(error);
  } finally {
    applying = false;
    updateButtons();
  }
}

for (const field of fields) field.addEventListener('input', updateButtons);
apply.addEventListener('click', () => void applyXml(() => xml.value));
applyShared.addEventListener('click', () => {
  const changed = new Map(fields.filter((field) => field.value !== storedValues.get(field))
    .map((field) => [field, field.value]));
  void applyXml(async () => {
    const part = await doc.customXml.parts.get({ target: { id: storeId } });
    const parsed = parseXml(part.content);
    for (const [field, value] of changed) {
      fieldNode(parsed, field).textContent = value;
    }
    return new XMLSerializer().serializeToString(parsed);
  }, changed);
});

read.addEventListener('click', async () => {
  try {
    await readXml();
    status.textContent = 'Read the current stored XML from the document.';
  } catch (error) {
    status.textContent = String(error);
  }
});
void loadChecklist();
