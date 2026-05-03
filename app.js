const MODEL = 'claude-sonnet-4-6';
const ANTHROPIC_URL = 'https://api.anthropic.com/v1/messages';
const SF_API_VERSION = '60.0';

const apiKeyInput = document.getElementById('apiKey');
const fileInput = document.getElementById('fileInput');
const dropZone = document.getElementById('dropZone');
const chooseFileBtn = document.getElementById('chooseFileBtn');
const previewEl = document.getElementById('preview');
const contextNotesInput = document.getElementById('contextNotes');
const analyzeBtn = document.getElementById('analyzeBtn');
const objectTypeSelect = document.getElementById('objectType');
const customObjectWrap = document.getElementById('customObjectWrap');
const customObjectNameInput = document.getElementById('customObjectName');
const customObjectExtras = document.getElementById('customObjectExtras');
const customObjectCreateOptions = document.getElementById('customObjectCreateOptions');
const customObjectLabelInput = document.getElementById('customObjectLabel');
const customObjectPluralInput = document.getElementById('customObjectPlural');
const nameFieldTypeSelect = document.getElementById('nameFieldType');
const autoNumberFormatInput = document.getElementById('autoNumberFormat');
const fieldsContainer = document.getElementById('fieldsContainer');
const fieldCardTemplate = document.getElementById('fieldCardTemplate');

apiKeyInput.value = localStorage.getItem('anthropic_api_key') || '';
apiKeyInput.addEventListener('input', () => {
  localStorage.setItem('anthropic_api_key', apiKeyInput.value);
});

let uploadedImage = null;
let uploadedExcel = null;
let uploadedFileName = null;
let lastPackageBlob = null;
let lastPackageName = 'cremanski-fields.zip';

const STANDARD_VALUE_SET_MAP = {
  'Lead.Status': 'LeadStatus',
  'Lead.Industry': 'Industry',
  'Lead.LeadSource': 'LeadSource',
  'Lead.Rating': 'Rating',
  'Lead.Salutation': 'Salutation',
  'Account.Industry': 'Industry',
  'Account.Type': 'AccountType',
  'Account.AccountSource': 'AccountSource',
  'Account.Rating': 'Rating',
  'Contact.Salutation': 'Salutation',
  'Contact.LeadSource': 'LeadSource',
  'Opportunity.StageName': 'OpportunityStage',
  'Opportunity.LeadSource': 'LeadSource',
  'Opportunity.Type': 'OpportunityType',
  'Opportunity.ForecastCategoryName': 'ForecastCategory',
  'Case.Status': 'CaseStatus',
  'Case.Origin': 'CaseOrigin',
  'Case.Priority': 'CasePriority',
  'Case.Reason': 'CaseReason',
  'Case.Type': 'CaseType',
  'Quote.Status': 'QuoteStatus',
  'Order.Status': 'OrderStatus',
  'Order.Type': 'OrderType',
};

const STANDARD_OBJECTS = ['Account', 'Contact', 'Lead', 'Opportunity', 'Quote', 'Case', 'Campaign', 'Order', 'Product2', 'Asset', 'Contract', 'Task', 'Event'];

// === File upload ===
chooseFileBtn.addEventListener('click', (e) => {
  e.stopPropagation();
  fileInput.click();
});
dropZone.addEventListener('click', (e) => {
  if (e.target.closest('#chooseFileBtn')) return;
  fileInput.click();
});
fileInput.addEventListener('change', (e) => {
  handleFile(e.target.files[0]);
  fileInput.value = '';
});
dropZone.addEventListener('dragover', (e) => {
  e.preventDefault();
  dropZone.classList.add('bg-amber-50/30', 'border-[#C9A227]');
});
dropZone.addEventListener('dragleave', () => {
  dropZone.classList.remove('bg-amber-50/30', 'border-[#C9A227]');
});
dropZone.addEventListener('drop', (e) => {
  e.preventDefault();
  dropZone.classList.remove('bg-amber-50/30', 'border-[#C9A227]');
  if (e.dataTransfer.files.length) handleFile(e.dataTransfer.files[0]);
});
document.addEventListener('paste', (e) => {
  if (!e.clipboardData) return;
  for (const item of e.clipboardData.items) {
    if (item.type.startsWith('image/')) {
      handleFile(item.getAsFile());
      e.preventDefault();
      return;
    }
  }
});

function handleFile(file) {
  if (!file) return;
  uploadedFileName = file.name;
  if (file.type.startsWith('image/')) {
    handleImage(file);
  } else if (
    /\.(xlsx|xls)$/i.test(file.name) ||
    file.type === 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' ||
    file.type === 'application/vnd.ms-excel'
  ) {
    handleExcel(file);
  } else if (/\.csv$/i.test(file.name) || file.type === 'text/csv') {
    handleCsv(file);
  } else {
    alert('Unsupported file type. Please upload an image or an Excel/CSV file.');
  }
}

function handleImage(file) {
  const reader = new FileReader();
  reader.onload = (e) => {
    const dataUrl = e.target.result;
    uploadedImage = { base64: dataUrl.split(',')[1], mediaType: file.type };
    uploadedExcel = null;
    previewEl.innerHTML = `
      <img src="${dataUrl}" class="max-w-full max-h-96 border border-slate-200 rounded shadow-sm">
      <div class="text-xs text-slate-500 mt-2">${escapeHtml(file.name)}</div>
    `;
    analyzeBtn.disabled = false;
  };
  reader.readAsDataURL(file);
}

async function handleExcel(file) {
  try {
    const buf = await file.arrayBuffer();
    const wb = XLSX.read(buf, { type: 'array' });
    const sheets = wb.SheetNames.map(name => ({
      name,
      csv: XLSX.utils.sheet_to_csv(wb.Sheets[name])
    })).filter(s => s.csv.trim().length > 0);
    if (sheets.length === 0) {
      alert('Excel file has no readable content.');
      return;
    }
    uploadedExcel = { sheets, originalTabCount: wb.SheetNames.length };
    uploadedImage = null;
    const tabsHtml = sheets.map(s => `<code class="bg-white border border-slate-200 px-1 rounded">${escapeHtml(s.name)}</code>`).join(' ');
    previewEl.innerHTML = `
      <div class="border border-slate-200 rounded p-3 bg-slate-50/50 text-sm">
        <div class="font-medium navy-text">${escapeHtml(file.name)}</div>
        <div class="text-xs text-slate-500 mt-1">${sheets.length} non-empty tab${sheets.length !== 1 ? 's' : ''}: ${tabsHtml}</div>
      </div>
    `;
    analyzeBtn.disabled = false;
  } catch (e) {
    alert(`Could not read Excel file: ${e.message}`);
  }
}

async function handleCsv(file) {
  try {
    const text = await file.text();
    const sheetName = file.name.replace(/\.csv$/i, '');
    uploadedExcel = { sheets: [{ name: sheetName, csv: text }], originalTabCount: 1 };
    uploadedImage = null;
    previewEl.innerHTML = `
      <div class="border border-slate-200 rounded p-3 bg-slate-50/50 text-sm">
        <div class="font-medium navy-text">${escapeHtml(file.name)}</div>
        <div class="text-xs text-slate-500 mt-1">CSV file</div>
      </div>
    `;
    analyzeBtn.disabled = false;
  } catch (e) {
    alert(`Could not read CSV: ${e.message}`);
  }
}

// === Object UI ===
objectTypeSelect.addEventListener('change', () => applyObjectTypeUI(objectTypeSelect.value));
document.querySelectorAll('input[name="objectExists"]').forEach(r => {
  r.addEventListener('change', refreshCustomObjectExistsUI);
});

function applyObjectTypeUI(value) {
  const isCustom = value === 'CustomObject';
  customObjectWrap.classList.toggle('hidden', !isCustom);
  customObjectExtras.classList.toggle('hidden', !isCustom);
  refreshCustomObjectExistsUI();
}

function refreshCustomObjectExistsUI() {
  const create = document.querySelector('input[name="objectExists"]:checked')?.value === 'create';
  customObjectCreateOptions.classList.toggle('hidden', !create);
}

// === Claude wrapper ===
async function callClaude(messages, maxTokens = 8192) {
  const apiKey = apiKeyInput.value.trim();
  if (!apiKey) throw new Error('Anthropic API key is missing.');
  const r = await fetch(ANTHROPIC_URL, {
    method: 'POST',
    headers: {
      'Content-Type': 'application/json',
      'x-api-key': apiKey,
      'anthropic-version': '2023-06-01',
      'anthropic-dangerous-direct-browser-access': 'true'
    },
    body: JSON.stringify({ model: MODEL, max_tokens: maxTokens, messages })
  });
  if (!r.ok) {
    const err = await r.json().catch(() => ({}));
    throw new Error(err.error?.message || `HTTP ${r.status}`);
  }
  const data = await r.json();
  return data.content[0].text;
}

function parseJsonFromText(text) {
  const cleaned = text.replace(/^```(?:json)?\s*/i, '').replace(/\s*```\s*$/i, '').trim();
  return JSON.parse(cleaned);
}

// === Extraction ===
analyzeBtn.addEventListener('click', analyzeInput);

async function analyzeInput() {
  const status = document.getElementById('status');
  document.getElementById('configSection').classList.remove('hidden');
  document.getElementById('configFields').classList.add('hidden');
  document.getElementById('warnings').innerHTML = '';
  status.innerHTML = '<span class="inline-flex items-center gap-2 text-[#C9A227]"><span class="w-2.5 h-2.5 gold-bg rounded-full animate-pulse"></span>Analyzing input...</span>';

  const userContext = contextNotesInput.value.trim();
  const promptText = buildExtractionPrompt(userContext);

  let messages;
  if (uploadedImage) {
    messages = [{
      role: 'user',
      content: [
        { type: 'image', source: { type: 'base64', media_type: uploadedImage.mediaType, data: uploadedImage.base64 } },
        { type: 'text', text: promptText }
      ]
    }];
  } else if (uploadedExcel) {
    const tabsBlock = uploadedExcel.sheets.map((s, i) =>
      `=== TAB ${i + 1}: "${s.name}" ===\n${s.csv.slice(0, 8000)}`
    ).join('\n\n');
    messages = [{ role: 'user', content: `${promptText}\n\nWORKBOOK CONTENT:\n${tabsBlock}` }];
  } else {
    alert('Upload a file first.');
    return;
  }

  try {
    const text = await callClaude(messages);
    const result = parseJsonFromText(text);
    populateConfig(result);
  } catch (e) {
    status.innerHTML = `<span class="text-red-700">Error: ${escapeHtml(e.message)}</span>`;
    console.error(e);
  }
}

function buildExtractionPrompt(userContext) {
  return `You are analyzing a Salesforce field specification — either a screenshot or one or more spreadsheet tabs from a workbook. Your job is to extract a structured field list so we can generate Salesforce metadata.

${userContext ? `USER CONTEXT (read this first, it may resolve ambiguity):\n${userContext}\n\n` : ''}EXTRACT the following:

1. **object** — the Salesforce object these fields belong to. Look at: tab name, sheet title, screenshot title, column headers, user context. Choose ONE of:
   Account, Contact, Lead, Opportunity, Quote, Case, Campaign, Order, Product2, Asset, Contract, Task, Event, CustomObject

2. **objectApiName**:
   - Standard: the API name (e.g. "Lead", "Opportunity")
   - Custom: an API name with __c suffix (e.g. "Implementation__c") — make a sensible guess from context

3. **isCustomObject**: true/false

4. **customObject** (only if isCustomObject):
   - apiName: e.g. "Implementation__c"
   - label: e.g. "Implementation"
   - pluralLabel: e.g. "Implementations"

5. **usedTab** (Excel only — null for image): the EXACT name of the tab you read fields from. If multiple tabs are present, pick the FIRST one whose content looks like a field specification (headers like "Field Name", "Type", "Description", or rows that clearly describe Salesforce fields). Skip tabs that look like notes, instructions, or summaries.

6. **warnings**: array of strings about anything ambiguous (e.g. "Workbook had 3 tabs, used 'Lead Fields' because the others looked like notes").

7. **fields** — every field listed. For each field return:
   - "label": the human label (no type indicator in parentheses)
   - "apiName":
     - If it maps to a STANDARD Salesforce field on the chosen object, use the STANDARD API name (no __c).
       Examples for **Lead**: FirstName, LastName, Company, Email, Phone, Status, Industry, LeadSource, Rating, AnnualRevenue, NumberOfEmployees, Title, Salutation, Description, Website, Street, City, State, Country, PostalCode.
       Examples for **Account**: Name, Type, Industry, AnnualRevenue, NumberOfEmployees, Phone, Website, BillingStreet, BillingCity, Description, AccountSource, OwnerId, Rating, ParentId.
       Examples for **Opportunity**: Name, Amount, CloseDate, StageName, Probability, Type, LeadSource, Description, NextStep, AccountId, ForecastCategoryName.
       Examples for **Contact**: FirstName, LastName, Email, Phone, Title, Department, MailingStreet, AccountId, Salutation, LeadSource.
       Examples for **Quote**: Name, Status, ExpirationDate, Discount, GrandTotal, Description, OpportunityId.
       Examples for **Case**: Subject, Status, Origin, Priority, Reason, Type, Description, AccountId, ContactId.
     - Otherwise use a CUSTOM API name with __c suffix (replace spaces with _, strip special chars, max 40 chars).
   - "isStandard": true if this is a STANDARD field on the chosen object; false otherwise
   - "type": one of text, longtextarea, richtext, picklist, multipicklist, checkbox, number, currency, percent, date, datetime, time, email, phone, url, lookup, masterdetail, formula, autonumber
   - "values": array of strings (only for picklist/multipicklist — pull from the input verbatim if listed inline like "Dropdown: A / B / C")
   - "restricted": true/false (only for picklist/multipicklist; default false)
   - "default": string (the default value, if specified — otherwise omit)
   - "length": number (text/longtextarea/richtext)
   - "visibleLines": number (longtextarea/richtext)
   - "precision": number (number/currency/percent — total digits; default 18 for number/currency, 5 for percent)
   - "scale": number (decimals; default 0 for number, 2 for currency/percent)
   - "formula": string (formula type only — the actual formula expression)
   - "formulaReturnType": "Text" | "Number" | "Currency" | "Percent" | "Date" | "DateTime" | "Checkbox" | "Time"
   - "formulaTreatBlanksAs": "BlankAsBlank" | "BlankAsZero"
   - "referenceTo": object API name (lookup/masterdetail — e.g. "Account")
   - "deleteConstraint": "SetNull" | "Restrict" | "Cascade" (lookup only)
   - "displayFormat": string (autonumber, e.g. "INV-{0000}")
   - "startingNumber": number (autonumber)
   - "description": optional one-line description

NOTES:
- Do NOT mark a field as "required" — required is a page-layout decision and we don't generate it.
- Infer types intelligently from labels and any hints in parentheses or extra columns ("Picklist", "Number", "Lookup to Account", "Formula (Text)", etc.).
- For picklists, list every value verbatim if shown.
- If a column or annotation says "Standard" or "Existing" treat the field as standard.
- If the input is a screenshot of Field Builder, Object Manager, or a similar UI, read each row carefully.

Return ONLY valid JSON, no markdown fences, no commentary:
{
  "object": "Lead",
  "objectApiName": "Lead",
  "isCustomObject": false,
  "customObject": null,
  "usedTab": "Lead Fields",
  "warnings": [],
  "fields": [
    { "label": "Industry", "apiName": "Industry", "isStandard": true, "type": "picklist", "values": ["Tech", "Finance"] }
  ]
}`;
}

// === Populate config ===
function populateConfig(result) {
  const status = document.getElementById('status');
  status.innerHTML = '<span class="inline-flex items-center gap-2 text-emerald-700"><span class="w-2.5 h-2.5 bg-emerald-600 rounded-full"></span>Analysis complete. Edit below as needed.</span>';
  document.getElementById('configFields').classList.remove('hidden');

  const warningsEl = document.getElementById('warnings');
  const allWarnings = [...(result.warnings || [])];
  if (uploadedExcel && uploadedExcel.sheets.length > 1 && result.usedTab) {
    allWarnings.unshift(`Workbook has multiple tabs — used <code class="bg-white border border-slate-200 px-1 rounded">${escapeHtml(result.usedTab)}</code>.`);
  }
  if (allWarnings.length) {
    warningsEl.innerHTML = `
      <div class="bg-amber-50 border border-amber-200 rounded p-3 text-xs text-amber-900">
        <strong>Notes:</strong>
        <ul class="list-disc ml-5 mt-1">${allWarnings.map(w => `<li>${w}</li>`).join('')}</ul>
      </div>
    `;
  }

  if (result.isCustomObject || !STANDARD_OBJECTS.includes(result.object)) {
    objectTypeSelect.value = 'CustomObject';
    if (result.customObject) {
      customObjectNameInput.value = result.customObject.apiName || result.objectApiName || '';
      customObjectLabelInput.value = result.customObject.label || '';
      customObjectPluralInput.value = result.customObject.pluralLabel || '';
    } else {
      customObjectNameInput.value = result.objectApiName || '';
    }
  } else {
    objectTypeSelect.value = result.object;
  }
  applyObjectTypeUI(objectTypeSelect.value);

  fieldsContainer.innerHTML = '';
  for (const f of (result.fields || [])) {
    addFieldCard(f);
  }
}

// === Field cards ===
document.getElementById('addFieldBtn').addEventListener('click', () => {
  addFieldCard({ label: '', apiName: '', type: 'text', isStandard: false });
});

function addFieldCard(field) {
  const node = fieldCardTemplate.content.firstElementChild.cloneNode(true);

  const labelInput = node.querySelector('.field-label');
  const apiInput = node.querySelector('.field-api');
  const typeSelect = node.querySelector('.field-type');
  const standardCheckbox = node.querySelector('.field-standard');
  const standardHint = node.querySelector('.field-standard-hint');
  const descriptionInput = node.querySelector('.field-description');

  labelInput.value = field.label || '';
  apiInput.value = field.apiName || (field.label ? toApiName(field.label) : '');
  typeSelect.value = field.type || 'text';
  standardCheckbox.checked = !!field.isStandard;
  descriptionInput.value = field.description || '';
  standardHint.classList.toggle('hidden', !standardCheckbox.checked);

  apiInput.dataset.auto = field.apiName ? 'false' : 'true';
  apiInput.addEventListener('input', () => apiInput.dataset.auto = 'false');
  labelInput.addEventListener('input', () => {
    if (apiInput.dataset.auto === 'true') {
      apiInput.value = labelInput.value ? toApiName(labelInput.value) : '';
    }
  });
  typeSelect.addEventListener('change', () => applyFieldConfig(node, { type: typeSelect.value }));
  standardCheckbox.addEventListener('change', () => {
    standardHint.classList.toggle('hidden', !standardCheckbox.checked);
  });
  node.querySelector('.remove-field').addEventListener('click', () => node.remove());

  applyFieldConfig(node, field);
  fieldsContainer.appendChild(node);
}

function applyFieldConfig(node, field) {
  const type = (field.type || node.querySelector('.field-type').value || 'text').toLowerCase();
  node.querySelectorAll('[class*="field-config-"]').forEach(el => el.classList.add('hidden'));

  const setVal = (sel, val) => {
    if (val == null) return;
    const el = node.querySelector(sel);
    if (el) el.value = val;
  };

  switch (type) {
    case 'text':
      node.querySelector('.field-config-text').classList.remove('hidden');
      setVal('.field-length', field.length);
      setVal('.field-config-text .field-default', field.default);
      break;
    case 'longtextarea':
      node.querySelector('.field-config-longtext').classList.remove('hidden');
      setVal('.field-length-long', field.length);
      setVal('.field-visible-lines', field.visibleLines != null ? field.visibleLines : 3);
      break;
    case 'richtext':
      node.querySelector('.field-config-longtext').classList.remove('hidden');
      setVal('.field-length-long', field.length);
      setVal('.field-visible-lines', field.visibleLines != null ? field.visibleLines : 25);
      break;
    case 'picklist':
    case 'multipicklist':
      node.querySelector('.field-config-picklist').classList.remove('hidden');
      if (Array.isArray(field.values)) setVal('.field-values', field.values.join('\n'));
      setVal('.field-config-picklist .field-default', field.default);
      if (field.restricted != null) setVal('.field-restricted', String(field.restricted));
      break;
    case 'checkbox':
      node.querySelector('.field-config-checkbox').classList.remove('hidden');
      if (field.default != null) setVal('.field-default-checkbox', String(field.default));
      break;
    case 'number':
      node.querySelector('.field-config-number').classList.remove('hidden');
      setVal('.field-precision', field.precision != null ? field.precision : 18);
      setVal('.field-scale', field.scale != null ? field.scale : 0);
      setVal('.field-config-number .field-default', field.default);
      break;
    case 'currency':
      node.querySelector('.field-config-number').classList.remove('hidden');
      setVal('.field-precision', field.precision != null ? field.precision : 18);
      setVal('.field-scale', field.scale != null ? field.scale : 2);
      setVal('.field-config-number .field-default', field.default);
      break;
    case 'percent':
      node.querySelector('.field-config-number').classList.remove('hidden');
      setVal('.field-precision', field.precision != null ? field.precision : 5);
      setVal('.field-scale', field.scale != null ? field.scale : 2);
      setVal('.field-config-number .field-default', field.default);
      break;
    case 'date':
    case 'datetime':
    case 'time':
    case 'email':
    case 'phone':
    case 'url':
      node.querySelector('.field-config-default-only').classList.remove('hidden');
      setVal('.field-config-default-only .field-default', field.default);
      break;
    case 'lookup': {
      const block = node.querySelector('.field-config-lookup');
      block.classList.remove('hidden');
      block.querySelector('.field-delete-constraint-wrap').classList.remove('hidden');
      setVal('.field-reference', field.referenceTo);
      if (field.deleteConstraint) setVal('.field-delete-constraint', field.deleteConstraint);
      break;
    }
    case 'masterdetail': {
      const block = node.querySelector('.field-config-lookup');
      block.classList.remove('hidden');
      block.querySelector('.field-delete-constraint-wrap').classList.add('hidden');
      setVal('.field-reference', field.referenceTo);
      break;
    }
    case 'formula':
      node.querySelector('.field-config-formula').classList.remove('hidden');
      setVal('.field-formula', field.formula);
      if (field.formulaReturnType) setVal('.field-formula-return', field.formulaReturnType);
      if (field.formulaTreatBlanksAs) setVal('.field-formula-blanks', field.formulaTreatBlanksAs);
      break;
    case 'autonumber':
      node.querySelector('.field-config-autonumber').classList.remove('hidden');
      setVal('.field-display-format', field.displayFormat);
      setVal('.field-starting-number', field.startingNumber != null ? field.startingNumber : 1);
      break;
  }
}

// === Helpers ===
function escapeHtml(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' })[c]);
}
function escapeXml(s) {
  return String(s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&apos;' })[c]);
}
function toApiName(label) {
  return label
    .replace(/\([^)]*\)/g, '')
    .replace(/[^a-zA-Z0-9 ]/g, '')
    .trim()
    .replace(/\s+/g, '_') + '__c';
}
function parseValueLines(s) {
  return (s || '').split('\n').map(v => v.trim()).filter(Boolean);
}

// === Read config ===
function readConfigFromUI() {
  const objectType = objectTypeSelect.value;
  const isCustom = objectType === 'CustomObject';
  let objectApiName, objectExists = true, customLabel, customPlural, nameFieldType, autoNumberFormat;

  if (isCustom) {
    objectApiName = customObjectNameInput.value.trim() || 'CustomObject__c';
    if (!objectApiName.endsWith('__c')) objectApiName += '__c';
    objectExists = document.querySelector('input[name="objectExists"]:checked')?.value === 'exists';
    if (!objectExists) {
      customLabel = customObjectLabelInput.value.trim() || objectApiName.replace(/__c$/, '').replace(/_/g, ' ');
      customPlural = customObjectPluralInput.value.trim() || customLabel + 's';
      nameFieldType = nameFieldTypeSelect.value;
      autoNumberFormat = autoNumberFormatInput.value.trim() || 'A-{0000}';
    }
  } else {
    objectApiName = objectType;
  }

  const fields = [];
  for (const node of fieldsContainer.querySelectorAll('.field-card')) {
    const f = readFieldFromCard(node);
    if (!f.label || !f.apiName) continue;
    fields.push(f);
  }

  return { objectType, objectApiName, isCustom, objectExists, customLabel, customPlural, nameFieldType, autoNumberFormat, fields };
}

function readFieldFromCard(node) {
  const type = node.querySelector('.field-type').value;
  const f = {
    label: node.querySelector('.field-label').value.trim(),
    apiName: node.querySelector('.field-api').value.trim(),
    type,
    isStandard: node.querySelector('.field-standard').checked,
    description: node.querySelector('.field-description').value.trim()
  };

  switch (type) {
    case 'text':
      f.length = parseInt(node.querySelector('.field-length').value, 10) || 255;
      f.default = node.querySelector('.field-config-text .field-default').value.trim();
      break;
    case 'longtextarea':
    case 'richtext':
      f.length = parseInt(node.querySelector('.field-length-long').value, 10) || 32768;
      f.visibleLines = parseInt(node.querySelector('.field-visible-lines').value, 10) || (type === 'richtext' ? 25 : 3);
      break;
    case 'picklist':
    case 'multipicklist':
      f.values = parseValueLines(node.querySelector('.field-values').value);
      f.default = node.querySelector('.field-config-picklist .field-default').value.trim();
      f.restricted = node.querySelector('.field-restricted').value === 'true';
      break;
    case 'checkbox':
      f.default = node.querySelector('.field-default-checkbox').value === 'true';
      break;
    case 'number':
      f.precision = parseInt(node.querySelector('.field-precision').value, 10) || 18;
      f.scale = parseInt(node.querySelector('.field-scale').value, 10) || 0;
      f.default = node.querySelector('.field-config-number .field-default').value.trim();
      break;
    case 'currency':
      f.precision = parseInt(node.querySelector('.field-precision').value, 10) || 18;
      f.scale = parseInt(node.querySelector('.field-scale').value, 10) || 2;
      f.default = node.querySelector('.field-config-number .field-default').value.trim();
      break;
    case 'percent':
      f.precision = parseInt(node.querySelector('.field-precision').value, 10) || 5;
      f.scale = parseInt(node.querySelector('.field-scale').value, 10) || 2;
      f.default = node.querySelector('.field-config-number .field-default').value.trim();
      break;
    case 'date':
    case 'datetime':
    case 'time':
    case 'email':
    case 'phone':
    case 'url':
      f.default = node.querySelector('.field-config-default-only .field-default').value.trim();
      break;
    case 'lookup':
      f.referenceTo = node.querySelector('.field-reference').value.trim() || 'Account';
      f.deleteConstraint = node.querySelector('.field-delete-constraint').value;
      break;
    case 'masterdetail':
      f.referenceTo = node.querySelector('.field-reference').value.trim() || 'Account';
      break;
    case 'formula':
      f.formula = node.querySelector('.field-formula').value.trim();
      f.formulaReturnType = node.querySelector('.field-formula-return').value;
      f.formulaTreatBlanksAs = node.querySelector('.field-formula-blanks').value;
      break;
    case 'autonumber':
      f.displayFormat = node.querySelector('.field-display-format').value.trim() || 'A-{0000}';
      f.startingNumber = parseInt(node.querySelector('.field-starting-number').value, 10) || 1;
      break;
  }
  return f;
}

// === Field XML ===
function fieldXml(field) {
  const t = field.type;
  const desc = field.description ? `\n        <description>${escapeXml(field.description)}</description>` : '';
  const head = `        <fullName>${escapeXml(field.apiName)}</fullName>
        <externalId>false</externalId>
        <label>${escapeXml(field.label)}</label>${desc}
        <required>false</required>
        <trackTrending>false</trackTrending>`;

  const buildPicklistValueSet = (values, restricted, defaultValue) => {
    const list = values.length ? values : ['Option 1', 'Option 2'];
    const items = list.map((v, i) => {
      const isDefault = defaultValue ? v === defaultValue : i === 0;
      return `                <value><fullName>${escapeXml(v)}</fullName><default>${isDefault ? 'true' : 'false'}</default><label>${escapeXml(v)}</label></value>`;
    }).join('\n');
    return `        <valueSet>
            <restricted>${restricted ? 'true' : 'false'}</restricted>
            <valueSetDefinition>
                <sorted>false</sorted>
${items}
            </valueSetDefinition>
        </valueSet>`;
  };

  switch (t) {
    case 'text':
      return `    <fields>
${head}
        <length>${field.length || 255}</length>
        <type>Text</type>
        <unique>false</unique>${field.default ? `\n        <defaultValue>${escapeXml(`"${field.default}"`)}</defaultValue>` : ''}
    </fields>`;
    case 'longtextarea':
      return `    <fields>
${head}
        <length>${field.length || 32768}</length>
        <type>LongTextArea</type>
        <visibleLines>${field.visibleLines || 3}</visibleLines>
    </fields>`;
    case 'richtext':
      return `    <fields>
${head}
        <length>${field.length || 32768}</length>
        <type>Html</type>
        <visibleLines>${field.visibleLines || 25}</visibleLines>
    </fields>`;
    case 'picklist':
      return `    <fields>
${head}
        <type>Picklist</type>
${buildPicklistValueSet(field.values || [], field.restricted, field.default)}
    </fields>`;
    case 'multipicklist':
      return `    <fields>
${head}
        <type>MultiselectPicklist</type>
        <visibleLines>4</visibleLines>
${buildPicklistValueSet(field.values || [], field.restricted, field.default)}
    </fields>`;
    case 'checkbox':
      return `    <fields>
        <fullName>${escapeXml(field.apiName)}</fullName>
        <defaultValue>${field.default ? 'true' : 'false'}</defaultValue>
        <externalId>false</externalId>
        <label>${escapeXml(field.label)}</label>${desc}
        <trackTrending>false</trackTrending>
        <type>Checkbox</type>
    </fields>`;
    case 'number':
      return `    <fields>
${head}
        <precision>${field.precision || 18}</precision>
        <scale>${field.scale || 0}</scale>
        <type>Number</type>
        <unique>false</unique>${field.default ? `\n        <defaultValue>${escapeXml(field.default)}</defaultValue>` : ''}
    </fields>`;
    case 'currency':
      return `    <fields>
${head}
        <precision>${field.precision || 18}</precision>
        <scale>${field.scale || 2}</scale>
        <type>Currency</type>${field.default ? `\n        <defaultValue>${escapeXml(field.default)}</defaultValue>` : ''}
    </fields>`;
    case 'percent':
      return `    <fields>
${head}
        <precision>${field.precision || 5}</precision>
        <scale>${field.scale || 2}</scale>
        <type>Percent</type>${field.default ? `\n        <defaultValue>${escapeXml(field.default)}</defaultValue>` : ''}
    </fields>`;
    case 'date':
      return `    <fields>
${head}
        <type>Date</type>${field.default ? `\n        <defaultValue>${escapeXml(field.default)}</defaultValue>` : ''}
    </fields>`;
    case 'datetime':
      return `    <fields>
${head}
        <type>DateTime</type>${field.default ? `\n        <defaultValue>${escapeXml(field.default)}</defaultValue>` : ''}
    </fields>`;
    case 'time':
      return `    <fields>
${head}
        <type>Time</type>
    </fields>`;
    case 'email':
      return `    <fields>
${head}
        <type>Email</type>
        <unique>false</unique>${field.default ? `\n        <defaultValue>${escapeXml(`"${field.default}"`)}</defaultValue>` : ''}
    </fields>`;
    case 'phone':
      return `    <fields>
${head}
        <type>Phone</type>${field.default ? `\n        <defaultValue>${escapeXml(`"${field.default}"`)}</defaultValue>` : ''}
    </fields>`;
    case 'url':
      return `    <fields>
${head}
        <type>Url</type>${field.default ? `\n        <defaultValue>${escapeXml(`"${field.default}"`)}</defaultValue>` : ''}
    </fields>`;
    case 'lookup': {
      const ref = field.referenceTo || 'Account';
      const relName = field.apiName.replace(/__c$/, '');
      return `    <fields>
        <fullName>${escapeXml(field.apiName)}</fullName>
        <deleteConstraint>${field.deleteConstraint || 'SetNull'}</deleteConstraint>
        <externalId>false</externalId>
        <label>${escapeXml(field.label)}</label>${desc}
        <referenceTo>${escapeXml(ref)}</referenceTo>
        <relationshipLabel>${escapeXml(field.label)}</relationshipLabel>
        <relationshipName>${escapeXml(relName)}</relationshipName>
        <required>false</required>
        <trackTrending>false</trackTrending>
        <type>Lookup</type>
    </fields>`;
    }
    case 'masterdetail': {
      const ref = field.referenceTo || 'Account';
      const relName = field.apiName.replace(/__c$/, '');
      return `    <fields>
        <fullName>${escapeXml(field.apiName)}</fullName>
        <externalId>false</externalId>
        <label>${escapeXml(field.label)}</label>${desc}
        <referenceTo>${escapeXml(ref)}</referenceTo>
        <relationshipLabel>${escapeXml(field.label)}</relationshipLabel>
        <relationshipName>${escapeXml(relName)}</relationshipName>
        <reparentableMasterDetail>false</reparentableMasterDetail>
        <trackTrending>false</trackTrending>
        <type>MasterDetail</type>
        <writeRequiresMasterRead>false</writeRequiresMasterRead>
    </fields>`;
    }
    case 'formula': {
      const returnType = field.formulaReturnType || 'Text';
      const blanks = field.formulaTreatBlanksAs || 'BlankAsBlank';
      return `    <fields>
        <fullName>${escapeXml(field.apiName)}</fullName>
        <externalId>false</externalId>
        <formula>${escapeXml(field.formula || '')}</formula>
        <formulaTreatBlanksAs>${blanks}</formulaTreatBlanksAs>
        <label>${escapeXml(field.label)}</label>${desc}
        <required>false</required>
        <trackTrending>false</trackTrending>
        <type>${returnType}</type>
    </fields>`;
    }
    case 'autonumber':
      return `    <fields>
        <fullName>${escapeXml(field.apiName)}</fullName>
        <displayFormat>${escapeXml(field.displayFormat || 'A-{0000}')}</displayFormat>
        <externalId>false</externalId>
        <label>${escapeXml(field.label)}</label>${desc}
        <trackTrending>false</trackTrending>
        <type>AutoNumber</type>
    </fields>`;
    default:
      return `    <fields>
${head}
        <length>255</length>
        <type>Text</type>
        <unique>false</unique>
    </fields>`;
  }
}

// === StandardValueSets ===
function buildStandardValueSetXml(svsName, values) {
  if (svsName === 'LeadStatus') return buildLeadStatusSvs(values);
  if (svsName === 'OpportunityStage') return buildOpportunityStageSvs(values);
  if (svsName === 'CaseStatus') return buildCaseStatusSvs(values);
  const items = values.map(v => `    <standardValue>
        <fullName>${escapeXml(v)}</fullName>
    </standardValue>`).join('\n');
  return `<?xml version="1.0" encoding="UTF-8"?>
<StandardValueSet xmlns="http://soap.sforce.com/2006/04/metadata">
    <sorted>false</sorted>
${items}
</StandardValueSet>
`;
}

function buildLeadStatusSvs(values) {
  const items = values.map((v, i) => {
    const converted = i === values.length - 1;
    return `    <standardValue>
        <fullName>${escapeXml(v)}</fullName>
        <converted>${converted}</converted>
        <reviewed>false</reviewed>
    </standardValue>`;
  }).join('\n');
  return `<?xml version="1.0" encoding="UTF-8"?>
<StandardValueSet xmlns="http://soap.sforce.com/2006/04/metadata">
    <sorted>false</sorted>
${items}
</StandardValueSet>
`;
}

function buildOpportunityStageSvs(values) {
  const closedWonRegex = /closed\s*won|^won$/i;
  const closedLostRegex = /closed\s*lost|^lost$/i;
  const nonClosed = values.filter(v => !closedWonRegex.test(v) && !closedLostRegex.test(v));
  const probabilityFor = (name) => {
    if (closedWonRegex.test(name)) return 100;
    if (closedLostRegex.test(name)) return 0;
    const i = nonClosed.indexOf(name);
    const total = nonClosed.length;
    return Math.round(10 + (i / Math.max(total - 1, 1)) * 80);
  };
  const items = values.map(v => {
    const isWon = closedWonRegex.test(v);
    const isLost = closedLostRegex.test(v);
    const closed = isWon || isLost;
    const forecast = isWon ? 'Closed' : isLost ? 'Omitted' : 'Pipeline';
    return `    <standardValue>
        <fullName>${escapeXml(v)}</fullName>
        <closed>${closed}</closed>
        <forecastCategory>${forecast}</forecastCategory>
        <probability>${probabilityFor(v)}</probability>
        <won>${isWon}</won>
    </standardValue>`;
  }).join('\n');
  return `<?xml version="1.0" encoding="UTF-8"?>
<StandardValueSet xmlns="http://soap.sforce.com/2006/04/metadata">
    <sorted>false</sorted>
${items}
</StandardValueSet>
`;
}

function buildCaseStatusSvs(values) {
  const closedRegex = /^closed/i;
  const items = values.map(v => `    <standardValue>
        <fullName>${escapeXml(v)}</fullName>
        <closed>${closedRegex.test(v)}</closed>
    </standardValue>`).join('\n');
  return `<?xml version="1.0" encoding="UTF-8"?>
<StandardValueSet xmlns="http://soap.sforce.com/2006/04/metadata">
    <sorted>false</sorted>
${items}
</StandardValueSet>
`;
}

// === Build package ===
function buildPackage(config) {
  const { objectType, objectApiName, isCustom, objectExists, customLabel, customPlural, nameFieldType, autoNumberFormat, fields } = config;

  const customFields = [];
  const standardValueSets = [];
  const skippedStandard = [];
  const unmappedStandardPicklists = [];
  const seen = new Set();
  const seenSvs = new Set();

  for (const f of fields) {
    if (seen.has(f.apiName)) continue;
    seen.add(f.apiName);

    if (f.isStandard) {
      if (f.type === 'picklist' || f.type === 'multipicklist') {
        const svsKey = `${objectType}.${f.apiName}`;
        const svsName = STANDARD_VALUE_SET_MAP[svsKey];
        if (svsName && (f.values || []).length) {
          if (!seenSvs.has(svsName)) {
            seenSvs.add(svsName);
            standardValueSets.push({ name: svsName, values: f.values });
          }
        } else if (svsName) {
          unmappedStandardPicklists.push(`${f.apiName} (no values provided)`);
        } else {
          unmappedStandardPicklists.push(f.apiName);
        }
      } else {
        skippedStandard.push(f.apiName);
      }
    } else {
      customFields.push(f);
    }
  }

  const fieldsXml = customFields.map(fieldXml).join('\n');
  let objectXml;
  if (isCustom && !objectExists) {
    const niceLabel = customLabel || objectApiName.replace(/__c$/, '').replace(/_/g, ' ');
    const niceName = nameFieldType === 'AutoNumber'
      ? `    <nameField>
        <displayFormat>${escapeXml(autoNumberFormat || 'A-{0000}')}</displayFormat>
        <label>${escapeXml(niceLabel)} Name</label>
        <type>AutoNumber</type>
    </nameField>`
      : `    <nameField>
        <label>${escapeXml(niceLabel)} Name</label>
        <type>Text</type>
    </nameField>`;
    objectXml = `<?xml version="1.0" encoding="UTF-8"?>
<CustomObject xmlns="http://soap.sforce.com/2006/04/metadata">
    <deploymentStatus>Deployed</deploymentStatus>
    <description>Generated by Cremanski Superbuilder</description>
    <enableActivities>true</enableActivities>
    <enableHistory>true</enableHistory>
    <enableReports>true</enableReports>
    <enableSearch>true</enableSearch>
    <label>${escapeXml(niceLabel)}</label>
${niceName}
    <pluralLabel>${escapeXml(customPlural || niceLabel + 's')}</pluralLabel>
    <sharingModel>ReadWrite</sharingModel>
${fieldsXml}
</CustomObject>
`;
  } else {
    objectXml = `<?xml version="1.0" encoding="UTF-8"?>
<CustomObject xmlns="http://soap.sforce.com/2006/04/metadata">
${fieldsXml}
</CustomObject>
`;
  }

  const fieldMembers = customFields.map(f => `        <members>${escapeXml(objectApiName)}.${escapeXml(f.apiName)}</members>`).join('\n');
  const svsMembers = standardValueSets.map(s => `        <members>${escapeXml(s.name)}</members>`).join('\n');

  let typesBlocks = '';
  if (isCustom && !objectExists) {
    typesBlocks += `    <types>
        <members>${escapeXml(objectApiName)}</members>
        <name>CustomObject</name>
    </types>
`;
  }
  if (customFields.length) {
    typesBlocks += `    <types>
${fieldMembers}
        <name>CustomField</name>
    </types>
`;
  }
  if (standardValueSets.length) {
    typesBlocks += `    <types>
${svsMembers}
        <name>StandardValueSet</name>
    </types>
`;
  }

  const packageXml = `<?xml version="1.0" encoding="UTF-8"?>
<Package xmlns="http://soap.sforce.com/2006/04/metadata">
${typesBlocks}    <version>${SF_API_VERSION}</version>
</Package>
`;

  return {
    objectXml,
    objectFile: `objects/${objectApiName}.object`,
    packageXml,
    standardValueSets: standardValueSets.map(s => ({
      name: s.name,
      file: `standardValueSets/${s.name}.standardValueSet`,
      xml: buildStandardValueSetXml(s.name, s.values)
    })),
    fieldCount: customFields.length,
    svsCount: standardValueSets.length,
    skippedStandard,
    unmappedStandardPicklists,
    objectGenerated: isCustom && !objectExists
  };
}

async function buildPackageZip(config) {
  const built = buildPackage(config);
  const zip = new JSZip();
  zip.file('package.xml', built.packageXml);
  zip.file(built.objectFile, built.objectXml);
  for (const svs of built.standardValueSets) {
    zip.file(svs.file, svs.xml);
  }
  const blob = await zip.generateAsync({ type: 'blob' });
  return { blob, ...built };
}

// === Generate ===
document.getElementById('generateBtn').addEventListener('click', async () => {
  const config = readConfigFromUI();
  if (config.fields.length === 0) {
    alert('Add at least one field.');
    return;
  }
  const btn = document.getElementById('generateBtn');
  const original = btn.textContent;
  btn.disabled = true;
  btn.textContent = 'Building package...';
  btn.classList.add('opacity-60', 'cursor-not-allowed');
  try {
    const built = await buildPackageZip(config);
    lastPackageBlob = built.blob;
    const baseName = config.objectApiName.toLowerCase().replace(/__c$/, '').replace(/[^a-z0-9]+/g, '-');
    lastPackageName = `cremanski-${baseName}-fields.zip`;
    showInstallSection(built, config.objectApiName);
  } catch (e) {
    alert(`Build failed: ${e.message}`);
    console.error(e);
  } finally {
    btn.disabled = false;
    btn.textContent = original;
    btn.classList.remove('opacity-60', 'cursor-not-allowed');
  }
});

function showInstallSection(built, objectApiName) {
  const section = document.getElementById('installSection');
  section.classList.remove('hidden');
  document.getElementById('packageFilename').textContent = lastPackageName;

  const parts = [];
  if (built.objectGenerated) parts.push(`new ${objectApiName} object`);
  if (built.fieldCount) parts.push(`${built.fieldCount} field${built.fieldCount !== 1 ? 's' : ''}`);
  if (built.svsCount) parts.push(`${built.svsCount} standard value set${built.svsCount !== 1 ? 's' : ''}`);
  let summary = (parts.join(' + ') || 'empty package') + (built.objectGenerated ? '' : ` on ${objectApiName}`);
  const notes = [];
  if (built.skippedStandard.length) {
    notes.push(`Skipped ${built.skippedStandard.length} standard non-picklist field${built.skippedStandard.length !== 1 ? 's' : ''} (no metadata needed): ${built.skippedStandard.join(', ')}`);
  }
  if (built.unmappedStandardPicklists.length) {
    notes.push(`Unmapped standard picklists: ${built.unmappedStandardPicklists.join(', ')} — add values manually in Setup`);
  }
  if (notes.length) summary += '. ' + notes.join('. ');
  document.getElementById('packageSummary').textContent = summary;

  const dirName = lastPackageName.replace(/\.zip$/, '');
  document.getElementById('sfdxSandbox').textContent =
`# Authenticate to your sandbox (once)
sf org login web -r https://test.salesforce.com -a my-sandbox

# Unzip the downloaded file, then deploy:
sf project deploy start --metadata-dir ${dirName} -o my-sandbox`;

  document.getElementById('sfdxProd').textContent =
`# Authenticate to production (once)
sf org login web -r https://login.salesforce.com -a my-prod

# Always validate first:
sf project deploy validate --metadata-dir ${dirName} -o my-prod

# Then deploy:
sf project deploy start --metadata-dir ${dirName} -o my-prod`;

  section.scrollIntoView({ behavior: 'smooth', block: 'start' });
}

document.getElementById('downloadPackageBtn').addEventListener('click', () => {
  if (!lastPackageBlob) return;
  const url = URL.createObjectURL(lastPackageBlob);
  const a = document.createElement('a');
  a.href = url;
  a.download = lastPackageName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  URL.revokeObjectURL(url);
});
