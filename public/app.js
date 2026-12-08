'use strict';

const XLSX = require('xlsx');
const { convertWorkbook } = require('../scripts/convert-workbook');

const form = document.querySelector('#upload-form');
const fileInput = document.querySelector('#workbook-input');
const dropZone = document.querySelector('#drop-zone');
const filePrompt = document.querySelector('#file-prompt');
const fileDetail = document.querySelector('#file-detail');
const convertButton = document.querySelector('#convert-button');
const buttonLabel = document.querySelector('#button-label');
const statusMessage = document.querySelector('#status-message');
const resultPanel = document.querySelector('#result-panel');
const htmlOutput = document.querySelector('#html-output');
const warningsPanel = document.querySelector('#warnings');
let generatedHtml = '';

function setSelectedFile(file) {
  if (!file) return;
  if (!file.name.toLowerCase().endsWith('.xlsx')) {
    showStatus('Choose an Excel workbook with the .xlsx file extension.', 'error');
    fileInput.value = '';
    convertButton.disabled = true;
    return;
  }
  if (file.size > 15 * 1024 * 1024) {
    showStatus('The workbook must be 15 MB or smaller.', 'error');
    fileInput.value = '';
    convertButton.disabled = true;
    return;
  }
  fileInput.files = createFileList(file);
  filePrompt.textContent = file.name;
  fileDetail.textContent = formatFileSize(file.size);
  dropZone.classList.add('has-file');
  convertButton.disabled = false;
  resultPanel.hidden = true;
  hideStatus();
}

function createFileList(file) {
  const files = new DataTransfer();
  files.items.add(file);
  return files.files;
}

function formatFileSize(bytes) {
  if (bytes < 1024 * 1024) return `${Math.max(1, Math.round(bytes / 1024))} KB`;
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function showStatus(message, type) {
  statusMessage.textContent = message;
  statusMessage.className = `status-message ${type}`;
  statusMessage.hidden = false;
}

function hideStatus() {
  statusMessage.hidden = true;
}

function renderWarnings(warnings) {
  warningsPanel.replaceChildren();
  if (!warnings.length) {
    warningsPanel.hidden = true;
    return;
  }
  const title = document.createElement('strong');
  title.textContent = 'A few things to review';
  const list = document.createElement('ul');
  for (const warning of warnings) {
    const item = document.createElement('li');
    item.textContent = warning;
    list.append(item);
  }
  warningsPanel.append(title, list);
  warningsPanel.hidden = false;
}

form.addEventListener('submit', async (event) => {
  event.preventDefault();
  const file = fileInput.files[0];
  if (!file) {
    showStatus('Choose your .xlsx workbook first.', 'error');
    return;
  }

  convertButton.disabled = true;
  buttonLabel.textContent = 'Building your HTML…';
  convertButton.classList.add('is-loading');
  resultPanel.hidden = true;
  showStatus('Checking your workbook and building the HTML page…', 'working');
  try {
    const workbook = XLSX.read(await file.arrayBuffer(), { type: 'array', cellText: true });
    const result = convertWorkbook(workbook);

    generatedHtml = result.html;
    htmlOutput.value = generatedHtml;
    document.querySelector('#record-count').textContent = result.summary.recordCount;
    document.querySelector('#category-count').textContent = result.summary.categoryCount;
    document.querySelector('#html-size').textContent = formatFileSize(new Blob([generatedHtml]).size);
    renderWarnings(result.summary.warnings);
    resultPanel.hidden = false;
    hideStatus();
    document.querySelector('#result-hint').textContent = result.summary.warnings.length
      ? 'Review the notes above before publishing.'
      : 'Ready to paste into your website editor.';
    resultPanel.scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (error) {
    showStatus(error.message, 'error');
  } finally {
    convertButton.disabled = fileInput.files.length === 0;
    buttonLabel.textContent = 'Generate HTML';
    convertButton.classList.remove('is-loading');
  }
});

dropZone.addEventListener('click', () => fileInput.click());
dropZone.addEventListener('keydown', (event) => {
  if (event.key === 'Enter' || event.key === ' ') {
    event.preventDefault();
    fileInput.click();
  }
});
fileInput.addEventListener('change', () => setSelectedFile(fileInput.files[0]));

for (const eventName of ['dragenter', 'dragover']) {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.add('is-dragging');
  });
}
for (const eventName of ['dragleave', 'drop']) {
  dropZone.addEventListener(eventName, (event) => {
    event.preventDefault();
    dropZone.classList.remove('is-dragging');
  });
}
dropZone.addEventListener('drop', (event) => {
  setSelectedFile(event.dataTransfer.files[0]);
});

document.querySelector('#copy-button').addEventListener('click', async () => {
  try {
    await navigator.clipboard.writeText(generatedHtml);
    document.querySelector('#copy-button').innerHTML = '<span class="button-success">✓</span> Copied';
    document.querySelector('#result-hint').textContent = 'HTML copied. Paste it into your website editor.';
    window.setTimeout(() => {
      document.querySelector('#copy-button').innerHTML = '<svg viewBox="0 0 20 20" fill="none" aria-hidden="true"><rect x="7" y="6" width="9" height="11" rx="1.5" stroke="currentColor" stroke-width="1.5"/><path d="M12 6V4.5A1.5 1.5 0 0 0 10.5 3h-5A1.5 1.5 0 0 0 4 4.5v8A1.5 1.5 0 0 0 5.5 14H7" stroke="currentColor" stroke-width="1.5"/></svg> Copy HTML';
    }, 2200);
  } catch {
    htmlOutput.focus();
    htmlOutput.select();
    showStatus('Clipboard access is unavailable. The HTML is selected so you can copy it with Ctrl+C.', 'working');
  }
});

document.querySelector('#download-button').addEventListener('click', () => {
  const url = URL.createObjectURL(new Blob([generatedHtml], { type: 'text/html;charset=utf-8' }));
  const link = document.createElement('a');
  link.href = url;
  link.download = 'internship-listings.html';
  document.body.append(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
});
