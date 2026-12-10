'use strict';

const XLSX = require('xlsx');
const { convertWorkbook } = require('../scripts/convert-workbook');
const { applySubmissions, parseSubmission } = require('../scripts/submission-import');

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

const submissionFileInput = document.querySelector('#submission-workbook');
const submissionTemplate = document.querySelector('#submission-template');
const submissionEmail = document.querySelector('#submission-email');
const queueSubmissionButton = document.querySelector('#queue-submission-button');
const processSubmissionsButton = document.querySelector('#process-submissions-button');
const submissionQueueList = document.querySelector('#submission-queue');
const submissionQueueCount = document.querySelector('#submission-queue-count');
const submissionStatus = document.querySelector('#submission-status');
const submissionResult = document.querySelector('#submission-result');
const submissionHtmlOutput = document.querySelector('#submission-html-output');
const templateGuidance = document.querySelector('#template-guidance');
let queuedSubmissions = [];
let workingSubmissionWorkbook = null;
let submissionWorkbookBytes = null;
let submissionHtml = '';

const templateExamples = {
  community: {
    subject: 'Community Partner Interest Form',
    example: `Your Name
   Zoie Arnold

Business Name
   Nadia LLC

Contact Information
   nadiabehavior@gmail.com

Major Interest Areas (choose all that apply)
   Family and Consumer Studies
   Psychology
   Sociology

Do you already have an internship and/or project in mind?
   Yes

Please describe your project: what will the student be doing, who will supervise the work, paid/u...
   Behavior Support Intern (Unpaid Internship) Nadia | nadiabehavior.com ...`,
    note: 'Copy the email body starting at “Your Name”; leave out the subject, sender, and email signature.'
  },
  update: {
    subject: 'Submission Received for UU - CSBS - Internships - Internship Update Form',
    example: `Contact Information
Name
Dani Rodriguez
Phone Number
801-880-8132
Email Address
dani.rodriguez@thrivesot.org
Internship Information
Do you need to update information on your internship posting?
Yes
Description
Employer: Community Cooperative Nature School (CCNS)
Position: Early Childhood Education Intern

Internship: The intern will assist the lead teacher...

To Apply: Send resume and cover letter to director@ccnsslc.com
Compensation
Unpaid
Time Commitment
6-15
Availability
Semester or School Year
Attachments: CCNS Internship Job Description (1).pdf ...`,
    note: 'Copy the form answers from “Contact Information” through the last answer. Select Yes/No from the update question.'
  },
  database: {
    subject: 'Internship Database',
    example: `Q3. Organization Name
Utah Foundation
Q4. Organization Website
utahfoundation.org
Q5. Contact First Name
Christopher
Q6. Contact Last Name
Collard
Q7. Contact Email
christopher@utahfoundation.org
Q8. Would your organization like to be listed in our internship host database?
- Yes, add or maintain our listing
Q10. Link to website with internship or organization information
https://www.utahfoundation.org/internships/
Q11. For which semesters does your organization plan on hosting internships?
- Fall (August to December)
- Spring (January to April)
- Summer (May to July)`,
    note: 'Copy the body starting at Q3 (or the first question present) through the final answer. A “No, please remove” answer requests removal.'
  }
};

function renderTemplateGuidance() {
  const example = templateExamples[submissionTemplate.value];
  templateGuidance.replaceChildren();
  const subject = document.createElement('p');
  const subjectLabel = document.createElement('strong');
  subjectLabel.textContent = 'Email subject: ';
  subject.append(subjectLabel, document.createTextNode(example.subject));
  const note = document.createElement('p');
  note.textContent = example.note;
  submissionEmail.placeholder = example.example;
  templateGuidance.append(subject, note);
}

function showSubmissionStatus(message, type) {
  submissionStatus.textContent = message;
  submissionStatus.className = `status-message ${type}`;
  submissionStatus.hidden = false;
}

function renderSubmissionQueue() {
  submissionQueueList.replaceChildren();
  queuedSubmissions.forEach((submission, index) => {
    const item = document.createElement('li');
    const description = document.createElement('span');
    const remove = document.createElement('button');
    description.textContent = `${submission.templateId}: ${submission.organization || submission.email || 'Unidentified submission'}`;
    remove.type = 'button';
    remove.textContent = 'Remove';
    remove.setAttribute('aria-label', `Remove queued email ${index + 1}`);
    remove.addEventListener('click', () => {
      queuedSubmissions.splice(index, 1);
      renderSubmissionQueue();
    });
    item.append(description, remove);
    submissionQueueList.append(item);
  });
  submissionQueueCount.textContent = `${queuedSubmissions.length} email${queuedSubmissions.length === 1 ? '' : 's'} queued`;
  processSubmissionsButton.disabled = !submissionFileInput.files.length || !queuedSubmissions.length;
}

function submissionResultLabel(result) {
  const labels = {
    added: 'No existing match — added new row',
    updated: 'Matched existing row — updated',
    removed: 'Matched existing row — marked for removal',
    skipped: 'No change requested',
    ambiguous: `Needs review — possible matches: ${(result.candidates || []).join(', ')}`,
    'not-found': 'No matching row — not removed',
    'missing-organization': 'Not applied — organization could not be identified'
  };
  const identifier = result.id ? ` (${result.id})` : '';
  return `${labels[result.status] || result.status}: ${result.organization || 'Submission'}${identifier}`;
}

submissionFileInput.addEventListener('change', () => {
  workingSubmissionWorkbook = null;
  submissionWorkbookBytes = null;
  submissionResult.hidden = true;
  submissionStatus.hidden = true;
  const file = submissionFileInput.files[0];
  if (file && !file.name.toLowerCase().endsWith('.xlsx')) {
    submissionFileInput.value = '';
    showSubmissionStatus('Choose an Excel workbook with the .xlsx file extension.', 'error');
  } else if (file && file.size > 15 * 1024 * 1024) {
    submissionFileInput.value = '';
    showSubmissionStatus('The workbook must be 15 MB or smaller.', 'error');
  }
  renderSubmissionQueue();
});

queueSubmissionButton.addEventListener('click', () => {
  try {
    if (!submissionEmail.value.trim()) throw new Error('Paste a submission email before adding it to the queue.');
    const parsed = parseSubmission(submissionTemplate.value, submissionEmail.value);
    queuedSubmissions.push(parsed);
    submissionEmail.value = '';
    renderSubmissionQueue();
    submissionStatus.hidden = true;
    submissionResult.hidden = true;
  } catch (error) {
    showSubmissionStatus(error.message, 'error');
  }
});

submissionTemplate.addEventListener('change', renderTemplateGuidance);
renderTemplateGuidance();

processSubmissionsButton.addEventListener('click', async () => {
  const file = submissionFileInput.files[0];
  if (!file) {
    showSubmissionStatus('Choose the current database workbook first.', 'error');
    return;
  }
  if (!queuedSubmissions.length) {
    showSubmissionStatus('Queue at least one email before applying updates.', 'error');
    return;
  }

  processSubmissionsButton.disabled = true;
  processSubmissionsButton.textContent = 'Applying emails…';
  submissionResult.hidden = true;
  try {
    if (!workingSubmissionWorkbook) {
      submissionWorkbookBytes = await file.arrayBuffer();
      workingSubmissionWorkbook = XLSX.read(submissionWorkbookBytes, { type: 'array', cellText: true });
    }
    const results = applySubmissions(workingSubmissionWorkbook, queuedSubmissions);
    const converted = convertWorkbook(workingSubmissionWorkbook);
    submissionWorkbookBytes = XLSX.write(workingSubmissionWorkbook, {
      bookType: 'xlsx',
      type: 'array',
      compression: true
    });
    submissionHtml = converted.html;
    submissionHtmlOutput.value = submissionHtml;
    const summary = document.querySelector('#submission-summary');
    summary.replaceChildren();
    const matchedCount = results.filter((result) => ['updated', 'removed'].includes(result.status)).length;
    const noMatchCount = results.filter((result) => ['added', 'not-found'].includes(result.status)).length;
    const reviewCount = results.filter((result) => ['ambiguous', 'missing-organization'].includes(result.status)).length;
    document.querySelector('#submission-match-counts').textContent =
      `${matchedCount} matched · ${noMatchCount} no match · ${reviewCount} need review`;
    results.forEach((result) => {
      const item = document.createElement('li');
      item.className = `submission-summary-item ${result.status}`;
      const title = document.createElement('strong');
      title.textContent = submissionResultLabel(result);
      item.append(title);
      if (result.matchEvidence) {
        const evidence = document.createElement('span');
        evidence.textContent = result.matchEvidence;
        item.append(evidence);
      }
      summary.append(item);
      (result.warnings || []).forEach((warning) => {
        const warningItem = document.createElement('li');
        warningItem.textContent = warning;
        summary.append(warningItem);
      });
    });

    const unresolved = new Set(['ambiguous', 'not-found', 'missing-organization']);
    queuedSubmissions = queuedSubmissions.filter((_, index) => unresolved.has(results[index]?.status));
    renderSubmissionQueue();
    submissionResult.hidden = false;
    submissionStatus.hidden = queuedSubmissions.length === 0;
    if (queuedSubmissions.length) {
      showSubmissionStatus('Some emails need manual review. Successful changes are retained in the workbook currently loaded in this session.', 'working');
    } else {
      showSubmissionStatus('All queued emails were processed. Download the updated workbook and generated HTML below.', 'working');
    }
    submissionResult.scrollIntoView({ behavior: 'smooth', block: 'start' });
  } catch (error) {
    showSubmissionStatus(error.message, 'error');
  } finally {
    processSubmissionsButton.textContent = 'Apply all & export';
    processSubmissionsButton.disabled = !submissionFileInput.files.length || !queuedSubmissions.length;
  }
});

document.querySelector('#submission-copy-html').addEventListener('click', async () => {
  try {
    await navigator.clipboard.writeText(submissionHtml);
    showSubmissionStatus('Generated HTML copied to the clipboard.', 'working');
  } catch {
    submissionHtmlOutput.focus();
    submissionHtmlOutput.select();
    showSubmissionStatus('Clipboard access is unavailable. The HTML is selected so you can copy it with Ctrl+C.', 'working');
  }
});

document.querySelector('#submission-download-html').addEventListener('click', () => {
  const url = URL.createObjectURL(new Blob([submissionHtml], { type: 'text/html;charset=utf-8' }));
  const link = document.createElement('a');
  link.href = url;
  link.download = 'updated-internship-listings.html';
  document.body.append(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
});

document.querySelector('#submission-download-workbook').addEventListener('click', () => {
  const url = URL.createObjectURL(new Blob([submissionWorkbookBytes], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
  }));
  const link = document.createElement('a');
  link.href = url;
  link.download = 'updated-internships.xlsx';
  document.body.append(link);
  link.click();
  link.remove();
  window.setTimeout(() => URL.revokeObjectURL(url), 1000);
});
