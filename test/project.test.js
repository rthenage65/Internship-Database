'use strict';

const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const test = require('node:test');
const XLSX = require('xlsx');
const JSZip = require('jszip');
const common = require('../scripts/common');
const { convertJsonToExcel } = require('../scripts/json-to-excel');
const { convertExcelToJson, importWorkbook, makeNewRecord } = require('../scripts/excel-to-json');
const { convertJsonToHtml, sortCategories } = require('../scripts/json-to-html');
const { convertWorkbook } = require('../scripts/convert-workbook');
const { applySubmissions, matchSubmission, parseSubmission } = require('../scripts/submission-import');

const fixturePath = path.join(__dirname, 'fixture.json');

test('category sorting keeps special categories at the bottom', () => {
  const sorted = sortCategories([
    { code: 'cat1', label: 'New' },
    { code: 'cat2', label: 'Asian Studies' },
    { code: 'cat3', label: 'Paid' },
    { code: 'cat4', label: 'Opportunity with both Hinckley and CSBS' },
    { code: 'cat5', label: 'Online/Remote' },
    { code: 'cat6', label: 'Unpaid' }
  ]);
  assert.deepEqual(sorted.map(({ label }) => label), [
    'Asian Studies',
    'Online/Remote',
    'Opportunity with both Hinckley and CSBS',
    'Paid',
    'Unpaid',
    'New'
  ]);
});

test('submission email templates parse decisions and listing details', () => {
  const email = `Q3. Organization Name
Utah Foundation

Q4. Organization Website
utahfoundation.org

Q10. Link to website with internship or organization information
[https://www.utahfoundation.org/internships/](https://www.utahfoundation.org/internships/)

Q5. Contact First Name
Christopher

Q6. Contact Last Name
Collard

Q7. Contact Email
christopher@utahfoundation.org

Q8. Would your organization like to be listed in our internship host database?
- Yes, add or maintain our listing

Q11. For which of the following semesters does your organization plan on hosting internships? Select all that apply.
- Fall (August to December)

Q12. Please specify any deadlines you have throughout the year
October 1

Q13. What is the duration of the internships you offer? Select all that apply.
- A semester (3-4 months)

Q16. How many hours can the intern work per week? Select all available options.
- 10

Q17. Is your internship compensated?
- Yes, a fixed or project-based stipend

Q18. What is the hourly wage or stipend?
$500 or $1,000

Q19. Describe what the intern’s main purpose and day-to-day activities will be.
Research interns collect and synthesize research.
`;
  const parsed = parseSubmission('database', email);
  assert.equal(parsed.organization, 'Utah Foundation');
  assert.equal(parsed.website, 'https://www.utahfoundation.org/internships/');
  assert.equal(parsed.action, 'upsert');
  assert.equal(parsed.values.Compensation, 'Yes, a fixed or project-based stipend: $500 or $1,000');
  assert.equal(parsed.values.Responsibilities, 'Research interns collect and synthesize research.');
  assert.equal(parsed.values['Internship(s) Available'], 'Semesters: Fall\nDuration: A semester (3-4 months)\nHours: 10\nDeadlines: October 1');
  assert.equal(parsed.values.Training, undefined);

  const update = parseSubmission('update', `Name
Dani Rodriguez
Email Address
[dani.rodriguez@thrivesot.org](mailto:dani.rodriguez@thrivesot.org)
Do you need to update information on your internship posting?
Yes
Point of Contact Name
Dani Rodriguez
Email for Inquiries
dani.rodriguez@thrivesot.org
Internship Title
Data Auditing Intern
Description
Audit and update information in our data system.
`);
  assert.equal(update.organization, '');
  assert.equal(update.email, 'dani.rodriguez@thrivesot.org');
  assert.equal(update.values['Internship(s) Available'], 'Data Auditing Intern');
  assert.equal(update.values.Responsibilities, 'Audit and update information in our data system.');

  const ccnUpdate = parseSubmission('update', `Contact Information
Name
Genevieve Brown
Phone Number
385-743-0114
Email Address
[director@ccnsslc.com](mailto:director@ccnsslc.com)
Internship InformationDo you need to update information on your internship posting?
Yes
Point of Contact Name
Genevieve Brown
Email for Inquiries
[director@ccnsslc.com](mailto:director@ccnsslc.com)
Phone Number
385-743-0114
Preferred Form of Contact
Email
Internship Title
Early Childhood Education Intern
Website Link
ccnsslc.com
Description
Employer: Community Cooperative Nature School (CCNS)
Position: Early Childhood Education Intern

Background: CCNS is a nonprofit preschool.

Internship: The intern will assist the lead teacher.

Pay: This is an unpaid internship.

To Apply: Send resume and cover letter to director@ccnsslc.com
Compensation
Unpaid
Time Commitment
6-15
Availability
Semester or School Year
Attachments: CCNS Internship Job Description (1).pdf (152 Kb.): [https://utah.tfaforms.net/uploads/get/ccns-job-description.pdf](https://utah.tfaforms.net/uploads/get/ccns-job-description.pdf)`);
  assert.equal(ccnUpdate.organization, 'Community Cooperative Nature School (CCNS)');
  assert.equal(ccnUpdate.website, 'https://ccnsslc.com');
  assert.equal(ccnUpdate.email, 'director@ccnsslc.com');
  assert.equal(ccnUpdate.values['Internship(s) Available'], 'Early Childhood Education Intern\nTime commitment: 6-15\nAvailability: Semester or School Year');
  assert.ok(ccnUpdate.values.Responsibilities.startsWith('Employer: Community Cooperative Nature School (CCNS)'));
  assert.ok(ccnUpdate.values.Responsibilities.includes('To Apply: Send resume and cover letter to director@ccnsslc.com'));
  assert.ok(ccnUpdate.values.Responsibilities.includes('Attachments: CCNS Internship Job Description (1).pdf (152 Kb.): https://utah.tfaforms.net/uploads/get/ccns-job-description.pdf'));
  assert.equal(ccnUpdate.values.Training, undefined);

  const community = parseSubmission('community', `Your Name
Zoie Arnold
Business Name
Nadia LLC
Contact Information
nadiabehavior@gmail.com
Major Interest Areas (choose all that apply)
Legal
Studies
Family &
Consumer Studies
Psychology
Sociology
Please describe your project
Behavior Support Intern (Unpaid Internship)`);
  assert.equal(community.organization, 'Nadia LLC');
  assert.equal(community.categoryLabels.join(', '), 'Legal Studies, Family & Consumer Studies, Psychology, Sociology, Unpaid');
  assert.equal(community.values.Compensation, 'Unpaid');

  const removal = parseSubmission('database', `Organization Name
LifeLine for Youth
Contact Email
u11111111@utah.edu
Would your organization like to be listed in our internship host database?
- No, please remove our organization`);
  assert.equal(removal.action, 'remove');
});

test('submission status categories include new, paid or unpaid, and online', () => {
  const { inferCompensationCategory, inferOnlineCategory, parseSubmission } = require('../scripts/submission-import');
  assert.equal(inferCompensationCategory('No, it is unpaid'), 'Unpaid');
  assert.equal(inferCompensationCategory('Yes, $500 stipend'), 'Paid');
  assert.equal(inferOnlineCategory('50% virtual and remote'), 'Online/Remote');

  const database = parseSubmission('database', `Organization Name
Remote Test Org
Would your organization like to be listed in our internship host database?
- Yes, add or maintain our listing
How many hours can the intern work per week?
10
Is your internship compensated?
Yes, an hourly wage
What is the hourly wage or stipend?
$20
Where will the intern work?
Remote / virtual
`);
  assert.ok(database.categoryLabels.includes('Paid'));
  assert.ok(database.categoryLabels.includes('Online/Remote'));

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([
    ['ID', 'Organization', 'Website', 'Categories', 'Internship(s) Available', 'Responsibilities', 'Training', 'Compensation', 'Address', 'Contact', 'Action'],
    ['stable-1', 'Existing Org', '', '', '', '', '', '', '', '', 'Keep']
  ]), 'Internships');
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([
    ['Category Code', 'Label'],
    ['cat1', 'Psychology'], ['cat2', 'Paid'], ['cat3', 'Unpaid'], ['cat4', 'Online/Remote'], ['cat5', 'New']
  ]), 'Categories');
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([
    ['ID', 'Original Panel HTML', 'Baseline JSON', 'Page Template Chunk', 'Source SHA-256'],
    ['stable-1', '', '{}', '', '']
  ]), 'HTML Backup');
  applySubmissions(workbook, [{
    action: 'upsert', organization: 'Brand New Org', website: '', email: '',
    values: { Compensation: 'Unpaid', Address: 'Remote / virtual' },
    categoryLabels: ['Psychology', 'Unpaid', 'Online/Remote']
  }]);
  const rows = XLSX.utils.sheet_to_json(workbook.Sheets.Internships, { defval: '' });
  assert.ok(rows[1].Categories.includes('cat5'));
  assert.ok(rows[1].Categories.includes('cat3'));
  assert.ok(rows[1].Categories.includes('cat4'));
});

test('submission matching refuses tied organizations and updates matching email records', () => {
  const submission = {
    organization: 'Nadia LLC',
    email: 'nadiabehavior@gmail.com',
    website: '',
    values: {}
  };
  assert.equal(matchSubmission(submission, [
    { Organization: 'Nadia LLC', Website: '', Contact: '' },
    { Organization: 'Nadia LLC', Website: '', Contact: '' }
  ]).status, 'ambiguous');

  const workbook = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([
    ['ID', 'Organization', 'Website', 'Categories', 'Internship(s) Available', 'Responsibilities', 'Training', 'Compensation', 'Address', 'Contact', 'Action', 'Missing Fields'],
    ['stable-1', 'Nadia LLC', 'https://nadiabehavior.com', '', '', '', 'Old training', '', '', 'nadiabehavior@gmail.com', 'Keep', '']
  ]), 'Internships');
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([
    ['Category Code', 'Label'], ['cat1', 'Psychology']
  ]), 'Categories');
  const existingBaseline = makeNewRecord({
    Organization: 'Nadia LLC',
    Website: 'https://nadiabehavior.com',
    Contact: 'nadiabehavior@gmail.com'
  }, 'stable-1');
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet([
    ['ID', 'Original Panel HTML', 'Baseline JSON', 'Page Template Chunk', 'Source SHA-256'],
    ['stable-1', existingBaseline.panelHtml, JSON.stringify(existingBaseline), '', '']
  ]), 'HTML Backup');
  const results = applySubmissions(workbook, [{
    ...submission,
    action: 'upsert',
    values: { Responsibilities: 'Support classroom behavior strategies' },
    categoryLabels: ['Psychology']
  }]);
  assert.equal(results[0].status, 'updated');
  assert.equal(results[0].matchEvidence, 'Contact email: nadiabehavior@gmail.com');
  const row = XLSX.utils.sheet_to_json(workbook.Sheets.Internships, { defval: '' })[0];
  assert.equal(row.ID, 'stable-1');
  assert.equal(row.Responsibilities, 'Support classroom behavior strategies');
  assert.equal(row.Training, '');
  assert.equal(row.Categories, 'cat1');

  const added = applySubmissions(workbook, [{
    action: 'upsert',
    organization: 'New Organization',
    website: 'https://new.example',
    email: '',
    values: { Responsibilities: 'A new internship project' },
    categoryLabels: ['Legal Studies', 'Asian Studies', 'Family & Consumer Studies', 'Psychology']
  }]);
  assert.equal(added[0].status, 'added');
  assert.equal(added[0].id, 'internship-new-001');
  assert.equal(added[0].matchEvidence, 'No existing row matched; added as a new listing');
  const updatedRows = XLSX.utils.sheet_to_json(workbook.Sheets.Internships, { defval: '' });
  assert.equal(updatedRows[1].Organization, 'New Organization');
  assert.equal(updatedRows[1].ID, 'internship-new-001');
  assert.equal(updatedRows[1].Categories, 'cat2, cat3, cat4, cat1');
  assert.equal(updatedRows[1].Training, '');
  const categoryRows = XLSX.utils.sheet_to_json(workbook.Sheets.Categories, { defval: '' });
  assert.equal(categoryRows.find((row) => row['Category Code'] === 'cat2').Label, 'Asian Studies');
  assert.equal(categoryRows.find((row) => row['Category Code'] === 'cat3').Label, 'Legal Studies');
  assert.equal(categoryRows.find((row) => row['Category Code'] === 'cat4').Label, 'Family & Consumer Studies');
  const backupRows = XLSX.utils.sheet_to_json(workbook.Sheets['HTML Backup'], { defval: '' });
  const newBaseline = JSON.parse(backupRows.find((row) => row.ID === updatedRows[1].ID)['Baseline JSON']);
  assert.equal(newBaseline.id, updatedRows[1].ID);
  assert.equal(importWorkbook(workbook).data.records.find((record) => record.id === updatedRows[1].ID).organization, 'New Organization');

  const removed = applySubmissions(workbook, [{
    action: 'remove',
    organization: 'Nadia LLC',
    email: '',
    website: '',
    values: {},
    categoryLabels: []
  }]);
  assert.equal(removed[0].status, 'removed');
  assert.equal(XLSX.utils.sheet_to_json(workbook.Sheets.Internships, { defval: '' })[0].Action, 'Delete');
});

test('canonical card HTML omits empty field labels', () => {
  const html = common.createPanelHtml({
    id: 'empty-training',
    organization: 'Example Organization',
    website: '',
    categoryCodes: [],
    fields: {
      internshipsAvailable: { text: 'Fall 2023' },
      responsibilities: { text: 'Assist with projects' },
      compensation: { text: 'Unpaid' }
    }
  });
  assert.ok(!html.includes('Compensation: '));
  assert.ok(!html.includes('Responsibilities: '));
  assert.ok(!html.includes('Internship(s) Available: '));
  assert.ok(html.includes('Fall 2023'));
  assert.ok(html.includes('Assist with projects'));
  assert.ok(html.includes('Unpaid'));
});

test('submission email templates parse decisions and listing details with other-hours prompt', () => {
  const email = `Q3. Organization Name
Example Organization

Q4. Organization Website
example.org

Q10. Link to website with internship or organization information
[https://www.example.org/internships/](https://www.example.org/internships/)

Q5. Contact First Name
Jane

Q6. Contact Last Name
Doe

Q7. Contact Email
jane.doe@example.org

Q8. Would your organization like to be listed in our internship host database?
- Yes, add or maintain our listing

Q11. For which of the following semesters does your organization plan on hosting internships? Select all that apply.
- Spring (January to April)

Q12. Please specify any deadlines you have throughout the year
December 15

Q13. What is the duration of the internships you offer? Select all that apply.
- A semester (3-4 months)

Q16. How many hours can the intern work per week? Select all available options.
Other (please specify):
16

Q17. Is your internship compensated?
- Yes, a fixed or project-based stipend

Q18. What is the hourly wage or stipend?
$500 or $1,000

Q19. Describe what the intern’s main purpose and day-to-day activities will be.
Research interns collect and synthesize research.
`;
  const parsed = parseSubmission('database', email);
  assert.equal(parsed.organization, 'Example Organization');
  assert.equal(parsed.website, 'https://www.example.org/internships/');
  assert.equal(parsed.action, 'upsert');
  assert.equal(parsed.values.Compensation, 'Yes, a fixed or project-based stipend: $500 or $1,000');
  assert.equal(parsed.values.Responsibilities, 'Research interns collect and synthesize research.');
  assert.equal(parsed.values['Internship(s) Available'], 'Semesters: Spring\nDuration: A semester (3-4 months)\nHours: 16\nDeadlines: December 15');
  assert.equal(parsed.values.Training, undefined);
});
