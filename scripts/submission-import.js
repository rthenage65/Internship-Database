'use strict';

const XLSX = require('xlsx');
const { makeNewRecord } = require('./excel-to-json');

const FIELD_LABELS = [
  'Internship(s) Available',
  'Responsibilities',
  'Training',
  'Compensation',
  'Address',
  'Contact'
];

const SUPPORTED_MAJORS = [
  'Asian Studies',
  'Communication',
  'English',
  'Ethnic, Gender & Disability Studies',
  'History',
  'International Studies',
  'Latin American Studies',
  'Linguistics',
  'Philosophy',
  'World Languages & Cultures',
  'Writing and Rhetoric Studies',
  'Legal Studies',
  'Atmospheric Sciences',
  'Biological Sciences',
  'Chemistry',
  'Geology and Geophysics',
  'Mathematics',
  'Metallurgical Engineering',
  'Mining Engineering',
  'Physics and Astronomy',
  'Aerospace Studies',
  'Anthropology',
  'Economics',
  'Environment, Society & Sustainability',
  'Family & Consumer Studies',
  'Geography',
  'Military Science',
  'Naval Science',
  'Political Science',
  'Psychology',
  'Sociology',
  'School of Public Affairs'
];

const GENERIC_EMAIL_DOMAINS = new Set([
  'gmail.com', 'googlemail.com', 'yahoo.com', 'hotmail.com', 'outlook.com',
  'live.com', 'icloud.com', 'aol.com', 'proton.me', 'protonmail.com',
  'utah.edu'
]);

const TEMPLATE_FIELDS = {
  community: {
    name: ['Your Name'],
    organization: ['Business Name'],
    email: ['Contact Information'],
    categories: ['Major Interest Areas (choose all that apply)'],
    project: ['Please describe your project']
  },
  update: {
    name: ['Name'],
    phone: ['Phone Number'],
    email: ['Email Address'],
    updateDecision: ['Do you need to update information on your internship posting'],
    contactName: ['Point of Contact Name'],
    contactEmail: ['Email for Inquiries'],
    contactPhone: ['Phone Number'],
    contactPreference: ['Preferred Form of Contact'],
    title: ['Internship Title'],
    website: ['Website Link'],
    description: ['Description'],
    projects: ['Projects / Learning Objectives'],
    qualifications: ['Qualifications & Requirements'],
    attachments: ['Attachments'],
    compensation: ['Compensation'],
    time: ['Time Commitment'],
    availability: ['Availability']
  },
  database: {
    organization: ['Organization Name'],
    website: ['Organization Website'],
    firstName: ['Contact First Name'],
    lastName: ['Contact Last Name'],
    email: ['Contact Email'],
    listingDecision: ['Would your organization like to be listed in our internship host database'],
    listingWebsite: ['Link to website with internship or organization information'],
    semesters: ['For which of the following semesters does your organization plan on hosting internships? Select all that apply'],
    deadlines: ['Please specify any deadlines you have throughout the year'],
    duration: ['What is the duration of the internships you offer? Select all that apply'],
    locationType: ['Where will the intern work'],
    location: ['Where is your office or on-site work located'],
    hours: ['How many hours can the intern work per week? Select all available options'],
    paid: ['Is your internship compensated'],
    rate: ['What is the hourly wage or stipend'],
    responsibilities: [
      'Describe what the intern’s main purpose and day-to-day activities will be',
      "Describe what the intern's main purpose and day-to-day activities will be"
    ],
    categories: ['Which college majors would gain the most from your internship? Select all that apply'],
    other: ['Is there any other information about the internship you would like to share']
  }
};

function decodeEmailMarkup(value) {
  return String(value || '')
    .replace(/<br\s*\/?>/gi, '\n')
    .replace(/<\/(?:p|div|li|tr|h[1-6])\s*>/gi, '\n')
    .replace(/<a\b[^>]*href=["']([^"']+)["'][^>]*>[\s\S]*?<\/a>/gi, '$1')
    .replace(/<[^>]*>/g, '')
    .replace(/&nbsp;/gi, ' ')
    .replace(/&amp;/gi, '&')
    .replace(/&lt;/gi, '<')
    .replace(/&gt;/gi, '>')
    .replace(/&quot;/gi, '"')
    .replace(/&#39;|&apos;/gi, "'")
    .replace(/\[[^\]]+\]\((?:mailto:)?([^)]+)\)/gi, '$1')
    .replace(/\r\n?/g, '\n');
}

function normalizeLabel(value) {
  return String(value || '').toLowerCase().replace(/&/g, ' and ').replace(/[^a-z0-9]+/g, ' ').trim();
}

function extractFields(templateId, emailText) {
  const definitions = TEMPLATE_FIELDS[templateId];
  if (!definitions) throw new Error('Choose a supported email template.');
  const lines = decodeEmailMarkup(emailText).split('\n').map((line) => line.trim()).filter(Boolean);
  const labels = [];
  for (const [key, aliases] of Object.entries(definitions)) {
    for (const alias of aliases) {
      labels.push({ key, alias, normalized: normalizeLabel(alias) });
    }
  }
  const found = [];
  for (let lineIndex = 0; lineIndex < lines.length; lineIndex++) {
    const normalizedLine = normalizeLabel(lines[lineIndex]);
    for (const label of labels) {
      const position = normalizedLine.indexOf(label.normalized);
      if (position < 0) continue;
      const originalAlias = new RegExp(label.alias.replace(/[.*+?^${}()|[\]\\]/g, '\\$&'), 'i');
      const match = originalAlias.exec(lines[lineIndex]);
      if (!match) continue;
      if (label.alias === 'Name' && !/^\s*(?:Q\d+[.:]?\s*)?$/i.test(lines[lineIndex].slice(0, match.index))) continue;
      found.push({
        key: label.key,
        lineIndex,
        position: match.index,
        valuePosition: match.index + match[0].length
      });
    }
  }
  found.sort((left, right) => left.lineIndex - right.lineIndex || left.position - right.position);

  const values = {};
  for (let index = 0; index < found.length; index++) {
    const current = found[index];
    let value = lines[current.lineIndex].slice(current.valuePosition).replace(/^[\s:：?？.!-]+/, '').trim();
    if (current.key === 'project' && /^\s*:\s*what will the student\b/i.test(value)) value = '';
    const next = found[index + 1];
    if (next && next.lineIndex === current.lineIndex) {
      value = lines[current.lineIndex]
        .slice(current.valuePosition, next.position)
        .replace(/^[\s:：?？.!-]+/, '')
        .trim();
    } else {
      for (let lineIndex = current.lineIndex + 1; lineIndex < (next ? next.lineIndex : lines.length); lineIndex++) {
        value = [value, lines[lineIndex]].filter(Boolean).join('\n');
      }
    }
    if (!values[current.key] && value) values[current.key] = value.trim();
  }
  return values;
}

function firstEmail(value) {
  return String(value || '').match(/[A-Z0-9._%+-]+@[A-Z0-9.-]+\.[A-Z]{2,}/i)?.[0].toLowerCase() || '';
}

function cleanValue(value) {
  const text = String(value || '').replace(/^\s*[-*•]\s*/, '').trim();
  return /^(?:\.{2,}|n\/?a|none|not applicable)$/i.test(text) ? '' : text;
}

function parseMajorLabels(value) {
  const majorByKey = new Map(SUPPORTED_MAJORS.map((label) => [normalizeLabel(label), label]));
  const lines = String(value || '').split('\n')
    .map((line) => line.replace(/^\s*[-*•]\s*/, '').trim())
    .filter(Boolean);
  const labels = [];
  let pending = '';
  const append = (label) => {
    const key = normalizeLabel(label);
    if (majorByKey.has(key)) labels.push(majorByKey.get(key));
    else if (label) labels.push(label);
  };

  for (const line of lines) {
    const candidate = [pending, line].filter(Boolean).join(' ');
    const candidateKey = normalizeLabel(candidate);
    if (majorByKey.has(candidateKey)) {
      labels.push(majorByKey.get(candidateKey));
      pending = '';
    } else if (SUPPORTED_MAJORS.some((major) => normalizeLabel(major).startsWith(`${candidateKey} `))) {
      pending = candidate;
    } else if (pending) {
      append(pending);
      pending = '';
      const lineKey = normalizeLabel(line);
      if (majorByKey.has(lineKey)) labels.push(majorByKey.get(lineKey));
      else if (SUPPORTED_MAJORS.some((major) => normalizeLabel(major).startsWith(`${lineKey} `))) pending = line;
      else append(line);
    } else {
      const lineKey = normalizeLabel(line);
      if (majorByKey.has(lineKey)) labels.push(majorByKey.get(lineKey));
      else if (SUPPORTED_MAJORS.some((major) => normalizeLabel(major).startsWith(`${lineKey} `))) pending = line;
      else append(line);
    }
  }
  if (pending) append(pending);
  return labels;
}

function employerFromDescription(value) {
  const match = String(value || '').match(/(?:^|\n)\s*Employer\s*:\s*([^\n]+)/i);
  return cleanValue(match?.[1]);
}

function yesNoAnswer(value) {
  const text = cleanValue(value);
  const answer = text.match(/(?:^|\n)\s*[-*•]?\s*(yes|no)\b[^\n]*/i);
  return answer ? answer[1] : text;
}

function normalizeWebsite(value) {
  const website = cleanValue(value);
  if (!website || website === '...') return '';
  return /^https?:\/\//i.test(website) ? website : `https://${website}`;
}

function getDomain(value) {
  const candidate = String(value || '').trim();
  if (!candidate) return '';
  try {
    return new URL(/^[a-z][a-z\d+.-]*:\/\//i.test(candidate) ? candidate : `https://${candidate}`)
      .hostname.toLowerCase().replace(/^www\./, '');
  } catch {
    return '';
  }
}

function organizationKey(value) {
  return normalizeLabel(value)
    .replace(/\b(incorporated|inc|llc|ltd|limited|corp|corporation|company|co)\b/g, ' ')
    .replace(/\s+/g, ' ')
    .trim();
}

function tokenSimilarity(left, right) {
  const a = new Set(organizationKey(left).split(' ').filter(Boolean));
  const b = new Set(organizationKey(right).split(' ').filter(Boolean));
  if (!a.size || !b.size) return 0;
  const overlap = [...a].filter((token) => b.has(token)).length;
  return overlap / new Set([...a, ...b]).size;
}

function matchSubmission(submission, records) {
  const email = firstEmail(submission.email || submission.contactEmail);
  const emailDomain = email.split('@')[1] || '';
  const websiteDomain = getDomain(submission.website);
  const ranked = records.map((record) => {
    if (String(record.Action || '').toLowerCase() === 'delete') return { record, score: 0 };
    const organization = record.Organization || '';
    const domain = getDomain(record.Website);
    const contact = String(record.Contact || '').toLowerCase();
    let score = 0;
    let matchedBy = '';
    if (submission.organization && organizationKey(organization) === organizationKey(submission.organization)) {
      score = 100;
      matchedBy = `Organization name: ${organization}`;
    }
    if (websiteDomain && domain === websiteDomain && score < 120) {
      score = 120;
      matchedBy = `Website domain: ${domain}`;
    }
    if (email && contact.includes(email) && score < 115) {
      score = 115;
      matchedBy = `Contact email: ${email}`;
    }
    if (emailDomain && !GENERIC_EMAIL_DOMAINS.has(emailDomain) && emailDomain === domain) {
      if (score < 90) {
        score = 90;
        matchedBy = `Email domain: ${emailDomain}`;
      }
    }
    if (submission.organization) {
      const similarity = tokenSimilarity(organization, submission.organization);
      if (similarity >= 0.85 && score < 75 + similarity * 20) {
        score = 75 + similarity * 20;
        matchedBy = `Similar organization name: ${organization}`;
      }
    }
    return { record, score, matchedBy };
  }).filter(({ score }) => score >= 80).sort((left, right) => right.score - left.score);

  if (!ranked.length) return { status: 'new' };
  if (ranked.length > 1 && ranked[0].score - ranked[1].score < 15) {
    return {
      status: 'ambiguous',
      matchedBy: 'Multiple similarly likely rows',
      candidates: ranked.filter(({ score }) => ranked[0].score - score < 15).map(({ record }) => record)
    };
  }
  return { status: 'matched', record: ranked[0].record, matchedBy: ranked[0].matchedBy };
}

function parseSubmission(templateId, emailText) {
  const values = extractFields(templateId, emailText);
  const result = {
    templateId,
    action: 'upsert',
    organization: cleanValue(values.organization),
    website: normalizeWebsite(cleanValue(values.listingWebsite) || values.website),
    email: firstEmail(values.email || values.contactEmail),
    values: {},
    categoryLabels: [],
    warnings: []
  };

  if (templateId === 'community') {
    const person = cleanValue(values.name);
    const project = cleanValue(values.project);
    const title = project.split(/\n| \(/)[0].trim();
    result.values['Internship(s) Available'] = title;
    result.values.Responsibilities = project;
    result.values.Compensation = /unpaid/i.test(project) ? 'Unpaid' : '';
    result.values.Contact = [person, result.email].filter(Boolean).join(' · ');
    result.categoryLabels = parseMajorLabels(values.categories);
    appendCategoryLabel(result.categoryLabels, inferCompensationCategory(result.values.Compensation));
    appendCategoryLabel(result.categoryLabels, inferOnlineCategory(project, values.categories));
    if (!result.organization) throw new Error('The Community Partner email is missing Business Name.');
    if (!project) result.warnings.push('No project description was found in the email.');
  } else if (templateId === 'update') {
    if (/^no\b/i.test(yesNoAnswer(values.updateDecision))) {
      result.action = 'skip';
      result.email = result.email || firstEmail(values.email);
      return result;
    }
    if (!/^yes\b/i.test(yesNoAnswer(values.updateDecision))) {
      throw new Error('Could not determine whether the Internship Update submission requests a change.');
    }
    result.organization = cleanValue(values.organization) || employerFromDescription(values.description);
    result.website = normalizeWebsite(values.website);
    result.values['Internship(s) Available'] = [
      cleanValue(values.title),
      cleanValue(values.time) ? `Time commitment: ${cleanValue(values.time)}` : '',
      cleanValue(values.availability) ? `Availability: ${cleanValue(values.availability)}` : ''
    ].filter(Boolean).join('\n');
    const decodedEmail = decodeEmailMarkup(emailText);
    const attachmentLine = String(emailText).match(/(?:^|\n)\s*Attachments?\s*:[^\n]+/i)?.[0] || '';
    const decodedAttachment = decodeEmailMarkup(attachmentLine);
    const attachments = cleanValue(decodedAttachment.replace(/^\s*Attachments?\s*:\s*/i, '')) || cleanValue(values.attachments);
    result.values.Responsibilities = [
      values.description,
      values.projects,
      values.qualifications,
      attachments ? `Attachments: ${attachments}` : ''
    ].map(cleanValue).filter(Boolean).join('\n\n');
    result.values.Compensation = cleanValue(values.compensation);
    result.values.Contact = [
      cleanValue(values.contactName || values.name),
      firstEmail(values.contactEmail || values.email),
      cleanValue(values.contactPhone || values.phone),
      cleanValue(values.contactPreference)
    ].filter(Boolean).join(' · ');
    appendCategoryLabel(result.categoryLabels, inferCompensationCategory(result.values.Compensation));
    appendCategoryLabel(result.categoryLabels, inferOnlineCategory(values.description, values.projects, values.qualifications, values.website, values.availability));
  } else {
    const decision = yesNoAnswer(values.listingDecision);
    if (/^no\b/i.test(decision)) {
      result.action = 'remove';
      result.organization = cleanValue(values.organization);
      if (!result.organization && !result.email) throw new Error('The removal request needs an organization name or contact email.');
      return result;
    }
    if (!/yes/i.test(decision)) throw new Error('Could not determine the Internship Database listing decision.');
    if (!result.organization) throw new Error('The Internship Database email is missing Organization Name.');
    const contact = [cleanValue(values.firstName), cleanValue(values.lastName)].filter(Boolean).join(' ');
    result.values['Internship(s) Available'] = [
      normalizeSemesters(values.semesters).length ? `Semesters: ${normalizeSemesters(values.semesters).join(', ')}` : '',
      cleanValue(values.duration) ? `Duration: ${cleanValue(values.duration)}` : '',
      normalizeHours(values.hours) ? `Hours: ${normalizeHours(values.hours)}` : '',
      cleanValue(values.deadlines) ? `Deadlines: ${cleanValue(values.deadlines)}` : ''
    ].filter(Boolean).join('\n');
    result.values.Responsibilities = [values.responsibilities, values.other].map(cleanValue).filter(Boolean).join('\n\n');
    result.values.Compensation = [cleanValue(values.paid), cleanValue(values.rate)].filter(Boolean).join(': ').replace(/^:\s*/, '');
    result.values.Address = [cleanValue(values.locationType), cleanValue(values.location)].filter(Boolean).join(' · ');
    result.values.Contact = [contact, result.email].filter(Boolean).join(' · ');
    result.categoryLabels = parseMajorLabels(values.categories);
    appendCategoryLabel(result.categoryLabels, inferCompensationCategory(result.values.Compensation));
    appendCategoryLabel(result.categoryLabels, inferOnlineCategory(values.locationType, values.location, values.responsibilities, values.other, values.semesters));
  }

  if (!result.organization && !result.email) {
    throw new Error('Could not find an organization name or contact email in this email.');
  }
  return result;
}

function worksheetRows(workbook) {
  const sheet = workbook.Sheets.Internships;
  if (!sheet) throw new Error('Workbook is missing the "Internships" worksheet.');
  return XLSX.utils.sheet_to_json(sheet, { defval: '', raw: true });
}

function setCell(sheet, rowIndex, columnIndex, value) {
  const address = XLSX.utils.encode_cell({ r: rowIndex, c: columnIndex });
  sheet[address] = { t: 's', v: String(value) };
  const range = XLSX.utils.decode_range(sheet['!ref'] || 'A1:A1');
  range.e.r = Math.max(range.e.r, rowIndex);
  range.e.c = Math.max(range.e.c, columnIndex);
  sheet['!ref'] = XLSX.utils.encode_range(range);
}

function nextSubmissionId(workbook) {
  const ids = new Set([
    ...worksheetRows(workbook).map((row) => String(row.ID || '').trim()),
    ...XLSX.utils.sheet_to_json(workbook.Sheets['HTML Backup'], { defval: '', raw: true })
      .map((row) => String(row.ID || '').trim())
  ]);
  let number = 1;
  while (ids.has(`internship-new-${String(number).padStart(3, '0')}`)) number++;
  return `internship-new-${String(number).padStart(3, '0')}`;
}

function appendBaseline(workbook, record) {
  const sheet = workbook.Sheets['HTML Backup'];
  const headers = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' })[0] || [];
  const columns = new Map(headers.map((header, index) => [String(header).trim(), index]));
  for (const required of ['ID', 'Original Panel HTML', 'Baseline JSON']) {
    if (!columns.has(required)) throw new Error(`The HTML Backup worksheet is missing the "${required}" column.`);
  }
  const rowIndex = XLSX.utils.decode_range(sheet['!ref'] || 'A1:A1').e.r + 1;
  setCell(sheet, rowIndex, columns.get('ID'), record.id);
  setCell(sheet, rowIndex, columns.get('Original Panel HTML'), record.panelHtml);
  setCell(sheet, rowIndex, columns.get('Baseline JSON'), JSON.stringify(record));
}

function appendCategory(sheet, columns, code, label) {
  const rowIndex = XLSX.utils.decode_range(sheet['!ref'] || 'A1:B1').e.r + 1;
  setCell(sheet, rowIndex, columns.get('Category Code'), code);
  setCell(sheet, rowIndex, columns.get('Label'), label);
  if (sheet['!autofilter']) {
    sheet['!autofilter'].ref = `A1:${XLSX.utils.encode_col(Math.max(...columns.values()))}${rowIndex + 1}`;
  }
}

function applySubmissions(workbook, submissions) {
  const sheet = workbook.Sheets.Internships;
  if (!sheet) throw new Error('Workbook is missing the "Internships" worksheet.');
  if (!workbook.Sheets.Categories || !workbook.Sheets['HTML Backup']) {
    throw new Error('Upload a project workbook containing Internships, Categories, and HTML Backup worksheets.');
  }
  const headerRow = XLSX.utils.sheet_to_json(sheet, { header: 1, defval: '' })[0] || [];
  const columns = new Map(headerRow.map((header, index) => [String(header).trim(), index]));
  for (const required of ['ID', 'Organization', 'Website', 'Categories', ...FIELD_LABELS, 'Action']) {
    if (!columns.has(required)) throw new Error(`The Internships worksheet is missing the "${required}" column.`);
  }
  const categorySheet = workbook.Sheets.Categories;
  const categoryHeaders = XLSX.utils.sheet_to_json(categorySheet, { header: 1, defval: '' })[0] || [];
  const categoryColumns = new Map(categoryHeaders.map((header, index) => [String(header).trim(), index]));
  for (const required of ['Category Code', 'Label']) {
    if (!categoryColumns.has(required)) throw new Error(`The Categories worksheet is missing the "${required}" column.`);
  }
  const categoryRows = XLSX.utils.sheet_to_json(categorySheet, { defval: '', raw: true });
  const categoryLookup = new Map(categoryRows.map((row) => [normalizeLabel(row.Label), String(row['Category Code'] || '').trim()]));
  const majorLookup = new Map(SUPPORTED_MAJORS.map((label) => [normalizeLabel(label), label]));
  let nextCategoryNumber = categoryRows.reduce((max, row) => {
    const match = String(row['Category Code'] || '').match(/^cat(\d+)$/i);
    return match ? Math.max(max, Number(match[1])) : max;
  }, 0) + 1;
  const resolveCategoryCodes = (labels) => {
    const labelsBySupportedOrder = [...labels].sort((left, right) => {
      const leftIndex = SUPPORTED_MAJORS.findIndex((major) => normalizeLabel(major) === normalizeLabel(left));
      const rightIndex = SUPPORTED_MAJORS.findIndex((major) => normalizeLabel(major) === normalizeLabel(right));
      if (leftIndex >= 0 || rightIndex >= 0) {
        if (leftIndex < 0) return 1;
        if (rightIndex < 0) return -1;
        return leftIndex - rightIndex;
      }
      return normalizeLabel(left).localeCompare(normalizeLabel(right));
    });
    const codes = [];
    const unknownLabels = [];
    for (const label of labelsBySupportedOrder) {
      const key = normalizeLabel(label);
      let code = categoryLookup.get(key);
      if (!code && majorLookup.has(key)) {
        const categoryLabel = majorLookup.get(key);
        code = `cat${nextCategoryNumber++}`;
        appendCategory(categorySheet, categoryColumns, code, categoryLabel);
        categoryLookup.set(key, code);
      }
      if (code) codes.push(code);
      else unknownLabels.push(label);
    }
    return { codes: [...new Set(codes)], unknownLabels };
  };
  const results = [];

  for (const submission of submissions) {
    if (submission.action === 'skip') {
      results.push({ status: 'skipped', organization: submission.organization || 'Submission' });
      continue;
    }
    const currentRows = worksheetRows(workbook);
    const match = matchSubmission(submission, currentRows);
    if (match.status === 'ambiguous') {
      results.push({
        status: 'ambiguous',
        organization: submission.organization,
        candidates: match.candidates.map((record) => record.Organization)
      });
      continue;
    }
    if (submission.action === 'remove' && match.status !== 'matched') {
      results.push({
        status: 'not-found',
        organization: submission.organization,
        matchEvidence: submission.organization
          ? `No row matched organization "${submission.organization}"${submission.email ? ` or email ${submission.email}` : ''}`
          : `No row matched contact email ${submission.email}`
      });
      continue;
    }
    if (match.status === 'new' && !submission.organization) {
      results.push({ status: 'missing-organization', organization: 'Organization could not be identified' });
      continue;
    }

    let rowIndex;
    if (match.status === 'matched') {
      rowIndex = currentRows.indexOf(match.record) + 1;
    } else {
      rowIndex = XLSX.utils.decode_range(sheet['!ref']).e.r + 1;
    }
    const set = (header, value) => {
      const column = columns.get(header);
      if (column !== undefined) setCell(sheet, rowIndex, column, value);
    };

    if (submission.action === 'remove') {
      set('Action', 'Delete');
      results.push({
        status: 'removed',
        organization: match.record.Organization,
        matchEvidence: match.matchedBy
      });
      continue;
    }

    if (match.status === 'new') {
      const id = nextSubmissionId(workbook);
      set('Action', 'Keep');
      set('ID', id);
      set('Organization', submission.organization);
      set('Website', submission.website);
      for (const label of FIELD_LABELS) set(label, submission.values[label] || '');
      const newCategoryLabels = [...submission.categoryLabels];
      appendCategoryLabel(newCategoryLabels, 'New');
      const { codes, unknownLabels } = resolveCategoryCodes(newCategoryLabels);
      set('Categories', codes.join(', '));
      const baseline = makeNewRecord({
        Organization: submission.organization,
        Website: submission.website,
        Categories: codes.join(', '),
        ...submission.values
      }, id);
      appendBaseline(workbook, baseline);
      results.push({
        status: 'added',
        organization: submission.organization,
        id,
        matchEvidence: 'No existing row matched; added as a new listing',
        warnings: unknownLabels.length ? [`Unrecognized major/category labels: ${unknownLabels.join(', ')}`] : []
      });
    } else {
      if (submission.organization) set('Organization', submission.organization);
      if (submission.website) set('Website', submission.website);
      for (const label of FIELD_LABELS) set(label, submission.values[label] || '');
      const { codes, unknownLabels } = resolveCategoryCodes(submission.categoryLabels);
      const specialCategoryNames = new Set(['paid', 'unpaid', 'online remote', 'new']);
      const existingCodes = String(match.record.Categories || '').split(/[\s,;]+/).filter(Boolean);
      const preservedCodes = existingCodes.filter((code) => {
        const categoryRow = categoryRows.find((row) => String(row['Category Code'] || '').trim() === code);
        const labelKey = normalizeLabel(categoryRow?.Label);
        return !specialCategoryNames.has(labelKey);
      });
      const mergedCodes = [...new Set([...preservedCodes, ...codes])];
      if (mergedCodes.length) set('Categories', mergedCodes.join(', '));
      results.push({
        status: 'updated',
        organization: submission.organization || match.record.Organization,
        matchEvidence: match.matchedBy,
        warnings: unknownLabels.length ? [`Unrecognized major/category labels: ${unknownLabels.join(', ')}`] : []
      });
    }
  }
  return results;
}

function normalizeSemesters(value) {
  const names = [];
  for (const line of String(value || '').split(/\n|[,;]+/)) {
    const match = line.replace(/^\s*[-*•]\s*/, '').match(/\b(Fall|Spring|Summer)\b/i);
    if (!match) continue;
    const name = match[1][0].toUpperCase() + match[1].slice(1).toLowerCase();
    if (!names.includes(name)) names.push(name);
  }
  return names;
}

function normalizeHours(value) {
  let text = cleanValue(value);
  if (!text) return '';
  text = text.replace(/^Other\s*\(please\s+specify\)\s*:?\s*(?:\n|\r|$)\s*/i, '').trim();
  text = text.replace(/^Other\s*\(please\s+specify\)\s*:\s*/i, '').trim();
  return text;
}

function inferCompensationCategory(value) {
  const text = String(value || '').toLowerCase();
  if (!text.trim()) return '';
  if (/\bunpaid\b|\bno(?:,)?\s*(?:it is|pay|compensation)?\s*(?:is)?\s*unpaid\b|without (?:pay|compensation)/i.test(text)) return 'Unpaid';
  if (/\bpaid\b|\bstipend\b|\bwage\b|\bhourly\b|[$]|\bcompensated\b|\bpaid internship\b/i.test(text)) return 'Paid';
  return '';
}

function inferOnlineCategory(...values) {
  const text = values.map((value) => String(value || '')).join('\n');
  return /\b(?:online|remote|remotely|virtual|virtually|telework|work from home|hybrid)\b/i.test(text)
    ? 'Online/Remote'
    : '';
}

function appendCategoryLabel(labels, label) {
  if (label && !labels.includes(label)) labels.push(label);
}

module.exports = {
  SUPPORTED_MAJORS,
  applySubmissions,
  extractFields,
  matchSubmission,
  parseSubmission,
  parseMajorLabels,
  normalizeLabel,
  getDomain,
  normalizeSemesters,
  normalizeHours,
  inferCompensationCategory,
  inferOnlineCategory,
  appendCategoryLabel
};
