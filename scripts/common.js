'use strict';

const fs = require('node:fs');
const path = require('node:path');
const cheerio = require('cheerio');

const ROOT = typeof __dirname === 'undefined' ? '' : path.resolve(__dirname, '..');
const INPUT_HTML = path.join(ROOT, 'input', 'original.html');
const JSON_PATH = path.join(ROOT, 'data', 'internships.json');
const XLSX_PATH = path.join(ROOT, 'output', 'internships.xlsx');
const HTML_PATH = path.join(ROOT, 'output', 'updated.html');
const STANDARD_FIELDS = [
  ['internshipsAvailable', 'Internship(s) Available'],
  ['responsibilities', 'Responsibilities'],
  ['training', 'Training'],
  ['compensation', 'Compensation'],
  ['address', 'Address'],
  ['contact', 'Contact']
];

function loadHtml(markup) {
  return cheerio.load(markup, null, false);
}

function normalizeText(value) {
  return String(value || '')
    .replace(/\u00a0/g, ' ')
    .replace(/\r\n?/g, '\n')
    .replace(/[ \t]*\n[ \t]*/g, '\n')
    .replace(/[ \t]{2,}/g, ' ')
    .trim();
}

function getNodeText(node) {
  if (!node) return '';
  if (node.type === 'text') return node.data || '';
  if (node.type === 'comment' || node.type === 'directive') return '';
  if (node.name === 'br') return '\n';
  const children = (node.children || []).map(getNodeText).join('');
  if (/^(p|div|li|ul|ol|blockquote|h[1-6]|pre|section|article)$/.test(node.name || '')) {
    return `\n${children}\n`;
  }
  return children;
}

function textFromContents($element) {
  return normalizeText(($element.contents().toArray() || []).map(getNodeText).join(''));
}

function serializeNodes(nodes) {
  return (nodes || []).map((node) => {
    if (node.type === 'text') return { type: 'text', value: node.data || '' };
    if (node.type === 'comment') return { type: 'comment', value: node.data || '' };
    if (node.type !== 'tag' && node.type !== 'script' && node.type !== 'style') return null;
    const attributes = {};
    for (const [key, value] of Object.entries(node.attribs || {})) attributes[key] = value;
    return {
      type: 'element',
      tag: node.name,
      attributes,
      children: serializeNodes(node.children)
    };
  }).filter(Boolean);
}

function fieldRecord($value) {
  const html = $value.html() || '';
  return {
    text: textFromContents($value),
    html,
    nodes: serializeNodes($value.contents().toArray()),
    present: textFromContents($value) !== ''
  };
}

function emptyField() {
  return { text: '', html: '', nodes: [], present: false, rowIndices: [] };
}

function mapLabelToField(label) {
  const normalized = normalizeText(label).replace(/:$/, '').toLowerCase();
  return STANDARD_FIELDS.find(([, display]) =>
    display.toLowerCase() === normalized
  )?.[0] || null;
}

function parsePanel($, $panel, panelIndex, categories) {
  const panelHtml = $panel.toString();
  const $content = $panel.find('.utrans-edit[title="Enter the panel content here."]').first();
  const $heading = $content.find('h1, h2, h3, h4, h5, h6, p.h4, .h4').filter((_, el) =>
    $(el).find('a').length > 0 || normalizeText($(el).text()) !== ''
  ).first();
  const $headingLink = $heading.find('a').first();
  const organization = normalizeText($headingLink.length ? $headingLink.text() : $heading.text());
  const website = $headingLink.attr('href') || '';
  const termsText = normalizeText($panel.find('.inst-filter-terms').first().text());
  const categoryCodes = [...new Set(termsText.match(/\bcat\d+\b/g) || [])];
  const fields = Object.fromEntries(STANDARD_FIELDS.map(([key]) => [key, emptyField()]));
  const extraRows = [];
  const $table = $content.find('table.uu-table').first();
  const rows = [];

  $table.find('tr').each((rowIndex, row) => {
    const $cells = $(row).children('td, th');
    if ($cells.length < 2) {
      if ($cells.length) {
        extraRows.push({ rowIndex, label: '', html: $(row).toString() });
      }
      return;
    }
    const $labelCell = $cells.eq(0);
    const label = normalizeText($labelCell.text()).replace(/:$/, '');
    const key = mapLabelToField(label);
    if (!key) {
      extraRows.push({
        rowIndex,
        label,
        labelHtml: $labelCell.html() || '',
        valueHtml: $cells.eq(1).html() || '',
        html: $(row).toString()
      });
      return;
    }
    const value = fieldRecord($cells.eq(1));
    rows.push({ key, rowIndex, value });
    const field = fields[key];
    if (field.rowIndices.length === 0) Object.assign(field, value);
    else {
      field.text = normalizeText([field.text, value.text].filter(Boolean).join('\n'));
      field.html += value.html;
      field.nodes.push(...value.nodes);
      field.present = field.present || value.present;
    }
    field.rowIndices.push(rowIndex);
  });

  const categorySet = new Set(categories.map((category) => category.code));
  const unknownCategoryCodes = categoryCodes.filter((code) => !categorySet.has(code));
  return {
    record: {
      id: $panel.attr('data-internship-id') || `internship-${String(panelIndex + 1).padStart(3, '0')}`,
      sourceOrder: panelIndex,
      organization,
      website,
      categoryCodes,
      fields,
      extraRows,
      panelHtml,
      originalPanelHtml: panelHtml,
      contentHtml: $content.html() || '',
      warnings: {
        missingContent: !$content.length,
        missingTable: !$table.length,
        unknownCategoryCodes
      }
    },
    rows
  };
}

function parseCategories($) {
  const categories = [];
  const $table = $('table[data-utrans="utransform-grid-filter-select"]').first();
  $table.find('tr').each((_, row) => {
    const $cells = $(row).children('td, th');
    const code = normalizeText($cells.eq(0).text());
    if (!/^cat\d+$/.test(code)) return;
    categories.push({ code, label: normalizeText($cells.eq(1).text()) });
  });
  return categories;
}

function validateRecords(records, categories) {
  const errors = [];
  const warnings = [];
  const ids = new Set();
  const categoryCodes = new Set(categories.map((category) => category.code));
  let malformedLinks = 0;
  let linksChecked = 0;
  let missingWebsites = 0;

  records.forEach((record, index) => {
    if (!record.id) errors.push(`Record ${index + 1} has no ID.`);
    else if (ids.has(record.id)) errors.push(`Duplicate ID "${record.id}".`);
    else ids.add(record.id);

    if (!normalizeText(record.organization)) errors.push(`Record ${record.id || index + 1} has no organization name.`);
    if (!Array.isArray(record.categoryCodes)) errors.push(`Record ${record.id} has invalid category assignments.`);
    else {
      for (const code of record.categoryCodes) {
        if (!categoryCodes.has(code)) errors.push(`Record ${record.id} uses unknown category "${code}".`);
      }
    }
    if (record.warnings?.missingContent || record.warnings?.missingTable) {
      warnings.push(`Record ${record.id}: content cell or .uu-table is missing; original panel retained.`);
    }
    if (!record.website) missingWebsites++;

    const $ = loadHtml(record.panelHtml || '');
    $('a').each((_, anchor) => {
      linksChecked++;
      const href = $(anchor).attr('href');
      if (!href || !isValidHref(href)) malformedLinks++;
    });
  });

  if (missingWebsites) warnings.push(`${missingWebsites} record(s) have no organization website link.`);
  if (malformedLinks) warnings.push(`${malformedLinks} of ${linksChecked} link(s) have a missing or malformed destination.`);
  return { errors, warnings, counts: { records: records.length, uniqueIds: ids.size, linksChecked, malformedLinks } };
}

function isValidHref(href) {
  const value = String(href).trim();
  if (!value) return false;
  if (/^\{\{f:\d+\}\}$/.test(value)) return true;
  if (/^(mailto:|tel:)/i.test(value)) return value.length > value.indexOf(':') + 1;
  if (/^(javascript:|data:|vbscript:)/i.test(value)) return false;
  if (/^https?:\/\//i.test(value)) {
    try {
      const url = new URL(value);
      return Boolean(url.hostname);
    } catch {
      return false;
    }
  }
  return !/\s/.test(value);
}

function escapeHtml(value) {
  return String(value)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

function plainTextToHtml(value) {
  return String(value)
    .replace(/\r\n?/g, '\n')
    .split(/\n{2,}/)
    .map((paragraph) => `<p>${paragraph.split('\n').map(escapeHtml).join('<br>')}</p>`)
    .join('');
}

function updateFieldHtml(panelHtml, fieldKey, newText) {
  const $ = loadHtml(panelHtml);
  const $panel = $('table.has-filter[data-utrans="utransform-panel"]').first();
  let $content = $panel.find('.utrans-edit[title="Enter the panel content here."]').first();
  if (!$content.length) {
    $content = $('<td class="utrans-edit" title="Enter the panel content here."></td>');
    $panel.find('tbody').first().append($('<tr></tr>').append($content));
  }
  let $table = $content.find('table.uu-table').first();
  if (!$table.length) {
    $table = $('<table class="uu-table"><tbody></tbody></table>');
    $content.append($table);
  }
  let $tbody = $table.find('tbody').first();
  if (!$tbody.length) {
    $tbody = $('<tbody></tbody>');
    $table.append($tbody);
  }
  const matched = [];
  $table.find('tr').each((_, row) => {
    const $cells = $(row).children('td, th');
    if ($cells.length >= 2 && mapLabelToField($cells.eq(0).text()) === fieldKey) matched.push($cells.eq(1));
  });
  if (!matched.length) {
    const label = STANDARD_FIELDS.find(([key]) => key === fieldKey)?.[1];
    if (!label) throw new Error(`Unknown field key "${fieldKey}".`);
    const valueHtml = newText === '' ? '' : plainTextToHtml(newText);
    $tbody.append(
      `<tr><td><strong>${escapeHtml(label)}:</strong></td><td>${valueHtml}</td></tr>`
    );
    return $.root().html();
  }
  matched.forEach(($cell, index) => {
    $cell.html(index === 0 && newText !== '' ? plainTextToHtml(newText) : '');
  });
  return $.root().html();
}

function updateOrganizationHtml(panelHtml, organization, website) {
  const $ = loadHtml(panelHtml);
  const $panel = $('table.has-filter[data-utrans="utransform-panel"]').first();
  const $content = $('.utrans-edit[title="Enter the panel content here."]').first();
  const $container = $content.length ? $content : $panel;
  let $heading = $content.find('h1, h2, h3, h4, h5, h6, p.h4, .h4').filter((_, el) =>
    $(el).find('a').length > 0
  ).first();
  if (!$heading.length) {
    $heading = $container.find('h1, h2, h3, h4, h5, h6, p.h4, .h4').filter((_, el) =>
      $(el).find('a').length > 0
    ).first();
  }
  if (!$heading.length) {
    $heading = $('<h2 class="h4"><strong></strong></h2>');
    $container.prepend($heading);
  }
  let $link = $heading.find('a').first();
  if (!$link.length) {
    const $strong = $heading.find('strong').first();
    if ($strong.length) $strong.empty().append('<a></a>');
    else $heading.empty().append('<strong><a></a></strong>');
    $link = $heading.find('a').first();
  }
  $link.text(organization);
  if (website) $link.attr('href', website);
  else $link.removeAttr('href');
  return $.root().html();
}

function updatePanelCategories(panelHtml, record) {
  const $ = loadHtml(panelHtml);
  const $panel = $('table.has-filter[data-utrans="utransform-panel"]').first();
  $panel.attr('data-internship-id', record.id);
  let $terms = $panel.find('.inst-filter-terms').first();
  if (!$terms.length) {
    $panel.prepend(`<tbody><tr><td class="utrans-instruction utrans-edit inst-filter-terms"><strong></strong></td></tr></tbody>`);
    $terms = $panel.find('.inst-filter-terms').first();
  }
  $terms.html(`<strong>${escapeHtml((record.categoryCodes || []).join(' '))}</strong>`);
  return $.root().html();
}

function createPanelHtml(record) {
  const terms = escapeHtml((record.categoryCodes || []).join(' '));
  const organization = escapeHtml(record.organization || '');
  const website = record.website ? ` href="${escapeHtml(record.website)}"` : '';
  const rows = STANDARD_FIELDS.map(([key, label]) => {
    const text = record.fields?.[key]?.text || '';
    if (!text.trim()) return '';
    return `<tr><td><strong>${escapeHtml(label)}:</strong></td><td>${plainTextToHtml(text)}</td></tr>`;
  }).filter(Boolean).join('');
  const fieldsTable = rows ? `<table class="uu-table"><tbody>${rows}</tbody></table>` : '';
  return `<table class="has-filter" data-utrans="utransform-panel" data-internship-id="${escapeHtml(record.id)}"><caption>&nbsp;</caption><tbody><tr><td class="utrans-instruction utrans-edit inst-filter-terms"><strong>${terms}</strong></td></tr><tr><td class="utrans-instruction inst-panel-default">&nbsp;</td></tr><tr><td class="utrans-instruction utrans-edit inst-panel-options"><strong>light-gray</strong></td></tr><tr><td class="utrans-edit" title="Enter the panel content here."><h2 class="h4"><strong><a${website}>${organization}</a></strong></h2>${fieldsTable}</td></tr></tbody></table>`;
}

function ensureDir(filePath) {
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
}

function readJson(filePath) {
  return JSON.parse(fs.readFileSync(filePath, 'utf8'));
}

function writeJson(filePath, value) {
  ensureDir(filePath);
  fs.writeFileSync(filePath, `${JSON.stringify(value, null, 2)}\n`, 'utf8');
}

function reportValidation(validation) {
  for (const message of validation.errors) console.error(`ERROR: ${message}`);
  for (const message of validation.warnings) console.warn(`WARNING: ${message}`);
  return validation.errors.length === 0;
}

module.exports = {
  ROOT, INPUT_HTML, JSON_PATH, XLSX_PATH, HTML_PATH, STANDARD_FIELDS,
  loadHtml, normalizeText, textFromContents, serializeNodes, fieldRecord,
  emptyField, parsePanel, parseCategories, validateRecords, isValidHref,
  escapeHtml, plainTextToHtml, updateFieldHtml, updateOrganizationHtml,
  updatePanelCategories, createPanelHtml, ensureDir, readJson, writeJson,
  reportValidation
};
