'use strict';

const fs = require('node:fs');
const JSZip = require('jszip');

function appendToCollection(xml, name, content) {
  const expression = new RegExp(`<${name} count="(\\d+)"([^>]*)>([\\s\\S]*?)</${name}>`);
  const match = xml.match(expression);
  if (!match) throw new Error(`Workbook styles are missing the ${name} collection.`);
  const count = Number(match[1]);
  return {
    xml: xml.replace(expression, `<${name} count="${count + content.length}"$2>$3${content.join('')}</${name}>`),
    firstIndex: count
  };
}

function insertBefore(xml, tag, markup) {
  const marker = `<${tag}`;
  const index = xml.indexOf(marker);
  if (index < 0) throw new Error(`Worksheet XML is missing the ${marker} element.`);
  return `${xml.slice(0, index)}${markup}${xml.slice(index)}`;
}

function freezeHeader(xml) {
  const pane = '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/><selection pane="bottomLeft" activeCell="A2" sqref="A2"/>';
  if (/<sheetView\b[^>]*\/>/.test(xml)) {
    return xml.replace(/<sheetView\b([^>]*)\/>/, `<sheetView$1>${pane}</sheetView>`);
  }
  if (/<sheetView\b[^>]*>/.test(xml)) {
    return xml.replace(/(<sheetView\b[^>]*>)/, `$1${pane}`);
  }
  return insertBefore(xml, 'cols', `<sheetViews><sheetView workbookViewId="0">${pane}</sheetView></sheetViews>`);
}

function styleCells(xml, headerStyle, bodyStyle) {
  return xml.replace(/<c\b([^>]*)>/g, (cell, attributes) => {
    const ref = attributes.match(/\br="([A-Z]+)(\d+)"/);
    if (!ref) return cell;
    const style = Number(ref[2]) === 1 ? headerStyle : bodyStyle;
    const updated = /\bs="\d+"/.test(attributes)
      ? attributes.replace(/\bs="\d+"/, `s="${style}"`)
      : `${attributes} s="${style}"`;
    return `<c${updated}>`;
  });
}

function addDataValidations(xml, lastRow) {
  if (lastRow < 2) return xml;
  const validations = `<dataValidations count="2"><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="H2:H${lastRow}"><formula1>"Paid,Unpaid,Stipend,Varies,Volunteer,To be discussed"</formula1></dataValidation><dataValidation type="list" allowBlank="1" showInputMessage="1" showErrorMessage="1" sqref="K2:K${lastRow}"><formula1>"Keep,Delete"</formula1></dataValidation></dataValidations>`;
  const laterWorksheetElement = xml.search(/<(?:hyperlinks|printOptions|pageMargins|pageSetup|headerFooter|rowBreaks|colBreaks|customProperties|cellWatches|ignoredErrors|smartTags|drawing|legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b/);
  if (laterWorksheetElement !== -1) {
    return `${xml.slice(0, laterWorksheetElement)}${validations}${xml.slice(laterWorksheetElement)}`;
  }
  return xml.replace('</worksheet>', `${validations}</worksheet>`);
}

async function finalizeWorkbook(filePath, internshipRows) {
  const zip = await JSZip.loadAsync(fs.readFileSync(filePath));
  const stylesFile = zip.file('xl/styles.xml');
  if (!stylesFile) throw new Error('Generated workbook is missing xl/styles.xml.');
  let styles = await stylesFile.async('string');
  const fonts = appendToCollection(styles, 'fonts', ['<font><b/></font>']);
  styles = fonts.xml;
  const formats = appendToCollection(styles, 'cellXfs', [
    `<xf numFmtId="0" fontId="${fonts.firstIndex}" fillId="0" borderId="0" xfId="0" applyFont="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>`,
    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>'
  ]);
  styles = formats.xml;
  zip.file('xl/styles.xml', styles);

  for (const sheetName of ['xl/worksheets/sheet1.xml', 'xl/worksheets/sheet2.xml']) {
    const sheetFile = zip.file(sheetName);
    if (!sheetFile) throw new Error(`Generated workbook is missing ${sheetName}.`);
    let worksheet = await sheetFile.async('string');
    worksheet = freezeHeader(worksheet);
    worksheet = styleCells(worksheet, formats.firstIndex, formats.firstIndex + 1);
    if (sheetName.endsWith('sheet1.xml')) worksheet = addDataValidations(worksheet, internshipRows + 1);
    zip.file(sheetName, worksheet);
  }

  const output = await zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE', compressionOptions: { level: 6 } });
  fs.writeFileSync(filePath, output);
}

module.exports = { finalizeWorkbook };
