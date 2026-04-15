import ExcelJS from 'exceljs';

const TARGET_SHEET_HINT = ['Протокол', 'Заявка'];
const DATA_START_ROW = 12;
const A6_PLACEHOLDER =
  'Съгласно изтичащия срок на метрологична годност на индивидуалните ' +
  'разпределители за отчитане на потребената топлинна енергия, Ви уведомяваме, ' +
  'че е необходимо да бъде извършена подмяна на разпределителите тип RME в ' +
  'посочената сграда – етажна собственост. Моля, запознайте се с условията и ' +
  'потвърдете заявката, като подпишете настоящия протокол.';

async function loadWorkbook(arrayBuffer) {
  const wb = new ExcelJS.Workbook();
  await wb.xlsx.load(arrayBuffer);
  return wb;
}

function findTargetSheet(wb) {
  const ws = wb.worksheets.find((w) =>
    TARGET_SHEET_HINT.every((k) => w.name.includes(k))
  );
  if (!ws) throw new Error("Не е намерен лист 'Протокол Заявка' във файла.");
  return ws;
}

function cellText(cell) {
  if (cell == null) return '';
  const v = cell.value;
  if (v == null) return '';
  if (typeof v === 'object') {
    if ('result' in v) return v.result == null ? '' : String(v.result);
    if ('text' in v) return String(v.text);
    if ('richText' in v) return v.richText.map((r) => r.text).join('');
  }
  return String(v);
}

/**
 * Извлича уникалните етажни собствености от общия файл.
 * @param {ArrayBuffer} arrayBuffer
 * @returns {Promise<Array<{street:string, entrance:string, rows:number[], address:string}>>}
 */
export async function extractEsList(arrayBuffer) {
  const wb = await loadWorkbook(arrayBuffer);
  const ws = findTargetSheet(wb);
  const address = cellText(ws.getCell(3, 6));
  const groups = new Map();
  const lastRow = ws.rowCount;
  for (let r = DATA_START_ROW; r <= lastRow; r++) {
    const street = cellText(ws.getCell(r, 2)).trim();
    const entrance = cellText(ws.getCell(r, 3)).trim();
    const holder = cellText(ws.getCell(r, 6)).trim();
    if (!street || !holder) continue;
    // Пропусни футъри / подписни редове (street трябва да е номер на блок)
    if (!/^\d+[\w.-]*$/.test(street)) continue;
    const key = `${street}|${entrance}`;
    if (!groups.has(key)) {
      groups.set(key, { street, entrance, rows: [], address });
    }
    groups.get(key).rows.push(r);
  }
  return Array.from(groups.values());
}

/**
 * Конвертира формулите в листа в техните стойности.
 */
function flattenFormulas(ws) {
  ws.eachRow({ includeEmpty: false }, (row) => {
    row.eachCell({ includeEmpty: false }, (cell) => {
      const v = cell.value;
      if (v && typeof v === 'object' && ('formula' in v || 'sharedFormula' in v)) {
        cell.value = v.result == null ? null : v.result;
      }
    });
  });
}

/**
 * Генерира .xlsx файл само за избраната ЕС.
 * @returns {Promise<Blob>}
 */
export async function generateSingleEs(arrayBuffer, street, entrance) {
  const wb = await loadWorkbook(arrayBuffer);
  const ws = findTargetSheet(wb);

  // Премахни останалите листове (Template 1)
  const keepName = ws.name;
  wb.worksheets
    .filter((w) => w.name !== keepName)
    .forEach((w) => wb.removeWorksheet(w.id));

  // Формули → стойности
  flattenFormulas(ws);

  // Съберем кои редове да изтрием
  const toDelete = [];
  const lastRow = ws.rowCount;
  for (let r = DATA_START_ROW; r <= lastRow; r++) {
    const s = cellText(ws.getCell(r, 2)).trim();
    const e = cellText(ws.getCell(r, 3)).trim();
    const h = cellText(ws.getCell(r, 6)).trim();
    if (!s || !h) continue;
    if (s !== street || e !== entrance) toDelete.push(r);
  }
  // Изтрий отзад напред
  toDelete.sort((a, b) => b - a).forEach((r) => ws.spliceRows(r, 1));

  // Пренумерирай колона A
  let seq = 1;
  for (let r = DATA_START_ROW; r <= ws.rowCount; r++) {
    const s = cellText(ws.getCell(r, 2)).trim();
    const h = cellText(ws.getCell(r, 6)).trim();
    if (s && h) {
      ws.getCell(r, 1).value = seq++;
    }
  }

  // Placeholder текст в A6
  const a6 = ws.getCell('A6');
  a6.value = A6_PLACEHOLDER;
  a6.alignment = { wrapText: true, vertical: 'top', horizontal: 'left' };
  ws.getRow(6).height = 90;

  // Принт настройки
  ws.pageSetup = {
    ...ws.pageSetup,
    orientation: 'portrait',
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 1,
    printArea: `A1:K${ws.rowCount}`,
    margins: { left: 0.3, right: 0.3, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 },
  };

  const out = await wb.xlsx.writeBuffer();
  return new Blob([out], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
}

export function safeFilename(s) {
  return s.replace(/[^\p{L}\p{N} .\-_(),]/gu, '_').trim();
}

const HEADER_ROW = 11;
const PDF_COLS = 11;

function rowTexts(ws, r, nCols) {
  const out = [];
  for (let c = 1; c <= nCols; c++) {
    out.push(cellText(ws.getCell(r, c)).trim());
  }
  return out;
}

function escapeHtml(s) {
  return String(s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

/**
 * Извлича HTML съдържание за печат/PDF на избраната ЕС.
 */
export async function buildEsPrintHtml(arrayBuffer, street, entrance) {
  const wb = await loadWorkbook(arrayBuffer);
  const ws = findTargetSheet(wb);
  flattenFormulas(ws);

  const address = cellText(ws.getCell(3, 6)).trim();
  const headers = rowTexts(ws, HEADER_ROW, PDF_COLS);

  const body = [];
  let seq = 1;
  const lastRow = ws.rowCount;
  for (let r = DATA_START_ROW; r <= lastRow; r++) {
    const s = cellText(ws.getCell(r, 2)).trim();
    const e = cellText(ws.getCell(r, 3)).trim();
    const h = cellText(ws.getCell(r, 6)).trim();
    if (!s || !h) continue;
    if (!/^\d+[\w.-]*$/.test(s)) continue;
    if (s !== street || e !== entrance) continue;
    const cells = rowTexts(ws, r, PDF_COLS);
    cells[0] = String(seq++);
    body.push(cells);
  }

  const title = `Протокол-Заявка - бл.${street}${entrance ? ' вх.' + entrance : ''}`;
  const headerRow = headers.map((h) => `<th>${escapeHtml(h)}</th>`).join('');
  const bodyRows = body
    .map(
      (row) =>
        `<tr>${row.map((c) => `<td>${escapeHtml(c)}</td>`).join('')}</tr>`
    )
    .join('');

  return `<!DOCTYPE html>
<html lang="bg">
<head>
<meta charset="UTF-8">
<title>${escapeHtml(title)}</title>
<style>
  @page { size: A4 portrait; margin: 10mm; }
  body { font-family: Arial, "Segoe UI", sans-serif; font-size: 9pt; color: #000; margin: 0; }
  h1 { font-size: 13pt; text-align: center; margin: 0 0 4px; }
  .sub { text-align: center; font-size: 10pt; margin-bottom: 10px; }
  .intro { text-align: justify; font-size: 9pt; margin-bottom: 10px; }
  table { width: 100%; border-collapse: collapse; table-layout: fixed; }
  th, td { border: 1px solid #555; padding: 3px 4px; word-wrap: break-word; font-size: 8pt; vertical-align: top; }
  th { background: #eee; }
  .sig { margin-top: 30px; font-size: 9pt; }
  .toolbar { position: fixed; top: 10px; right: 10px; }
  .toolbar button { padding: 8px 14px; font-size: 13px; cursor: pointer; }
  @media print { .toolbar { display: none; } }
</style>
</head>
<body>
  <div class="toolbar">
    <button onclick="window.print()">🖨 Принтирай / Запази като PDF</button>
  </div>
  <h1>Протокол-Заявка за подмяна на разпределители RME</h1>
  <div class="sub">Адрес: ${escapeHtml(address)} &nbsp;•&nbsp; бл. ${escapeHtml(
    street
  )}${entrance ? ', вх. ' + escapeHtml(entrance) : ''}</div>
  <div class="intro">${escapeHtml(A6_PLACEHOLDER)}</div>
  <table>
    <thead><tr>${headerRow}</tr></thead>
    <tbody>${bodyRows}</tbody>
  </table>
  <div class="sig">Подпис на Домоуправителя: ____________________ &nbsp;&nbsp;&nbsp; Дата: ____________</div>
  <script>window.addEventListener('load', () => setTimeout(() => window.print(), 300));</script>
</body>
</html>`;
}

/**
 * Отваря нов прозорец с форматирана заявка за печат/Save as PDF.
 */
export async function openEsPrintWindow(arrayBuffer, street, entrance) {
  const html = await buildEsPrintHtml(arrayBuffer, street, entrance);
  const w = window.open('', '_blank');
  if (!w) throw new Error('Блокиран popup. Разрешете popup-и за този сайт.');
  w.document.open();
  w.document.write(html);
  w.document.close();
}
