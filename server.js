const http = require('http');
const fs = require('fs');
const path = require('path');
const zlib = require('zlib');
const crypto = require('crypto');
const os = require('os');
const { pathToFileURL } = require('url');

const ROOT = __dirname;
const PUBLIC_DIR = path.join(ROOT, 'public');
const MATERIALS_FILE = path.join(ROOT, 'excel', '재질정보.xlsx');
const ITEMS_FILE = path.join(ROOT, 'excel', '품목내역.xlsx');
const CUSTOMERS_FILE = path.join(ROOT, 'excel', '거래처내역.xlsx');
const ORDERS_WORKBOOK = process.env.ORDERS_WORKBOOK || path.join(ROOT, 'excel', '주문내역.xlsx');
const EMAIL_PREVIEWS_FILE = process.env.EMAIL_PREVIEWS_FILE || path.join(ROOT, 'data', 'email-previews.json');
const EMAIL_OUTBOX_DIR = process.env.EMAIL_OUTBOX_DIR || path.join(ROOT, 'data', 'outbox');
const PORT = Number(process.env.PORT || 3000);
let spreadsheetToolPromise;
let workbookEditQueue = Promise.resolve();

function readZipEntries(filePath) {
  const zip = fs.readFileSync(filePath);
  let eocd = -1;
  for (let i = zip.length - 22; i >= Math.max(0, zip.length - 65557); i--) {
    if (zip.readUInt32LE(i) === 0x06054b50) { eocd = i; break; }
  }
  if (eocd < 0) throw new Error('엑셀 파일의 ZIP 구조를 읽을 수 없습니다.');
  const count = zip.readUInt16LE(eocd + 10);
  let offset = zip.readUInt32LE(eocd + 16);
  const entries = new Map();
  for (let i = 0; i < count; i++) {
    if (zip.readUInt32LE(offset) !== 0x02014b50) throw new Error('엑셀 파일의 ZIP 항목이 올바르지 않습니다.');
    const method = zip.readUInt16LE(offset + 10);
    const compressedSize = zip.readUInt32LE(offset + 20);
    const nameLength = zip.readUInt16LE(offset + 28);
    const extraLength = zip.readUInt16LE(offset + 30);
    const commentLength = zip.readUInt16LE(offset + 32);
    const localOffset = zip.readUInt32LE(offset + 42);
    const name = zip.toString('utf8', offset + 46, offset + 46 + nameLength);
    const localNameLength = zip.readUInt16LE(localOffset + 26);
    const localExtraLength = zip.readUInt16LE(localOffset + 28);
    const dataOffset = localOffset + 30 + localNameLength + localExtraLength;
    const compressed = zip.subarray(dataOffset, dataOffset + compressedSize);
    let data;
    if (method === 0) data = compressed;
    else if (method === 8) data = zlib.inflateRawSync(compressed);
    else throw new Error(`지원하지 않는 엑셀 압축 방식입니다: ${method}`);
    entries.set(name, data.toString('utf8'));
    offset += 46 + nameLength + extraLength + commentLength;
  }
  return entries;
}

function decodeXml(value) {
  return value.replace(/&(#x[\da-f]+|#\d+|amp|lt|gt|quot|apos);/gi, (_, entity) => {
    if (entity[0] === '#') return String.fromCodePoint(entity[1].toLowerCase() === 'x' ? parseInt(entity.slice(2), 16) : parseInt(entity.slice(1), 10));
    return { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'" }[entity.toLowerCase()];
  });
}

function xmlText(xml) {
  return [...xml.matchAll(/<(?:\w+:)?t(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?t>/g)].map(match => decodeXml(match[1])).join('');
}

function columnIndex(cellRef) {
  const letters = cellRef.match(/[A-Z]+/i)?.[0]?.toUpperCase() || 'A';
  return [...letters].reduce((index, letter) => index * 26 + letter.charCodeAt(0) - 64, 0) - 1;
}

function readMaterials() {
  const archive = readZipEntries(MATERIALS_FILE);
  const sharedStrings = [...(archive.get('xl/sharedStrings.xml') || '').matchAll(/<si(?:\s[^>]*)?>([\s\S]*?)<\/si>/g)].map(match => xmlText(match[1]));
  const sheet = archive.get('xl/worksheets/sheet1.xml');
  if (!sheet) throw new Error('재질정보.xlsx에 첫 번째 시트가 없습니다.');
  const rows = [...sheet.matchAll(/<row(?:\s[^>]*)?>([\s\S]*?)<\/row>/g)].map(rowMatch => {
    const row = [];
    for (const cell of rowMatch[1].matchAll(/<c\b([^>]*)>([\s\S]*?)<\/c>/g)) {
      const ref = cell[1].match(/\br="([A-Z]+\d+)"/i)?.[1] || 'A1';
      const type = cell[1].match(/\bt="([^"]+)"/)?.[1];
      const raw = cell[2].match(/<v>([\s\S]*?)<\/v>/)?.[1] ?? '';
      const inline = cell[2].match(/<is>([\s\S]*?)<\/is>/)?.[1];
      let value = inline ? xmlText(inline) : decodeXml(raw);
      if (type === 's' && value !== '') value = sharedStrings[Number(value)] ?? '';
      row[columnIndex(ref)] = value;
    }
    return row;
  });
  if (rows.length < 2) return [];
  const headers = rows[0];
  const keyMap = {
    '재질코드': 'code',
    '재질명': 'name',
    '계산용밀도_g_cm3': 'density',
    '사용여부': 'active',
    '비고': 'note'
  };
  return rows.slice(1).filter(row => row.some(value => value != null && value !== '')).map(row => {
    const material = {};
    headers.forEach((header, index) => {
      const key = keyMap[header] || header;
      let value = row[index] ?? '';
      if (key === 'density' && value !== '') value = Number(value);
      material[key] = value;
    });
    return material;
  });
}

function readItems() {
  const archive = readZipEntries(ITEMS_FILE);
  const sharedStrings = [...(archive.get('xl/sharedStrings.xml') || '').matchAll(/<si(?:\s[^>]*)?>([\s\S]*?)<\/si>/g)].map(match => xmlText(match[1]));
  const sheet = archive.get('xl/worksheets/sheet1.xml');
  if (!sheet) throw new Error('품목내역.xlsx에 첫 번째 시트가 없습니다.');
  const rows = [...sheet.matchAll(/<row(?:\s[^>]*)?>([\s\S]*?)<\/row>/g)].map(rowMatch => {
    const row = [];
    for (const cell of rowMatch[1].matchAll(/<c\b([^>]*)>([\s\S]*?)<\/c>/g)) {
      const ref = cell[1].match(/\br="([A-Z]+\d+)"/i)?.[1] || 'A1';
      const type = cell[1].match(/\bt="([^"]+)"/)?.[1];
      const raw = cell[2].match(/<v>([\s\S]*?)<\/v>/)?.[1] ?? '';
      const inline = cell[2].match(/<is>([\s\S]*?)<\/is>/)?.[1];
      let value = inline ? xmlText(inline) : decodeXml(raw);
      if (type === 's' && value !== '') value = sharedStrings[Number(value)] ?? '';
      row[columnIndex(ref)] = value;
    }
    return row;
  });
  if (rows.length < 2) return [];
  const headers = rows[0];
  const fields = { '품목코드': 'code', '품목명': 'name', '규격': 'spec', '단위': 'unit', '사용여부': 'active' };
  return rows.slice(1).filter(row => row.some(value => value != null && value !== '')).map(row => {
    const item = {};
    headers.forEach((header, index) => { item[fields[header] || header] = row[index] ?? ''; });
    return item;
  });
}

function readCustomers() {
  const archive = readZipEntries(CUSTOMERS_FILE);
  const sharedStrings = [...(archive.get('xl/sharedStrings.xml') || '').matchAll(/<si(?:\s[^>]*)?>([\s\S]*?)<\/si>/g)].map(match => xmlText(match[1]));
  const sheet = archive.get('xl/worksheets/sheet1.xml');
  if (!sheet) throw new Error('거래처내역.xlsx에 첫 번째 시트가 없습니다.');
  const rows = [...sheet.matchAll(/<row(?:\s[^>]*)?>([\s\S]*?)<\/row>/g)].map(rowMatch => {
    const row = [];
    for (const cell of rowMatch[1].matchAll(/<c\b([^>]*)>([\s\S]*?)<\/c>/g)) {
      const ref = cell[1].match(/\br="([A-Z]+\d+)"/i)?.[1] || 'A1';
      const type = cell[1].match(/\bt="([^"]+)"/)?.[1];
      const raw = cell[2].match(/<v>([\s\S]*?)<\/v>/)?.[1] ?? '';
      const inline = cell[2].match(/<is>([\s\S]*?)<\/is>/)?.[1];
      let value = inline ? xmlText(inline) : decodeXml(raw);
      if (type === 's' && value !== '') value = sharedStrings[Number(value)] ?? '';
      row[columnIndex(ref)] = value;
    }
    return row;
  });
  if (rows.length < 2) return [];
  const headers = rows[0];
  const fields = { '거래처코드': 'code', '거래처명': 'name', '담당자': 'manager', '이메일': 'email', '전화번호': 'phone', '사용여부': 'active' };
  return rows.slice(1).filter(row => row.some(value => value != null && value !== '')).map(row => {
    const customer = {};
    headers.forEach((header, index) => { customer[fields[header] || header] = row[index] ?? ''; });
    return customer;
  });
}

function readOrders() {
  const archive = readZipEntries(ORDERS_WORKBOOK);
  const sharedStrings = [...(archive.get('xl/sharedStrings.xml') || '').matchAll(/<(?:\w+:)?si(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?si>/g)].map(match => xmlText(match[1]));
  const sheet = archive.get('xl/worksheets/sheet1.xml');
  if (!sheet) throw new Error('주문내역.xlsx에 주문 시트가 없습니다.');
  const rows = [...sheet.matchAll(/<(?:\w+:)?row(?:\s[^>]*)?>([\s\S]*?)<\/(?:\w+:)?row>/g)].map(rowMatch => {
    const row = [];
    for (const cell of rowMatch[1].matchAll(/<(?:\w+:)?c\b([^>]*)>([\s\S]*?)<\/(?:\w+:)?c>/g)) {
      const ref = cell[1].match(/\br="([A-Z]+\d+)"/i)?.[1] || 'A1';
      const type = cell[1].match(/\bt="([^"]+)"/)?.[1];
      const raw = cell[2].match(/<(?:\w+:)?v>([\s\S]*?)<\/(?:\w+:)?v>/)?.[1] ?? '';
      const inline = cell[2].match(/<(?:\w+:)?is>([\s\S]*?)<\/(?:\w+:)?is>/)?.[1];
      let value = inline ? xmlText(inline) : decodeXml(raw);
      if (type === 's' && value !== '') value = sharedStrings[Number(value)] ?? '';
      row[columnIndex(ref)] = value;
    }
    return row;
  });
  if (rows.length < 2) return [];
  const headers = rows[0];
  const fields = {
    '요청ID': 'requestId', '접수일시': 'createdAt', '거래처코드': 'customerCode', '거래처명': 'customerName',
    '담당자': 'customerManager', '품목코드': 'itemCode', '품목명': 'itemName', '규격': 'itemSpec',
    '재질코드': 'materialCode', '재질명': 'materialName', '적용밀도_g_cm3': 'appliedDensityGcm3',
    '개당부피_cm3': 'volumeCm3', '수량': 'quantity', '개당중량_kg': 'unitWeightKg', '총중량_kg': 'totalWeightKg'
  };
  const numericFields = new Set(['appliedDensityGcm3', 'volumeCm3', 'quantity', 'unitWeightKg', 'totalWeightKg']);
  return rows.slice(1).filter(row => row.some(value => value != null && value !== '')).map(row => {
    const order = {};
    headers.forEach((header, index) => {
      const key = fields[header];
      if (!key) return;
      let value = row[index] ?? '';
      if (numericFields.has(key) && value !== '') value = Number(value);
      if (key === 'createdAt' && value !== '' && Number.isFinite(Number(value))) {
        value = new Date((Number(value) - 25569) * 86_400_000).toISOString();
      }
      order[key] = value;
    });
    return order;
  });
}

function withWorkbookEditLock(action) {
  const operation = workbookEditQueue.then(action, action);
  workbookEditQueue = operation.catch(() => undefined);
  return operation;
}

async function getOrderWorkbookApi() {
  if (!spreadsheetToolPromise) {
    const modulePath = process.env.ARTIFACT_TOOL_MODULE || path.join(os.homedir(), '.cache', 'codex-runtimes', 'codex-primary-runtime', 'dependencies', 'node', 'node_modules', '@oai', 'artifact-tool', 'dist', 'artifact_tool.mjs');
    spreadsheetToolPromise = import(pathToFileURL(modulePath).href).catch(error => {
      spreadsheetToolPromise = null;
      throw new Error(`엑셀 저장 모듈을 불러오지 못했습니다: ${error.message}`);
    });
  }
  return spreadsheetToolPromise;
}

function validateOrderSheet(sheet) {
  const expectedHeaders = ['요청ID', '접수일시', '거래처코드', '거래처명', '담당자', '품목코드', '품목명', '규격', '재질코드', '재질명', '적용밀도_g_cm3', '개당부피_cm3', '수량', '개당중량_kg', '총중량_kg'];
  const actualHeaders = sheet.getRange('A1:O1').values[0];
  if (expectedHeaders.some((header, index) => actualHeaders[index] !== header)) {
    throw new Error('주문 시트의 헤더가 예상과 달라 저장을 중단했습니다.');
  }
}

async function saveOrderWorkbook(workbook, spreadsheetApi) {
  workbook.recalculate();
  const temporaryFile = `${ORDERS_WORKBOOK}.${process.pid}.${Date.now()}.tmp.xlsx`;
  const inspectFile = `${temporaryFile}.inspect.ndjson`;
  try {
    const output = await spreadsheetApi.SpreadsheetFile.exportXlsx(workbook);
    await output.save(temporaryFile);
    fs.renameSync(temporaryFile, ORDERS_WORKBOOK);
  } finally {
    if (fs.existsSync(temporaryFile)) fs.unlinkSync(temporaryFile);
    if (fs.existsSync(inspectFile)) fs.unlinkSync(inspectFile);
  }
}

async function writeOrderToWorkbook(order) {
  return withWorkbookEditLock(async () => {
    const existingOrders = readOrders();
    const previousOrder = existingOrders.find(entry => entry.requestId === order.requestId);
    if (previousOrder) {
      const sameRequest = previousOrder.itemCode === order.itemCode
        && previousOrder.customerCode === order.customerCode
        && previousOrder.materialCode === order.materialCode
        && previousOrder.volumeCm3 === order.volumeCm3
        && previousOrder.quantity === order.quantity;
      if (!sameRequest) {
        const error = new Error('같은 요청 ID로 다른 주문 값이 이미 저장되어 있습니다.');
        error.statusCode = 409;
        throw error;
      }
      return { order: previousOrder, duplicate: true };
    }

    const spreadsheetApi = await getOrderWorkbookApi();
    const workbook = await spreadsheetApi.SpreadsheetFile.importXlsx(await spreadsheetApi.FileBlob.load(ORDERS_WORKBOOK));
    const sheet = workbook.worksheets.getItem('주문');
    if (!sheet) throw new Error('주문내역.xlsx에서 "주문" 시트를 찾을 수 없습니다.');
    validateOrderSheet(sheet);
    const rowNumber = existingOrders.length + 2;
    sheet.getRange(`A${rowNumber}:O${rowNumber}`).values = [[
      order.requestId, order.createdAt, order.customerCode, order.customerName, order.customerManager,
      order.itemCode, order.itemName, order.itemSpec, order.materialCode, order.materialName,
      order.appliedDensityGcm3, order.volumeCm3, order.quantity, order.unitWeightKg, order.totalWeightKg
    ]];
    sheet.getRange(`B${rowNumber}`).format.numberFormat = 'yyyy-mm-dd hh:mm:ss';
    await saveOrderWorkbook(workbook, spreadsheetApi);
    return { order, duplicate: false };
  });
}

async function deleteOrderFromWorkbook(requestId) {
  return withWorkbookEditLock(async () => {
    const existingOrders = readOrders();
    if (!existingOrders.some(order => order.requestId === requestId)) return false;

    const spreadsheetApi = await getOrderWorkbookApi();
    const workbook = await spreadsheetApi.SpreadsheetFile.importXlsx(await spreadsheetApi.FileBlob.load(ORDERS_WORKBOOK));
    const sheet = workbook.worksheets.getItem('주문');
    if (!sheet) throw new Error('주문내역.xlsx에서 "주문" 시트를 찾을 수 없습니다.');
    validateOrderSheet(sheet);
    const rows = sheet.getRange(`A2:O${existingOrders.length + 1}`).values;
    const matchingIndex = rows.findIndex(row => String(row[0] ?? '') === requestId);
    if (matchingIndex < 0) return false;
    rows.splice(matchingIndex, 1);
    const lastDataRow = existingOrders.length + 1;
    if (rows.length) sheet.getRange(`A2:O${lastDataRow - 1}`).values = rows;
    sheet.getRange(`A${lastDataRow}:O${lastDataRow}`).clear({ applyTo: 'contents' });
    await saveOrderWorkbook(workbook, spreadsheetApi);
    return true;
  });
}

function readJsonBody(req) {
  return new Promise((resolve, reject) => {
    let body = '';
    req.setEncoding('utf8');
    req.on('data', chunk => {
      body += chunk;
      if (body.length > 16_384) {
        const error = new Error('요청 본문이 너무 큽니다.');
        error.statusCode = 413;
        reject(error);
        req.destroy();
      }
    });
    req.on('end', () => {
      try { resolve(JSON.parse(body || '{}')); }
      catch { const error = new Error('JSON 요청 본문을 읽을 수 없습니다.'); error.statusCode = 400; reject(error); }
    });
    req.on('error', reject);
  });
}

function sendJson(res, statusCode, payload) {
  res.writeHead(statusCode, { 'Content-Type': 'application/json; charset=utf-8' });
  res.end(JSON.stringify(payload));
}

function readEmailPreviews() {
  if (!fs.existsSync(EMAIL_PREVIEWS_FILE)) return [];
  const previews = JSON.parse(fs.readFileSync(EMAIL_PREVIEWS_FILE, 'utf8'));
  if (!Array.isArray(previews)) throw new Error('메일 미리보기 기록 형식이 올바르지 않습니다.');
  return previews;
}

function writeJsonAtomically(filePath, value) {
  fs.mkdirSync(path.dirname(filePath), { recursive: true });
  const temporaryFile = `${filePath}.${process.pid}.${Date.now()}.tmp`;
  try {
    fs.writeFileSync(temporaryFile, JSON.stringify(value, null, 2), 'utf8');
    fs.renameSync(temporaryFile, filePath);
  } finally {
    if (fs.existsSync(temporaryFile)) fs.unlinkSync(temporaryFile);
  }
}

function emailBodyForOrder(order) {
  return [
    '안녕하세요,',
    '',
    '아래 저장된 주문 내용을 확인해 주세요.',
    `요청 ID: ${order.requestId}`,
    `거래처: ${order.customerCode} · ${order.customerName}${order.customerManager ? ` (담당자 ${order.customerManager})` : ''}`,
    `품목: ${order.itemCode} · ${order.itemName} (${order.itemSpec})`,
    `재질: ${order.materialCode} · ${order.materialName}`,
    `적용 밀도: ${order.appliedDensityGcm3} g/cm³`,
    `개당 부피: ${order.volumeCm3} cm³`,
    `수량: ${order.quantity}`,
    `개당 중량: ${order.unitWeightKg} kg`,
    `총중량: ${order.totalWeightKg} kg`,
    '',
    '감사합니다.'
  ].join('\n');
}

function getMailPreview(requestId) {
  const order = readOrders().find(entry => entry.requestId === requestId);
  if (!order) { const error = new Error('저장된 요청 ID를 찾을 수 없습니다.'); error.statusCode = 404; throw error; }
  const previous = readEmailPreviews().find(entry => entry.requestId === requestId);
  const customer = readCustomers().find(entry => entry.code === order.customerCode);
  return {
    requestId,
    recipient: previous?.recipient || customer?.email || '',
    subject: `주문 내용 확인 요청 (${order.requestId})`,
    body: emailBodyForOrder(order),
    previewOnly: true,
    alreadyCreated: Boolean(previous),
    downloadUrl: previous ? `/api/mail/preview/${encodeURIComponent(requestId)}/file` : null
  };
}

async function createMailPreview(requestId, recipient) {
  const preview = getMailPreview(requestId);
  const existingPreviews = readEmailPreviews();
  const existing = existingPreviews.find(entry => entry.requestId === requestId);
  if (existing) {
    if (existing.recipient !== recipient) {
      const error = new Error('이 요청 ID에는 이미 다른 수신자의 미리보기 파일이 있습니다.');
      error.statusCode = 409;
      throw error;
    }
    return { preview: { ...existing, duplicate: true, previewOnly: true, downloadUrl: `/api/mail/preview/${encodeURIComponent(requestId)}/file` } };
  }

  const fileName = `${crypto.createHash('sha256').update(requestId).digest('hex')}.eml`;
  const subject = `주문 내용 확인 요청 (${requestId})`;
  const encodedSubject = `=?UTF-8?B?${Buffer.from(subject, 'utf8').toString('base64')}?=`;
  const encodedBody = Buffer.from(preview.body, 'utf8').toString('base64').match(/.{1,76}/g)?.join('\r\n') || '';
  const eml = [
    `To: ${recipient}`,
    `Subject: ${encodedSubject}`,
    'MIME-Version: 1.0',
    'Content-Type: text/plain; charset=UTF-8',
    'Content-Transfer-Encoding: base64',
    '',
    encodedBody,
    ''
  ].join('\r\n');
  fs.mkdirSync(EMAIL_OUTBOX_DIR, { recursive: true });
  const filePath = path.join(EMAIL_OUTBOX_DIR, fileName);
  const tempPath = `${filePath}.${process.pid}.${Date.now()}.tmp`;
  try {
    fs.writeFileSync(tempPath, eml, 'utf8');
    fs.renameSync(tempPath, filePath);
  } finally {
    if (fs.existsSync(tempPath)) fs.unlinkSync(tempPath);
  }
  const record = {
    requestId,
    recipient,
    subject,
    body: preview.body,
    fileName,
    createdAt: new Date().toISOString(),
    actualSent: false,
    previewOnly: true
  };
  writeJsonAtomically(EMAIL_PREVIEWS_FILE, [...existingPreviews, record]);
  return { preview: { ...record, downloadUrl: `/api/mail/preview/${encodeURIComponent(requestId)}/file`, duplicate: false } };
}

const mimeTypes = { '.html': 'text/html; charset=utf-8', '.css': 'text/css; charset=utf-8', '.js': 'text/javascript; charset=utf-8' };
const server = http.createServer((req, res) => {
  const url = new URL(req.url, 'http://localhost');
  if (url.pathname === '/api/health') {
    res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
    res.end(JSON.stringify({ ok: true }));
    return;
  }
  if (url.pathname === '/api/materials') {
    try {
      const materials = readMaterials();
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ materials }));
    } catch (error) {
      res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ error: '재질 목록을 읽을 수 없습니다.', reason: error.message }));
    }
    return;
  }
  if (url.pathname === '/api/items') {
    try {
      const query = (url.searchParams.get('q') || '').trim().toLocaleLowerCase('ko-KR');
      const items = readItems().filter(item => `${item.code} ${item.name} ${item.spec}`.toLocaleLowerCase('ko-KR').includes(query));
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ items }));
    } catch (error) {
      res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ error: '품목 목록을 읽을 수 없습니다.', reason: error.message }));
    }
    return;
  }
  if (url.pathname === '/api/customers') {
    try {
      const query = (url.searchParams.get('q') || '').trim().toLocaleLowerCase('ko-KR');
      const customers = readCustomers().filter(customer => `${customer.code} ${customer.name} ${customer.manager}`.toLocaleLowerCase('ko-KR').includes(query));
      res.writeHead(200, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ customers }));
    } catch (error) {
      res.writeHead(500, { 'Content-Type': 'application/json; charset=utf-8' });
      res.end(JSON.stringify({ error: '거래처 목록을 읽을 수 없습니다.', reason: error.message }));
    }
    return;
  }
  if (url.pathname === '/api/orders' && req.method === 'GET') {
    try {
      sendJson(res, 200, { orders: readOrders().slice().reverse() });
    } catch (error) {
      sendJson(res, 500, { error: '주문 목록을 읽을 수 없습니다.', reason: error.message });
    }
    return;
  }
  if (url.pathname === '/api/orders' && req.method === 'POST') {
    (async () => {
      try {
        const body = await readJsonBody(req);
        const itemCode = String(body.itemCode || '').trim();
        const customerCode = String(body.customerCode || '').trim();
        const materialCode = String(body.materialCode || '').trim();
        const requestId = String(body.requestId || crypto.randomUUID()).trim();
        const volumeCm3 = body.volumeCm3;
        const quantity = body.quantity;
        if (!itemCode || !customerCode || !materialCode) {
          sendJson(res, 400, { error: '품목, 거래처, 재질을 모두 선택해 주세요.' });
          return;
        }
        if (typeof volumeCm3 !== 'number' || !Number.isFinite(volumeCm3) || volumeCm3 <= 0) {
          sendJson(res, 400, { error: '부피는 0보다 큰 숫자여야 합니다.' });
          return;
        }
        if (typeof quantity !== 'number' || !Number.isInteger(quantity) || quantity < 1) {
          sendJson(res, 400, { error: '수량은 양의 정수여야 합니다.' });
          return;
        }
        if (requestId.length > 100) { sendJson(res, 400, { error: '요청 ID가 너무 깁니다.' }); return; }

        const orders = readOrders();
        const previousOrder = orders.find(order => order.requestId === requestId);
        if (previousOrder) {
          const sameRequest = previousOrder.itemCode === itemCode
            && previousOrder.customerCode === customerCode
            && previousOrder.materialCode === materialCode
            && previousOrder.volumeCm3 === volumeCm3
            && previousOrder.quantity === quantity;
          if (!sameRequest) { sendJson(res, 409, { error: '같은 요청 ID로 다른 주문 값이 이미 저장되어 있습니다.' }); return; }
          sendJson(res, 200, { order: previousOrder, duplicate: true });
          return;
        }

        const item = readItems().find(entry => entry.code === itemCode);
        const customer = readCustomers().find(entry => entry.code === customerCode);
        const material = readMaterials().find(entry => entry.code === materialCode);
        if (!item) { sendJson(res, 400, { error: '선택한 품목 코드를 최신 품목 목록에서 찾을 수 없습니다.' }); return; }
        if (!customer) { sendJson(res, 400, { error: '선택한 거래처 코드를 최신 거래처 목록에서 찾을 수 없습니다.' }); return; }
        if (!material) { sendJson(res, 400, { error: '선택한 재질 코드를 최신 재질 목록에서 찾을 수 없습니다.' }); return; }
        const appliedDensity = Number(material.density);
        if (!Number.isFinite(appliedDensity) || appliedDensity <= 0) {
          sendJson(res, 400, { error: '선택한 재질의 최신 밀도가 유효하지 않습니다.' });
          return;
        }

        const unitWeightKg = volumeCm3 * appliedDensity / 1000;
        const totalWeightKg = unitWeightKg * quantity;
        const order = {
          requestId,
          createdAt: new Date().toISOString(),
          customerCode: customer.code,
          customerName: customer.name,
          customerManager: customer.manager,
          itemCode: item.code,
          itemName: item.name,
          itemSpec: item.spec,
          materialCode: material.code,
          materialName: material.name,
          appliedDensityGcm3: appliedDensity,
          volumeCm3,
          quantity,
          unitWeightKg,
          totalWeightKg
        };
        const result = await writeOrderToWorkbook(order);
        sendJson(res, result.duplicate ? 200 : 201, result);
      } catch (error) {
        if (!res.headersSent) sendJson(res, error.statusCode || 500, { error: error.message || '주문 저장에 실패했습니다.' });
      }
    })();
    return;
  }
  if (url.pathname.startsWith('/api/orders/') && req.method === 'DELETE') {
    (async () => {
      try {
        const requestId = decodeURIComponent(url.pathname.slice('/api/orders/'.length));
        if (!requestId || requestId.includes('/')) { sendJson(res, 400, { error: '유효한 요청 ID가 필요합니다.' }); return; }
        const deleted = await deleteOrderFromWorkbook(requestId);
        if (!deleted) { sendJson(res, 404, { error: '해당 요청 ID의 주문을 찾을 수 없습니다.' }); return; }
        sendJson(res, 200, { deleted: true, requestId });
      } catch (error) {
        if (!res.headersSent) sendJson(res, error.statusCode || 500, { error: error.message || '주문 삭제에 실패했습니다.' });
      }
    })();
    return;
  }
  if (url.pathname === '/api/mail/preview' && req.method === 'POST') {
    (async () => {
      try {
        const body = await readJsonBody(req);
        const requestId = String(body.requestId || '').trim();
        const recipient = String(body.recipient || '').trim();
        if (!requestId) { sendJson(res, 400, { error: '요청 ID가 필요합니다.' }); return; }
        if (recipient.includes(',') || recipient.includes(';') || !/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(recipient)) {
          sendJson(res, 400, { error: '메일 수신자는 유효한 이메일 주소 한 명만 입력해 주세요.' });
          return;
        }
        const result = await createMailPreview(requestId, recipient);
        sendJson(res, result.preview.duplicate ? 200 : 201, result);
      } catch (error) {
        if (!res.headersSent) sendJson(res, error.statusCode || 500, { error: error.message || '메일 미리보기 생성에 실패했습니다.' });
      }
    })();
    return;
  }
  if (url.pathname.startsWith('/api/mail/preview/') && req.method === 'GET') {
    try {
      const segments = url.pathname.slice('/api/mail/preview/'.length).split('/').map(decodeURIComponent);
      const requestId = segments[0] || '';
      if (!requestId || requestId.includes('/')) { sendJson(res, 400, { error: '유효한 요청 ID가 필요합니다.' }); return; }
      if (segments.length === 1) {
        sendJson(res, 200, { preview: getMailPreview(requestId) });
        return;
      }
      if (segments.length !== 2 || segments[1] !== 'file') { sendJson(res, 404, { error: '메일 미리보기를 찾을 수 없습니다.' }); return; }
      const savedPreview = readEmailPreviews().find(entry => entry.requestId === requestId);
      if (!savedPreview) { sendJson(res, 404, { error: '생성된 메일 미리보기 파일이 없습니다.' }); return; }
      const filePath = path.join(EMAIL_OUTBOX_DIR, savedPreview.fileName);
      if (!fs.existsSync(filePath)) { sendJson(res, 404, { error: '메일 미리보기 파일을 찾을 수 없습니다.' }); return; }
      res.writeHead(200, {
        'Content-Type': 'message/rfc822; charset=utf-8',
        'Content-Disposition': `attachment; filename="${savedPreview.fileName}"`
      });
      fs.createReadStream(filePath).pipe(res);
    } catch (error) {
      sendJson(res, error.statusCode || 500, { error: error.message || '메일 미리보기를 읽지 못했습니다.' });
    }
    return;
  }
  const requested = url.pathname === '/' ? 'index.html' : decodeURIComponent(url.pathname).replace(/^\/+/, '');
  const filePath = path.resolve(PUBLIC_DIR, requested);
  if (!filePath.startsWith(PUBLIC_DIR + path.sep)) {
    res.writeHead(403).end('Forbidden');
    return;
  }
  fs.readFile(filePath, (error, content) => {
    if (error) { res.writeHead(404).end('Not found'); return; }
    res.writeHead(200, { 'Content-Type': mimeTypes[path.extname(filePath)] || 'application/octet-stream' });
    res.end(content);
  });
});

server.listen(PORT, '127.0.0.1', () => console.log(`Server ready at http://127.0.0.1:${PORT}`));
