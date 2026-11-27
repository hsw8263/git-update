const tbody = document.querySelector('#materials');
const status = document.querySelector('#status');
const count = document.querySelector('#count');
const summary = document.querySelector('#summary');
const search = document.querySelector('#search');
const activeFilter = document.querySelector('#active-filter');
const refreshButton = document.querySelector('#refresh');
const empty = document.querySelector('#empty');
const materialSelect = document.querySelector('#material-select');
const densityValue = document.querySelector('#density-value');
const selectionStatus = document.querySelector('#selection-status');
const volumeInput = document.querySelector('#volume-input');
const quantityInput = document.querySelector('#quantity-input');
const unitWeight = document.querySelector('#unit-weight');
const totalWeight = document.querySelector('#total-weight');
const calculatorStatus = document.querySelector('#calculator-status');
const itemDialog = document.querySelector('#item-dialog');
const openItemPicker = document.querySelector('#open-item-picker');
const closeItemDialog = document.querySelector('#close-item-dialog');
const cancelItemDialog = document.querySelector('#cancel-item-dialog');
const itemSearchForm = document.querySelector('#item-search-form');
const itemQuery = document.querySelector('#item-query');
const itemResults = document.querySelector('#item-results');
const itemSearchStatus = document.querySelector('#item-search-status');
const itemResultCount = document.querySelector('#item-result-count');
const selectedItemDisplay = document.querySelector('#selected-item');
const customerDialog = document.querySelector('#customer-dialog');
const openCustomerPicker = document.querySelector('#open-customer-picker');
const closeCustomerDialog = document.querySelector('#close-customer-dialog');
const cancelCustomerDialog = document.querySelector('#cancel-customer-dialog');
const customerSearchForm = document.querySelector('#customer-search-form');
const customerQuery = document.querySelector('#customer-query');
const customerResults = document.querySelector('#customer-results');
const customerSearchStatus = document.querySelector('#customer-search-status');
const customerResultCount = document.querySelector('#customer-result-count');
const selectedCustomerDisplay = document.querySelector('#selected-customer');
const submitOrderButton = document.querySelector('#submit-order');
const orderStatus = document.querySelector('#order-status');
const refreshOrdersButton = document.querySelector('#refresh-orders');
const ordersBody = document.querySelector('#orders');
const ordersStatus = document.querySelector('#orders-status');
const ordersEmpty = document.querySelector('#orders-empty');
const deleteOrderDialog = document.querySelector('#delete-order-dialog');
const closeDeleteDialog = document.querySelector('#close-delete-dialog');
const cancelDeleteOrder = document.querySelector('#cancel-delete-order');
const confirmDeleteOrder = document.querySelector('#confirm-delete-order');
const deleteRequestId = document.querySelector('#delete-request-id');
const deleteCustomer = document.querySelector('#delete-customer');
const deleteItem = document.querySelector('#delete-item');
const deleteStatus = document.querySelector('#delete-status');
const mailPreviewDialog = document.querySelector('#mail-preview-dialog');
const closeMailPreview = document.querySelector('#close-mail-preview');
const cancelMailPreview = document.querySelector('#cancel-mail-preview');
const createEmlButton = document.querySelector('#create-eml');
const mailRecipient = document.querySelector('#mail-recipient');
const mailSubject = document.querySelector('#mail-subject');
const mailBody = document.querySelector('#mail-body');
const mailPreviewStatus = document.querySelector('#mail-preview-status');
const emlDownload = document.querySelector('#eml-download');
let materials = [];
let lastUpdated;
let selectedItem = null;
let selectedCustomer = null;
let itemSearchTimer;
let itemRequestController;
let customerSearchTimer;
let customerRequestController;
let pendingOrderRequestId = '';
let pendingDeleteOrder = null;
let pendingMailOrder = null;
let activeMailOrderId = '';

function cell(text) {
  const td = document.createElement('td');
  td.textContent = text ?? '';
  return td;
}

function renderMaterials() {
  const query = search.value.trim().toLocaleLowerCase('ko-KR');
  const state = activeFilter.value;
  const visible = materials.filter(material => {
    const matchesText = `${material.code} ${material.name} ${material.note}`.toLocaleLowerCase('ko-KR').includes(query);
    return matchesText && (state === 'all' || material.active === state);
  });

  tbody.replaceChildren(...visible.map(material => {
    const row = document.createElement('tr');
    row.append(cell(material.code), cell(material.name));
    row.append(cell(material.density === '' ? '' : Number(material.density).toLocaleString('ko-KR')));
    const active = document.createElement('td');
    const badge = document.createElement('span');
    badge.className = material.active === 'Y' ? 'badge' : 'badge inactive';
    badge.textContent = material.active === 'Y' ? '사용' : '미사용';
    active.append(badge);
    row.append(active, cell(material.note));
    return row;
  }));

  const activeCount = materials.filter(material => material.active === 'Y').length;
  count.textContent = `${visible.length} / ${materials.length}개`;
  summary.textContent = `${materials.length}개 등록 · ${activeCount}개 사용 중${lastUpdated ? ` · ${lastUpdated} 갱신` : ''}`;
  empty.hidden = visible.length > 0 || materials.length === 0;
}

function renderMaterialOptions(selectedCode = '') {
  const placeholder = document.createElement('option');
  placeholder.value = '';
  placeholder.textContent = materials.length ? '재질을 선택하세요' : '등록된 재질 없음';
  materialSelect.replaceChildren(placeholder, ...materials.map(material => {
    const option = document.createElement('option');
    option.value = material.code;
    option.textContent = material.name;
    return option;
  }));
  materialSelect.disabled = materials.length === 0;
  materialSelect.value = materials.some(material => material.code === selectedCode) ? selectedCode : '';
  updateDensity();
}

function updateDensity() {
  const selected = materials.find(material => material.code === materialSelect.value);
  densityValue.value = selected && selected.density !== ''
    ? Number(selected.density).toLocaleString('ko-KR', { maximumFractionDigits: 6 })
    : '';
  selectionStatus.textContent = '';
  calculateWeight();
}

function calculateWeight() {
  const selected = materials.find(material => material.code === materialSelect.value);
  unitWeight.value = '';
  totalWeight.value = '';
  if (!selected) {
    calculatorStatus.textContent = '재질을 선택하세요.';
    return;
  }
  const density = Number(selected.density);
  if (!Number.isFinite(density) || density <= 0) {
    calculatorStatus.textContent = '선택한 재질의 계산용 밀도를 확인할 수 없습니다.';
    return;
  }
  const volume = Number(volumeInput.value);
  if (!volumeInput.value || !Number.isFinite(volume) || volume <= 0) {
    calculatorStatus.textContent = '개당 부피를 0보다 크게 입력하세요.';
    return;
  }
  const quantity = Number(quantityInput.value);
  if (!quantityInput.value || !Number.isInteger(quantity) || quantity < 1) {
    calculatorStatus.textContent = '수량은 1 이상의 정수로 입력하세요.';
    return;
  }
  const unitKg = volume * density / 1000;
  const totalKg = unitKg * quantity;
  const format = value => value.toLocaleString('ko-KR', { maximumFractionDigits: 9 });
  unitWeight.value = format(unitKg);
  totalWeight.value = format(totalKg);
  calculatorStatus.textContent = '중량을 계산했습니다.';
}

function renderItemResults(items) {
  itemResults.replaceChildren(...items.map(item => {
    const row = document.createElement('tr');
    row.append(cell(item.code), cell(item.name), cell(item.spec));
    const actionCell = document.createElement('td');
    const chooseButton = document.createElement('button');
    chooseButton.className = 'refresh choose-item-button';
    chooseButton.type = 'button';
    chooseButton.textContent = '선택';
    chooseButton.addEventListener('click', () => {
      selectedItem = item;
      selectedItemDisplay.textContent = `${item.code} · ${item.name} · ${item.spec}`;
      selectedItemDisplay.classList.add('has-selection');
      itemDialog.close('select');
    });
    actionCell.append(chooseButton);
    row.append(actionCell);
    return row;
  }));
  itemResultCount.textContent = `${items.length}개 품목`;
  itemSearchStatus.textContent = items.length ? '' : '검색 결과가 없습니다.';
}

async function searchItems(query = itemQuery.value.trim()) {
  itemRequestController?.abort();
  itemRequestController = new AbortController();
  const controller = itemRequestController;
  itemSearchStatus.textContent = '품목을 검색하고 있습니다.';
  itemResultCount.textContent = '';
  itemResults.replaceChildren();
  try {
    const response = await fetch(`/api/items?q=${encodeURIComponent(query)}`, {
      cache: 'no-store',
      signal: controller.signal
    });
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    const data = await response.json();
    if (!Array.isArray(data.items)) throw new Error('응답에 품목 목록이 없습니다.');
    renderItemResults(data.items);
  } catch (error) {
    if (error.name === 'AbortError') return;
    itemSearchStatus.textContent = `품목 검색에 실패했습니다. (${error.message})`;
    itemResultCount.textContent = '';
  }
}

function renderCustomerResults(customers) {
  customerResults.replaceChildren(...customers.map(customer => {
    const row = document.createElement('tr');
    row.append(cell(customer.code), cell(customer.name), cell(customer.manager));
    const actionCell = document.createElement('td');
    const chooseButton = document.createElement('button');
    chooseButton.className = 'refresh choose-item-button';
    chooseButton.type = 'button';
    chooseButton.textContent = '선택';
    chooseButton.addEventListener('click', () => {
      selectedCustomer = customer;
      selectedCustomerDisplay.textContent = `${customer.code} · ${customer.name} · 담당자 ${customer.manager}`;
      selectedCustomerDisplay.classList.add('has-selection');
      customerDialog.close('select');
    });
    actionCell.append(chooseButton);
    row.append(actionCell);
    return row;
  }));
  customerResultCount.textContent = `${customers.length}개 거래처`;
  customerSearchStatus.textContent = customers.length ? '' : '검색 결과가 없습니다.';
}

async function searchCustomers(query = customerQuery.value.trim()) {
  customerRequestController?.abort();
  customerRequestController = new AbortController();
  const controller = customerRequestController;
  customerSearchStatus.textContent = '거래처를 검색하고 있습니다.';
  customerResultCount.textContent = '';
  customerResults.replaceChildren();
  try {
    const response = await fetch(`/api/customers?q=${encodeURIComponent(query)}`, {
      cache: 'no-store',
      signal: controller.signal
    });
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    const data = await response.json();
    if (!Array.isArray(data.customers)) throw new Error('응답에 거래처 목록이 없습니다.');
    renderCustomerResults(data.customers);
  } catch (error) {
    if (error.name === 'AbortError') return;
    customerSearchStatus.textContent = `거래처 검색에 실패했습니다. (${error.message})`;
    customerResultCount.textContent = '';
  }
}

function renderOrders(orders) {
  const format = value => Number(value).toLocaleString('ko-KR', { maximumFractionDigits: 9 });
  ordersBody.replaceChildren(...orders.map(order => {
    const row = document.createElement('tr');
    row.dataset.requestId = order.requestId;
    row.append(cell(order.requestId));
    row.append(cell(`${order.customerCode} · ${order.customerName}`));
    row.append(cell(`${order.itemCode} · ${order.itemName}`));
    row.append(cell(`${order.materialCode} · ${order.materialName}`));
    row.append(cell(format(order.appliedDensityGcm3)));
    row.append(cell(format(order.volumeCm3)));
    row.append(cell(format(order.quantity)));
    row.append(cell(format(order.unitWeightKg)));
    row.append(cell(format(order.totalWeightKg)));
    const mailAction = document.createElement('td');
    const mailButton = document.createElement('button');
    mailButton.className = 'refresh mail-button';
    mailButton.type = 'button';
    mailButton.textContent = '메일 미리보기';
    mailButton.setAttribute('aria-label', `요청 ID ${order.requestId} 메일 미리보기`);
    mailButton.addEventListener('click', () => openMailPreview(order));
    mailAction.append(mailButton);
    row.append(mailAction);
    const action = document.createElement('td');
    const deleteButton = document.createElement('button');
    deleteButton.className = 'refresh delete-button';
    deleteButton.type = 'button';
    deleteButton.textContent = '삭제';
    deleteButton.setAttribute('aria-label', `요청 ID ${order.requestId} 주문 삭제`);
    deleteButton.addEventListener('click', () => openDeleteConfirmation(order));
    action.append(deleteButton);
    row.append(action);
    return row;
  }));
  ordersEmpty.hidden = orders.length > 0;
  ordersStatus.textContent = orders.length ? `${orders.length}건의 저장된 주문` : '';
}

async function loadOrders() {
  const response = await fetch('/api/orders', { cache: 'no-store' });
  const data = await response.json();
  if (!response.ok) throw new Error(data.error || `HTTP ${response.status}`);
  if (!Array.isArray(data.orders)) throw new Error('응답에 주문 목록이 없습니다.');
  renderOrders(data.orders);
  return data.orders;
}

function openDeleteConfirmation(order) {
  pendingDeleteOrder = order;
  deleteRequestId.textContent = order.requestId;
  deleteCustomer.textContent = `${order.customerCode} · ${order.customerName}`;
  deleteItem.textContent = `${order.itemCode} · ${order.itemName}`;
  deleteStatus.textContent = '';
  confirmDeleteOrder.disabled = false;
  deleteOrderDialog.showModal();
}

async function deleteConfirmedOrder() {
  if (!pendingDeleteOrder) return;
  const order = pendingDeleteOrder;
  confirmDeleteOrder.disabled = true;
  deleteStatus.textContent = '요청 ID로 엑셀 주문을 찾고 삭제하는 중입니다.';
  try {
    const response = await fetch(`/api/orders/${encodeURIComponent(order.requestId)}`, { method: 'DELETE' });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || `HTTP ${response.status}`);
    await loadOrders();
    deleteOrderDialog.close('deleted');
    orderStatus.textContent = `요청 ID ${order.requestId} 주문을 삭제했습니다.`;
  } catch (error) {
    deleteStatus.textContent = `삭제 또는 목록 갱신에 실패했습니다. (${error.message})`;
    confirmDeleteOrder.disabled = false;
  }
}

async function openMailPreview(order) {
  pendingMailOrder = order;
  if (activeMailOrderId !== order.requestId) {
    mailRecipient.value = '';
    mailSubject.value = '';
    mailBody.value = '';
    emlDownload.hidden = true;
    emlDownload.removeAttribute('href');
    mailPreviewStatus.textContent = '';
  }
  activeMailOrderId = order.requestId;
  mailPreviewDialog.showModal();
  createEmlButton.disabled = true;
  mailPreviewStatus.textContent = '저장된 주문으로 미리보기를 준비하고 있습니다.';
  try {
    const response = await fetch(`/api/mail/preview/${encodeURIComponent(order.requestId)}`, { cache: 'no-store' });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || `HTTP ${response.status}`);
    mailRecipient.value = result.preview.recipient || '';
    mailSubject.value = result.preview.subject;
    mailBody.value = result.preview.body;
    if (result.preview.alreadyCreated && result.preview.downloadUrl) {
      emlDownload.href = result.preview.downloadUrl;
      emlDownload.download = '';
      emlDownload.hidden = false;
      mailPreviewStatus.textContent = '이 요청 ID의 미리보기 .eml이 이미 있습니다. 실제 발송은 되지 않았습니다.';
    } else {
      mailPreviewStatus.textContent = '수신자 1명과 본문을 확인한 뒤 미리보기 파일을 생성하세요. 실제 발송은 되지 않습니다.';
    }
  } catch (error) {
    mailPreviewStatus.textContent = `메일 미리보기를 불러오지 못했습니다. (${error.message})`;
  } finally {
    createEmlButton.disabled = false;
  }
}

async function createMailPreview() {
  if (!pendingMailOrder) return;
  if (!mailRecipient.value.trim() || !mailRecipient.validity.valid) {
    mailPreviewStatus.textContent = '수신자 이메일 한 명을 입력해 주세요.';
    mailRecipient.focus();
    return;
  }
  createEmlButton.disabled = true;
  mailPreviewStatus.textContent = '미리보기 파일을 만드는 중입니다. 실제 발송은 하지 않습니다.';
  try {
    const response = await fetch('/api/mail/preview', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ requestId: pendingMailOrder.requestId, recipient: mailRecipient.value.trim() })
    });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || `HTTP ${response.status}`);
    emlDownload.href = result.preview.downloadUrl;
    emlDownload.download = result.preview.fileName;
    emlDownload.hidden = false;
    mailPreviewStatus.textContent = result.preview.duplicate
      ? '같은 요청 ID의 미리보기 파일이 이미 있습니다. 중복 생성하지 않았습니다. 실제 발송은 되지 않았습니다.'
      : '.eml 미리보기 파일을 만들었습니다. 실제 발송은 되지 않았습니다.';
  } catch (error) {
    mailPreviewStatus.textContent = `미리보기 파일 생성에 실패했습니다. 수신자와 본문, 주문은 유지했습니다. (${error.message})`;
  } finally {
    createEmlButton.disabled = false;
  }
}

async function saveOrder() {
  const volumeCm3 = Number(volumeInput.value);
  const quantity = Number(quantityInput.value);
  const materialCode = materialSelect.value;
  if (!selectedItem || !selectedCustomer || !materialCode) {
    orderStatus.textContent = '품목, 거래처, 재질을 모두 선택해 주세요.';
    return;
  }
  if (!volumeInput.value || !Number.isFinite(volumeCm3) || volumeCm3 <= 0) {
    orderStatus.textContent = '부피는 0보다 큰 숫자로 입력해 주세요.';
    volumeInput.focus();
    return;
  }
  if (!quantityInput.value || !Number.isInteger(quantity) || quantity < 1) {
    orderStatus.textContent = '수량은 양의 정수로 입력해 주세요.';
    quantityInput.focus();
    return;
  }

  if (!pendingOrderRequestId) pendingOrderRequestId = crypto.randomUUID();
  submitOrderButton.disabled = true;
  orderStatus.textContent = '최신 재질 밀도로 서버에서 계산하고 저장하는 중입니다.';
  try {
    const response = await fetch('/api/orders', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({
        requestId: pendingOrderRequestId,
        itemCode: selectedItem.code,
        customerCode: selectedCustomer.code,
        materialCode,
        volumeCm3,
        quantity
      })
    });
    const result = await response.json();
    if (!response.ok) throw new Error(result.error || `HTTP ${response.status}`);
    const savedOrders = await loadOrders();
    if (!savedOrders.some(order => order.requestId === result.order.requestId)) {
      throw new Error('저장 응답은 받았지만 갱신된 목록에서 요청을 찾지 못했습니다.');
    }
    orderStatus.textContent = `주문이 저장되었습니다. 요청 ID: ${result.order.requestId}`;
    pendingOrderRequestId = '';
    volumeInput.value = '';
    quantityInput.value = '1';
    calculateWeight();
  } catch (error) {
    orderStatus.textContent = `저장 또는 목록 갱신에 실패했습니다. 입력값은 유지했습니다. (${error.message})`;
  } finally {
    submitOrderButton.disabled = false;
  }
}

async function loadMaterials() {
  refreshButton.disabled = true;
  refreshButton.classList.add('loading');
  materialSelect.disabled = true;
  status.textContent = '최신 재질 목록을 불러오고 있습니다.';
  selectionStatus.textContent = '';
  try {
    const response = await fetch('/api/materials', { cache: 'no-store' });
    if (!response.ok) throw new Error(`HTTP ${response.status}`);
    const data = await response.json();
    if (!Array.isArray(data.materials)) throw new Error('응답에 재질 목록이 없습니다.');
    const selectedCode = materialSelect.value;
    materials = data.materials;
    lastUpdated = new Date().toLocaleTimeString('ko-KR', { hour: '2-digit', minute: '2-digit' });
    renderMaterialOptions(selectedCode);
    if (materials.length === 0) {
      status.textContent = '재질 목록이 비어 있습니다. 등록된 재질이 없습니다.';
      count.textContent = '0개';
      summary.textContent = '등록된 재질 없음';
      tbody.replaceChildren();
      empty.hidden = true;
      return;
    }
    status.textContent = '';
    renderMaterials();
  } catch (error) {
    materialSelect.replaceChildren(new Option('재질 조회 실패', ''));
    materialSelect.disabled = true;
    densityValue.value = '';
    calculateWeight();
    status.textContent = `재질 목록 조회에 실패했습니다. 서버 연결과 데이터를 확인해 주세요. (${error.message})`;
    count.textContent = '조회 실패';
    summary.textContent = '재질 정보를 가져오지 못했습니다.';
  } finally {
    refreshButton.disabled = false;
    refreshButton.classList.remove('loading');
  }
}

search.addEventListener('input', renderMaterials);
activeFilter.addEventListener('change', renderMaterials);
materialSelect.addEventListener('change', updateDensity);
volumeInput.addEventListener('input', calculateWeight);
quantityInput.addEventListener('input', calculateWeight);
refreshButton.addEventListener('click', loadMaterials);
openItemPicker.addEventListener('click', () => {
  itemDialog.showModal();
  searchItems();
  itemQuery.focus();
});
closeItemDialog.addEventListener('click', () => itemDialog.close());
cancelItemDialog.addEventListener('click', () => itemDialog.close());
itemDialog.addEventListener('click', event => {
  if (event.target === itemDialog) itemDialog.close();
});
itemDialog.addEventListener('close', () => {
  clearTimeout(itemSearchTimer);
  itemRequestController?.abort();
});
itemQuery.addEventListener('input', () => {
  clearTimeout(itemSearchTimer);
  itemSearchTimer = setTimeout(() => searchItems(), 250);
});
itemSearchForm.addEventListener('submit', event => {
  event.preventDefault();
  clearTimeout(itemSearchTimer);
  searchItems();
});
openCustomerPicker.addEventListener('click', () => {
  customerDialog.showModal();
  searchCustomers();
  customerQuery.focus();
});
closeCustomerDialog.addEventListener('click', () => customerDialog.close());
cancelCustomerDialog.addEventListener('click', () => customerDialog.close());
customerDialog.addEventListener('click', event => {
  if (event.target === customerDialog) customerDialog.close();
});
customerDialog.addEventListener('close', () => {
  clearTimeout(customerSearchTimer);
  customerRequestController?.abort();
});
customerQuery.addEventListener('input', () => {
  clearTimeout(customerSearchTimer);
  customerSearchTimer = setTimeout(() => searchCustomers(), 250);
});
customerSearchForm.addEventListener('submit', event => {
  event.preventDefault();
  clearTimeout(customerSearchTimer);
  searchCustomers();
});
submitOrderButton.addEventListener('click', saveOrder);
refreshOrdersButton.addEventListener('click', async () => {
  refreshOrdersButton.disabled = true;
  ordersStatus.textContent = '주문 목록을 다시 읽고 있습니다.';
  try { await loadOrders(); }
  catch (error) { ordersStatus.textContent = `주문 목록을 읽지 못했습니다. (${error.message})`; }
  finally { refreshOrdersButton.disabled = false; }
});
closeDeleteDialog.addEventListener('click', () => deleteOrderDialog.close());
cancelDeleteOrder.addEventListener('click', () => deleteOrderDialog.close());
deleteOrderDialog.addEventListener('click', event => {
  if (event.target === deleteOrderDialog) deleteOrderDialog.close();
});
deleteOrderDialog.addEventListener('close', () => {
  pendingDeleteOrder = null;
  confirmDeleteOrder.disabled = false;
});
confirmDeleteOrder.addEventListener('click', deleteConfirmedOrder);
closeMailPreview.addEventListener('click', () => mailPreviewDialog.close());
cancelMailPreview.addEventListener('click', () => mailPreviewDialog.close());
mailPreviewDialog.addEventListener('click', event => {
  if (event.target === mailPreviewDialog) mailPreviewDialog.close();
});
mailPreviewDialog.addEventListener('close', () => { pendingMailOrder = null; });
createEmlButton.addEventListener('click', createMailPreview);
loadOrders().catch(error => { ordersStatus.textContent = `주문 목록을 읽지 못했습니다. (${error.message})`; });
loadMaterials();

