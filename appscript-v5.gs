// ══════════════════════════════════════════════════════════════
//  TableOrder — Google Apps Script Backend (v5)
//  Deploy as: Web App → Execute as: Me → Access: Anyone
//
//  SHEETS:
//  - customers:     timestamp | name | tableNumber | email | sessionId | orderId
//  - menu:          category | item_name | price | available | description | image | estimatedTime
//  - orders:        orderId | sessionId | items | total | timestamp | itemStatuses | paymentStatus | tableNumber | servedTimestamp
//  - reviews:       reviewId | orderId | sessionId | itemName | rating | review | guestName | timestamp
//  - story:         storyId | type | title | content | imageUrl | timestamp | tags | pinned
//  - inventory:     itemId | name | category | qty | unit | minQty | lastUpdated | notes
//  - kitchenStatus: orderId | batchStatus | updatedAt   ← NEW in v5
// ══════════════════════════════════════════════════════════════

const SHEET_CUSTOMERS       = 'customers';
const SHEET_MENU            = 'menu';
const SHEET_ORDERS          = 'orders';
const SHEET_REVIEWS         = 'reviews';
const SHEET_STORY           = 'story';
const SHEET_INVENTORY       = 'inventory';
const SHEET_KITCHEN_STATUS  = 'kitchenStatus'; // orderId | batchStatus | updatedAt

function jsonResponse(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

// ── ROUTER: GET ──────────────────────────────────────────────
function doGet(e) {
  try {
    const action = e.parameter.action;
    if (action === 'menu')               return handleGetMenu();
    if (action === 'itemStatuses')       return handleGetItemStatuses(e.parameter);
    if (action === 'adminOrders')        return handleAdminOrders();
    if (action === 'activeOrders')       return handleActiveOrders(e.parameter);
    if (action === 'orderHistory')       return handleOrderHistory(e.parameter);
    if (action === 'getReviews')         return handleGetReviews(e.parameter);
    if (action === 'getStory')           return handleGetStory(e.parameter);
    if (action === 'getInventory')       return handleGetInventory();
    if (action === 'analytics')          return handleAnalytics();
    if (action === 'kitchenQueue')       return handleKitchenQueue();
    if (action === 'kitchenBatchStatus') return handleGetKitchenBatchStatus();
    return jsonResponse({ success: false, error: 'Unknown action' });
  } catch(err) {
    return jsonResponse({ success: false, error: err.message });
  }
}

// ── ROUTER: POST ─────────────────────────────────────────────
function doPost(e) {
  try {
    const params = e.parameter;
    const action = params.action;
    if (action === 'login')                  return handleLogin(params);
    if (action === 'placeOrder')             return handlePlaceOrder(params);
    if (action === 'updateItemStatus')       return handleUpdateItemStatus(params);
    if (action === 'updatePayment')          return handleUpdatePayment(params);
    if (action === 'addMenuItem')            return handleAddMenuItem(params);
    if (action === 'submitReview')           return handleSubmitReview(params);
    if (action === 'addStory')               return handleAddStory(params);
    if (action === 'deleteStory')            return handleDeleteStory(params);
    if (action === 'updateStory')            return handleUpdateStory(params);
    if (action === 'quickOrder')             return handleQuickOrder(params);
    if (action === 'updateInventory')        return handleUpdateInventory(params);
    if (action === 'addInventoryItem')       return handleAddInventoryItem(params);
    if (action === 'deleteInventoryItem')    return handleDeleteInventoryItem(params);
    if (action === 'markServed')             return handleMarkServed(params);
    if (action === 'updateKitchenBatchStatus') return handleUpdateKitchenBatchStatus(params);
    return jsonResponse({ success: false, error: 'Unknown action' });
  } catch(err) {
    return jsonResponse({ success: false, error: err.message });
  }
}

// ══════════════════════════════════════════════════════════════
//  AUTH / CUSTOMERS
// ══════════════════════════════════════════════════════════════

function handleLogin(params) {
  const { name, tableNumber, email } = params;
  if (!name || !tableNumber || !email)
    return jsonResponse({ success: false, error: 'Missing fields' });

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_CUSTOMERS);
  ensureHeaders(sheet, ['timestamp','name','tableNumber','email','sessionId','orderId']);

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][3]).toLowerCase() === email.toLowerCase()) {
      return jsonResponse({ success: true, session: {
        sessionId: data[i][4], name: data[i][1],
        tableNumber: data[i][2], email: data[i][3]
      }});
    }
  }

  const sessionId = generateId('SES');
  sheet.appendRow([new Date().toISOString(), name, tableNumber, email, sessionId, '']);
  return jsonResponse({ success: true, session: { sessionId, name, tableNumber, email } });
}

// ══════════════════════════════════════════════════════════════
//  MENU  (now includes estimatedTime column)
// ══════════════════════════════════════════════════════════════

function handleGetMenu() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_MENU);
  ensureMenuHeaders(sheet);
  const data  = sheet.getDataRange().getValues();
  if (data.length < 2) return jsonResponse({ success: true, menu: [] });

  const headers = data[0].map(h => String(h).trim().toLowerCase());
  const menu = [];
  for (let i = 1; i < data.length; i++) {
    const row = {};
    headers.forEach((h, j) => { row[h] = data[i][j]; });
    menu.push({
      category:      row['category']       || '',
      name:          row['item_name']       || row['name'] || '',
      price:         parseFloat(row['price']) || 0,
      available:     String(row['available']).toUpperCase() === 'TRUE',
      description:   row['description']    || '',
      image:         row['image']           || row['imageurl'] || row['image_url'] || '',
      estimatedTime: parseFloat(row['estimatedtime'] || row['estimated_time'] || row['estimatedTime']) || 0
    });
  }
  return jsonResponse({ success: true, menu });
}

// v4: estimatedTime param added
function handleAddMenuItem(params) {
  const { name, category, price, available, description, image, estimatedTime } = params;
  if (!name || !category || !price)
    return jsonResponse({ success: false, error: 'Missing required fields: name, category, price' });

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_MENU);
  ensureMenuHeaders(sheet);
  sheet.appendRow([
    category || '', name,
    parseFloat(price) || 0,
    available === 'TRUE' ? 'TRUE' : 'FALSE',
    description || '',
    image || '',
    parseFloat(estimatedTime) || 0
  ]);
  return jsonResponse({ success: true, message: 'Menu item added' });
}

// ══════════════════════════════════════════════════════════════
//  ORDERS
// ══════════════════════════════════════════════════════════════

function handlePlaceOrder(params) {
  const { sessionId, items, total, tableNumber } = params;
  if (!sessionId || !items) return jsonResponse({ success: false, error: 'Missing fields' });

  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const oSheet = ss.getSheetByName(SHEET_ORDERS);
  const cSheet = ss.getSheetByName(SHEET_CUSTOMERS);

  ensureOrderHeaders(oSheet);

  const orderId = generateId('ORD');

  let parsedItems = [];
  try { parsedItems = JSON.parse(items); } catch(e) {}
  const initStatuses = {};
  parsedItems.forEach(item => { initStatuses[item.name] = 'Order placed'; });

  let tblNum = tableNumber || '';
  if (!tblNum && cSheet) {
    const cData = cSheet.getDataRange().getValues();
    for (let i = 1; i < cData.length; i++) {
      if (cData[i][4] === sessionId) { tblNum = cData[i][2]; break; }
    }
  }

  // col 9 = servedTimestamp (empty initially)
  oSheet.appendRow([
    orderId, sessionId, items,
    parseFloat(total) || 0,
    new Date().toISOString(),
    JSON.stringify(initStatuses),
    'pending',
    tblNum,
    ''  // servedTimestamp
  ]);

  if (cSheet) {
    const cData = cSheet.getDataRange().getValues();
    for (let i = 1; i < cData.length; i++) {
      if (cData[i][4] === sessionId) {
        cSheet.getRange(i + 1, 6).setValue(orderId);
        break;
      }
    }
  }

  return jsonResponse({ success: true, orderId });
}

function handleGetItemStatuses(params) {
  const { orderId } = params;
  if (!orderId) return jsonResponse({ success: false, error: 'Missing orderId' });

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ORDERS);
  const data  = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === orderId) {
      let itemStatuses = {};
      try { itemStatuses = JSON.parse(data[i][5] || '{}'); } catch(e) {}
      return jsonResponse({
        success: true, orderId,
        itemStatuses,
        paymentStatus: data[i][6] || 'pending'
      });
    }
  }
  return jsonResponse({ success: false, error: 'Order not found' });
}

function handleActiveOrders(params) {
  const { sessionId } = params;
  if (!sessionId) return jsonResponse({ success: false, error: 'Missing sessionId' });

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ORDERS);
  const data  = sheet.getDataRange().getValues();

  const orders = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row[1] !== sessionId) continue;
    if ((row[6] || 'pending') === 'paid') continue;
    let itemStatuses = {};
    try { itemStatuses = JSON.parse(row[5] || '{}'); } catch(e) {}
    orders.push({
      orderId:        row[0],
      items:          row[2],
      total:          row[3],
      timestamp:      row[4],
      itemStatuses,
      paymentStatus:  row[6] || 'pending',
      servedTimestamp: row[8] || ''
    });
  }

  orders.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
  return jsonResponse({ success: true, orders });
}

function handleUpdateItemStatus(params) {
  const { orderId, itemName, status } = params;
  const validStatuses = ['Order placed', 'Chef is cooking', 'Ready to serve'];
  if (!orderId || !itemName || !validStatuses.includes(status))
    return jsonResponse({ success: false, error: 'Invalid params' });

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ORDERS);
  const data  = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === orderId) {
      let itemStatuses = {};
      try { itemStatuses = JSON.parse(data[i][5] || '{}'); } catch(e) {}
      itemStatuses[itemName] = status;
      sheet.getRange(i + 1, 6).setValue(JSON.stringify(itemStatuses));

      // If ALL items are "Ready to serve", stamp servedTimestamp
      const allReady = Object.values(itemStatuses).every(s => s === 'Ready to serve');
      if (allReady && !data[i][8]) {
        sheet.getRange(i + 1, 9).setValue(new Date().toISOString());
      }

      return jsonResponse({ success: true, orderId, itemName, status });
    }
  }
  return jsonResponse({ success: false, error: 'Order not found' });
}

// Explicit mark served (admin can override)
function handleMarkServed(params) {
  const { orderId } = params;
  if (!orderId) return jsonResponse({ success: false, error: 'Missing orderId' });

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ORDERS);
  const data  = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === orderId) {
      sheet.getRange(i + 1, 9).setValue(new Date().toISOString());
      return jsonResponse({ success: true });
    }
  }
  return jsonResponse({ success: false, error: 'Order not found' });
}

function handleUpdatePayment(params) {
  const { orderId, paymentStatus } = params;
  if (!orderId || !['pending','paid'].includes(paymentStatus))
    return jsonResponse({ success: false, error: 'Invalid params' });

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ORDERS);
  const data  = sheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === orderId) {
      sheet.getRange(i + 1, 7).setValue(paymentStatus);
      // stamp servedTimestamp if not already set when marking paid
      if (paymentStatus === 'paid' && !data[i][8]) {
        sheet.getRange(i + 1, 9).setValue(new Date().toISOString());
      }
      return jsonResponse({ success: true, orderId, paymentStatus });
    }
  }
  return jsonResponse({ success: false, error: 'Order not found' });
}

function handleAdminOrders() {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const oSheet = ss.getSheetByName(SHEET_ORDERS);
  const cSheet = ss.getSheetByName(SHEET_CUSTOMERS);

  const oData = oSheet.getDataRange().getValues();
  const cData = cSheet.getDataRange().getValues();

  const custMap = {};
  for (let i = 1; i < cData.length; i++) {
    custMap[cData[i][4]] = { name: cData[i][1], tableNumber: cData[i][2], email: cData[i][3] };
  }

  const orders = [];
  for (let i = 1; i < oData.length; i++) {
    const row  = oData[i];
    const cust = custMap[row[1]] || {};
    let itemStatuses = {};
    try { itemStatuses = JSON.parse(row[5] || '{}'); } catch(e) {}
    orders.push({
      orderId:         row[0],
      sessionId:       row[1],
      items:           row[2],
      total:           row[3],
      timestamp:       row[4],
      itemStatuses,
      paymentStatus:   row[6] || 'pending',
      tableNumber:     row[7] || cust.tableNumber || '—',
      name:            cust.name        || '—',
      email:           cust.email       || '—',
      servedTimestamp: row[8] || ''
    });
  }

  orders.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
  return jsonResponse({ success: true, orders });
}

function handleOrderHistory(params) {
  const { sessionId } = params;
  if (!sessionId) return jsonResponse({ success: false, error: 'Missing sessionId' });

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_ORDERS);
  const data  = sheet.getDataRange().getValues();

  const orders = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (row[1] !== sessionId) continue;
    if ((row[6] || 'pending') !== 'paid') continue;
    let itemStatuses = {};
    try { itemStatuses = JSON.parse(row[5] || '{}'); } catch(e) {}
    orders.push({
      orderId:        row[0],
      items:          row[2],
      total:          row[3],
      timestamp:      row[4],
      itemStatuses,
      paymentStatus:  'paid',
      servedTimestamp: row[8] || ''
    });
  }

  orders.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
  return jsonResponse({ success: true, orders });
}

// ══════════════════════════════════════════════════════════════
//  KITCHEN QUEUE (live from orders sheet)
// ══════════════════════════════════════════════════════════════

function handleKitchenQueue() {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const oSheet = ss.getSheetByName(SHEET_ORDERS);
  const mSheet = ss.getSheetByName(SHEET_MENU);
  const cSheet = ss.getSheetByName(SHEET_CUSTOMERS);

  const oData = oSheet.getDataRange().getValues();
  const cData = cSheet ? cSheet.getDataRange().getValues() : [];
  const mData = mSheet.getDataRange().getValues();

  // Build cookTime map from menu
  const cookTimes = {};
  if (mData.length > 1) {
    const mHeaders = mData[0].map(h => String(h).trim().toLowerCase());
    const nameIdx = mHeaders.indexOf('item_name') >= 0 ? mHeaders.indexOf('item_name') : mHeaders.indexOf('name');
    const timeIdx = mHeaders.indexOf('estimatedtime') >= 0 ? mHeaders.indexOf('estimatedtime')
                  : mHeaders.indexOf('estimated_time') >= 0 ? mHeaders.indexOf('estimated_time') : -1;
    const priceIdx = mHeaders.indexOf('price');
    for (let i = 1; i < mData.length; i++) {
      const itemName = mData[i][nameIdx] || '';
      if (!itemName) continue;
      if (timeIdx >= 0 && mData[i][timeIdx]) {
        cookTimes[itemName] = parseFloat(mData[i][timeIdx]) || 10;
      } else {
        // fallback heuristic by price
        const price = parseFloat(mData[i][priceIdx]) || 0;
        cookTimes[itemName] = price > 200 ? 20 : price > 100 ? 15 : price > 50 ? 12 : 7;
      }
    }
  }

  // Build customer map
  const custMap = {};
  for (let i = 1; i < cData.length; i++) {
    custMap[cData[i][4]] = { name: cData[i][1], tableNumber: cData[i][2] };
  }

  // Active (unpaid) orders sorted by timestamp asc (oldest first = FIFO base)
  const activeOrders = [];
  for (let i = 1; i < oData.length; i++) {
    const row = oData[i];
    if ((row[6] || 'pending') === 'paid') continue;
    let items = [];
    try { items = JSON.parse(row[2] || '[]'); } catch(e) {}
    const cust = custMap[row[1]] || {};
    activeOrders.push({
      orderId:     row[0],
      sessionId:   row[1],
      items,
      total:       row[3],
      timestamp:   row[4],
      itemStatuses: (() => { try { return JSON.parse(row[5] || '{}'); } catch(e) { return {}; } })(),
      paymentStatus: row[6] || 'pending',
      tableNumber: row[7] || cust.tableNumber || '—',
      name:        cust.name || '—'
    });
  }

  activeOrders.sort((a, b) => new Date(a.timestamp) - new Date(b.timestamp));

  // ── SMART ALGORITHM ──────────────────────────────────────────
  // Count item frequencies for batch detection
  const nameFreq = {};
  activeOrders.forEach(o => o.items.forEach(i => { nameFreq[i.name] = (nameFreq[i.name]||0)+(i.qty||1); }));

  const now = Date.now();

  const scored = activeOrders.map((order, idx) => {
    let score = 0;
    let reason = 'normal';
    const batchWith = [];

    const maxCook = Math.max(...order.items.map(i => cookTimes[i.name] || 10), 5);
    const ageMin  = (now - new Date(order.timestamp).getTime()) / 60000;

    // ① Express bonus — item with ≤3 min cook time
    const hasExpress = order.items.some(i => (cookTimes[i.name] || 10) <= 3);
    if (hasExpress) { score += 50; reason = 'express'; }

    // ② Batch bonus — item name appears in multiple orders
    const batchItems = order.items.filter(i => nameFreq[i.name] > 1);
    if (batchItems.length) {
      score += batchItems.length * 30;
      if (reason === 'normal') reason = 'batch';
      batchItems.forEach(i => { if (!batchWith.includes(i.name)) batchWith.push(i.name); });
    }

    // ③ Long-gap bonus — large gap (>20 min) between this order's timestamp and the NEXT order's timestamp
    if (idx < activeOrders.length - 1) {
      const gapMin = (new Date(activeOrders[idx+1].timestamp) - new Date(order.timestamp)) / 60000;
      if (gapMin > 20) { score += 40; if (reason === 'normal') reason = 'gap'; }
    }

    // ④ Age factor — older orders get priority (capped at 30 pts)
    score += Math.min(30, Math.floor(ageMin));

    // ⑤ Cook time — shorter items get slight urgency boost
    score -= Math.min(15, maxCook);

    return { order, score, reason, batchWith, ageMin, maxCook };
  });

  scored.sort((a, b) => b.score - a.score);

  const queue = scored.map((entry, i) => ({
    position:    i + 1,
    orderId:     entry.order.orderId,
    tableNumber: entry.order.tableNumber,
    name:        entry.order.name,
    timestamp:   entry.order.timestamp,
    items:       entry.order.items.map(it => ({
      name:      it.name,
      qty:       it.qty || 1,
      cookTime:  cookTimes[it.name] || 10,
      batched:   entry.batchWith.includes(it.name)
    })),
    score:       Math.round(entry.score),
    reason:      entry.reason,
    batchWith:   entry.batchWith,
    ageMin:      Math.round(entry.ageMin),
    maxCookTime: entry.maxCook,
    itemStatuses: entry.order.itemStatuses
  }));

  return jsonResponse({ success: true, queue, cookTimes, batchStatuses: getBatchStatusMap_() });
}

// Helper: read kitchenStatus sheet into { orderId: batchStatus } map
function getBatchStatusMap_() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_KITCHEN_STATUS);
  if (!sheet) return {};
  const data  = sheet.getDataRange().getValues();
  const map   = {};
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) map[data[i][0]] = data[i][1] || 'pending';
  }
  return map;
}


// ══════════════════════════════════════════════════════════════
//  REVIEWS
// ══════════════════════════════════════════════════════════════

function handleSubmitReview(params) {
  const { orderId, sessionId, itemName, rating, review, guestName } = params;
  const ratingNum = parseInt(rating);
  if (!orderId || !itemName || !ratingNum || ratingNum < 1 || ratingNum > 5)
    return jsonResponse({ success: false, error: 'Invalid review params' });

  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const oSheet = ss.getSheetByName(SHEET_ORDERS);
  const oData  = oSheet.getDataRange().getValues();

  let orderValid = false;
  for (let i = 1; i < oData.length; i++) {
    if (oData[i][0] === orderId && oData[i][1] === sessionId && oData[i][6] === 'paid') {
      orderValid = true; break;
    }
  }
  if (!orderValid) return jsonResponse({ success: false, error: 'Order not eligible for review' });

  const rSheet = ss.getSheetByName(SHEET_REVIEWS);
  ensureReviewHeaders(rSheet);
  const rData = rSheet.getDataRange().getValues();
  for (let i = 1; i < rData.length; i++) {
    if (rData[i][1] === orderId && rData[i][2] === sessionId && rData[i][3] === itemName) {
      return jsonResponse({ success: false, error: 'Already reviewed' });
    }
  }

  const reviewId = generateId('REV');
  rSheet.appendRow([reviewId, orderId, sessionId, itemName, ratingNum, review || '', guestName || 'Guest', new Date().toISOString()]);
  return jsonResponse({ success: true, reviewId });
}

function handleGetReviews(params) {
  const { itemName } = params;
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_REVIEWS);
  ensureReviewHeaders(sheet);
  const data  = sheet.getDataRange().getValues();

  const reviews = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    if (itemName && row[3] !== itemName) continue;
    reviews.push({ reviewId:row[0], orderId:row[1], sessionId:row[2], itemName:row[3], rating:row[4], review:row[5], guestName:row[6], timestamp:row[7] });
  }

  reviews.sort((a, b) => new Date(b.timestamp) - new Date(a.timestamp));
  return jsonResponse({ success: true, reviews });
}

// ══════════════════════════════════════════════════════════════
//  STORY
// ══════════════════════════════════════════════════════════════

function handleGetStory(params) {
  const { type } = params;
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_STORY);
  if (!sheet) return jsonResponse({ success: true, posts: [] });
  ensureStoryHeaders(sheet);
  const data  = sheet.getDataRange().getValues();

  const posts = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    if (type && row[1] !== type) continue;
    posts.push({ storyId:row[0], type:row[1]||'post', title:row[2]||'', content:row[3]||'', imageUrl:row[4]||'', timestamp:row[5], tags:row[6]||'', pinned:String(row[7]).toUpperCase()==='TRUE' });
  }

  posts.sort((a, b) => {
    if (a.pinned && !b.pinned) return -1;
    if (!a.pinned && b.pinned) return 1;
    return new Date(b.timestamp) - new Date(a.timestamp);
  });
  return jsonResponse({ success: true, posts });
}

function handleAddStory(params) {
  const { title, content, imageUrl, type, tags, pinned } = params;
  if (!title && !imageUrl) return jsonResponse({ success: false, error: 'Story requires at least a title or image' });

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let sheet   = ss.getSheetByName(SHEET_STORY);
  if (!sheet) sheet = ss.insertSheet(SHEET_STORY);
  ensureStoryHeaders(sheet);

  const storyId = generateId('STR');
  sheet.appendRow([storyId, type||'post', title||'', content||'', imageUrl||'', new Date().toISOString(), tags||'', pinned==='TRUE'?'TRUE':'FALSE']);
  return jsonResponse({ success: true, storyId });
}

function handleDeleteStory(params) {
  const { storyId } = params;
  if (!storyId) return jsonResponse({ success: false, error: 'Missing storyId' });

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_STORY);
  if (!sheet) return jsonResponse({ success: false, error: 'Story sheet not found' });

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === storyId) { sheet.deleteRow(i + 1); return jsonResponse({ success: true }); }
  }
  return jsonResponse({ success: false, error: 'Story not found' });
}

function handleUpdateStory(params) {
  const { storyId, title, content, imageUrl, type, tags, pinned } = params;
  if (!storyId) return jsonResponse({ success: false, error: 'Missing storyId' });

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_STORY);
  if (!sheet) return jsonResponse({ success: false, error: 'Story sheet not found' });

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === storyId) {
      if (type)              sheet.getRange(i+1,2).setValue(type);
      if (title!==undefined) sheet.getRange(i+1,3).setValue(title);
      if (content!==undefined) sheet.getRange(i+1,4).setValue(content);
      if (imageUrl!==undefined) sheet.getRange(i+1,5).setValue(imageUrl);
      if (tags!==undefined)  sheet.getRange(i+1,7).setValue(tags);
      if (pinned!==undefined) sheet.getRange(i+1,8).setValue(pinned==='TRUE'?'TRUE':'FALSE');
      return jsonResponse({ success: true });
    }
  }
  return jsonResponse({ success: false, error: 'Story not found' });
}

// ══════════════════════════════════════════════════════════════
//  QUICK ORDER
// ══════════════════════════════════════════════════════════════

function handleQuickOrder(params) {
  const { tableNumber, guestName, items, total } = params;
  if (!tableNumber || !items) return jsonResponse({ success: false, error: 'Missing fields' });

  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const cSheet = ss.getSheetByName(SHEET_CUSTOMERS);
  const oSheet = ss.getSheetByName(SHEET_ORDERS);

  ensureHeaders(cSheet, ['timestamp','name','tableNumber','email','sessionId','orderId']);
  ensureOrderHeaders(oSheet);

  const sessionId = generateId('QKS');
  const orderId   = generateId('ORD');
  const email     = `quickorder+${sessionId.toLowerCase()}@atelier.local`;

  cSheet.appendRow([new Date().toISOString(), guestName||'Walk-in', tableNumber, email, sessionId, orderId]);

  let parsedItems = [];
  try { parsedItems = JSON.parse(items); } catch(e) {}
  const initStatuses = {};
  parsedItems.forEach(item => { initStatuses[item.name] = 'Order placed'; });

  oSheet.appendRow([orderId, sessionId, items, parseFloat(total)||0, new Date().toISOString(), JSON.stringify(initStatuses), 'pending', tableNumber, '']);
  return jsonResponse({ success: true, orderId, sessionId });
}

// ══════════════════════════════════════════════════════════════
//  INVENTORY  (now persisted in sheet)
//  Columns: itemId | name | category | qty | unit | minQty | lastUpdated | notes
// ══════════════════════════════════════════════════════════════

function handleGetInventory() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let sheet   = ss.getSheetByName(SHEET_INVENTORY);
  if (!sheet) sheet = ss.insertSheet(SHEET_INVENTORY);
  ensureInventoryHeaders(sheet);
  const data  = sheet.getDataRange().getValues();
  if (data.length < 2) return jsonResponse({ success: true, items: [] });
  const items = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    items.push({
      id:          row[0],
      name:        row[1],
      category:    row[2],
      qty:         parseFloat(row[3]) || 0,
      unit:        row[4] || 'pcs',
      minQty:      parseFloat(row[5]) || 0,
      lastUpdated: row[6] || '',
      notes:       row[7] || ''
    });
  }
  return jsonResponse({ success: true, items });
}

function handleUpdateInventory(params) {
  const { itemId, qty, notes } = params;
  if (!itemId) return jsonResponse({ success: false, error: 'Missing itemId' });
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_INVENTORY);
  if (!sheet) return jsonResponse({ success: false, error: 'Inventory sheet not found' });
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === itemId) {
      if (qty !== undefined) sheet.getRange(i+1, 4).setValue(parseFloat(qty) || 0);
      sheet.getRange(i+1, 7).setValue(new Date().toISOString());
      if (notes !== undefined) sheet.getRange(i+1, 8).setValue(notes);
      return jsonResponse({ success: true });
    }
  }
  return jsonResponse({ success: false, error: 'Item not found' });
}

function handleAddInventoryItem(params) {
  const { name, category, qty, unit, minQty, notes } = params;
  if (!name) return jsonResponse({ success: false, error: 'Missing name' });
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let sheet   = ss.getSheetByName(SHEET_INVENTORY);
  if (!sheet) sheet = ss.insertSheet(SHEET_INVENTORY);
  ensureInventoryHeaders(sheet);
  const itemId = generateId('INV');
  sheet.appendRow([itemId, name, category||'Other', parseFloat(qty)||0, unit||'pcs', parseFloat(minQty)||0, new Date().toISOString(), notes||'']);
  return jsonResponse({ success: true, itemId });
}

function handleDeleteInventoryItem(params) {
  const { itemId } = params;
  if (!itemId) return jsonResponse({ success: false, error: 'Missing itemId' });
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = ss.getSheetByName(SHEET_INVENTORY);
  if (!sheet) return jsonResponse({ success: false, error: 'Inventory sheet not found' });
  const data  = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === itemId) {
      sheet.deleteRow(i + 1);
      return jsonResponse({ success: true });
    }
  }
  return jsonResponse({ success: false, error: 'Item not found' });
}

// ══════════════════════════════════════════════════════════════
//  ANALYTICS  (enriched: inventory, food served on time, etc.)
// ══════════════════════════════════════════════════════════════

function handleAnalytics() {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const oSheet = ss.getSheetByName(SHEET_ORDERS);
  const rSheet = ss.getSheetByName(SHEET_REVIEWS);
  const mSheet = ss.getSheetByName(SHEET_MENU);
  const invSheet = ss.getSheetByName(SHEET_INVENTORY);

  const oData = oSheet.getDataRange().getValues();

  // ── Core sales metrics ────────────────────────────────────────
  const salesByDay  = {};
  const salesByHour = {};
  const itemCounts  = {};
  const itemRevenue = {};
  let totalRevenue = 0;
  let paidOrders   = 0;

  // ── Timeliness (served on time) ───────────────────────────────
  let servedOnTimeCount = 0, servedLateCount = 0, avgServeMin = 0;
  const serveTimesArr   = [];

  // ── Category analysis ─────────────────────────────────────────
  const categoryRevenue = {};
  const categoryCount   = {};
  const menuMap = {};
  if (mSheet) {
    const mData = mSheet.getDataRange().getValues();
    if (mData.length > 1) {
      const mh = mData[0].map(h => String(h).trim().toLowerCase());
      const ni = mh.indexOf('item_name') >= 0 ? mh.indexOf('item_name') : mh.indexOf('name');
      const ci = mh.indexOf('category');
      const pi = mh.indexOf('price');
      const ti = mh.indexOf('estimatedtime') >= 0 ? mh.indexOf('estimatedtime') : mh.indexOf('estimated_time') >= 0 ? mh.indexOf('estimated_time') : -1;
      for (let i = 1; i < mData.length; i++) {
        const nm = mData[i][ni] || '';
        if (!nm) continue;
        menuMap[nm] = {
          category:      mData[i][ci] || 'Other',
          price:         parseFloat(mData[i][pi]) || 0,
          estimatedTime: ti >= 0 ? (parseFloat(mData[i][ti]) || 0) : 0
        };
      }
    }
  }

  // ── Target serve time (sum of max cook-time per order) ─────────
  const TARGET_SERVE_MIN = 30; // default if no estimatedTime on items

  for (let i = 1; i < oData.length; i++) {
    const row = oData[i];
    if (row[6] !== 'paid') continue;
    paidOrders++;
    const day  = String(row[4]).slice(0, 10);
    const hour = new Date(row[4]).getHours();
    const total = parseFloat(row[3]) || 0;
    salesByDay[day]   = (salesByDay[day]  || 0) + total;
    salesByHour[hour] = (salesByHour[hour]|| 0) + total;
    totalRevenue += total;

    let items = [];
    try { items = JSON.parse(row[2]); } catch(e) {}
    items.forEach(item => {
      itemCounts[item.name]  = (itemCounts[item.name]  || 0) + (item.qty || 1);
      itemRevenue[item.name] = (itemRevenue[item.name] || 0) + (item.price || 0) * (item.qty || 1);
      const cat = menuMap[item.name]?.category || 'Other';
      categoryRevenue[cat] = (categoryRevenue[cat] || 0) + (item.price || 0) * (item.qty || 1);
      categoryCount[cat]   = (categoryCount[cat]   || 0) + (item.qty || 1);
    });

    // Timeliness: compare placeTimestamp → servedTimestamp
    const placeTs  = new Date(row[4]).getTime();
    const servedTs = row[8] ? new Date(row[8]).getTime() : null;
    if (servedTs && servedTs > placeTs) {
      const servMin = (servedTs - placeTs) / 60000;
      serveTimesArr.push(servMin);
      // Compute target for this order
      let target = TARGET_SERVE_MIN;
      if (items.length && Object.keys(menuMap).length) {
        const maxCook = Math.max(...items.map(it => menuMap[it.name]?.estimatedTime || 10), 5);
        target = maxCook + 10; // cook + 10 min buffer for service
      }
      if (servMin <= target) servedOnTimeCount++;
      else servedLateCount++;
    }
  }

  if (serveTimesArr.length) avgServeMin = serveTimesArr.reduce((a,b)=>a+b,0) / serveTimesArr.length;

  const topItems = Object.entries(itemCounts)
    .map(([name, count]) => ({ name, count, revenue: itemRevenue[name] || 0 }))
    .sort((a, b) => b.count - a.count).slice(0, 10);

  const categoryBreakdown = Object.entries(categoryRevenue)
    .map(([cat, rev]) => ({ category: cat, revenue: Math.round(rev), count: categoryCount[cat] || 0 }))
    .sort((a, b) => b.revenue - a.revenue);

  // ── Review stats ──────────────────────────────────────────────
  let reviewStats = { avgRating: 0, totalReviews: 0, byItem: {} };
  if (rSheet) {
    const rData = rSheet.getDataRange().getValues();
    let rSum = 0, rCount = 0;
    for (let i = 1; i < rData.length; i++) {
      const row = rData[i];
      if (!row[0]) continue;
      const rating = parseInt(row[4]) || 0;
      rSum += rating; rCount++;
      const item = row[3];
      if (!reviewStats.byItem[item]) reviewStats.byItem[item] = { sum: 0, count: 0 };
      reviewStats.byItem[item].sum   += rating;
      reviewStats.byItem[item].count += 1;
    }
    reviewStats.avgRating    = rCount > 0 ? (rSum / rCount).toFixed(2) : 0;
    reviewStats.totalReviews = rCount;
  }

  // ── Inventory analysis ─────────────────────────────────────────
  let inventoryAnalysis = { totalItems: 0, criticalItems: [], lowItems: [], okItems: [], totalValue: 0 };
  if (invSheet) {
    const iData = invSheet.getDataRange().getValues();
    for (let i = 1; i < iData.length; i++) {
      const row = iData[i];
      if (!row[0]) continue;
      const qty    = parseFloat(row[3]) || 0;
      const minQty = parseFloat(row[5]) || 0;
      const pct    = minQty > 0 ? qty / minQty : 2;
      inventoryAnalysis.totalItems++;
      const entry = { id:row[0], name:row[1], category:row[2], qty, unit:row[4]||'pcs', minQty, lastUpdated:row[6]||'' };
      if (pct <= 0.5)    inventoryAnalysis.criticalItems.push(entry);
      else if (pct <= 1) inventoryAnalysis.lowItems.push(entry);
      else               inventoryAnalysis.okItems.push(entry);
    }
  }

  // ── Peak hour ─────────────────────────────────────────────────
  let peakHour = null, peakVal = 0;
  Object.entries(salesByHour).forEach(([h, v]) => { if (v > peakVal) { peakVal = v; peakHour = Number(h); } });

  // ── Avg order value ───────────────────────────────────────────
  const avgOrderValue = paidOrders > 0 ? totalRevenue / paidOrders : 0;

  return jsonResponse({
    success: true,
    analytics: {
      totalRevenue,
      paidOrders,
      avgOrderValue: parseFloat(avgOrderValue.toFixed(2)),
      salesByDay,
      salesByHour,
      topItems,
      categoryBreakdown,
      reviewStats,
      inventoryAnalysis,
      timeliness: {
        measured:    serveTimesArr.length,
        onTime:      servedOnTimeCount,
        late:        servedLateCount,
        avgServeMin: parseFloat(avgServeMin.toFixed(1)),
        onTimePct:   serveTimesArr.length > 0 ? parseFloat((servedOnTimeCount / serveTimesArr.length * 100).toFixed(1)) : null
      },
      peakHour
    }
  });
}


// ══════════════════════════════════════════════════════════════
//  KITCHEN BATCH STATUS  (v5 — persisted per orderId)
//  Columns: orderId | batchStatus | updatedAt
//  batchStatus: 'pending' | 'cooking' | 'done'
// ══════════════════════════════════════════════════════════════

function ensureKitchenStatusHeaders(sheet) {
  if (sheet.getLastRow() === 0)
    sheet.appendRow(['orderId', 'batchStatus', 'updatedAt']);
}

function handleGetKitchenBatchStatus() {
  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let sheet   = ss.getSheetByName(SHEET_KITCHEN_STATUS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_KITCHEN_STATUS);
    ensureKitchenStatusHeaders(sheet);
    return jsonResponse({ success: true, batchStatuses: {} });
  }
  ensureKitchenStatusHeaders(sheet);
  const data = sheet.getDataRange().getValues();
  const batchStatuses = {};
  for (let i = 1; i < data.length; i++) {
    if (data[i][0]) batchStatuses[data[i][0]] = data[i][1] || 'pending';
  }
  return jsonResponse({ success: true, batchStatuses });
}

function handleUpdateKitchenBatchStatus(params) {
  const { orderId, batchStatus } = params;
  const valid = ['pending', 'cooking', 'done'];
  if (!orderId || !valid.includes(batchStatus))
    return jsonResponse({ success: false, error: 'Invalid params' });

  const ss    = SpreadsheetApp.getActiveSpreadsheet();
  let sheet   = ss.getSheetByName(SHEET_KITCHEN_STATUS);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_KITCHEN_STATUS);
    ensureKitchenStatusHeaders(sheet);
  }
  ensureKitchenStatusHeaders(sheet);

  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === orderId) {
      sheet.getRange(i + 1, 2).setValue(batchStatus);
      sheet.getRange(i + 1, 3).setValue(new Date().toISOString());
      if (batchStatus === 'cooking' || batchStatus === 'done') {
        _syncItemStatusesForBatch(orderId, batchStatus);
      }
      return jsonResponse({ success: true, orderId, batchStatus });
    }
  }

  // New row
  sheet.appendRow([orderId, batchStatus, new Date().toISOString()]);
  if (batchStatus === 'cooking' || batchStatus === 'done') {
    _syncItemStatusesForBatch(orderId, batchStatus);
  }
  return jsonResponse({ success: true, orderId, batchStatus });
}

// Sync itemStatuses in orders sheet when batch status changes
function _syncItemStatusesForBatch(orderId, batchStatus) {
  const ss     = SpreadsheetApp.getActiveSpreadsheet();
  const oSheet = ss.getSheetByName(SHEET_ORDERS);
  const data   = oSheet.getDataRange().getValues();

  for (let i = 1; i < data.length; i++) {
    if (data[i][0] !== orderId) continue;
    let itemStatuses = {};
    try { itemStatuses = JSON.parse(data[i][5] || '{}'); } catch(e) {}

    let changed = false;
    Object.keys(itemStatuses).forEach(itemName => {
      const cur = itemStatuses[itemName];
      if (batchStatus === 'cooking' && cur === 'Order placed') {
        itemStatuses[itemName] = 'Chef is cooking'; changed = true;
      } else if (batchStatus === 'done' && cur !== 'Ready to serve') {
        itemStatuses[itemName] = 'Ready to serve'; changed = true;
      }
    });

    if (changed) {
      oSheet.getRange(i + 1, 6).setValue(JSON.stringify(itemStatuses));
      if (batchStatus === 'done') {
        const allReady = Object.values(itemStatuses).every(s => s === 'Ready to serve');
        if (allReady && !data[i][8]) {
          oSheet.getRange(i + 1, 9).setValue(new Date().toISOString());
        }
      }
    }
    break;
  }
}


// ── UTILITIES ─────────────────────────────────────────────────
  const chars = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  let id = '';
  for (let i = 0; i < 6; i++) id += chars[Math.floor(Math.random() * chars.length)];
  return prefix + '-' + id;
}

function ensureHeaders(sheet, headers) {
  if (sheet.getLastRow() === 0) sheet.appendRow(headers);
}

// v4: includes estimatedTime
function ensureMenuHeaders(sheet) {
  if (sheet.getLastRow() === 0)
    sheet.appendRow(['category', 'item_name', 'price', 'available', 'description', 'image', 'estimatedTime']);
}

// v4: includes servedTimestamp
function ensureOrderHeaders(sheet) {
  if (sheet.getLastRow() === 0)
    sheet.appendRow(['orderId', 'sessionId', 'items', 'total', 'timestamp', 'itemStatuses', 'paymentStatus', 'tableNumber', 'servedTimestamp']);
}

function ensureReviewHeaders(sheet) {
  if (sheet.getLastRow() === 0)
    sheet.appendRow(['reviewId', 'orderId', 'sessionId', 'itemName', 'rating', 'review', 'guestName', 'timestamp']);
}

// v4: includes lastUpdated, notes
function ensureInventoryHeaders(sheet) {
  if (sheet.getLastRow() === 0)
    sheet.appendRow(['itemId', 'name', 'category', 'qty', 'unit', 'minQty', 'lastUpdated', 'notes']);
}

function ensureStoryHeaders(sheet) {
  if (sheet.getLastRow() === 0)
    sheet.appendRow(['storyId', 'type', 'title', 'content', 'imageUrl', 'timestamp', 'tags', 'pinned']);
}

function testAll() {
  Logger.log(handleGetMenu().getContent());
  Logger.log(handleAdminOrders().getContent());
  Logger.log(handleKitchenQueue().getContent());
  Logger.log(handleGetInventory().getContent());
  Logger.log(handleAnalytics().getContent());
}
