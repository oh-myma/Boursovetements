const SHEET_NAME = 'Inventory';
const FORM_SHEET_NAME = 'Form responses 1';
const CACHE_KEY = 'inventory_data';
const CACHE_TTL = 30; // seconds

const ITEM_CATEGORIES = [
  "Haut/Top",
  "Pantalon/Jupe/Short",
  "Robe/Combinaison",
  "Sac",
  "Manteau/Veste",
  "Accessoires",
  "Autre"
];

// 1. Serve the Web App
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
      .setTitle('Boursovetements Staff Portal')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// Helper: Get the spreadsheet once
function getSpreadsheet() {
  return SpreadsheetApp.getActiveSpreadsheet();
}

// Find the next available student ID.
// Primary range: 1000–1999. If full, overflow to 4000+ (skipping thrift store ranges).
function _findNextStudentId(usedIds) {
  for (let id = 1000; id < 2000; id++) {
    if (!usedIds.has(id)) return id;
  }
  let id = 4000;
  while (usedIds.has(id)) id++;
  return id;
}

// Find the next available thrift store ID within the store's fixed range.
// UPFL: 2000–2999 | Gloryland: 3000–3999. Returns null if the range is full.
function _findNextThriftId(usedIds, storeSource) {
  const minId = storeSource === 'UPFL' ? 2000 : 3000;
  const maxId = minId + 999;
  for (let id = minId; id <= maxId; id++) {
    if (!usedIds.has(id)) return id;
  }
  return null;
}

// Helper: Try to acquire a script-wide lock. Returns the lock or null if busy.
function _acquireLock(timeoutMs) {
  const lock = LockService.getScriptLock();
  try { lock.waitLock(timeoutMs || 5000); return lock; }
  catch(e) { return null; }
}

// Helper: Invalidate cached inventory.
function invalidateInventoryCache() {
  CacheService.getScriptCache().remove(CACHE_KEY);
}

// Inventory sheet columns (1-indexed / 0-indexed):
//   A(1)/[0]  = Nom/Last Name
//   B(2)/[1]  = Prenom/Name
//   C(3)/[2]  = SCIPER
//   D(4)/[3]  = Email
//   E(5)/[4]  = Categorie de vetement
//   F(6)/[5]  = Couleur de l'article
//   G(7)/[6]  = Taille / Size
//   H(8)/[7]  = Marque / Brand
//   I(9)/[8]  = Prix / Price
//   J(10)/[9] = Commentaires
//   K(11)/[10]= Numéro (ItemId)
//   L(12)/[11]= Vendu (Sold)
//   M(13)/[12]= Rendu (Returned)
//   N(14)/[13]= En stock (InStock — internal system column)

function _readInventoryFromSheet() {
  const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  data.shift();
  return data.map((row, index) => ({
    rowNumber: index + 2,
    lastName:  row[0],
    firstName: row[1],
    sciper:    String(row[2]),
    email:     row[3],
    category:  row[4],
    color:     row[5],
    size:      row[6],
    brand:     row[7],
    price:     row[8],
    comments:  row[9]  || "",
    itemId:    String(row[10]),
    sold:      row[11],
    returned:  row[12],
    inStock:   row[13]
  }));
}

// 2. Public read: uses 30s cache. Safe for all read-only operations.
function getInventoryData() {
  const cache = CacheService.getScriptCache();
  const cached = cache.get(CACHE_KEY);
  if (cached) return JSON.parse(cached);

  const result = _readInventoryFromSheet();
  try { cache.put(CACHE_KEY, JSON.stringify(result), CACHE_TTL); } catch(e) {}
  return result;
}

// Update an item's comment
function updateItemComment(itemId, newComment) {
  const lock = _acquireLock();
  if (!lock) return { success: false, message: "System busy. Please try again in a moment." };

  try {
    const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
    const data = _readInventoryFromSheet();
    const item = data.find(i => i.itemId === String(itemId).trim());

    if (item) {
      sheet.getRange(item.rowNumber, 10).setValue(newComment); // col J = Commentaires
      invalidateInventoryCache();
      return { success: true };
    }
    return { success: false, message: "Item not found." };
  } finally {
    lock.releaseLock();
  }
}

// 3a. MODE B: Fetch item info to add to the POS Cart — read-only, cache is fine
function getItemForCart(itemIdToFind) {
  const data = getInventoryData();
  const item = data.find(i => i.itemId === String(itemIdToFind).trim());

  if (!item) return { success: false, message: "Item ID not found in Inventory." };
  if (item.sold === true) return { success: false, message: "This item is already marked as sold!" };

  return { success: true, item: {
    id:       item.itemId,
    category: item.category,
    color:    item.color,
    size:     item.size,
    brand:    item.brand,
    price:    item.price,
    comments: item.comments
  }};
}

// 3b. MODE B: Process the cart checkout
function processCartSale(itemIdsArray) {
  const lock = _acquireLock();
  if (!lock) return { success: false, message: "System busy. Please try again in a moment." };

  try {
    const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
    const data = _readInventoryFromSheet();
    let updatedCount = 0;

    itemIdsArray.forEach(id => {
      const item = data.find(i => i.itemId === String(id));
      if (item && !item.sold) {
        // sold(col L/12), returned(col M/13), inStock(col N/14)
        sheet.getRange(item.rowNumber, 12, 1, 3).setValues([[true, item.returned, false]]);
        updatedCount++;
      }
    });

    if (updatedCount > 0) invalidateInventoryCache();
    return { success: true, count: updatedCount };
  } finally {
    lock.releaseLock();
  }
}

// 5. MODE A: Search Form Responses — read-only, no lock needed
// Form sheet columns (1-indexed / 0-indexed):
//   A(1)/[0]  = Timestamp
//   B(2)/[1]  = Nom / Last name
//   C(3)/[2]  = Prénom / Name
//   D(4)/[3]  = SCIPER
//   E(5)/[4]  = Email
//   F(6)/[5]  = Catégorie du vêtement
//   G(7)/[6]  = Couleur de l'article
//   H(8)/[7]  = Taille / Size
//   I(9)/[8]  = Marque / Brand
//   J(10)/[9] = Prix / Price
//   K(11)/[10]= Remarque / Remark
//   L(12)/[11]= Processed (system column)
//   M(13)/[12]= AssignedId (system column)
function searchUnprocessedItems(searchValue, searchType) {
  const sheet = getSpreadsheet().getSheetByName(FORM_SHEET_NAME);
  const data = sheet.getDataRange().getValues();
  data.shift();

  const searchNorm = String(searchValue).trim().toLowerCase();
  const foundItems = [];

  data.forEach((row, index) => {
    let match = false;
    if (searchType === 'sciper'   && String(row[3]).trim() === String(searchValue).trim()) match = true;
    else if (searchType === 'email'    && String(row[4]).trim().toLowerCase() === searchNorm) match = true;
    else if (searchType === 'lastName' && String(row[1]).trim().toLowerCase() === searchNorm) match = true;

    if (match) {
      foundItems.push({
        formRow:    index + 2,
        lastName:   row[1],
        firstName:  row[2],
        sciper:     row[3],
        email:      row[4],
        category:   row[5],
        color:      row[6],
        size:       row[7],
        brand:      row[8],
        price:      row[9],
        remark:     row[10],
        processed:  row[11] === true || String(row[11]).toLowerCase() === 'true',
        assignedId: row[12] || ''
      });
    }
  });
  return foundItems;
}

// 6. MODE A: Process drop-offs and generate Item IDs
function processItemArrivals(itemsToProcess) {
  const lock = _acquireLock(5000);
  if (!lock) return { success: false, message: "System busy. Please wait a moment and try again." };

  try {
    const ss = getSpreadsheet();
    const invSheet  = ss.getSheetByName(SHEET_NAME);
    const formSheet = ss.getSheetByName(FORM_SHEET_NAME);

    let lastRow = invSheet.getLastRow();
    let idData = [];
    const usedIds = new Set();

    if (lastRow > 1) {
      idData = invSheet.getRange("K2:K" + lastRow).getValues(); // col K = ItemId
      idData.forEach(row => {
        const id = parseInt(row[0]);
        if (!isNaN(id)) usedIds.add(id);
      });
    }

    const formLastRow = formSheet.getLastRow();
    const formProcessedCol = formLastRow > 1
      ? formSheet.getRange(2, 12, formLastRow - 1, 1).getValues() // col L(12) = Processed
      : [];

    let addedItems = [];

    let maxRows = invSheet.getMaxRows();
    let checkValues = invSheet.getRange(1, 1, maxRows, 14).getValues(); // 14 cols (A–N)
    let insertRow = 2;

    const checkboxRule  = SpreadsheetApp.newDataValidation().requireCheckbox().build();
    const categoryRule  = SpreadsheetApp.newDataValidation()
      .requireValueInList(ITEM_CATEGORIES, true).build();

    itemsToProcess.forEach(item => {
      // Duplicate-processing guard
      if (item.formRow && !item.processed) {
        const formRowIndex = item.formRow - 2;
        if (formRowIndex >= 0 && formRowIndex < formProcessedCol.length) {
          if (formProcessedCol[formRowIndex][0] === true) {
            addedItems.push({ category: item.category, skipped: true, reason: 'Already processed by another operator.' });
            return;
          }
        }
      }

      // Assign next available student ID (1000–1999, overflow to 4000+)
      const nextId = _findNextStudentId(usedIds);
      usedIds.add(nextId); // reserve it before the next iteration

      let updatedExisting = false;

      if (item.processed && item.assignedId) {
        for (let i = 0; i < idData.length; i++) {
          if (String(idData[i][0]) === String(item.assignedId)) {
            let targetRow = i + 2;
            // Write price(I/9), comments(J/10), itemId(K/11), sold(L/12), returned(M/13), inStock(N/14)
            invSheet.getRange(targetRow, 9, 1, 6).setValues([[item.price, item.comments || "", nextId, false, false, true]]);
            updatedExisting = true;
            break;
          }
        }
      }

      if (!updatedExisting) {
        while (true) {
          if (insertRow > maxRows) {
            invSheet.insertRowAfter(maxRows);
            maxRows++;
            break;
          }
          let rowData = checkValues[insertRow - 1];
          let isRowEmpty = rowData.every(cell => cell === "" || cell === false || cell === null);
          if (isRowEmpty) break;
          insertRow++;
        }

        // 14 columns: lastName, firstName, sciper, email, category, color, size, brand,
        //             price, comments, itemId, sold, returned, inStock
        invSheet.getRange(insertRow, 1, 1, 14).setValues([[
          item.lastName, item.firstName, item.sciper, item.email,
          item.category, item.color, item.size, item.brand,
          item.price, item.comments || "", nextId, false, false, true
        ]]);
        // Dropdown validation on category (col E/5)
        invSheet.getRange(insertRow, 5).setDataValidation(categoryRule);
        // Checkbox validation on sold(L/12), returned(M/13), inStock(N/14)
        invSheet.getRange(insertRow, 12, 1, 3).setDataValidation(checkboxRule);

        if (insertRow <= checkValues.length) {
          checkValues[insertRow - 1] = ["FILLED"];
        }
      }

      if (item.formRow) {
        formSheet.getRange(item.formRow, 12).setDataValidation(checkboxRule); // col L(12) = Processed
        formSheet.getRange(item.formRow, 12, 1, 2).setValues([[true, nextId]]);  // Processed + AssignedId
      }

      addedItems.push({ category: item.category, color: item.color, size: item.size, brand: item.brand, id: nextId, price: item.price });
    });

    invalidateInventoryCache();
    return { success: true, items: addedItems };
  } catch (error) {
    return { success: false, message: "An error occurred: " + error.toString() };
  } finally {
    lock.releaseLock();
  }
}

// 6b. MODE E: Add a single thrift store item to inventory (UPFL or Gloryland)
function addThriftStoreItem(storeSource, itemData) {
  const lock = _acquireLock(5000);
  if (!lock) return { success: false, message: "System busy. Please try again in a moment." };

  try {
    const invSheet = getSpreadsheet().getSheetByName(SHEET_NAME);

    // Build full set of used IDs
    const lastRow = invSheet.getLastRow();
    const usedIds = new Set();
    if (lastRow > 1) {
      invSheet.getRange("K2:K" + lastRow).getValues().forEach(row => {
        const id = parseInt(row[0]);
        if (!isNaN(id)) usedIds.add(id);
      });
    }

    const nextId = _findNextThriftId(usedIds, storeSource);
    if (nextId === null) {
      return { success: false, message: `ID range for ${storeSource} is full (no more IDs available).` };
    }

    // Find the first empty row
    const maxRows = invSheet.getMaxRows();
    const checkValues = invSheet.getRange(1, 1, maxRows, 14).getValues();
    let insertRow = 2;
    while (true) {
      if (insertRow > maxRows) { invSheet.insertRowAfter(maxRows); break; }
      const rowData = checkValues[insertRow - 1];
      if (rowData.every(cell => cell === "" || cell === false || cell === null)) break;
      insertRow++;
    }

    const checkboxRule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
    const categoryRule = SpreadsheetApp.newDataValidation()
      .requireValueInList(ITEM_CATEGORIES, true).build();

    // lastName = store name (so it is searchable in Returns), firstName = ""
    invSheet.getRange(insertRow, 1, 1, 14).setValues([[
      storeSource, "", "", "",
      itemData.category, itemData.color, itemData.size, itemData.brand,
      itemData.price, itemData.comments || "", nextId, false, false, true
    ]]);
    invSheet.getRange(insertRow, 5).setDataValidation(categoryRule);
    invSheet.getRange(insertRow, 12, 1, 3).setDataValidation(checkboxRule);

    invalidateInventoryCache();
    return { success: true, id: nextId, store: storeSource };
  } catch (error) {
    return { success: false, message: "An error occurred: " + error.toString() };
  } finally {
    lock.releaseLock();
  }
}

// 7. MODE C: Search Inventory for Returns — read-only, cache is fine
function searchReturnsData(searchValue, searchType) {
  const data = getInventoryData();
  const searchNorm = String(searchValue).trim().toLowerCase();
  const foundItems = [];

  data.forEach(item => {
    let match = false;
    if (searchType === 'sciper'   && item.sciper.trim() === String(searchValue).trim()) match = true;
    else if (searchType === 'email'    && item.email.trim().toLowerCase() === searchNorm) match = true;
    else if (searchType === 'lastName' && item.lastName.trim().toLowerCase() === searchNorm) match = true;
    if (match) foundItems.push(item);
  });
  return foundItems;
}

// 8. MODE C: Process Selected Returns
function processSelectedReturns(rowNumbers) {
  if (rowNumbers.length === 0) return { success: true, count: 0 };

  const lock = _acquireLock();
  if (!lock) return { success: false, message: "System busy. Please try again in a moment." };

  try {
    const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
    sheet.getRangeList(rowNumbers.map(r => `M${r}`)).check(); // col M = Rendu/Returned
    invalidateInventoryCache();
    return { success: true, count: rowNumbers.length };
  } finally {
    lock.releaseLock();
  }
}

// 9. MODE D: Reset all stock to missing
function resetAllStock() {
  const lock = _acquireLock(5000);
  if (!lock) return { success: false, message: "System busy. Please try again in a moment." };

  try {
    const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
    const lastRow = sheet.getLastRow();

    if (lastRow > 1) {
      const range = sheet.getRange(2, 14, lastRow - 1, 1); // col N = InStock
      range.setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());
      range.uncheck();
    }

    invalidateInventoryCache();
    return { success: true };
  } finally {
    lock.releaseLock();
  }
}

// 10. MODE D: Mark a single item as in stock
function markItemInStock(itemIdToFind, forceOverride = false) {
  const lock = _acquireLock();
  if (!lock) return { success: false, message: "System busy. Please try again in a moment." };

  try {
    const sheet = getSpreadsheet().getSheetByName(SHEET_NAME);
    const data = _readInventoryFromSheet();

    const item = data.find(i => i.itemId === String(itemIdToFind).trim());
    if (!item) return { success: false, message: "Item ID not found in Inventory." };

    if (item.sold === true && !forceOverride) {
      return { success: false, conflict: true, id: item.itemId, category: item.category, color: item.color, size: item.size, brand: item.brand };
    }

    if (forceOverride) {
      // sold(L/12), returned(M/13), inStock(N/14)
      sheet.getRange(item.rowNumber, 12, 1, 3).setValues([[false, item.returned, true]]);
    } else {
      sheet.getRange(item.rowNumber, 14).setValue(true); // col N = InStock
    }

    invalidateInventoryCache();
    return { success: true, category: item.category, color: item.color, size: item.size, brand: item.brand, id: item.itemId, forced: forceOverride, price: item.price, comments: item.comments };
  } finally {
    lock.releaseLock();
  }
}

// 11. MODE C: Calculate Global Payout Dashboard — read-only, cache is fine
function getPayoutSummary() {
  const data = getInventoryData();
  let userTotals = {};

  data.forEach(item => {
    let needsPayout = false;
    if (item.returned === false) {
      if (item.sold === true) {
        needsPayout = true; // Sold item
      } else if (item.sold === false && item.inStock === false) {
        needsPayout = true; // Lost/Stolen item
      }
    }

    if (needsPayout) {
      let price = parseFloat(item.price) || 0;
      let userKey = String(item.sciper).trim() || String(item.email).trim() || String(item.lastName).trim();
      if (!userTotals[userKey]) userTotals[userKey] = 0;
      userTotals[userKey] += price;
    }
  });

  let grandTotalOwed = 0;
  let cashTotalOwed = 0;
  const threshold = 40; // in CHF

  for (let key in userTotals) {
    let amount = userTotals[key];
    grandTotalOwed += amount;
    if (amount >= threshold) cashTotalOwed += amount;
  }

  return { success: true, grandTotal: grandTotalOwed, cashTotal: cashTotalOwed };
}
