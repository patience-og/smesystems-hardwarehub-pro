// ============================================================
//  HardwareHub Pro — Code.gs  (CLEAN REWRITE)
//  SME Systems Studio — Patience Oduori
// ============================================================

var SS_ID = '1QFMKqkILPIRI1MN_FHRB-yZT_0-oevlxcQTOC9LM9U0';

function ss() { return SpreadsheetApp.openById(SS_ID); }
function sh(name) { return ss().getSheetByName(name); }
function rows(name) { return sh(name).getDataRange().getValues(); }
function tz() { return Session.getScriptTimeZone(); }
function fdate(d) { try { return Utilities.formatDate(new Date(d), tz(), 'yyyy-MM-dd'); } catch(e) { return ''; } }
function uid(p) { return (p||'X') + '_' + new Date().getTime() + '_' + Math.floor(Math.random()*9999); }

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('HardwareHub Pro')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

// LOGIN
function loginUser(u, p) {
  var users = { admin:{p:'admin123',name:'Admin',role:'admin'}, cashier:{p:'cashier123',name:'Cashier',role:'cashier'} };
  if (users[u] && users[u].p === p) return { success:true, user:{ name:users[u].name, role:users[u].role } };
  return { success:false, error:'Invalid username or password' };
}

// SETTINGS
function getSettings() {
  try {
    var data = rows('Settings');
    var s = {};
    for (var i = 1; i < data.length; i++) { if (data[i][0]) s[String(data[i][0])] = data[i][1]; }
    return { success:true, data:s };
  } catch(e) { return { success:true, data:{ shopName:'HardwareHub Pro', currency:'KES' } }; }
}

function saveSettings(data) {
  try {
    var sheet = sh('Settings');
    var existing = sheet.getDataRange().getValues();
    var map = {};
    for (var i = 1; i < existing.length; i++) map[existing[i][0]] = i + 1;
    for (var k in data) {
      if (map[k]) sheet.getRange(map[k], 2).setValue(data[k]);
      else sheet.appendRow([k, data[k]]);
    }
    return { success:true };
  } catch(e) { return { success:false, error:e.message }; }
}

// DASHBOARD
function getDashboard() {
  try {
    var salesData = rows('Sales Log');
    var invData = rows('Products');
    var creditData = rows('Credits');

    var totalRev = 0, totalTxns = 0;
    var catRev = {}, dateRev = {};
    var recent = [];

    for (var i = 1; i < salesData.length; i++) {
      var r = salesData[i];
      if (!r[0]) continue;
      var total = parseFloat(r[6]) || 0;
      var cat = String(r[9] || 'Other');
      var d = fdate(r[1]);
      totalRev += total;
      totalTxns++;
      catRev[cat] = (catRev[cat] || 0) + total;
      dateRev[d] = (dateRev[d] || 0) + total;
    }

    // Last 7 dates with sales
    var sortedDates = Object.keys(dateRev).sort();
    var trend = {};
    var last7 = sortedDates.slice(-7);
    for (var i = 0; i < last7.length; i++) trend[last7[i]] = dateRev[last7[i]];

    // Recent 8
    for (var i = salesData.length - 1; i >= 1 && recent.length < 8; i--) {
      var r = salesData[i];
      if (!r[0]) continue;
      recent.push({ date:fdate(r[1]), receiptNo:String(r[2]), customer:String(r[3]||'Walk-in'), total:parseFloat(r[6])||0, payment:String(r[7]||'') });
    }

    // Inventory counts
    var totalProds = 0, lowStock = 0, outStock = 0;
    for (var i = 1; i < invData.length; i++) {
      if (!invData[i][0]) continue;
      totalProds++;
      var st = String(invData[i][10] || '');
      if (st === 'Low Stock') lowStock++;
      if (st === 'Out of Stock') outStock++;
    }

    // Credit
    var today = fdate(new Date());
    var totalCredit = 0, creditAccounts = 0, overdueCredit = 0;
    for (var i = 1; i < creditData.length; i++) {
      if (!creditData[i][0]) continue;
      var st = String(creditData[i][9] || '');
      var due = fdate(creditData[i][6]);
      if (st !== 'Paid') {
        if (due && due < today) st = 'Overdue';
        totalCredit += (parseFloat(creditData[i][7])||0) - (parseFloat(creditData[i][8])||0);
        creditAccounts++;
        if (st === 'Overdue') overdueCredit++;
      }
    }

    return {
      success: true,
      totalRev: totalRev, totalTxns: totalTxns,
      totalProds: totalProds, lowStock: lowStock, outStock: outStock,
      totalCredit: totalCredit, creditAccounts: creditAccounts, overdueCredit: overdueCredit,
      trend: trend, catRev: catRev, recent: recent
    };
  } catch(e) { return { success:false, error:e.message }; }
}

// INVENTORY
function getInventory() {
  try {
    var data = rows('Products');
    var out = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      var stock = parseInt(data[i][6]) || 0;
      var min = parseInt(data[i][7]) || 5;
      out.push({ id:String(data[i][0]), name:String(data[i][1]), category:String(data[i][2]), sku:String(data[i][3]||''), unit:String(data[i][4]||'pcs'), description:String(data[i][5]||''), stock:stock, minStock:min, costPrice:parseFloat(data[i][8])||0, sellingPrice:parseFloat(data[i][9])||0, status:stock===0?'Out of Stock':stock<=min?'Low Stock':'In Stock' });
    }
    return { success:true, data:out };
  } catch(e) { return { success:false, error:e.message }; }
}

function addProduct(d) {
  try {
    var stock = parseInt(d.stock)||0, min = parseInt(d.minStock)||5;
    var id = uid('PRD');
    sh('Products').appendRow([id, d.name, d.category, d.sku||'', d.unit||'pcs', d.description||'', stock, min, parseFloat(d.costPrice)||0, parseFloat(d.sellingPrice)||0, stock===0?'Out of Stock':stock<=min?'Low Stock':'In Stock', new Date()]);
    return { success:true };
  } catch(e) { return { success:false, error:e.message }; }
}

function updateProduct(d) {
  try {
    var sheet = sh('Products');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(d.id)) {
        var stock = parseInt(d.stock)||0, min = parseInt(d.minStock)||5;
        sheet.getRange(i+1,1,1,12).setValues([[d.id,d.name,d.category,d.sku||'',d.unit||'pcs',d.description||'',stock,min,parseFloat(d.costPrice)||0,parseFloat(d.sellingPrice)||0,stock===0?'Out of Stock':stock<=min?'Low Stock':'In Stock',data[i][11]]]);
        return { success:true };
      }
    }
    return { success:false, error:'Not found' };
  } catch(e) { return { success:false, error:e.message }; }
}

function deleteProduct(id) {
  try {
    var sheet = sh('Products');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) { sheet.deleteRow(i+1); return { success:true }; }
    }
    return { success:false, error:'Not found' };
  } catch(e) { return { success:false, error:e.message }; }
}

// SALES
function createSale(sale) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var salesSheet = sh('Sales Log');
    var itemsSheet = sh('Sale Items');
    var invSheet = sh('Products');
    var receipt = 'HH-' + (1000 + salesSheet.getLastRow());
    var today = fdate(new Date());
    var saleId = uid('SALE');
    var cat = sale.items && sale.items.length ? (sale.items[0].category||'Other') : 'Other';
    salesSheet.appendRow([saleId, today, receipt, sale.customerName||'Walk-in', sale.customerPhone||'', sale.cashier||'Cashier', parseFloat(sale.total)||0, sale.paymentMethod||'Cash', parseFloat(sale.amountPaid)||0, cat, new Date()]);
    var invData = invSheet.getDataRange().getValues();
    for (var i = 0; i < sale.items.length; i++) {
      var item = sale.items[i];
      itemsSheet.appendRow([uid('ITM'), saleId, receipt, item.name, item.qty, item.price, item.price*item.qty, item.category||'']);
      for (var j = 1; j < invData.length; j++) {
        if (String(invData[j][1]) === String(item.name)) {
          var ns = Math.max(0, (parseInt(invData[j][6])||0) - (parseInt(item.qty)||0));
          var min = parseInt(invData[j][7])||5;
          invSheet.getRange(j+1,7).setValue(ns);
          invSheet.getRange(j+1,11).setValue(ns===0?'Out of Stock':ns<=min?'Low Stock':'In Stock');
          invData[j][6] = ns; break;
        }
      }
    }
    if (sale.paymentMethod === 'Credit') {
      sh('Credits').appendRow([uid('CR'), saleId, receipt, sale.customerName||'', sale.customerPhone||'', today, sale.creditDueDate||'', parseFloat(sale.total)||0, 0, 'Unpaid', '', new Date()]);
    }
    lock.releaseLock();
    return { success:true, receipt:receipt };
  } catch(e) { return { success:false, error:e.message }; }
}

function getSales(limit) {
  try {
    var data = rows('Sales Log');
    var out = [];
    var max = limit || 200;
    for (var i = data.length-1; i >= 1 && out.length < max; i--) {
      if (!data[i][0]) continue;
      out.push({ id:String(data[i][0]), date:fdate(data[i][1]), receiptNo:String(data[i][2]), customer:String(data[i][3]||'Walk-in'), cashier:String(data[i][5]||''), total:parseFloat(data[i][6])||0, payment:String(data[i][7]||'') });
    }
    return { success:true, data:out };
  } catch(e) { return { success:false, error:e.message }; }
}

function getSaleItems(saleId) {
  try {
    var data = rows('Sale Items');
    var out = [];
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][1]) === String(saleId)) out.push({ name:String(data[i][3]), qty:data[i][4], price:data[i][5], total:data[i][6] });
    }
    return { success:true, data:out };
  } catch(e) { return { success:false, error:e.message }; }
}

function getSalesReport(start, end) {
  try {
    var data = rows('Sales Log');
    var out = [], total = 0;
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      var d = fdate(data[i][1]);
      if (d >= start && d <= end) {
        out.push({ date:d, receiptNo:String(data[i][2]), customer:String(data[i][3]||'Walk-in'), total:parseFloat(data[i][6])||0, payment:String(data[i][7]||''), cashier:String(data[i][5]||'') });
        total += parseFloat(data[i][6])||0;
      }
    }
    return { success:true, data:out, total:total };
  } catch(e) { return { success:false, error:e.message }; }
}

// CUSTOMERS
function getCustomers() {
  try {
    var data = rows('Customers');
    var out = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      out.push({ id:String(data[i][0]), name:String(data[i][1]), phone:String(data[i][2]||''), email:String(data[i][3]||''), businessName:String(data[i][4]||''), totalSpent:parseFloat(data[i][6])||0, visits:parseInt(data[i][7])||0, dateAdded:fdate(data[i][8]), notes:String(data[i][9]||'') });
    }
    return { success:true, data:out };
  } catch(e) { return { success:false, error:e.message }; }
}

function addCustomer(d) {
  try {
    sh('Customers').appendRow([uid('CUST'), d.name, d.phone||'', d.email||'', d.businessName||'', '', 0, 0, fdate(new Date()), d.notes||'']);
    return { success:true };
  } catch(e) { return { success:false, error:e.message }; }
}

function deleteCustomer(id) {
  try {
    var sheet = sh('Customers');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) { sheet.deleteRow(i+1); return { success:true }; }
    }
    return { success:false, error:'Not found' };
  } catch(e) { return { success:false, error:e.message }; }
}

// EXPENSES
function getExpenses() {
  try {
    var data = rows('Expenses');
    var out = [];
    for (var i = data.length-1; i >= 1; i--) {
      if (!data[i][0]) continue;
      out.push({ id:String(data[i][0]), date:fdate(data[i][1]), category:String(data[i][2]||''), description:String(data[i][3]||''), amount:parseFloat(data[i][4])||0, notes:String(data[i][5]||''), recordedBy:String(data[i][6]||'') });
    }
    return { success:true, data:out };
  } catch(e) { return { success:false, error:e.message }; }
}

function addExpense(d) {
  try {
    sh('Expenses').appendRow([uid('EXP'), fdate(new Date()), d.category, d.description, parseFloat(d.amount)||0, d.notes||'', d.recordedBy||'']);
    return { success:true };
  } catch(e) { return { success:false, error:e.message }; }
}

function updateExpense(d) {
  try {
    var sheet = sh('Expenses');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(d.id)) {
        sheet.getRange(i+1,1,1,7).setValues([[d.id, data[i][1], d.category, d.description, parseFloat(d.amount)||0, d.notes||'', d.recordedBy||data[i][6]]]);
        return { success:true };
      }
    }
    return { success:false, error:'Not found' };
  } catch(e) { return { success:false, error:e.message }; }
}

function deleteExpense(id) {
  try {
    var sheet = sh('Expenses');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(id)) { sheet.deleteRow(i+1); return { success:true }; }
    }
    return { success:false, error:'Not found' };
  } catch(e) { return { success:false, error:e.message }; }
}

// CREDITS
function getCredits() {
  try {
    var data = rows('Credits');
    var today = fdate(new Date());
    var out = [];
    for (var i = data.length-1; i >= 1; i--) {
      if (!data[i][0]) continue;
      var due = fdate(data[i][6]);
      var st = String(data[i][9]||'Unpaid');
      var total = parseFloat(data[i][7])||0;
      var paid = parseFloat(data[i][8])||0;
      if (st !== 'Paid' && due && due < today) st = 'Overdue';
      out.push({ id:String(data[i][0]), receiptNo:String(data[i][2]||''), customer:String(data[i][3]||''), phone:String(data[i][4]||''), date:fdate(data[i][5]), dueDate:due, totalAmount:total, paidAmount:paid, balance:total-paid, status:st, notes:String(data[i][10]||'') });
    }
    return { success:true, data:out };
  } catch(e) { return { success:false, error:e.message }; }
}

function recordCreditPayment(d) {
  try {
    var lock = LockService.getScriptLock();
    lock.tryLock(10000);
    var sheet = sh('Credits');
    var data = sheet.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (String(data[i][0]) === String(d.creditId)) {
        var total = parseFloat(data[i][7])||0;
        var newPaid = Math.min(total, (parseFloat(data[i][8])||0) + (parseFloat(d.amount)||0));
        var balance = total - newPaid;
        var st = balance <= 0 ? 'Paid' : newPaid > 0 ? 'Partial' : 'Unpaid';
        sheet.getRange(i+1,9).setValue(newPaid);
        sheet.getRange(i+1,10).setValue(st);
        try { sh('Credit Payments').appendRow([uid('PAY'), d.creditId, data[i][2], data[i][3], parseFloat(d.amount)||0, d.paymentMethod||'Cash', d.notes||'', new Date()]); } catch(e2) {}
        lock.releaseLock();
        return { success:true, balance:balance, status:st };
      }
    }
    lock.releaseLock();
    return { success:false, error:'Not found' };
  } catch(e) { return { success:false, error:e.message }; }
}

function getCreditReport() {
  try {
    var result = getCredits();
    if (!result.ok) return result;
    var outstanding = result.data.filter(function(c){ return c.status !== 'Paid'; });
    var total = outstanding.reduce(function(a,c){ return a+c.balance; }, 0);
    return { success:true, data:outstanding, totalOwed:total };
  } catch(e) { return { success:false, error:e.message }; }
}

// REPORTS
function getProfitLoss(start, end) {
  try {
    var salesData = rows('Sales Log');
    var itemsData = rows('Sale Items');
    var expData = rows('Expenses');
    var invData = rows('Products');
    var costMap = {};
    for (var i = 1; i < invData.length; i++) { if (invData[i][1]) costMap[String(invData[i][1])] = parseFloat(invData[i][8])||0; }
    var rev = 0, saleIds = {};
    for (var i = 1; i < salesData.length; i++) {
      if (!salesData[i][0]) continue;
      var d = fdate(salesData[i][1]);
      if (d >= start && d <= end) { rev += parseFloat(salesData[i][6])||0; saleIds[salesData[i][0]] = true; }
    }
    var cogs = 0;
    for (var i = 1; i < itemsData.length; i++) {
      if (saleIds[itemsData[i][1]]) cogs += (costMap[String(itemsData[i][3])]||0) * (parseInt(itemsData[i][4])||0);
    }
    var exps = 0;
    for (var i = 1; i < expData.length; i++) {
      if (!expData[i][0]) continue;
      var d = fdate(expData[i][1]);
      if (d >= start && d <= end) exps += parseFloat(expData[i][4])||0;
    }
    var gross = rev - cogs, net = gross - exps;
    return { success:true, data:{ revenue:rev, cogs:cogs, grossProfit:gross, expenses:exps, netProfit:net, grossMargin:rev>0?Math.round(gross/rev*100):0, netMargin:rev>0?Math.round(net/rev*100):0 } };
  } catch(e) { return { success:false, error:e.message }; }
}

function getLowStockReport() {
  try {
    var data = rows('Products');
    var out = [];
    for (var i = 1; i < data.length; i++) {
      if (!data[i][0]) continue;
      var stock = parseInt(data[i][6])||0, min = parseInt(data[i][7])||5;
      var st = stock===0?'Out of Stock':stock<=min?'Low Stock':'In Stock';
      if (st !== 'In Stock') out.push({ name:String(data[i][1]), category:String(data[i][2]), stock:stock, minStock:min, status:st, sellingPrice:parseFloat(data[i][9])||0 });
    }
    return { success:true, data:out };
  } catch(e) { return { success:false, error:e.message }; }
}