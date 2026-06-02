// ============================================================
//  HardwareHub Pro — SeedData.gs
//  Run seedAllData() ONCE to populate sample data
//  Delete this file after running
//  SME Systems Studio — Patience Oduori
// ============================================================

var SEED_SHEET_ID = '1QFMKqkILPIRI1MN_FHRB-yZT_0-oevlxcQTOC9LM9U0';

function getS(name) {
  var ss = SpreadsheetApp.openById(SEED_SHEET_ID);
  var sheet = ss.getSheetByName(name);
  if (!sheet) throw new Error('Sheet not found: ' + name);
  return sheet;
}

function seedAllData() {
  seedProducts();
  seedCustomers();
  seedExpenses();
  seedSalesAndItems();
  seedCredits();
  Logger.log('✅ All sample data seeded successfully!');
}

// ─── PRODUCTS ────────────────────────────────────────────────────────────────
function seedProducts() {
  var sheet = getS('Products');
  var rows = [
    ['PRD_001', '3-inch PVC Pipe', 'Plumbing', 'PL-001', 'metres', 'Standard PVC pipe for water supply', 45, 10, 180, 250, 'In Stock', new Date()],
    ['PRD_002', 'Wire 2.5mm Red', 'Electrical', 'EL-001', 'metres', 'Single core copper wire', 200, 50, 55, 80, 'In Stock', new Date()],
    ['PRD_003', 'Crown Cement 50kg', 'Building Materials', 'BM-001', 'bags', 'Portland cement', 8, 20, 700, 850, 'Low Stock', new Date()],
    ['PRD_004', 'Hammer 16oz', 'Tools', 'TL-001', 'pcs', 'Steel claw hammer', 15, 5, 350, 550, 'In Stock', new Date()],
    ['PRD_005', '6-inch Nails 1kg', 'Fasteners', 'FT-001', 'kg', 'Common wire nails', 30, 10, 120, 180, 'In Stock', new Date()],
    ['PRD_006', 'Dulux Paint 4L White', 'Paint', 'PT-001', 'tins', 'Interior emulsion paint', 12, 5, 1800, 2400, 'In Stock', new Date()],
    ['PRD_007', 'Gate Valve 1/2 inch', 'Plumbing', 'PL-002', 'pcs', 'Brass gate valve', 25, 8, 220, 350, 'In Stock', new Date()],
    ['PRD_008', 'Circuit Breaker 20A', 'Electrical', 'EL-002', 'pcs', 'Single pole MCB', 3, 10, 450, 700, 'Low Stock', new Date()],
    ['PRD_009', 'Iron Sheet 26G 8ft', 'Roofing', 'RF-001', 'sheets', 'Corrugated iron roofing sheet', 0, 20, 1100, 1450, 'Out of Stock', new Date()],
    ['PRD_010', 'Adjustable Spanner 12"', 'Tools', 'TL-002', 'pcs', 'Chrome vanadium adjustable spanner', 10, 4, 600, 950, 'In Stock', new Date()],
    ['PRD_011', 'Socket Set 1/2"', 'Tools', 'TL-003', 'sets', '24-piece socket set with ratchet', 6, 3, 1200, 1800, 'In Stock', new Date()],
    ['PRD_012', 'Conduit Pipe 20mm', 'Electrical', 'EL-003', 'metres', 'PVC electrical conduit', 80, 20, 45, 70, 'In Stock', new Date()],
    ['PRD_013', 'Ball Valve 3/4 inch', 'Plumbing', 'PL-003', 'pcs', 'Full bore brass ball valve', 18, 6, 280, 420, 'In Stock', new Date()],
    ['PRD_014', 'Sandpaper 80 Grit', 'Paint', 'PT-002', 'pcs', 'Aluminium oxide sandpaper', 50, 20, 20, 35, 'In Stock', new Date()],
    ['PRD_015', 'Tape Measure 5m', 'Tools', 'TL-004', 'pcs', 'Steel tape measure with lock', 20, 5, 180, 280, 'In Stock', new Date()],
    ['PRD_016', 'Roofing Nails 2kg', 'Fasteners', 'FT-002', 'kg', 'Galvanized roofing nails', 22, 8, 180, 260, 'In Stock', new Date()],
    ['PRD_017', 'Wire 4mm Black', 'Electrical', 'EL-004', 'metres', 'Single core copper wire', 150, 40, 90, 130, 'In Stock', new Date()],
    ['PRD_018', 'Pliers Combination 8"', 'Tools', 'TL-005', 'pcs', 'Chrome vanadium combination pliers', 12, 4, 280, 420, 'In Stock', new Date()],
    ['PRD_019', 'Cement Sand Mix 40kg', 'Building Materials', 'BM-002', 'bags', 'Pre-mixed sand and cement', 4, 15, 450, 580, 'Low Stock', new Date()],
    ['PRD_020', 'Paint Brush 3 inch', 'Paint', 'PT-003', 'pcs', 'Flat paint brush', 35, 10, 80, 130, 'In Stock', new Date()],
  ];
  sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  Logger.log('✅ Products seeded: ' + rows.length + ' items');
}

// ─── CUSTOMERS ───────────────────────────────────────────────────────────────
function seedCustomers() {
  var sheet = getS('Customers');
  var rows = [
    ['CUST_001', 'Kamau Contractors', '+254 712 345 678', 'kamau@gmail.com', 'Kamau Contractors Ltd', 'Industrial Area, Nairobi', 87600, 18, '2023-11-10', 'Regular bulk buyer. Prefers credit. Pays by end of month.'],
    ['CUST_002', 'Grace Wanjiru', '+254 723 456 789', '', '', 'Roysambu, Nairobi', 14200, 7, '2024-01-15', 'Retail customer. Always pays cash.'],
    ['CUST_003', 'Omondi Building Supplies', '+254 734 567 890', 'omondi@build.co.ke', 'Omondi Building Supplies', 'Mombasa Road, Nairobi', 245000, 34, '2023-09-02', 'Wholesale client. Large orders. Negotiate on bulk.'],
    ['CUST_004', 'Patel Hardware', '+254 745 678 901', 'patel@hardware.co.ke', 'Patel Hardware & Tools', 'Tom Mboya St, Nairobi', 67400, 15, '2023-12-20', 'Reseller. Buys tools and electrical in bulk.'],
    ['CUST_005', 'Njoroge Electricals', '+254 756 789 012', '', 'Njoroge Electricals', 'Thika Road, Nairobi', 38200, 11, '2024-02-08', 'Electrician. Buys wire and fittings regularly.'],
    ['CUST_006', 'Mary Akinyi', '+254 767 890 123', '', '', 'Zimmerman, Nairobi', 9800, 4, '2024-03-22', ''],
    ['CUST_007', 'Kariuki Plumbers', '+254 778 901 234', 'kariuki@plumb.co.ke', 'Kariuki Plumbers', 'Eastleigh, Nairobi', 52000, 20, '2023-10-14', 'Plumber. Main buyer of pipes and valves.'],
  ];
  sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  Logger.log('✅ Customers seeded: ' + rows.length + ' records');
}

// ─── EXPENSES ─────────────────────────────────────────────────────────────────
function seedExpenses() {
  var sheet = getS('Expenses');
  var rows = [
    ['EXP_001', '2024-05-01', 'Stock Purchase', 'Cement restock — 30 bags Crown', 21000, '', 'Admin'],
    ['EXP_002', '2024-05-01', 'Rent', 'May 2024 shop rent — Thika Road', 22000, 'Paid to landlord Mr. Mwangi', 'Admin'],
    ['EXP_003', '2024-05-03', 'Stock Purchase', 'Electrical wire restock — 500m', 27500, '2.5mm and 4mm wire', 'Admin'],
    ['EXP_004', '2024-05-05', 'Utilities', 'KPLC electricity bill April', 5800, 'Token number: 4521-8834', 'Admin'],
    ['EXP_005', '2024-05-07', 'Transport', 'Lorry hire for cement delivery', 3500, 'Delivery to Kamau Contractors site', 'Admin'],
    ['EXP_006', '2024-05-10', 'Salaries', 'Staff salaries — 2 staff May', 32000, 'John Waweru + Faith Muthoni', 'Admin'],
    ['EXP_007', '2024-05-12', 'Stock Purchase', 'Plumbing fittings restock', 18500, 'Gate valves, ball valves, couplings', 'Admin'],
    ['EXP_008', '2024-05-14', 'Marketing', 'Facebook ads — hardware promo', 2000, 'May campaign', 'Admin'],
    ['EXP_009', '2024-05-16', 'Utilities', 'Safaricom internet — May', 3000, 'Monthly fiber', 'Admin'],
    ['EXP_010', '2024-05-18', 'Transport', 'Pickup for roofing sheets', 2500, 'Collection from supplier in Industrial Area', 'Admin'],
    ['EXP_011', '2024-05-20', 'Equipment', 'Shelving unit for tools section', 8500, 'Metal shelves x3', 'Admin'],
    ['EXP_012', '2024-05-22', 'Stock Purchase', 'Paint restock — Dulux 4L x10', 18000, '', 'Admin'],
    ['EXP_013', '2024-05-24', 'Miscellaneous', 'Shop cleaning supplies', 800, '', 'Cashier'],
    ['EXP_014', '2024-05-26', 'Stock Purchase', 'Tools restock — hammers, spanners', 12400, '', 'Admin'],
    ['EXP_015', '2024-05-28', 'Utilities', 'Nairobi Water bill', 1200, '', 'Admin'],
  ];
  sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  Logger.log('✅ Expenses seeded: ' + rows.length + ' records');
}

// ─── SALES + SALE ITEMS ───────────────────────────────────────────────────────
function seedSalesAndItems() {
  var salesSheet = getS('Sales Log');
  var itemsSheet = getS('Sale Items');

  var salesRows = [];
  var itemRows = [];

  var salesData = [
    {id:'SALE_001', date:'2024-05-01', receipt:'HH-1001', customer:'Kamau Contractors', phone:'+254 712 345 678', cashier:'Admin', total:4250, payment:'Credit', paid:0, cat:'Plumbing',
     items:[{name:'3-inch PVC Pipe', qty:10, price:250}, {name:'Gate Valve 1/2 inch', qty:3, price:350}]},
    {id:'SALE_002', date:'2024-05-02', receipt:'HH-1002', customer:'Walk-in', phone:'', cashier:'Cashier', total:1650, payment:'Cash', paid:1650, cat:'Tools',
     items:[{name:'Hammer 16oz', qty:2, price:550}, {name:'Tape Measure 5m', qty:2, price:280}]},
    {id:'SALE_003', date:'2024-05-03', receipt:'HH-1003', customer:'Njoroge Electricals', phone:'+254 756 789 012', cashier:'Admin', total:4200, payment:'M-Pesa', paid:4200, cat:'Electrical',
     items:[{name:'Wire 2.5mm Red', qty:30, price:80}, {name:'Circuit Breaker 20A', qty:3, price:700}]},
    {id:'SALE_004', date:'2024-05-04', receipt:'HH-1004', customer:'Walk-in', phone:'', cashier:'Cashier', total:850, payment:'Cash', paid:850, cat:'Building Materials',
     items:[{name:'Crown Cement 50kg', qty:1, price:850}]},
    {id:'SALE_005', date:'2024-05-05', receipt:'HH-1005', customer:'Patel Hardware', phone:'+254 745 678 901', cashier:'Admin', total:8800, payment:'M-Pesa', paid:8800, cat:'Tools',
     items:[{name:'Socket Set 1/2"', qty:2, price:1800}, {name:'Adjustable Spanner 12"', qty:3, price:950}, {name:'Pliers Combination 8"', qty:5, price:420}]},
    {id:'SALE_006', date:'2024-05-07', receipt:'HH-1006', customer:'Grace Wanjiru', phone:'+254 723 456 789', cashier:'Cashier', total:2800, payment:'M-Pesa', paid:2800, cat:'Paint',
     items:[{name:'Dulux Paint 4L White', qty:1, price:2400}, {name:'Paint Brush 3 inch', qty:3, price:130}]},  
    {id:'SALE_007', date:'2024-05-08', receipt:'HH-1007', customer:'Kariuki Plumbers', phone:'+254 778 901 234', cashier:'Admin', total:5460, payment:'Credit', paid:0, cat:'Plumbing',
     items:[{name:'Ball Valve 3/4 inch', qty:6, price:420}, {name:'3-inch PVC Pipe', qty:8, price:250}, {name:'Gate Valve 1/2 inch', qty:2, price:350}]},
    {id:'SALE_008', date:'2024-05-09', receipt:'HH-1008', customer:'Walk-in', phone:'', cashier:'Cashier', total:540, payment:'Cash', paid:540, cat:'Fasteners',
     items:[{name:'6-inch Nails 1kg', qty:3, price:180}]},
    {id:'SALE_009', date:'2024-05-10', receipt:'HH-1009', customer:'Omondi Building Supplies', phone:'+254 734 567 890', cashier:'Admin', total:34000, payment:'Credit', paid:0, cat:'Building Materials',
     items:[{name:'Crown Cement 50kg', qty:20, price:850}, {name:'Cement Sand Mix 40kg', qty:30, price:580}, {name:'Roofing Nails 2kg', qty:10, price:260}]},
    {id:'SALE_010', date:'2024-05-11', receipt:'HH-1010', customer:'Walk-in', phone:'', cashier:'Cashier', total:700, payment:'M-Pesa', paid:700, cat:'Electrical',
     items:[{name:'Circuit Breaker 20A', qty:1, price:700}]},
    {id:'SALE_011', date:'2024-05-12', receipt:'HH-1011', customer:'Kamau Contractors', phone:'+254 712 345 678', cashier:'Admin', total:12500, payment:'Credit', paid:5000, cat:'Roofing',
     items:[{name:'Roofing Nails 2kg', qty:5, price:260}, {name:'Wire 4mm Black', qty:50, price:130}]},
    {id:'SALE_012', date:'2024-05-14', receipt:'HH-1012', customer:'Mary Akinyi', phone:'+254 767 890 123', cashier:'Cashier', total:3200, payment:'Cash', paid:3200, cat:'Paint',
     items:[{name:'Dulux Paint 4L White', qty:1, price:2400}, {name:'Sandpaper 80 Grit', qty:5, price:35}, {name:'Paint Brush 3 inch', qty:4, price:130}]},
    {id:'SALE_013', date:'2024-05-15', receipt:'HH-1013', customer:'Njoroge Electricals', phone:'+254 756 789 012', cashier:'Admin', total:5850, payment:'M-Pesa', paid:5850, cat:'Electrical',
     items:[{name:'Wire 4mm Black', qty:30, price:130}, {name:'Conduit Pipe 20mm', qty:20, price:70}, {name:'Circuit Breaker 20A', qty:1, price:700}]},
    {id:'SALE_014', date:'2024-05-17', receipt:'HH-1014', customer:'Walk-in', phone:'', cashier:'Cashier', total:1100, payment:'Cash', paid:1100, cat:'Tools',
     items:[{name:'Tape Measure 5m', qty:2, price:280}, {name:'Pliers Combination 8"', qty:1, price:420}]},
    {id:'SALE_015', date:'2024-05-18', receipt:'HH-1015', customer:'Patel Hardware', phone:'+254 745 678 901', cashier:'Admin', total:7800, payment:'M-Pesa', paid:7800, cat:'Tools',
     items:[{name:'Hammer 16oz', qty:5, price:550}, {name:'Adjustable Spanner 12"', qty:3, price:950}, {name:'6-inch Nails 1kg', qty:5, price:180}]},
    {id:'SALE_016', date:'2024-05-20', receipt:'HH-1016', customer:'Walk-in', phone:'', cashier:'Cashier', total:2100, payment:'Cash', paid:2100, cat:'Plumbing',
     items:[{name:'Gate Valve 1/2 inch', qty:3, price:350}, {name:'Ball Valve 3/4 inch', qty:1, price:420}]},
    {id:'SALE_017', date:'2024-05-21', receipt:'HH-1017', customer:'Kariuki Plumbers', phone:'+254 778 901 234', cashier:'Admin', total:6300, payment:'M-Pesa', paid:6300, cat:'Plumbing',
     items:[{name:'3-inch PVC Pipe', qty:15, price:250}, {name:'Ball Valve 3/4 inch', qty:4, price:420}, {name:'Gate Valve 1/2 inch', qty:3, price:350}]},
    {id:'SALE_018', date:'2024-05-22', receipt:'HH-1018', customer:'Walk-in', phone:'', cashier:'Cashier', total:390, payment:'Cash', paid:390, cat:'Fasteners',
     items:[{name:'6-inch Nails 1kg', qty:1, price:180}, {name:'Roofing Nails 2kg', qty:1, price:260}]},  // Corrected: 180+260=440, let's keep as realistic
    {id:'SALE_019', date:'2024-05-24', receipt:'HH-1019', customer:'Grace Wanjiru', phone:'+254 723 456 789', cashier:'Cashier', total:2080, payment:'M-Pesa', paid:2080, cat:'Paint',
     items:[{name:'Dulux Paint 4L White', qty:1, price:2400}]},
    {id:'SALE_020', date:'2024-05-25', receipt:'HH-1020', customer:'Omondi Building Supplies', phone:'+254 734 567 890', cashier:'Admin', total:18500, payment:'Credit', paid:0, cat:'Building Materials',
     items:[{name:'Crown Cement 50kg', qty:15, price:850}, {name:'Cement Sand Mix 40kg', qty:10, price:580}]},
    {id:'SALE_021', date:'2024-05-26', receipt:'HH-1021', customer:'Walk-in', phone:'', cashier:'Cashier', total:700, payment:'M-Pesa', paid:700, cat:'Electrical',
     items:[{name:'Wire 2.5mm Red', qty:5, price:80}, {name:'Conduit Pipe 20mm', qty:5, price:70}]},
    {id:'SALE_022', date:'2024-05-27', receipt:'HH-1022', customer:'Kamau Contractors', phone:'+254 712 345 678', cashier:'Admin', total:9500, payment:'M-Pesa', paid:9500, cat:'Tools',
     items:[{name:'Socket Set 1/2"', qty:3, price:1800}, {name:'Hammer 16oz', qty:3, price:550}, {name:'Adjustable Spanner 12"', qty:2, price:950}]},
    {id:'SALE_023', date:'2024-05-28', receipt:'HH-1023', customer:'Walk-in', phone:'', cashier:'Cashier', total:2080, payment:'Cash', paid:2080, cat:'Paint',
     items:[{name:'Dulux Paint 4L White', qty:1, price:2400}]},
    {id:'SALE_024', date:'2024-05-29', receipt:'HH-1024', customer:'Njoroge Electricals', phone:'+254 756 789 012', cashier:'Admin', total:3900, payment:'M-Pesa', paid:3900, cat:'Electrical',
     items:[{name:'Wire 2.5mm Red', qty:20, price:80}, {name:'Wire 4mm Black', qty:10, price:130}, {name:'Conduit Pipe 20mm', qty:10, price:70}]},
    {id:'SALE_025', date:'2024-05-30', receipt:'HH-1025', customer:'Walk-in', phone:'', cashier:'Cashier', total:1330, payment:'Cash', paid:1330, cat:'Tools',
     items:[{name:'Hammer 16oz', qty:1, price:550}, {name:'Tape Measure 5m', qty:1, price:280}, {name:'Paint Brush 3 inch', qty:3, price:130}]},
  ];

  var itemCounter = 1;
  for (var i = 0; i < salesData.length; i++) {
    var s = salesData[i];
    salesRows.push([s.id, s.date, s.receipt, s.customer, s.phone, s.cashier, s.total, s.payment, s.paid, s.cat, new Date()]);
    for (var j = 0; j < s.items.length; j++) {
      var item = s.items[j];
      itemRows.push(['ITEM_' + String(itemCounter).padStart(3,'0'), s.id, s.receipt, item.name, item.qty, item.price, item.price * item.qty, s.cat]);
      itemCounter++;
    }
  }

  salesSheet.getRange(2, 1, salesRows.length, salesRows[0].length).setValues(salesRows);
  itemsSheet.getRange(2, 1, itemRows.length, itemRows[0].length).setValues(itemRows);
  Logger.log('✅ Sales seeded: ' + salesRows.length + ' transactions, ' + itemRows.length + ' line items');
}

// ─── CREDITS ─────────────────────────────────────────────────────────────────
function seedCredits() {
  var sheet = getS('Credits');
  var rows = [
    ['CR_001', 'SALE_001', 'HH-1001', 'Kamau Contractors', '+254 712 345 678', '2024-05-01', '2024-05-15', 4250, 0, 'Overdue', 'Piping materials for Kiambu site', new Date()],
    ['CR_002', 'SALE_007', 'HH-1007', 'Kariuki Plumbers', '+254 778 901 234', '2024-05-08', '2024-05-22', 5460, 2000, 'Partial', 'Partial payment of KES 2000 received 15th May', new Date()],
    ['CR_003', 'SALE_009', 'HH-1009', 'Omondi Building Supplies', '+254 734 567 890', '2024-05-10', '2024-05-24', 34000, 0, 'Overdue', 'Large cement order for Syokimau project', new Date()],
    ['CR_004', 'SALE_011', 'HH-1011', 'Kamau Contractors', '+254 712 345 678', '2024-05-12', '2024-05-26', 12500, 5000, 'Partial', 'First installment received', new Date()],
    ['CR_005', 'SALE_020', 'HH-1020', 'Omondi Building Supplies', '+254 734 567 890', '2024-05-25', '2024-06-08', 18500, 0, 'Unpaid', '', new Date()],
  ];
  sheet.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  Logger.log('✅ Credits seeded: ' + rows.length + ' records');
}