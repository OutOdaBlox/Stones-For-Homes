function buildStonesForHomesSheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  ss.rename('Stones for Homes — Pilot Plan');

  function upsertSheet(name, values) {
    var sheet = ss.getSheetByName(name);
    if (!sheet) sheet = ss.insertSheet(name);
    sheet.clearContents();
    if (values && values.length) {
      sheet.getRange(1, 1, values.length, values[0].length).setValues(values);
      sheet.setFrozenRows(1);
      sheet.autoResizeColumns(1, values[0].length);
    }
    return sheet;
  }

  function fmtCurrency(sheet, cols) {
    cols.forEach(function(c){
      if (sheet.getLastRow() >= 2) sheet.getRange(2, c, sheet.getLastRow()-1, 1).setNumberFormat('"$"#,##0.00');
    });
  }
  function fmtPercent(sheet, cols) {
    cols.forEach(function(c){
      if (sheet.getLastRow() >= 2) sheet.getRange(2, c, sheet.getLastRow()-1, 1).setNumberFormat('0.00%');
    });
  }

  // SKUs
  var skus = [
    ['SKU','Name','Type','Channel(s)','Price_NZD','Margin_Target','Notes'],
    ['SFH-DEC-S','Small Tabletop Decor Set (0.5 kg)','Decor Set','Market, Etsy',18.00,'65%','0.5 kg curated polished stones in kraft zip pouch + care card. Anchor bundle: 2 for $34 at market.'],
    ['SFH-DEC-M','Medium Tabletop Decor Set (1.0 kg)','Decor Set','Market, Etsy',29.00,'65%','1.0 kg curated polished stones in kraft zip pouch + care card. Core SKU with higher AOV.'],
    ['SFH-STK-60R-12','60 mm Round Sticker Sheet (12-up)','Merch','Market, Etsy',20.00,'65%','Brand booster; 12 stickers per sheet; include 1 free sticker with decor sets to drive attach.'],
    ['SFH-DEC-SMP','Starter Sampler (0.25 kg)','Decor Set','Market, Etsy',13.50,'65%','Entry price point to drive trials and upsells to Medium.']
  ];
  var shSkus = upsertSheet('SKUs', skus);
  fmtCurrency(shSkus, [5]);

  // Materials Catalog
  var materials = [
    ['Material','Unit','Cost_per_unit_NZD','Supplier','Supplier_Link','MOQ','Lead_time','Notes'],
    ['Polished river pebbles (natural mixed)','kg',1.25,'Bunnings','https://www.bunnings.co.nz/search/products?q=decorative%20pebbles%2020kg','20 kg bag','Same day–2 days','Approx $25 per 20 kg bag incl. GST; ~1.25/kg'],
    ['Polished decorative pebbles (black/assorted)','kg',1.75,'Mitre 10','https://www.mitre10.co.nz/search?query=decorative%20pebbles%2020kg','20 kg bag','1–3 days','Premium finish option; ~1.75/kg'],
    ['Kraft stand-up pouch SMALL 160x230 (zip)','each',0.40,'EcoPack','https://www.ecopack.co.nz/collections/stand-up-pouches','50','3–5 days','Compostable kraft pouch for Small set'],
    ['Kraft stand-up pouch SMALL 160x230 (zip)','each',0.39,'Pack Centre','https://packcentre.co.nz/collections/stand-up-pouches','100','2–4 days','Alternative supplier; similar spec'],
    ['Kraft stand-up pouch MEDIUM 180x260 (zip)','each',0.50,'EcoPack','https://www.ecopack.co.nz/collections/stand-up-pouches','50','3–5 days','For Medium set'],
    ['Kraft stand-up pouch MEDIUM 180x260 (zip)','each',0.47,'Pack Centre','https://packcentre.co.nz/collections/stand-up-pouches','100','2–4 days','Alternative supplier'],
    ['Mini kraft pouch 110x180 (zip)','each',0.30,'EcoPack','https://www.ecopack.co.nz/collections/stand-up-pouches','50','3–5 days','For Starter sampler'],
    ['Avery 60mm Round Labels (L7105) – DIY sticker sheets','sheet',2.90,'Warehouse Stationery','https://www.warehousestationery.co.nz/search?q=Avery%2060mm%20round','10','0–2 days','12 stickers per A4 sheet'],
    ['Avery 60mm Round Labels (L7105) – DIY sticker sheets','sheet',2.95,'OfficeMax','https://www.officemax.co.nz/Search?q=Avery%20L7105','10','0–2 days','Alternative supplier'],
    ['Clear resealable cello bag 130x180mm','each',0.10,'Warehouse Stationery','https://www.warehousestationery.co.nz/search?q=cello%20bag%20130x180','50','0–2 days','Packaging for sticker sheets'],
    ['Clear resealable cello bag 130x180mm','each',0.08,'AliExpress','https://www.aliexpress.com/wholesale?SearchText=resealable%20cello%20bag%20130x180','100','10–20 days','Lower cost; longer lead time'],
    ['Brand label rectangular (Avery L7123) – DIY','each',0.07,'OfficeMax','https://www.officemax.co.nz/Search?q=Avery%20L7123','10 sheets','0–2 days','Print at home; ~27 labels per sheet'],
    ['Custom product labels (rectangular)','each',0.12,'Vistaprint','https://www.vistaprint.co.nz/labels-stickers/rectangle','100','5–7 days','Alternative to DIY for cleaner finish'],
    ['Care card A6 300gsm','each',0.18,'Vistaprint','https://www.vistaprint.co.nz/postcards','100','5–7 days','Include usage/care info'],
    ['Care card A6 (DIY 200gsm cut)','each',0.05,'Warehouse Stationery','https://www.warehousestationery.co.nz/search?q=200gsm%20card','100','0–2 days','DIY printing option; lower unit cost'],
    ['Backer card A5 200gsm','each',0.07,'Warehouse Stationery','https://www.warehousestationery.co.nz/search?q=A5%20200gsm%20card','50','0–2 days','Backer for sticker sheet'],
    ['A5 postcard 300gsm (alternative backer)','each',0.12,'Vistaprint','https://www.vistaprint.co.nz/postcards','100','5–7 days','Premium backer card option'],
    ['Care card A7 300gsm','each',0.12,'Warehouse Stationery','https://www.warehousestationery.co.nz/search?q=A7%20300gsm%20card','50','0–2 days','DIY cut from A6/A4; used for Sampler'],
    ['Brand label small (for merch) – DIY','each',0.05,'OfficeMax','https://www.officemax.co.nz/Search?q=Avery%20small%20rectangle%20labels','10 sheets','0–2 days','Small label for sticker pack branding'],
    ['Brand label small (for merch) – custom','each',0.08,'Vistaprint','https://www.vistaprint.co.nz/labels-stickers/square','100','5–7 days','Custom printed small labels alternative']
  ];
  var shMat = upsertSheet('Materials Catalog', materials);
  fmtCurrency(shMat, [3]);

  // BOM
  var bom = [
    ['SKU','Material','Qty_per_unit','Unit','Waste_factor%','Extended_cost_NZD'],
    ['SFH-DEC-S','Polished river pebbles (natural mixed)',0.50,'kg',2,0.64],
    ['SFH-DEC-S','Kraft stand-up pouch SMALL 160x230 (zip)',1,'each',1,0.40],
    ['SFH-DEC-S','Brand label rectangular (Avery L7123) – DIY',1,'each',2,0.07],
    ['SFH-DEC-S','Care card A6 300gsm',1,'each',0,0.18],
    ['SFH-DEC-M','Polished river pebbles (natural mixed)',1.00,'kg',2,1.28],
    ['SFH-DEC-M','Kraft stand-up pouch MEDIUM 180x260 (zip)',1,'each',1,0.51],
    ['SFH-DEC-M','Brand label rectangular (Avery L7123) – DIY',1,'each',2,0.07],
    ['SFH-DEC-M','Care card A6 300gsm',1,'each',0,0.18],
    ['SFH-DEC-SMP','Polished river pebbles (natural mixed)',0.25,'kg',2,0.32],
    ['SFH-DEC-SMP','Mini kraft pouch 110x180 (zip)',1,'each',1,0.30],
    ['SFH-DEC-SMP','Brand label rectangular (Avery L7123) – DIY',1,'each',2,0.07],
    ['SFH-DEC-SMP','Care card A7 300gsm',1,'each',0,0.12],
    ['SFH-STK-60R-12','Avery 60mm Round Labels (L7105) – DIY sticker sheets',1,'sheet',2,2.96],
    ['SFH-STK-60R-12','Clear resealable cello bag 130x180mm',1,'each',1,0.10],
    ['SFH-STK-60R-12','Brand label small (for merch)',1,'each',2,0.05],
    ['SFH-STK-60R-12','Backer card A5 200gsm',1,'each',0,0.07]
  ];
  var shBOM = upsertSheet('BOM', bom);
  fmtCurrency(shBOM, [6]);

  // Unit Economics
  var unitEcon = [
    ['SKU','Materials_cost_NZD','Packaging_cost_NZD','Labor_cost_NZD','Fees_per_unit_NZD','COGS_NZD','Price_NZD','Gross_margin_percent'],
    ['SFH-DEC-S',0.64,0.65,3.00,1.80,6.09,18.00,'66.17%'],
    ['SFH-DEC-M',1.28,0.76,4.50,2.90,9.44,29.00,'67.45%'],
    ['SFH-DEC-SMP',0.32,0.49,2.40,1.35,4.56,13.50,'66.22%'],
    ['SFH-STK-60R-12',2.96,0.22,1.50,2.00,6.68,20.00,'66.60%']
  ];
  var shUE = upsertSheet('Unit Economics', unitEcon);
  fmtCurrency(shUE, [2,3,4,5,6,7]);
  // (Leave margin as text to match CSV)

  // Pilot Budget (MIN)
  var budgetMin = [
    ['SKU','Target_units','Materials_buy_NZD','Packaging_buy_NZD','Total_initial_spend_NZD','Expected_revenue_NZD','Breakeven_units','Cash_buffer_NZD'],
    ['SFH-DEC-S',20,12.80,13.00,25.80,360.00,3,2.58],
    ['SFH-DEC-M',10,12.80,7.60,20.40,290.00,2,2.04],
    ['SFH-DEC-SMP',20,6.40,9.80,16.20,270.00,2,1.62],
    ['SFH-STK-60R-12',10,29.60,2.20,31.80,200.00,3,3.18],
    ['TOTAL',60,61.60,32.60,94.20,1120.00,'',9.42]
  ];
  var shBM = upsertSheet('Pilot Budget (MIN)', budgetMin);
  fmtCurrency(shBM, [3,4,5,6,8]);

  // Pilot Budget (IDEAL)
  var budgetIdeal = [
    ['SKU','Target_units','Materials_buy_NZD','Packaging_buy_NZD','Total_initial_spend_NZD','Expected_revenue_NZD','Breakeven_units','Cash_buffer_NZD'],
    ['SFH-DEC-S',40,25.60,26.00,51.60,720.00,5,5.16],
    ['SFH-DEC-M',20,25.60,15.20,40.80,580.00,3,4.08],
    ['SFH-DEC-SMP',40,12.80,19.60,32.40,540.00,4,3.24],
    ['SFH-STK-60R-12',20,59.20,4.40,63.60,400.00,5,6.36],
    ['TOTAL',120,123.20,65.20,188.40,2240.00,'',18.84]
  ];
  var shBI = upsertSheet('Pilot Budget (IDEAL)', budgetIdeal);
  fmtCurrency(shBI, [3,4,5,6,8]);

  // Procurement Checklist
  var procurement = [
    ['Items','Qty','Supplier links','Est. cost NZD','Lead time','Order priority'],
    ['Polished river pebbles 20kg bag',2,'https://www.bunnings.co.nz/search/products?q=decorative%20pebbles%2020kg',50.00,'Same day–2 days','High'],
    ['Kraft stand-up pouches SMALL 160x230 (pack of 50)',1,'https://www.ecopack.co.nz/collections/stand-up-pouches',24.00,'3–5 days','High'],
    ['Kraft stand-up pouches MEDIUM 180x260 (pack of 50)',1,'https://www.ecopack.co.nz/collections/stand-up-pouches',30.00,'3–5 days','High'],
    ['Mini kraft pouches 110x180 (pack of 50)',1,'https://www.ecopack.co.nz/collections/stand-up-pouches',15.00,'3–5 days','Medium'],
    ['Clear resealable cello bags 130x180 (pack of 50)',1,'https://www.warehousestationery.co.nz/search?q=cello%20bag%20130x180',6.00,'0–2 days','Low'],
    ['Avery 60mm Round Labels L7105 (10 sheets)',1,'https://www.warehousestationery.co.nz/search?q=Avery%2060mm%20round',29.00,'0–2 days','High'],
    ['Avery Rectangular Labels L7123 (10 sheets)',1,'https://www.officemax.co.nz/Search?q=Avery%20L7123',24.00,'0–2 days','High'],
    ['Care cards A6 300gsm (Vistaprint) – 100',1,'https://www.vistaprint.co.nz/postcards',18.00,'5–7 days','Medium'],
    ['Backer cards A5 200gsm (pack of 50)',1,'https://www.warehousestationery.co.nz/search?q=A5%20200gsm%20card',10.00,'0–2 days','Low'],
    ['Market stall fee (days)',2,'N/A',80.00,'As booked','High']
  ];
  var shProc = upsertSheet('Procurement Checklist', procurement);
  fmtCurrency(shProc, [4]);

  // Timeline (4 weeks)
  var timeline = [
    ['Week','Actions'],
    ['Week 1','Lock SKU names and pricing; finalize label and care card designs; place orders for pouches, labels, cards, and sticker sheets; buy stones (2x20kg) from Bunnings; set Etsy shop settings and policies.'],
    ['Week 2','Receive packaging/print items; test-pack 2–3 units per SKU; shoot product photos; create Etsy listings (SEO, tags); prepare market stall kit (float, table, signage).'],
    ['Week 3','Produce MIN run (20 S, 10 M, 20 Sampler, 10 Sticker sheets); quality check; pack; schedule first market stall; soft-launch Etsy with 5 units live per SKU.'],
    ['Week 4','First market stall (Sat/Sun); run launch promo (bundle S+S=$34; M+$5 off with sampler); collect feedback; analyze sales; decide reinvestment and reorders for IDEAL run.']
  ];
  upsertSheet('Timeline (4 weeks)', timeline);

  // Summary (single-cell text)
  var summaryText = '# Stones for Homes — Pilot Summary (2025-09-01)\n\n' +
    'Priority: Medium → Small → Sampler → Sticker sheet.\n' +
    'MIN: 60 units, IDEAL: 120 units.\n' +
    'Prices (NZD) & GM: Small $18 (~66.17%), Medium $29 (~67.45%), Sampler $13.50 (~66.22%), Sticker $20 (~66.60%).\n' +
    'Cash: MIN ≈ $286 procurement (+10% buffer ≈ $315); IDEAL ≈ $420 (+10% buffer ≈ $462).\n' +
    'Adjust knobs: P ≥ VC / (1 − f − g); f=fees (default 10%), g=target GM (65%).';
  var shSummary = upsertSheet('Summary', [['Summary'], [summaryText]]);
  shSummary.setRowHeights(1, 2, 48);
  shSummary.getRange('A2').setWrap(true);
}

// Run this once after creating a blank Google Sheet (Extensions → Apps Script → paste → Run)
function build() {
  buildStonesForHomesSheet();
}