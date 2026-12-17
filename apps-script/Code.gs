const SPREADSHEET_ID = "12njZ1X54yNCLhOnVoRfVf13RhL3B2n9VO-9Z6SzPKPY";
const SHEET_NAME = "RSVP Responses";
const CATALOGUE_SHEET = "Gift Catalogue";
const RECORDS_SHEET = "Gift Records";
const CONTRIBUTIONS_SHEET = "Gift Contributions";
const SETTINGS_SHEET = "Gift Settings";
const SUMMARY_SHEET = "Gift Summary";
const HEADERS = ["Timestamp","Guest Name","Email","Phone","Attendance","Events","Note","Guest Invitation Link"];
const GIFT_HEADERS = ["Gift ID","Gift Name","Category","Description","Product URL","Image URL","Price","Currency","Published","Created At","Updated At"];
const RECORD_HEADERS = ["Timestamp","Gift ID","Gift Name","Guest Name","Email","Phone","Message","Status"];
const CONTRIBUTION_HEADERS = ["Timestamp","Gift ID","Gift Name","Guest Name","Email","Phone","Amount","Transaction Reference","Message","Status","Verified At"];
const SETTINGS_HEADERS = ["Setting","Value"];
const CATEGORIES = ["Family Goals","Home Setup","Projects","Honeymoon","Cash Gift"];

function doGet(e) {
  const action = e && e.parameter ? e.parameter.action : "";
  if (action === "catalogue") return output({ok:true,gifts:listPublishedGifts_()});
  if (action === "payment-details") return output({ok:true,payment:getPublicPaymentDetails_()});
  try {
    const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
    const sheet=ss.getSheetByName(SHEET_NAME);
    return output({ok:true,spreadsheetConnected:true,sheetName:SHEET_NAME,sheetExists:!!sheet,lastRow:sheet?sheet.getLastRow():0,headers:sheet&&sheet.getLastColumn()>0?sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0]:[]});
  } catch(error) {
    console.error("Health check failed:",error);
    return output({ok:false,error:"Could not connect to the RSVP spreadsheet. Check script permissions."});
  }
}

function doPost(e) {
  const data=e&&e.parameter?e.parameter:{};
  if(data.mode==="gift-pledge") return saveGiftPledge_(data);
  if(data.mode==="gift-contribution") return saveGiftContribution_(data);
  const lock=LockService.getScriptLock();
  try {
    if(data["bot-field"]) return output({ok:true,ignored:true});
    const name=clean(data.name);
    if(!name) return output({ok:false,error:"Name is required."});
    lock.waitLock(15000);
    try {
      const sheet=getOrCreateSheet_(SHEET_NAME,HEADERS);
      ensureHeaders(sheet);
      const headers=sheet.getRange(1,1,1,sheet.getLastColumn()).getValues()[0].map(v=>String(v).trim());
      const values={"Timestamp":new Date(),"Guest Name":name,"Email":clean(data.email),"Phone":clean(data.phone),"Attendance":clean(data.reply),"Events":clean(data.events),"Note":clean(data.note),"Guest Invitation Link":clean(data["guest-link"])};
      const row=new Array(headers.length).fill("");
      headers.forEach((h,i)=>{if(Object.prototype.hasOwnProperty.call(values,h))row[i]=values[h];});
      sheet.appendRow(row); SpreadsheetApp.flush();
      return output({ok:true,message:"RSVP saved successfully."});
    } finally {lock.releaseLock();}
  } catch(error) {
    console.error("RSVP submission failed:",error);
    return output({ok:false,error:"Could not save RSVP. Please try again."});
  }
}

/** Run once from the Apps Script editor to create the two registry tabs. */

/** Run once to prepare the gift registry, dashboard, dropdown and edit triggers. */
function setupGiftRegistry() {
  getOrCreateSheet_(CATALOGUE_SHEET, GIFT_HEADERS);
  getOrCreateSheet_(RECORDS_SHEET, RECORD_HEADERS);
  getOrCreateSheet_(CONTRIBUTIONS_SHEET, CONTRIBUTION_HEADERS);
  setupGiftSettings_();
  setupContributionStatusDropdown_();
  setupGiftSummary_();

  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const handlers = ScriptApp.getProjectTriggers().map(t => t.getHandlerFunction());

  if (!handlers.includes("giftCatalogueOnEdit")) {
    ScriptApp.newTrigger("giftCatalogueOnEdit").forSpreadsheet(ss).onEdit().create();
  }
  if (!handlers.includes("giftContributionOnEdit")) {
    ScriptApp.newTrigger("giftContributionOnEdit").forSpreadsheet(ss).onEdit().create();
  }

  return "Gift tabs, contribution dropdown, dashboard and automatic triggers are ready.";
}

/** Public guests can only receive rows whose Published value is TRUE. */
function listPublishedGifts_() {
  const cache=CacheService.getScriptCache();
  const cacheKey="published-gift-catalogue-v1";
  const cached=cache.get(cacheKey);
  if(cached) {
    try { return JSON.parse(cached); } catch(error) { cache.remove(cacheKey); }
  }
  const sheet=getOrCreateSheet_(CATALOGUE_SHEET,GIFT_HEADERS);
  const lastRow=sheet.getLastRow();
  if(lastRow<2) return [];
  // Read only the nine public catalogue columns, not internal timestamps.
  const rows=sheet.getRange(2,1,lastRow-1,9).getValues();
  const gifts=rows.filter(r=>r[0] && (r[8]===true || String(r[8]).toLowerCase()==="true")).map(rowToGift_);
  try { cache.put(cacheKey,JSON.stringify(gifts),60); } catch(error) { console.warn("Catalogue cache skipped:",error); }
  return gifts;
}
function rowToGift_(r) {
  return {id:String(r[0]),name:String(r[1]||""),category:String(r[2]||""),description:String(r[3]||""),url:safeUrl_(r[4]),imageUrl:safeUrl_(r[5]),price:String(r[6]||""),currency:String(r[7]||"NGN")};
}
function saveGiftPledge_(data) {
  try {
    if(data["bot-field"]) return output({ok:true,ignored:true});
    const giftId=clean(data.giftId),name=clean(data.name),email=clean(data.email);
    if(!giftId||!name||!email) return output({ok:false,error:"Please provide your name and email."});
    const gift=listPublishedGifts_().find(g=>g.id===giftId);
    if(!gift) return output({ok:false,error:"This gift is no longer available."});
    const lock=LockService.getScriptLock(); lock.waitLock(15000);
    try {
      const sheet=getOrCreateSheet_(RECORDS_SHEET,RECORD_HEADERS);
      sheet.appendRow([new Date(),gift.id,gift.name,name,email,clean(data.phone),clean(data.message),"Guest-confirmed"]);
      SpreadsheetApp.flush();
      return output({ok:true,message:"Thank you. Your gift response has been recorded."});
    } finally {lock.releaseLock();}
  } catch(error) {
    console.error("Gift response failed:",error);
    return output({ok:false,error:"We couldn't record this response. Please try again."});
  }
}

/** Public payment details are read from Gift Settings; no contribution totals are exposed. */
function getPublicPaymentDetails_() {
  const sheet=getOrCreateSheet_(SETTINGS_SHEET,SETTINGS_HEADERS);
  const values=sheet.getLastRow()>1?sheet.getRange(2,1,sheet.getLastRow()-1,2).getDisplayValues():[];
  const settings={};
  values.forEach(r=>{const key=String(r[0]||"").trim();if(key)settings[key]=String(r[1]||"").trim();});
  return {bankName:settings["Bank Name"]||"",accountName:settings["Account Name"]||"",accountNumber:settings["Account Number"]||"",instructions:settings["Transfer Instructions"]||""};
}
function setupGiftSettings_() {
  const sheet=getOrCreateSheet_(SETTINGS_SHEET,SETTINGS_HEADERS);
  if(sheet.getLastRow()<2) {
    sheet.getRange(2,1,4,2).setValues([
      ["Bank Name",""],["Account Name",""],["Account Number",""],["Transfer Instructions","Use the account details above and include your name in the transfer narration."]
    ]);
    sheet.autoResizeColumns(1,2);
  }
}

/**
 * Rebuilds the Gift Summary dashboard.
 * Only Confirmed contributions count as raised funds.
 * Re-running this function clears/rebuilds Gift Summary only.
 */
function setupGiftSummary_() {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(SUMMARY_SHEET) || ss.insertSheet(SUMMARY_SHEET);

  // Remove previous charts and dashboard content, without touching source records.
  sheet.getCharts().forEach(chart => sheet.removeChart(chart));
  sheet.clear();
  sheet.setHiddenGridlines(true);
  sheet.setFrozenRows(2);

  // Header and KPI cards.
  sheet.getRange("A1:H1").merge()
    .setValue("GreatGrace’27 | Gift Contributions Dashboard")
    .setFontSize(18).setFontWeight("bold")
    .setBackground("#49313f").setFontColor("#ffffff");
  sheet.getRange("A2:H2").merge()
    .setValue("Live overview of contributions, verification and gift funding.")
    .setFontSize(10).setBackground("#f5f1e8").setFontColor("#6c6b5e");

  const labels = [
    ["A4:B4", "CONFIRMED CONTRIBUTIONS"],
    ["C4:D4", "PENDING VERIFICATION"],
    ["E4:F4", "CONFIRMED CONTRIBUTION COUNT"],
    ["G4:H4", "AWAITING VERIFICATION"]
  ];
  labels.forEach(([range, label]) => {
    sheet.getRange(range).merge().setValue(label)
      .setFontWeight("bold").setHorizontalAlignment("center")
      .setVerticalAlignment("middle").setWrap(true)
      .setBackground("#ebe5d8");
  });

  const metrics = [
    ["A5:B6", '=SUMIF(\'Gift Contributions\'!J:J,"Confirmed",\'Gift Contributions\'!G:G)'],
    ["C5:D6", '=SUMIF(\'Gift Contributions\'!J:J,"Pending verification",\'Gift Contributions\'!G:G)'],
    ["E5:F6", '=COUNTIF(\'Gift Contributions\'!J:J,"Confirmed")'],
    ["G5:H6", '=COUNTIF(\'Gift Contributions\'!J:J,"Pending verification")']
  ];
  metrics.forEach(([range, formula]) => {
    sheet.getRange(range).merge().setFormula(formula)
      .setFontSize(18).setFontWeight("bold")
      .setHorizontalAlignment("center").setVerticalAlignment("middle")
      .setBackground("#f5f1e8");
  });
  sheet.getRange("A5:D6").setNumberFormat('"₦"#,##0.00');
  sheet.getRange("E5:H6").setNumberFormat("#,##0");

  // Chart source: status totals.
  sheet.getRange("J1:K3").setValues([
    ["Verification Status", "Amount"],
    ["Confirmed", 0],
    ["Pending verification", 0]
  ]);
  sheet.getRange("K2").setFormula(
    '=SUMIF(\'Gift Contributions\'!J:J,"Confirmed",\'Gift Contributions\'!G:G)'
  );
  sheet.getRange("K3").setFormula(
    '=SUMIF(\'Gift Contributions\'!J:J,"Pending verification",\'Gift Contributions\'!G:G)'
  );

  // Chart source: confirmed contributions by category.
  sheet.getRange("J6:K11").setValues([
    ["Category", "Confirmed Amount"],
    ["Family Goals", 0],
    ["Home Setup", 0],
    ["Projects", 0],
    ["Honeymoon", 0],
    ["Cash Gift", 0]
  ]);
  for (let row = 7; row <= 11; row++) {
    sheet.getRange(row, 11).setFormula(
      '=SUMIFS(\'Gift Contributions\'!G:G,\'Gift Contributions\'!C:C,J' +
      row + ',\'Gift Contributions\'!J:J,"Confirmed")'
    );
  }

  // Chart source: rolling 12-month confirmed contribution trend.
  sheet.getRange("J14:K14").setValues([["Month", "Confirmed Amount"]]);
  const today = new Date();
  const monthRows = [];
  for (let offset = 11; offset >= 0; offset--) {
    monthRows.push([new Date(today.getFullYear(), today.getMonth() - offset, 1), 0]);
  }
  sheet.getRange(15, 10, monthRows.length, 2).setValues(monthRows);
  sheet.getRange("J15:J26").setNumberFormat("mmm yyyy");
  for (let row = 15; row <= 26; row++) {
    sheet.getRange(row, 11).setFormula(
      '=SUMIFS(\'Gift Contributions\'!G:G,\'Gift Contributions\'!J:J,"Confirmed",' +
      '\'Gift Contributions\'!A:A,">="&J' + row +
      ',\'Gift Contributions\'!A:A,"<"&EDATE(J' + row + ',1))'
    );
  }

  // Chart source: confirmed amount by gift ID and gift name.
  sheet.getRange("M1").setFormula(
    '=IFERROR(QUERY(\'Gift Contributions\'!B:J,' +
    '"select B,C,sum(G) where B is not null and J = \'Confirmed\' ' +
    'group by B,C label B \'Gift ID\', C \'Gift\', sum(G) \'Confirmed Amount\'",1),' +
    '{"Gift ID","Gift","Confirmed Amount"})'
  );

  // Individual gift funding breakdown.
  sheet.getRange("A43:G43").merge()
    .setValue("GIFT FUNDING BREAKDOWN")
    .setFontWeight("bold").setFontSize(13)
    .setBackground("#49313f").setFontColor("#ffffff");
  sheet.getRange("A44:G44").setValues([[
    "Gift ID", "Gift Name", "Target Price", "Contributor Count",
    "Confirmed Amount", "Remaining", "Funding Status"
  ]]).setFontWeight("bold").setBackground("#ebe5d8").setWrap(true);

  sheet.getRange("A45").setFormula(
    '=IFERROR(FILTER(\'Gift Catalogue\'!A2:A,\'Gift Catalogue\'!A2:A<>""),"")'
  );
  sheet.getRange("B45").setFormula(
    '=ARRAYFORMULA(IF(A45:A="","",IFERROR(VLOOKUP(A45:A,\'Gift Catalogue\'!A:B,2,FALSE),"")))'
  );
  sheet.getRange("C45").setFormula(
    '=ARRAYFORMULA(IF(A45:A="","",IFERROR(VALUE(VLOOKUP(A45:A,\'Gift Catalogue\'!A:G,7,FALSE)),0)))'
  );
  sheet.getRange("D45").setFormula(
    '=ARRAYFORMULA(IF(A45:A="","",COUNTIFS(\'Gift Contributions\'!B:B,A45:A,\'Gift Contributions\'!J:J,"Confirmed")))'
  );
  sheet.getRange("E45").setFormula(
    '=ARRAYFORMULA(IF(A45:A="","",SUMIFS(\'Gift Contributions\'!G:G,\'Gift Contributions\'!B:B,A45:A,\'Gift Contributions\'!J:J,"Confirmed")))'
  );
  sheet.getRange("F45").setFormula(
    '=ARRAYFORMULA(IF(A45:A="","",IF(C45:C-E45:E<0,0,C45:C-E45:E)))'
  );
  sheet.getRange("G45").setFormula(
    '=ARRAYFORMULA(IF(A45:A="","",IF(E45:E>=C45:C,"Fully funded",IF(E45:E>0,"In progress","Awaiting contributions"))))'
  );

  // Four native Google Sheets charts.
  const charts = [
    sheet.newChart().asPieChart()
      .addRange(sheet.getRange("J1:K3"))
      .setPosition(8, 1, 0, 0)
      .setOption("title", "Confirmed vs Pending Contributions")
      .setOption("pieHole", 0.45)
      .setOption("height", 300).setOption("width", 600).build(),

    sheet.newChart().asColumnChart()
      .addRange(sheet.getRange("J6:K11"))
      .setPosition(8, 8, 0, 0)
      .setOption("title", "Confirmed Contributions by Category")
      .setOption("legend", {position: "none"})
      .setOption("height", 300).setOption("width", 600).build(),

    sheet.newChart().asLineChart()
      .addRange(sheet.getRange("J14:K26"))
      .setPosition(25, 1, 0, 0)
      .setOption("title", "Monthly Confirmed Contributions")
      .setOption("legend", {position: "none"})
      .setOption("height", 300).setOption("width", 600).build(),

    sheet.newChart().asBarChart()
      .addRange(sheet.getRange("M1:O100"))
      .setPosition(25, 8, 0, 0)
      .setOption("title", "Confirmed Contributions by Gift")
      .setOption("legend", {position: "none"})
      .setOption("height", 300).setOption("width", 600).build()
  ];
  charts.forEach(chart => sheet.insertChart(chart));

  // Formatting and layout.
  sheet.setColumnWidths(1, 8, 145);
  sheet.setColumnWidths(10, 6, 135);
  sheet.setRowHeight(1, 40);
  sheet.setRowHeight(2, 28);
  sheet.setRowHeight(4, 36);
  sheet.setRowHeights(5, 2, 30);
  sheet.getRange("A1:H45").setVerticalAlignment("middle");
  sheet.getRange("A4:H6").setHorizontalAlignment("center");
  sheet.getRange("A44:G44").setWrap(true);
  sheet.getRange("C45:F").setNumberFormat('"₦"#,##0.00');

  // Helper data is kept out of the visible dashboard.
  sheet.hideColumns(10, 6);
  SpreadsheetApp.flush();
}

/** Stamp verification time when a contribution is manually marked Confirmed. */

/**
 * Applies a controlled dropdown to every available contribution Status cell.
 * New contribution rows inherit the validation because the full column is covered.
 */
function setupContributionStatusDropdown_() {
  const sheet = getOrCreateSheet_(CONTRIBUTIONS_SHEET, CONTRIBUTION_HEADERS);
  const firstDataRow = 2;
  const statusColumn = 10;
  const rows = sheet.getMaxRows() - firstDataRow + 1;
  const rule = SpreadsheetApp.newDataValidation()
    .requireValueInList(["Pending verification", "Confirmed"], true)
    .setAllowInvalid(false)
    .setHelpText("Confirm only after verifying that the bank transfer has arrived.")
    .build();
  sheet.getRange(firstDataRow, statusColumn, rows, 1).setDataValidation(rule);
  sheet.getRange(1, statusColumn).setNote(
    "Select Pending verification or Confirmed. Confirm only after checking the bank receipt."
  );
}


function giftContributionOnEdit(e) {
  if (!e || !e.range) return;
  const sheet = e.range.getSheet();
  if (sheet.getName() !== CONTRIBUTIONS_SHEET) return;
  const firstColumn = e.range.getColumn();
  const lastColumn = e.range.getLastColumn();
  if (firstColumn > 10 || lastColumn < 10) return;

  const firstRow = Math.max(2, e.range.getRow());
  const lastRow = e.range.getLastRow();
  for (let row = firstRow; row <= lastRow; row++) {
    const status = String(sheet.getRange(row, 10).getValue() || "").trim();
    const verifiedCell = sheet.getRange(row, 11);
    if (status === "Confirmed" && !verifiedCell.getValue()) {
      verifiedCell.setValue(new Date());
    } else if (status !== "Confirmed" && verifiedCell.getValue()) {
      verifiedCell.clearContent();
    }
  }
}

function saveGiftContribution_(data) {
  const lock=LockService.getScriptLock();
  try {
    if(data["bot-field"]) return output({ok:true,ignored:true});
    const giftId=clean(data.giftId),name=clean(data.name),email=clean(data.email);
    const amount=Number(String(data.amount||"").replace(/[, ]/g,""));
    const reference=clean(data.reference);
    if(!giftId||!name||!email||!Number.isFinite(amount)||amount<=0||!reference) return output({ok:false,error:"Please complete your name, email, contribution amount and transfer reference."});
    const gift=listPublishedGifts_().find(g=>g.id===giftId);
    if(!gift) return output({ok:false,error:"This gift is no longer available."});
    const payment=getPublicPaymentDetails_();
    if(!payment.bankName||!payment.accountName||!payment.accountNumber) return output({ok:false,error:"Bank details are not available yet. Please check back shortly."});
    lock.waitLock(15000);
    try {
      const sheet=getOrCreateSheet_(CONTRIBUTIONS_SHEET,CONTRIBUTION_HEADERS);
      sheet.appendRow([new Date(),gift.id,gift.name,name,email,clean(data.phone),amount,reference,clean(data.message),"Pending verification",""]);
      SpreadsheetApp.flush();
      return output({ok:true,message:"Your contribution details have been received and are awaiting verification."});
    } finally {lock.releaseLock();}
  } catch(error) {
    console.error("Gift contribution failed:",error);
    return output({ok:false,error:"We couldn't record your contribution details. Please try again."});
  }
}

function getOrCreateSheet_(name,headers) {
  const ss=SpreadsheetApp.openById(SPREADSHEET_ID);
  let sheet=ss.getSheetByName(name);
  if(!sheet) sheet=ss.insertSheet(name);
  if(sheet.getLastRow()===0) {
    sheet.getRange(1,1,1,headers.length).setValues([headers]);
    sheet.setFrozenRows(1);
    sheet.getRange(1,1,1,headers.length).setFontWeight("bold");
  }
  return sheet;
}
function ensureHeaders(sheet) {
  if(sheet.getLastRow()===0||sheet.getLastColumn()===0) {
    sheet.getRange(1,1,1,HEADERS.length).setValues([HEADERS]); sheet.setFrozenRows(1); return;
  }
  let last=sheet.getLastColumn();
  let current=sheet.getRange(1,1,1,last).getValues()[0].map(v=>String(v).trim());
  if(current.every(v=>!v)) {
    sheet.getRange(1,1,1,HEADERS.length).setValues([HEADERS]); sheet.setFrozenRows(1); return;
  }
  if(!current.includes("Email")) {
    const i=current.indexOf("Guest Name");
    if(i>=0) {sheet.insertColumnAfter(i+1);sheet.getRange(1,i+2).setValue("Email");}
    else sheet.getRange(1,last+1).setValue("Email");
  }
  last=sheet.getLastColumn();
  current=sheet.getRange(1,1,1,last).getValues()[0].map(v=>String(v).trim());
  HEADERS.forEach(h=>{if(!current.includes(h)){sheet.getRange(1,sheet.getLastColumn()+1).setValue(h);current.push(h);}});
  sheet.setFrozenRows(1);
}
function safeUrl_(value) {
  const s=String(value||"").trim();
  return /^https?:\/\//i.test(s) ? s : "";
}
function clean(value) {
  let text=String(value||"").trim();
  if(/^[=+\-@]/.test(text)) text="'"+text;
  return text.slice(0,2000);
}
function output(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

/**
 * Installable edit trigger: when a product URL is entered/changed in column E,
 * try to fill only blank product metadata fields. User-entered values are preserved.
 */
function giftCatalogueOnEdit(e) {
  if(!e || !e.range) return;
  const sheet=e.range.getSheet();
  if(sheet.getName()!==CATALOGUE_SHEET) return;
  // Keep the short-lived public cache in sync with edits, including Published toggles.
  CacheService.getScriptCache().remove("published-gift-catalogue-v1");
  if(e.range.getRow()<2) return;
  const firstCol=e.range.getColumn(),lastCol=e.range.getLastColumn();
  if(firstCol>5 || lastCol<5) return;
  enrichGiftRow_(sheet,e.range.getRow());
}

/** Run manually once to process existing product links, including rows added before trigger setup. */
function refreshGiftProductDetails() {
  const sheet=getOrCreateSheet_(CATALOGUE_SHEET,GIFT_HEADERS);
  const last=sheet.getLastRow();
  let updated=0,skipped=0;
  for(let row=2;row<=last;row++) {
    if(enrichGiftRow_(sheet,row)) updated++; else skipped++;
  }
  return "Product links checked. Rows enriched: "+updated+". Rows skipped or unchanged: "+skipped+". Review details and set Published to TRUE when ready.";
}

function enrichGiftRow_(sheet,row) {
  const values=sheet.getRange(row,1,1,GIFT_HEADERS.length).getValues()[0];
  const url=safeUrl_(values[4]);
  if(!url) return false;
  try {
    const response=UrlFetchApp.fetch(url,{muteHttpExceptions:true,followRedirects:true,headers:{"User-Agent":"Mozilla/5.0"}});
    if(response.getResponseCode()<200||response.getResponseCode()>=400) return false;
    const html=response.getContentText().slice(0,1000000);
    const title=readMeta_(html,"og:title")||readMeta_(html,"twitter:title")||readTitle_(html);
    const image=absoluteUrl_(readMeta_(html,"og:image")||readMeta_(html,"twitter:image"),url);
    const description=readMeta_(html,"og:description")||readMeta_(html,"description")||readMeta_(html,"twitter:description");
    const price=readMeta_(html,"product:price:amount")||readMeta_(html,"og:price:amount")||readMeta_(html,"twitter:data1");
    const currency=readMeta_(html,"product:price:currency")||readMeta_(html,"og:price:currency");
    let changed=false;
    // Keep the guest's own name/category; only populate blank fields.
    if(!values[1]&&title) {sheet.getRange(row,2).setValue(clean(decodeEntities_(title)));changed=true;}
    if(!values[3]&&description) {sheet.getRange(row,4).setValue(clean(decodeEntities_(description)));changed=true;}
    if(!values[5]&&image) {sheet.getRange(row,6).setValue(image);changed=true;}
    if(!values[6]&&price) {sheet.getRange(row,7).setValue(clean(price));changed=true;}
    if(!values[7]&&currency) {sheet.getRange(row,8).setValue(clean(currency).toUpperCase());changed=true;}
    if(!values[9]) {sheet.getRange(row,10).setValue(new Date());changed=true;}
    sheet.getRange(row,11).setValue(new Date());
    return changed;
  } catch(err) {
    console.warn("Product metadata lookup failed for "+url+": "+err);
    return false;
  }
}

function absoluteUrl_(value,base) {
  const s=String(value||"").trim();
  if(!s) return "";
  if(/^https?:\/\//i.test(s)) return s;
  const origin=String(base).match(/^(https?:\/\/[^/]+)/i);
  if(s.indexOf("//")===0) return "https:"+s;
  if(s.charAt(0)==="/" && origin) return origin[1]+s;
  return "";
}

function readMeta_(html,key) {
  const escaped=key.replace(/[.*+?^${}()|[\]\\]/g,"\\$&");
  const a=new RegExp("<meta[^>]+(?:property|name)=[\"']"+escaped+"[\"'][^>]+content=[\"']([^\"']*)[\"']","i");
  const b=new RegExp("<meta[^>]+content=[\"']([^\"']*)[\"'][^>]+(?:property|name)=[\"']"+escaped+"[\"']","i");
  const m=html.match(a)||html.match(b);
  return m?m[1]:"";
}
function readTitle_(html) { const m=html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);return m?m[1]:""; }
function decodeEntities_(s) { return String(s||"").replace(/&amp;/g,"&").replace(/&quot;/g,'"').replace(/&#39;|&apos;/g,"'").replace(/&lt;/g,"<").replace(/&gt;/g,">"); }
