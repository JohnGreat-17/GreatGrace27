const SPREADSHEET_ID = "12njZ1X54yNCLhOnVoRfVf13RhL3B2n9VO-9Z6SzPKPY";
const SHEET_NAME = "RSVP Responses";
const CATALOGUE_SHEET = "Gift Catalogue";
const RECORDS_SHEET = "Gift Records";
const HEADERS = ["Timestamp","Guest Name","Email","Phone","Attendance","Events","Note","Guest Invitation Link"];
const GIFT_HEADERS = ["Gift ID","Gift Name","Category","Description","Product URL","Image URL","Price","Currency","Published","Created At","Updated At"];
const RECORD_HEADERS = ["Timestamp","Gift ID","Gift Name","Guest Name","Email","Phone","Message","Status"];
const CATEGORIES = ["Family Goals","Home Setup","Projects","Honeymoon","Cash Gift"];

function doGet(e) {
  const action = e && e.parameter ? e.parameter.action : "";
  if (action === "catalogue") return output({ok:true,gifts:listPublishedGifts_()});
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
function setupGiftRegistry() {
  getOrCreateSheet_(CATALOGUE_SHEET,GIFT_HEADERS);
  getOrCreateSheet_(RECORDS_SHEET,RECORD_HEADERS);
  return "Gift Catalogue and Gift Records are ready.";
}

/** Public guests can only receive rows whose Published value is TRUE. */
function listPublishedGifts_() {
  const sheet=getOrCreateSheet_(CATALOGUE_SHEET,GIFT_HEADERS);
  const rows=sheet.getDataRange().getValues();
  return rows.slice(1).filter(r=>r[0] && (r[8]===true || String(r[8]).toLowerCase()==="true")).map(rowToGift_);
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
 * Optional owner-run helper: attempts to fill blank gift name/image/price cells
 * from product-page metadata. Retailers may block automated requests; review
 * every result before publishing. Run from the Apps Script editor.
 */
function refreshGiftProductDetails() {
  const sheet=getOrCreateSheet_(CATALOGUE_SHEET,GIFT_HEADERS);
  const rows=sheet.getDataRange().getValues();
  let updated=0;
  for(let i=1;i<rows.length;i++) {
    const url=safeUrl_(rows[i][4]);
    if(!url) continue;
    try {
      const response=UrlFetchApp.fetch(url,{muteHttpExceptions:true,followRedirects:true});
      if(response.getResponseCode()<200||response.getResponseCode()>=400) continue;
      const html=response.getContentText().slice(0,800000);
      const title=readMeta_(html,"og:title")||readMeta_(html,"twitter:title")||readTitle_(html);
      const image=readMeta_(html,"og:image")||readMeta_(html,"twitter:image");
      const price=readMeta_(html,"product:price:amount")||readMeta_(html,"og:price:amount");
      if(!rows[i][1]&&title) sheet.getRange(i+1,2).setValue(clean(decodeEntities_(title)));
      if(!rows[i][5]&&safeUrl_(image)) sheet.getRange(i+1,6).setValue(safeUrl_(image));
      if(!rows[i][6]&&price) sheet.getRange(i+1,7).setValue(clean(price));
      if(title||image||price) updated++;
    } catch(err) { console.warn("Product preview skipped: "+url+" "+err); }
  }
  return "Product metadata checked. Rows with metadata found: "+updated+". Review all details before publishing.";
}
function readMeta_(html,key) {
  const escaped=key.replace(/[.*+?^${}()|[\]\\]/g,"\\$&");
  const a=new RegExp('<meta[^>]+(?:property|name)=["\\']'+escaped+'["\\'][^>]+content=["\\']([^"\\']*)["\\']','i');
  const b=new RegExp('<meta[^>]+content=["\\']([^"\\']*)["\\'][^>]+(?:property|name)=["\\']'+escaped+'["\\']','i');
  const m=html.match(a)||html.match(b);
  return m?m[1]:"";
}
function readTitle_(html) { const m=html.match(/<title[^>]*>([\s\S]*?)<\/title>/i);return m?m[1]:""; }
function decodeEntities_(s) { return String(s||"").replace(/&amp;/g,"&").replace(/&quot;/g,'"').replace(/&#39;|&apos;/g,"'").replace(/&lt;/g,"<").replace(/&gt;/g,">"); }
