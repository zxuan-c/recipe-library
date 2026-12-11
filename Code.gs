const HEADERS = [
  ['食譜 ID','菜名','來源網址','作者','人份','分鐘','標籤','備註','版本','更新時間'],
  ['版本','食材','數量','單位','原文用量','分組'],
  ['版本','步驟']
];

function json_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function doGet(e) {
  const params = (e && e.parameter) || {};
  if (params.api === 'library') {
    try {
      const data = library();
      return json_({ ok: true, recipes: data.recipes, bookUrl: data.bookUrl, appUrl: data.appUrl });
    } catch (err) {
      return json_({ ok: false, error: err && err.message ? err.message : String(err) });
    }
  }
  const page = HtmlService.createTemplateFromFile('Index');
  page.initialId = /^[\w-]{1,80}$/.test(params.recipe || '') ? params.recipe : '';
  return page.evaluate().setTitle('灶邊手記').addMetaTag('viewport','width=device-width, initial-scale=1');
}

function doPost(e) {
  try {
    const raw = e && e.postData && e.postData.contents;
    if (!raw) throw Error('缺少請求內容');
    const body = JSON.parse(raw);
    if (body.action === 'saveRecipe') {
      const id = saveRecipe(body.recipe, body.targetId || '', body.expectedRevision || '');
      return json_({ ok: true, id });
    }
    if (body.action === 'deleteRecipe') {
      const id = deleteRecipe(body.targetId || '', body.expectedRevision || '');
      return json_({ ok: true, id });
    }
    throw Error('不支援的操作');
  } catch (err) {
    return json_({ ok: false, error: err && err.message ? err.message : String(err) });
  }
}

function locked_(action) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try { return action(); } finally { lock.releaseLock(); }
}

function book_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('book');
  const book = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('灶邊手記｜食譜庫');
  if (!id) props.setProperty('book', book.getId());
  ['食譜','食材','步驟'].forEach((name,i) => {
    let sheet = book.getSheetByName(name);
    if (!sheet) sheet = i === 0 && book.getSheets()[0].getLastRow() === 0
      ? book.getSheets()[0].setName(name) : book.insertSheet(name);
    if (!sheet.getLastRow()) {
      sheet.appendRow(HEADERS[i]);
      sheet.setFrozenRows(1);
      sheet.getRange(1,1,1,HEADERS[i].length).setBackground('#254537').setFontColor('white');
    }
  });
  return book;
}

function records_(book) {
  const rows = name => book.getSheetByName(name).getDataRange().getValues().slice(1);
  const ingredients = new Map(), steps = new Map();
  function add(map,key,value) {
    if (!map.has(key)) map.set(key,[]);
    map.get(key).push(value);
  }
  rows('食材').forEach(([rev,name,qty,unit,raw,group]) => add(ingredients,rev,{name,qty:qty === '' ? null : qty,unit,raw,group}));
  rows('步驟').forEach(([rev,step]) => add(steps,rev,step));
  return rows('食譜').map(([id,title,url,author,servings,minutes,tags,notes,revision,updated]) =>
    ({id,title,url,author,servings:servings || null,minutes:minutes || null,tags:JSON.parse(tags),notes,revision,updated:String(updated),
      ingredients:ingredients.get(revision) || [],steps:steps.get(revision) || []}));
}

function library() {
  return locked_(() => {
    const book = book_();
    return {recipes:records_(book),bookUrl:book.getUrl(),appUrl:ScriptApp.getService().getUrl()};
  });
}

function validate_(input) {
  function str(v,required=false) {
    if (v == null) v = '';
    if (typeof v !== 'string' || v.length > 12000 || (required && !v.trim())) throw Error('文字欄位缺漏或過長');
    return v.trim();
  }
  function num(v) {
    if (v == null) return null;
    if (typeof v !== 'number' || !Number.isFinite(v) || v <= 0) throw Error('用量、人份與時間請填正數或 null');
    return v;
  }
  function list(v) {
    if (v == null) return [];
    if (!Array.isArray(v) || v.length > 300) throw Error('清單格式或長度有誤');
    return v;
  }
  if (!input || Array.isArray(input) || typeof input !== 'object') throw Error('每次請匯入一道食譜');
  const url = str(input.url);
  if (url && !/^https?:\/\/[^\s/?#]+(?:[/?#][^\s]*)?$/i.test(url)) throw Error('來源網址須為完整的 http 或 https 連結');
  const ingredients = list(input.ingredients).map(i => ({name:str(i.name,true),qty:num(i.qty),unit:str(i.unit),raw:str(i.raw),group:str(i.group)}));
  return {title:str(input.title,true),url,author:str(input.author),minutes:num(input.minutes),servings:num(input.servings),
    tags:[...new Set(list(input.tags).map(t=>str(t,true)))],notes:str(input.notes),ingredients,steps:list(input.steps).map(s=>str(s,true))};
}

function write_(sheet,row,data) {
  if (!data.length) return;
  // Write text literally, including recipe names or steps beginning with "=".
  const safe = data.map(r=>r.map(v=>typeof v === 'string' && v ? "'" + v : v == null ? '' : v));
  sheet.getRange(row,1,data.length,data[0].length).setValues(safe);
}

function saveRecipe(input,targetId,expectedRevision) {
  const r = validate_(input);
  return locked_(() => {
    const book = book_(), recipes = records_(book);
    const target = recipes.find(x=>x.id === targetId);
    if (targetId && (!target || target.revision !== expectedRevision)) throw Error('資料已更新，請重新載入後再匯入');
    const same = r.url && recipes.find(x=>x.url === r.url && x.id !== targetId);
    if (same) throw Error('此來源已收錄為「' + same.title + '」，請在預覽中選擇該筆食譜更新');
    const id = targetId || Utilities.getUuid(), rev = Utilities.getUuid();
    const mats = book.getSheetByName('食材'), steps = book.getSheetByName('步驟'), main = book.getSheetByName('食譜');
    // Child rows become visible together when the parent revision is committed.
    write_(mats,mats.getLastRow()+1,r.ingredients.map(i=>[rev,i.name,i.qty,i.unit,i.raw,i.group]));
    write_(steps,steps.getLastRow()+1,r.steps.map(s=>[rev,s]));
    SpreadsheetApp.flush();
    write_(main,target ? recipes.indexOf(target)+2 : main.getLastRow()+1,
      [[id,r.title,r.url,r.author,r.servings,r.minutes,JSON.stringify(r.tags),r.notes,rev,new Date().toISOString()]]);
    SpreadsheetApp.flush();
    return id;
  });
}

function deleteByRev_(sheet, rev) {
  if (!rev) return;
  const last = sheet.getLastRow();
  if (last < 2) return;
  const revs = sheet.getRange(2, 1, last - 1, 1).getValues();
  for (let r = revs.length - 1; r >= 0; r--) {
    if (revs[r][0] === rev) sheet.deleteRow(r + 2);
  }
}

function deleteRecipe(targetId, expectedRevision) {
  if (typeof targetId !== 'string' || !targetId.trim()) throw Error('缺少食譜 ID');
  return locked_(() => {
    const book = book_(), recipes = records_(book);
    const target = recipes.find(x => x.id === targetId);
    if (!target) throw Error('找不到此食譜，可能已被刪除');
    if (expectedRevision && target.revision !== expectedRevision) throw Error('資料已更新，請重新載入後再刪除');
    const main = book.getSheetByName('食譜');
    main.deleteRow(recipes.indexOf(target) + 2);
    SpreadsheetApp.flush();
    deleteByRev_(book.getSheetByName('食材'), target.revision);
    deleteByRev_(book.getSheetByName('步驟'), target.revision);
    SpreadsheetApp.flush();
    return targetId;
  });
}
