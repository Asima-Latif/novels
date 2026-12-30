// Paste into a Google Sheet: Extensions > Apps Script
// No editing needed: the first password sent by your app is remembered

function doPost(e) {
  try {
    const q = JSON.parse(e.postData.contents);
    const store = PropertiesService.getScriptProperties();
    let key = store.getProperty('KEY');
    if (!key && q.key) store.setProperty('KEY', key = q.key);
    if (!q.key || q.key !== key) throw new Error('Enter your password in Settings (wrong or empty)');
    const actions = { translate, search, book, save, list, remove, books, putBook, getBook };
    return out({ ok: true, data: actions[q.action](q) });
  } catch (err) {
    return out({ ok: false, error: err.message });
  }
}
function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function translate(q) {
  const text = String(q.text).slice(0, 2000);
  const isUrdu = /[\u0600-\u06FF]/.test(text);
  const google = () => LanguageApp.translate(text, isUrdu ? 'ur' : 'en', isUrdu ? 'en' : 'ur');
  const apiKey = PropertiesService.getScriptProperties().getProperty('OPENAI_KEY');
  if (!apiKey) return google();
  const res = UrlFetchApp.fetch('https://api.openai.com/v1/chat/completions', {
    method: 'post',
    contentType: 'application/json',
    headers: { Authorization: 'Bearer ' + apiKey },
    muteHttpExceptions: true,
    payload: JSON.stringify({
      model: 'gpt-6-luna',
      messages: [
        { role: 'system', content: 'You translate for an Urdu speaker learning English. Translate the "text" into natural '
          + (isUrdu ? 'English' : 'Urdu') + ', keeping its meaning and idiom. If "context" is given, use it only to pick the right sense of the text. Reply with the translation only.' },
        { role: 'user', content: JSON.stringify({ text: text, context: String(q.context || '').slice(0, 1000) }) }
      ]
    })
  });
  if (res.getResponseCode() !== 200) {
    console.log(res.getContentText());
    return '[Google] ' + google();
  }
  return JSON.parse(res.getContentText()).choices[0].message.content.trim();
}
// Run this once from the editor to allow internet access and test ChatGPT
function testTranslate() {
  console.log(translate({ text: 'جیسے وقت بھی کسی نئی کہانی کا آغاز کر رہا ہو' }));
}
function search(q) {
  const term = q.term || (q.group === 'kids' ? 's.juvenile' : 's.fiction');
  const url = 'https://www.gutenberg.org/ebooks/search.opds/?sort_order=downloads&query='
    + encodeURIComponent(term + ' l.en');
  const root = XmlService.parse(UrlFetchApp.fetch(url).getContentText()).getRootElement();
  const ns = root.getNamespace();
  return root.getChildren('entry', ns).map(e => {
    const m = e.getChildText('id', ns).match(/ebooks\/(\d+)\.opds/);
    return m && {
      id: Number(m[1]),
      title: e.getChildText('title', ns),
      author: e.getChildText('content', ns) || '',
      url: 'https://www.gutenberg.org/ebooks/' + m[1] + '.txt.utf-8'
    };
  }).filter(Boolean);
}
function book(q) {
  if (!/^https:\/\/www\.gutenberg\.org\//.test(q.url)) throw new Error('Link not allowed');
  let t = UrlFetchApp.fetch(q.url).getContentText('UTF-8');
  const start = t.match(/\*\*\* ?START OF[^\n]*\n/);
  if (start) t = t.slice(start.index + start[0].length);
  return t.split(/\*\*\* ?END OF/)[0];
}
// Novels are kept in your Google Drive so every device can open them
function folder() {
  const found = DriveApp.getFoldersByName('Qissa Books');
  return found.hasNext() ? found.next() : DriveApp.createFolder('Qissa Books');
}
function books() {
  const files = folder().getFiles(), all = [];
  while (files.hasNext()) all.push(JSON.parse(files.next().getDescription()));
  return all;
}
function putBook(q) {
  const name = String(q.book.id), dir = folder();
  if (dir.getFilesByName(name).hasNext()) return 'Already there';
  dir.createFile(name, q.text, 'text/plain').setDescription(JSON.stringify(q.book));
  return 'Uploaded';
}
function getBook(q) {
  const found = folder().getFilesByName(String(q.id));
  if (!found.hasNext()) throw new Error('Open the app on your laptop once to upload this novel');
  return found.next().getBlob().getDataAsString('UTF-8');
}
// Run once from the editor to allow Drive access
function testDrive() {
  console.log(folder().getName());
}
function sheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let s = ss.getSheetByName('Saved');
  if (!s) {
    s = ss.insertSheet('Saved');
    s.appendRow(['Date', 'English', 'Urdu', 'Book']);
  }
  return s;
}
function safe(v) {
  v = String(v || '');
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}
function save(q) {
  const s = sheet();
  if (s.getDataRange().getValues().some(r => r[1] === q.text)) return 'Already saved';
  s.appendRow([new Date(), safe(q.text), q.urdu, safe(q.book)]);
  return 'Saved';
}
function list() {
  return sheet().getDataRange().getValues().slice(1).reverse().map(r => ({ text: r[1], urdu: r[2], book: r[3] }));
}
function remove(q) {
  const s = sheet(), v = s.getDataRange().getValues();
  for (let i = v.length - 1; i > 0; i--) if (String(v[i][1]) === q.text) s.deleteRow(i + 1);
  return 'Removed';
}
