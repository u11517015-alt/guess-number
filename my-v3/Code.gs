/** 猜數字（幾 A 幾 B）版本三：代號識別 + GAS + Google Sheets。
 * 代號不是身分驗證。知道代號的人能查看與操作該代號的紀錄。
 */
const SETTINGS = Object.freeze({sheetName:'遊戲存檔', maxRounds:50, maxGuesses:100});
const HEADERS = ['使用者代號','局ID','局數','狀態','開始時間','更新時間','猜測次數','猜測歷程','完整存檔JSON'];

// 在編輯器選 setup 執行。可重複初始化，不清空資料；網址只寫入執行記錄，不回傳前端。
function setup() {
  locked_(() => {
    const props = PropertiesService.getScriptProperties();
    let id = props.getProperty('GUESS_BOOK_ID');
    if (!id) {
      const book = SpreadsheetApp.create('數位科技概論｜猜數字幾A幾B 版本三存檔');
      book.setSpreadsheetTimeZone('Asia/Taipei');
      id = book.getId();
      props.setProperty('GUESS_BOOK_ID', id);
    }
    const book = SpreadsheetApp.openById(id);
    let sheet = book.getSheetByName(SETTINGS.sheetName);
    if (!sheet) { sheet = book.insertSheet(SETTINGS.sheetName); sheet.appendRow(HEADERS); sheet.setFrozenRows(1); }
    checkHeaders_(sheet);
    console.log('請保留此試算表網址：' + book.getUrl());
    console.log('接著部署為網頁應用程式；執行身分選「我」，勿改成存取者。');
    // 不向呼叫端回傳私人試算表網址。
  });
}
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index').setTitle('猜數字幾A幾B 版本三｜雲端紀錄')
    .addMetaTag('viewport','width=device-width, initial-scale=1');
}
function fail_(message) { const error = new Error(message); error.isPublic = true; throw error; }
function locked_(callback) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return callback(); } finally { try { SpreadsheetApp.flush(); } finally { lock.releaseLock(); } }
}
function normalizeCode_(value) {
  if (typeof value !== 'string') fail_('請輸入使用者代號。');
  const code = value.trim().toLowerCase();
  if (!/^[a-z0-9_-]{3,24}$/.test(code)) fail_('代號需為 3～24 個英文字母、數字、底線或連字號。');
  return code;
}
function id_(value) {
  if (typeof value !== 'string' || !/^[a-zA-Z0-9_-]{12,80}$/.test(value)) fail_('操作識別碼不正確，請重新載入網頁。');
  return value;
}
function guessValue_(value) {
  // 四位數字字串，可 0 開頭；不接受數字型別（會遺失開頭的 0）。
  if (typeof value !== 'string') fail_('請輸入四個不重複的數字（可以 0 開頭）。');
  const text = value.trim();
  if (!/^\d{4}$/.test(text)) fail_('必須剛好四位數字（0 開頭也要輸入）。這次不會存入紀錄。');
  if (new Set(text).size !== 4) fail_('四個數字不能重複。這次不會存入紀錄。');
  return text;
}
// A：數字與位置都對；B：數字對、位置不同。答案四位不重複，所以不會重複計算。
function score_(guess,answer) {
  let a = 0, b = 0;
  for (let i = 0; i < 4; i++) { if (guess[i] === answer[i]) a++; else if (answer.indexOf(guess[i]) >= 0) b++; }
  return {a,b};
}
function randomAnswer_() {
  const d = '0123456789'.split('');
  for (let i = d.length - 1; i > 0; i--) { const j = Math.floor(Math.random() * (i + 1)); const t = d[i]; d[i] = d[j]; d[j] = t; }
  return d.slice(0,4).join('');
}
function sheet_() {
  const id = PropertiesService.getScriptProperties().getProperty('GUESS_BOOK_ID');
  if (!id) fail_('尚未初始化。請製作者在 GAS 編輯器先執行 setup。');
  const sheet = SpreadsheetApp.openById(id).getSheetByName(SETTINGS.sheetName);
  if (!sheet) fail_('找不到遊戲存檔分頁，請製作者檢查初始化。');
  checkHeaders_(sheet); return sheet;
}
function checkHeaders_(sheet) {
  const actual = sheet.getRange(1,1,1,HEADERS.length).getValues()[0];
  if (actual.join('|') !== HEADERS.join('|')) fail_('存檔欄位與程式不符，請製作者確認表頭；不要自行改動欄位。');
}
function readPlayer_(sheet,code) {
  if (sheet.getLastRow() < 2) return [];
  return sheet.getRange(2,1,sheet.getLastRow()-1,HEADERS.length).getValues()
    .map((values,index) => ({values,row:index+2})).filter(record => record.values[0] === code)
    .map(record => {
      let game;
      try { game = JSON.parse(record.values[8]); } catch (_) { fail_('此代號有損壞的存檔，請製作者檢查試算表。'); }
      if (game.player !== code || game.id !== record.values[1] || !Array.isArray(game.guesses)) fail_('存檔不一致，請製作者檢查資料。');
      return {row:record.row,game};
    });
}
function write_(sheet,row,game) {
  const label = {playing:'未完成',won:'已猜對'}[game.status];
  const history = game.guesses.map(g => `${g.order}. ${g.value} → ${g.a}A${g.b}B`).join('\n');
  const json = JSON.stringify(game);
  if (json.length > 40000) fail_('此局資料太大，請開新局。');
  sheet.getRange(row,1,1,HEADERS.length).setNumberFormat("@").setValues([[
    game.player,game.id,game.number,label,game.startedAt,game.updatedAt,game.guesses.length,history,json
  ]]);
  SpreadsheetApp.flush();
}
// 不把尚未猜對的答案送到玩家瀏覽器；後端負責判斷。
function publicGame_(game) {
  return {id:game.id,number:game.number,status:game.status,revision:game.revision,
    startedAt:game.startedAt,updatedAt:game.updatedAt,endedAt:game.endedAt,
    answer:game.status === 'won' ? game.answer : null,
    guesses:game.guesses.map(g=>({order:g.order,value:g.value,a:g.a,b:g.b,at:g.at}))};
}
function snapshot_(code,records,selectedId,message) {
  return {ok:true,code,message,selectedId:selectedId || null,
    rounds:records.map(r=>publicGame_(r.game)).sort((a,b)=>a.number-b.number),
    limits:{rounds:SETTINGS.maxRounds,guesses:SETTINGS.maxGuesses}};
}
// 單一公開入口：每次都依代號重新篩選，不能只憑局 ID 取別人的局。
function api(request) {
  try {
    if (!request || typeof request !== 'object') fail_('請求格式錯誤。');
    const code = normalizeCode_(request.code);
    if (!['load','new','guess','debug'].includes(request.action)) fail_('未知的操作。');
    return locked_(() => {
      const sheet = sheet_(), records = readPlayer_(sheet,code);
      if (request.action === 'load') return snapshot_(code,records,null,records.length ? '已讀回此代號的雲端紀錄。' : '此代號沒有紀錄，可以開啟第一局。');
      if (request.action === 'new') {
        const requestId = id_(request.requestId);
        const existing = records.find(r=>r.game.id === requestId);
        if (existing) return snapshot_(code,records,existing.game.id,'這一局已建立；重試沒有再新增一局。');
        if (records.length >= SETTINGS.maxRounds) fail_('此代號已達課堂範例的 50 局上限；舊紀錄會保留。');
        const now = new Date().toISOString();
        const game = {id:requestId,player:code,number:records.reduce((n,r)=>Math.max(n,r.game.number),0)+1,
          answer:randomAnswer_(),status:'playing',revision:0,startedAt:now,updatedAt:now,endedAt:null,guesses:[]};
        const row = sheet.getLastRow()+1;
        write_(sheet,row,game); records.push({row,game});
        return snapshot_(code,records,game.id,'新局已建立並存到雲端。');
      }
      if (request.action === 'debug') {
        const dgid = id_(request.gameId), drec = records.find(r=>r.game.id === dgid);
        if (!drec) fail_('找不到指定的局，無法顯示除錯答案。');
        return {...snapshot_(code,records,drec.game.id,'除錯模式：已顯示第 '+drec.game.number+' 局的雲端答案（沒有改動任何資料）。'),debug:{gameId:drec.game.id,answer:drec.game.answer}};
      }
      const requestId = id_(request.requestId), gameId = id_(request.gameId), value = guessValue_(request.value);
      const record = records.find(r=>r.game.id === gameId);
      if (!record) fail_('這個代號找不到指定的局，請重新讀取。');
      const game = record.game;
      const duplicate = game.guesses.find(g=>g.requestId === requestId);
      if (duplicate) {
        if (duplicate.value !== value) fail_('同一操作識別碼不能改送不同數字，請重新讀取。');
        return snapshot_(code,records,game.id,'這次猜測已存過；重試沒有重複記錄。');
      }
      if (!Number.isInteger(request.revision) || request.revision !== game.revision) {
        return {...snapshot_(code,records,game.id,'此局在另一個分頁或裝置已更新；已讀回最新資料，請再確認後猜測。'),conflict:true};
      }
      if (game.status !== 'playing') fail_('這一局已猜對，請開新局。');
      if (game.guesses.length >= SETTINGS.maxGuesses) fail_('此局已達 100 次猜測上限，請開新局；紀錄會保留。');
      const sc = score_(value,game.answer), now = new Date().toISOString();
      game.guesses.push({requestId,order:game.guesses.length+1,value,a:sc.a,b:sc.b,at:now});
      game.revision++; game.updatedAt = now;
      if (sc.a === 4) { game.status = 'won'; game.endedAt = now; }
      write_(sheet,record.row,game);
      return snapshot_(code,records,game.id,`${value}：${sc.a}A${sc.b}B${sc.a === 4 ? '，猜對了！' : ''}。已儲存到雲端。`);
    });
  } catch (error) {
    if (error.isPublic) return {ok:false,error:error.message};
    console.error(error.stack || error.message);
    return {ok:false,uncertain:true,error:'雲端操作未確認。請重試同一操作，或重新讀取；製作者可在 GAS 執行項目查看錯誤。'};
  }
}
