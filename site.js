const $ = id => document.getElementById(id);
const nn = i => String(i + 1).padStart(2, '0');
const esc = s => String(s).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const KEY = 'campCourseDone';
function readDone(){ try { return new Set(JSON.parse(localStorage.getItem(KEY)) || []); } catch(e) { return new Set(); } }
const done = readDone();
const saveDone = () => { try { localStorage.setItem(KEY, JSON.stringify([...done])); } catch(e) {} };
const fileCache = {};
async function getText(path){
  if (fileCache[path]) return fileCache[path];
  const r = await fetch(encodeURI(path));
  if (!r.ok) throw new Error(r.status);
  return (fileCache[path] = await r.text());
}
async function copyText(btn, str){
  try { await navigator.clipboard.writeText(str); btn.textContent = '已複製 ✓'; }
  catch(e) { const t = document.createElement('textarea'); t.value = str; t.rows = 8; btn.after(t); t.select(); btn.textContent = '請手動複製下方文字'; }
}

/* ---------- 建置地圖與課程 ---------- */
function show(i, scroll){
  if (!lessons[i]) i = 0;
  $('cards').innerHTML = lessons.map((l, j) =>
    '<a href="#lesson-' + (j + 1) + '" class="' + (i === j ? 'active' : '') + '"><b>' + (done.has(j) ? '✓' : nn(j)) + '</b><div>' + esc(l.t) + '<small>' + esc(l.s) + '</small></div><span>→</span></a>').join('');
  $('progress').textContent = '已完成 ' + done.size + ' / ' + lessons.length + ' 課';
  const l = lessons[i];
  $('lesson').innerHTML =
    '<small>第 ' + nn(i) + ' 課　 /　 ' + esc(l.t) + '</small><h2>' + esc(l.h) + '</h2><p>' + esc(l.p) + '</p>' +
    '<ol>' + l.steps.map(s => '<li>' + s + '</li>').join('') + '</ol>' +
    '<div class="ref">對應程式：' + esc(l.src) + '<br><a href="#kit">查看原始碼與建置包</a>　<a href="#lab">試玩錄取模擬</a></div>' +
    '<details' + (l.promptFile ? ' open' : '') + '><summary>AI 實作提示詞（可直接貼給 ChatGPT／Gemini／Claude）</summary><blockquote id="prompt">載入中…</blockquote><button id="copy">複製提示詞</button></details>' +
    '<h3>驗收任務</h3><p>' + esc(l.test) + '</p>' +
    '<button id="finish" class="primary">' + (done.has(i) ? '已完成 ✓　取消標記' : '標記完成 ✓') + '</button>' +
    (i ? '<button id="prev">上一課</button>' : '') + (i < lessons.length - 1 ? '<button id="next">下一課 →</button>' : '') + ' <a href="#map">回到地圖</a>';
  const setPrompt = txt => { $('prompt').textContent = txt; $('copy').onclick = () => copyText($('copy'), txt); };
  if (l.promptFile) getText(l.promptFile).then(setPrompt).catch(() => setPrompt('無法載入，請到 GitHub 開啟 ' + l.promptFile));
  else setPrompt(l.prompt);
  $('finish').onclick = () => { done.has(i) ? done.delete(i) : done.add(i); saveDone(); show(i); };
  if ($('prev')) $('prev').onclick = () => { location.hash = 'lesson-' + i; };
  if ($('next')) $('next').onclick = () => { location.hash = 'lesson-' + (i + 2); };
  if (scroll) $('lesson').scrollIntoView({behavior: 'smooth'});
}
function route(){
  const m = location.hash.match(/^#lesson-(\d+)$/);
  if (m) show(+m[1] - 1, true); else show(0, false);
}
window.addEventListener('hashchange', () => { if (/^#lesson-/.test(location.hash)) route(); });
route();

/* ---------- 錄取模擬（虛構資料） ---------- */
const COURSE = {school: '青溪國小', district: '桃園區', quota: 4, minGrade: 3};
const BASE = [
  ['王小明','青溪國小','桃園區',4,'09:05'], ['李小華','中壢國小','中壢區',5,'09:00'], ['陳小安','東門國小','桃園區',3,'09:10'],
  ['林小心','青溪國小','桃園區',6,'09:20'], ['張小宇','龍潭國小','龍潭區',4,'08:58'], ['黃小晴','建國國小','桃園區',2,'08:55'],
  ['吳小恩','大園國小','大園區',5,'09:02'], ['周小傑','青溪國小','桃園區',3,'09:30'], ['鄭小宜','中原國小','中壢區',4,'09:15']
];
let kids, assigned;
const mask = n => n.length <= 2 ? n[0] + 'O' : n[0] + 'O'.repeat(n.length - 2) + n[n.length - 1];
const log = msg => { const d = document.createElement('div'); d.textContent = msg; $('log').prepend(d); };
const badge = s => {
  const cls = {'正取':'ok','遞補正取':'ok','備取':'wait','遞補待確認':'pending','取消':'cancel','放棄':'cancel','未錄取':'no'}[s] || '';
  return '<span class="st ' + cls + '">' + esc(s) + '</span>';
};
function mail(type, k){
  const body = {
    '錄取': '親愛的家長您好：\n' + mask(k.name) + ' 同學已錄取「創意玩木作」。\n報到時間：活動當日上午 8:50\n攜帶物品：水壺、環保餐具、筆袋\n如需取消，請填寫取消報名表單。',
    '遞補': '親愛的家長您好：\n因有學員取消，' + mask(k.name) + ' 同學已由備取遞補為正取，請於期限內填寫遞補確認表單，回覆「願意」或「放棄」。',
    '報到': '親愛的家長您好：\n感謝您確認參加，' + mask(k.name) + ' 同學遞補成功。\n報到時間：活動當日上午 8:50'
  }[type];
  $('mail').hidden = false;
  $('mail').textContent = '【通知預覽｜測試模式，只寄給承辦人】\n主旨：' + type + '通知－創意玩木作\n\n' + body;
}
function render(){
  const order = assigned ? kids.slice().sort((a, b) => a.rank - b.rank) : kids;
  $('tbl').innerHTML = order.map(k => '<tr><td>' + (assigned && k.rank < 99 ? k.rank : '–') + '</td><td>' + esc(k.name) + '</td><td>' + esc(k.school) + '</td><td>' + esc(k.district) + '</td><td>' + k.grade + '</td><td>' + k.time + '</td><td>' + (k.status ? badge(k.status) : '') + '</td></tr>').join('');
  const can = kids.filter(k => k.status === '正取' || k.status === '遞補正取');
  $('cancelSel').innerHTML = can.map(k => '<option>' + esc(k.name) + '</option>').join('');
  const pending = kids.some(k => k.status === '遞補待確認');
  $('assign').disabled = assigned;
  $('cancel').disabled = !assigned || !can.length || pending;
  $('yes').disabled = $('no').disabled = !pending;
}
function promoteNext(){
  const next = kids.filter(k => k.status === '備取').sort((a, b) => a.rank - b.rank)[0];
  if (!next) { log('沒有備取可遞補，名額保留空缺。'); return; }
  next.status = '遞補待確認';
  log('第一順位備取 ' + next.name + ' → 遞補待確認，已產生遞補確認通知。');
  mail('遞補', next);
}
function reset(){
  kids = BASE.map(([name, school, district, grade, time]) => ({name, school, district, grade, time, status: '', rank: 99}));
  assigned = false; $('log').innerHTML = ''; $('mail').hidden = true;
  log('已載入 9 筆虛構報名資料（正取名額 4）。'); render();
}
$('assign').onclick = () => {
  const ok = kids.filter(k => k.grade >= COURSE.minGrade);
  kids.filter(k => k.grade < COURSE.minGrade).forEach(k => { k.status = '未錄取'; log(k.name + ' 年級未達門檻 → 未錄取'); });
  ok.sort((a, b) => (b.school === COURSE.school) - (a.school === COURSE.school) || (b.district === COURSE.district) - (a.district === COURSE.district) || a.time.localeCompare(b.time));
  ok.forEach((k, i) => { k.rank = i + 1; k.status = i < COURSE.quota ? '正取' : '備取'; });
  assigned = true;
  log('依「地點學校 → 優先區域 → 報名時間」排序：正取 ' + COURSE.quota + ' 人、備取 ' + (ok.length - COURSE.quota) + ' 人。');
  mail('錄取', ok[0]); render();
};
$('cancel').onclick = () => {
  const k = kids.find(x => x.name === $('cancelSel').value);
  if (!k) return;
  k.status = '取消'; log('家長取消：' + k.name + '（已寫入取消紀錄）');
  promoteNext(); render();
};
$('yes').onclick = () => { const k = kids.find(x => x.status === '遞補待確認'); k.status = '遞補正取'; log(k.name + ' 回覆願意 → 遞補正取，已產生報到通知。'); mail('報到', k); render(); };
$('no').onclick = () => { const k = kids.find(x => x.status === '遞補待確認'); k.status = '放棄'; log(k.name + ' 回覆放棄 → 繼續遞補下一位。'); promoteNext(); render(); };
$('reset').onclick = reset;
reset();

/* ---------- 逐檔複製 ---------- */
const FILES = ['appsscript.json','Code.js','Menu.js','Config.js','ConfigService.js','Utils.js','SheetService.js','ImportService.js','ValidationService.js','PriorityService.js','AdmissionService.js','CancelService.js','FormService.js','ResponseSheetService.js','EmailService.js','ExportService.js','TestService.js','SampleData.js','VersionService.js'];
$('file').innerHTML = FILES.map(f => '<option>' + f + '</option>').join('');
async function loadFile(){
  const f = $('file').value; $('code').textContent = '載入中…';
  try { $('code').textContent = await getText('src/' + f); }
  catch(e) { $('code').textContent = '無法載入，請到 GitHub 的 src/' + f + ' 查看。'; }
  $('copyfile').textContent = '複製整份檔案';
}
$('file').onchange = loadFile;
$('copyfile').onclick = () => copyText($('copyfile'), $('code').textContent);
loadFile();
