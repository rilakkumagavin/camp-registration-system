const M = require('./mock.js');
const { ctx, LOG } = M;
const run = (label, code) => {
  const uiBefore = LOG.ui.length, mailBefore = LOG.mails.length;
  try { const r = ctx.__r = undefined; const v = require('vm').runInContext(code, ctx); const ui = LOG.ui.slice(uiBefore).join(' / ').slice(0, 300); console.log('PASS', label, v !== undefined ? JSON.stringify(v).slice(0, 200) : '', ui ? '｜UI: ' + ui : '', LOG.mails.length > mailBefore ? `｜寄信 ${LOG.mails.length - mailBefore} 封` : ''); return v; }
  catch (e) { console.log('FAIL', label, '→', e.message.split('\n')[0]); return undefined; }
};
const sh = n => M.ACTIVE.getSheetByName(n);
const table = n => { const s = sh(n); return s ? s.getDataRange().getValues() : null; };
const col = (n, h) => { const t = table(n); const i = t[0].indexOf(h); return t.slice(1).map(r => r[i]); };
global.run = run; global.sh = sh; global.table = table; global.col = col; global.M = M;
require(process.argv[3])();
