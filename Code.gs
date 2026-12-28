// Project Settings > Script properties ထဲမှာ ထည့်ပါ:
// BOT_TOKEN, ADMIN_IDS (ဥပမာ 111,222), WEBAPP_URL (index.html link), EXEC_URL (/exec link), SECRET
const P = k => PropertiesService.getScriptProperties().getProperty(k);
const HEAD = {
  Products: ['id','name','price','desc','image','active','cat'],
  Orders: ['id','date','userId','name','items','total','status','photo'],
  Settings: ['shop','payment','cats'],
  Messages: ['id','chatId','sender','name','text','date','type','fileId','username','photoUrl','read']
};

// တစ်ကြိမ် Run ပါ
function setup() {
  const ss = SpreadsheetApp.getActive();
  Object.keys(HEAD).forEach(n => {
    const s = ss.getSheetByName(n) || ss.insertSheet(n);
    if (!s.getLastRow()) s.appendRow(HEAD[n]);
  });
  const ps = ss.getSheetByName('Products');
  if (ps.getLastRow() < 2) [['P1','ChatGPT',18000,'Plan A - 1 လ','',false,'AI Tools'], ['P2','ChatGPT',60000,'Plan B - 1 လ','',false,'AI Tools'], ['P3','Gemini',20000,'Plan A - 1 လ','',false,'AI Tools'], ['P4','Gemini',50000,'Plan B - 3 လ','',false,'AI Tools'], ['P5','CapCut',15000,'Pro - 1 လ','',false,'Editing'], ['P6','CapCut',120000,'Pro - 12 လ','',false,'Editing']].forEach(r => ps.appendRow(r));
  // migrate Messages header for existing sheets
  const ms = ss.getSheetByName('Messages');
  if (ms) {
    const hdr = ms.getRange(1, 1, 1, Math.max(1, ms.getLastColumn())).getValues()[0].map(String);
    HEAD.Messages.forEach((h, i) => { if (hdr[i] !== h) ms.getRange(1, i + 1).setValue(h); });
  }
  const s = ss.getSheetByName('Settings');
  if (s.getLastRow() < 2) s.appendRow(['Digital Saw', '', '']);
}
// Deploy ပြီးမှ တစ်ကြိမ် Run ပါ
function setWebhook() {
  tg('setWebhook', { url: P('EXEC_URL') + '?s=' + encodeURIComponent(P('SECRET')), drop_pending_updates: true });
}

const sheet = n => SpreadsheetApp.getActive().getSheetByName(n);
function rows(n) {
  const v = sheet(n).getDataRange().getValues(), h = v.shift();
  return v.map((r, i) => h.reduce((o, k, j) => (o[k] = r[j], o), { _row: i + 2 }));
}
const safe = v => typeof v === 'string' && /^[=+\-@]/.test(v) ? "'" + v : v;
const write = (n, row, o) => sheet(n).getRange(row, 1, 1, HEAD[n].length).setValues([HEAD[n].map(k => safe(o[k] === undefined ? '' : o[k]))]);
const html = s => String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
const admins = () => String(P('ADMIN_IDS') || '').split(',').map(s => s.trim()).filter(Boolean);
const json = o => ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);

function tg(method, data) {
  return UrlFetchApp.fetch('https://api.telegram.org/bot' + P('BOT_TOKEN') + '/' + method, {
    method: 'post', contentType: 'application/json', payload: JSON.stringify(data), muteHttpExceptions: true
  });
}
function sendText(chatId, text) {
  const r = JSON.parse(tg('sendMessage', {chat_id: chatId, text}).getContentText());
  if (!r.ok) throw new Error(r.description || 'Telegram စာပို့မရပါ');
  logMessage(chatId, 'bot', 'Digital Saw Bot', text, 'text', '');
  return r;
}
function sendAdminText(chatId, text) {
  const r = JSON.parse(tg('sendMessage', {chat_id: chatId, text}).getContentText());
  if (!r.ok) throw new Error(r.description || 'Telegram စာပို့မရပါ');
  logMessage(chatId, 'admin', 'Admin', text, 'text', '');
  return r;
}
function notifyAdmins(text) {
  admins().forEach(a => tg('sendMessage', {chat_id: a, text,
    reply_markup: {inline_keyboard: [[{text: '💬 Chat ဖွင့်မယ်', web_app: {url: P('WEBAPP_URL')}}]]}}));
}
function logMessage(chatId, sender, name, text, type, fileId, username, photoUrl) {
  const s = sheet('Messages');
  if (!s) return;
  write('Messages', s.getLastRow() + 1, {
    id: 'M' + Date.now() + Math.floor(Math.random() * 100000), chatId: String(chatId), sender,
    name: name || '', text: text || '', date: new Date(), type: type || 'text', fileId: fileId || '',
    username: username || '', photoUrl: photoUrl || '', read: sender === 'customer' ? false : true
  });
}
function custInfo(m) {
  const f = (m && m.from) || {};
  const name = [f.first_name, f.last_name].filter(Boolean).join(' ') || String((m && m.chat && m.chat.id) || '');
  return {name: name, username: f.username || '', chatId: m && m.chat ? String(m.chat.id) : String(f.id || '')};
}
function profilePhotoUrl(userId) {
  const cache = CacheService.getScriptCache();
  const key = 'pp' + userId;
  const cached = cache.get(key);
  if (cached !== null) return cached;
  let url = '';
  try {
    const r = JSON.parse(tg('getUserProfilePhotos', {user_id: String(userId), limit: 1}).getContentText() || '{}');
    if (r.ok && r.result && r.result.photos && r.result.photos.length) {
      const fileId = r.result.photos[0][0].file_id;
      const fr = JSON.parse(tg('getFile', {file_id: fileId}).getContentText() || '{}');
      if (fr.ok && fr.result && fr.result.file_path) url = 'https://api.telegram.org/file/bot' + P('BOT_TOKEN') + '/' + fr.result.file_path;
    }
  } catch (e) { Logger.log('profilePhotoUrl: ' + e.message); }
  cache.put(key, url, 3600);
  return url;
}
function announceNewMessage(chatId, name, username, text) {
  const who = name + (username ? ' (@' + username + ')' : '');
  notifyAdmins('🔔 စာအသစ်ဝင်ပါပြီ\n👤 ' + who + '\n🆔 ' + chatId + '\n💬 ' + text);
}
function chatSummaries() {
  const out = {};
  rows('Messages').forEach(m => {
    const id = String(m.chatId || ''); if (!id) return;
    const old = out[id];
    const isCust = m.sender === 'customer';
    const custName = (isCust && m.name) ? m.name : (old ? old.name : '');
    const custUser = (isCust && m.username) ? String(m.username) : (old ? old.username : '');
    const custPhoto = (isCust && m.photoUrl) ? String(m.photoUrl) : (old ? old.photoUrl : '');
    const isUnread = isCust && (m.read === false || m.read === 'false' || m.read === '');
    if (!old || new Date(m.date).getTime() > new Date(old.date).getTime()) out[id] = {
      chatId: id, name: custName || m.name || id, username: custUser, photoUrl: custPhoto,
      lastText: m.text || (m.type === 'photo' ? '📷 ပုံ' : ''), date: m.date, unread: (old ? old.unread : 0) + (isUnread ? 1 : 0)
    }
    else {
      if (custName && (!old.name || old.name === old.chatId)) old.name = custName;
      if (custUser) old.username = custUser;
      if (custPhoto) old.photoUrl = custPhoto;
      if (isUnread) old.unread = (old.unread || 0) + 1;
    }
  });
  return Object.values(out).sort((a, b) => new Date(b.date) - new Date(a.date));
}
function verify(initData) {
  const q = {};
  String(initData || '').split('&').forEach(p => {
    const i = p.indexOf('='); if (i < 0) return;
    q[p.slice(0, i)] = decodeURIComponent(p.slice(i + 1));
  });
  const check = Object.keys(q).filter(k => k !== 'hash').sort().map(k => k + '=' + q[k]).join('\n');
  const key = Utilities.computeHmacSha256Signature(P('BOT_TOKEN'), 'WebAppData');
  const hex = Utilities.computeHmacSha256Signature(Utilities.newBlob(check).getBytes(), key)
    .map(b => ('0' + (b & 255).toString(16)).slice(-2)).join('');
  if (hex !== q.hash || !q.auth_date || Date.now() / 1000 - Number(q.auth_date) > 86400) throw new Error('Telegram ထဲကနေ ဆိုင်ကို ပြန်ဖွင့်ပါ');
  return JSON.parse(q.user);
}

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  if (body.update_id) {
    if (e.parameter.s === P('SECRET')) onUpdate(body);
    return HtmlService.createHtmlOutput('ok');
  }
  const READONLY = ['load', 'loadChats', 'loadOrders', 'getChat'];
  if (READONLY.indexOf(body.action) > -1) {
    try { return json({ok: true, data: api(body)}); }
    catch (err) { return json({ok: false, error: err.message}); }
  }
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); return json({ok: true, data: api(body)}); }
  catch (err) { return json({ok: false, error: err.message}); }
  finally { lock.releaseLock(); }
}

function api(b) {
  const user = verify(b.initData), isAdmin = admins().includes(String(user.id));
  if (b.action === 'load') {
    const products = rows('Products').filter(p => p.id && (isAdmin || p.active === true));
    const set = rows('Settings')[0] || {};
    return {isAdmin, products, shop: set.shop, payment: set.payment, cats: set.cats, poster: !!P('PAYMENT_PHOTO'), orders: [], chats: []};
  }
  if (b.action === 'loadOrders') {
    if (!isAdmin) throw new Error('Admin မဟုတ်ပါ');
    return rows('Orders').slice(-50).reverse();
  }
  if (b.action === 'loadChats') {
    if (!isAdmin) throw new Error('Admin မဟုတ်ပါ');
    return chatSummaries();
  }
  if (b.action === 'markRead') {
    if (!isAdmin) throw new Error('Admin မဟုတ်ပါ');
    const cid = String(b.chatId || '');
    if (cid) {
      const sh = sheet('Messages');
      const all = rows('Messages').filter(m => String(m.chatId) === cid && m.sender === 'customer' && !(m.read === true || m.read === 'true'));
      if (all.length) {
        const readCol = HEAD.Messages.indexOf('read') + 1;
        const vals = all.map(() => [true]);
        // group contiguous rows when possible; fallback per-row range writes in one setValues per row is still batched by sheet API
        all.forEach(m => sh.getRange(m._row, readCol).setValue(true));
      }
    }
    return {marked: true};
  }
  if (b.action === 'getChat') {
    if (!isAdmin) throw new Error('Admin မဟုတ်ပါ');
    return rows('Messages').filter(m => String(m.chatId) === String(b.chatId)).slice(-200);
  }
  if (b.action === 'sendMessage') {
    if (!isAdmin) throw new Error('Admin မဟုတ်ပါ');
    const text = String(b.text || '').trim();
    if (!text || !b.chatId) throw new Error('စာရေးပါ');
    const msg = sendAdminText(String(b.chatId), text);
    return {sent: true, messageId: (msg && msg.result && msg.result.message_id) || null};
  }
  if (b.action === 'order') {
    const all = rows('Products'); let total = 0;
    const seenIds = {};
    const items = (b.items || []).filter(i => i && i.id && !seenIds[i.id] && (seenIds[i.id] = true)).map(i => { const p = all.find(x => x.id === i.id && x.active === true);
      if (!p) throw new Error('Product မရနိုင်တော့ပါ');
      total += p.price; return p.name + ' (' + p.desc + ') x1';
    }).join(', ');
    if (!items) throw new Error('ဈေးခြင်း ဗလာဖြစ်နေပါတယ်');
    const id = 'O' + Date.now();
    write('Orders', sheet('Orders').getLastRow() + 1, {id, date: new Date(), userId: user.id, name: user.first_name, items, total, status: 'ငွေစောင့်'});
    const pay = html(rows('Settings')[0].payment).replace(/\d[\d ]{5,}\d/g, '<code>$&</code>');
    const en = b.lang === 'en', poster = P('PAYMENT_PHOTO');
    if (poster) tg('sendPhoto', {chat_id: user.id, photo: poster});
    const msg = `🧾 Order ${id}\n${html(items)}\n\n💰 ${en ? 'Amount' : 'လွှဲရမည့်ငွေ'}: <b>${total} Ks</b>\n\n🏦 ${en ? 'Pay to' : 'လွှဲရမည့်အကောင့်'}\n${pay}\n\n${en ? 'Tap a number to copy it. After paying, send the screenshot here.' : 'နံပါတ်ကို နှိပ်ရင် copy ကူးပြီးသား ဖြစ်ပါမယ်။ ငွေလွှဲပြီး screenshot ကို ဒီ chat ထဲ ပို့ပေးပါ။'}`;
    tg('sendMessage', {chat_id: user.id, parse_mode: 'HTML', text: msg});
    logMessage(user.id, 'bot', 'Digital Saw Bot', msg, 'text', '');
    return id;
  }
  if (!isAdmin) throw new Error('Admin မဟုတ်ပါ');
  if (b.action === 'createProduct') {
    const name = String(b.name || '').trim();
    if (!name) throw new Error('Product နာမည်နဲ့ ဈေးနှုန်း ဖြည့်ပါ');
    const existing = rows('Products').find(x => x.name === name);
    if (existing) { write('Products', existing._row, {...existing, cat: b.cat !== undefined ? b.cat : existing.cat, image: b.image !== undefined ? b.image : existing.image}); return {created: false, name: name}; }
    const o = {id: 'P' + Date.now() + Math.floor(Math.random() * 900), name: name, price: 0, desc: '', image: b.image || '', active: b.active !== false, cat: b.cat || ''};
    write('Products', sheet('Products').getLastRow() + 1, o);
    return {created: true, name: name};
  }
  if (b.action === 'bulkSave') {
    const name = String(b.name || '').trim();
    const plans = (b.plans || []).map(x => ({desc: String(x.desc || '').trim(), price: Number(x.price)})).filter(x => x.desc || x.price > 0);
    if (!name) throw new Error('Product နာမည်နဲ့ ဈေးနှုန်း ဖြည့်ပါ');
    if (!plans.length) throw new Error('Plan တစ်ခု အနည်းဆုံး ထည့်ပါ');
    if (plans.some(x => !x.desc || !(x.price > 0))) throw new Error('Plan နာမည်နဲ့ ဈေးနှုန်း အပြည့်ဖြည့်ပါ');
    const seen = new Set();
    plans.forEach(x => { const k = x.desc.toLowerCase(); if (seen.has(k)) throw new Error('Plan နာမည် ထပ်နေပါတယ်: ' + x.desc); seen.add(k); });
    const renameFrom = String(b.renameFrom || '').trim();
    if (renameFrom && renameFrom !== name) rows('Products').filter(x => x.name === renameFrom).forEach(x => write('Products', x._row, {...x, name, cat: b.cat || x.cat, image: b.image !== undefined ? b.image : x.image}));
    const s = sheet('Products'), start = s.getLastRow() + 1;
    const stamp = Date.now();
    const newRows = plans.map((x, i) => { const o = {id: 'P' + stamp + i + Math.floor(Math.random() * 900), name, price: x.price, desc: x.desc, image: b.image || '', active: b.active !== false, cat: b.cat || ''}; return HEAD.Products.map(k => safe(o[k] === undefined ? '' : o[k])); });
    s.getRange(start, 1, newRows.length, HEAD.Products.length).setValues(newRows);
    // Remove empty-desc placeholder shell rows (price 0/1) for this product so they never show as a fake 1 Ks plan.
    rows('Products').filter(x => x.name === name && !String(x.desc || '').trim()).sort((a,b)=>b._row-a._row).forEach(x => sheet('Products').deleteRow(x._row));
    SpreadsheetApp.flush();
    return {created: newRows.length, name};
  }
  if (b.action === 'saveProduct') { const p = b.product, old = rows('Products').find(x => x.id === p.id); p.id = old ? old.id : 'P' + Date.now() + Math.floor(Math.random() * 900); p.name = String(p.name || '').trim(); p.desc = String(p.desc || '').trim(); p.price = Number(p.price); if (!p.name || !(p.price > 0)) throw new Error('နာမည်နဲ့ ဈေးနှုန်း ဖြည့်ပါ'); write('Products', old ? old._row : sheet('Products').getLastRow() + 1, p); }
  if (b.action === 'deleteProduct') { const p = rows('Products').find(x => x.id === b.id); if (p) { sheet('Products').deleteRow(p._row); SpreadsheetApp.flush(); } const left = rows('Products').some(x => x.id === b.id); return {deleted: !left, id: b.id}; }
  if (b.action === 'deleteProductGroup') { const name = String(b.name || ''); const targets = rows('Products').filter(x => x.name === name).sort((a,b)=>b._row-a._row); targets.forEach(x => sheet('Products').deleteRow(x._row)); if (targets.length) SpreadsheetApp.flush(); const left = rows('Products').filter(x => x.name === name).length; return {deleted: targets.length - left, remaining: left, name: name}; }
  if (b.action === 'saveSettings') write('Settings', 2, {...rows('Settings')[0], shop: b.shop, payment: b.payment});
  if (b.action === 'setPoster') { const photo = Utilities.newBlob(Utilities.base64Decode(b.data), 'image/jpeg', 'payment.jpg'); const r = JSON.parse(UrlFetchApp.fetch('https://api.telegram.org/bot' + P('BOT_TOKEN') + '/sendPhoto', {method: 'post', muteHttpExceptions: true, payload: {chat_id: String(user.id), caption: '✅ Payment ပုံ အသစ် သိမ်းပြီးပါပြီ', photo}}).getContentText()); if (!r.ok) throw new Error('ပုံ သိမ်းမရပါ: ' + r.description); PropertiesService.getScriptProperties().setProperty('PAYMENT_PHOTO', r.result.photo.pop().file_id); }
  if (b.action === 'saveCat') { const set = rows('Settings')[0], products = rows('Products'); let list = [...new Set([...String(set.cats || '').split('\n'), ...products.map(p => p.cat)].filter(Boolean))]; list = b.old ? list.map(c => c === b.old ? b.name : c) : list.concat(b.name); write('Settings', 2, {...set, cats: [...new Set(list.filter(Boolean))].join('\n')}); products.filter(p => b.old && p.cat === b.old).forEach(p => write('Products', p._row, {...p, cat: b.name})); }
  if (b.action === 'setStatus') setStatus(b.id, b.ok);
  return true;
}

function setStatus(id, ok) {
  const o = rows('Orders').find(x => x.id === id); if (!o || o.status === 'အတည်ပြုပြီး' || o.status === 'ပယ်ဖျက်') return;
  o.status = ok ? 'အတည်ပြုပြီး' : 'ပယ်ဖျက်'; write('Orders', o._row, o);
  const text = ok ? `✅ Order ${id} အတည်ပြုပြီးပါပြီ။ Product ကို admin က ပို့ပေးပါမယ်။` : `❌ Order ${id} ကို ပယ်ဖျက်လိုက်ပါတယ်။ အသေးစိတ် admin ကို မေးပါ။`;
  sendText(o.userId, text);
}


function sendShopButton(chatId, text) {
  const url = String(P('WEBAPP_URL') || '').trim();
  const isAdminChat = admins().indexOf(String(chatId)) > -1;
  // 1) Inline web_app button
  if (url && url.indexOf('https://') === 0) {
    let r = {};
    try { r = JSON.parse(tg('sendMessage', {chat_id: chatId, text: text, reply_markup: {inline_keyboard: [[{text: '🛍 ဆိုင်ဖွင့်မယ်', web_app: {url: url}}]]}}).getContentText() || '{}'); } catch (e) { r = {description: String(e)}; }
    if (r.ok) return r;
    Logger.log('inline web_app failed: ' + JSON.stringify(r) + ' url=' + url);
    // 2) Reply-keyboard web_app button (fallback)
    let r2 = {};
    try { r2 = JSON.parse(tg('sendMessage', {chat_id: chatId, text: text, reply_markup: {keyboard: [[{text: '🛍 ဆိုင်ဖွင့်မယ်', web_app: {url: url}}]], resize_keyboard: true, one_time_keyboard: true}}).getContentText() || '{}'); } catch (e) { r2 = {description: String(e)}; }
    if (r2.ok) return r2;
    Logger.log('reply-keyboard web_app failed: ' + JSON.stringify(r2));
    const errText = '⚠️ ဆိုင်ခလုတ် မပေါ်ရခြင်း အကြောင်း:\n' + (r.description || r2.description || 'unknown') + '\nWEBAPP_URL=' + url;
    return tg('sendMessage', {chat_id: chatId, text: isAdminChat ? (text + '\n\n' + errText) : text});
  }
  const noUrlText = isAdminChat ? (text + '\n\n⚠️ WEBAPP_URL မရှိပါ / https:// နဲ့ မစပါ။\nScript Properties မှာ WEBAPP_URL ကို စစ်ပါ။\nလက်ရှိ တန်ဖိုး=[' + url + ']') : text;
  return tg('sendMessage', {chat_id: chatId, text: noUrlText});
}
function testWebApp() {
  const ids = admins();
  if (!ids.length) { Logger.log('ADMIN_IDS မရှိပါ'); return; }
  const url = String(P('WEBAPP_URL') || '').trim();
  Logger.log('testWebApp url=[' + url + '] len=' + url.length);
  const r = JSON.parse(tg('sendMessage', {chat_id: ids[0], text: '🧪 Test: ဆိုင်ခလုတ် စမ်းသပ်မှု', reply_markup: {inline_keyboard: [[{text: '🛍 ဆိုင်ဖွင့်မယ်', web_app: {url: url}}]]}}).getContentText() || '{}');
  Logger.log('testWebApp result: ' + JSON.stringify(r));
}
function checkBot() {
  const info = JSON.parse(tg('getWebhookInfo', {}).getContentText() || '{}');
  Logger.log('WEBHOOK: ' + JSON.stringify(info.result || info));
  Logger.log('WEBAPP_URL=' + (P('WEBAPP_URL') || '(မရှိပါ)'));
  Logger.log('EXEC_URL=' + (P('EXEC_URL') || '(မရှိပါ)'));
  Logger.log('SECRET set=' + !!P('SECRET') + ' BOT_TOKEN set=' + !!P('BOT_TOKEN') + ' ADMIN_IDS=' + (P('ADMIN_IDS') || ''));
}
function doGet(e) {
  return json({ok: true, time: new Date().toISOString(), botTokenSet: !!P('BOT_TOKEN'), secretSet: !!P('SECRET'), webappUrl: P('WEBAPP_URL') || '', execUrlSet: !!P('EXEC_URL')});
}

function onUpdate(u) {
  try { onUpdateInner(u); } catch (err) {
    try { const cid = u && u.message && u.message.chat && u.message.chat.id; if (cid) tg('sendMessage', {chat_id: cid, text: '⚠️ Bot error: ' + err.message}); } catch (e2) {}
  }
}
function onUpdateInner(u) {
  const cache = CacheService.getScriptCache(); if (cache.get('u' + u.update_id)) return; cache.put('u' + u.update_id, '1', 21600);
  const c = u.callback_query;
  if (c) { if (admins().includes(String(c.from.id))) { const [a, id] = c.data.split(':'); setStatus(id, a === 'y'); } return tg('answerCallbackQuery', {callback_query_id: c.id, text: 'ပြီးပါပြီ'}); }
  const m = u.message; if (!m || m.chat.type !== 'private') return;
  const isAdmin = admins().includes(String(m.from.id));
  if (m.photo && m.caption === '/setpayment' && isAdmin) { PropertiesService.getScriptProperties().setProperty('PAYMENT_PHOTO', m.photo[m.photo.length - 1].file_id); return sendText(m.chat.id, '✅ Payment ပုံ သိမ်းပြီးပါပြီ။'); }
  if (m.text && /^\/start(?:\s|$)/.test(m.text) && !isAdmin) {
    const ci = custInfo(m); const ph = profilePhotoUrl(m.chat.id);
    logMessage(m.chat.id, 'customer', ci.name, m.text, 'text', '', ci.username, ph);
    announceNewMessage(m.chat.id, ci.name, ci.username, m.text);
    const welcome = 'မင်္ဂလာပါ 👋 အောက်က ခလုတ်ကို နှိပ်ပြီး ဈေးဝယ်နိုင်ပါတယ်။';
    logMessage(m.chat.id, 'bot', 'Digital Saw Bot', welcome, 'text', '');
    return sendShopButton(m.chat.id, welcome);
  }
  if (m.photo) {
    const ci = custInfo(m); const ph = profilePhotoUrl(m.chat.id);
    logMessage(m.chat.id, 'customer', ci.name, '📷 Payment screenshot', 'photo', m.photo[m.photo.length - 1].file_id, ci.username, ph);
    notifyAdmins('🔔 Payment screenshot အသစ်ဝင်ပါပြီ\n👤 ' + ci.name + (ci.username ? ' (@' + ci.username + ')' : '') + '\n🆔 ' + m.chat.id);
    const o = rows('Orders').reverse().find(x => String(x.userId) === String(m.from.id) && x.status === 'ငွေစောင့်');
    if (!o) return sendText(m.chat.id, 'စောင့်ဆိုင်းနေတဲ့ order မရှိပါ။');
    const photo = m.photo[m.photo.length - 1].file_id; o.photo = photo; o.status = 'စစ်ဆေးရန်'; write('Orders', o._row, o);
    admins().forEach(a => tg('sendPhoto', {chat_id: a, photo, caption: `${o.id}\n${o.name} (ID ${o.userId})\n${o.items}\n${o.total} Ks`, reply_markup: {inline_keyboard: [[{text: '✅ အတည်ပြု', callback_data: 'y:' + o.id}, {text: '❌ ပယ်ဖျက်', callback_data: 'n:' + o.id}]]}}));
    return sendText(m.chat.id, 'Screenshot ရပါပြီ။ စစ်ဆေးပြီး အကြောင်းပြန်ပါမယ်။');
  }
  if (m.text && !isAdmin) {
    const ci = custInfo(m); const ph = profilePhotoUrl(m.chat.id);
    logMessage(m.chat.id, 'customer', ci.name, m.text, 'text', '', ci.username, ph);
    announceNewMessage(m.chat.id, ci.name, ci.username, m.text);
    return sendText(m.chat.id, 'မင်္ဂလာပါ 👋 သင့်စာကို ရရှိပါပြီ။ Admin က မကြာခင် ပြန်ကြားပေးပါမယ်။');
  }
  if (m.text && /^\/start(?:\s|$)/.test(m.text) && isAdmin) {
    return sendShopButton(m.chat.id, 'မင်္ဂလာပါ 👋 Admin အဖြစ် ဝင်ရောက်လာပါတယ်။ အောက်က ခလုတ်ကို နှိပ်ပြီး ဆိုင်ဖွင့်ပါ။');
  }
  if (m.text && isAdmin) return;
  if (!isAdmin) {
    const welcome = 'မင်္ဂလာပါ 👋 အောက်က ခလုတ်ကို နှိပ်ပြီး ဈေးဝယ်နိုင်ပါတယ်။';
    logMessage(m.chat.id, 'bot', 'Digital Saw Bot', welcome, 'text', '');
    sendShopButton(m.chat.id, welcome);
  }
}
