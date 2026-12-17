/* ===== アカウントのメニュー・ブラウザの「戻る」・レッスンの検索・領収書（2026-12-12 使い勝手の精査） =====
   - ヘッダーの人のアイコンから、メールアドレスの確認・パスワードの変更・領収書・ログアウトなどを開く（L4・V4・V5）
   - 学習画面の移動を履歴に積み、ブラウザの「戻る」で前の画面に戻す。URL は #learn/lesson12 の形（L1・L2）
   - レッスン本文の検索（X4）。用語とレッスン名はその場で、本文は Worker で探す
   - 法人の管理者・運営の入口を目次の先頭に出す（M2・O1） */

// ---- 法人の管理者か（進捗を見られる申込が1件以上ある） ----
function isCorpManager(){ return Array.isArray(_corpApps) && _corpApps.length > 0; }

// ---- 小さな知らせ（数秒で消える） ----
function aslToast(text, isError){
  let el = document.getElementById('asl-toast');
  if(!el){
    el = document.createElement('div');
    el.id = 'asl-toast';
    el.setAttribute('role', 'status');
    el.setAttribute('aria-live', 'polite');
    document.body.appendChild(el);
  }
  el.textContent = text;
  el.className = isError ? 'is-error show' : 'show';
  clearTimeout(aslToast._t);
  aslToast._t = setTimeout(() => { el.className = ''; }, 6000);
}

// ---- 画面いっぱいの小窓（検索・領収書） ----
function aslDialog(id, title, bodyHtml){
  let ov = document.getElementById(id);
  if(!ov){
    ov = document.createElement('div');
    ov.id = id;
    ov.className = 'asl-dlg-overlay';
    ov.setAttribute('role', 'dialog');
    ov.setAttribute('aria-modal', 'true');
    ov.addEventListener('click', e => { if(e.target === ov || e.target.closest('[data-dlg-close]')) ov.hidden = true; });
    document.body.appendChild(ov);
  }
  ov.innerHTML = `<div class="asl-dlg"><button type="button" class="asl-dlg-close" data-dlg-close aria-label="閉じる">✕</button><h2 class="asl-dlg-title">${escHtml(title)}</h2>${bodyHtml}</div>`;
  ov.hidden = false;
  return ov;
}
document.addEventListener('keydown', e => {
  if(e.key !== 'Escape') return;
  document.querySelectorAll('.asl-dlg-overlay').forEach(o => { o.hidden = true; });
  closeAcctMenu();
  if(window.innerWidth <= 860) closeSbDrawer();
});

/* ---------- アカウントのメニュー ---------- */
function acctItems(){
  const items = [];
  if(isCorpManager()) items.push(['corp', '受講者の進捗（管理者用）']);
  if(typeof isAdminUser === 'function' && isAdminUser()) items.push(['admin', '運営の画面']);
  if(isPaidPlan(currentUserPlan || 'free')) items.push(['search', 'レッスンを探す']);
  else if(!isCorpManager()) items.push(['plans', '料金プランを見る']);
  items.push(['receipt', '領収書・請求書']);
  items.push(['password', 'パスワードを変える']);
  items.push(['contact', 'メールアドレスの変更・退会・お問い合わせ']);
  items.push(['guide', '使い方ガイド']);
  items.push(['logout', 'ログアウト']);
  return items;
}
function renderAcctMenu(){
  const m = document.getElementById('acct-menu');
  if(!m || !currentUser) return;
  const plan = currentUserPlan || 'free';
  const planName = isPaidPlan(plan) ? (COURSE.planNames[planKey(plan)] || COURSE.planNames[plan] || plan)
    : isCorpManager() ? '法人の管理者（受講プランなし）' : '受講プランなし';
  m.innerHTML = `<div class="acct-head"><div class="acct-email">${escHtml(currentUser.email || '')}</div><div class="acct-plan">${escHtml(planName)}</div></div>`
    + acctItems().map(([k, label]) => `<button type="button" role="menuitem" class="acct-item${k === 'logout' ? ' acct-logout' : ''}" data-acct="${k}">${escHtml(label)}</button>`).join('');
}
function toggleAcctMenu(){
  const m = document.getElementById('acct-menu');
  if(!m) return;
  if(m.hidden){ renderAcctMenu(); m.hidden = false; document.getElementById('nav-account')?.setAttribute('aria-expanded', 'true'); m.querySelector('button')?.focus(); }
  else closeAcctMenu();
}
function closeAcctMenu(){
  const m = document.getElementById('acct-menu');
  if(m && !m.hidden){
    const had = m.contains(document.activeElement);
    m.hidden = true;
    const b = document.getElementById('nav-account');
    b?.setAttribute('aria-expanded', 'false');
    if(had) b?.focus();
  }
}
document.addEventListener('click', e => {
  const it = e.target.closest && e.target.closest('[data-acct]');
  if(it){
    closeAcctMenu();
    const k = it.dataset.acct;
    if(k === 'corp') openCorpProgress();
    else if(k === 'admin') openAdminArea();
    else if(k === 'search') openLessonSearch();
    else if(k === 'plans') showPlans();
    else if(k === 'receipt') openReceipts();
    else if(k === 'password') acctChangePassword();
    else if(k === 'contact') openLegalModal('contact');
    else if(k === 'guide') window.openGuideModal();
    else if(k === 'logout') signOut();
    return;
  }
  // メニューの外を押したら閉じる
  if(!e.target.closest('#acct-menu') && !e.target.closest('#nav-account')) closeAcctMenu();
});

// パスワードの変更：本人のメールに設定のリンクを送る（いまのパスワードを知らない人に変えられないように）
async function acctChangePassword(){
  if(!currentUser || !_supabase) return;
  if(!confirm(`${currentUser.email} に、パスワードを決め直すためのメールを送ります。\nメールのボタンから新しいパスワードを決めてください（いまのパスワードは、決め直すまで使えます）。`)) return;
  const { error } = await _supabase.auth.resetPasswordForEmail(currentUser.email, { redirectTo: 'https://ai-security-lab.com/reset-password.html' });
  if(error) aslToast('メールを送れませんでした。時間をおいてお試しください。', true);
  else aslToast(`${currentUser.email} にメールを送りました。メールのボタンから新しいパスワードを決めてください。`);
}

// 運営の画面（受講実績レポートのタブの下にある）を開く
function openAdminArea(){
  if(!isAdminUser()) return;
  window.switchTab('records');
  setTimeout(() => {
    const sec = document.getElementById('admin-dashboard');
    if(sec) sec.scrollIntoView({ behavior: 'smooth', block: 'start' });
    if(!_corpAdminRows.length) loadCorpApplications();
  }, 150);
}

/* ---------- 目次の先頭：管理者・運営の入口 ---------- */
function renderSpecialRows(){
  const list = document.getElementById('sb-lesson-list');
  if(!list || !currentUser) return;
  list.querySelector('[data-special]')?.remove();
  const rows = [];
  if(isCorpManager()) rows.push(`<div class="sb-row sb-row-special" tabindex="0" role="button" onclick="openCorpProgress();closeSbDrawer()"><div class="sb-row-dot"></div><span class="sb-row-num">${ic('users')}</span><span class="sb-row-title">受講者の進捗（管理者用）</span></div>`);
  if(isAdminUser()) rows.push(`<div class="sb-row sb-row-special" tabindex="0" role="button" onclick="openAdminArea();closeSbDrawer()"><div class="sb-row-dot"></div><span class="sb-row-num">${ic('tool')}</span><span class="sb-row-title">運営の画面</span></div>`);
  if(!rows.length) return;
  const div = document.createElement('div');
  div.setAttribute('data-special', '1');
  div.innerHTML = '<div class="sb-ch-label">' + (isAdminUser() ? '運営' : '法人のお申し込み') + '</div>' + rows.join('');
  list.prepend(div);
}

/* ---------- ブラウザの「戻る」・レッスンごとの URL ---------- */
const LEARN_HASH = /^#learn\/([a-z]+\d*)$/;
let _histFromPop = false;
function learnHashTab(){ const m = LEARN_HASH.exec(location.hash); return m ? m[1] : null; }
// switchTab のたびに呼ぶ。最初の1回は今の履歴を書き換え、2回目からは積む（「戻る」で前の画面へ）
function learnHistoryPush(name){
  if(_histFromPop || !currentUser) return;
  const h = '#learn/' + name;
  if(location.hash === h) return;
  try {
    const base = location.pathname + location.search;
    if(LEARN_HASH.test(location.hash)) history.pushState({ learn: name }, '', h);
    else {
      // 最初の移動：いま開いている画面を履歴に置いてから積む（「戻る」でサイトの外へ出ないように）
      const prev = ((document.querySelector('#learn-content-inner .tcon.active') || {}).id || '').replace(/^tab-/, '');
      if(prev && prev !== name){ history.replaceState({ learn: prev }, '', base + '#learn/' + prev); history.pushState({ learn: name }, '', base + h); }
      else history.replaceState({ learn: name }, '', base + h);
    }
  } catch(e){}
}
window.addEventListener('popstate', () => {
  const t = learnHashTab();
  if(!t || !currentUser) return;
  const cur = (document.querySelector('#learn-content-inner .tcon.active') || {}).id;
  if(cur === 'tab-' + t) return;
  _histFromPop = true;
  try { window.switchTab(t); } finally { _histFromPop = false; }
  const now = ((document.querySelector('#learn-content-inner .tcon.active') || {}).id || '').replace(/^tab-/, '');
  if(now && now !== t){ try { history.replaceState({ learn: now }, '', location.pathname + location.search + '#learn/' + now); } catch(e){} }
});
// ログインしていない人が #learn/… のリンクを開いたとき：無料のレッスンはそのまま、それ以外はログインを促す
window.addEventListener('load', () => {
  const t = learnHashTab();
  if(!t) return;
  setTimeout(() => {
    if(currentUser) return;
    if(typeof FREE_TABS !== 'undefined' && FREE_TABS.includes(t)) { try { window.switchTab(t); } catch(e){} return; }
    openAuthModal();
    setAuthMsg('', 'このページを開くには、ログインしてください。');
  }, 1500);
});

/* ---------- レッスンの検索 ---------- */
let _searchSeq = 0;
function openLessonSearch(q){
  const ov = aslDialog('lesson-search', 'レッスンを探す',
    `<input type="search" id="lesson-search-q" class="asl-search-input" placeholder="言葉を入れてください（例：学習オフ、個人情報、議事録）" maxlength="40" autocomplete="off">
     <div id="lesson-search-res" class="asl-search-res" aria-live="polite"><p class="asl-muted">2文字以上で探します。レッスン名・用語集・レッスン本文から探します。</p></div>`);
  const input = ov.querySelector('#lesson-search-q');
  let t = null;
  input.addEventListener('input', () => { clearTimeout(t); t = setTimeout(() => runLessonSearch(input.value), 350); });
  input.addEventListener('keydown', e => { if(e.key === 'Enter'){ clearTimeout(t); runLessonSearch(input.value); } });
  ov.querySelector('#lesson-search-res').addEventListener('click', e => {
    const b = e.target.closest('[data-go]');
    if(!b) return;
    ov.hidden = true;
    closeSbDrawer();
    window.switchTab(b.dataset.go);
    if(b.dataset.find) setTimeout(() => findInLesson(b.dataset.go, b.dataset.find), 600);
  });
  if(q){ input.value = q; runLessonSearch(q); }
  setTimeout(() => input.focus(), 30);
}
// 開いたレッスンの中で、探した言葉の最初の場所まで動かす
function findInLesson(tabId, q){
  const tcon = document.getElementById('tab-' + tabId);
  if(!tcon) return;
  const walker = document.createTreeWalker(tcon, NodeFilter.SHOW_TEXT);
  for(let n = walker.nextNode(); n; n = walker.nextNode()){
    if(n.nodeValue.includes(q)){ n.parentElement.scrollIntoView({ behavior: 'smooth', block: 'center' }); n.parentElement.classList.add('search-hit'); setTimeout(() => n.parentElement && n.parentElement.classList.remove('search-hit'), 3000); return; }
  }
}
function markQ(text, q){
  const s = escHtml(text), k = escHtml(q);
  return k ? s.split(k).join('<mark>' + k + '</mark>') : s;
}
async function runLessonSearch(raw){
  const q = String(raw || '').trim();
  const box = document.getElementById('lesson-search-res');
  if(!box) return;
  if(q.length < 2){ box.innerHTML = '<p class="asl-muted">2文字以上で探します。</p>'; return; }
  const seq = ++_searchSeq;
  const lower = q.toLowerCase();
  const titles = ALL_LESSONS_LIST.filter(id => (LESSON_LABELS[id] || '').toLowerCase().includes(lower) && tabDenyReason(id) === null);
  const terms = GLOSSARY.filter(t => [t.term, ...(t.aliases || [])].some(x => x.toLowerCase().includes(lower)) || (q.length >= 3 && (t.short || '').includes(q))).slice(0, 6);
  let html = '';
  if(titles.length) html += '<div class="asl-search-h">レッスン名</div>' + titles.map(id => `<button type="button" class="asl-search-item" data-go="${id}">${markQ(LESSON_LABELS[id] || id, q)}</button>`).join('');
  if(terms.length) html += '<div class="asl-search-h">用語集</div>' + terms.map(t => `<button type="button" class="asl-search-item" data-go="glossary"><strong>${markQ(t.term, q)}</strong><span>${markQ(t.short || '', q)}</span></button>`).join('');
  box.innerHTML = html + '<p class="asl-muted">本文を探しています…</p>';
  let body = '';
  if(isPaidPlan(currentUserPlan || 'free')){
    try {
      const r = await apiFetch('/api/search?q=' + encodeURIComponent(q), { method: 'GET' });
      const res = (r && r.results) || [];
      if(res.length) body = '<div class="asl-search-h">レッスンの本文</div>' + res.map(x => `<button type="button" class="asl-search-item" data-go="${escHtml(x.lessonId)}" data-find="${escHtml(q)}"><strong>${escHtml(LESSON_LABELS[x.lessonId] || x.title || x.lessonId)}</strong>${(x.snippets || []).map(s => `<span>${markQ(s, q)}</span>`).join('')}</button>`).join('');
    } catch(e){
      body = '<p class="asl-muted">本文を探せませんでした。' + escHtml(e.message || '') + '</p>';
    }
  }
  if(seq !== _searchSeq) return;   // 打ち直されたら古い結果は出さない
  box.innerHTML = (html + body) || '<p class="asl-muted">見つかりませんでした。別の言葉でお試しください。</p>';
}

/* ---------- 領収書・請求書 ---------- */
async function openReceipts(){
  const ov = aslDialog('receipts', '領収書・請求書', '<p class="asl-muted">読み込んでいます…</p>');
  const body = ov.querySelector('.asl-dlg');
  let rows = [];
  try { const d = (await apiFetch('/api/receipt', { method: 'GET' })) || {}; rows = (d.receipts || d.items || []).filter(r => /^https:\/\/(pay|invoice)\.stripe\.com\//.test(String(r.url || ''))); }
  catch(e){ body.insertAdjacentHTML('beforeend', `<p class="asl-muted">読み込めませんでした。${escHtml(e.message || '')}</p>`); body.querySelector('.asl-muted').remove(); return; }
  body.querySelector('.asl-muted').remove();
  const fmt = s => new Date(typeof s === 'number' ? s * 1000 : s).toLocaleDateString('ja-JP', { timeZone: 'Asia/Tokyo' });
  if(!rows.length){
    body.insertAdjacentHTML('beforeend', '<p class="asl-muted">このメールアドレスでのお支払いは見つかりませんでした。法人のお申し込みの請求書・領収書は、ご担当者にお送りした請求書のメールからご覧いただけます。宛名入りの書類が必要な場合は、お問い合わせください。</p>');
    return;
  }
  body.insertAdjacentHTML('beforeend', '<p class="asl-muted">Stripe（決済の会社）のページが開きます。印刷・PDFでの保存ができます。</p><ul class="asl-receipts">'
    + rows.map(r => `<li><span>${fmt(r.created)}</span><span>${escHtml(r.description || (r.kind === 'invoice' ? '請求書' : 'お支払い'))}</span><span>¥${Number(r.amount || 0).toLocaleString('ja-JP')}</span><a href="${escHtml(r.url)}" target="_blank" rel="noopener noreferrer">${r.kind === 'invoice' ? '請求書・領収書を開く' : '領収書を開く'}</a></li>`).join('')
    + '</ul>');
}
