/* ===== 管理者：法人申込の一覧と請求書送信 ===== */
const CORP_STATUS_JA = {
  received:    '受付',
  invoiced:    '請求済み',
  paid:        '入金済み',
  provisioned: 'アカウント発行済み',
  cancelled:   'キャンセル',
};

// お支払いの時期（申込フォームの選択。auto は請求書を自動で確定した申込）
const CORP_BILLING_JA = {
  now:   'すぐに支払う',
  later: 'あとで請求書を受け取る（お客さまの連絡を待つ）',
  auto:  'すぐに支払う（支払いページを自動で案内済み）',
};

function corpAdminMsg(type, text){
  const el = document.getElementById('corp-admin-msg');
  if(!el) return;
  el.style.color = type === 'error' ? 'var(--red)' : 'var(--green)';
  el.textContent = text || '';
  if(text) el.scrollIntoView({ block: 'nearest' });
}

// 一覧は読み込んだものを持っておき、絞り込み（O13）はその場で行う
let _corpAdminRows = [];
async function loadCorpApplications(){
  const list = document.getElementById('corp-admin-list');
  const btn  = document.getElementById('corp-reload-btn');
  if(!list) return;
  if(btn){ btn.disabled = true; btn.textContent = '読み込み中…'; }
  corpAdminMsg('', '');
  try{
    const d = await apiFetch('/api/admin/applications', { method: 'GET' });
    _corpAdminRows = d.rows || [];
    renderCorpAdminList();
  }catch(e){
    corpAdminMsg('error', '申込一覧を取得できませんでした。' + (e.message ? `（${e.message}）` : ''));
    list.textContent = '';
  }finally{
    if(btn){ btn.disabled = false; btn.textContent = '🔄 申込一覧を読み込む'; }
  }
}

// アカウントの状態（O6）
function admAccountHtml(acc, appStatus){
  if(!acc) return '';
  if(!acc.exists) return appStatus === 'provisioned' ? ' <span class="adm-badge warn">アカウントなし</span>' : '';
  return acc.lastSignInAt
    ? ` <span class="adm-badge ok">最終ログイン ${escHtml(jstDate(acc.lastSignInAt, true))}</span>`
    : ' <span class="adm-badge warn">まだログインしていない</span>';
}
const admBtn = (label, attrs, strong) => `<button type="button" ${attrs} class="adm-btn${strong ? ' strong' : ''}">${label}</button>`;

function renderCorpAdminList(){
  const list = document.getElementById('corp-admin-list');
  if(!list) return;
  const rows = _corpAdminRows;
  if(!rows.length){ list.textContent = '申込はまだありません。'; return; }
  const st = document.getElementById('corp-filter')?.value || '';
  const q = (document.getElementById('corp-search')?.value || '').trim().toLowerCase();
  const hit = r => (!st || r.status === st) && (!q || [r.company, r.app_no, r.contact_email, r.contact_name, ...(r.participants || []).map(p => p.email + ' ' + p.name), ...(r.managers || [])].join(' ').toLowerCase().includes(q));
  const shown = rows.filter(hit);
  const yen = n => '¥' + Number(n || 0).toLocaleString('ja-JP');
  list.innerHTML = `<div style="font-size:12px;color:var(--text4);margin-bottom:8px">${shown.length}件（全${rows.length}件${rows.length >= 200 ? '・新しい順の200件まで' : ''}）</div>` + shown.map(r => {
    const no = escHtml(r.app_no);
    const people = (r.participants || []).map(p => {
      const acts = r.status === 'cancelled' ? '' :
        admBtn('差し替える', `data-adm="replace" data-app="${no}" data-email="${escHtml(p.email)}" data-name="${escHtml(p.name)}"`)
        + (p.account && p.account.exists ? admBtn('設定メールを送り直す', `data-adm="resend" data-email="${escHtml(p.email)}"`) : '');
      return `<div class="adm-person">${escHtml(p.name)}（${escHtml(p.email)}）${admAccountHtml(p.account, r.status)}<span class="adm-person-acts">${acts}</span></div>`;
    }).join('');
    const mInfo = r.managersInfo || (r.managers || []).map(email => ({ email }));
    const managers = mInfo.map(m => `<div class="adm-person">${escHtml(m.email)}${admAccountHtml(m.account, r.status)}${m.account && m.account.exists ? `<span class="adm-person-acts">${admBtn('設定メールを送り直す', `data-adm="resend" data-email="${escHtml(m.email)}"`)}</span>` : ''}</div>`).join('') || '—';
    const sent = !!r.invoice_sent_at;
    // 請求済み・入金済みなのに発行が終わっていない申込は、入金を確かめてから発行し直せる
    const retry = r.status === 'invoiced' || r.status === 'paid'
      ? `<br><button onclick="provisionCorp('${no}', this)" style="margin-top:10px;background:transparent;color:var(--text2);border:1px solid var(--border2);border-radius:8px;padding:8px 12px;font-size:12px;cursor:pointer">入金を確かめて発行する</button>` : '';
    const action = r.status === 'cancelled' ? '' : sent
      ? `<span style="color:var(--green);font-weight:600">${r.billing === 'auto' ? '自動で発行済み' : '送信済み'}</span>${r.invoice_url ? `<br><a href="${escHtml(r.invoice_url)}" target="_blank" rel="noopener" style="font-size:12px">請求書を開く</a>` : ''}`
      : `<button onclick="sendCorpInvoice('${no}', this)" style="background:var(--red-s);color:#fff;border:none;border-radius:8px;padding:8px 14px;font-size:12px;font-weight:600;cursor:pointer;white-space:nowrap">請求書を送る</button>`;
    return `<div class="adm-app" style="border:1px solid var(--border);border-radius:10px;padding:14px 16px;margin-bottom:10px;background:var(--bg2)">
      <div style="display:flex;justify-content:space-between;gap:14px;flex-wrap:wrap;align-items:flex-start">
        <div style="flex:1;min-width:240px">
          <div style="font-weight:700;color:var(--text);font-size:14px">${escHtml(r.company)}
            <span style="font-size:11px;font-weight:500;color:var(--text4);margin-left:8px">${escHtml(CORP_STATUS_JA[r.status] || r.status)}</span>
          </div>
          <div style="font-family:'IBM Plex Mono',monospace;font-size:11px;color:var(--text4);margin:3px 0 8px">${no}　${escHtml(jstDate(r.created_at, true))}${r.agreed_at ? '　規約への同意 ' + escHtml(jstDate(r.agreed_at, true)) : ''}</div>
          <div style="line-height:1.9">
            ご担当者：${escHtml(r.contact_name)}（${escHtml(r.contact_email)}）<br>
            ${escHtml(COURSE.planNames[r.plan] || '旧プラン（' + r.plan + '）')}　${Number(r.seats) || 0}名　<strong style="color:var(--text)">${yen(r.total_price)}</strong>（税込）<br>
            ${CORP_BILLING_JA[r.billing] ? `お支払い：${escHtml(CORP_BILLING_JA[r.billing])}<br>` : ''}
            <span style="color:var(--text4)">受講者</span>${people}
            ${r.note ? `<span style="color:var(--text4)">備考</span><br>${escHtml(r.note)}<br>` : ''}
            <span style="color:var(--text4)">進捗を見る人（管理者）</span>${managers}
            ${corpAdditionsHtml(r)}
          </div>
        </div>
        <div style="text-align:right">${action}${retry}</div>
        ${corpManageHtml(r)}
      </div>
    </div>`;
  }).join('');
}
document.addEventListener('change', e => { if(e.target && e.target.id === 'corp-filter') renderCorpAdminList(); });
document.addEventListener('input', e => { if(e.target && e.target.id === 'corp-search') renderCorpAdminList(); });

async function sendCorpInvoice(appNo, btn){
  const row = (await apiFetch('/api/admin/applications', { method: 'GET' })).rows.find(r => r.app_no === appNo);
  const to = row ? row.contact_email : '';
  const wait = row?.billing === 'later' ? '⚠️ このお客さまは「あとで請求書を受け取る」を選んでいます。連絡が来ていることを確かめてください。\n\n' : '';
  if(!confirm(`${wait}${appNo} の請求書を確定して送信します。\n\n宛先：${to}\n金額：¥${Number(row?.total_price||0).toLocaleString('ja-JP')}（税込）\n\n送信後は取り消せません。よろしいですか？`)) return;
  if(btn){ btn.disabled = true; btn.textContent = '送信中…'; }
  corpAdminMsg('', '');
  try{
    const d = await apiFetch('/api/admin/invoice/send', {
      method: 'POST',
      body: JSON.stringify({ appNo }),
    });
    // 先に一覧を作り直す。loadCorpApplications がメッセージを消すため、
    // 完了を待ってから結果を出す。
    await loadCorpApplications();
    corpAdminMsg('success', `請求書を送信しました（${d.invoiceNumber || appNo}）。宛先：${d.to}`);
  }catch(e){
    corpAdminMsg('error', '送信できませんでした。' + (e.message ? `（${e.message}）` : ''));
    if(btn){ btn.disabled = false; btn.textContent = '請求書を送る'; }
  }
}

// Stripe で入金を確かめて、アカウントの発行をやり直す（入金されていなければ発行されない）
async function provisionCorp(appNo, btn){
  if(!confirm(`${appNo} の入金を Stripe で確かめて、アカウントを発行します。\n\n発行が済んだ受講者には、メールは送り直されません。\n入金の直後は自動で発行中のことがあるので、数分待ってから押してください。`)) return;
  if(btn){ btn.disabled = true; btn.textContent = '確認中…'; }
  corpAdminMsg('', '');
  try{
    const d = await apiFetch('/api/admin/corporate/provision', { method: 'POST', body: JSON.stringify({ appNo }) });
    await loadCorpApplications();
    corpAdminMsg('success', `${appNo} のアカウント（${d.seats}名分）を発行しました。`);
  }catch(e){
    corpAdminMsg('error', '発行できませんでした。' + (e.message ? `（${e.message}）` : ''));
    if(btn){ btn.disabled = false; btn.textContent = '入金を確かめて発行する'; }
  }
}

/* ===== 管理者の差し替えと、受講者の追加（2026-12-12） ===== */
const CORP_ADD_STATUS_JA = { draft: '請求書の下書き（未送信）', invoiced: '請求済み（入金待ち）', paid: '入金済み（発行中）', provisioned: '追加済み', cancelled: '取り消し' };
const corpBtn = (label, onclick, strong) => `<button type="button" onclick="${onclick}" style="margin:6px 6px 0 0;background:${strong ? 'var(--red-s)' : 'transparent'};color:${strong ? '#fff' : 'var(--text2)'};border:${strong ? 'none' : '1px solid var(--border2)'};border-radius:8px;padding:7px 12px;font-size:12px;cursor:pointer">${label}</button>`;

function corpAdditionsHtml(r){
  const adds = r.additions || [];
  if(!adds.length) return '';
  const yen = n => '¥' + Number(n || 0).toLocaleString('ja-JP');
  return '<span style="color:var(--text4)">受講者の追加</span>' + adds.map(a => {
    const no = escHtml(a.addition_no);
    const who = (a.participants || []).map(p => `${escHtml(p.name)}（${escHtml(p.email)}）`).join('、');
    const acts = [];
    if(a.status === 'draft') acts.push(corpBtn('追加の請求書を送る', `corpAdditionAct('${no}','send',this)`, true));
    if(a.status === 'invoiced' || a.status === 'paid') acts.push(corpBtn('入金を確かめて発行する', `corpAdditionAct('${no}','provision',this)`));
    if(a.status === 'draft' || a.status === 'invoiced') acts.push(corpBtn('取り消す', `corpAdditionAct('${no}','cancel',this)`));
    return `<div style="border-left:3px solid var(--border2);padding:4px 0 4px 10px;margin:6px 0">
      <span style="font-family:'IBM Plex Mono',monospace;font-size:11px;color:var(--text4)">${no}</span>　${escHtml(CORP_ADD_STATUS_JA[a.status] || a.status)}　${Number(a.seats_before)}名 → ${Number(a.seats_after)}名　${yen(a.amount)}（税込）<br>
      ${who}${a.invoice_url ? `　<a href="${escHtml(a.invoice_url)}" target="_blank" rel="noopener" style="font-size:12px">請求書を開く</a>` : ''}
      ${acts.length ? '<br>' + acts.join('') : ''}
    </div>`;
  }).join('');
}

function corpManageHtml(r){
  if(r.status === 'cancelled') return '';
  const no = escHtml(r.app_no);
  const C = COURSE.corporate;
  const canAdd = r.plan === 'corporate' && ['received', 'invoiced', 'provisioned'].includes(r.status);
  const canCancel = ['received', 'invoiced'].includes(r.status);
  return `<div style="flex-basis:100%;border-top:1px dashed var(--border);margin-top:10px;padding-top:6px">
    ${corpBtn('管理者を変える', `corpEditAdmins('${no}', this)`)}
    ${canAdd ? corpBtn('受講者を足す', `corpToggleAdd('${no}')`) : ''}
    ${admBtn('会社名を直す', `data-adm="rename" data-app="${no}" data-company="${escHtml(r.company)}"`)}
    ${canCancel ? admBtn('申込を取り消す', `data-adm="cancel" data-app="${no}"`) : ''}
    <div id="corp-admins-${no}" hidden style="margin-top:10px">
      <div style="font-size:12px;color:var(--text3);margin-bottom:6px">進捗を見る人のメールアドレスを、1行に1人書いてください（5名まで）。担当者を外すと、担当者は進捗を見られなくなります。発行済みの申込なら、受講者でない新しい方に、進捗確認用のアカウントとパスワード設定メールが届きます。</div>
      <textarea id="corp-admins-text-${no}" rows="3" style="width:100%;padding:8px;border:1px solid var(--border2);border-radius:8px;background:var(--bg);color:var(--text);font-size:13px;font-family:inherit">${(r.managers || []).map(escHtml).join('\n')}</textarea>
      ${corpBtn('この内容で保存する', `corpSaveAdmins('${no}', this)`, true)}
    </div>
    <div id="corp-add-${no}" hidden style="margin-top:10px">
      <div style="font-size:12px;color:var(--text3);margin-bottom:6px">1行に1人、「お名前, メールアドレス」の順に書いてください。${C.seatsIncluded}名の枠に空きがあれば、その分は追加料金なしで今すぐ作ります。超える分は1名 ¥${Number(C.extraSeatPrice).toLocaleString('ja-JP')}（税込）の請求書をお客さまに送り、入金を確かめてからアカウントを作ります（入金前の申込は、${C.seatsIncluded}名の枠の中だけ足せます）。打ち間違いを直すときは、受講者の「差し替える」を使ってください（料金はかかりません）。</div>
      <textarea id="corp-add-text-${no}" rows="3" placeholder="山田 花子, hanako@example.co.jp" style="width:100%;padding:8px;border:1px solid var(--border2);border-radius:8px;background:var(--bg);color:var(--text);font-size:13px;font-family:inherit"></textarea>
      ${corpBtn('この内容で足す', `corpAddParticipants('${no}', ${Number(r.seats) || 0}, this)`, true)}
    </div>
  </div>`;
}

// 管理者を変える（O11：ブラウザの入力欄ではなく、その場の欄で）
function corpEditAdmins(appNo){
  const el = document.getElementById('corp-admins-' + appNo);
  if(el){ el.hidden = !el.hidden; if(!el.hidden) el.querySelector('textarea')?.focus(); }
}
async function corpSaveAdmins(appNo, btn){
  const text = document.getElementById('corp-admins-text-' + appNo)?.value || '';
  const emails = text.split(/[,、\s]+/).map(x => x.trim()).filter(Boolean);
  if(!emails.length){ corpAdminMsg('error', '1名以上入力してください。'); return; }
  const bad = emails.filter(x => !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x));
  if(bad.length){ corpAdminMsg('error', 'メールアドレスの形になっていないものがあります：' + bad.join('、')); return; }
  if(!confirm(`${appNo} の、進捗を見る人を次のとおりにします。\n\n${emails.join('\n')}\n\nよろしいですか？`)) return;
  if(btn) btn.disabled = true;
  try{
    const r = await apiFetch('/api/admin/corporate/admins', { method: 'POST', body: JSON.stringify({ appNo, emails }) });
    await loadCorpApplications();
    const issues = r.issues || [];
    corpAdminMsg(issues.length ? 'error' : 'success', `管理者を保存しました（足した人：${(r.added || []).join('、') || 'なし'}／外した人：${(r.removed || []).join('、') || 'なし'}）。` + (issues.length ? ' 要確認：' + issues.join(' ／ ') : ''));
  }catch(e){
    corpAdminMsg('error', '保存できませんでした。' + (e.message ? `（${e.message}）` : ''));
    if(btn) btn.disabled = false;
  }
}

function corpToggleAdd(appNo){
  const el = document.getElementById('corp-add-' + appNo);
  if(el) el.hidden = !el.hidden;
}

async function corpAddParticipants(appNo, seats, btn){
  const text = document.getElementById('corp-add-text-' + appNo)?.value || '';
  const participants = [];
  for(const line of text.split('\n').map(x => x.trim()).filter(Boolean)){
    const m = line.split(/[,，、\t]/).map(x => x.trim()).filter(Boolean);
    if(m.length < 2){ corpAdminMsg('error', `「お名前, メールアドレス」の形になっていない行があります：${line}`); return; }
    participants.push({ name: m[0], email: m[m.length - 1] });
  }
  if(!participants.length){ corpAdminMsg('error', '足す人を入力してください。'); return; }
  const row = _corpAdminRows.find(x => x.app_no === appNo) || {};
  const C = COURSE.corporate;
  const after = seats + participants.length;
  const amount = corpTotal(after) - corpTotal(seats);
  // O9：入金前の申込で追加料金がかかる人数は、確認を出す前に止める
  if(amount > 0 && row.status && row.status !== 'provisioned'){
    corpAdminMsg('error', `入金前の申込には、${C.seatsIncluded}名の枠を超えて足せません（${seats}名 → ${after}名）。いまの請求書を取り消して申し込み直してもらうか、入金のあとで足してください。`);
    return;
  }
  const free = Math.max(0, Math.min(participants.length, C.seatsIncluded - seats));
  const what = participants.map(p => `${p.name}（${p.email}）`).join('\n');
  const msg = amount > 0
    ? `${appNo} に次の${participants.length}名を足します（${seats}名 → ${after}名）。\n\n${what}\n\n` + (free ? `${C.seatsIncluded}名の枠に入る ${free}名は、追加料金なしで今すぐアカウントを作ります。\n残りの ${participants.length - free}名分、` : '') + `追加料金 ¥${amount.toLocaleString('ja-JP')}（税込）の請求書を、お客さまにすぐ送ります。入金を確かめてからアカウントを作ります。\n送った請求書は「取り消す」で無効にできます。よろしいですか？`
    : `${appNo} に次の${participants.length}名を足します（${seats}名 → ${after}名・追加料金なし）。\n\n${what}\n\n入金済みの申込なら、すぐにアカウントを作り、パスワード設定メールが届きます。よろしいですか？`;
  if(!confirm(msg)) return;
  if(btn){ btn.disabled = true; btn.textContent = '処理中…'; }
  try{
    const r = await apiFetch('/api/admin/corporate/participants', { method: 'POST', body: JSON.stringify({ appNo, participants }) });
    await loadCorpApplications();
    const issues = r.issues || [];
    const freeDone = (r.addedFree || []).length ? `${r.addedFree.length}名は追加料金なしでアカウントを作りました。` : '';
    if(r.warning) corpAdminMsg('error', r.warning);
    else if(r.charged) corpAdminMsg('success', freeDone + `追加の請求書（${r.additionNo}・¥${Number(r.amount).toLocaleString('ja-JP')}）を ${r.to} に送りました。入金されると自動でアカウントを作ります。`);
    else corpAdminMsg(issues.length ? 'error' : 'success', `${participants.length}名を足しました（${r.seats}名）。` + (r.provisioned ? 'アカウントも作りました。' : '入金後に、ほかの受講者と一緒にアカウントを作ります。') + (issues.length ? ' 要確認：' + issues.join(' ／ ') : ''));
  }catch(e){
    corpAdminMsg('error', '足せませんでした。' + (e.message ? `（${e.message}）` : ''));
    if(btn){ btn.disabled = false; btn.textContent = 'この内容で足す'; }
  }
}

async function corpAdditionAct(additionNo, action, btn){
  const ask = {
    send: `${additionNo} の追加の請求書を、お客さまに送ります。よろしいですか？`,
    provision: `${additionNo} の入金を Stripe で確かめて、足した受講者のアカウントを作ります。\n入金の直後は自動で発行中のことがあるので、数分待ってから押してください。`,
    cancel: `${additionNo} を取り消します。下書きの請求書は削除し、送った請求書は無効（void）にします。よろしいですか？`,
  }[action];
  if(!ask || !confirm(ask)) return;
  if(btn) btn.disabled = true;
  try{
    await apiFetch('/api/admin/corporate/addition', { method: 'POST', body: JSON.stringify({ additionNo, action }) });
    await loadCorpApplications();
    corpAdminMsg('success', { send: '追加の請求書を送りました。', provision: '足した受講者のアカウントを作りました。', cancel: '取り消しました。' }[action]);
  }catch(e){
    corpAdminMsg('error', 'できませんでした。' + (e.message ? `（${e.message}）` : ''));
    if(btn) btn.disabled = false;
  }
}

/* ===== 差し替え・設定メールの送り直し・会社名・取り消し（O3・O4・O7） ===== */
function admReplaceForm(btn){
  const box = btn.closest('.adm-person');
  if(!box) return;
  const old = box.querySelector('.adm-replace');
  if(old){ old.remove(); return; }
  const f = document.createElement('div');
  f.className = 'adm-replace';
  f.innerHTML = `<div style="font-size:12px;color:var(--text3);margin:6px 0">${escHtml(btn.dataset.name)}（${escHtml(btn.dataset.email)}）を、次の人に差し替えます（人数・料金は変わりません）。発行済みなら新しい人のアカウントを作り、パスワード設定メールを送ります。前の人がこの申込で受講を始めたアカウントは、受講できなくなります。</div>
    <input type="text" class="adm-rep-name" placeholder="お名前" value="${escHtml(btn.dataset.name)}" aria-label="新しいお名前">
    <input type="email" class="adm-rep-email" placeholder="メールアドレス" aria-label="新しいメールアドレス">
    ${admBtn('差し替える', `data-adm="replace-do" data-app="${escHtml(btn.dataset.app)}" data-email="${escHtml(btn.dataset.email)}"`, true)}`;
  box.appendChild(f);
  f.querySelector('.adm-rep-email').focus();
}
async function admReplaceDo(btn){
  const f = btn.closest('.adm-replace');
  const name = f.querySelector('.adm-rep-name').value.trim();
  const email = f.querySelector('.adm-rep-email').value.trim().toLowerCase();
  if(!name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)){ corpAdminMsg('error', '新しい人のお名前とメールアドレスを入れてください。'); return; }
  if(!confirm(`${btn.dataset.app}：${btn.dataset.email} を ${name}（${email}）に差し替えます。よろしいですか？`)) return;
  btn.disabled = true;
  try{
    const r = await apiFetch('/api/admin/corporate/replace', { method: 'POST', body: JSON.stringify({ appNo: btn.dataset.app, oldEmail: btn.dataset.email, name, email }) });
    await loadCorpApplications();
    const issues = r.issues || [];
    corpAdminMsg(issues.length ? 'error' : 'success', `${btn.dataset.email} を ${email} に差し替えました。` + (r.provisioned ? '新しい人のアカウントを作り、パスワード設定メールを送りました。' : '') + (issues.length ? ' 要確認：' + issues.join(' ／ ') : ''));
  }catch(e){
    corpAdminMsg('error', '差し替えられませんでした。' + (e.message ? `（${e.message}）` : ''));
    btn.disabled = false;
  }
}
async function admResend(email, btn, out){
  if(!confirm(`${email} に、パスワード設定のメールを送り直します。よろしいですか？`)) return;
  if(btn) btn.disabled = true;
  const say = out || corpAdminMsg;
  try{
    await apiFetch('/api/admin/user/resend', { method: 'POST', body: JSON.stringify({ email }) });
    say('success', `${email} にパスワード設定のメールを送りました。届かないときは、迷惑メールのフォルダを見てもらってください。`);
  }catch(e){
    say('error', '送れませんでした。' + (e.message ? `（${e.message}）` : ''));
  }finally{ if(btn) btn.disabled = false; }
}
async function admRename(btn){
  const company = prompt(`${btn.dataset.app} の会社名を直します。`, btn.dataset.company || '');
  if(company === null) return;
  const v = company.trim();
  if(!v || v.length > 100){ corpAdminMsg('error', '会社名は1〜100文字で入れてください。'); return; }
  btn.disabled = true;
  try{
    await apiFetch('/api/admin/corporate/update', { method: 'POST', body: JSON.stringify({ appNo: btn.dataset.app, action: 'rename', company: v }) });
    await loadCorpApplications();
    corpAdminMsg('success', `会社名を「${v}」に直しました（送った請求書の宛名は変わりません）。`);
  }catch(e){ corpAdminMsg('error', '直せませんでした。' + (e.message ? `（${e.message}）` : '')); btn.disabled = false; }
}
async function admCancelApp(btn){
  if(!confirm(`${btn.dataset.app} を取り消します。\n\n下書きの請求書は削除し、送った請求書は無効（void）にします。お客さまには自動では知らせないので、必要ならご連絡ください。\n元に戻せません。よろしいですか？`)) return;
  btn.disabled = true;
  try{
    await apiFetch('/api/admin/corporate/update', { method: 'POST', body: JSON.stringify({ appNo: btn.dataset.app, action: 'cancel' }) });
    await loadCorpApplications();
    corpAdminMsg('success', `${btn.dataset.app} を取り消しました。`);
  }catch(e){ corpAdminMsg('error', '取り消せませんでした。' + (e.message ? `（${e.message}）` : '')); btn.disabled = false; }
}

/* ===== 人を探す（O5）・個人の決済（O8） ===== */
function admUserMsg(type, text){
  const el = document.getElementById('adm-user-result');
  if(el) el.insertAdjacentHTML('beforeend', `<div style="margin-top:8px;color:${type === 'error' ? 'var(--red)' : 'var(--green)'}">${escHtml(text)}</div>`);
}
async function admFindUser(){
  const input = document.getElementById('adm-user-email');
  const out = document.getElementById('adm-user-result');
  const email = (input?.value || '').trim().toLowerCase();
  if(!out) return;
  if(!/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)){ out.innerHTML = '<span style="color:var(--red)">メールアドレスを入れてください。</span>'; return; }
  out.textContent = '探しています…';
  try{
    const u = await apiFetch('/api/admin/user?email=' + encodeURIComponent(email), { method: 'GET' });
    const corp = (u.corporate || []).map(c => `${escHtml(c.company)}（${escHtml(c.appNo)}・${c.role === 'manager' ? '管理者' : '受講者'}・${escHtml(CORP_STATUS_JA[c.status] || c.status)}）`).join('<br>') || 'なし';
    const pur = (u.purchases || []).map(p => `${escHtml(COURSE.planNames[p.plan] || p.plan)}・${escHtml({ paid: '支払い済み', refunded: '返金済み', disputed: '支払いの異議あり', replaced: '差し替えで外れた' }[p.status] || p.status)}・${escHtml(jstDate(p.createdAt))}<span style="color:var(--text4);font-size:11px">（${escHtml(p.ref || '')}）</span>`).join('<br>') || 'なし';
    out.innerHTML = !u.found
      ? `<strong>${escHtml(email)}</strong> のアカウントはありません。<br>法人の申込：${corp}`
      : `<strong>${escHtml(u.email)}</strong><br>
        プラン：${escHtml(COURSE.planNames[u.plan] || (u.plan === 'free' ? '受講プランなし' : u.plan))}${u.examPassed ? '・検定合格' : ''}<br>
        アカウントを作った日：${escHtml(jstDate(u.createdAt, true))}<br>
        最後のログイン：${u.lastSignInAt ? escHtml(jstDate(u.lastSignInAt, true)) : '<span style="color:var(--red)">まだログインしていない（パスワード未設定の可能性）</span>'}<br>
        受講済みのレッスン：${Number(u.lessonsDone || 0)}本${u.lastActivity ? '（最後の受講 ' + escHtml(jstDate(u.lastActivity, true)) + '）' : ''}<br>
        法人の申込：${corp}<br>
        購入：${pur}<br>
        ${admBtn('パスワード設定のメールを送り直す', `data-adm="resend-user" data-email="${escHtml(u.email)}"`, true)}`;
  }catch(e){
    out.innerHTML = `<span style="color:var(--red)">探せませんでした。${escHtml(e.message || '')}</span>`;
  }
}
async function admLoadPayments(btn){
  const out = document.getElementById('adm-pay-list');
  if(!out) return;
  if(btn) btn.disabled = true;
  out.textContent = '読み込んでいます…';
  try{
    const d = await apiFetch('/api/admin/payments', { method: 'GET' });
    const rows = d.rows || d.payments || [];
    if(!rows.length){ out.textContent = '決済はまだありません。'; return; }
    const total = rows.filter(r => r.paymentStatus === 'paid').reduce((s, r) => s + Number(r.amountTotal || 0), 0);
    out.innerHTML = `<div style="margin-bottom:8px;color:var(--text2)">${rows.length}件・支払い済みの合計 ¥${total.toLocaleString('ja-JP')}（表示中のぶん）</div><div class="scroll-hint">表は横にずらすと続きが見られます →</div><div style="overflow-x:auto"><table class="adm-table"><tr><th>日時</th><th>お名前</th><th>メールアドレス</th><th>プラン</th><th>金額</th><th>状態</th></tr>`
      + rows.map(r => `<tr><td>${escHtml(jstDate(typeof r.created === 'number' ? r.created * 1000 : r.created, true))}</td><td>${escHtml(r.name || '')}</td><td>${escHtml(r.email || '')}</td><td>${escHtml(COURSE.planNames[r.plan] || r.plan || '')}</td><td>¥${Number(r.amountTotal || 0).toLocaleString('ja-JP')}</td><td>${escHtml({ paid: '支払い済み', unpaid: '入金待ち（銀行振込）', no_payment_required: '支払い不要' }[r.paymentStatus] || r.paymentStatus || '')}</td></tr>`).join('')
      + '</table></div>';
  }catch(e){
    out.innerHTML = `<span style="color:var(--red)">読み込めませんでした。${escHtml(e.message || '')}</span>`;
  }finally{ if(btn) btn.disabled = false; }
}

// 運営の画面のボタン（data-adm）をまとめて受ける。onclick を増やさないため
document.addEventListener('click', e => {
  const j = e.target.closest && e.target.closest('[data-adm-jump]');
  if(j){ document.getElementById(j.dataset.admJump)?.scrollIntoView({ behavior: 'smooth', block: 'start' }); return; }
  const b = e.target.closest && e.target.closest('[data-adm]');
  if(!b) return;   // サーバー側で管理者かを確かめる
  const k = b.dataset.adm;
  if(k === 'replace') admReplaceForm(b);
  else if(k === 'replace-do') admReplaceDo(b);
  else if(k === 'resend') admResend(b.dataset.email, b);
  else if(k === 'resend-user') admResend(b.dataset.email, b, admUserMsg);
  else if(k === 'rename') admRename(b);
  else if(k === 'cancel') admCancelApp(b);
  else if(k === 'user-find') admFindUser();
  else if(k === 'pay-load') admLoadPayments(b);
});
document.addEventListener('keydown', e => { if(e.key === 'Enter' && e.target && e.target.id === 'adm-user-email') admFindUser(); });
