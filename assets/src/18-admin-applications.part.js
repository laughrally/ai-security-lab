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
}

async function loadCorpApplications(){
  const list = document.getElementById('corp-admin-list');
  const btn  = document.getElementById('corp-reload-btn');
  if(!list) return;
  if(btn){ btn.disabled = true; btn.textContent = '読み込み中…'; }
  corpAdminMsg('', '');
  try{
    const d = await apiFetch('/api/admin/applications', { method: 'GET' });
    const rows = d.rows || [];
    if(!rows.length){ list.textContent = '申込はまだありません。'; return; }
    const yen = n => '¥' + Number(n || 0).toLocaleString('ja-JP');
    list.innerHTML = rows.map(r => {
      const people = (r.participants || []).map(p => `${escHtml(p.name)}（${escHtml(p.email)}）`).join('<br>');
      const sent = !!r.invoice_sent_at;
      // 請求済み・入金済みなのに発行が終わっていない申込は、入金を確かめてから発行し直せる
      const retry = r.status === 'invoiced' || r.status === 'paid'
        ? `<br><button onclick="provisionCorp('${escHtml(r.app_no)}', this)" style="margin-top:10px;background:transparent;color:var(--text2);border:1px solid var(--border2);border-radius:8px;padding:8px 12px;font-size:12px;cursor:pointer">入金を確かめて発行する</button>` : '';
      const action = sent
        ? `<span style="color:var(--green);font-weight:600">${r.billing === 'auto' ? '自動で発行済み' : '送信済み'}</span>${r.invoice_url ? `<br><a href="${escHtml(r.invoice_url)}" target="_blank" rel="noopener" style="font-size:12px">請求書を開く</a>` : ''}`
        : `<button onclick="sendCorpInvoice('${escHtml(r.app_no)}', this)" style="background:var(--red-s);color:#fff;border:none;border-radius:8px;padding:8px 14px;font-size:12px;font-weight:600;cursor:pointer;white-space:nowrap">請求書を送る</button>`;
      return `<div style="border:1px solid var(--border);border-radius:10px;padding:14px 16px;margin-bottom:10px;background:var(--bg2)">
        <div style="display:flex;justify-content:space-between;gap:14px;flex-wrap:wrap;align-items:flex-start">
          <div style="flex:1;min-width:240px">
            <div style="font-weight:700;color:var(--text);font-size:14px">${escHtml(r.company)}
              <span style="font-size:11px;font-weight:500;color:var(--text4);margin-left:8px">${escHtml(CORP_STATUS_JA[r.status] || r.status)}</span>
            </div>
            <div style="font-family:'IBM Plex Mono',monospace;font-size:11px;color:var(--text4);margin:3px 0 8px">${escHtml(r.app_no)}　${escHtml((r.created_at||'').slice(0,16).replace('T',' '))}</div>
            <div style="line-height:1.9">
              ご担当者：${escHtml(r.contact_name)}（${escHtml(r.contact_email)}）<br>
              ${escHtml(COURSE.planNames[r.plan] || '旧プラン（' + r.plan + '）')}　${r.seats}名　<strong style="color:var(--text)">${yen(r.total_price)}</strong>（税込）<br>
              ${CORP_BILLING_JA[r.billing] ? `お支払い：${escHtml(CORP_BILLING_JA[r.billing])}<br>` : ''}
              <span style="color:var(--text4)">受講者</span><br>${people}
              ${r.note ? `<br><span style="color:var(--text4)">備考</span><br>${escHtml(r.note)}` : ''}
              <br><span style="color:var(--text4)">進捗を見る人（管理者）</span><br>${(r.managers || []).map(escHtml).join('<br>') || '—'}
              ${corpAdditionsHtml(r)}
            </div>
          </div>
          <div style="text-align:right">${action}${retry}</div>
          ${corpManageHtml(r)}
        </div>
      </div>`;
    }).join('');
  }catch(e){
    corpAdminMsg('error', '申込一覧を取得できませんでした。' + (e.message ? `（${e.message}）` : ''));
    list.textContent = '';
  }finally{
    if(btn){ btn.disabled = false; btn.textContent = '🔄 申込一覧を読み込む'; }
  }
}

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
  return '<br><span style="color:var(--text4)">受講者の追加</span>' + adds.map(a => {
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
  return `<div style="flex-basis:100%;border-top:1px dashed var(--border);margin-top:10px;padding-top:6px">
    ${corpBtn('管理者を変える', `corpEditAdmins('${no}', this)`)}
    ${canAdd ? corpBtn('受講者を足す', `corpToggleAdd('${no}')`) : ''}
    <div id="corp-add-${no}" hidden style="margin-top:10px">
      <div style="font-size:12px;color:var(--text3);margin-bottom:6px">1行に1人、「お名前, メールアドレス」の順に書いてください。${C.seatsIncluded}名を超える分は1名 ¥${Number(C.extraSeatPrice).toLocaleString('ja-JP')}（税込）の請求書をお客さまに送り、入金を確かめてからアカウントを作ります（入金前の申込は、${C.seatsIncluded}名の枠の中だけ足せます）。</div>
      <textarea id="corp-add-text-${no}" rows="3" placeholder="山田 花子, hanako@example.co.jp" style="width:100%;padding:8px;border:1px solid var(--border2);border-radius:8px;background:var(--bg);color:var(--text);font-size:13px;font-family:inherit"></textarea>
      ${corpBtn('この内容で足す', `corpAddParticipants('${no}', ${Number(r.seats) || 0}, this)`, true)}
    </div>
  </div>`;
}

async function corpEditAdmins(appNo, btn){
  let row = null;
  try{ row = ((await apiFetch('/api/admin/applications', { method: 'GET' })).rows || []).find(x => x.app_no === appNo); }catch(e){}
  if(!row){ corpAdminMsg('error', '申込を読み込めませんでした。'); return; }
  const input = prompt(`${appNo}（${row.company}）の、進捗を見る人のメールアドレス（カンマ区切り・5名まで）。\n\n担当者を外すと、担当者は進捗を見られなくなります。`, (row.managers || []).join(', '));
  if(input === null) return;
  const emails = input.split(/[,、\s]+/).map(x => x.trim()).filter(Boolean);
  if(!emails.length){ corpAdminMsg('error', '1名以上入力してください。'); return; }
  if(!confirm(`進捗を見る人を次のとおりにします。\n\n${emails.join('\n')}\n\n発行済みの申込なら、受講者でない新しい方に、進捗確認用のアカウントとパスワード設定メールが届きます。`)) return;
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
  const after = seats + participants.length;
  const amount = corpTotal(after) - corpTotal(seats);
  const what = participants.map(p => `${p.name}（${p.email}）`).join('\n');
  const msg = amount > 0
    ? `${appNo} に次の${participants.length}名を足します（${seats}名 → ${after}名）。\n\n${what}\n\n追加料金 ¥${amount.toLocaleString('ja-JP')}（税込）の請求書を、お客さまにすぐ送ります。入金を確かめてからアカウントを作ります。\n送った請求書は「取り消す」で無効にできます。よろしいですか？`
    : `${appNo} に次の${participants.length}名を足します（${seats}名 → ${after}名・追加料金なし）。\n\n${what}\n\n入金済みの申込なら、すぐにアカウントを作り、パスワード設定メールが届きます。よろしいですか？`;
  if(!confirm(msg)) return;
  if(btn){ btn.disabled = true; btn.textContent = '処理中…'; }
  try{
    const r = await apiFetch('/api/admin/corporate/participants', { method: 'POST', body: JSON.stringify({ appNo, participants }) });
    await loadCorpApplications();
    const issues = r.issues || [];
    if(r.warning) corpAdminMsg('error', r.warning);
    else if(r.charged) corpAdminMsg('success', `追加の請求書（${r.additionNo}・¥${Number(r.amount).toLocaleString('ja-JP')}）を ${r.to} に送りました。入金されると自動でアカウントを作ります。`);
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
