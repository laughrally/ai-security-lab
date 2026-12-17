// ===== 法人の担当者：受講者の進捗 =====
let _corpApps = null;
async function loadCorpProgress(){
  try {
    const r = await apiFetch('/api/corporate/progress', { method: 'GET' });
    _corpApps = (r && r.applications) || [];
  } catch(e) { _corpApps = []; }
  if(_corpApps.length){
    try { buildProgressPanel(); } catch(e){}
    try { renderSpecialRows(); } catch(e){}
    try { const ob = document.getElementById('learn-onboard'); if(ob){ ob.hidden = true; ob.innerHTML = ''; } renderOnboard(); } catch(e){}
    try { buildSideNav(loadCompleted()); } catch(e){}
    // 担当者専用のアカウント（受講プランなし）なら、ログイン直後に進捗を開く
    if((currentUserPlan || 'free') === 'free') openCorpProgress();
  }
}
function corpRows(){
  const rows = [];
  (_corpApps || []).forEach(a => (a.participants || []).forEach(p => rows.push({ a, p })));
  return rows;
}
// 日本時間の日付（CSV・画面とも。M5・M7）
function jstDate(d, withTime){
  if(!d) return '';
  const t = new Date(d);
  if(isNaN(t)) return '';
  const o = { timeZone: 'Asia/Tokyo', year: 'numeric', month: '2-digit', day: '2-digit' };
  if(withTime){ o.hour = '2-digit'; o.minute = '2-digit'; o.hour12 = false; }
  return t.toLocaleString('ja-JP', o);
}
const CORP_STALE_DAYS = 14;
// 受講が止まっている人：アカウントがあり、修了証がまだで、最後の受講から14日以上（一度も受講していない人も）
function corpIsStale(p){
  if(!p.registered || p.existingAccount || p.certificateIssuedAt) return false;
  if(!p.lastActivity) return true;
  return (Date.now() - new Date(p.lastActivity).getTime()) > CORP_STALE_DAYS * 86400000;
}
let _corpSort = 'order';
function corpSortRows(list, lessonsTotal){
  const prog = p => (p.registered && !p.existingAccount) ? (p.lessonsDone || 0) / Math.max(1, lessonsTotal) + (p.examPassed ? 1 : 0) + (p.certificateIssuedAt ? 1 : 0) : -1;
  const last = p => p.lastActivity ? new Date(p.lastActivity).getTime() : 0;
  const arr = list.slice();
  if(_corpSort === 'slow') arr.sort((x, y) => prog(x) - prog(y));
  else if(_corpSort === 'stale') arr.sort((x, y) => last(x) - last(y));
  return arr;
}
function corpSetSort(v){ _corpSort = v; openCorpProgress(); }
function openCorpProgress(){
  const fmt = d => d ? jstDate(d) : '—';
  const hrs = s => s ? (Math.round(s / 360) / 10) + '時間' : '—';
  let html = '<div style="font-family:IBM Plex Mono,monospace;font-size:11px;color:var(--red);letter-spacing:.15em;margin-bottom:8px">// CORPORATE</div>' +
    '<h2 style="font-size:20px;font-weight:700;margin:0 0 6px">受講者の進捗</h2>' +
    '<p style="font-size:13px;color:var(--text3);margin:0 0 12px">お申し込みの管理者（進捗を見る人）として登録されているメールアドレスでログインしたときに表示されます。回答の内容は表示しません。</p>' +
    `<label style="font-size:13px;color:var(--text2)">並べ替え：<select id="corp-sort" style="padding:6px 8px;border:1px solid var(--border2);border-radius:6px;background:var(--bg);color:var(--text);font-size:13px">
      <option value="order"${_corpSort === 'order' ? ' selected' : ''}>お申し込みの順</option>
      <option value="slow"${_corpSort === 'slow' ? ' selected' : ''}>進みが遅い順</option>
      <option value="stale"${_corpSort === 'stale' ? ' selected' : ''}>最後の受講が古い順</option></select></label>`;
  (_corpApps || []).forEach(a => {
    const statusJa = { invoiced: 'お支払い待ち', paid: 'アカウント発行中', provisioned: '受講中' }[a.status] || escHtml(a.status);
    const ps = a.participants || [];
    const active = ps.filter(p => p.registered && !p.existingAccount);
    const certs = active.filter(p => p.certificateIssuedAt).length;
    const exams = active.filter(p => p.examPassed).length;
    const stale = ps.filter(corpIsStale);
    // M8：申込ごとのまとめ
    html += `<div style="margin:22px 0 6px;font-weight:700">${escHtml(a.company)}　<span style="font-weight:400;color:var(--text3);font-size:13px">${escHtml(a.appNo)} ／ ${escHtml(COURSE.planNames[a.plan] || COURSE.planNames.corporate)} ${Number(a.seats) || 0}名 ／ ${statusJa}</span></div>` +
      `<div class="corp-sum"><span>受講者 <b>${ps.length}</b>名</span><span>修了証 <b>${certs}</b>名</span><span>検定合格 <b>${exams}</b>名</span><span${stale.length ? ' class="warn"' : ''}>${CORP_STALE_DAYS}日以上受講なし <b>${stale.length}</b>名</span></div>` +
      (a.managers && a.managers.length ? `<div style="font-size:12px;color:var(--text3);margin:0 0 8px">進捗を見られる人：${a.managers.map(escHtml).join('、')}</div>` : '') +
      '<div class="scroll-hint">表は横にずらすと続きが見られます →</div><div style="overflow-x:auto"><table class="corp-ptable" style="width:100%;border-collapse:collapse;font-size:13px;min-width:640px">' +
      '<tr style="text-align:left;color:var(--text3)"><th style="padding:6px">氏名</th><th>レッスン</th><th>章末ワーク</th><th>確認テスト</th><th>検定</th><th>学習時間</th><th>最終受講</th><th>修了証</th></tr>';
    corpSortRows(ps, a.lessonsTotal).forEach(p => {
      const td = v => `<td style="padding:6px;border-top:1px solid var(--border)">${v}</td>`;
      // 申込より前からご本人が持っていたアカウントは、Worker が進捗を返さない
      if(p.existingAccount){ html += '<tr>' + td(escHtml(p.name || p.email)) + `<td colspan="7" style="padding:6px;border-top:1px solid var(--border);color:var(--text3)">受講者に加わる前からのアカウントのため、進捗は表示しません（表示にはご本人の同意が必要です。運営までご連絡ください）</td></tr>`; return; }
      if(!p.registered){ html += '<tr>' + td(escHtml(p.name || p.email)) + `<td colspan="7" style="padding:6px;border-top:1px solid var(--border);color:var(--text3)">アカウント未発行（お支払い確認後に発行されます）</td></tr>`; return; }
      html += `<tr${corpIsStale(p) ? ' class="corp-stale"' : ''}>` + td(escHtml(p.name || p.email)) + td(`${p.lessonsDone} / ${a.lessonsTotal}`) +
        td(a.chapters ? `${p.worksDone} / ${a.chapters}章` : '—') + td(a.chapters ? `${p.testsPassed} / ${a.chapters}章` : '—') +
        td(p.examPassed ? '合格' : '未') + td(hrs(p.totalSeconds)) + td(fmt(p.lastActivity) + (corpIsStale(p) ? ' <span style="color:var(--amber);font-weight:700">（要連絡）</span>' : '')) +
        td(p.certificateIssuedAt ? '発行済（' + fmt(p.certificateIssuedAt) + '）' : '—') + '</tr>';
    });
    html += '</table></div>';
    // M9：止まっている人への声かけ（管理者のメールソフトで下書きを作る。こちらからは送らない）
    const btns = [];
    if(stale.length) btns.push(`<button type="button" class="corp-pbtn" data-corp-remind="${escHtml(a.appNo)}">${CORP_STALE_DAYS}日以上受講していない ${stale.length}名にメールを作る</button>`);
    // M10：変更の依頼
    btns.push(`<button type="button" class="corp-pbtn" data-corp-contact="${escHtml(a.appNo)}">受講者・管理者の変更を運営に連絡する</button>`);
    html += `<div style="margin-top:8px;display:flex;gap:8px;flex-wrap:wrap">${btns.join('')}</div>`;
  });
  html += '<p style="font-size:12px;color:var(--text3);margin:16px 0 0">（要連絡）は、修了証がまだで、最後の受講から' + CORP_STALE_DAYS + '日以上たっている人（一度も受講していない人を含む）です。</p>';
  html += '<div style="margin-top:14px;display:flex;gap:10px;flex-wrap:wrap"><button onclick="downloadCorpCsv()" style="background:var(--green-s);color:#fff;border:none;border-radius:8px;padding:11px 18px;font-weight:600;cursor:pointer;min-height:44px">CSVをダウンロード</button>' +
    '<button onclick="closeCorpProgress()" style="background:var(--bg2);color:var(--text2);border:1px solid var(--border2);border-radius:8px;padding:11px 18px;cursor:pointer;min-height:44px">閉じる</button></div>';
  let ov = document.getElementById('corp-progress-overlay');
  if(!ov){
    ov = document.createElement('div');
    ov.id = 'corp-progress-overlay';
    ov.setAttribute('role', 'dialog');
    ov.setAttribute('aria-modal', 'true');
    ov.style.cssText = 'position:fixed;inset:0;z-index:600;background:rgba(15,23,42,.55);display:flex;align-items:flex-start;justify-content:center;padding:70px 16px 24px;overflow-y:auto';
    ov.addEventListener('click', e => {
      if(e.target === ov) return closeCorpProgress();
      const r = e.target.closest('[data-corp-remind]');
      if(r) return corpRemindMail(r.dataset.corpRemind);
      const c = e.target.closest('[data-corp-contact]');
      if(c) return corpContactMail(c.dataset.corpContact);
    });
    ov.addEventListener('change', e => { if(e.target.id === 'corp-sort') corpSetSort(e.target.value); });
    document.body.appendChild(ov);
  }
  ov.innerHTML = '<div style="background:var(--bg);color:var(--text);border-radius:14px;max-width:980px;width:100%;padding:24px;position:relative"><button type="button" onclick="closeCorpProgress()" aria-label="閉じる" class="asl-dlg-close">✕</button>' + html + '</div>';
  ov.style.display = 'flex';
}
function closeCorpProgress(){ const ov = document.getElementById('corp-progress-overlay'); if(ov) ov.style.display = 'none'; }
// 止まっている人への声かけのメールを、管理者のメールソフトで作る（宛先は BCC）
function corpRemindMail(appNo){
  const a = (_corpApps || []).find(x => x.appNo === appNo);
  if(!a) return;
  const to = (a.participants || []).filter(corpIsStale).map(p => p.email).filter(Boolean);
  if(!to.length) return;
  const subject = '【ご案内】生成AIの情報漏洩対策の受講について';
  const body = [
    'お疲れさまです。',
    '',
    '社内で受講をお願いしている「AI Security Lab」（生成AIの情報漏洩対策のeラーニング）について、ご案内です。',
    'まだ受講が進んでいない方、しばらく受講していない方にお送りしています。',
    '',
    '1回のレッスンは10〜20分ほどです。空いた時間に、続きから進めてください。',
    'https://ai-security-lab.com/',
    '',
    'パスワードがわからない場合は、ログイン画面の「パスワードをお忘れですか？」から設定し直せます。',
    '',
    'よろしくお願いいたします。',
  ].join('\n');
  location.href = 'mailto:?bcc=' + encodeURIComponent(to.join(',')) + '&subject=' + encodeURIComponent(subject) + '&body=' + encodeURIComponent(body);
}
function corpContactMail(appNo){
  const a = (_corpApps || []).find(x => x.appNo === appNo);
  const subject = `【${appNo}】受講者・管理者の変更の依頼`;
  const body = [
    `申込番号：${appNo}`,
    `会社名：${a ? a.company : ''}`,
    '',
    '■ ご依頼の内容（あてはまるものを残してください）',
    '・受講者を足したい（お名前・メールアドレス）',
    '・受講者を入れ替えたい（前の方・新しい方のお名前・メールアドレス）',
    '・進捗を見る人（管理者）を変えたい（メールアドレス）',
    '',
    '※ 5名を超える分は、1名 ¥' + Number(COURSE.corporate.extraSeatPrice).toLocaleString('ja-JP') + '（税込）の追加の請求書をお送りします。',
  ].join('\n');
  location.href = 'mailto:info@laughrally.tech?subject=' + encodeURIComponent(subject) + '&body=' + encodeURIComponent(body);
}
// CSV：日本時間・日本語のプラン名・学習時間は時間で・空欄の理由（M5・M6・M7）
function downloadCorpCsv(){
  const q = csvCell;
  const lines = [['会社名','申込番号','プラン','氏名','メールアドレス','レッスン完了','レッスン総数','章末ワーク提出章','確認テスト合格章','章数','検定','学習時間(時間)','最終受講','修了証発行日','備考'].map(q).join(',')];
  corpRows().forEach(({a, p}) => {
    const ok = p.registered && !p.existingAccount;
    const note = p.existingAccount ? '受講者に加わる前からのアカウントのため、進捗は表示しません' : !p.registered ? 'アカウント未発行' : corpIsStale(p) ? `${CORP_STALE_DAYS}日以上受講なし` : '';
    lines.push([a.company, a.appNo, COURSE.planNames[a.plan] || a.plan, p.name, p.email,
      ok ? p.lessonsDone : '', a.lessonsTotal,
      ok ? p.worksDone : '', ok ? p.testsPassed : '', a.chapters, ok ? (p.examPassed ? '合格' : '未') : '',
      ok && p.totalSeconds ? Math.round(p.totalSeconds / 360) / 10 : (ok ? 0 : ''),
      ok ? jstDate(p.lastActivity, true) : '', ok ? jstDate(p.certificateIssuedAt) : '', note].map(q).join(','));
  });
  const blob = new Blob(['﻿' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = 'ASL_受講者進捗_' + jstDate(new Date()).replace(/\//g, '-') + '.csv';
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 2000);
}

window.applyAdminVisibility = applyAdminVisibility;

async function adminExportLogs(){
  const btn = document.getElementById('admin-export-btn');
  const out = document.getElementById('admin-export-result');
  if(!isAdminUser()){
    if(out) out.textContent = 'この操作を行う権限がありません。';
    return;
  }
  if(btn){ btn.disabled = true; btn.textContent = '取得中...'; }
  if(out) out.textContent = '';
  try{
    const { data } = await _supabase.auth.getSession();
    const token = data?.session?.access_token;
    if(!token) throw new Error('ログインが必要です');
    const r = await aslFetch(`${WORK_API}/api/admin/logs`, { headers:{ Authorization:'Bearer '+token }});
    if(!r.ok){
      const e = await r.json().catch(()=>({}));
      throw new Error(e.error || 'サーバーから取得できませんでした');
    }
    const d = await r.json();
    const rows = d.rows || [];
    if(!rows.length){ if(out) out.textContent = '対象のログがありません。'; return; }
    // CSVの数式インジェクション対策（受講実績レポート側と同じ扱い）
    const q = csvCell;
    // 誰の記録か分かるように、メールアドレスと日本時間を足す（O2）
    const lines = [['email','user_id','lesson_id','completed_at','completed_at_jst','plan'].map(q).join(',')];
    rows.forEach(x => lines.push([x.email || '', x.user_id, x.lesson_id, x.completed_at, jstDate(x.completed_at, true), x.plan].map(q).join(',')));
    const blob = new Blob(['\ufeff' + lines.join('\r\n')], { type:'text/csv;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `受講ログ_${jstDate(new Date()).replace(/\//g, '-')}.csv`;
    document.body.appendChild(a); a.click(); document.body.removeChild(a);
    setTimeout(()=>URL.revokeObjectURL(url), 1000);
    if(out) out.textContent = `${rows.length} 件をダウンロードしました。`;
  }catch(e){
    if(out) out.textContent = 'ダウンロードに失敗しました：' + (e.message || '');
  }finally{
    if(btn){ btn.disabled = false; btn.textContent = '受講ログCSVをダウンロード'; }
  }
}



