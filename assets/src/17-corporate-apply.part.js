/* ===== 法人一括申込（法人プラン） =====
   受講者情報を受け取り、Worker 経由で受講申込確認書PDFを発行する。
   金額は「1社の価格（COURSE.corporate.seatsIncluded 名まで）＋超えた人数 × 1名の追加料金」（corpTotal）。
   価格と人数の上限は course.json から。Worker も同じ値で金額を決め直す（ページの計算は使わない）。 */
const CORP_MAX_SEATS = COURSE.rules.corpMaxSeats;

function corpMsg(type, text){
  const el = document.getElementById('corp-msg');
  if(!el) return;
  el.className = 'form-msg' + (type ? ' ' + type : '');
  el.textContent = text || '';
  // 表示するかは CSS（.form-msg.error / .success）に任せる。ここで display を付けると、次に出すメッセージまで隠れる
  el.style.display = '';
  // 申し込みボタンは長いフォームの下にあるので、上にあるメッセージが見える位置まで動かす
  if(text) el.scrollIntoView({ block: 'center' });
}

// Stripe の請求書ページのURLだけを通す
function stripeInvoiceUrl(v){
  try{
    const u = new URL(String(v || ''));
    return u.protocol === 'https:' && u.hostname === 'invoice.stripe.com' ? u.href : null;
  }catch(e){ return null; }
}

// 申し込みのあと、支払いページへのリンクを出す。リンクが無ければ隠す
function corpShowPay(url){
  const box = document.getElementById('corp-pay');
  if(!box) return false;
  const safe = stripeInvoiceUrl(url);
  box.textContent = '';
  box.hidden = !safe;
  if(!safe) return false;
  const p = document.createElement('div');
  p.textContent = '次のページから、クレジットカードまたは銀行振込でお支払いいただけます。請求書（PDF）も保存できます。同じリンクをメールでもご案内します。';
  const a = document.createElement('a');
  a.href = safe; a.target = '_blank'; a.rel = 'noopener noreferrer';
  a.textContent = 'お支払いページを開く →';
  box.append(p, a);
  return true;
}

function corpAddRow(name, email){
  const wrap = document.getElementById('corp-rows');
  if(!wrap) return;
  if(wrap.children.length >= CORP_MAX_SEATS){
    corpMsg('error', `受講者は${CORP_MAX_SEATS}名まで入力できます。`);
    return;
  }
  const row = document.createElement('div');
  row.className = 'corp-row';
  const n = document.createElement('input');
  n.type = 'text'; n.placeholder = 'お名前'; n.maxLength = 50; n.value = name || '';
  const e = document.createElement('input');
  e.type = 'email'; e.placeholder = 'メールアドレス'; e.maxLength = 100; e.value = email || '';
  const d = document.createElement('button');
  d.type = 'button'; d.className = 'corp-del'; d.textContent = '✕';
  d.title = 'この行を削除';
  d.onclick = () => { row.remove(); corpRecalc(); };
  row.append(n, e, d);
  wrap.appendChild(row);
  corpRecalc();
}

// 進捗を見る人（管理者）。担当者のほかに4名まで（Worker の CORP_MAX_ADMINS − 1。index.html の説明文も同じ数）
const CORP_MAX_EXTRA_ADMINS = 4;
function corpAddAdminRow(email){
  const wrap = document.getElementById('corp-admin-rows');
  if(!wrap) return;
  if(wrap.children.length >= CORP_MAX_EXTRA_ADMINS){
    corpMsg('error', `進捗を見る人は、ご担当者のほかに${CORP_MAX_EXTRA_ADMINS}名まで入力できます。`);
    return;
  }
  const row = document.createElement('div');
  row.className = 'corp-row corp-admin-row';
  const e = document.createElement('input');
  e.type = 'email'; e.placeholder = 'メールアドレス'; e.maxLength = 100; e.value = email || '';
  const d = document.createElement('button');
  d.type = 'button'; d.className = 'corp-del'; d.textContent = '✕';
  d.title = 'この行を削除';
  d.onclick = () => row.remove();
  row.append(e, d);
  wrap.appendChild(row);
  e.focus();
}

function corpRecalc(){
  const wrap = document.getElementById('corp-rows');
  const seats = wrap ? wrap.children.length : 0;
  const C = COURSE.corporate, base = COURSE.prices.corporate;
  const extra = Math.max(0, seats - C.seatsIncluded);
  const line = document.getElementById('corp-calc-line');
  const tot  = document.getElementById('corp-total');
  const box  = document.getElementById('corp-plan-box');
  if(box) box.innerHTML = `<strong>${escHtml(COURSE.planNames.corporate)}</strong> ／ ${yen(base)}（税込）・${C.seatsIncluded}名分のアカウントを含みます。${C.seatsIncluded + 1}名目からは1名につき ${yen(C.extraSeatPrice)}（税込）を加算します。`;
  const sn = document.getElementById('corp-seats-note');
  if(sn) sn.textContent = `${C.seatsIncluded}名までは同じ金額です。お申し込みのあとに受講者を足す場合は、お問い合わせください（${C.seatsIncluded}名を超える分は1名 ${yen(C.extraSeatPrice)}）。`;
  if(line) line.textContent = `${COURSE.planNames.corporate}（${C.seatsIncluded}名まで）${yen(base)}` + (extra ? ` ＋ 追加 ${extra}名 × ${yen(C.extraSeatPrice)}` : `（いま ${seats}名）`);
  if(tot)  tot.textContent  = yen(corpTotal(seats));
  // 1行しかないときは削除ボタンを無効化（0名を防ぐ）
  if(wrap) [...wrap.querySelectorAll('.corp-del')].forEach(b => {
    b.disabled = seats <= 1;
    b.style.opacity = seats <= 1 ? '.3' : '';
    b.style.cursor  = seats <= 1 ? 'default' : 'pointer';
  });
}

function openCorpModal(){
  const ov = document.getElementById('corp-overlay');
  if(!ov) return;
  ov.classList.remove('hidden');
  const wrap = document.getElementById('corp-rows');
  if(wrap && !wrap.children.length){ corpAddRow(); corpAddRow(); corpAddRow(); }
  const billingNote = document.getElementById('corp-billing-note');
  if(billingNote) billingNote.textContent = `備考にご記入がある場合や、${COURSE.rules.corpAutoMaxSeats + 1}名以上でお申し込みの場合などは、内容を確認してから請求書をメールでお送りします。`;
  corpMsg('', '');
  corpRecalc();
}

function closeCorpModal(){
  document.getElementById('corp-overlay')?.classList.add('hidden');
}

async function corpSubmit(){
  const btn = document.getElementById('corp-submit');
  const val = id => (document.getElementById(id)?.value || '').trim();
  const company      = val('corp-company');
  const contactName  = val('corp-contact-name');
  const contactEmail = val('corp-contact-email');
  const note         = val('corp-note');
  const website      = val('corp-website');
  const billing      = document.querySelector('input[name="corp-billing"]:checked')?.value || '';
  const isEmail = v => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(v);

  if(!company)      { corpMsg('error','会社名・団体名をご入力ください。'); return; }
  if(!contactName)  { corpMsg('error','ご担当者名をご入力ください。'); return; }
  if(!isEmail(contactEmail)){ corpMsg('error','ご担当者のメールアドレスをご確認ください。'); return; }

  const rows = [...document.querySelectorAll('#corp-rows .corp-row')];
  const participants = [];
  const seen = new Set();
  for(const r of rows){
    const inputs = r.querySelectorAll('input');
    const n = (inputs[0]?.value || '').trim();
    const e = (inputs[1]?.value || '').trim().toLowerCase();
    if(!n && !e) continue;                       // 空行は無視する
    if(!n){ corpMsg('error','受講者のお名前が未入力の行があります。'); return; }
    if(!isEmail(e)){ corpMsg('error',`受講者のメールアドレスをご確認ください：${n}`); return; }
    if(seen.has(e)){ corpMsg('error',`メールアドレスが重複しています：${e}`); return; }
    seen.add(e);
    participants.push({ name:n, email:e });
  }
  if(!participants.length){ corpMsg('error','受講者を1名以上ご入力ください。'); return; }
  const admins = [];
  for(const r of document.querySelectorAll('#corp-admin-rows input')){
    const e = (r.value || '').trim().toLowerCase();
    if(!e) continue;
    if(!isEmail(e)){ corpMsg('error',`進捗を見る人のメールアドレスをご確認ください：${e}`); return; }
    if(e !== contactEmail.toLowerCase() && !admins.includes(e)) admins.push(e);
  }
  if(!billing){ corpMsg('error','お支払いの時期をお選びください。'); return; }
  if(!document.getElementById('corp-agree')?.checked){ corpMsg('error','特定商取引法に基づく表記・利用規約・プライバシーポリシーをご確認のうえ、同意のチェックを入れてください。'); return; }

  btn.disabled = true;
  const original = btn.textContent;
  btn.textContent = '送信中…';
  corpMsg('', '');
  corpShowPay(null);
  try{
    const res = await aslFetch(WORKER_URL + '/api/corporate/apply', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ company, contactName, contactEmail, plan: 'corporate', note, participants, admins, website, billing, agreed: true }),
    });
    const data = await res.json().catch(() => ({}));
    if(!res.ok){ throw new Error(data.error || 'お申し込みを受け付けられませんでした。時間をおいてもう一度お試しください。'); }
    const canPay = corpShowPay(data.payUrl);
    const doc = data.pdfIssued === false
      ? '受講申込確認書は担当者より改めてお送りします。'
      : `受講申込確認書を ${contactEmail} 宛にお送りしました。`;
    const next = canPay ? '続けて、下のボタンからお支払いください。'
      : billing === 'now' ? '内容を確認のうえ、請求書をメールでお送りします。'
      : '請求書は、ご希望の時期にお送りします。準備が整いましたらご連絡ください。';
    corpMsg('success', `お申し込みを受け付けました（申込番号 ${data.appNo}）。${doc}${next}`);
    if(data.appNo) gaEvent('purchase', { transaction_id: data.appNo, plan_name: 'corporate', value: corpTotal(participants.length), currency: 'JPY' });
    // 確認書のメールを送れなかったときは、支払いページのリンクもメールで届かない
    if(canPay && data.pdfIssued === false) document.querySelector('#corp-pay div').textContent = '次のページから、クレジットカードまたは銀行振込でお支払いいただけます。メールをお送りできなかったため、このページを保存してください。';
    btn.textContent = '受付完了';
  }catch(err){
    corpMsg('error', err.message || 'お申し込みを受け付けられませんでした。時間をおいてお試しください。');
    btn.disabled = false;
    btn.textContent = original;
  }
}

// Excel などから「お名前<TAB>メールアドレス」を貼り付けて、受講者の欄に入れる（空いている行から埋め、足りなければ足す）
function corpBulkApply(){
  const ta = document.getElementById('corp-bulk-text');
  const text = (ta?.value || '').trim();
  if(!text){ corpMsg('error', '貼り付ける内容がありません。'); return; }
  const people = [], bad = [];
  text.split(/\r?\n/).map(x => x.trim()).filter(Boolean).forEach(line => {
    const m = line.match(/[^\s,，\t<>"'（）()]+@[^\s,，\t<>"'（）()]+\.[^\s,，\t<>"'（）()]+/);
    const email = m ? m[0] : '';
    // メールアドレスを除いた残りをお名前にする（タブ・カンマ・空白・<> の区切りのどれでも）
    const name = email ? line.replace(email, ' ').replace(/[<>"'（）()]/g, ' ').split(/\t|,|，/).map(x => x.replace(/\s+/g, ' ').trim()).filter(Boolean)[0] || '' : '';
    // 見出しの行（「氏名」「メール」など）は飛ばす
    if(!email){ if(!/名前|氏名|メール|mail/i.test(line)) bad.push(line); return; }
    people.push({ name: name || '', email });
  });
  if(!people.length){ corpMsg('error', 'メールアドレスの入った行がありません。'); return; }
  const wrap = document.getElementById('corp-rows');
  const rows = () => [...wrap.querySelectorAll('.corp-row')];
  const isEmpty = r => [...r.querySelectorAll('input')].every(i => !i.value.trim());
  let added = 0;
  for(const p of people){
    let r = rows().find(isEmpty);
    if(!r){
      if(rows().length >= CORP_MAX_SEATS) break;
      corpAddRow(); r = rows().find(isEmpty);
    }
    if(!r) break;
    const inputs = r.querySelectorAll('input');
    inputs[0].value = p.name; inputs[1].value = p.email;
    added++;
  }
  corpRecalc();
  const over = people.length - added;
  corpMsg(bad.length || over ? 'error' : 'success',
    `${added}名を受講者の欄に入れました。` + (over ? `（${CORP_MAX_SEATS}名を超えた ${over}名は入れていません）` : '')
    + (bad.length ? `メールアドレスが見つからない行がありました：${bad.slice(0, 3).join(' ／ ')}` : '') + (people.some(p => !p.name) ? 'お名前の無い行は、欄に直接入れてください。' : ''));
  if(!bad.length) ta.value = '';
}

// https://ai-security-lab.com/#corp で法人申込を直接開く（営業メールのリンク用）
// このモジュールは load のあとに走り終えることがあるので、済んでいればその場で開く
function openCorpFromHash(){ if (location.hash === '#corp') { try { openCorpModal(); } catch (e) {} } }
if (document.readyState === 'complete') openCorpFromHash();
else window.addEventListener('load', openCorpFromHash);


