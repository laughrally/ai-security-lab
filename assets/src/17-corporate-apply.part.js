/* ===== 法人一括申込 =====
   受講者情報を受け取り、Worker 経由で受講申込確認書PDFを発行する。
   価格と人数の上限は course.json（COURSE.prices・COURSE.rules.corpMaxSeats）から。Worker の CORP_PLAN も同じ値を使う。 */
const CORP_PLANS = Object.fromEntries(Object.entries(COURSE.prices).map(([p, price]) => [p, { label: p[0].toUpperCase() + p.slice(1) + 'プラン', price }]));
const CORP_MAX_SEATS = COURSE.rules.corpMaxSeats;
document.getElementById('corp-option-check')?.addEventListener('change', () => corpRecalc());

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

// 受講管理オプション（Basic 専用）を付けるか。Basic 以外を選んだら外す（Standard・Premium には同じ機能が含まれる）
function corpOptionOn(){
  const key = document.getElementById('corp-plan')?.value;
  const box = document.getElementById('corp-option'), chk = document.getElementById('corp-option-check');
  const allowed = ADMIN_OPTION_ON_SALE && ADMIN_OPTION.plans.includes(key);
  if(box) box.hidden = !allowed;
  if(chk && !allowed) chk.checked = false;
  return allowed && !!(chk && chk.checked);
}
function corpRecalc(){
  const wrap = document.getElementById('corp-rows');
  const seats = wrap ? wrap.children.length : 0;
  const plan = CORP_PLANS[document.getElementById('corp-plan')?.value] || CORP_PLANS.standard;
  const option = corpOptionOn();
  // 1名あたり（プランの価格＋オプション）× 人数。金額は Worker でも決め直す。オプションも受講料に含めて一本で書く
  const unit = plan.price + (option ? ADMIN_OPTION.price : 0);
  const total = unit * seats;
  const line = document.getElementById('corp-calc-line');
  const tot  = document.getElementById('corp-total');
  const op = document.getElementById('corp-option-price');
  if(op) op.textContent = '¥' + ADMIN_OPTION.price.toLocaleString('ja-JP');
  if(line) line.textContent = `${plan.label}${option ? '＋受講管理オプション' : ''} ¥${unit.toLocaleString('ja-JP')} × ${seats}名`;
  if(tot)  tot.textContent  = '¥' + total.toLocaleString('ja-JP');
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
  const plan         = val('corp-plan');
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
  if(!billing){ corpMsg('error','お支払いの時期をお選びください。'); return; }

  btn.disabled = true;
  const original = btn.textContent;
  btn.textContent = '送信中…';
  corpMsg('', '');
  corpShowPay(null);
  try{
    const res = await fetch(WORKER_URL + '/api/corporate/apply', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ company, contactName, contactEmail, plan, note, participants, website, billing, ...(corpOptionOn() ? { option: 'admin' } : {}) }),
    });
    const data = await res.json().catch(() => ({}));
    if(!res.ok){ throw new Error(data.error || 'お申し込みを受け付けられませんでした。'); }
    const canPay = corpShowPay(data.payUrl);
    const doc = data.pdfIssued === false
      ? '受講申込確認書は担当者より改めてお送りします。'
      : `受講申込確認書を ${contactEmail} 宛にお送りしました。`;
    const next = canPay ? '続けて、下のボタンからお支払いください。'
      : billing === 'now' ? '内容を確認のうえ、請求書をメールでお送りします。'
      : '請求書は、ご希望の時期にお送りします。準備が整いましたらご連絡ください。';
    corpMsg('success', `お申し込みを受け付けました（申込番号 ${data.appNo}）。${doc}${next}`);
    const gp = gaPlanOf(plan, corpOptionOn());
    if(gp && data.appNo) gaEvent('purchase', { transaction_id: data.appNo, plan_name: gp.plan_name, value: gp.value * participants.length, currency: 'JPY' });
    // 確認書のメールを送れなかったときは、支払いページのリンクもメールで届かない
    if(canPay && data.pdfIssued === false) document.querySelector('#corp-pay div').textContent = '次のページから、クレジットカードまたは銀行振込でお支払いいただけます。メールをお送りできなかったため、このページを保存してください。';
    btn.textContent = '受付完了';
  }catch(err){
    corpMsg('error', err.message || 'お申し込みを受け付けられませんでした。時間をおいてお試しください。');
    btn.disabled = false;
    btn.textContent = original;
  }
}

// https://ai-security-lab.com/#corp で法人申込を直接開く（営業メールのリンク用）
// このモジュールは load のあとに走り終えることがあるので、済んでいればその場で開く
function openCorpFromHash(){ if (location.hash === '#corp') { try { openCorpModal(); } catch (e) {} } }
if (document.readyState === 'complete') openCorpFromHash();
else window.addEventListener('load', openCorpFromHash);


