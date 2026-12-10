/* ===== 申込フォーム ===== */
const PRICE_ID_MAP = {
  'ベーシック 9800円':    'price_1TJYfK2OQszM8w2hEWWM5R36',
  'スタンダード 59800円': 'price_1TP0562OQszM8w2hbUgLZ5if',
  'プレミアム 149800円':   'price_1TP05i2OQszM8w2hhNpHkmfG',
};
let currentPriceId = '';
// 申込フォームのプラン名（決済のメタデータにも入るので文字は変えない）→ course.json のプラン
const FORM_PLAN_KEY = { 'ベーシック 9800円': 'basic', 'スタンダード 59800円': 'standard', 'プレミアム 149800円': 'premium' };
const FORM_PLAN_NAME = Object.fromEntries(Object.entries(FORM_PLAN_KEY).map(([k, v]) => [v, k]));
const yen = n => '¥' + Number(n).toLocaleString('ja-JP');
let currentPlanName = '';
// 受講管理オプション（Basic 専用）。formOptionOnly：契約中の Basic にオプションだけを足す申込（ログイン中の本人）
let formOptionOnly = false;

function toggleSubmitBtn(){
  const checked = document.getElementById('form-agree').checked;
  const btn = document.getElementById('form-submit-btn');
  btn.disabled = !checked;
  btn.style.opacity = checked ? '1' : '0.5';
  btn.style.cursor = checked ? 'pointer' : 'not-allowed';
}

function openFormModal(plan, opts = {}){
  document.getElementById('form-overlay').classList.remove('hidden');
  currentPriceId = PRICE_ID_MAP[plan] || '';
  currentPlanName = plan;
  formOptionOnly = false;
  // 表記は course.json の価格と受講範囲から作る
  const key = FORM_PLAN_KEY[plan];
  const range = key ? '第1〜' + COURSE.plans[key] + '章・' + (key === 'premium' ? '全' : '') + PLAN_LESSON_COUNT[key] + 'レッスン' : '';
  document.getElementById('form-plan-label').textContent = key ? key.toUpperCase() + ' · ' + yen(COURSE.prices[key]) : plan;
  document.getElementById('legal-plan-name').textContent = key ? key.toUpperCase() + 'プラン（' + range + '）' : plan;
  document.getElementById('legal-plan-price').textContent = key ? yen(COURSE.prices[key]) + '（税込）' : '';
  // 同意チェックをリセット
  document.getElementById('form-agree').checked = false;
  toggleSubmitBtn();
  setFormMsg('','');
  // ベーシック以外はコンサルフィールドを表示
  const isConsult = key !== 'basic';
  document.getElementById('form-consult-fields').style.display = isConsult ? 'block' : 'none';
  // フィールドリセット
  ['form-name','form-company','form-tel','form-email','form-challenge'].forEach(id=>{
    const el = document.getElementById(id);
    if(el) el.value = '';
  });
  document.getElementById('form-contact-email').checked = true;
  // 受講管理オプション：Basic のときだけ選べる（価格IDが入るまでは出さない）
  const optBox = document.getElementById('form-option');
  const optCheck = document.getElementById('form-option-check');
  if(optBox) optBox.hidden = !(key === 'basic' && ADMIN_OPTION_ON_SALE);
  if(optCheck) optCheck.checked = !!(opts.option && key === 'basic' && ADMIN_OPTION_ON_SALE);
  const em = document.getElementById('form-email');
  em.readOnly = false;
  document.getElementById('form-password-note').hidden = false;
  applyFormOption();
}
// オプションの有無で、決済する価格・表示する金額・お申し込み内容の確認（特商法）を切り替える
function applyFormOption(){
  const key = FORM_PLAN_KEY[currentPlanName];
  const optCheck = document.getElementById('form-option-check');
  const priceEl = document.getElementById('form-option-price');
  if(priceEl) priceEl.textContent = yen(ADMIN_OPTION.price);
  if(!key) return;
  const range = '第1〜' + COURSE.plans[key] + '章・' + (key === 'premium' ? '全' : '') + PLAN_LESSON_COUNT[key] + 'レッスン';
  let label, name, price;
  if(formOptionOnly){
    currentPriceId = ADMIN_OPTION.priceIds.only;
    price = ADMIN_OPTION.price;
    label = '受講管理オプション（追加） · ' + yen(price);
    name = 'ご契約中の Basic プランへの受講管理オプションの追加（修了証PDFの発行など。受講範囲は変わりません）';
  } else {
    const on = key === 'basic' && ADMIN_OPTION_ON_SALE && !!(optCheck && optCheck.checked);
    currentPriceId = on ? ADMIN_OPTION.priceIds.withPlan : (PRICE_ID_MAP[currentPlanName] || '');
    price = COURSE.prices[key] + (on ? ADMIN_OPTION.price : 0);
    label = key.toUpperCase() + (on ? '＋受講管理オプション' : '') + ' · ' + yen(price);
    name = key.toUpperCase() + 'プラン（' + range + '）' + (on ? '＋受講管理オプション（修了証PDFの発行など）' : '');
  }
  document.getElementById('form-plan-label').textContent = label;
  document.getElementById('legal-plan-name').textContent = name;
  // オプションの分も受講料に含めて一本で書く（発行料などの名目に分けない）
  document.getElementById('legal-plan-price').textContent = yen(price) + '（税込）';
}
// 契約中の Basic に受講管理オプションだけを足す（ログイン中の本人。決済画面は Worker がログインを確かめて作る）
function openAdminOptionForm(){
  if(!currentUser){ openAuthModal(); return; }
  if(!ADMIN_OPTION_ON_SALE || currentUserPlan !== 'basic' || currentAdminOption) return;
  openFormModal(FORM_PLAN_NAME.basic);
  formOptionOnly = true;
  document.getElementById('form-option').hidden = true;
  const em = document.getElementById('form-email');
  em.value = currentUser.email || ''; em.readOnly = true;
  document.getElementById('form-password-note').hidden = true;
  applyFormOption();
}
document.getElementById('form-option-check')?.addEventListener('change', applyFormOption);
// 料金表の「オプション付きで申し込む」
function openBasicWithOption(){ openFormModal(FORM_PLAN_NAME.basic, { option: true }); }
// 価格IDが入ってから、料金表のオプションの案内を出す
if(ADMIN_OPTION_ON_SALE) document.querySelectorAll('[data-admin-option]').forEach(el => { el.hidden = false; });
function closeFormModal(){
  document.getElementById('form-overlay').classList.add('hidden');
}
function setFormMsg(type, text){
  const el = document.getElementById('form-msg');
  el.className = 'form-msg' + (type ? ' '+type : '');
  el.textContent = text;
}

async function submitForm(){
  const name    = document.getElementById('form-name').value.trim();
  const company = document.getElementById('form-company').value.trim();
  const tel     = document.getElementById('form-tel').value.trim();
  const email   = document.getElementById('form-email').value.trim();
  const isConsult = FORM_PLAN_KEY[currentPlanName] !== 'basic';
  const challenge = isConsult ? document.getElementById('form-challenge').value.trim() : '';
  const contactPref = isConsult ? (document.querySelector('input[name="form-contact"]:checked')?.value || 'メール') : '';

  if(!name || !tel || !email){
    setFormMsg('error','お名前・電話番号・メールアドレスは必須です。');
    return;
  }
  if(!/^[^@]+@[^@]+\.[^@]+$/.test(email)){
    setFormMsg('error','メールアドレスの形式が正しくありません。');
    return;
  }
  if(!currentPriceId){
    setFormMsg('error','プランの選択でエラーが発生しました。再度お試しください。');
    return;
  }

  const btn = document.getElementById('form-submit-btn');
  btn.disabled = true;
  btn.textContent = '処理中...';
  setFormMsg('','');

  try {
    // 申込の内容（metadata）は Stripe に残す記録だけ。プランとオプションは Worker が価格IDと支払われた明細で決める
    const payload = JSON.stringify({
      priceId: currentPriceId,
      email,
      metadata: { name, company, tel, challenge, contactPref, plan: currentPlanName + (formOptionOnly ? '（オプションの追加）' : currentPriceId === ADMIN_OPTION.priceIds.withPlan ? '＋受講管理オプション' : '') }
    });
    let data;
    if(formOptionOnly){
      // オプションだけの追加はログインが要る（Worker がログイン中の本人と Basic であることを確かめる）
      data = await apiFetch('/create-checkout', { method: 'POST', body: payload });
    } else {
      const res = await fetch(WORKER_URL + '/create-checkout', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: payload,
      });
      data = await res.json();
    }
    if(data.url){
      // GA：オプションだけの追加は新規の申込ではないので送らない
      if(!formOptionOnly) gaBeginCheckout(gaPlanOf(FORM_PLAN_KEY[currentPlanName], currentPriceId === ADMIN_OPTION.priceIds.withPlan), data.url);
      window.location.href = data.url;
    } else {
      throw new Error(data.error || '決済画面の取得に失敗しました。');
    }
  } catch(e) {
    setFormMsg('error', e.message || '送信に失敗しました。時間をおいて再度お試しください。');
    btn.disabled = false;
    btn.textContent = '決済画面へ進む →';
  }
}

/* フォームの外側クリックで閉じる */
document.getElementById('form-overlay').addEventListener('click', function(e){
  if(e.target === this) closeFormModal();
});

