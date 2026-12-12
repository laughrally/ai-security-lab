/* ===== 申込フォーム（個人プラン。2026-12-12 から個人・法人の2プラン） =====
   個人プランだけをここで決済画面（Stripe）へ進める。法人プランは法人申込（17-corporate-apply）から請求書で。
   決済する金額と商品名は Worker が course.json の価格から決める（ページは plan: 'personal' だけを送る） */
const yen = n => '¥' + Number(n).toLocaleString('ja-JP');

function toggleSubmitBtn(){
  const checked = document.getElementById('form-agree').checked;
  const btn = document.getElementById('form-submit-btn');
  btn.disabled = !checked;
  btn.style.opacity = checked ? '1' : '0.5';
  btn.style.cursor = checked ? 'pointer' : 'not-allowed';
}

// 料金表などの「個人プランで申し込む」。法人プランを渡されたら法人申込を開く
function openFormModal(plan){
  if(plan === 'corporate'){ openCorpModal(); return; }
  document.getElementById('form-overlay').classList.remove('hidden');
  const price = COURSE.prices.personal;
  document.getElementById('form-plan-label').textContent = COURSE.planNames.personal + ' · ' + yen(price);
  document.getElementById('legal-plan-name').textContent = COURSE.planNames.personal + '（' + PLAN_RANGE_TEXT.personal + '・1名分）';
  document.getElementById('legal-plan-price').textContent = yen(price) + '（税込）';
  // 同意のチェックだけ戻す。入力欄は残す（開き直しや、購入済みの案内のあとに別のアドレスで申し込むとき、打ち直さなくてよいように。ページを読み込み直すと消える）
  document.getElementById('form-agree').checked = false;
  toggleSubmitBtn();
  setFormMsg('','');
}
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

  if(!name || !tel || !email){
    setFormMsg('error','お名前・電話番号・メールアドレスは必須です。');
    return;
  }
  if(!/^[^@]+@[^@]+\.[^@]+$/.test(email)){
    setFormMsg('error','メールアドレスの形式が正しくありません。');
    return;
  }

  const btn = document.getElementById('form-submit-btn');
  btn.disabled = true;
  btn.textContent = '処理中...';
  setFormMsg('','');

  try {
    // 申込の内容（metadata）は Stripe に残す記録だけ。権利は Worker が支払われた金額で決める
    const res = await aslFetch(WORKER_URL + '/create-checkout', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ plan: 'personal', email, metadata: { name, company, tel } }),
    });
    const data = await res.json().catch(() => ({}));
    // すでに受講中のアカウントがあるメールアドレス（二重の購入を防ぐ）
    if(data.alreadyPaid){
      closeFormModal();
      openAuthModal();
      document.getElementById('auth-email').value = email;
      setAuthMsg('error', data.error || 'このメールアドレスには、すでに受講中のアカウントがあります。ログインしてご利用ください。');
      return;
    }
    // 移る先は Stripe の決済画面（またはこのサイトの中）だけ。ほかのサイトへは移らない
    const safeUrl = (() => { try { const u = new URL(data.url || '', location.href); return u.origin === location.origin || (u.protocol === 'https:' && u.hostname === 'checkout.stripe.com'); } catch(_) { return false; } })();
    if(data.url && safeUrl){
      gaBeginCheckout(gaPlanOf('personal'), data.url);
      window.location.href = data.url;
    } else {
      throw new Error((data.error || '決済画面の取得に失敗しました。') + ' 時間をおいてもう一度お試しください。続くときは info@laughrally.tech までご連絡ください。');
    }
  } catch(e) {
    setFormMsg('error', e.message || '送信に失敗しました。時間をおいて再度お試しください。');
  } finally {
    // 決済画面へ移る場合以外は、ボタンを押せる状態に戻す
    if(btn.textContent === '処理中...'){ btn.disabled = false; btn.textContent = '決済画面へ進む →'; toggleSubmitBtn(); }
  }
}

/* フォームの外側クリックで閉じる */
document.getElementById('form-overlay').addEventListener('click', function(e){
  if(e.target === this) closeFormModal();
});

