/* ===== GA4 のイベント（2026-12-11。仕様：GA計測 設定仕様 2026-12-10） =====
   受講画面（index.html）で送るもの：lesson_view・begin_checkout・purchase（個人の申込と法人申込）。
   LINE・問い合わせのリンクのクリックは /assets/ga-events.js（全ページ共通）が送る。
   プラン名は personal / corporate（2026-12-12 から）。金額は course.json の価格から（法人は人数で決まる corpTotal）。 */
function gaEvent(name, params){
  try { if(typeof window.gtag === 'function') window.gtag('event', name, params || {}); } catch(e){}
}
// プラン → GA のプラン名と金額
function gaPlanOf(key){
  if(!key || !COURSE.prices[key]) return null;
  return { plan_name: key, value: COURSE.prices[key] };
}
// 無料レッスン（序章・L01）の表示。lesson_id は intro / lesson01
function gaLessonView(tabId){
  if(!FREE_TABS.includes(tabId)) return;
  const n = tabId === 'intro' ? 0 : ALL_LESSONS_LIST.indexOf(tabId) + 1;
  gaEvent('lesson_view', { lesson_id: n ? 'lesson' + String(n).padStart(2, '0') : 'intro' });
}
// 決済画面へ移る直前。Stripe から戻ったときに purchase を1回だけ送るため、申込の中身をこのタブ（sessionStorage の asl_ga_checkout）に控える。
// 戻りの処理（03-auth の initSupabase）はこのファイルより先に走るので、ここでは const を使わない（関数だけにする）
function gaBeginCheckout(plan, checkoutUrl){
  if(!plan) return;
  gaEvent('begin_checkout', { plan_name: plan.plan_name, value: plan.value, currency: 'JPY' });
  // transaction_id は Stripe の決済セッションID（決済画面のURLに入っている cs_…）
  const m = String(checkoutUrl || '').match(/\/(cs_(?:live|test)_[A-Za-z0-9]+)/);
  try {
    sessionStorage.setItem('asl_ga_checkout', JSON.stringify({ id: m ? m[1] : 'asl-' + Date.now(), plan_name: plan.plan_name, value: plan.value }));
  } catch(e){}
}
// ?payment=success で戻ったとき。控えがなければ送らない（読み込み直しても、控えを消すので二重に数えない）
function gaPurchaseFromReturn(){
  let p = null;
  try { p = JSON.parse(sessionStorage.getItem('asl_ga_checkout') || 'null'); sessionStorage.removeItem('asl_ga_checkout'); } catch(e){}
  if(!p || !p.id || !p.plan_name) return;
  gaEvent('purchase', { transaction_id: p.id, plan_name: p.plan_name, value: p.value, currency: 'JPY' });
}
function gaClearCheckout(){ try { sessionStorage.removeItem('asl_ga_checkout'); } catch(e){} }
window.gaLessonView = gaLessonView;
window.gaPlanOf = gaPlanOf;
