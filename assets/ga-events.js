/* GA4 のイベント（全ページ共通。2026-12-11）。gtag.js を読み込んだページに置く。
   ・LINE（lin.ee）へのリンクのクリック → line_click（link_location：置いてあるページのパス）
   ・問い合わせ（mailto:）のクリック     → contact_click
   クリックは document でまとめて拾う（あとから画面に足されるリンクも数える）。
   記事ページは asl-worker/articles-src/build.py が読み込みを書き出す。 */
(function () {
  function send(name, params) {
    try { if (typeof window.gtag === 'function') window.gtag('event', name, params || {}); } catch (e) {}
  }
  document.addEventListener('click', function (e) {
    var a = e.target && e.target.closest ? e.target.closest('a[href]') : null;
    if (!a) return;
    var href = a.getAttribute('href') || '';
    if (/^https?:\/\/lin\.ee\//i.test(href)) send('line_click', { link_location: location.pathname });
    else if (/^mailto:/i.test(href)) send('contact_click', { link_location: location.pathname });
  }, true);
})();
