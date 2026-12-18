// AI Security Lab — 受講画面と LP のスクリプト。
// 正本は assets/src/*.part.js（機能ごと）。asl-worker/course/course-sync.py が番号の順につないで assets/app.mjs を作る。
// app.mjs を直接直さないこと（check-all.sh が食い違いを止める）。つないだ全体で1つの ES モジュールになる。
// 冒頭の COURSE ブロックは course.json から書き出す
// <COURSE:BEGIN> course/course-sync.py が course.json から書き出す。手で直さない
const COURSE = {"free": ["intro", "lesson1"], "plans": {"personal": 7, "corporate": 7}, "planNames": {"personal": "個人プラン", "corporate": "法人プラン"}, "workChapters": {"personal": 7, "corporate": 7}, "prices": {"personal": 9800, "corporate": 79800}, "rules": {"quizMaxAttempts": 3, "workQuestions": 4, "testQuestions": 5, "testPass": 4, "testMaxAttempts": 3, "examQuestions": 60, "examPass": 48, "examMinutes": 60, "examCooldownHours": 24, "lessonMaxMinutes": 180, "corpMaxSeats": 50, "corpAutoMaxSeats": 9}, "chapters": [{"no": 0, "tag": "序章", "name": "なぜ今、AIセキュリティを学ぶ必要があるのか", "color": "var(--red)", "lessons": ["intro"]}, {"no": 1, "tag": "第1章", "name": "AIと情報漏洩の基礎知識", "color": "var(--red)", "lessons": ["lesson1", "lesson2", "lesson3", "lesson4"], "workGoal": "自社のAI利用実態マップ"}, {"no": 2, "tag": "第2章", "name": "ツール別リスクと設定", "color": "var(--amber)", "lessons": ["lesson5", "lesson6", "lesson7", "lesson8"], "workGoal": "入力禁止情報リスト"}, {"no": 3, "tag": "第3章", "name": "法律・著作権・ハルシネーション", "color": "var(--amber)", "lessons": ["lesson9", "lesson10", "lesson11"], "workGoal": "リスク評価シート"}, {"no": 4, "tag": "第4章", "name": "組織・ガイドライン整備", "color": "var(--blue)", "lessons": ["lesson12", "lesson13", "lesson14", "lesson15"], "workGoal": "社内AI利用ガイドライン"}, {"no": 5, "tag": "第5章", "name": "実践：事例研究とツール別ガイド", "color": "var(--blue)", "lessons": ["lesson16", "lesson17", "lesson28", "lesson29", "lesson30", "lesson31", "lesson32"], "workGoal": "AI導入計画メモ"}, {"no": 6, "tag": "第6章", "name": "AI攻撃手口と防衛策・管理者設定", "color": "var(--green)", "lessons": ["lesson18", "lesson19", "lesson20", "lesson21", "lesson22", "lesson33", "lesson34"], "workGoal": "インシデント対応フロー"}, {"no": 7, "tag": "第7章", "name": "AI技術とセキュリティの深層・開発", "color": "var(--purple)", "lessons": ["lesson23", "lesson24", "lesson25", "lesson26", "lesson27", "lesson35", "lesson36"], "workGoal": "AI活用ロードマップ"}], "titles": {"intro": "序章：なぜ今学ぶか", "lesson1": "入力情報はどこへ行くのか", "lesson2": "学習オフ設定の意味と限界", "lesson3": "シャドーAIとは何か", "lesson4": "クラウドAIとオンプレAIの違い", "lesson5": "ChatGPT各プランの違い", "lesson6": "Claude・Gemini・Copilot比較", "lesson7": "社外秘・個人情報の判断基準", "lesson8": "業種別リスク事例", "lesson9": "AIと個人情報保護法", "lesson10": "著作権侵害になるケース", "lesson11": "ハルシネーションと法的責任", "lesson12": "ガイドライン作成テンプレート", "lesson13": "インシデント初動対応フロー", "lesson14": "中小企業の最低限の体制", "lesson15": "今日からできる10のアクション", "lesson16": "よくある事例集（20事例）", "lesson17": "主要AIツール完全比較", "lesson18": "AIを使ったフィッシング詐欺", "lesson19": "プロンプトインジェクション攻撃", "lesson20": "ディープフェイクと音声詐欺", "lesson21": "AIエージェント・自動化ツールのリスク", "lesson22": "インシデント対応ロールプレイ", "lesson23": "LLMの仕組み入門", "lesson24": "プロンプトエンジニアリング基礎", "lesson25": "RAG・ファインチューニングのリスク", "lesson26": "業種別AIロードマップ", "lesson27": "MCPとAIエージェント最前線", "lesson28": "ChatGPTを安全に使う", "lesson29": "GeminiとGoogle Workspace", "lesson30": "CopilotとMicrosoft 365", "lesson31": "Claudeを安全に使う", "lesson32": "MetaのMuseとSNSのAI", "lesson33": "AIブラウザとエージェント機能", "lesson34": "管理者のための設定集", "lesson35": "Claude Codeを安全に使う", "lesson36": "AIコーディングと秘密情報"}, "legacyPlans": ["basic", "standard", "premium"], "corporate": {"seatsIncluded": 5, "extraSeatPrice": 9800}, "examName": "生成AI情報漏洩対策検定"};
const FREE_TABS = COURSE.free;
// 受講順の内部ID（序章を除く）。内部IDは追加順なので番号順ではない。表示番号はこの並び順
const ALL_LESSONS_LIST = COURSE.chapters.filter(c => c.no >= 1).flatMap(c => c.lessons);
const PLAN_LESSON_COUNT = Object.fromEntries(Object.entries(COURSE.plans).map(([p, n]) => [p, COURSE.chapters.filter(c => c.no >= 1 && c.no <= n).reduce((s, c) => s + c.lessons.length, 0)]));
const PLAN_RANGE_LABEL = Object.fromEntries(Object.entries(COURSE.plans).map(([p, n]) => [p, '第1〜' + n + '章']));
const _chLessons = (lo, hi) => COURSE.chapters.filter(c => c.no > lo && c.no <= hi).flatMap(c => c.lessons);
const _works = (lo, hi) => Array.from({ length: Math.max(0, hi - lo) }, (_, i) => 'work' + (lo + i + 1));
// 有料のプラン（2026-12-12 から個人・法人。旧プランも受講範囲は同じ＝全課程）。無料登録（free）と未ログインは無料公開のレッスンだけ
const PAID_PLANS = [...Object.keys(COURSE.plans), ...COURSE.legacyPlans];
const isPaidPlan = (p) => PAID_PLANS.includes(p);
// 受講範囲・表記を引くときのプラン。旧プランは個人プランと同じ扱い
const planKey = (p) => COURSE.legacyPlans.includes(p) ? 'personal' : p;
// 法人プランの金額：1社の価格に含む人数を超えた分だけ、1名あたりの追加料金を足す
const corpTotal = (seats) => COURSE.prices.corporate + Math.max(0, seats - COURSE.corporate.seatsIncluded) * COURSE.corporate.extraSeatPrice;
// 各章の最後のレッスン → 章番号（章末ワークをその後ろに挟む）
const CH_END = Object.fromEntries(COURSE.chapters.filter(c => c.no >= 1).map(c => [c.lessons[c.lessons.length - 1], c.no]));
const LESSON_LABELS = Object.fromEntries([['intro', COURSE.titles.intro], ...ALL_LESSONS_LIST.map((id, i) => [id, 'L' + String(i + 1).padStart(2, '0') + '：' + COURSE.titles[id]])]);
const CHAPTER_DATA = COURSE.chapters.map(c => Object.assign({ tag: c.tag, name: c.name, lessons: c.lessons, color: c.color }, c.badge ? { plan: c.badge } : {}));
// 章ごとの最初のレッスン（内部番号）と、表示番号での範囲（例：L23〜L29）
const CH_FIRST_LESSON = Object.fromEntries(COURSE.chapters.filter(c => c.no >= 1).map(c => [c.no, parseInt(c.lessons[0].slice(6), 10)]));
const CH_RANGE_LABEL = Object.fromEntries(COURSE.chapters.filter(c => c.no >= 1).map(c => { const a = ALL_LESSONS_LIST.indexOf(c.lessons[0]) + 1, b = ALL_LESSONS_LIST.indexOf(c.lessons[c.lessons.length - 1]) + 1; return [c.no, 'L' + String(a).padStart(2, '0') + '〜L' + String(b).padStart(2, '0')]; }));
const WORK_CHAPTERS = Object.fromEntries(COURSE.chapters.filter(c => c.workGoal).map(c => [c.no, { name: c.name, goal: c.workGoal, lessons: CH_RANGE_LABEL[c.no] }]));
// 標準学習時間と受講範囲の表記（受講実績レポート・修了証の表示に使う）
const PLAN_HOURS = {"personal": "約18時間10分", "corporate": "約18時間10分"};
const PLAN_RANGE_TEXT = {"personal": "序章＋第1〜7章（全36レッスン）＋章末ワーク・確認テスト（全7章）＋生成AI情報漏洩対策検定", "corporate": "序章＋第1〜7章（全36レッスン）＋章末ワーク・確認テスト（全7章）＋生成AI情報漏洩対策検定"};
const PLAN_LABELS_JA = Object.fromEntries(Object.keys(COURSE.plans).map(p => [p, { name: COURSE.planNames[p], range: PLAN_RANGE_TEXT[p], hours: PLAN_HOURS[p] }]));
// <COURSE:END>

// HTML に文字を入れるときのエスケープ
function escHtml(t){ return String(t == null ? '' : t).replace(/[&<>"']/g, c => ({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c])); }
// CSV の1セル：数式として解釈されうる先頭（= + - @ タブ 改行）を無害化し、ダブルクォートで囲む
function csvCell(v){ let t = String(v == null ? '' : v); if(/^[=+\-@\t\r]/.test(t)) t = "'" + t; return '"' + t.replace(/"/g, '""') + '"'; }
window.escHtml = escHtml;
// 端末への保存（localStorage）の読み書き。
const store = {
  get(k, def = null){ try { const v = localStorage.getItem(k); return v == null ? def : v; } catch(e){ return def; } },
  getJSON(k, def){ try { const v = localStorage.getItem(k); return v == null ? def : JSON.parse(v); } catch(e){ return def; } },
  set(k, v){ try { localStorage.setItem(k, typeof v === 'string' ? v : JSON.stringify(v)); } catch(e){} },
  remove(k){ try { localStorage.removeItem(k); } catch(e){} },
};

// バージョンを固定する。@2 のままだとCDN側の更新がそのまま本番に入るため。Supabase のライブラリは自前で配信する。
// 外部の配信元の改ざんや停止の影響を受けないように。取得時に jsDelivr と unpkg の SHA-256 が一致することを確かめた
const { createClient } = window.supabase;



// ---- インラインのイベントハンドラ（onclick="…"）を、CSP で 'unsafe-inline' を外しても動かす----
// ページ・目次・レッスン本文（DB から配信）には onclick="switchTab('lesson3');return false;" のような書き方が
// 多数あり、すべてを書き換えるのは本文の入れ直しも要る。そこで、ブラウザがインラインの実行を止めているときだけ、
// 属性の文字を小さな構文解析器で読み、決まった形の呼び出しだけを実行する。
//   使える形：関数(引数, …) ／ window.関数(…) ／ return 式 ／ if(event.target===this) 文
//   引数：'文字列' "文字列" 数 true false null this event this.value document.querySelector('…')
//   呼べる関数：90-inline-actions の INLINE_ACTIONS にある名前だけ（それ以外は fetch も自前の関数も呼べない）
function scrollToId(id){ const el = document.getElementById(id); if(el) el.scrollIntoView({ behavior: 'smooth' }); }
const inlineShim = (() => {
  // 呼べるのは INLINE_ACTIONS（90-inline-actions）にある名前だけ。一覧は呼ぶときに参照する（このファイルより後で定義されるため）
  const action = (name) => (typeof INLINE_ACTIONS !== 'undefined' && Object.prototype.hasOwnProperty.call(INLINE_ACTIONS, name)) ? INLINE_ACTIONS[name] : null;
  function tokenize(src){
    const t = []; let i = 0;
    while(i < src.length){
      const c = src[i];
      if(/\s/.test(c)){ i++; continue; }
      if(c === "'" || c === '"'){
        let j = i + 1, v = '';
        while(j < src.length && src[j] !== c){ if(src[j] === '\\'){ j++; } v += src[j]; j++; }
        if(j >= src.length) throw new Error('文字列が閉じていない');
        t.push({ k: 's', v }); i = j + 1; continue;
      }
      const num = /^-?\d+(\.\d+)?/.exec(src.slice(i));
      if(num && (c === '-' || /\d/.test(c))){ t.push({ k: 'n', v: Number(num[0]) }); i += num[0].length; continue; }
      const id = /^[A-Za-z_$][\w$]*(\.[A-Za-z_$][\w$]*)*/.exec(src.slice(i));
      if(id){ t.push({ k: 'i', v: id[0] }); i += id[0].length; continue; }
      if(src.startsWith('===', i)){ t.push({ k: 'p', v: '===' }); i += 3; continue; }
      if('(),;'.includes(c)){ t.push({ k: 'p', v: c }); i++; continue; }
      throw new Error('使えない文字: ' + c);
    }
    return t;
  }
  // dry が true なら、構文と呼べる関数かを確かめるだけで実行しない（テスト用）
  function run(code, el, ev, dry){
    const t = tokenize(code); let p = 0;
    const peek = () => t[p], eat = (v) => { const x = t[p]; if(!x || (v !== undefined && x.v !== v)) throw new Error('構文: ' + code); p++; return x; };
    function value(){
      const x = eat();
      if(x.k === 's' || x.k === 'n') return x.v;
      if(x.k !== 'i') throw new Error('値: ' + code);
      if(x.v === 'true') return true;
      if(x.v === 'false') return false;
      if(x.v === 'null') return null;
      if(x.v === 'this') return el;
      if(x.v === 'event') return ev;
      if(x.v === 'this.value') return el && el.value;
      if(x.v === 'event.target') return ev && ev.target;
      if(x.v === 'document.querySelector'){ eat('('); const sel = value(); eat(')'); return dry ? null : document.querySelector(String(sel)); }
      if(peek() && peek().v === '('){ return call(x.v); }
      throw new Error('値: ' + x.v);
    }
    function call(name){
      const fname = name.startsWith('window.') ? name.slice(7) : name;
      if(fname.includes('.')) throw new Error('呼べない: ' + name);
      const fn = action(fname);
      if(typeof fn !== 'function') throw new Error('呼べない: ' + name);
      eat('('); const args = [];
      if(peek() && peek().v !== ')'){ args.push(value()); while(peek() && peek().v === ','){ eat(','); args.push(value()); } }
      eat(')');
      return dry ? undefined : fn.apply(el, args);
    }
    function stmt(){
      const x = peek();
      if(!x) return undefined;
      if(x.k === 'i' && x.v === 'return'){ eat(); return { ret: value() }; }
      if(x.k === 'i' && x.v === 'if'){
        eat(); eat('('); const a = value(); eat('==='); const b = value(); eat(')');
        if(a === b || dry) return stmt(); else { while(peek() && peek().v !== ';') eat(); return undefined; }
      }
      value(); return undefined;
    }
    let r;
    while(p < t.length){
      const s = stmt();
      if(s && 'ret' in s){ r = s.ret; break; }
      if(peek() && peek().v === ';') eat(';');
    }
    return r;
  }
  // ブラウザがインラインのハンドラを実行するかを確かめる（実行するなら何もしない＝二重に動かさない）
  let native = false;
  try {
    const probe = document.createElement('div');
    probe.setAttribute('onclick', 'window.__aslInlineOk=1');
    probe.click();
    native = window.__aslInlineOk === 1;
    delete window.__aslInlineOk;
  } catch(e){}
  if(!native){
    const handle = (type) => (ev) => {
      for(let el = ev.target; el && el !== document; el = el.parentElement){
        if(!(el instanceof Element)) continue;
        const code = el.getAttribute('on' + type);
        if(!code) continue;
        try {
          if(run(code, el, ev) === false) ev.preventDefault();
        } catch(e){ console.error('ハンドラを実行できません:', code, e.message); }
        if(ev.cancelBubble) break;
      }
    };
    ['click', 'change', 'input'].forEach(type => document.addEventListener(type, handle(type)));
  }
  return { native, run };
})();
window.__inlineShim = inlineShim;

// 通信そのものが失敗したとき（圏外・Wi-Fi 切れ・広告ブロック等）に、ブラウザの英語のエラー（Failed to fetch など）を出さない
const NET_ERR_MSG = '通信できませんでした。インターネットにつながっているか確かめて、もう一度お試しください。';
async function aslFetch(url, opts){
  try { return await fetch(url, opts); }
  catch(e){ const err = new Error(NET_ERR_MSG); err.network = true; throw err; }
}

// 申込・ログインの画面を開いたら、読み上げソフトやキーボードで使う人のために、画面の中へ移る。閉じたら押したボタンへ戻す
// （入力欄に直接移るとスマホでキーボードが開いてしまうので、枠そのものに移る）
(() => {
  const opener = {};
  ['form-overlay', 'corp-overlay', 'auth-overlay'].forEach(id => {
    const ov = document.getElementById(id);
    if(!ov) return;
    const box = ov.querySelector('.form-box, .auth-box') || ov;
    if(!box.hasAttribute('tabindex')) box.setAttribute('tabindex', '-1');
    let open = !ov.classList.contains('hidden');
    new MutationObserver(() => {
      const now = !ov.classList.contains('hidden');
      if(now === open) return;
      open = now;
      if(now){
        opener[id] = document.activeElement;
        setTimeout(() => { if(!box.contains(document.activeElement)) box.focus({ preventScroll: true }); }, 0);
      } else {
        const back = opener[id]; opener[id] = null;
        const lost = box.contains(document.activeElement) || document.activeElement === document.body;
        if(lost && back && back !== document.body && document.contains(back) && back.offsetParent !== null){
          try { back.focus({ preventScroll: true }); } catch(_){}
        }
      }
    }).observe(ov, { attributes: true, attributeFilter: ['class'] });
  });
})();

// 線のアイコン。index.html の先頭にある <symbol id="i-名前"> を使う（2026-12-18。絵文字のアイコンをやめた）
function ic(name){ return '<svg class="ic" aria-hidden="true"><use href="#i-' + name + '"/></svg>'; }
// 文章の中の絵文字を外す（✓ ✕ ☐ ☑ は記号として残す）。レッスン本文はデータベースから届くので、表示するときに外す
const EMOJI_RE = /(?:[\u{1F100}-\u{1F2FF}\u{1F300}-\u{1FAFF}\u{2600}-\u{2604}\u{2607}-\u{260F}\u{2612}-\u{26FF}\u{2702}\u{2705}\u{2708}-\u{270D}\u{270F}\u{2712}\u{2728}\u{2733}\u{2734}\u{2744}\u{2747}\u{274C}\u{274E}\u{2753}-\u{2755}\u{2757}\u{2763}\u{2764}\u{2795}-\u{2797}\u{27B0}\u{27BF}\u{2B05}-\u{2B07}\u{2B1B}\u{2B1C}\u{2B50}\u{2B55}\u{23E9}-\u{23FA}\u{231A}\u{231B}])\u{FE0F}?\u{20E3}?[ \u3000]?/gu;
function stripEmoji(s){ return String(s).replace(EMOJI_RE, ''); }
function stripEmojiIn(root){
  if(!root) return;
  const w = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, {
    acceptNode: n => (n.parentNode && /^(SCRIPT|STYLE|TEXTAREA|CODE|PRE)$/.test(n.parentNode.nodeName)) ? NodeFilter.FILTER_REJECT : NodeFilter.FILTER_ACCEPT
  });
  const list = [];
  while(w.nextNode()) list.push(w.currentNode);
  for(const n of list){ EMOJI_RE.lastIndex = 0; if(EMOJI_RE.test(n.nodeValue)){ EMOJI_RE.lastIndex = 0; n.nodeValue = n.nodeValue.replace(EMOJI_RE, ''); } }
  // 小見出しの「CHAPTER 02 // LESSON 05」「// 図1 …」を日本語の書き方に
  root.querySelectorAll('.leye,.dbtit,.fig-t,.seye,.ref-tit,.qlbl').forEach(el => {
    if(el.children.length) return;
    let s = el.textContent;
    s = s.replace(/^\s*\/\/\s*/, '');
    s = s.replace(/^CHAPTER\s*0?(\d+)\s*\/\/\s*LESSON\s*(\d+)$/i, (m, c, l) => `第${c}章　レッスン${l}`);
    s = s.replace(/^[A-Z][A-Z0-9 ]*\s*\/\/\s*/, '');
    if(s !== el.textContent) el.textContent = s;
  });
}
