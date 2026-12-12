/*
 * 新春おみくじ（2026-12-12 院長のご依頼。最初は 2027 年・未年）。omikuji.css とセット。
 *
 * ■ 流れ
 *   期間中、ホームのいちばん上（名前の帯のすぐ下）に「🐑 新春おみくじ」のカードを出す。
 *   押すと羊が歩いてきて、おみくじの筒を振り、棒が出て、紙が開いて結果が出る。
 *   結果はマイページにも出る。景品は、受付でお客様ご本人が「受付で使用する」を押すと使用済みになり、
 *   ホームとマイページから消える（院長の依頼 2026-12-12）。押し間違いは管理画面で戻せる。
 *
 * ■ 決めごと
 *   - 当たりはずれはサーバーが決める（services/manage/apps/omikuji）。アプリは見せるだけ。
 *   - 1人1回。本人の確認はログインのときの署名つきの札（mayumi_member_auth_token。母乳外来と同じ）。
 *     札が無い方（古いログインのまま）には「入口からログインし直すと引けます」と案内する。
 *   - 期間が終わっても、景品が当たってまだ使っていない方には、使える期限までカードを残す。
 *   - 羊・筒・紙はこのファイルの中の絵（SVG）。あとで画像に差し替えるときは IMAGES に住所を入れる。
 *   - ことばに効能をうたう言葉は入れない（サーバー側 kuji.py の決まり）。
 *
 * ■ app.js とのつながり
 *   app.js には手を入れない（公開版の app.js は develop と違うため、このファイルだけで完結させる）。
 *   API_URL・_profile は app.js のものを使う（無ければ自前で代わりをする）。
 */
(function () {
  'use strict';

  // 画像に差し替えるとき（ChatGPT などで作った透過PNG）は、ここに住所を入れる。空なら中の絵を使う
  // 2026-12-12 院長が Gemini で作った絵（羊・筒・顔）。元は ~/Desktop/Gemini生成画像/。
  // 羊と筒を別の絵にしてあるのは、筒だけを振るため（1枚の絵だと羊ごと揺れてしまう）
  var IMAGES = { sheep: 'img/omikuji/sheep.png', box: 'img/omikuji/box.png', icon: 'img/omikuji/icon.png' };

  var cardEl = null;
  var current = null; // サーバーから受け取った omikuji
  var busy = false;

  function apiUrl() {
    // 管理画面の「お客様の画面」（/manage/preview/…）で開いているときは、その管理画面のサーバーへ。
    // 確認用の管理画面なら確認用のサーバー（確認用のデータ）で引ける。本番のデータに試しの記録を作らないため
    // （院長「確認用でためす」2026-12-12）
    if (location.pathname.indexOf('/manage/preview/') === 0) return location.origin + '/api';
    try { if (typeof API_URL === 'string' && API_URL) return API_URL; } catch (e) { }
    return 'https://mayumi-api.tail8efe0d.ts.net/api';
  }

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function memberId() {
    try { if (typeof _profile !== 'undefined' && _profile && _profile.memberId) return String(_profile.memberId); } catch (e) { }
    try { return localStorage.getItem('member_id') || ''; } catch (e) { return ''; }
  }

  function memberToken() {
    try { return localStorage.getItem('mayumi_member_auth_token') || ''; } catch (e) { return ''; }
  }

  async function post(body) {
    var res = await fetch(apiUrl(), {
      method: 'POST',
      // CORS の下見を起こさないよう text/plain（app.js の postToGAS と同じ）
      headers: { 'Content-Type': 'text/plain' },
      body: JSON.stringify(Object.assign({ memberId: memberId(), memberToken: memberToken() }, body))
    });
    return res.json();
  }

  function md(iso) {
    if (!iso) return '';
    var m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
    if (!m) return '';
    return Number(m[2]) + '月' + Number(m[3]) + '日';
  }

  function endLabel(o) {
    // 23:59 終わりなら日付だけ。サーバーは日時で持つ
    try {
      var d = new Date(o.closesAt);
      return (d.getMonth() + 1) + '月' + d.getDate() + '日';
    } catch (e) { return ''; }
  }

  // ===== 絵（SVG）=====

  function sheepSvg() {
    if (IMAGES.sheep && IMAGES.box) {
      // 絵の羊の前足（左右）のあいだに筒を持たせ、前足の形を筒の上に重ねる
      return '<div class="omk-img-wrap">' +
        '<img class="omk-body-img" src="' + esc(IMAGES.sheep) + '" alt="">' +
        '<div class="omk-box omk-img-box"><div class="omk-stick omk-img-stick"></div>' +
        '<img src="' + esc(IMAGES.box) + '" alt="">' +
        '<span class="omk-hoof l"></span><span class="omk-hoof r"></span></div></div>';
    }
    var wool = '';
    [[60, 112, 30], [100, 100, 36], [140, 112, 30], [70, 140, 30], [130, 140, 30], [100, 146, 32],
      [50, 132, 22], [150, 132, 22]].forEach(function (c) {
      wool += '<circle cx="' + c[0] + '" cy="' + c[1] + '" r="' + c[2] + '" fill="#fffdf7" stroke="#eadfcd" stroke-width="2"/>';
    });
    return '' +
      '<svg viewBox="0 0 200 200" xmlns="http://www.w3.org/2000/svg" aria-hidden="true">' +
      '<ellipse cx="100" cy="192" rx="56" ry="7" fill="rgba(120,80,40,.15)"/>' +
      '<g class="omk-legs"><rect x="72" y="166" width="16" height="24" rx="7" fill="#6b4f3a"/>' +
      '<rect x="112" y="166" width="16" height="24" rx="7" fill="#6b4f3a"/></g>' +
      '<g class="omk-body">' + wool + '</g>' +
      // 筒（棒は筒の後ろから出る）
      '<g class="omk-box">' +
      '<g class="omk-stick"><rect x="104" y="92" width="7" height="34" rx="3" fill="#d9b27c"/>' +
      '<rect x="104" y="92" width="7" height="8" rx="3" fill="#c8553d"/></g>' +
      '<rect x="78" y="112" width="44" height="58" rx="6" fill="#c8553d"/>' +
      '<rect x="78" y="112" width="44" height="58" rx="6" fill="none" stroke="#9e3e2a" stroke-width="2"/>' +
      '<ellipse cx="100" cy="113" rx="22" ry="6" fill="#e07a5f" stroke="#9e3e2a" stroke-width="2"/>' +
      '<ellipse cx="107" cy="113" rx="4" ry="2" fill="#5b2a1a"/>' +
      ['お', 'み', 'く', 'じ'].map(function (ch, i) {
        return '<text x="100" y="' + (129 + i * 11) + '" font-size="9.5" font-weight="700" fill="#fff" text-anchor="middle">' + ch + '</text>';
      }).join('') +
      '<circle cx="78" cy="140" r="9" fill="#fffdf7" stroke="#eadfcd" stroke-width="2"/>' +
      '<circle cx="122" cy="140" r="9" fill="#fffdf7" stroke="#eadfcd" stroke-width="2"/>' +
      '</g>' +
      // 顔
      '<g class="omk-face">' +
      '<ellipse cx="62" cy="64" rx="17" ry="8" fill="#f3d0b8" transform="rotate(-20 62 64)"/>' +
      '<ellipse cx="138" cy="64" rx="17" ry="8" fill="#f3d0b8" transform="rotate(20 138 64)"/>' +
      '<circle cx="86" cy="40" r="13" fill="#fffdf7" stroke="#eadfcd" stroke-width="2"/>' +
      '<circle cx="100" cy="34" r="14" fill="#fffdf7" stroke="#eadfcd" stroke-width="2"/>' +
      '<circle cx="114" cy="40" r="13" fill="#fffdf7" stroke="#eadfcd" stroke-width="2"/>' +
      '<ellipse cx="100" cy="66" rx="29" ry="26" fill="#f8e2d0"/>' +
      '<g class="omk-blink"><ellipse cx="89" cy="64" rx="3.4" ry="4.4" fill="#3b2a20"/>' +
      '<ellipse cx="111" cy="64" rx="3.4" ry="4.4" fill="#3b2a20"/></g>' +
      '<circle cx="82" cy="74" r="5" fill="#f4b6b0" opacity=".8"/><circle cx="118" cy="74" r="5" fill="#f4b6b0" opacity=".8"/>' +
      '<path d="M94 76 Q100 82 106 76" fill="none" stroke="#7a4a35" stroke-width="2.2" stroke-linecap="round"/>' +
      '</g></svg>';
  }

  function iconSvg() {
    if (IMAGES.icon) return '<img src="' + esc(IMAGES.icon) + '" alt="" style="width:100%">';
    return '<svg viewBox="0 0 60 60" aria-hidden="true">' +
      '<circle cx="30" cy="30" r="29" fill="#fff" stroke="#f0dcc4"/>' +
      '<ellipse cx="15" cy="30" rx="8" ry="4" fill="#f3d0b8" transform="rotate(-20 15 30)"/>' +
      '<ellipse cx="45" cy="30" rx="8" ry="4" fill="#f3d0b8" transform="rotate(20 45 30)"/>' +
      '<circle cx="24" cy="18" r="7" fill="#fffdf7" stroke="#eadfcd"/><circle cx="30" cy="15" r="7.5" fill="#fffdf7" stroke="#eadfcd"/>' +
      '<circle cx="36" cy="18" r="7" fill="#fffdf7" stroke="#eadfcd"/>' +
      '<ellipse cx="30" cy="33" rx="14" ry="13" fill="#f8e2d0"/>' +
      '<ellipse cx="25" cy="32" rx="1.8" ry="2.3" fill="#3b2a20"/><ellipse cx="35" cy="32" rx="1.8" ry="2.3" fill="#3b2a20"/>' +
      '<path d="M27 38 Q30 41 33 38" fill="none" stroke="#7a4a35" stroke-width="1.5" stroke-linecap="round"/></svg>';
  }

  function decoSvg() {
    // 梅の小枝（飾り）
    return '<svg viewBox="0 0 50 60" aria-hidden="true"><path d="M5 58 Q18 40 22 22 Q26 10 40 4" fill="none" stroke="#7a5a40" stroke-width="3" stroke-linecap="round"/>' +
      [[22, 24], [36, 8], [14, 44]].map(function (p) {
        return '<g transform="translate(' + p[0] + ' ' + p[1] + ')">' +
          [0, 72, 144, 216, 288].map(function (a) {
            return '<circle r="4.2" fill="#f4a6b4" transform="rotate(' + a + ') translate(0 -4.5)"/>';
          }).join('') + '<circle r="2.2" fill="#f6d36b"/></g>';
      }).join('') + '</svg>';
  }

  // ===== ホームのカード =====

  function prizeUsable(o) {
    var d = o && o.draw;
    return !!(d && d.prize && !d.used &&
      (!o.prizeExpiresOn || new Date() <= new Date(o.prizeExpiresOn + 'T23:59:59')));
  }

  // ホームのカード: 引く前（期間中）・景品がまだ使える・はずれの結果（期間中）のときに出す。
  // 景品を使ったら出さない（院長「使用済みになったら画面から消えるように」）
  function shouldShow(o) {
    if (!o) return false;
    var d = o.draw;
    if (!d) return o.state === 'open';
    if (d.prize) return prizeUsable(o);
    return o.state === 'open';
  }

  // マイページ: 引いたあと、カードと同じ間だけ出す
  function shouldShowMypage(o) {
    return !!(o && o.draw && shouldShow(o));
  }

  function renderCard() {
    var home = document.getElementById('page-home');
    var banner = document.getElementById('homeBanner');
    if (!home) return;
    if (!shouldShow(current)) {
      if (cardEl) { cardEl.remove(); cardEl = null; }
      return;
    }
    if (!cardEl) {
      cardEl = document.createElement('div');
      cardEl.className = 'omk-card';
      if (banner && banner.parentNode) banner.parentNode.insertBefore(cardEl, banner.nextSibling);
      else home.insertBefore(cardEl, home.firstChild);
    }
    var o = current;
    var d = o.draw;
    var sub, btn;
    if (d) {
      sub = d.prize
        ? '🎁 ' + esc(d.prize) + (d.used ? '（お受け取り済み）' : (o.prizeExpiresOn ? '｜' + md(o.prizeExpiresOn) + 'まで' : ''))
        : esc(d.message);
      btn = '<button type="button" class="omk-card-btn ghost" data-omk-open>結果を見る</button>';
    } else if (!o.signedIn) {
      // ログインの札が無い・切れている方（前のログインから90日たった方など）。
      // ボタン1つで入口へ。入り直してアプリに戻ると、おみくじの画面が自動で開く（院長「いちばん大事」2026-12-12）
      sub = 'おみくじを引くには、もう一度ログインが必要です。「ログインし直す」から入り直すと、すぐ引けます。';
      btn = '<button type="button" class="omk-card-btn" data-omk-relogin>ログインし直す</button>';
    } else {
      sub = endLabel(o) + 'まで・おひとりさま1回。羊がおみくじを運んできます🐑';
      btn = '<button type="button" class="omk-card-btn" data-omk-open>引く</button>';
    }
    cardEl.innerHTML =
      '<div class="omk-card-icon">' + iconSvg() + '</div>' +
      '<div class="omk-card-body"><div class="omk-card-title">' + esc(d ? 'おみくじの結果：' + d.rank : o.title) + '</div>' +
      '<div class="omk-card-sub">' + sub + '</div></div>' + btn;
    var b = cardEl.querySelector('[data-omk-open]');
    if (b) b.addEventListener('click', openModal);
    var r = cardEl.querySelector('[data-omk-relogin]');
    if (r) r.addEventListener('click', relogin);
  }

  function renderAll() {
    renderCard();
    renderMypage();
  }

  // ===== マイページ =====

  var mypageEl = null;

  function renderMypage() {
    var page = document.getElementById('page-mypage');
    if (!page) return;
    if (!shouldShowMypage(current)) {
      if (mypageEl) { mypageEl.remove(); mypageEl = null; }
      return;
    }
    if (!mypageEl) {
      mypageEl = document.createElement('div');
      mypageEl.className = 'omk-mypage';
      var banner = document.getElementById('mypageBanner');
      if (banner && banner.parentNode) banner.parentNode.insertBefore(mypageEl, banner.nextSibling);
      else page.insertBefore(mypageEl, page.firstChild);
    }
    var o = current;
    mypageEl.innerHTML =
      '<div class="omk-mypage-head"><span class="omk-mypage-icon">' + iconSvg() + '</span>' + esc(o.title) + '</div>' +
      '<div class="omk-mypage-rank">' + esc(o.draw.rank) + '</div>' +
      '<p class="omk-msg">' + esc(o.draw.message) + '</p>' + prizeHtml(o);
    bindUse(mypageEl);
  }

  // ===== 景品を使う（受付で、お客様ご本人が押す）=====

  function prizeHtml(o) {
    var d = o.draw;
    if (!d || !d.prize) return '';
    if (d.used) {
      return '<div class="omk-prize">🎁 景品<b>' + esc(d.prize) + '</b><small class="used">お受け取り済みです。ありがとうございました。</small></div>';
    }
    return '<div class="omk-prize">🎁 景品<b>' + esc(d.prize) + '</b>' +
      '<small>' + esc(d.prizeDetail || '受付でこの画面をお見せください。') + '</small>' +
      (o.prizeExpiresOn ? '<small>' + md(o.prizeExpiresOn) + 'までお使いいただけます</small>' : '') +
      '<button type="button" class="omk-use-btn" data-omk-use>受付で使用する</button>' +
      '<small class="omk-use-note">受付のスタッフの前で押してください</small></div>';
  }

  function bindUse(root) {
    var b = root.querySelector('[data-omk-use]');
    if (b) b.addEventListener('click', function () { usePrize(b); });
  }

  async function askUse() {
    var msg = '受付のスタッフに画面を見せてから押してください。\n押すと「使用済み」になり、この景品は画面から消えます。';
    try {
      if (typeof showAppConfirm === 'function') {
        return await showAppConfirm(msg, { title: '景品を使用しますか？', confirmLabel: '使用する', cancelLabel: 'まだ使わない' });
      }
    } catch (e) { }
    return window.confirm(msg);
  }

  function toast(msg) {
    try { if (typeof showToast === 'function') { showToast(msg); return; } } catch (e) { }
  }

  async function usePrize(btn) {
    if (busy || !current) return;
    if (!(await askUse())) return;
    busy = true;
    btn.disabled = true;
    btn.textContent = '送っています…';
    try {
      var json = await post({ type: 'useOmikujiPrize', key: current.key });
      if (!json || json.status !== 'ok' || !json.omikuji) throw new Error((json && json.message) || '使用済みにできませんでした。');
      current = Object.assign({}, json.omikuji, { signedIn: true });
      toast('景品を使用済みにしました。ありがとうございました。');
      if (modal) closeModal();
      renderAll();
    } catch (e) {
      console.error('omikuji use error:', e);
      btn.disabled = false;
      btn.textContent = '受付で使用する';
      var msg = (e && e.message && !/fetch|network/i.test(e.message)) ? e.message : '通信できませんでした。電波のよいところで、もう一度お試しください。';
      try { if (typeof showAppAlert === 'function') { showAppAlert(msg); return; } } catch (x) { }
      window.alert(msg);
    } finally {
      busy = false;
    }
  }

  // ===== ログインし直す =====
  // 入口（start/）は、ログインの記録が残っていると「アプリ一覧」を出して札を出し直さない。
  // そこで、ログインの記録と切れた札だけを手放してから入口へ行く（入口のログアウトと同じ2つ。
  // ほかの持ち物には触らない）。戻ってきたら、印を見ておみくじの画面を自動で開く。
  var RETURN_KEY = 'omikuji_return_after_login';

  async function relogin() {
    var msg = '入口の画面で、いつものお名前とパスコードでログインしてください。\n' +
      'ログインしたら「まゆみ助産院アプリ」を開くと、おみくじの画面に戻ります。';
    var ok = true;
    try {
      if (typeof showAppConfirm === 'function') {
        ok = await showAppConfirm(msg, { title: 'ログインし直します', confirmLabel: '入口へ進む', cancelLabel: 'やめる' });
      } else {
        ok = window.confirm(msg);
      }
    } catch (e) { }
    if (!ok) return;
    try {
      localStorage.setItem(RETURN_KEY, String(Date.now()));
      localStorage.removeItem('mayumi_launcher_session');
      localStorage.removeItem('mayumi_member_auth_token');
    } catch (e) { }
    location.href = 'start/';
  }

  // 入り直して戻ってきたか（1時間以内の印だけ見る）。見たら印は消す
  function cameBackFromLogin() {
    try {
      var at = Number(localStorage.getItem(RETURN_KEY) || 0);
      if (!at) return false;
      localStorage.removeItem(RETURN_KEY);
      return Date.now() - at < 3600000;
    } catch (e) { return false; }
  }

  async function refresh() {
    if (!memberId()) return;
    try {
      var json = await post({ type: 'omikujiStatus' });
      if (!json || json.status !== 'ok') return;
      current = json.omikuji || null;
      renderAll();
      if (current && current.signedIn && current.state === 'open' && !current.draw && cameBackFromLogin()) {
        setTimeout(openModal, 600);
      }
    } catch (e) {
      console.error('omikuji status error:', e);
    }
  }

  // ===== 引く画面 =====

  var modal = null;

  function closeModal() {
    if (!modal) return;
    modal.remove();
    modal = null;
    document.body.style.overflow = '';
    renderAll();
  }

  function paperHtml(o) {
    var d = o.draw;
    var big = d.rank === '大吉';
    var html = '<div class="omk-paper-wrap"><div class="omk-paper open">' +
      '<div class="omk-paper-head">' + esc(o.title) + '</div>' +
      '<div class="omk-rank' + (big ? ' big' : '') + '">' + esc(d.rank) + '</div>' +
      '<p class="omk-msg">' + esc(d.message) + '</p></div></div>';
    html += prizeHtml(o);
    return html;
  }

  function petals(stage) {
    for (var i = 0; i < 18; i++) {
      var p = document.createElement('span');
      p.className = 'omk-petal';
      p.style.left = Math.round(Math.random() * 100) + '%';
      p.style.animationDelay = (Math.random() * 1.2).toFixed(2) + 's';
      p.style.setProperty('--dx', Math.round(Math.random() * 80 - 40) + 'px');
      if (i % 3 === 0) p.style.background = '#f6d36b';
      stage.appendChild(p);
    }
  }

  function showResult(o, withPetals) {
    var panel = modal.querySelector('.omk-panel');
    panel.innerHTML = paperHtml(o) +
      '<button type="button" class="omk-btn sub" data-omk-close2>閉じる</button>';
    panel.querySelector('[data-omk-close2]').addEventListener('click', closeModal);
    bindUse(panel);
    if (withPetals) petals(modal.querySelector('.omk-stage'));
  }

  function wait(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

  function openModal() {
    if (!current || modal) return;
    modal = document.createElement('div');
    modal.className = 'omk-bg';
    modal.innerHTML =
      '<div class="omk-modal" role="dialog" aria-modal="true" aria-label="' + esc(current.title) + '">' +
      '<button type="button" class="omk-close" aria-label="閉じる">×</button>' +
      '<div class="omk-stage"><div class="omk-sun"></div><div class="omk-title">' + esc(current.title) + '</div>' +
      '<div class="omk-deco l">' + decoSvg() + '</div><div class="omk-deco r">' + decoSvg() + '</div>' +
      '<div class="omk-sheep walk' + (IMAGES.sheep && IMAGES.box ? ' has-img' : '') + '">' + sheepSvg() + '</div></div>' +
      '<div class="omk-panel"></div></div>';
    document.body.appendChild(modal);
    document.body.style.overflow = 'hidden';
    modal.querySelector('.omk-close').addEventListener('click', closeModal);
    modal.addEventListener('click', function (e) { if (e.target === modal) closeModal(); });

    var sheep = modal.querySelector('.omk-sheep');
    if (current.draw) {
      // もう引いた方は、棒が出たところから結果を見せる
      sheep.classList.remove('walk');
      sheep.classList.add('pop');
      showResult(current, false);
      return;
    }
    var panel = modal.querySelector('.omk-panel');
    panel.innerHTML =
      '<p class="omk-lead">あけましておめでとうございます。<br>羊がおみくじを持ってきました🐑<br>' +
      '下のボタンを押して、筒を振ってもらいましょう。</p>' +
      '<button type="button" class="omk-btn" data-omk-draw>おみくじを引く</button>' +
      '<p class="omk-err" hidden></p>';
    panel.querySelector('[data-omk-draw]').addEventListener('click', function () { draw(sheep, panel); });
  }

  async function draw(sheep, panel) {
    if (busy) return;
    busy = true;
    var btn = panel.querySelector('[data-omk-draw]');
    var err = panel.querySelector('.omk-err');
    btn.disabled = true;
    btn.textContent = 'ふりふり…';
    err.hidden = true;
    sheep.classList.remove('walk');
    sheep.classList.add('shake');
    try {
      // 振っている間に結果を受け取る（振る時間は最低 1.5 秒）
      var results = await Promise.all([post({ type: 'drawOmikuji', key: current.key }), wait(1500)]);
      var json = results[0];
      if (json && json.code === 'auth') {
        // 引こうとしたときに札が切れていた。カードを「ログインし直す」に替えて、画面を閉じる
        current.signedIn = false;
        closeModal();
        relogin();
        return;
      }
      if (!json || json.status !== 'ok' || !json.omikuji || !json.omikuji.draw) {
        throw new Error((json && json.message) || 'おみくじを引けませんでした。');
      }
      current = json.omikuji;
      current.signedIn = true;
      sheep.classList.remove('shake');
      sheep.classList.add('pop');
      await wait(700);
      if (!modal) return;
      var d = current.draw;
      showResult(current, d.rank === '大吉' || d.rank === '中吉' || !!d.prize);
    } catch (e) {
      console.error('omikuji draw error:', e);
      sheep.classList.remove('shake');
      btn.disabled = false;
      btn.textContent = 'もう一度ためす';
      err.textContent = (e && e.message && !/fetch|network/i.test(e.message))
        ? e.message : '通信できませんでした。電波のよいところで、もう一度お試しください。';
      err.hidden = false;
    } finally {
      busy = false;
    }
  }

  // ===== はじまり =====

  function start() {
    // ログインの情報（_profile）が読み込まれるのを少し待ってから
    var tries = 0;
    var timer = setInterval(function () {
      tries += 1;
      if (memberId() || tries > 20) {
        clearInterval(timer);
        refresh();
      }
    }, 1000);
    document.addEventListener('visibilitychange', function () {
      if (document.visibilityState === 'visible') refresh();
    });
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start);
  else start();

  // 確かめる用（ブラウザの開発ツールから）
  window.MayumiOmikuji = { refresh: refresh, open: openModal };
})();
