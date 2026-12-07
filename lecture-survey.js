/*
 * 講座アンケート（2026-12-06 院長のご依頼。最初はメノポーズ講座 12/8）。
 *
 * ■ 使い方（管理画面）
 *   「ホームのメニュー」でその講座のメニューの説明文に、次の1行を書く。
 *       [アンケート:menopause-2026-12]
 *   アプリのメニューの画面で、その行が「アンケートに回答する」ボタンになる。
 *
 * ■ 決めごと
 *   - 名前つき（2026-12-07 院長の判断）。答える画面のはじめで、お客様にそう伝える（説明文はサーバー側）。
 *     サーバーへ送るのは答えと会員番号だけ（お名前・端末の番号は送らない。お名前はサーバーが台帳から引く）。
 *     サーバー側（services/manage/apps/kouza/api.py）でも、決まった設問の答えだけを残す。
 *   - 1人1回。端末の中で覚えるのに加えて、サーバーも同じ会員の2回目を断る。
 *     送ったあとにもう一度押すと、回答後の画面（おうちケアシート）をもう一度見られる。
 *   - 答える画面の形は、ビジリスのアンケートにそろえる（5段階・選択・その他の書き込み）。
 *     データはビジリスとは別。
 *
 * ■ app.js とのつながり
 *   app.js にはほとんど手を入れない。openMenuDetail() を包んで、開いたあとにボタンを差し込む。
 *   API_URL・escapeHtml・showToast は app.js のものを使う（無ければ自前で代わりをする）。
 *   公開版の app.js は develop と違うので、このファイルだけで完結させてある。
 */
(function () {
  'use strict';

  var MARK = /[\[［]\s*アンケート\s*[:：]\s*([A-Za-z0-9_-]+)\s*[\]］]/;
  var DONE_PREFIX = 'lecture_survey_done_';

  function apiUrl() {
    try { if (typeof API_URL === 'string' && API_URL) return API_URL; } catch (e) { }
    return 'https://mayumi-api.tail8efe0d.ts.net/api';
  }

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  }

  function toast(msg) {
    try { if (typeof showToast === 'function') { showToast(msg); return; } } catch (e) { }
    window.alert(msg);
  }

  // ログイン中の会員番号（app.js の _profile）。無ければ空
  function memberId() {
    try { if (typeof _profile !== 'undefined' && _profile && _profile.memberId) return String(_profile.memberId); } catch (e) { }
    try { return localStorage.getItem('member_id') || ''; } catch (e) { return ''; }
  }

  function isDone(key) {
    try { return !!localStorage.getItem(DONE_PREFIX + key); } catch (e) { return false; }
  }

  function markDone(key) {
    try { localStorage.setItem(DONE_PREFIX + key, String(Date.now())); } catch (e) { }
  }

  // ===== メニューの画面にボタンを差し込む =====

  function enhanceMenuDetail() {
    var root = document.getElementById('menuDetailContent');
    if (!root) return;
    var walker = document.createTreeWalker(root, NodeFilter.SHOW_TEXT, null);
    var targets = [];
    var node;
    while ((node = walker.nextNode())) {
      if (MARK.test(node.nodeValue)) targets.push(node);
    }
    targets.forEach(function (textNode) {
      var m = textNode.nodeValue.match(MARK);
      var key = m[1];
      var before = textNode.nodeValue.slice(0, m.index);
      var after = textNode.nodeValue.slice(m.index + m[0].length);
      // 印の行は、受付の時間かどうかに関わらず、まず消す（お客様に [アンケート:…] の文字を見せない）
      var wrap = document.createElement('div');
      wrap.className = 'ls-entry';
      wrap.hidden = true;
      var parent = textNode.parentNode;
      if (before) parent.insertBefore(document.createTextNode(before), textNode);
      parent.insertBefore(wrap, textNode);
      if (after) parent.insertBefore(document.createTextNode(after), textNode);
      parent.removeChild(textNode);
      showEntryIfOpen(wrap, key);
    });
  }

  // 受付の時間（サーバーの state が "open"）のときだけボタンを出す（院長の依頼 2026-12-07）。
  // 受付前・終了後・読めなかったときは何も出さない。
  async function showEntryIfOpen(wrap, key) {
    try {
      var res = await fetch(apiUrl() + '?action=getLectureSurvey&key=' + encodeURIComponent(key) + '&t=' + Date.now());
      var json = await res.json();
      if (!json || json.status !== 'ok' || !json.survey || json.survey.state !== 'open') return;
    } catch (e) {
      console.error('lecture survey state error:', e);
      return;
    }
    if (!wrap.isConnected) return; // 待っている間に閉じられた
    var btn = document.createElement('button');
    btn.type = 'button';
    btn.className = 'btn primary ls-entry-btn';
    btn.textContent = isDone(key) ? '✓ 回答済み（お礼ページを開く）' : '📝 アンケートに回答する';
    btn.addEventListener('click', function () { openLectureSurvey(key); });
    wrap.appendChild(btn);
    wrap.hidden = false;
  }

  function hookMenuDetail() {
    if (typeof window.openMenuDetail !== 'function' || window.openMenuDetail.__lectureSurvey) return false;
    var original = window.openMenuDetail;
    var wrapped = function () {
      var result = original.apply(this, arguments);
      try { enhanceMenuDetail(); } catch (e) { console.error('lecture survey button error:', e); }
      return result;
    };
    wrapped.__lectureSurvey = true;
    window.openMenuDetail = wrapped;
    return true;
  }

  // ===== アンケートの画面 =====

  var state = null; // { key, survey, values: {}, sending }

  function overlay() {
    var el = document.getElementById('lectureSurveyOverlay');
    if (!el) {
      el = document.createElement('div');
      el.id = 'lectureSurveyOverlay';
      el.className = 'ls-overlay';
      el.setAttribute('role', 'dialog');
      el.setAttribute('aria-modal', 'true');
      document.body.appendChild(el);
    }
    return el;
  }

  function closeSurvey() {
    var el = document.getElementById('lectureSurveyOverlay');
    if (el) el.classList.remove('open');
    document.documentElement.classList.remove('ls-lock');
    state = null;
  }

  function shell(title, inner) {
    return '' +
      '<div class="ls-sheet">' +
      '  <div class="ls-head">' +
      '    <div class="ls-title">' + esc(title) + '</div>' +
      '    <button type="button" class="ls-close" data-ls-close aria-label="閉じる">×</button>' +
      '  </div>' +
      '  <div class="ls-body">' + inner + '</div>' +
      '</div>';
  }

  function show(html) {
    var el = overlay();
    el.innerHTML = html;
    el.classList.add('open');
    document.documentElement.classList.add('ls-lock');
    el.scrollTop = 0;
    var closeBtn = el.querySelector('[data-ls-close]');
    if (closeBtn) closeBtn.addEventListener('click', closeSurvey);
  }

  async function openLectureSurvey(key) {
    show(shell('アンケート', '<div class="ls-loading">読み込んでいます…</div>'));
    var survey;
    try {
      var res = await fetch(apiUrl() + '?action=getLectureSurvey&key=' + encodeURIComponent(key) + '&t=' + Date.now());
      var json = await res.json();
      if (!json || json.status !== 'ok') throw new Error((json && json.message) || 'not found');
      survey = json.survey;
    } catch (e) {
      console.error('lecture survey load error:', e);
      show(shell('アンケート',
        '<p class="ls-error">アンケートを読み込めませんでした。<br>電波のよいところで、もう一度お試しください。</p>' +
        '<button type="button" class="btn secondary ls-wide" data-ls-close2>閉じる</button>'));
      var c = document.querySelector('[data-ls-close2]');
      if (c) c.addEventListener('click', closeSurvey);
      return;
    }
    state = { key: key, survey: survey, values: {}, sending: false };
    if (survey.state === 'before') {
      show(shell(survey.title, '<p class="ls-intro">このアンケートは、まだ受け付けを始めていません。</p>'));
      return;
    }
    if (survey.state === 'closed' || !survey.accepting) {
      show(shell(survey.title, '<p class="ls-intro">このアンケートの受け付けは終了しました。<br>ご協力ありがとうございました。</p>'));
      return;
    }
    if (isDone(key)) {
      renderCompletion(true);
      return;
    }
    renderForm();
  }

  function questionHtml(q, index) {
    var required = q.required ? '<span class="ls-required">必須</span>' : '<span class="ls-optional">任意</span>';
    var head = '<div class="ls-q-label"><span class="ls-q-no">Q' + (index + 1) + '</span>' + esc(q.label) + required + '</div>';
    var body = '';
    var name = 'ls_' + q.id;
    if (q.type === 'rating') {
      body = '<div class="ls-rating">' + ['1', '2', '3', '4', '5'].map(function (v) {
        return '<label class="ls-rate"><input type="radio" name="' + name + '" value="' + v + '" data-q="' + q.id + '"><span>' + v + '</span></label>';
      }).join('') + '</div>' +
        '<div class="ls-rating-ends"><span>1 ' + esc(q.low || '') + '</span><span>5 ' + esc(q.high || '') + '</span></div>';
    } else if (q.type === 'choice' || q.type === 'checkbox') {
      var type = q.type === 'choice' ? 'radio' : 'checkbox';
      body = '<div class="ls-options">' + (q.options || []).map(function (o) {
        var other = q.other && o === 'その他';
        return '<label class="ls-option"><input type="' + type + '" name="' + name + '" value="' + esc(o) + '" data-q="' + q.id + '"' +
          (other ? ' data-other="1"' : '') + '><span>' + esc(o) + '</span></label>' +
          (other ? '<textarea class="ls-other" data-other-for="' + q.id + '" rows="2" maxlength="1000" placeholder="「その他」の内容をお書きください" hidden></textarea>' : '');
      }).join('') + '</div>';
    } else {
      body = '<textarea class="ls-text" data-q="' + q.id + '" rows="4" maxlength="1000" placeholder="ご自由にお書きください"></textarea>';
    }
    return '<section class="ls-q" data-q-wrap="' + q.id + '">' + head + body + '<div class="ls-q-error" hidden>お答えください</div></section>';
  }

  function renderForm() {
    var s = state.survey;
    // 見出し（type: section）は番号を振らずに挟む。Q1, Q2 … は答える設問だけで数える（2026-12-07）
    var no = 0;
    var inner = '<p class="ls-intro">' + esc(s.intro || '').replace(/\n/g, '<br>') + '</p>' +
      s.questions.map(function (q) {
        if (q.type === 'section') return '<h3 class="ls-section">' + esc(q.label) + '</h3>';
        return questionHtml(q, no++);
      }).join('') +
      '<button type="button" class="btn primary ls-wide ls-submit" data-ls-submit>送信する</button>' +
      '<p class="ls-note">お名前・会員番号は送られません。</p>';
    show(shell(s.title, inner));
    var el = overlay();
    // onchange に入れる（addEventListener だと、開き直すたびに重なって何度も動く）
    el.onchange = onChange;
    el.querySelector('[data-ls-submit]').addEventListener('click', submit);
  }

  function onChange(ev) {
    var t = ev.target;
    if (!t || !t.getAttribute) return;
    if (t.getAttribute('data-other')) {
      var box = overlay().querySelector('[data-other-for="' + t.getAttribute('data-q') + '"]');
      if (box) {
        box.hidden = !t.checked;
        if (t.checked) box.focus();
      }
    } else if (t.type === 'radio') {
      // 1つ選ぶ質問で「その他」から別のものへ移ったら、書き込み欄を閉じる
      var qid = t.getAttribute('data-q');
      var other = overlay().querySelector('input[data-q="' + qid + '"][data-other]');
      var box2 = overlay().querySelector('[data-other-for="' + qid + '"]');
      if (other && box2 && !other.checked) box2.hidden = true;
    }
    var wrap = t.closest && t.closest('[data-q-wrap]');
    if (wrap) wrap.querySelector('.ls-q-error').hidden = true;
  }

  function collect() {
    var el = overlay();
    var answers = {};
    state.survey.questions.forEach(function (q) {
      if (q.type === 'section') return;
      if (q.type === 'rating' || q.type === 'choice') {
        var picked = el.querySelector('input[data-q="' + q.id + '"]:checked');
        if (picked) answers[q.id] = picked.value;
      } else if (q.type === 'checkbox') {
        var list = Array.prototype.map.call(el.querySelectorAll('input[data-q="' + q.id + '"]:checked'), function (i) { return i.value; });
        if (list.length) answers[q.id] = list;
      } else {
        var ta = el.querySelector('textarea[data-q="' + q.id + '"]');
        if (ta && ta.value.trim()) answers[q.id] = ta.value.trim();
      }
      var otherBox = el.querySelector('[data-other-for="' + q.id + '"]');
      if (otherBox && !otherBox.hidden && otherBox.value.trim()) answers[q.id + '_other'] = otherBox.value.trim();
    });
    return answers;
  }

  function missingIds(answers) {
    return state.survey.questions.filter(function (q) {
      var v = answers[q.id];
      return q.required && (!v || (Array.isArray(v) && !v.length));
    }).map(function (q) { return q.id; });
  }

  async function submit() {
    if (!state || state.sending) return;
    var answers = collect();
    var missing = missingIds(answers);
    var el = overlay();
    el.querySelectorAll('.ls-q-error').forEach(function (e) { e.hidden = true; });
    if (missing.length) {
      missing.forEach(function (id) {
        var w = el.querySelector('[data-q-wrap="' + id + '"]');
        if (w) w.querySelector('.ls-q-error').hidden = false;
      });
      var first = el.querySelector('[data-q-wrap="' + missing[0] + '"]');
      if (first) first.scrollIntoView({ behavior: 'smooth', block: 'center' });
      toast('お答えいただいていない質問があります');
      return;
    }
    var btn = el.querySelector('[data-ls-submit]');
    state.sending = true;
    if (btn) { btn.disabled = true; btn.textContent = '送信しています…'; }
    try {
      var res = await fetch(apiUrl(), {
        method: 'POST',
        // CORS の下見を起こさないよう text/plain（app.js の postToGAS と同じ）
        headers: { 'Content-Type': 'text/plain' },
        body: JSON.stringify({ type: 'submitLectureSurvey', key: state.key, memberId: memberId(), answers: answers })
      });
      var json = await res.json();
      if (!json || json.status !== 'ok') throw new Error((json && json.message) || 'error');
      markDone(state.key);
      renderCompletion(false);
      // メニューの画面のボタンを「回答済み」に変える
      document.querySelectorAll('.ls-entry-btn').forEach(function (b) { b.textContent = '✓ 回答済み（お礼ページを開く）'; });
    } catch (e) {
      console.error('lecture survey submit error:', e);
      state.sending = false;
      if (btn) { btn.disabled = false; btn.textContent = '送信する'; }
      var msg = e && e.message && e.message !== 'error' && e.message.indexOf('fetch') === -1 && e.message.indexOf('JSON') === -1
        ? e.message
        : '送信できませんでした。電波のよいところで、もう一度「送信する」を押してください。';
      toast(msg);
    }
  }

  function renderCompletion(again) {
    var s = state.survey;
    var c = s.completion || {};
    var inner = '' +
      '<div class="ls-done-mark">🌿</div>' +
      '<p class="ls-done-text">' + esc(c.message || 'ご回答ありがとうございました。').replace(/\n/g, '<br>') + '</p>' +
      ((c.images || []).length ? '<p class="ls-image-hint">画像を押すと大きく表示されます</p>' : '') +
      (c.images || []).map(function (src, i) {
        // 押すと大きく開く（横長の画像はスマホだと字が小さいため。2026-12-06）
        return '<a class="ls-image-link" href="' + esc(src) + '" target="_blank" rel="noopener">' +
          '<img class="ls-image" src="' + esc(src) + '" alt="おうちケアシート ' + (i + 1) + '" loading="lazy"></a>';
      }).join('') +
      // 1つ目のボタン（お礼ページを開く）をいちばん目立たせる。閉じるは控えめに（2026-12-07）
      (c.links || []).map(function (l, i) {
        return '<a class="btn ' + (i === 0 ? 'primary' : 'secondary') + ' ls-wide ls-link" href="' + esc(l.url) + '" target="_blank" rel="noopener">' + esc(l.label) + '</a>';
      }).join('') +
      '<button type="button" class="btn ' + ((c.links || []).length ? 'secondary' : 'primary') + ' ls-wide" data-ls-close3>閉じる</button>';
    show(shell(s.title, inner));
    var b = overlay().querySelector('[data-ls-close3]');
    if (b) b.addEventListener('click', closeSurvey);
  }

  window.openLectureSurvey = openLectureSurvey;

  // app.js の openMenuDetail は読み込みの最後に決まるので、決まってから包む
  if (!hookMenuDetail()) {
    document.addEventListener('DOMContentLoaded', hookMenuDetail);
    window.addEventListener('load', hookMenuDetail);
  }
})();
