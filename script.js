'use strict';

/* ===== script.js =====
   画面を動かすファイルです。
   計算とデータの操作は core.js (YCore)、祝日は holidays.js にあります。

   ■ 画面のしくみ
     エクセル(y予測.xlsm)と同じ「横にならんだカレンダー」です。
       ・左: 品名 / 平均数(第一・第三・第二) / 行の名前(在庫・入庫・予測数) … 動かない
       ・上: 入庫のみ表示ボタン / 日付 / 曜日 / 場所の色(第一=緑・第三=黄・第二=青) … 動かない
         (入庫のみ表示ボタンを押すと、全部の品目を表と同じ順番で並べ、その日の入庫の数を、注文書に書き写しやすい形で出す)
       ・1つの品目は3行: 在庫(青いマス) / 入庫(赤い字) / 予測数(青い字・自動)
       ・「発注」を出すと、さらに2行(Excelの「納品単位」「発注点」と同じ。はじめは隠してあり、出したままにもできる):
           納品単位の行 … 左=納品単位(1回に頼む量)を入れるマス / 右=発注の目安(自動)
           発注点の行   … 左=発注点を入れるマス
         発注の目安は、「前の日も今日も予測数が発注点以下」の日に、納品単位の数が出ます (計算は core.js の reorderQty)。
     マスをタップ → 下からテンキーが出る → 数を入れる。
    テンキーの右側の十字キー(▲▼◀▶)で、となりのマスへ1つずつ動ける (パソコンの矢印キーも同じ)。
     在庫を入れた日から先は、「前の日の予測 − 平均数 + 入庫」で予測数が自動で出ます。

   ■ 表をコピー (メニュー)
     開始日・終了日を選んで「コピー」を押すと、その範囲の表(在庫・入庫・予測数。入庫計・平均数・発注の行は選べる)を、
     「タブ」で区切った文字にして、クリップボードに入れます。エクセルやスプレッドシートに貼るだけで、マスに分かれます。
     (通信はしません。端末の中のクリップボードに入れるだけです)

   ■ ファイルの控え (メニュー)
     「控えをファイルに保存」で全部のデータを1つのファイル(.json)にします (スマホは「共有」の画面で保存先を選びます)。
     「ファイルから戻す」は、中身を確かめてから、今のデータを控えに残したうえで置きかえます。(どこにも送りません)

   ■ 表の期間
     表は「開始日から1000日ぶん」です (開始日は、使いはじめた月の1日)。
     終わりまで残り60日(約2か月)になったら、画面の上にお知らせを出します。
     メニューの「古い期間を消す」で、月の1日を選んで、それより前の入力を消せます。
     消すと開始日がその日に進み、表がまた1000日ぶんに伸びます。
     (消すとき、境目の日の予測数を「在庫」として入れ直すので、予測の計算はとぎれません)

   ■ 表を作る量をへらす工夫
     日付は1000日ぶんあるので、全部の日を一度に作ると重くなります。
     そのため、画面に見えている日の前後だけ作り、横にスクロールするたびに作り直します。
     (表全体の幅は変えずに、作っていない部分は空白でうめるので、スクロールバーの動きは変わりません)

   ■ データの保存場所
     ブラウザの localStorage (この端末の中だけ)。通信はしません。
*/

(function () {

  const C = YCore;

  const STORE_KEY = 'y-yosoku-data-v1';       // データ本体
  const BACKUP_KEY = 'y-yosoku-backups-v1';   // 控え
  const UI_KEY = 'y-yosoku-ui-v2';            // 表の大きさ・平均数の列を出すか

  const WEEK = ['日', '月', '火', '水', '木', '金', '土'];
  const ROW_LABEL = { s: '在庫', r: '入庫', f: '予測数' };
  const ROWS = ['s', 'r', 'f'];
  const NEG_LIMIT = -1;                       // 予測数がこれより小さいと赤いマス (エクセルと同じ)

  // 表の大きさ(「−」「＋」ボタンで、この倍率を切りかえる)
  const ZOOMS = [0.7, 0.85, 1, 1.2, 1.45, 1.75];
  const DEFAULT_ZOOM = 2;
  const BASE = { cw: 44, rh: 36, nw: 84, aw: 46, lw: 52 };   // マスの幅・行の高さ・品名・平均数・行の名前 (px)
  const BUFFER_DAYS = 14;                      // 見えている日の前後に、余分に作る日数
  const PAD_MODES = ['auto', 'show', 'hide'];  // テンキーの出しかた (メニューの「テンキーの表示」)
  // 発注の設定 (納品単位・発注点) の名前と、表の中の行
  const SETTING_INFO = {
    unit: { label: '納品単位', note: '1回に頼む量', row: 'u' },
    point: { label: '発注点', note: 'これ以下になったら、そろそろ頼む', row: 'p' },
  };

  // ---------- 今の状態 ----------
  let db = C.emptyDb();       // データ本体
  let backups = [];           // 控えのリスト(新しい順)
  const ui = {
    zoom: DEFAULT_ZOOM,
    showAvg: window.innerWidth >= 900,        // 広い画面は、はじめから平均数の列を出す
    showOrder: false,                         // 発注の行(納品単位・発注点)は、はじめは隠す。出すと、この端末では出したままになる
    padMode: 'auto',                          // テンキー(数字を入れる画面)を出すか: 'auto'=指で触る機械だけ / 'show'=いつも / 'hide'=出さない
    focus: false,                             // フォーカス(入れているマスの行と列に色をつける)。はじめはオフ。この端末では覚える
    copyAvg: false,                           // 「表をコピー」: 平均数の列も入れるか
    copyTot: true,                            //   入庫計・入庫総計の行も入れるか
    copyOrder: false,                         //   発注の行(納品単位・発注点・目安)も入れるか (入れると、平均数の列も入る)
    printMode: 'all',                         // 印刷の中身: 'all'=全部 / 'recv'=入庫だけ
  };
  let sz = { cw: 44, rh: 36, nw: 84, aw: 46, lw: 52 };   // 今の大きさ(px)
  let tl = null;              // 表にならべる日付の範囲 { startKey, startDay, days, endKey } (開始日から1000日)
  let rendered = null;        // 今作ってある日の範囲 { start, end }
  let pad = null;             // 開いているテンキーの情報(閉じているときは null)
  let rangeSel = null;        // 入庫総計の行で選んだ範囲 { a:最初にタップした日(日付の文字), b:2回目にタップした日 (まだなら null) } (選んでいないときは null)
  let toastTimer = null;
  let scrollQueued = false;
  const fcCache = Object.create(null);   // 予測数の計算結果の置き場 ('i1|1' → 結果)
  // スマホを横にしたときは、テンキーを右がわに置く (style.css と同じ条件)
  const sidePadQuery = window.matchMedia('(orientation: landscape) and (max-height: 900px)');

  const $ = function (id) { return document.getElementById(id); };

  // 画面に文字を出すとき、< や & などを安全な形に直す
  function esc(s) {
    return String(s).replace(/[&<>"']/g, function (ch) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch];
    });
  }

  function placeName(id) {
    return C.PLACES.find(function (p) { return p.id === id; }).name;
  }

  function clamp(n, lo, hi) { return Math.max(lo, Math.min(hi, n)); }

  // ====================================================================
  //  保存と読み込み
  // ====================================================================

  function toast(message) {
    const el = $('toast');
    el.textContent = message;
    el.classList.add('show');
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { el.classList.remove('show'); }, 2600);
  }

  function saveData() {
    try {
      localStorage.setItem(STORE_KEY, JSON.stringify({ version: 1, start: db.start, items: db.items, entries: db.entries }));
      return true;
    } catch (e) {
      toast('保存できませんでした。端末の空き容量や、プライベートモードを確認してください');
      return false;
    }
  }

  // 保存してあった文字を、中身を確かめてからデータに戻す
  function parseStored(text) {
    const obj = JSON.parse(text);
    return C.validateImport({ app: 'y-yosoku', version: 1, start: obj.start, items: obj.items, entries: obj.entries });
  }

  // 表の開始日を決める (まだ決まっていなければ、使いはじめた月の1日)。
  // 品目があるときは、決めた開始日を保存しておく (次に開いても同じ開始日になるように)
  function ensureStart() {
    const wanted = C.fitStart(db.start || C.defaultStart(db, C.todayKey()));
    if (db.start !== wanted) {
      db.start = wanted;
      if (db.items.length > 0) saveData();
    }
  }

  function loadData() {
    let text = null;
    try { text = localStorage.getItem(STORE_KEY); } catch (e) { return; }
    if (text === null) return;
    try {
      db = parseStored(text);
    } catch (e) {
      // 読めなかったときは、元の文字を別の名前でとっておき、空から始める
      try { localStorage.setItem(STORE_KEY + '-broken', text); } catch (e2) { /* 保存できなくても続ける */ }
      db = C.emptyDb();
      setTimeout(function () { toast('保存してあったデータを読めませんでした。空の状態から始めます'); }, 300);
    }
  }

  function loadBackups() {
    let text = null;
    try { text = localStorage.getItem(BACKUP_KEY); } catch (e) { return; }
    if (text === null) return;
    try {
      const list = JSON.parse(text);
      if (!Array.isArray(list)) return;
      list.forEach(function (b) {
        try {
          if (typeof b.at !== 'string' || typeof b.reason !== 'string') return;
          const data = parseStored(JSON.stringify(b.data));
          backups.push({ at: b.at, reason: b.reason, count: C.countInputs(data), data: data });
        } catch (e) { /* 読めない控えは捨てる */ }
      });
      backups = backups.slice(0, C.MAX_BACKUPS);
    } catch (e) { backups = []; }
  }

  // 控えを保存する。入りきらないときは古いものから捨てる
  function saveBackups() {
    for (;;) {
      try {
        localStorage.setItem(BACKUP_KEY, JSON.stringify(backups));
        return true;
      } catch (e) {
        if (backups.length === 0) return false;
        backups.pop();
      }
    }
  }

  // 今のデータの控えを残す。残せたら true
  function addBackup(reason) {
    const before = backups.slice();
    C.pushBackup(backups, C.makeBackup(db, reason));
    const newest = backups[0];
    if (!saveBackups() || backups.indexOf(newest) < 0) {
      backups = before;
      return false;
    }
    return true;
  }

  function loadUi() {
    try {
      const o = JSON.parse(localStorage.getItem(UI_KEY));
      if (o && Number.isInteger(o.zoom) && o.zoom >= 0 && o.zoom < ZOOMS.length) ui.zoom = o.zoom;
      if (o && typeof o.showAvg === 'boolean') ui.showAvg = o.showAvg;
      if (o && typeof o.showOrder === 'boolean') ui.showOrder = o.showOrder;
      if (ui.showOrder) ui.showAvg = true;          // 発注の設定は、平均数の列の下に入れるので、列も出す
      if (o && PAD_MODES.indexOf(o.padMode) >= 0) ui.padMode = o.padMode;
      if (o && o.printMode === 'recv') ui.printMode = 'recv';
      if (o && typeof o.focus === 'boolean') ui.focus = o.focus;
      if (o && typeof o.copyAvg === 'boolean') ui.copyAvg = o.copyAvg;
      if (o && typeof o.copyTot === 'boolean') ui.copyTot = o.copyTot;
      if (o && typeof o.copyOrder === 'boolean') ui.copyOrder = o.copyOrder;
    } catch (e) { /* 保存がなくてもOK */ }
  }

  function saveUi() {
    try {
      localStorage.setItem(UI_KEY, JSON.stringify({
        zoom: ui.zoom, showAvg: ui.showAvg, showOrder: ui.showOrder, padMode: ui.padMode, focus: ui.focus, printMode: ui.printMode,
        copyAvg: ui.copyAvg, copyTot: ui.copyTot, copyOrder: ui.copyOrder,
      }));
    } catch (e) { /* 失敗しても困らない */ }
  }

  // ====================================================================
  //  表の大きさと、日付の範囲
  // ====================================================================

  // 倍率に合わせて、マスの大きさをきめる (CSSの変数に入れる)
  function applySizes() {
    const z = ZOOMS[ui.zoom];
    sz = {
      cw: Math.round(BASE.cw * z),
      rh: Math.round(BASE.rh * z),
      nw: Math.round(BASE.nw * z),
      aw: Math.round(BASE.aw * z),
      lw: Math.round(BASE.lw * z),
    };
    const st = document.documentElement.style;
    st.setProperty('--cw', sz.cw + 'px');
    st.setProperty('--rh', sz.rh + 'px');
    st.setProperty('--nw', sz.nw + 'px');
    st.setProperty('--aw', sz.aw + 'px');
    st.setProperty('--lw', sz.lw + 'px');
    st.setProperty('--fs', Math.max(11, Math.round(16 * z)) + 'px');
    st.setProperty('--fsm', Math.max(10, Math.round(12 * z)) + 'px');
    st.setProperty('--fsn', Math.max(11, Math.round(13 * z)) + 'px');
  }

  function dayWidth() { return 3 * sz.cw; }                                     // 1日ぶん(3か所)の幅
  function fixedWidth() { return sz.nw + (ui.showAvg ? 3 * sz.aw : 0) + sz.lw; }   // 左の動かない部分の幅
  function labelLeft() { return sz.nw + (ui.showAvg ? 3 * sz.aw : 0); }         // 行の名前の列の左位置

  // 表にならべる日付の範囲: 開始日から1000日ぶん
  // (入力が1000日より先にある、めずらしいデータのときだけ、そこまで広げる)
  function buildTimeline() {
    const startKey = db.start;
    const days = C.periodDays(db);
    tl = { startKey: startKey, startDay: C.dayNumber(startKey), days: days, endKey: C.addDays(startKey, days - 1) };
  }

  function keyOfDay(i) { return C.addDays(tl.startKey, i); }
  function dayIndexOfKey(key) { return C.dayNumber(key) - tl.startDay; }
  function todayIndex() { return dayIndexOfKey(C.todayKey()); }

  // 「2026年12月1日」の形の文字
  function dateText(key) {
    const p = C.parseKey(key);
    return p.y + '年' + p.m + '月' + p.d + '日';
  }

  // 今日から表の最後の日まで、あと何日か (今日が表の外の後ろなら、マイナス)
  function remainingDays() { return tl.days - 1 - todayIndex(); }

  // 表の終わりが近いときのお知らせ (残り60日以下)
  function updateEndNotice() {
    const el = $('endNotice');
    if (!tl || db.items.length === 0) { el.hidden = true; return; }
    const left = remainingDays();
    if (left > C.WARN_DAYS) { el.hidden = true; return; }
    let text;
    if (left > 0) text = '表の終わりまで、あと' + left + '日です\n(' + dateText(tl.endKey) + 'まで)';
    else if (left === 0) text = '今日が、表の最後の日です\n(' + dateText(tl.endKey) + 'まで)';
    else text = '表の期間が終わっています\n(' + dateText(tl.endKey) + 'まで)';
    $('endNoticeText').textContent = text;
    el.hidden = false;
  }

  // ====================================================================
  //  予測数の計算(結果は覚えておいて、入力が変わった品目だけ計算しなおす)
  // ====================================================================

  function forecastOf(item, placeId) {
    const k = item.id + '|' + placeId;
    let f = fcCache[k];
    if (!f) {
      f = C.computeForecast(C.getCells(db, item.id, placeId), C.getAvg(item, placeId), tl.endKey);
      fcCache[k] = f;
    }
    return f.values;
  }

  function invalidate(itemId, placeId) {
    if (placeId) { delete fcCache[itemId + '|' + placeId]; return; }
    C.PLACES.forEach(function (p) { delete fcCache[itemId + '|' + p.id]; });
  }

  function invalidateAll() {
    Object.keys(fcCache).forEach(function (k) { delete fcCache[k]; });
  }

  // ====================================================================
  //  発注(納品単位・発注点)
  // ====================================================================

  // 納品単位・発注点のマスの文字 (未設定は空らん)
  function settingText(item, field, placeId) {
    const v = C.getOrderSetting(item, field, placeId);
    return v === null ? '' : esc(C.formatNumber(v));
  }

  // 1つのマスに出す文字: f='s'(在庫) 'r'(入庫) 'f'(予測数)
  function cellView(f, cells, fcv, key) {
    if (f === 'f') {
      const x = fcv[key];
      return x ? { text: C.formatNumber(x.v), neg: x.v < NEG_LIMIT } : { text: '', neg: false };
    }
    const c = cells[key];
    return { text: C.formatNumber(c && c[f] !== undefined ? c[f] : null), neg: false };
  }

  // ====================================================================
  //  表を作る
  // ====================================================================

  function avgText(item, placeId) {
    return C.isAvgSet(item, placeId) ? esc(C.formatNumber(item.avg[placeId])) : '未設定';
  }

  // 入庫の合計を数える。days は [{ i:何日目, key:日付 }, ...]
  // 返すもの: byPlace[場所] = 日ごとの合計の並び / all = 3か所ぜんぶの合計の並び
  function calcTotals(days) {
    const byPlace = {}, all = days.map(function () { return 0; });
    C.PLACES.forEach(function (pl) { byPlace[pl.id] = all.slice(); });
    db.items.forEach(function (item) {
      C.PLACES.forEach(function (pl) {
        const cells = C.getCells(db, item.id, pl.id);
        days.forEach(function (d, n) {
          const c = cells[d.key];
          if (c && c.r !== undefined) { byPlace[pl.id][n] += c.r; all[n] += c.r; }
        });
      });
    });
    return { byPlace: byPlace, all: all };
  }

  // 平均数の合計 (場所ごと / 3か所ぜんぶ)。未設定の平均数は 0 として足す
  function calcAvgTotals() {
    const byPlace = {};
    let all = 0;
    C.PLACES.forEach(function (pl) {
      byPlace[pl.id] = 0;
      db.items.forEach(function (item) { byPlace[pl.id] += C.getAvg(item, pl.id); });
      all += byPlace[pl.id];
    });
    return { byPlace: byPlace, all: all };
  }

  // 合計の文字 (0のときは空らんにして、表をすっきり見せる)。小数の足し算の誤差は2けたで丸める
  function totalText(sum) {
    const v = Math.round(sum * 100) / 100;
    return v === 0 ? '' : C.formatNumber(v);
  }

  // start 〜 end 日目だけの表のHTMLを作る
  function buildTable(start, end) {
    const todayKey = C.todayKey();
    const days = [];
    for (let i = start; i <= end; i++) {
      const key = keyOfDay(i);
      const p = C.parseKey(key);
      days.push({ i: i, key: key, p: p, wd: C.weekdayOf(key), hol: getHolidayName(p.y, p.m, p.d) });
    }
    const dw = dayWidth();
    const leftSp = start > 0;
    const rightSp = end < tl.days - 1;
    const showAvg = ui.showAvg;
    const showOrder = ui.showOrder && showAvg;      // 発注の行 (納品単位・発注点)。設定を入れるマスは平均数の列の下にあるので、平均数の列が出ているときだけ
    const fixedCols = 2 + (showAvg ? 3 : 0);
    const restCols = (leftSp ? 1 : 0) + days.length * 3 + (rightSp ? 1 : 0);
    const totalWidth = fixedWidth() + tl.days * dw;

    let h = '<table id="ftable" class="ftable' + (showOrder ? ' wo' : '') + '" style="width:' + totalWidth + 'px;--lbl:' + labelLeft() + 'px">';

    // 列の幅
    h += '<colgroup><col class="cn">';
    if (showAvg) h += '<col class="ca"><col class="ca"><col class="ca">';
    h += '<col class="cl">';
    if (leftSp) h += '<col style="width:' + (start * dw) + 'px">';
    h += '<col class="cd"><col class="cd"><col class="cd">'.repeat(days.length);
    if (rightSp) h += '<col style="width:' + ((tl.days - 1 - end) * dw) + 'px">';
    h += '</colgroup>';

    // ----- 見出し(入庫のみ表示ボタン・日付・曜日・場所) -----
    h += '<thead>';
    // 0行め: 入庫のみ表示ボタン (押すと、その日の入庫を注文書に書き写しやすい形で出す)
    h += '<tr class="h0"><th class="corner nm" rowspan="4">品名</th>';
    if (showAvg) h += '<th class="corner avh" colspan="3" rowspan="3">平均数<small>1日に使う量</small></th>';
    h += '<th class="corner lb" rowspan="4"></th>';
    if (leftSp) h += '<th class="sp"></th>';
    days.forEach(function (d) {
      h += '<th class="od dl" colspan="3"><button type="button" class="obtn" data-act="order" data-d="' + d.i + '" aria-label="' +
        d.p.m + '月' + d.p.d + '日の入庫のみ表示">入庫のみ表示</button></th>';
    });
    if (rightSp) h += '<th class="sp"></th>';
    // 1行め: 日付
    h += '</tr><tr class="h1">';
    if (leftSp) h += '<th class="sp"></th>';
    days.forEach(function (d) {
      h += '<th class="dt dl' + (d.key === todayKey ? ' today' : '') + '" colspan="3" data-d="' + d.i + '">' + d.p.m + '月' + d.p.d + '日</th>';
    });
    if (rightSp) h += '<th class="sp"></th>';
    // 2行め: 曜日(祝日名)
    h += '</tr><tr class="h2">';
    if (leftSp) h += '<th class="sp"></th>';
    days.forEach(function (d) {
      const cls = d.hol ? ' hol' : d.wd === 6 ? ' sat' : d.wd === 0 ? ' sun' : '';     // 祝日・日曜は同じ色(ピンク+赤い字)
      h += '<th class="wd dl' + cls + '" colspan="3" data-d="' + d.i + '"><span class="w">' + WEEK[d.wd] + '</span>' +
        (d.hol ? '<span class="hn">' + esc(getHolidayShortName(d.hol)) + '</span>' : '') + '</th>';
    });
    if (rightSp) h += '<th class="sp"></th>';
    // 3行め: 場所(第一・第三・第二)
    h += '</tr><tr class="h3">';
    if (showAvg) {
      C.PLACES.forEach(function (pl, k) {
        h += '<th class="avp a' + k + ' p' + pl.id + '">' + pl.name + '</th>';
      });
    }
    if (leftSp) h += '<th class="sp"></th>';
    days.forEach(function (d) {
      C.PLACES.forEach(function (pl, k) {
        h += '<th class="pl p' + pl.id + (k === 2 ? ' dl' : '') + '" data-d="' + d.i + '" data-p="' + pl.id + '">' + pl.name + '</th>';
      });
    });
    if (rightSp) h += '<th class="sp"></th>';
    h += '</tr></thead>';

    // ----- 品目ごとの3行 -----
    h += '<tbody>';
    db.items.forEach(function (item) {
      const cellsBy = {}, fcBy = {};
      C.PLACES.forEach(function (pl) {
        cellsBy[pl.id] = C.getCells(db, item.id, pl.id);
        fcBy[pl.id] = forecastOf(item, pl.id);
      });
      ROWS.forEach(function (f, ri) {
        h += '<tr class="r' + f + '" data-id="' + item.id + '" data-f="' + f + '">';
        if (ri === 0) {
          h += '<th class="nm" rowspan="3" data-act="item">' + esc(item.name) + '</th>';
          if (showAvg) {
            C.PLACES.forEach(function (pl, k) {
              h += '<td class="avg a' + k + (C.isAvgSet(item, pl.id) ? '' : ' unset') + '" rowspan="3" data-act="avg" data-p="' + pl.id + '">' + avgText(item, pl.id) + '</td>';
            });
          }
        }
        h += '<th class="lb ' + f + '">' + ROW_LABEL[f] + '</th>';
        if (leftSp) h += '<td class="sp"></td>';
        days.forEach(function (d) {
          C.PLACES.forEach(function (pl, k) {
            const v = cellView(f, cellsBy[pl.id], fcBy[pl.id], d.key);
            h += '<td class="c ' + f + (k === 2 ? ' dl' : '') + (v.neg ? ' neg' : '') + '" data-d="' + d.i + '" data-p="' + pl.id + '">' + v.text + '</td>';
          });
        });
        if (rightSp) h += '<td class="sp"></td>';
        h += '</tr>';
      });
      if (showOrder) {
        // ----- 発注の2行 (エクセルの「納品単位」「発注点」) -----
        // 1行め: 左=納品単位のマス / 右=発注の目安(2行ぶんの高さの1マス)。2行め: 左=発注点のマス
        h += '<tr class="ru" data-id="' + item.id + '" data-f="u"><th class="nm2">納品単位</th>';
        C.PLACES.forEach(function (pl, k) {
          h += '<td class="set unit a' + k + '" data-act="unit" data-p="' + pl.id + '">' + settingText(item, 'unit', pl.id) + '</td>';
        });
        h += '<th class="lb re" rowspan="2">発注</th>';
        if (leftSp) h += '<td class="sp" rowspan="2"></td>';
        days.forEach(function (d) {
          C.PLACES.forEach(function (pl, k) {
            const q = C.reorderQty(fcBy[pl.id], d.key, C.getOrderSetting(item, 'unit', pl.id), C.getOrderSetting(item, 'point', pl.id));
            h += '<td class="c re' + (k === 2 ? ' dl' : '') + (q !== null ? ' hit' : '') + '" rowspan="2" data-d="' + d.i + '" data-p="' + pl.id + '">' + (q !== null ? C.formatNumber(q) : '') + '</td>';
          });
        });
        if (rightSp) h += '<td class="sp" rowspan="2"></td>';
        h += '</tr><tr class="rp" data-id="' + item.id + '" data-f="p"><th class="nm2">発注点</th>';
        C.PLACES.forEach(function (pl, k) {
          h += '<td class="set point a' + k + '" data-act="point" data-p="' + pl.id + '">' + settingText(item, 'point', pl.id) + '</td>';
        });
        h += '</tr>';
      }
    });
    // ----- 入庫の合計(エクセルの「入庫計」「入庫総計」) -----
    const tot = calcTotals(days);
    const avgTot = calcAvgTotals();
    if (showAvg) {
      // 平均数の列が出ているときは、その下に「平均計」「平均総計」
      h += '<tr class="rt"><th class="nm tot sep">平均計</th>';
      C.PLACES.forEach(function (pl, k) {
        h += '<td class="tavg a' + k + '" data-p="' + pl.id + '">' + totalText(avgTot.byPlace[pl.id]) + '</td>';
      });
    } else {
      h += '<tr class="rt"><th class="nm tot" rowspan="2">合計</th>';
    }
    h += '<th class="lb t">入庫計</th>';
    if (leftSp) h += '<td class="sp"></td>';
    days.forEach(function (d, n) {
      C.PLACES.forEach(function (pl, k) {
        h += '<td class="t' + (k === 2 ? ' dl' : '') + '" data-d="' + d.i + '" data-p="' + pl.id + '">' + totalText(tot.byPlace[pl.id][n]) + '</td>';
      });
    });
    if (rightSp) h += '<td class="sp"></td>';
    h += '</tr><tr class="rt2">';
    if (showAvg) {
      h += '<th class="nm tot">平均総計</th><td class="tavg ts" colspan="3">' + totalText(avgTot.all) + '</td>';
    }
    h += '<th class="lb t">入庫総計</th>';
    if (leftSp) h += '<td class="sp"></td>';
    days.forEach(function (d, n) {
      h += '<td class="t ts dl" colspan="3" data-d="' + d.i + '">' + totalText(tot.all[n]) + '</td>';
    });
    if (rightSp) h += '<td class="sp"></td>';
    h += '</tr>';
    // 品目を追加する行
    h += '<tr class="addrow"><th class="addcell" colspan="' + fixedCols + '" data-act="add">＋ 品目を追加</th>' +
      '<td colspan="' + restCols + '"></td></tr>';
    h += '</tbody></table>';
    return h;
  }

  // 今の日付の範囲(スクロールの位置から計算)
  function visibleRange() {
    const wrap = $('tableWrap');
    const dw = dayWidth();
    const a = clamp(Math.floor(wrap.scrollLeft / dw), 0, tl.days - 1);
    const b = clamp(Math.ceil((wrap.scrollLeft + wrap.clientWidth - fixedWidth()) / dw), a, tl.days - 1);
    return [a, b];
  }

  function firstVisibleDay() {
    return clamp(Math.round($('tableWrap').scrollLeft / dayWidth()), 0, tl.days - 1);
  }

  function windowCovers(a, b) {
    if (!rendered) return false;
    return (rendered.start === 0 || a - rendered.start >= 3) &&
      (rendered.end === tl.days - 1 || rendered.end - b >= 3);
  }

  function setHostWidth() {
    $('tableHost').style.width = (fixedWidth() + tl.days * dayWidth()) + 'px';
  }

  // 表を作る。force=true なら、今ある表で足りていても作り直す
  function renderWindow(force) {
    const wrap = $('tableWrap');
    const host = $('tableHost');
    const hasItems = db.items.length > 0;
    $('empty').hidden = hasItems;
    host.hidden = !hasItems;
    if (!hasItems) {
      host.innerHTML = '';
      rendered = null;
      clearRange();                  // 表がないので、範囲の帯も消す
      updateMonthLabel();
      return;
    }
    setHostWidth();
    const range = visibleRange();
    if (!force && windowCovers(range[0], range[1])) return;
    const start = Math.max(0, range[0] - BUFFER_DAYS);
    const end = Math.min(tl.days - 1, range[1] + BUFFER_DAYS);
    const top = wrap.scrollTop, left = wrap.scrollLeft;
    host.innerHTML = buildTable(start, end);
    rendered = { start: start, end: end };
    if (wrap.scrollTop !== top) wrap.scrollTop = top;
    if (wrap.scrollLeft !== left) wrap.scrollLeft = left;
    refreshActiveMarks();
    updateMonthLabel();          // 品目を追加した直後など、月のボタンが押せる状態になるように
  }

  // i日目が左はしに来るようにスクロールする
  function scrollToDay(i) {
    const wrap = $('tableWrap');
    setHostWidth();
    wrap.scrollLeft = clamp(i, 0, tl.days - 1) * dayWidth();
    renderWindow(false);
    updateMonthLabel();
  }

  // 入力で変わったマスだけ書きかえる (表全体は作り直さない)
  function refreshItemPlace(itemId, placeId) {
    const item = C.findItem(db, itemId);
    if (!item || !rendered) return;
    const cells = C.getCells(db, itemId, placeId);
    const fcv = forecastOf(item, placeId);
    const host = $('tableHost');
    ROWS.forEach(function (f) {
      const tr = host.querySelector('tr[data-id="' + itemId + '"][data-f="' + f + '"]');
      if (!tr) return;
      tr.querySelectorAll('td.c[data-p="' + placeId + '"]').forEach(function (td) {
        const v = cellView(f, cells, fcv, keyOfDay(Number(td.dataset.d)));
        if (td.textContent !== v.text) td.textContent = v.text;
        td.classList.toggle('neg', v.neg);
      });
    });
    refreshReorderCells(item, placeId);
  }

  // 発注の目安(納品単位の行の右がわ)を書きかえる。予測数や、納品単位・発注点が変わったとき
  function refreshReorderCells(item, placeId) {
    if (!rendered || !ui.showOrder) return;
    const tr = $('tableHost').querySelector('tr[data-id="' + item.id + '"][data-f="u"]');
    if (!tr) return;
    const fcv = forecastOf(item, placeId);
    const unit = C.getOrderSetting(item, 'unit', placeId);
    const point = C.getOrderSetting(item, 'point', placeId);
    tr.querySelectorAll('td.c.re[data-p="' + placeId + '"]').forEach(function (td) {
      const q = C.reorderQty(fcv, keyOfDay(Number(td.dataset.d)), unit, point);
      const text = q === null ? '' : C.formatNumber(q);
      if (td.textContent !== text) td.textContent = text;
      td.classList.toggle('hit', q !== null);
    });
  }

  // 納品単位・発注点のマスの文字を書きかえる
  function refreshSettingCell(itemId, placeId, field) {
    const item = C.findItem(db, itemId);
    const td = $('tableHost').querySelector('tr[data-id="' + itemId + '"][data-f="' + SETTING_INFO[field].row + '"] td.set[data-p="' + placeId + '"]');
    if (!item || !td) return;
    td.textContent = C.getOrderSetting(item, field, placeId) === null ? '' : C.formatNumber(C.getOrderSetting(item, field, placeId));
  }

  // 入庫の合計の行を書きかえる (今作ってある日ぶんだけ)
  function refreshTotals() {
    if (!rendered) return;
    const days = [];
    for (let i = rendered.start; i <= rendered.end; i++) days.push({ i: i, key: keyOfDay(i) });
    const tot = calcTotals(days);
    const host = $('tableHost');
    host.querySelectorAll('tr.rt td.t').forEach(function (td) {
      const text = totalText(tot.byPlace[td.dataset.p][Number(td.dataset.d) - rendered.start]);
      if (td.textContent !== text) td.textContent = text;
    });
    host.querySelectorAll('tr.rt2 td.t').forEach(function (td) {
      const text = totalText(tot.all[Number(td.dataset.d) - rendered.start]);
      if (td.textContent !== text) td.textContent = text;
    });
  }

  // 平均数の合計(平均計・平均総計)を書きかえる
  function refreshAvgTotals() {
    const host = $('tableHost');
    const tot = calcAvgTotals();
    host.querySelectorAll('tr.rt td.tavg[data-p]').forEach(function (td) {
      td.textContent = totalText(tot.byPlace[td.dataset.p]);
    });
    const all = host.querySelector('tr.rt2 td.tavg.ts');
    if (all) all.textContent = totalText(tot.all);
  }

  function refreshAvgCell(itemId, placeId) {
    const item = C.findItem(db, itemId);
    const td = $('tableHost').querySelector('tr[data-id="' + itemId + '"][data-f="s"] td.avg[data-p="' + placeId + '"]');
    if (!item || !td) return;
    td.classList.toggle('unset', !C.isAvgSet(item, placeId));
    td.textContent = C.isAvgSet(item, placeId) ? C.formatNumber(item.avg[placeId]) : '未設定';
  }

  function monthLabelOf(i) {
    const p = C.parseKey(keyOfDay(i));
    return p.y + '年' + p.m + '月';
  }

  function updateMonthLabel() {
    const noItems = db.items.length === 0;
    const i = noItems ? clamp(todayIndex(), 0, tl.days - 1) : firstVisibleDay();   // 品目がないときは、今月を出す
    $('monthLabel').textContent = monthLabelOf(i);
    const p = C.parseKey(keyOfDay(i));
    $('prevMonth').disabled = noItems || i === 0;
    $('nextMonth').disabled = noItems || dayIndexOfKey(C.toKey(p.m === 12 ? p.y + 1 : p.y, p.m === 12 ? 1 : p.m + 1, 1)) > tl.days - 1;
  }

  // 最初の在庫をまだ1つも入れていないときの案内
  function updateHint() {
    const el = $('hint');
    if (db.items.length === 0 || C.countInputs(db) > 0) { el.hidden = true; return; }
    el.hidden = false;
    el.textContent = '青い「在庫」のマスをタップして数を入れると、その日から予測数が出ます。平均数は上の「平均数」ボタンで出る列に入れます。';
  }

  function syncButtons() {
    $('avgBtn').setAttribute('aria-pressed', String(ui.showAvg));
    $('zoomOut').disabled = ui.zoom === 0;
    $('zoomIn').disabled = ui.zoom === ZOOMS.length - 1;
    // 発注: 上の「発注」ボタン(どの画面にもある)と、メニューのボタン。押すたびに、発注の行が出る・隠れる
    $('orderBtn').setAttribute('aria-pressed', String(ui.showOrder));
    $('orderMenuBtn').setAttribute('aria-pressed', String(ui.showOrder));
    $('orderMenuBtn').textContent = ui.showOrder ? '発注の行を隠す' : '発注の行を出す';
    // フォーカス(古い index.html が端末に残っていて、ボタンがまだ無いときも止まらないように「あれば」で動かす)
    if ($('focusBtn')) $('focusBtn').setAttribute('aria-pressed', String(ui.focus));
    // メニューの「テンキーの表示」: 選んでいるボタンと、いまの動きの説明
    // ※ 古い index.html が端末に残っていて、この部品がまだ無いときも、止まらないように「あれば」で動かす
    //    (止まると、表が作られなくなるため)
    const padBox = $('padModeBox'), padNow = $('padModeNow');
    if (padBox) {
      padBox.querySelectorAll('button[data-pad-mode]').forEach(function (b) {
        b.setAttribute('aria-pressed', String(b.dataset.padMode === ui.padMode));
      });
    }
    if (padNow) {
      padNow.textContent = ui.padMode === 'show' ? 'いまの設定: いつもテンキーを出します。'
        : ui.padMode === 'hide' ? 'いまの設定: テンキーは出しません。マスをクリックして、キーボードで入れます。'
        : 'いまの設定: この端末は' + (padVisible() ? '指で触る機械と判断したので、テンキーを出します。' : 'マウスを使う機械と判断したので、テンキーは出しません。マスをクリックして、キーボードで入れます。');
    }
  }

  // 画面ぜんたいを作りなおす (データが入れかわったとき)。今日の位置に戻る
  function rebuildAll() {
    clearRange();                   // 日の番号がずれる(開始日が変わる)ことがあるので、範囲は選びなおし
    ensureStart();
    buildTimeline();
    invalidateAll();
    rendered = null;
    setHostWidth();
    $('tableWrap').scrollTop = 0;
    scrollToDay(todayIndex());      // rendered を空にしてあるので、ここで表が作られる
    updateHint();
    updateEndNotice();
  }

  // 表の大きさを変える
  function setZoom(index) {
    const next = clamp(index, 0, ZOOMS.length - 1);
    if (next === ui.zoom) return;
    const day = tl ? firstVisibleDay() : 0;
    ui.zoom = next;
    applySizes();
    saveUi();
    syncButtons();
    rendered = null;
    scrollToDay(day);
    revealActive();
  }

  // 納品単位・発注点を入れているテンキーが開いているか
  function padOnOrderSetting() {
    return !!(pad && pad.ref && (pad.ref.kind === 'unit' || pad.ref.kind === 'point'));
  }

  function toggleAvg() {
    const day = firstVisibleDay();
    if (ui.showAvg && ui.showOrder) {
      // 納品単位・発注点は、平均数の列の下に入れるので、列をかくすときは発注の行もかくす
      if (padOnOrderSetting()) closePad();
      ui.showOrder = false;
      toast('平均数の列をかくしたので、発注の行もかくしました');
    }
    ui.showAvg = !ui.showAvg;
    saveUi();
    syncButtons();
    rendered = null;
    scrollToDay(day);
    revealActive();
  }

  // 発注の行(納品単位・発注点)を出す / かくす
  function setOrderMode(on) {
    if (on === ui.showOrder) return;
    if (!on && padOnOrderSetting()) closePad();
    const day = firstVisibleDay();
    ui.showOrder = on;
    if (on) ui.showAvg = true;             // 設定を入れるマスは平均数の列の下にあるので、列も出す
    saveUi();
    syncButtons();
    rendered = null;
    scrollToDay(day);
    revealActive();
  }

  function toggleOrder() { setOrderMode(!ui.showOrder); }

  function goToday() {
    closePad();
    $('tableWrap').scrollTop = 0;
    scrollToDay(todayIndex());
  }

  // 月の1日が左はしに来るように動かす。dir=-1 前の月 / 1 次の月
  function goMonth(dir) {
    closePad();
    const p = C.parseKey(keyOfDay(firstVisibleDay()));
    let y = p.y, m = p.m;
    if (dir > 0) { m++; if (m > 12) { m = 1; y++; } }
    else if (p.d === 1) { m--; if (m < 1) { m = 12; y--; } }     // すでに1日なら、さらに前の月へ
    scrollToDay(dayIndexOfKey(C.toKey(y, m, 1)));
  }

  function onScroll() {
    if (scrollQueued) return;
    scrollQueued = true;
    requestAnimationFrame(function () {
      scrollQueued = false;
      if (!tl) return;
      renderWindow(false);
      updateMonthLabel();
    });
  }

  // ====================================================================
  //  テンキー(数字を入れる画面の下から出てくる部分)
  // ====================================================================
  /*
    openPad({ title, value, ref, rightLabel, downLabel, onChange, onRight, onDown })
      title      … 上に出す説明 (「ティッシュ / 第一 12/16(水) 在庫」など)
      value      … 今入っている数 (なければ null)
      ref        … どのマスを入れているか (青い枠を付けるための目印)
      onChange   … 数字が変わるたびに呼ばれる (数 または null=空)
      onRight    … 「次の日 ▶」を押したとき (なければ、そのボタンは隠す)
      onDown     … 「次の品目 ▼」を押したとき (なければ、そのボタンは隠す)
  */

  // テンキーの画面を出すか (メニューの「テンキーの表示」)。
  //   自動 … マウスのある機械(パソコン)では出さない。指で触る機械(iPhone・タブレット)では出す。
  //          調べられないときは「出す」にする (出なくて入力できなくなるより、安全なため)
  function padVisible() {
    if (ui.padMode === 'show') return true;
    if (ui.padMode === 'hide') return false;
    try { return !window.matchMedia('(pointer: fine)').matches; } catch (e) { return true; }
  }

  function openPad(cfg) {
    clearRange();                        // 数字を入れはじめたら、入庫総計の範囲の帯は消す (入れた数で合計が変わるので)
    pad = {
      title: cfg.title,
      text: C.formatNumber(cfg.value),
      fresh: true,                       // 開いた直後。最初の数字を押すと、今の数を置きかえる
      ref: cfg.ref || null,
      shown: padVisible(),               // テンキーの画面を出しているか (出さないときも、キーボードでの入力はできる)
      onChange: cfg.onChange,
      onRight: cfg.onRight || null,
      onDown: cfg.onDown || null,
    };
    $('padRight').textContent = cfg.rightLabel;
    $('padDown').textContent = cfg.downLabel;
    $('padRight').style.visibility = pad.onRight ? 'visible' : 'hidden';
    $('padDown').style.visibility = pad.onDown ? 'visible' : 'hidden';
    $('pad').hidden = !pad.shown;
    document.body.classList.toggle('pad-open', pad.shown);
    renderPad();
    syncPadSpacer();
    revealActive();
  }

  // 入力中に、テンキーを出す・出さないが変わったとき (今のところは、メニューを開くと入力が終わるので、ほぼ使わない)
  function applyPadVisibility() {
    if (!pad) return;
    pad.shown = padVisible();
    $('pad').hidden = !pad.shown;
    document.body.classList.toggle('pad-open', pad.shown);
    syncPadSpacer();
    revealActive();
  }

  // テンキーの高さぶん、表の下に余白を作って、いちばん下の行にも届くようにする (右がわに置くときと、テンキーを出さないときは不要)
  function syncPadSpacer() {
    $('tableWrap').querySelector('.pad-spacer').style.height = pad && pad.shown && !sidePadQuery.matches ? $('pad').offsetHeight + 'px' : '0';
  }

  // メニューの「テンキーの表示」: 自動 / いつも出す / 出さない
  function setPadMode(mode) {
    if (PAD_MODES.indexOf(mode) < 0 || mode === ui.padMode) return;
    ui.padMode = mode;
    saveUi();
    syncButtons();
    applyPadVisibility();
  }

  function closePad() {
    pad = null;
    $('pad').hidden = true;
    document.body.classList.remove('pad-open');
    $('tableWrap').querySelector('.pad-spacer').style.height = '0';
    // 横向きでテンキーが右にあったときは、表が広がるので作りたす
    if (tl) renderWindow(false);
    refreshActiveMarks();
  }

  function renderPad() {
    if (!pad) return;
    $('padTitle').textContent = pad.title;
    $('padValue').innerHTML = pad.text === '' ? '<span class="empty-text">未入力</span>' : esc(pad.text);
  }

  // 今入れているマスに青い枠を付ける (表を作り直さずに、枠だけ付けかえる)
  // ※ id・場所・日付は、このアプリが作った決まった形の文字だけなので、そのまま検索に使えます
  function refreshActiveMarks() {
    const host = $('tableHost');
    host.querySelectorAll('.act').forEach(function (el) { el.classList.remove('act'); });
    if (pad && pad.ref) {
      const r = pad.ref;
      let el;
      if (r.kind === 'avg') {
        el = host.querySelector('tr[data-id="' + r.id + '"][data-f="s"] td.avg[data-p="' + r.placeId + '"]');
      } else if (r.kind === 'unit' || r.kind === 'point') {
        el = host.querySelector('tr[data-id="' + r.id + '"][data-f="' + SETTING_INFO[r.kind].row + '"] td.set[data-p="' + r.placeId + '"]');
      } else {
        el = host.querySelector('tr[data-id="' + r.id + '"][data-f="' + r.field + '"] td.c[data-d="' + r.di + '"][data-p="' + r.placeId + '"]');
      }
      if (el) el.classList.add('act');
    }
    refreshFocusMarks();
    refreshRangeMarks();            // 表を作りなおしたあとも、選んだ範囲の色と帯の数字を付けなおす
  }

  // ====================================================================
  //  入庫総計の範囲 (2つの日をタップ → その間の「日数・合計・平均」を、画面の下の帯に出す)
  // ====================================================================
  /*
    使いみち: 「発注した期間の入庫の合計が、1日の使用量(平均総計)に近ければ、欠品になりにくい」を、すぐ確かめる。
    ・入庫総計の行は、入力できないマス (関数が入っていてロックされたマスと同じ) なので、タップしても入力とぶつからない
    ・数え方は「選んだ期間のぜんぶの日」。入庫のない日も、日曜・祝日も1日と数える
      (アプリは日曜・祝日も毎日、使用量を引く計算なので、平均は「合計 ÷ 日数」で、1日の使用量と同じ単位になる)
    ・数字は、画面のマスからではなく、データから数える (横にスクロールして、まだ作っていない日をふくんでも正しい)
    ・見るだけで、データは変わらない。保存もしない (開きなおしたら消える)
  */

  // 選んだ範囲を、日の番号 [小さいほう, 大きいほう] にする。なければ null (表の外にずれていたら、範囲を消す)
  function rangeBounds() {
    if (!rangeSel || !tl) return null;
    const ia = dayIndexOfKey(rangeSel.a);
    const ib = rangeSel.b === null ? ia : dayIndexOfKey(rangeSel.b);
    if (!(ia >= 0 && ia < tl.days && ib >= 0 && ib < tl.days)) { rangeSel = null; return null; }
    return [Math.min(ia, ib), Math.max(ia, ib)];
  }

  // 範囲の数字。lo〜hi日目 (どちらもふくむ)。days=日数 / sum=入庫総計の合計 / avg=合計÷日数 / avgTotal=平均総計(1日の使用量)
  function rangeStats(lo, hi) {
    const days = [];
    for (let i = lo; i <= hi; i++) days.push({ i: i, key: keyOfDay(i) });
    let sum = 0;
    calcTotals(days).all.forEach(function (v) { sum += v; });
    return { days: days.length, sum: sum, avg: sum / days.length, avgTotal: calcAvgTotals().all };
  }

  // 帯に出す数 (小数の足し算の誤差は2けたで丸める。0は「0」と出す)
  function rangeNum(v) { return C.formatNumber(Math.round(v * 100) / 100); }

  // 「12/18」の形の日付。範囲が年をまたぐときだけ、年も付ける
  function rangeDay(key, withYear) {
    const p = C.parseKey(key);
    return (withYear ? p.y + '/' : '') + p.m + '/' + p.d;
  }

  // 範囲の色(入庫総計の行のマス)と、画面の下の帯を、いまの選びかたに合わせる
  // keep=true (タップしたとき) だけ、入庫総計の行が帯にかくれないよう表を動かす。
  // (表を作りなおすたびに動かすと、本人が縦にスクロールしたのを、もとに戻してしまうため)
  function refreshRangeMarks(keep) {
    const bar = $('rangeBar');
    const host = $('tableHost');
    host.querySelectorAll('.rg').forEach(function (el) { el.classList.remove('rg', 'rgs'); });
    if (!bar) { rangeSel = null; return; }          // 古い index.html には帯が無い (止まらないよう、何もしない)
    const b = rangeBounds();
    bar.hidden = !b;
    if (!b) return;
    host.querySelectorAll('tr.rt2 td.t[data-d]').forEach(function (td) {
      const d = Number(td.dataset.d);
      if (d >= b[0] && d <= b[1]) td.classList.add('rg');
      if (rangeSel.b === null && d === b[0]) td.classList.add('rgs');      // 1回目だけタップしたあとは、その日に枠を付ける
    });
    const waiting = rangeSel.b === null;
    $('rbGrid').hidden = waiting;
    $('rbWait').hidden = !waiting;
    if (waiting) {
      $('rbWait').textContent = rangeDay(rangeSel.a, false) + ' を選びました。終わりの日の「入庫総計」のマスをタップしてください(同じ日をもう一度タップすると、その1日だけ)';
    } else {
      const s = rangeStats(b[0], b[1]);
      const withYear = C.parseKey(keyOfDay(b[0])).y !== C.parseKey(keyOfDay(b[1])).y;
      $('rbPeriod').textContent = b[0] === b[1] ? rangeDay(keyOfDay(b[0]), withYear) : rangeDay(keyOfDay(b[0]), withYear) + '〜' + rangeDay(keyOfDay(b[1]), withYear);
      $('rbDays').textContent = s.days + '日';
      $('rbSum').textContent = rangeNum(s.sum);
      $('rbAvg').textContent = rangeNum(s.avg);
      $('rbAvgTotal').textContent = rangeNum(s.avgTotal);
    }
    if (keep) keepTotalsVisible();
  }

  // 帯が出ると、表の枠が低くなる。入庫総計の行が、帯にかくれないように動かす
  function keepTotalsVisible() {
    const wrap = $('tableWrap');
    const td = $('tableHost').querySelector('tr.rt2 td.t');
    if (!td) return;
    const limit = wrap.getBoundingClientRect().top + wrap.clientHeight - 2;      // 表の下はし (横スクロールバーの上まで)
    const bottom = td.getBoundingClientRect().bottom;
    if (bottom > limit) wrap.scrollTop += bottom - limit;
  }

  // 入庫総計のマスをタップ: 1回目=はじまりの日 / 2回目=おわりの日 / 3回目=選びなおし
  function onTotalTap(di) {
    if (!$('rangeBar')) return;                      // 古い index.html には帯が無い
    if (pad) closePad();                             // 数字を入れている途中なら、そこで終わる (テンキーが帯と重ならないように)
    const key = keyOfDay(di);
    if (!rangeSel || rangeSel.b !== null) rangeSel = { a: key, b: null };
    else rangeSel.b = key;
    refreshRangeMarks(true);
  }

  // 範囲を消す (帯の「×」・Esc・数字を入れはじめたとき・データが入れかわったとき)
  function clearRange() {
    rangeSel = null;
    refreshRangeMarks();             // 帯をかくして、色も消す (選んでいなくても、軽い作業なので毎回やる)
  }

  // フォーカス: 入れているマスの「行」と「列」に、薄い色をつける (エクセルの「フォーカス セル」と同じ)
  // 色は fx というクラスで付ける。表を作り直さずに、付けかえるだけ。色の見た目は style.css の .fx
  //  - 数字のマス: 横=その行(在庫・入庫)と、その行の名前・品名 / 縦=その日・その場所の1列と、日付・曜日・場所の見出し
  //  - 平均数のマス: 横=その品目の3行 / 縦=その場所の平均数の列(納品単位・発注点・平均計もふくむ)
  //  - 納品単位・発注点のマス: 横=その行(発注の目安のマスは2行ぶん) / 縦=平均数と同じ
  // ※ id・場所・日付は、このアプリが作った決まった形の文字だけなので、そのまま検索に使えます
  function refreshFocusMarks() {
    const host = $('tableHost');
    host.querySelectorAll('.fx').forEach(function (el) { el.classList.remove('fx'); });
    if (!ui.focus || !pad || !pad.ref) return;
    const r = pad.ref;
    const row = function (f) { return 'tr[data-id="' + r.id + '"][data-f="' + f + '"]'; };
    const mark = function (sel) { host.querySelectorAll(sel).forEach(function (el) { el.classList.add('fx'); }); };
    mark(row('s') + ' th.nm');                            // 品名(どの品目か)
    if (r.kind === 'cell') {
      mark(row(r.field) + ' th.lb, ' + row(r.field) + ' td.c');
      const col = '[data-d="' + r.di + '"][data-p="' + r.placeId + '"]';
      mark('td.c' + col + ', td.t' + col + ', th.pl' + col + ', th.dt[data-d="' + r.di + '"], th.wd[data-d="' + r.di + '"]');
      return;
    }
    // 平均数・納品単位・発注点: 縦は「その場所の、左側の列」
    mark('td.avg[data-p="' + r.placeId + '"], td.set[data-p="' + r.placeId + '"], td.tavg[data-p="' + r.placeId + '"], th.avp.p' + r.placeId);
    if (r.kind === 'avg') {
      ROWS.forEach(function (f) { mark(row(f) + ' th.lb, ' + row(f) + ' td.c'); });
    } else if (r.kind === 'unit') {
      mark('tr.ru[data-id="' + r.id + '"] th, tr.ru[data-id="' + r.id + '"] td.set, tr.ru[data-id="' + r.id + '"] td.c');
    } else {
      mark('tr.rp[data-id="' + r.id + '"] th, tr.rp[data-id="' + r.id + '"] td.set');
      mark('tr.ru[data-id="' + r.id + '"] th.lb, tr.ru[data-id="' + r.id + '"] td.c');   // 発注の目安のマスは、納品単位と発注点の2行にまたがる
    }
  }

  // 上の「フォーカス」ボタン: 押すたびに、オン・オフ
  function toggleFocus() {
    ui.focus = !ui.focus;
    saveUi();
    syncButtons();
    refreshFocusMarks();
    if (ui.focus && !(pad && pad.ref)) toast('フォーカス オン: マスに数字を入れているあいだ、そのマスの行と列に色がつきます');
  }

  // 入れているマスが、テンキーや固定した部分にかくれないように動かす
  function revealActive() {
    if (!pad || !pad.ref) return;
    const wrap = $('tableWrap');
    const r = pad.ref;
    if (r.kind === 'avg' && !ui.showAvg) {          // 平均数の列がかくれていたら出す
      ui.showAvg = true;
      saveUi();
      syncButtons();
      rendered = null;
      renderWindow(true);
    }
    if ((r.kind === 'unit' || r.kind === 'point') && !(ui.showAvg && ui.showOrder)) {   // 発注の行がかくれていたら出す
      ui.showAvg = true;
      ui.showOrder = true;
      saveUi();
      syncButtons();
      rendered = null;
      renderWindow(true);
    }
    if (r.kind === 'cell') {                         // 横: その日が見えるところまで動かす
      const dw = dayWidth();
      const visibleW = wrap.clientWidth - fixedWidth();
      let a = r.di * dw, b = a + dw;                 // その日の左はしと右はし
      if (visibleW < dw) {                           // 1日が画面に入りきらないときは、そのマスだけが見えるようにする
        a += C.PLACES.findIndex(function (p) { return p.id === r.placeId; }) * sz.cw;
        b = a + sz.cw;
      }
      let sl = wrap.scrollLeft;
      if (a < sl) sl = a;
      else if (b > sl + visibleW) sl = Math.min(a, b - visibleW);
      if (sl !== wrap.scrollLeft) wrap.scrollLeft = sl;
    }
    renderWindow(false);
    refreshActiveMarks();
    updateMonthLabel();
    const el = $('tableHost').querySelector('.act');
    if (!el) return;
    const rect = el.getBoundingClientRect();         // 縦: 上の見出しと、下のテンキーを避ける
    const wrapRect = wrap.getBoundingClientRect();
    const topLimit = wrapRect.top + 4 * sz.rh + 4;
    // テンキーが下に出ているときだけ、その上までを見える範囲にする (右がわのとき・出さないときは、表の下はし)
    // ※ 表の下はしは、横スクロールバー(Windowsでは太い)の上まで。clientHeight はバーをのぞいた高さ
    const bottomLimit = (sidePadQuery.matches || !pad.shown ? wrapRect.top + wrap.clientHeight : $('pad').getBoundingClientRect().top) - 8;
    if (rect.bottom > bottomLimit) wrap.scrollTop += rect.bottom - bottomLimit;
    else if (rect.top < topLimit) wrap.scrollTop -= topLimit - rect.top;
    revealTotals(el, topLimit, bottomLimit);
  }

  // いちばん下の品目を入れているときは、その下の「入庫計」「入庫総計」の行も見えるところまで動かす
  // (矢印キーでは、合計の行へは動けない=入力するマスがないので、これがないと合計が見えるところまで動かず、マウスで下へ動かすしかなかった)
  // ただし、入れているマスが上の固定の見出しにかくれるところまでは動かさない
  function revealTotals(el, topLimit, bottomLimit) {
    const rows = $('tableHost').querySelectorAll('tr[data-id]');
    const tr = el.closest('tr');
    const total = $('tableHost').querySelector('tr.rt2');
    if (!rows.length || !tr || !total || tr.dataset.id !== rows[rows.length - 1].dataset.id) return;
    const need = total.getBoundingClientRect().bottom - bottomLimit;     // 合計の行の下はしが、見える範囲の下をこえている分
    if (need <= 0) return;
    const room = el.getBoundingClientRect().top - topLimit;              // 入れているマスが、上の見出しに届くまでの余裕
    if (room > 0) $('tableWrap').scrollTop += Math.min(need, room);
  }

  const PAD_PATTERN = /^\d{0,7}(\.\d{0,2})?$/;

  function padPress(k) {
    if (!pad) return;
    let t = pad.text;
    if (/^\d$/.test(k)) {
      if (pad.fresh || t === '0') t = k; else t += k;
    } else if (k === '.') {
      if (pad.fresh || t === '') t = '0.'; else if (t.indexOf('.') < 0) t += '.';
    } else if (k === 'back') {
      t = t.slice(0, -1);
    } else if (k === 'clear') {
      t = '';
    } else if (k === 'right') {
      if (pad.onRight) pad.onRight();
      return;
    } else if (k === 'down') {
      if (pad.onDown) pad.onDown();
      return;
    } else if (k === 'mvL' || k === 'mvR' || k === 'mvU' || k === 'mvD') {
      movePad(k.charAt(2));              // 十字キー: 1マスずつ動く (L=左 R=右 U=上 D=下)
      return;
    } else if (k === 'close') {
      closePad();
      return;
    } else {
      return;
    }
    if (!PAD_PATTERN.test(t)) return;       // けた数をこえる入力は受け付けない
    pad.text = t;
    pad.fresh = false;
    renderPad();
    pad.onChange(C.parseNumber(t));
  }

  // ---------- 十字キー(▲▼◀▶): 今のマスから、となりのマスへ1つ動く ----------
  //   ▶ … 第一 → 第三 → 第二 → 次の日の第一 (◀はその逆)
  //   ▼ … 在庫 → 入庫 → 次の品目の在庫      (▲はその逆。予測数は自動計算なので飛ばす)
  //   左の列(平均数・納品単位・発注点)を入れているときは、◀▶で場所、▲▼で上下のマス
  //     (発注を出しているときの上下は 平均数 → 納品単位 → 発注点 → 次の品目の平均数 の順)
  //   動けない端では、お知らせを出して、そのまま
  function movePad(dir) {
    if (!pad || !pad.ref) return;
    const r = pad.ref;
    const np = C.PLACES.length;
    const pi = C.PLACES.findIndex(function (p) { return p.id === r.placeId; });
    const vis = db.items;
    const ii = vis.findIndex(function (it) { return it.id === r.id; });
    if (pi < 0 || ii < 0) return;
    const lastItem = ii + 1 >= vis.length;

    if (r.kind === 'avg' || r.kind === 'unit' || r.kind === 'point') {
      const rows = leftRows();
      const li = rows.findIndex(function (e) { return e.id === r.id && e.kind === r.kind; });
      if (dir === 'L') {
        if (pi > 0) openLeft(r.kind, r.id, C.PLACES[pi - 1].id); else toast('いちばん左の場所です');
      } else if (dir === 'R') {
        if (pi + 1 < np) openLeft(r.kind, r.id, C.PLACES[pi + 1].id); else toast('いちばん右の場所です');
      } else if (dir === 'U') {
        if (li > 0) openLeft(rows[li - 1].kind, rows[li - 1].id, r.placeId); else toast('いちばん上の品目です');
      } else {
        if (li >= 0 && li + 1 < rows.length) openLeft(rows[li + 1].kind, rows[li + 1].id, r.placeId); else toast('いちばん下の品目です');
      }
      return;
    }

    // 在庫・入庫のマス
    if (dir === 'L') {
      if (pi > 0) openCell(r.id, C.PLACES[pi - 1].id, r.di, r.field);
      else if (r.di > 0) openCell(r.id, C.PLACES[np - 1].id, r.di - 1, r.field);
      else toast('表のいちばん左です');
    } else if (dir === 'R') {
      if (pi + 1 < np) openCell(r.id, C.PLACES[pi + 1].id, r.di, r.field);
      else if (r.di + 1 <= tl.days - 1) openCell(r.id, C.PLACES[0].id, r.di + 1, r.field);
      else toast('表のいちばん右です');
    } else if (dir === 'U') {
      if (r.field === 'r') openCell(r.id, r.placeId, r.di, 's');
      else if (ii > 0) openCell(vis[ii - 1].id, r.placeId, r.di, 'r');
      else toast('いちばん上の品目です');
    } else {
      if (r.field === 's') openCell(r.id, r.placeId, r.di, 'r');
      else if (!lastItem) openCell(vis[ii + 1].id, r.placeId, r.di, 's');
      else toast('いちばん下の品目です');
    }
  }

  // 左の列で、上から下へ入れられるマスの並び (発注を出しているときは 平均数・納品単位・発注点 の3つずつ)
  function leftRows() {
    const list = [];
    db.items.forEach(function (it) {
      list.push({ id: it.id, kind: 'avg' });
      if (ui.showOrder) {
        list.push({ id: it.id, kind: 'unit' });
        list.push({ id: it.id, kind: 'point' });
      }
    });
    return list;
  }

  function openLeft(kind, id, placeId) {
    if (kind === 'avg') openAvg(id, placeId); else openSetting(id, placeId, kind);
  }

  // 次の品目 (なければ null)
  function nextItemOf(id) {
    const i = db.items.findIndex(function (it) { return it.id === id; });
    return i >= 0 && i + 1 < db.items.length ? db.items[i + 1] : null;
  }

  // 表の「在庫」「入庫」のマスを押したとき
  function openCell(id, placeId, di, field) {
    const item = C.findItem(db, id);
    if (!item) return;
    const key = keyOfDay(di);
    const p = C.parseKey(key);
    openPad({
      title: item.name + ' / ' + placeName(placeId) + ' ' + p.m + '/' + p.d + '(' + WEEK[C.weekdayOf(key)] + ') ' + ROW_LABEL[field],
      value: C.getCell(db, id, placeId, key)[field],
      ref: { kind: 'cell', id: id, placeId: placeId, di: di, field: field },
      rightLabel: '次の日\n▶',
      downLabel: '次の品目\n▼',
      onChange: function (v) {
        C.setCell(db, id, placeId, key, field, v);
        invalidate(id, placeId);
        saveData();
        refreshItemPlace(id, placeId);
        if (field === 'r') refreshTotals();
        updateHint();
      },
      onRight: function () {
        if (di + 1 > tl.days - 1) { toast('表のいちばん右です'); return; }
        openCell(id, placeId, di + 1, field);
      },
      onDown: function () {
        const nx = nextItemOf(id);
        if (!nx) { toast('いちばん下の品目です'); return; }
        openCell(nx.id, placeId, di, field);
      },
    });
  }

  // 表の「平均数」のマスを押したとき
  function openAvg(id, placeId) {
    const item = C.findItem(db, id);
    if (!item) return;
    const placeIndex = C.PLACES.findIndex(function (p) { return p.id === placeId; });
    openPad({
      title: item.name + ' / ' + placeName(placeId) + ' 平均数(1日に使う量)',
      value: C.isAvgSet(item, placeId) ? item.avg[placeId] : null,
      ref: { kind: 'avg', id: id, placeId: placeId },
      rightLabel: '次の場所\n▶',
      downLabel: '次の品目\n▼',
      onChange: function (v) {
        C.setAvg(db, id, placeId, v);
        invalidate(id, placeId);
        saveData();
        refreshAvgCell(id, placeId);
        refreshAvgTotals();
        refreshItemPlace(id, placeId);
      },
      onRight: placeIndex + 1 < C.PLACES.length ? function () { openAvg(id, C.PLACES[placeIndex + 1].id); } : null,
      onDown: function () {
        const nx = nextItemOf(id);
        if (!nx) { toast('いちばん下の品目です'); return; }
        openAvg(nx.id, placeId);
      },
    });
  }

  // 表の「納品単位」「発注点」のマスを押したとき (field='unit' か 'point')
  function openSetting(id, placeId, field) {
    const item = C.findItem(db, id);
    if (!item || !SETTING_INFO[field]) return;
    const info = SETTING_INFO[field];
    const placeIndex = C.PLACES.findIndex(function (p) { return p.id === placeId; });
    openPad({
      title: item.name + ' / ' + placeName(placeId) + ' ' + info.label + '(' + info.note + ')',
      value: C.getOrderSetting(item, field, placeId),
      ref: { kind: field, id: id, placeId: placeId },
      rightLabel: '次の場所\n▶',
      downLabel: '次の品目\n▼',
      onChange: function (v) {
        C.setOrderSetting(db, id, field, placeId, v);
        saveData();
        refreshSettingCell(id, placeId, field);
        const it = C.findItem(db, id);
        if (it) refreshReorderCells(it, placeId);
      },
      onRight: placeIndex + 1 < C.PLACES.length ? function () { openSetting(id, C.PLACES[placeIndex + 1].id, field); } : null,
      onDown: function () {
        const nx = nextItemOf(id);
        if (!nx) { toast('いちばん下の品目です'); return; }
        openSetting(nx.id, placeId, field);
      },
    });
  }

  // ====================================================================
  //  確認のメッセージ
  // ====================================================================

  function showDialog(opt) {
    closePad();
    $('dialogTitle').textContent = opt.title;
    $('dialogMsg').textContent = opt.message;
    const box = $('dialogBtns');
    box.textContent = '';
    opt.buttons.forEach(function (b) {
      const el = document.createElement('button');
      el.type = 'button';
      el.className = 'dbtn ' + (b.kind || '');
      el.textContent = b.label;
      el.addEventListener('click', function () {
        closeDialog();
        if (b.onClick) b.onClick();
      });
      box.appendChild(el);
    });
    $('dialog').hidden = false;
  }

  function closeDialog() {
    $('dialog').hidden = true;
  }

  // 控えを残せなかったときのお知らせ(消す操作は、やらずに止める)
  function backupFailedDialog() {
    showDialog({
      title: '控えを残せませんでした',
      message: '端末の保存場所に空きが足りないため、安全のため操作をとりやめました。\nメニューの「控え」を削除して空きを作ってから、もう一度お試しください。',
      buttons: [{ label: 'わかりました', kind: 'primary' }],
    });
  }

  // ====================================================================
  //  品目の追加・編集
  // ====================================================================

  let editingId = null;       // 編集中の品目 (null=新しく追加)

  function openItemDialog(id) {
    closePad();
    const item = id ? C.findItem(db, id) : null;
    editingId = item ? item.id : null;
    $('itemDlgTitle').textContent = item ? '品目の編集' : '品目を追加';
    $('itemName').value = item ? item.name : '';
    $('itemMsg').textContent = '';
    $('itemSave').textContent = item ? '名前を保存' : '追加する';
    $('itemMoveRow').hidden = !item;
    $('itemDel').hidden = !item;
    syncMoveButtons();
    $('itemDlg').hidden = false;
    $('itemName').focus();
  }

  function closeItemDialog() {
    $('itemDlg').hidden = true;
    editingId = null;
  }

  function syncMoveButtons() {
    const i = editingId ? db.items.findIndex(function (it) { return it.id === editingId; }) : -1;
    $('itemUp').disabled = i <= 0;
    $('itemDown').disabled = i < 0 || i >= db.items.length - 1;
  }

  function saveItemDialog() {
    const name = $('itemName').value;
    if (editingId) {
      const res = C.renameItem(db, editingId, name);
      if (!res.ok) { $('itemMsg').textContent = res.message; return; }
      saveData();
      closeItemDialog();
      renderWindow(true);
      return;
    }
    const res = C.addItem(db, name);
    if (!res.ok) { $('itemMsg').textContent = res.message; return; }
    saveData();
    closeItemDialog();
    if (!ui.showAvg) { ui.showAvg = true; saveUi(); syncButtons(); }   // 平均数を入れられるように、列を出す
    closeMenu();
    renderWindow(true);
    updateHint();
    updateEndNotice();
    const wrap = $('tableWrap');
    wrap.scrollTop = wrap.scrollHeight;                                 // 新しい品目が見えるように、下までスクロール
    toast('「' + res.item.name + '」を追加しました。平均数(緑・黄・青の列)を入れてください');
  }

  function moveEditingItem(dir) {
    if (!editingId) return;
    if (!C.moveItem(db, editingId, dir)) return;
    saveData();
    syncMoveButtons();
    renderWindow(true);
  }

  function deleteEditingItem() {
    const item = C.findItem(db, editingId);
    if (!item) return;
    const id = item.id;
    closeItemDialog();
    showDialog({
      title: '「' + item.name + '」を削除しますか?',
      message: 'この品目の在庫・入庫の記録も消えます。\n削除する前に、データ全体の控えを残します。',
      buttons: [
        { label: 'やめる' },
        {
          label: '削除する', kind: 'danger', onClick: function () {
            if (!addBackup('「' + item.name + '」を削除する前')) { backupFailedDialog(); return; }
            C.removeItem(db, id);
            invalidate(id);
            if (db.items.length === 0) {          // 品目がなくなったら、開始日も決めなおす (次に追加した月から始まる)
              db.start = null;
              ensureStart();
              buildTimeline();
              invalidateAll();
            }
            saveData();
            renderWindow(true);
            updateHint();
            updateEndNotice();
            toast('削除しました。控えはメニューにあります');
          },
        },
      ],
    });
  }

  // ====================================================================
  //  メニュー(全部消す・控え・表の見かた)
  // ====================================================================

  function formatDateTime(iso) {
    const d = new Date(iso);
    if (Number.isNaN(d.getTime())) return '';
    const pad2 = function (n) { return String(n).padStart(2, '0'); };
    return d.getFullYear() + '/' + (d.getMonth() + 1) + '/' + d.getDate() + ' ' + pad2(d.getHours()) + ':' + pad2(d.getMinutes());
  }

  function openMenu() {
    closePad();
    syncButtons();                       // 「テンキーの表示」の説明を、いまの状態に合わせる
    renderBackups();
    renderPeriodText();
    initCopyCard();                      // 「表をコピー」の日付を、はじめの値(今日〜14日後)にもどす
    initPrintCard();                     // 「印刷」の日付を、はじめの値(今日から2週間)にもどす
    setFileMessage('');
    $('menu').hidden = false;
    $('menuScroll').scrollTop = 0;
  }

  // メニューの「表の期間」の文字 (いまの期間と、終わりまでの日数)
  function renderPeriodText() {
    const left = remainingDays();
    let rest;
    if (left > 0) rest = '今日から終わりまで、あと' + left + '日';
    else if (left === 0) rest = '今日が、表の最後の日です';
    else rest = '表の期間は終わっています';
    $('periodText').textContent = dateText(tl.startKey) + ' 〜 ' + dateText(tl.endKey) + '(' + tl.days + '日ぶん)\n' + rest;
  }

  function closeMenu() {
    $('menu').hidden = true;
  }

  // ====================================================================
  //  表をコピー (指定した日の範囲を、エクセル・スプレッドシートに貼り付けられる形でコピーする)
  //  ・形は画面と同じ: 品目ごとに 在庫・入庫・予測数 の3行 / 横に 日付×(第一・第三・第二)
  //  ・「タブ」で区切った文字にする。カンマ区切り(CSV)の文字をそのまま貼ると、エクセルでは1つのマスに全部入ってしまうが、
  //    タブ区切りなら、エクセルの表をコピーしたときと同じように、貼るだけでマスに分かれる
  //  ・数字と文字だけ (色・罫線は入らない)
  // ====================================================================

  const COPY_DAYS = 14;        // 終了日のはじめの値: 開始日(今日)の14日後

  // 1つのマスの文字。タブ・改行は空白にする(貼ったとき、列や行がずれないように)。「"」をふくむときは、エクセルが読める形に囲む
  function tsvField(s) {
    const t = String(s).replace(/[\t\r\n]+/g, ' ');
    return t.indexOf('"') >= 0 ? '"' + t.replace(/"/g, '""') + '"' : t;
  }

  // fromKey 〜 toKey (どちらも「その日をふくむ」) の表を、タブ区切りの文字にする。
  // 何を入れるかは ui.copyAvg / ui.copyTot / ui.copyOrder (発注の行を入れるときは、平均数の列も入る)
  function buildCopyTsv(fromKey, toKey) {
    const withAvg = ui.copyAvg || ui.copyOrder;
    const places = C.PLACES;
    const days = [];
    for (let i = dayIndexOfKey(fromKey), last = dayIndexOfKey(toKey); i <= last; i++) {
      const key = keyOfDay(i), p = C.parseKey(key);
      days.push({ i: i, key: key, p: p, wd: C.weekdayOf(key), hol: getHolidayName(p.y, p.m, p.d) });
    }
    // 日ごと・場所ごとのマス (1日=3列)。fn(日, 場所, 何日め, 何列め)
    const eachDay = function (fn) {
      const out = [];
      days.forEach(function (d, n) { places.forEach(function (pl, k) { out.push(fn(d, pl, n, k)); }); });
      return out;
    };
    // 平均数の列 (第一・第三・第二)。入れないときは何も足さない
    const avgCols = function (fn) { return withAvg ? places.map(fn) : []; };
    const blank = function () { return ''; };
    const rows = [];

    // 見出し: 1行め=日付(曜日・祝日名)。1日の最初の列にだけ入れる(画面と同じ) / 2行め=場所
    rows.push(['品名', ''].concat(withAvg ? ['平均数', '', ''] : [], eachDay(function (d, pl, n, k) {
      return k === 0 ? d.p.m + '/' + d.p.d + '(' + WEEK[d.wd] + ')' + (d.hol ? ' ' + getHolidayShortName(d.hol) : '') : '';
    })));
    rows.push(['', ''].concat(avgCols(function (pl) { return pl.name; }), eachDay(function (d, pl) { return pl.name; })));

    // 品目ごと
    db.items.forEach(function (item) {
      const cellsBy = {}, fcBy = {};
      places.forEach(function (pl) {
        cellsBy[pl.id] = C.getCells(db, item.id, pl.id);
        fcBy[pl.id] = forecastOf(item, pl.id);
      });
      ROWS.forEach(function (f, ri) {
        // 品名と平均数は、品目の最初の行にだけ入れる (画面では3行ぶんの1マス)
        rows.push([ri === 0 ? item.name : '', ROW_LABEL[f]].concat(
          avgCols(function (pl) { return ri === 0 ? (C.isAvgSet(item, pl.id) ? C.formatNumber(item.avg[pl.id]) : '未設定') : ''; }),
          eachDay(function (d, pl) { return cellView(f, cellsBy[pl.id], fcBy[pl.id], d.key).text; })));
      });
      if (ui.copyOrder) {
        // 発注: 納品単位・発注点の行(設定は平均数の列の位置に入れる) と、発注の目安の行
        ['unit', 'point'].forEach(function (field) {
          rows.push(['', SETTING_INFO[field].label].concat(
            avgCols(function (pl) { return C.formatNumber(C.getOrderSetting(item, field, pl.id)); }),
            eachDay(blank)));
        });
        rows.push(['', '発注'].concat(avgCols(blank), eachDay(function (d, pl) {
          return C.formatNumber(C.reorderQty(fcBy[pl.id], d.key, C.getOrderSetting(item, 'unit', pl.id), C.getOrderSetting(item, 'point', pl.id)));
        })));
      }
    });

    // 入庫の合計 (画面の「入庫計」「入庫総計」。平均数の列を入れるときは、その位置に「平均計」「平均総計」)
    if (ui.copyTot) {
      const tot = calcTotals(days);
      const avgTot = calcAvgTotals();
      rows.push([withAvg ? '平均計' : '合計', '入庫計'].concat(
        avgCols(function (pl) { return totalText(avgTot.byPlace[pl.id]); }),
        eachDay(function (d, pl, n) { return totalText(tot.byPlace[pl.id][n]); })));
      rows.push([withAvg ? '平均総計' : '', '入庫総計'].concat(
        withAvg ? [totalText(avgTot.all), '', ''] : [],
        eachDay(function (d, pl, n, k) { return k === 0 ? totalText(tot.all[n]) : ''; })));
    }

    return rows.map(function (r) { return r.map(tsvField).join('\t'); }).join('\n');
  }

  // 「表をコピー」の入力欄を、いまの設定に合わせる
  function syncCopyCard() {
    if (!$('copyBtn')) return;           // 古い index.html には無い(止まらないよう「あれば」で動かす)
    $('copyAvg').checked = ui.copyAvg || ui.copyOrder;
    $('copyAvg').disabled = ui.copyOrder;    // 発注の行を入れるときは、平均数の列も必ず入る
    $('copyTot').checked = ui.copyTot;
    $('copyOrder').checked = ui.copyOrder;
  }

  function setCopyMessage(text, isError) {
    const el = $('copyMsg');
    el.textContent = text;
    el.classList.toggle('err', !!isError);
  }

  // メニューを開いたとき: 日付をはじめの値(今日〜14日後)にして、入れられる範囲を表の期間にする
  function initCopyCard() {
    if (!$('copyBtn') || !tl) return;
    const first = clamp(todayIndex(), 0, tl.days - 1);
    const last = clamp(first + COPY_DAYS, 0, tl.days - 1);
    $('copyFrom').min = $('copyTo').min = tl.startKey;
    $('copyFrom').max = $('copyTo').max = tl.endKey;
    $('copyFrom').value = keyOfDay(first);
    $('copyTo').value = keyOfDay(last);
    setCopyMessage('', false);
    $('copyText').hidden = true;
    syncCopyCard();
  }

  // クリップボードに入れる。まず今どきの方法(通信しない・自分の端末の中だけ)。だめなら、昔ながらの方法。
  // それでもだめなら、文字の枠を出して、手でコピーしてもらう (戻り値は Promise<コピーできたか>)
  function copyToClipboard(text) {
    const fallback = function () {
      const ta = $('copyText');
      ta.hidden = false;
      ta.value = text;
      ta.focus();
      ta.select();
      try { ta.setSelectionRange(0, text.length); } catch (e) { /* 古い端末では何もしない */ }
      let ok = false;
      try { ok = document.execCommand('copy'); } catch (e) { ok = false; }
      if (ok) ta.hidden = true;           // できたら枠はいらない。だめなら、出したままにして手でコピーしてもらう
      return ok;
    };
    if (navigator.clipboard && navigator.clipboard.writeText && window.isSecureContext) {
      return navigator.clipboard.writeText(text).then(function () { $('copyText').hidden = true; return true; }, function () { return fallback(); });
    }
    return Promise.resolve(fallback());
  }

  // 「コピー」ボタン
  function doCopy() {
    if (db.items.length === 0) { setCopyMessage('品目がありません。先に品目を追加してください', true); return; }
    const from = $('copyFrom').value, to = $('copyTo').value;
    if (!C.parseKey(from) || !C.parseKey(to)) { setCopyMessage('開始日と終了日を入れてください', true); return; }
    if (from > to) { setCopyMessage('終了日は、開始日と同じか、あとの日にしてください', true); return; }
    if (from < tl.startKey || to > tl.endKey) {
      setCopyMessage('表の期間(' + dateText(tl.startKey) + ' 〜 ' + dateText(tl.endKey) + ')の中の日を選んでください', true);
      return;
    }
    const text = buildCopyTsv(from, to);
    const days = dayIndexOfKey(to) - dayIndexOfKey(from) + 1;
    const pf = C.parseKey(from), pt = C.parseKey(to);
    const what = pf.m + '/' + pf.d + '〜' + pt.m + '/' + pt.d + '(' + days + '日ぶん・品目' + db.items.length + '個)';
    copyToClipboard(text).then(function (ok) {
      if (ok) setCopyMessage(what + 'をコピーしました。\nあとは、貼り付けたい所で貼り付けるだけです', false);
      else setCopyMessage('自動でコピーできませんでした。下の枠の文字を、すべて選んでコピーしてください\n(パソコンは Ctrl+A → Ctrl+C / スマホは枠を長押し)', true);
    });
  }

  // ====================================================================
  //  印刷 (パソコンだけ。指定した日の範囲を、A4横の紙に出す)
  //  ・画面の表は見えている日の前後しか作っていないので、印刷用の表は、ここで別に作る
  //  ・全部: 品名・平均数・在庫・入庫・予測数・入庫の合計。1週間ごと、1枚に15品目まで
  //  ・入庫だけ: 品名・入庫・入庫の合計。2週間ごと、1枚に30品目まで(少ないほど行を高くする)
  //  ・発注(納品単位・発注点)の行は、印刷しない
  //  ・数字や品名が、マスに入りきらないときは、字を小さくする(欠けると、ちがう数に見えてしまうため)
  // ====================================================================

  const PRINT_DAYS = 14;          // はじめの値: 開始日から2週間
  const PRINT_MAX_DAYS = 62;      // 一度に印刷できる日数 (紙が多くなりすぎないように)
  const PRINT_PAGE_W = 279;       // 紙の中の横幅 (mm)。A4横 297mm − 左右の余白
  const PRINT_MAX_CW = 14;        // 数字のマスの幅の上限 (日数が少ないとき、間のびしないように)

  // 印刷のボタンは、マウスのある機械(パソコン)だけに出す
  function printAvailable() {
    try { return window.matchMedia('(pointer: fine)').matches; } catch (e) { return false; }
  }

  function setPrintMessage(text, isError) {
    const el = $('printMsg');
    el.textContent = text;
    el.classList.toggle('err', !!isError);
  }

  // メニューを開いたとき (古い index.html には、この欄が無い)
  function initPrintCard() {
    if (!$('printSection') || !tl) return;
    $('printSection').hidden = !printAvailable();
    const first = clamp(todayIndex(), 0, tl.days - 1);
    $('printFrom').min = $('printTo').min = tl.startKey;
    $('printFrom').max = $('printTo').max = tl.endKey;
    $('printFrom').value = keyOfDay(first);
    $('printTo').value = keyOfDay(clamp(first + PRINT_DAYS - 1, 0, tl.days - 1));
    $('printModeBox').querySelectorAll('button').forEach(function (b) {
      b.setAttribute('aria-pressed', String(b.dataset.printMode === ui.printMode));
    });
    setPrintMessage('', false);
  }

  function setPrintMode(mode) {
    ui.printMode = mode === 'recv' ? 'recv' : 'all';
    saveUi();
    $('printModeBox').querySelectorAll('button').forEach(function (b) {
      b.setAttribute('aria-pressed', String(b.dataset.printMode === ui.printMode));
    });
  }

  // 文字の幅のめやす (全角=1、半角=0.62)
  function textUnits(s) {
    let n = 0;
    for (const ch of String(s)) n += ch.charCodeAt(0) < 0x2000 ? 0.62 : 1;
    return n;
  }

  // 幅 mm のマスに入る字の大きさ(pt)。ふつうは base のままで、入りきらないときだけ小さくする
  function fitSize(text, mm, base) {
    const u = textUnits(text);
    if (!u) return '';
    const max = (mm - 0.5) / (u * 0.3528);      // 1pt = 0.3528mm
    if (max >= base) return '';
    return ' style="font-size:' + Math.floor(max * 10) / 10 + 'pt"';
  }

  // 印刷する紙の中身(HTML)を作る。days は [{ i, key, p, wd, hol }, ...]
  function buildPrintPages(fromKey, toKey, mode) {
    const all = mode !== 'recv';
    const days = [];
    for (let i = dayIndexOfKey(fromKey), last = dayIndexOfKey(toKey); i <= last; i++) {
      const key = keyOfDay(i), p = C.parseKey(key);
      days.push({ i: i, key: key, p: p, wd: C.weekdayOf(key), hol: getHolidayName(p.y, p.m, p.d) });
    }
    const places = C.PLACES;
    const perDays = all ? 7 : 14;
    const perItems = all ? 15 : 30;
    const slots = Math.min(perDays, days.length);             // 1枚の横に並べる日数の枠 (端数の紙も、マスの幅は同じにする)
    const lead = all ? [34, 9, 11] : [34];                    // 左の列の幅(mm): 品名 / 平均数 / 行の名前
    const leadW = lead.reduce(function (a, b) { return a + b; }, 0);
    const cw = Math.min(PRINT_MAX_CW, (PRINT_PAGE_W - leadW) / (slots * 3));
    // 行の高さ(mm)。入庫だけは、品目が少ないほど高くする
    const rowH = all ? 3.65 : clamp(164 / (Math.min(db.items.length, perItems) + 2), 4.9, 9.4);
    const fs = all ? 7 : rowH >= 7 ? 9 : 7.5;                 // 数字の字の大きさ(pt)
    const nameFs = all ? 7 : rowH >= 7 ? 10 : 7.5;

    const dayClass = function (d) { return d.hol || d.wd === 0 ? ' sun' : d.wd === 6 ? ' sat' : ''; };
    const cell = function (tag, cls, text) {
      return '<' + tag + (cls ? ' class="' + cls + '"' : '') + fitSize(text, cw, fs) + '>' + esc(text) + '</' + tag + '>';
    };
    const nameCell = function (name, span) {
      // 「全部」は3行ぶんの高さがあるので折り返せる。「入庫だけ」は行が低いので、少し長い名前は字を小さくし、
      // とても長い名前は、2行に折り返す (1行のままだと、字が小さすぎて読めないため)
      let style = '';
      if (!all) {
        const max = (lead[0] - 1.5) / (textUnits(name) * 0.3528);     // 1行に収まる字の大きさ(pt)
        if (max < 6) style = ' style="white-space:normal;overflow-wrap:anywhere;line-height:1.1;font-size:' + Math.floor(Math.min(6, max * 1.8) * 10) / 10 + 'pt"';
        else style = fitSize(name, lead[0] - 1, nameFs);
      }
      return '<th class="nm"' + (span > 1 ? ' rowspan="' + span + '"' : '') + style + '>' + esc(name) + '</th>';
    };
    const dayHead = function (ds) {
      let h = '<colgroup>';
      lead.forEach(function (w) { h += '<col style="width:' + w + 'mm">'; });
      for (let i = 0; i < ds.length * 3; i++) h += '<col style="width:' + cw + 'mm">';
      h += '</colgroup><thead><tr><th rowspan="2" colspan="' + lead.length + '">品名</th>';
      ds.forEach(function (d) {
        const label = d.p.m + '/' + d.p.d + '(' + WEEK[d.wd] + ')';
        h += '<th colspan="3" class="d' + dayClass(d) + '"' + fitSize(label, cw * 3, 7.5) + '>' + label + '</th>';
      });
      h += '</tr><tr>';
      ds.forEach(function () {
        places.forEach(function (pl, k) { h += cell('th', 'p' + pl.id + (k === 0 ? ' d' : ''), pl.name); });
      });
      return h + '</tr></thead>';
    };
    const totalRows = function (ds) {
      const tot = calcTotals(ds);
      let h = '<tr class="top tot"><th colspan="' + lead.length + '">入庫計</th>';
      ds.forEach(function (d, n) {
        places.forEach(function (pl, k) { h += cell('td', 'in' + (k === 0 ? ' d' : ''), totalText(tot.byPlace[pl.id][n])); });
      });
      h += '</tr><tr class="tot"><th colspan="' + lead.length + '">入庫総計</th>';
      ds.forEach(function (d, n) { h += '<td colspan="3" class="in d">' + totalText(tot.all[n]) + '</td>'; });
      return h + '</tr>';
    };
    const itemRows = function (item, ds) {
      const cellsBy = {}, fcBy = {};
      places.forEach(function (pl) {
        cellsBy[pl.id] = C.getCells(db, item.id, pl.id);
        fcBy[pl.id] = forecastOf(item, pl.id);
      });
      let h = '';
      (all ? ROWS : ['r']).forEach(function (f, ri) {
        h += '<tr' + (ri === 0 && all ? ' class="top"' : '') + '>';
        if (ri === 0) h += nameCell(item.name, all ? 3 : 1);
        if (all) {
          // 平均数は、画面と同じで、左の列に上から第一・第三・第二の順に出す
          const pl = places[ri];
          const avg = C.isAvgSet(item, pl.id) ? C.formatNumber(item.avg[pl.id]) : '-';
          h += '<td class="p' + pl.id + '"' + fitSize(avg, lead[1], fs) + '>' + avg + '</td><th>' + ROW_LABEL[f] + '</th>';
        }
        ds.forEach(function (d) {
          places.forEach(function (pl, k) {
            const v = cellView(f, cellsBy[pl.id], fcBy[pl.id], d.key);
            const cls = (f === 's' ? 'stock' : f === 'r' ? 'in' : 'fc') + (v.neg ? ' neg' : '') +
              (all ? '' : dayClass(d)) + (k === 0 ? ' d' : '');
            h += cell('td', cls, v.text);
          });
        });
        h += '</tr>';
      });
      return h;
    };

    const pages = [];
    for (let a = 0; a < days.length; a += perDays) {
      const ds = days.slice(a, a + perDays);
      for (let b = 0; b < db.items.length; b += perItems) {
        pages.push({ ds: ds, items: db.items.slice(b, b + perItems), last: b + perItems >= db.items.length });
      }
    }
    const dayName = function (d) { return d.p.m + '/' + d.p.d + '(' + WEEK[d.wd] + ')'; };
    return pages.map(function (pg, n) {
      const width = leadW + cw * pg.ds.length * 3;
      return '<section class="pp" style="width:' + width + 'mm"><h1><span>' + (all ? '在庫と入庫の予定 ' : '入庫の予定 ') +
        dayName(pg.ds[0]) + ' 〜 ' + dayName(pg.ds[pg.ds.length - 1]) + '</span><small>' + (n + 1) + ' / ' + pages.length + ' ページ</small></h1>' +
        '<table class="' + (all ? 'pall' : 'precv') + '" style="width:' + width + 'mm;--prh:' + rowH + 'mm;--pfs:' + fs + 'pt;--pnfs:' + nameFs + 'pt">' +
        dayHead(pg.ds) + '<tbody>' + pg.items.map(function (item) { return itemRows(item, pg.ds); }).join('') +
        (pg.last ? totalRows(pg.ds) : '') + '</tbody></table></section>';
    }).join('');
  }

  // 印刷が終わったら(やめたときも)、印刷用の表を片づける
  function clearPrint() {
    document.body.classList.remove('printing');
    ['printArea', 'printPageStyle'].forEach(function (id) { const el = $(id); if (el) el.remove(); });
  }

  // 「印刷」ボタン
  function doPrintSheet() {
    if (db.items.length === 0) { setPrintMessage('品目がありません。先に品目を追加してください', true); return; }
    const from = $('printFrom').value, to = $('printTo').value;
    if (!C.parseKey(from) || !C.parseKey(to)) { setPrintMessage('開始日と終了日を入れてください', true); return; }
    if (from > to) { setPrintMessage('終了日は、開始日と同じか、あとの日にしてください', true); return; }
    if (from < tl.startKey || to > tl.endKey) {
      setPrintMessage('表の期間(' + dateText(tl.startKey) + ' 〜 ' + dateText(tl.endKey) + ')の中の日を選んでください', true);
      return;
    }
    if (dayIndexOfKey(to) - dayIndexOfKey(from) + 1 > PRINT_MAX_DAYS) {
      setPrintMessage('一度に印刷できるのは' + PRINT_MAX_DAYS + '日ぶんまでです', true);
      return;
    }
    setPrintMessage('', false);
    clearPrint();
    const area = document.createElement('div');
    area.id = 'printArea';
    area.innerHTML = buildPrintPages(from, to, ui.printMode);
    document.body.appendChild(area);
    const style = document.createElement('style');       // 紙の向きは、印刷するあいだだけ指定する
    style.id = 'printPageStyle';
    style.textContent = '@page { size: A4 landscape; margin: 8mm; }';
    document.head.appendChild(style);
    document.body.classList.add('printing');
    window.print();
  }

  function renderBackups() {
    const sc = $('menuScroll');
    const top = sc.scrollTop;
    const bl = $('backupList');
    if (backups.length === 0) {
      bl.innerHTML = '<div class="card note-card"><p style="margin:0;color:#6c6c70">控えはまだありません。「全部消す」や品目を削除する前に、自動で作られます。</p></div>';
    } else {
      bl.innerHTML = backups.map(function (b, i) {
        return '<div class="card backup" data-i="' + i + '">' +
          '<div class="b-main"><div class="b-title">' + esc(formatDateTime(b.at)) + '</div>' +
          '<div class="b-sub">' + esc(b.reason) + ' / 品目' + b.data.items.length + '個・入力' + b.count + '件</div></div>' +
          '<div class="b-btns"><button type="button" class="btn" data-act="restore">元に戻す</button>' +
          '<button type="button" class="btn danger" data-act="delbackup">削除</button></div></div>';
      }).join('');
    }
    sc.scrollTop = top;
  }

  function clearAllInputs() {
    const count = C.countInputs(db);
    if (count === 0) { toast('消す入力はありません'); return; }
    showDialog({
      title: '在庫と入庫を全部消しますか?',
      message: '入力した在庫・入庫 ' + count + '件を消します。\n品目と平均数は残ります。\n消す前に、今のデータの控えを残します。',
      buttons: [
        { label: 'やめる' },
        {
          label: '全部消す', kind: 'danger', onClick: function () {
            if (!addBackup('在庫入庫を全部消す前')) { backupFailedDialog(); return; }
            C.clearInputs(db);
            saveData();
            rebuildAll();
            renderBackups();
            toast('消しました。控えはメニューにあります');
          },
        },
      ],
    });
  }

  // ====================================================================
  //  古い期間を消す (表の開始日を先へ進める)
  // ====================================================================

  // 選んだ日(月の1日)で消したらどうなるか、コピーで試して結果を返す (本物のデータは変えない)
  function prunePlan() {
    const cut = $('pruneSelect').value;
    const copy = C.cloneDb(db);
    const res = C.pruneBefore(copy, cut);
    return { cut: cut, res: res, endKey: C.addDays(cut, C.periodDays(copy) - 1) };
  }

  function updatePrunePreview() {
    const plan = prunePlan(), r = plan.res;
    const lines = [dateText(plan.cut) + ' より前の在庫・入庫を消します。', '消える入力: ' + r.removed + '件'];
    if (r.carried > 0) lines.push('計算がつながるように、' + dateText(plan.cut) + 'の予測数を「在庫」として ' + r.carried + 'か所に入れ直します。');
    if (r.skipped > 0) lines.push('予測数がマイナスの ' + r.skipped + 'か所は入れ直せないので、次に在庫を入れるまで予測が空らんになります。');
    lines.push('新しい表の期間: ' + dateText(plan.cut) + ' 〜 ' + dateText(plan.endKey));
    lines.push('消す前に、データ全体の控えを自動で残します。');
    $('prunePreview').textContent = lines.join('\n');
  }

  function openPruneDialog() {
    closePad();
    closeMenu();
    const opts = C.cutOptions(db, C.todayKey());
    if (opts.length === 0) { toast('消せる古い期間はまだありません'); return; }
    const sel = $('pruneSelect');
    sel.textContent = '';
    opts.forEach(function (k) {
      const o = document.createElement('option');
      o.value = k;
      o.textContent = dateText(k) + ' より前';
      sel.appendChild(o);
    });
    // はじめに選んでおくのは、約3か月ぶんの過去が残る月の1日 (なければ、いちばん古い選びかた)
    const want = C.monthStart(C.addDays(C.todayKey(), -92));
    let pick = opts[0];
    opts.forEach(function (k) { if (k <= want) pick = k; });
    sel.value = pick;
    $('pruneNow').textContent = '今の表: ' + dateText(tl.startKey) + ' 〜 ' + dateText(tl.endKey);
    updatePrunePreview();
    $('pruneDlg').hidden = false;
  }

  function closePruneDialog() {
    $('pruneDlg').hidden = true;
  }

  function doPrune() {
    const cut = $('pruneSelect').value;
    if (C.cutOptions(db, C.todayKey()).indexOf(cut) < 0) return;     // 選びかたにない日付は受け付けない
    if (!addBackup('古い期間を消す前')) { closePruneDialog(); backupFailedDialog(); return; }
    const res = C.pruneBefore(db, cut);
    closePruneDialog();
    saveData();
    rebuildAll();
    toast('古い期間を消しました(' + res.removed + '件)。控えはメニューにあります');
  }

  // ====================================================================
  //  入庫のみ表示 (その日の入庫を、注文書に書き写しやすい形で出す。見るだけで、データは変えない)
  // ====================================================================

  // 総合計の数の横に出す、小さなトラックの絵 (荷台・運転席・タイヤ2つ。画像ファイルや外部の読み込みは使わない)
  const TRUCK_ICON = '<svg class="truck" viewBox="0 0 32 22" aria-hidden="true" focusable="false">' +
    '<path d="M1 2h18v13H1z M21 6h6l4 5v4H21z"/><circle cx="8" cy="17" r="3.5"/><circle cx="25" cy="17" r="3.5"/></svg>';

  function openOrderDialog(di) {
    closePad();
    if (!(di >= 0 && di < tl.days)) return;
    const key = keyOfDay(di);
    const p = C.parseKey(key);
    const hol = getHolidayName(p.y, p.m, p.d);
    $('orderTitle').textContent = p.m + '月' + p.d + '日(' + WEEK[C.weekdayOf(key)] + ')' + (hol ? ' ' + hol : '');

    const o = C.orderOf(db, key);
    let h;
    if (o.rows.length === 0) {
      h = '<p class="order-none">この日の入庫は入っていません</p>';
    } else {
      h = '<table class="otable"><colgroup><col>' + '<col class="oc">'.repeat(C.PLACES.length) + '</colgroup>';
      h += '<thead><tr><th class="on">品名</th>';
      C.PLACES.forEach(function (pl) { h += '<th class="op p' + pl.id + '">' + pl.name + '</th>'; });
      h += '</tr></thead><tbody>';
      // 注文書に手書きで書き写すとき、記入する位置がずれないように、入庫がない品目も、表と同じ順番で全部出す (入庫がない行は空らん)
      const byId = Object.create(null);
      o.rows.forEach(function (r) { byId[r.id] = r; });
      db.items.forEach(function (item) {
        const r = byId[item.id];
        h += '<tr><th class="on" scope="row">' + esc(item.name) + '</th>';
        C.PLACES.forEach(function (pl) { h += '<td>' + (r ? esc(C.formatNumber(r.values[pl.id])) : '') + '</td>'; });
        h += '</tr>';
      });
      h += '</tbody><tfoot><tr><th class="on">合計</th>';
      C.PLACES.forEach(function (pl) { h += '<td>' + esc(totalText(o.totals[pl.id])) + '</td>'; });
      // 3か所をまとめた総合計 (1台のトラックに積む量の確認用。表の下の「入庫総計」と同じ数)
      h += '</tr><tr class="oall"><th class="on" scope="row">総合計</th><td colspan="' + C.PLACES.length + '">' +
        '<span class="oallv">' + TRUCK_ICON + '<span>' + esc(totalText(o.all)) + '</span></span></td>';
      h += '</tr></tfoot></table>';
    }
    $('orderBody').innerHTML = h;
    $('orderDlg').hidden = false;
    $('orderDlg').querySelector('.dialog').scrollTop = 0;
  }

  function closeOrderDialog() {
    $('orderDlg').hidden = true;
  }

  function onBackupClick(e) {
    const btn = e.target.closest('button[data-act]');
    if (!btn) return;
    const i = Number(btn.closest('.backup').dataset.i);
    const b = backups[i];
    if (!b) return;
    if (btn.dataset.act === 'restore') {
      showDialog({
        title: 'この控えに戻しますか?',
        message: formatDateTime(b.at) + ' の控え(' + b.reason + ')\n品目' + b.data.items.length + '個・入力' + b.count + '件\n\n今のデータは、戻す前に控えとして残します。',
        buttons: [
          { label: 'やめる' },
          {
            label: '元に戻す', kind: 'primary', onClick: function () {
              const restored = C.cloneDb(b.data);
              if (!addBackup('元に戻す前')) { backupFailedDialog(); return; }
              db = restored;
              saveData();
              rebuildAll();
              renderBackups();
              toast('控えのデータに戻しました');
            },
          },
        ],
      });
    } else if (btn.dataset.act === 'delbackup') {
      showDialog({
        title: 'この控えを削除しますか?',
        message: formatDateTime(b.at) + ' の控え(' + b.reason + ')を削除します。元に戻せません。',
        buttons: [
          { label: 'やめる' },
          {
            label: '削除する', kind: 'danger', onClick: function () {
              backups.splice(i, 1);
              saveBackups();
              renderBackups();
            },
          },
        ],
      });
    }
  }

  // ====================================================================
  //  ファイルの控え (全部のデータを1つのファイルにしてアプリの外に置く / そのファイルから戻す)
  //  ・どこにも送らない。ファイルはこの端末の中で作って保存する (スマホは「共有」の画面で保存先を選ぶ)
  //  ・読み込むファイルは、C.validateImport で1つずつ確かめてから使う (外から来たデータは信用しない)
  //  ・置きかえる前に、今のデータを控えに残す (データがあるときだけ。空の控えで、大事な控えを押し出さないため)
  // ====================================================================

  const FILE_MAX_BYTES = 10 * 1024 * 1024;      // これより大きいファイルは、このアプリの控えではない

  function fileData() {
    return JSON.stringify({ app: 'y-yosoku', version: 1, savedAt: new Date().toISOString(), start: db.start, items: db.items, entries: db.entries });
  }

  function fileName() {
    const d = new Date();
    const z = function (n) { return String(n).padStart(2, '0'); };
    return 'Y予測_控え_' + d.getFullYear() + '-' + z(d.getMonth() + 1) + '-' + z(d.getDate()) + '_' + z(d.getHours()) + z(d.getMinutes()) + '.json';
  }

  function setFileMessage(text, isError) {
    const el = $('fileMsg');
    if (!el) return;
    el.textContent = text;
    el.classList.toggle('err', !!isError);
  }

  function downloadFile(text, name) {
    const url = URL.createObjectURL(new Blob([text], { type: 'application/json' }));
    const a = document.createElement('a');
    a.href = url;
    a.download = name;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 10000);
    setFileMessage('保存しました(ふつうは「ダウンロード」の場所に入ります)。\nファイル名: ' + name);
  }

  // スマホ・タブレット(指で触る機械)では「共有」の画面を出して、保存先(「ファイル」アプリや OneDrive)を選べるようにする
  function canShareFile(file) {
    try {
      return !window.matchMedia('(pointer: fine)').matches && !!navigator.share && !!navigator.canShare && navigator.canShare({ files: [file] });
    } catch (e) { return false; }
  }

  function saveToFile() {
    if (db.items.length === 0) { setFileMessage('まだ品目がないので、保存するものがありません', true); return; }
    setFileMessage('');
    const text = fileData();
    const name = fileName();
    let file = null;
    try { file = new File([text], name, { type: 'application/json' }); } catch (e) { file = null; }
    if (!file || !canShareFile(file)) { downloadFile(text, name); return; }
    navigator.share({ files: [file] }).then(function () {
      setFileMessage('共有の画面で選んだ場所に保存されます。\nファイル名: ' + name);
    }, function (err) {
      if (err && err.name === 'AbortError') setFileMessage('保存をやめました', true);
      else downloadFile(text, name);             // 共有できなかったときは、ふつうのダウンロードにする
    });
  }

  function fileErrorDialog(reason) {
    showDialog({
      title: 'このファイルは使えません',
      message: reason + '\n今のデータは、そのままです。',
      buttons: [{ label: 'わかりました', kind: 'primary' }],
    });
  }

  function confirmRestoreFile(text) {
    let obj, loaded;
    try { obj = JSON.parse(text.replace(/^\uFEFF/, '')); } catch (e) { fileErrorDialog('このアプリの控えのファイルではないようです。'); return; }
    try { loaded = C.validateImport(obj); } catch (e) { fileErrorDialog(e.message); return; }
    const when = typeof obj.savedAt === 'string' ? formatDateTime(obj.savedAt) : '';
    const hasData = db.items.length > 0;
    showDialog({
      title: 'このファイルの内容にしますか?',
      message: (when ? when + ' に保存した控え\n' : '') + '品目' + loaded.items.length + '個・入力' + C.countInputs(loaded) + '件\n\n' +
        (hasData ? '今のデータは、置きかえる前に控えとして残します。' : '今はデータがないので、そのまま読み込みます。'),
      buttons: [
        { label: 'やめる' },
        {
          label: '置きかえる', kind: 'primary', onClick: function () {
            if (hasData && !addBackup('ファイルから戻す前')) { backupFailedDialog(); return; }
            db = loaded;
            const saved = saveData();
            rebuildAll();
            renderBackups();
            renderPeriodText();
            initCopyCard();
            if (!saved) { setFileMessage('画面には出ていますが、保存できませんでした。端末の空き容量を確認してください', true); return; }
            setFileMessage('ファイルの内容にしました');
            toast('ファイルの内容にしました');
          },
        },
      ],
    });
  }

  function readFromFile() {
    const input = $('fileInput');
    const f = input.files && input.files[0];
    input.value = '';                           // 同じファイルを、もう一度選べるようにする
    if (!f) return;
    setFileMessage('');
    if (f.size > FILE_MAX_BYTES) { fileErrorDialog('ファイルが大きすぎます。'); return; }
    const reader = new FileReader();
    reader.onload = function () { confirmRestoreFile(String(reader.result)); };
    reader.onerror = function () { fileErrorDialog('ファイルを開けませんでした。'); };
    reader.readAsText(f);
  }

  // ====================================================================
  //  表のタップと、ボタンのつなぎ
  // ====================================================================

  function onTableClick(e) {
    const tot = e.target.closest('tr.rt2 td.t[data-d]');    // 入庫総計の行のマス: 範囲を選ぶ (入力はできないマス)
    if (tot) { onTotalTap(Number(tot.dataset.d)); return; }
    const t = e.target.closest('td.c, [data-act]');
    if (!t) return;
    const act = t.dataset.act;
    if (act === 'add') { openItemDialog(null); return; }
    if (act === 'order') { openOrderDialog(Number(t.dataset.d)); return; }
    const tr = t.closest('tr');
    const id = tr ? tr.dataset.id : null;
    if (!id) return;
    if (act === 'item') { openItemDialog(id); return; }
    if (act === 'avg') { openAvg(id, t.dataset.p); return; }
    if (act === 'unit' || act === 'point') { openSetting(id, t.dataset.p, act); return; }
    if (t.classList.contains('c')) {
      const f = tr.dataset.f;
      if (f === 'f') { toast('予測数は自動で計算されます。青い「在庫」と赤い「入庫」に入れてください'); return; }
      if (f === 'u') { toast('発注の目安は自動で出ます。左の「納品単位」と「発注点」を入れてください'); return; }
      openCell(id, t.dataset.p, Number(t.dataset.d), f);
    }
  }

  // マウスのホイール: Shift(またはCtrl+Shift)を押しながら回すと、Excelと同じように横に動く
  // (ふつうに回したときと、Ctrlだけのとき=ブラウザの拡大は、そのままブラウザにまかせる)
  function onWheel(e) {
    if (!e.shiftKey || e.deltaMode === 2) return;
    const d = Math.abs(e.deltaX) > Math.abs(e.deltaY) ? e.deltaX : e.deltaY;   // ブラウザによっては、すでに横向きの値になっている
    if (!d) return;
    e.preventDefault();
    $('tableWrap').scrollLeft += e.deltaMode === 1 ? d * 16 : d;
  }

  function init() {
    loadData();
    loadBackups();
    loadUi();
    applySizes();
    ensureStart();
    buildTimeline();
    syncButtons();

    // 上のボタン
    $('menuBtn').addEventListener('click', openMenu);
    $('prevMonth').addEventListener('click', function () { goMonth(-1); });
    $('nextMonth').addEventListener('click', function () { goMonth(1); });
    $('todayBtn').addEventListener('click', goToday);
    $('avgBtn').addEventListener('click', toggleAvg);
    $('orderBtn').addEventListener('click', toggleOrder);
    $('orderMenuBtn').addEventListener('click', toggleOrder);
    if ($('focusBtn')) $('focusBtn').addEventListener('click', toggleFocus);   // 古い index.html には無い(止まらないよう「あれば」で付ける)
    $('zoomOut').addEventListener('click', function () { setZoom(ui.zoom - 1); });
    $('zoomIn').addEventListener('click', function () { setZoom(ui.zoom + 1); });

    // 表
    $('tableWrap').addEventListener('click', onTableClick);
    $('tableWrap').addEventListener('scroll', onScroll, { passive: true });
    $('tableWrap').addEventListener('wheel', onWheel, { passive: false });
    $('emptyAdd').addEventListener('click', function () { openItemDialog(null); });
    if ($('rangeClose')) $('rangeClose').addEventListener('click', clearRange);   // 範囲の帯の「×」 (古い index.html には無い)

    // テンキー
    $('pad').addEventListener('click', function (e) {
      const b = e.target.closest('button[data-key]');
      if (b) padPress(b.dataset.key);
    });

    // メニュー
    if ($('padModeBox')) {               // 古い index.html には無い(止まらないよう「あれば」で付ける)
      $('padModeBox').addEventListener('click', function (e) {
        const b = e.target.closest('button[data-pad-mode]');
        if (b) setPadMode(b.dataset.padMode);
      });
    }
    if ($('copyBtn')) {                  // 「表をコピー」 (古い index.html には無い)
      $('copyBtn').addEventListener('click', doCopy);
      $('copyAvg').addEventListener('change', function () { ui.copyAvg = $('copyAvg').checked; saveUi(); syncCopyCard(); });
      $('copyTot').addEventListener('change', function () { ui.copyTot = $('copyTot').checked; saveUi(); syncCopyCard(); });
      $('copyOrder').addEventListener('change', function () { ui.copyOrder = $('copyOrder').checked; saveUi(); syncCopyCard(); });
    }
    if ($('printBtn')) {                 // 「印刷」 (古い index.html には無い)
      $('printBtn').addEventListener('click', doPrintSheet);
      $('printModeBox').addEventListener('click', function (e) {
        const b = e.target.closest('button[data-print-mode]');
        if (b) setPrintMode(b.dataset.printMode);
      });
      window.addEventListener('afterprint', clearPrint);
    }
    if ($('fileSaveBtn')) {              // 「ファイルの控え」 (古い index.html には無い)
      $('fileSaveBtn').addEventListener('click', saveToFile);
      $('fileLoadBtn').addEventListener('click', function () { setFileMessage(''); $('fileInput').click(); });
      $('fileInput').addEventListener('change', readFromFile);
    }
    $('menuClose').addEventListener('click', closeMenu);
    $('clearBtn').addEventListener('click', clearAllInputs);
    $('backupList').addEventListener('click', onBackupClick);

    // 古い期間を消す
    $('pruneBtn').addEventListener('click', openPruneDialog);
    $('endNoticeBtn').addEventListener('click', openPruneDialog);
    $('pruneSelect').addEventListener('change', updatePrunePreview);
    $('pruneGo').addEventListener('click', doPrune);
    $('pruneCancel').addEventListener('click', closePruneDialog);
    $('pruneDlg').addEventListener('click', function (e) {
      if (e.target === $('pruneDlg')) closePruneDialog();
    });

    // 入庫のみ表示
    $('orderClose').addEventListener('click', closeOrderDialog);
    $('orderDlg').addEventListener('click', function (e) {
      if (e.target === $('orderDlg')) closeOrderDialog();
    });

    // 品目の追加・編集
    $('itemSave').addEventListener('click', saveItemDialog);
    $('itemCancel').addEventListener('click', closeItemDialog);
    $('itemUp').addEventListener('click', function () { moveEditingItem(-1); });
    $('itemDown').addEventListener('click', function () { moveEditingItem(1); });
    $('itemDel').addEventListener('click', deleteEditingItem);
    $('itemName').addEventListener('keydown', function (e) {
      if (e.key === 'Enter') { e.preventDefault(); saveItemDialog(); }
    });
    $('itemDlg').addEventListener('click', function (e) {
      if (e.target === $('itemDlg')) closeItemDialog();
    });

    // 確認のメッセージ: 外側を押したら閉じる
    $('dialog').addEventListener('click', function (e) {
      if (e.target === $('dialog')) closeDialog();
    });

    // パソコンのキーボードでも入れられるようにする (テンキーが開いているとき)
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') {
        if (!$('dialog').hidden) closeDialog();
        else if (!$('pruneDlg').hidden) closePruneDialog();
        else if (!$('itemDlg').hidden) closeItemDialog();
        else if (!$('orderDlg').hidden) closeOrderDialog();
        else if (!$('menu').hidden) closeMenu();
        else if (pad) closePad();
        else if (rangeSel) clearRange();
        return;
      }
      if (!pad || !$('dialog').hidden || !$('pruneDlg').hidden || !$('itemDlg').hidden || !$('orderDlg').hidden || !$('menu').hidden) return;
      const tag = e.target && e.target.tagName;
      if (tag === 'INPUT' || tag === 'SELECT' || tag === 'TEXTAREA') return;
      if (e.key >= '0' && e.key <= '9') padPress(e.key);
      else if (e.key === '.') padPress('.');
      else if (e.key === 'Backspace') { e.preventDefault(); padPress('back'); }
      else if (e.key === 'Delete') padPress('clear');
      else if (e.key === 'ArrowLeft') { e.preventDefault(); padPress('mvL'); }       // 矢印キーは十字キーと同じ(1マスずつ)
      else if (e.key === 'ArrowRight') { e.preventDefault(); padPress('mvR'); }
      else if (e.key === 'ArrowUp') { e.preventDefault(); padPress('mvU'); }
      else if (e.key === 'ArrowDown') { e.preventDefault(); padPress('mvD'); }
      // Excelと同じ: Enter=下のマスへ(Shift+Enterは上へ) / Tab=右のマスへ(Shift+Tabは左へ)。閉じるのはEscか画面の「OK」
      // preventDefaultは、Tabで画面のボタンに移ったり、選ばれているボタンがEnterで押されたりするのを止めるため
      else if (e.key === 'Enter') { e.preventDefault(); padPress(e.shiftKey ? 'mvU' : 'mvD'); }
      else if (e.key === 'Tab') { e.preventDefault(); padPress(e.shiftKey ? 'mvL' : 'mvR'); }
    });

    // 画面の広さが変わったとき(タブレットを横にしたときなど): 必要なぶんだけ表を作りなおす
    window.addEventListener('resize', function () {
      if (!tl) return;
      renderWindow(false);
      updateMonthLabel();
      if (pad) {
        syncPadSpacer();
        revealActive();
      }
    });

    // 日付が変わったあとにアプリへ戻ったとき、「今日」の印を直す
    document.addEventListener('visibilitychange', function () {
      if (document.hidden) return;
      updateEndNotice();
      if (!pad) {
        renderWindow(true);
      }
    });

    // 消えにくい保存をお願いする (対応しているブラウザだけ)
    try { if (navigator.storage && navigator.storage.persist) navigator.storage.persist(); } catch (e) { /* なくても困らない */ }

    // 最初の表示: 今日が左はしに来るように
    scrollToDay(todayIndex());
    updateHint();
    updateEndNotice();
  }

  // 電波がなくても開けるようにする (sw.js)。ファイルを直接開いたとき(file:)は使わない
  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    window.addEventListener('load', function () {
      navigator.serviceWorker.register('sw.js').catch(function () { /* 登録できなくても、アプリは普通に動く */ });
    });
  }

  init();
})();
