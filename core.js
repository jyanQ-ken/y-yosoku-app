'use strict';

/* ===== core.js =====
   「計算」と「データの操作」だけを集めたファイルです。画面は作りません。
   (画面を作るのは script.js です。分けておくと、計算だけを自動テストできます)

   ■ このアプリの考え方 (Excelの「y予測」と同じ)
   ・品目ごと・場所ごと(第一・第三・第二)に、毎日「在庫」と「入庫」を入れます。
       在庫 … 実際に数えた数
       入庫 … その日に入ってきた数
   ・「予測数」は自動で計算します。
       在庫を入れた日   → 予測数 = 入れた在庫の数 (予測をリセットする)
       入れていない日   → 予測数 = 前の日の予測数 − 平均数 + 入庫
   ・「平均数」は、1日に使う量です。品目ごと・場所ごとに設定画面で入れます。
   ・日曜・祝日も、毎日同じ量を引きます(Excelと同じ)。

   ・表の期間は「開始日から1000日ぶん」です。終わりが近づいたら、古い期間を消して先へ伸ばせます。
       消すときは、境目の日の予測数を「在庫」として入れ直して、計算がとぎれないようにします。

   ・「発注」の行 (Excelの「納品単位」「発注点」と同じ。画面では、出したいときだけ出します)
       納品単位 … 1回に頼む量 (品目ごと・場所ごと)
       発注点   … 予測数がこの数以下になったら、そろそろ頼む、という目印 (品目ごと・場所ごと)
       「前の日の予測数が発注点以下」で「その日の予測数も発注点以下」の日に、納品単位の数を出します。
       (今日の製造で使って残った数が発注点以下なら、翌日は倉庫に空きがあるので、納品できます、という目安)
       どちらかが未設定(または納品単位が0)の場所には、何も出しません。

   データの形 (db)
     {
       version: 1,
       start: '2026-12-01',        ← 表の開始日 (まだ決まっていないときは null)
       items: [ { id:'i1', name:'サンプル', avg:{ '1':10, '3':2.5, '2':4 },
                  unit:{ '1':60 }, point:{ '1':50 } }, ... ],     ← unit=納品単位・point=発注点 (入れていなければ無い)
       entries: { 'i1': { '1': { '2026-12-16': { s:12, r:5 } } } }
                  品目id  場所id    日付        s=在庫  r=入庫
     }
*/

const YCore = (function () {

  // 場所の並び順は、Excelと同じ「第一・第三・第二」です。
  // id は保存用の目印('1' '3' '2')、name は画面に出す名前です。
  const PLACES = [
    { id: '1', name: '第一' },
    { id: '3', name: '第三' },
    { id: '2', name: '第二' },
  ];

  const MIN_YEAR = 2000;      // 祝日の計算が対応している年の範囲に合わせます
  const MAX_YEAR = 2099;
  const MAX_ITEMS = 200;      // 品目の最大数
  const MAX_NAME_LENGTH = 30; // 品目名の最大文字数
  const MAX_DIGITS = 7;       // 整数部は7けたまで (9999999)
  const MAX_BACKUPS = 3;      // 控えを残しておく数
  const PERIOD_DAYS = 1000;   // 表の期間 (開始日から何日ぶんか)
  const WARN_DAYS = 60;       // 表の終わりまで、あと何日になったらお知らせを出すか (約2か月)

  // ---------- 日付の道具 ----------
  // 日付は "2026-12-16" という文字で扱います。
  // 並べ替えや大小の比べ方が、そのまま日付の順になるので便利です。

  function pad2(n) {
    return String(n).padStart(2, '0');
  }

  function toKey(y, m, d) {
    return y + '-' + pad2(m) + '-' + pad2(d);
  }

  // "2026-12-16" → { y:2026, m:12, d:16 }  (正しい日付でなければ null)
  function parseKey(key) {
    const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(key));
    if (!m) return null;
    const y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
    const t = new Date(Date.UTC(y, mo - 1, d));
    // 2月30日のような「存在しない日」を弾く
    if (t.getUTCFullYear() !== y || t.getUTCMonth() !== mo - 1 || t.getUTCDate() !== d) return null;
    return { y: y, m: mo, d: d };
  }

  // 日付を「1970年1月1日から数えて何日目か」という数にする(日数の足し引き用)
  function dayNumber(key) {
    const p = parseKey(key);
    return Math.round(Date.UTC(p.y, p.m - 1, p.d) / 86400000);
  }

  function keyFromDayNumber(n) {
    const t = new Date(n * 86400000);
    return toKey(t.getUTCFullYear(), t.getUTCMonth() + 1, t.getUTCDate());
  }

  function addDays(key, n) {
    return keyFromDayNumber(dayNumber(key) + n);
  }

  // 曜日 (0=日, 1=月, ... 6=土)
  function weekdayOf(key) {
    const p = parseKey(key);
    return new Date(Date.UTC(p.y, p.m - 1, p.d)).getUTCDay();
  }

  function daysInMonth(y, m) {
    return new Date(Date.UTC(y, m, 0)).getUTCDate();
  }

  // その月の日付を全部 ["2026-12-01", ... "2026-12-31"] で返す
  function monthKeys(y, m) {
    const list = [];
    const last = daysInMonth(y, m);
    for (let d = 1; d <= last; d++) list.push(toKey(y, m, d));
    return list;
  }

  function todayKey(now) {
    const t = now || new Date();
    return toKey(t.getFullYear(), t.getMonth() + 1, t.getDate());
  }

  // ---------- 数字の道具 ----------

  // 小数の計算で出る「0.30000000000000004」のような誤差を消す
  function round6(x) {
    return Math.round(x * 1e6) / 1e6;
  }

  // テンキーで入れた文字 → 数 (空っぽ・「.」だけ・正しくない形は null)
  // 整数は7けたまで、小数は2けたまで
  function parseNumber(text) {
    const s = String(text);
    if (!/^(\d{1,7}(\.\d{0,2})?|\.\d{1,2})$/.test(s)) return null;
    return Number(s);
  }

  // 数 → 画面に出す文字 (小数は2けたまで、むだな0は付けない)。null は ""
  function formatNumber(n) {
    if (n === null || n === undefined || Number.isNaN(n)) return '';
    return String(Number(Number(n).toFixed(2)));
  }

  // 保存データの数として正しいか (0以上、9999999.99まで)
  function isValidAmount(v) {
    return typeof v === 'number' && Number.isFinite(v) && v >= 0 && v <= 9999999.99;
  }

  // ---------- データ全体 ----------

  function emptyDb() {
    return { version: 1, start: null, items: [], entries: {} };
  }

  function cloneDb(db) {
    return JSON.parse(JSON.stringify(db));
  }

  function findItem(db, id) {
    return db.items.find(function (it) { return it.id === id; }) || null;
  }

  // 新しい品目の id を作る ('i1', 'i2', ...)。今ある id と重ならないようにします
  function newItemId(db) {
    let max = 0;
    db.items.forEach(function (it) {
      const m = /^i(\d+)$/.exec(it.id);
      if (m && Number(m[1]) > max) max = Number(m[1]);
    });
    return 'i' + (max + 1);
  }

  // 品目名のチェック → エラーの文章 (問題なければ "")
  function checkName(db, name, exceptId) {
    if (name.length === 0) return '品目名を入れてください';
    if (name.length > MAX_NAME_LENGTH) return '品目名は' + MAX_NAME_LENGTH + '文字までです';
    const dup = db.items.some(function (it) { return it.id !== exceptId && it.name === name; });
    if (dup) return '同じ名前の品目があります';
    return '';
  }

  // 品目を追加する → { ok:true, item } か { ok:false, message }
  function addItem(db, rawName) {
    const name = String(rawName).trim();
    const problem = checkName(db, name, null);
    if (problem) return { ok: false, message: problem };
    if (db.items.length >= MAX_ITEMS) return { ok: false, message: '品目は' + MAX_ITEMS + '個までです' };
    const item = { id: newItemId(db), name: name, avg: {} };
    db.items.push(item);
    return { ok: true, item: item };
  }

  function renameItem(db, id, rawName) {
    const item = findItem(db, id);
    if (!item) return { ok: false, message: '品目が見つかりません' };
    const name = String(rawName).trim();
    const problem = checkName(db, name, id);
    if (problem) return { ok: false, message: problem };
    item.name = name;
    return { ok: true };
  }

  // 品目を上(-1)か下(+1)へ動かす。動かせたら true
  function moveItem(db, id, dir) {
    const i = db.items.findIndex(function (it) { return it.id === id; });
    const j = i + dir;
    if (i < 0 || j < 0 || j >= db.items.length) return false;
    const tmp = db.items[i];
    db.items[i] = db.items[j];
    db.items[j] = tmp;
    return true;
  }

  // 品目を消す (その品目の在庫・入庫の記録も一緒に消えます)
  function removeItem(db, id) {
    const i = db.items.findIndex(function (it) { return it.id === id; });
    if (i < 0) return false;
    db.items.splice(i, 1);
    delete db.entries[id];
    return true;
  }

  // 平均数を入れる (null なら「未設定」にする)
  function setAvg(db, id, place, value) {
    const item = findItem(db, id);
    if (!item) return;
    if (!item.avg) item.avg = {};
    if (value === null || value === undefined) delete item.avg[place];
    else item.avg[place] = value;
  }

  // 平均数を取り出す (未設定は 0 として扱う)
  function getAvg(item, place) {
    const v = item && item.avg ? item.avg[place] : undefined;
    return isValidAmount(v) ? v : 0;
  }

  function isAvgSet(item, place) {
    return !!(item && item.avg && isValidAmount(item.avg[place]));
  }

  // ---------- 発注の設定 (納品単位 'unit' ・ 発注点 'point') ----------
  const ORDER_FIELDS = ['unit', 'point'];

  // 設定を入れる (null なら「未設定」にする)。空になった入れ物は片づけます (入れていない品目のデータを増やさないため)
  function setOrderSetting(db, id, field, place, value) {
    const item = findItem(db, id);
    if (!item || ORDER_FIELDS.indexOf(field) < 0) return;
    if (value === null || value === undefined) {
      if (item[field]) {
        delete item[field][place];
        if (Object.keys(item[field]).length === 0) delete item[field];
      }
    } else {
      if (!item[field]) item[field] = {};
      item[field][place] = value;
    }
  }

  // 設定を取り出す (未設定は null)
  function getOrderSetting(item, field, place) {
    const v = item && item[field] ? item[field][place] : undefined;
    return isValidAmount(v) ? v : null;
  }

  // ---------- 発注の目安 (Excelの「発注点」の行と同じ) ----------
  /*
    values : その品目・場所の予測 (computeForecast の values)
    key    : 調べる日
    unit   : 納品単位 (未設定は null)   point : 発注点 (未設定は null)

    前の日の予測数が発注点以下で、その日の予測数も発注点以下なら、納品単位の数を返します。そうでなければ null。
      ・発注点を割った(以下になった)最初の日は出さず、その次の日から出ます。
        (今日の製造で使って残った数が発注点以下なら、翌日に納品できる、という目安だからです)
      ・入庫を入れて、その日の予測数が発注点より多く戻ったら、出ません。
      ・予測の最初の日 (前の日の予測がない日) は出しません。
    発注点より多いか少ないかは「以下」で見ます。ちょうど同じ数も、発注点以下です。
  */
  function reorderQty(values, key, unit, point) {
    if (unit === null || unit === undefined || point === null || point === undefined) return null;
    if (!(unit > 0)) return null;
    const cur = values[key];
    const prev = values[addDays(key, -1)];
    if (!cur || !prev) return null;
    return prev.v <= point && cur.v <= point ? unit : null;
  }

  // fromKey 〜 toKey のあいだに、発注の目安が出る日が1日でもあるか
  function hasReorder(values, fromKey, toKey, unit, point) {
    if (unit === null || unit === undefined || point === null || point === undefined) return false;
    const last = dayNumber(toKey);
    for (let n = dayNumber(fromKey); n <= last; n++) {
      if (reorderQty(values, keyFromDayNumber(n), unit, point) !== null) return true;
    }
    return false;
  }

  // ---------- 在庫・入庫の記録 ----------

  // その品目・場所の「日付 → { s, r }」を返す (なければ空の入れ物)
  function getCells(db, id, place) {
    return (db.entries[id] && db.entries[id][place]) || {};
  }

  // 1日分を取り出す → { s: 在庫 or null, r: 入庫 or null }
  function getCell(db, id, place, key) {
    const c = getCells(db, id, place)[key];
    return {
      s: c && c.s !== undefined ? c.s : null,
      r: c && c.r !== undefined ? c.r : null,
    };
  }

  // 1日分の field('s'=在庫 / 'r'=入庫) に値を入れる。value が null なら消す。
  // 空になった入れ物は片づけます (データを小さく保つため)
  function setCell(db, id, place, key, field, value) {
    if (!db.entries[id]) db.entries[id] = {};
    if (!db.entries[id][place]) db.entries[id][place] = {};
    const day = db.entries[id][place];
    if (!day[key]) day[key] = {};
    if (value === null || value === undefined) delete day[key][field];
    else day[key][field] = value;
    if (day[key].s === undefined && day[key].r === undefined) delete day[key];
    if (Object.keys(day).length === 0) delete db.entries[id][place];
    if (Object.keys(db.entries[id]).length === 0) delete db.entries[id];
  }

  // 入庫のみ表示: その日の入庫が入っている品目だけを集める (0や空らんの品目は入れない)
  // 返すもの: { rows: [{ id, name, values: { 場所: 数 or null } }], totals: { 場所: 合計 }, all: 3か所の合計 }
  // 合計は、小数の足し算の誤差が出ないように2けたで丸める
  function orderOf(db, key) {
    const rows = [];
    const totals = {};
    PLACES.forEach(function (pl) { totals[pl.id] = 0; });
    db.items.forEach(function (item) {
      const values = {};
      let any = false;
      PLACES.forEach(function (pl) {
        const r = getCell(db, item.id, pl.id, key).r;
        if (r !== null && r > 0) { values[pl.id] = r; totals[pl.id] += r; any = true; }
        else values[pl.id] = null;
      });
      if (any) rows.push({ id: item.id, name: item.name, values: values });
    });
    let all = 0;
    PLACES.forEach(function (pl) {
      totals[pl.id] = Math.round(totals[pl.id] * 100) / 100;
      all += totals[pl.id];
    });
    return { rows: rows, totals: totals, all: Math.round(all * 100) / 100 };
  }

  // 入っている「在庫・入庫」の数を数える (在庫1つ・入庫1つをそれぞれ1件)
  function countInputs(db) {
    let n = 0;
    Object.keys(db.entries).forEach(function (id) {
      Object.keys(db.entries[id]).forEach(function (place) {
        Object.keys(db.entries[id][place]).forEach(function (key) {
          const c = db.entries[id][place][key];
          if (c.s !== undefined) n++;
          if (c.r !== undefined) n++;
        });
      });
    });
    return n;
  }

  // 在庫と入庫を全部消す (品目と平均数は残る)。消した件数を返す
  function clearInputs(db) {
    const n = countInputs(db);
    db.entries = {};
    return n;
  }

  // ---------- 予測の計算 (Excelの「予測数」の行と同じ) ----------
  /*
    cells  : その品目・場所の「日付 → { s, r }」
    avg    : 1日の平均数
    endKey : ここまで計算する (画面に出す月の最終日)

    いちばん最初に在庫を入れた日が、予測のスタートです。
    それより前の日は、予測を出しません (Excelだと0から引き算が始まって
    マイナスの数字になってしまうため、ここは変えています)。

    結果: { startKey, values: { "日付": { v:予測数, fixed:在庫を入れた日か } } }
  */
  function computeForecast(cells, avg, endKey) {
    const values = {};
    let startKey = null;
    Object.keys(cells).forEach(function (k) {
      if (cells[k].s !== undefined && (startKey === null || k < startKey)) startKey = k;
    });
    if (startKey === null || startKey > endKey) return { startKey: null, values: values };

    let prev = 0;
    const last = dayNumber(endKey);
    for (let n = dayNumber(startKey); n <= last; n++) {
      const key = keyFromDayNumber(n);
      const c = cells[key];
      let v, fixed;
      if (c && c.s !== undefined) {
        v = c.s;                                   // 在庫を入れた日 → その数にリセット
        fixed = true;
      } else {
        const receipt = c && c.r !== undefined ? c.r : 0;
        v = round6(prev - avg + receipt);          // 前の日 − 平均数 + 入庫
        fixed = false;
      }
      values[key] = { v: v, fixed: fixed };
      prev = v;
    }
    return { startKey: startKey, values: values };
  }

  // ---------- 表の期間 (開始日から1000日) と、古い期間を消す ----------

  // その日がある月の1日 ("2026-12-16" → "2026-12-01")
  function monthStart(key) {
    const p = parseKey(key);
    return toKey(p.y, p.m, 1);
  }

  // 入力のある日付の、いちばん古い日と新しい日 (入力がなければ null)
  function dateRange(db) {
    let first = null, last = null;
    Object.keys(db.entries).forEach(function (id) {
      Object.keys(db.entries[id]).forEach(function (place) {
        Object.keys(db.entries[id][place]).forEach(function (key) {
          if (first === null || key < first) first = key;
          if (last === null || key > last) last = key;
        });
      });
    });
    return { first: first, last: last };
  }

  // 開始日を、使える範囲に収める (表の終わりが祝日の計算の範囲 2099年をこえないように)
  function fitStart(start) {
    const latest = addDays(MAX_YEAR + '-12-31', -(PERIOD_DAYS - 1));
    const earliest = MIN_YEAR + '-01-01';
    if (start > latest) return latest;
    if (start < earliest) return earliest;
    return start;
  }

  // 開始日がまだ決まっていないとき (はじめて使うときや、古い形式のデータ) の開始日:
  // いちばん古い入力がある月の1日。入力がなければ、今月の1日
  function defaultStart(db, today) {
    const first = dateRange(db).first;
    const base = first !== null && first < today ? first : today;
    return fitStart(monthStart(base));
  }

  // 表に並べる日数: ふつうは1000日。入力が1000日より先にあるときは、そこまで広げる
  function periodDays(db) {
    const last = dateRange(db).last;
    if (db.start === null || last === null) return PERIOD_DAYS;
    return Math.max(PERIOD_DAYS, dayNumber(last) - dayNumber(db.start) + 1);
  }

  // 「ここより前を消す」の選びかた: 開始日より後で、今日までの「月の1日」
  function cutOptions(db, today) {
    const list = [];
    if (db.start === null) return list;
    const s = parseKey(db.start);
    let y = s.y, m = s.m;
    for (;;) {
      m++;
      if (m > 12) { m = 1; y++; }
      const key = toKey(y, m, 1);
      if (key > today) break;
      list.push(key);
    }
    return list;
  }

  /*
    cutKey より前の在庫・入庫を消して、表の開始日を cutKey に進めます。

    予測数は「最後に在庫を入れた日」から1日ずつ引き算してつないでいるので、
    ただ消すと、境目から先の予測の出発点まで消えてしまいます。
    そこで、境目の日の予測数を、その日の「在庫」として入れ直して、計算がとぎれないようにします。
      ・その日にもう在庫が入っているとき / 境目より後に最初の在庫があるとき → 入れ直しは不要
      ・予測数がマイナスのとき → 在庫はマイナスにできないので入れ直さない
        (次に在庫を入れるまで、予測は空らんになる)

    返すもの: { removed: 消した入力の件数, carried: 入れ直した数(場所の数), skipped: マイナスで入れ直せなかった数 }
  */
  function pruneBefore(db, cutKey) {
    const result = { removed: 0, carried: 0, skipped: 0 };

    // 1) 入れ直す値を、消す前に計算しておく
    const carries = [];
    db.items.forEach(function (item) {
      PLACES.forEach(function (pl) {
        const f = computeForecast(getCells(db, item.id, pl.id), getAvg(item, pl.id), cutKey);
        if (f.startKey === null || f.startKey >= cutKey) return;
        const x = f.values[cutKey];
        if (!x || x.fixed) return;
        const v = Math.round(x.v * 100) / 100;
        if (isValidAmount(v)) carries.push({ id: item.id, place: pl.id, value: v });
        else result.skipped++;
      });
    });

    // 2) 境目より前の入力を消す (先に「消すもの」の一覧を作ってから消す)
    const targets = [];
    Object.keys(db.entries).forEach(function (id) {
      Object.keys(db.entries[id]).forEach(function (place) {
        Object.keys(db.entries[id][place]).forEach(function (key) {
          if (key >= cutKey) return;
          ['s', 'r'].forEach(function (f) {
            if (db.entries[id][place][key][f] !== undefined) targets.push({ id: id, place: place, key: key, f: f });
          });
        });
      });
    });
    targets.forEach(function (t) {
      setCell(db, t.id, t.place, t.key, t.f, null);
      result.removed++;
    });

    // 3) 境目の日に、予測数を在庫として入れ直す
    carries.forEach(function (c) {
      setCell(db, c.id, c.place, cutKey, 's', c.value);
      result.carried++;
    });

    db.start = cutKey;
    return result;
  }

  // ---------- 控え(バックアップ) ----------

  // 今のデータの丸ごとコピーを作る。reason=控えを作った理由
  function makeBackup(db, reason, now) {
    return {
      at: (now || new Date()).toISOString(),
      reason: reason,
      count: countInputs(db),
      data: cloneDb(db),
    };
  }

  // 控えのリストの先頭に追加する。MAX_BACKUPS を超えた古いものは捨てる
  function pushBackup(backups, backup) {
    backups.unshift(backup);
    while (backups.length > MAX_BACKUPS) backups.pop();
    return backups;
  }

  // ---------- 書き出し・読み込み ----------

  function exportObject(db, now) {
    return {
      app: 'y-yosoku',
      version: 1,
      exportedAt: (now || new Date()).toISOString(),
      start: db.start,
      items: db.items,
      entries: db.entries,
    };
  }

  // 読み込んだ中身を調べて、安全なデータ(db)にして返す。おかしければ Error を投げる。
  // 外から来たデータは信用せず、1つずつ確かめます。
  function validateImport(obj) {
    if (!obj || typeof obj !== 'object' || obj.app !== 'y-yosoku') {
      throw new Error('このアプリの書き出しファイルではありません');
    }
    if (obj.version !== 1) throw new Error('対応していない形式(バージョン)です');
    if (!Array.isArray(obj.items)) throw new Error('品目のデータがありません');
    if (obj.items.length > MAX_ITEMS) throw new Error('品目が多すぎます');
    if (!obj.entries || typeof obj.entries !== 'object' || Array.isArray(obj.entries)) {
      throw new Error('在庫・入庫のデータがありません');
    }

    const placeIds = PLACES.map(function (p) { return p.id; });
    const db = emptyDb();
    // 表の開始日 (なくてもよい。あれば、正しい日付かを確かめる)
    if (obj.start !== undefined && obj.start !== null) {
      const sp = typeof obj.start === 'string' ? parseKey(obj.start) : null;
      if (!sp || sp.y < MIN_YEAR || sp.y > MAX_YEAR) throw new Error('表の開始日がおかしいです');
      db.start = obj.start;
    }
    // 「すでに見た id / 名前」の記録用。Object.create(null) は、
    // "__proto__" や "constructor" のような特別な名前の影響を受けない空の入れ物です。
    const seenIds = Object.create(null);
    const seenNames = Object.create(null);

    obj.items.forEach(function (it) {
      if (!it || typeof it !== 'object') throw new Error('品目のデータがおかしいです');
      // このアプリが作る id は 'i1' 'i2' … の形だけです。それ以外は受け付けません
      if (typeof it.id !== 'string' || !/^i\d{1,9}$/.test(it.id)) throw new Error('品目のidがおかしいです');
      if (seenIds[it.id]) throw new Error('品目のidが重なっています');
      if (typeof it.name !== 'string') throw new Error('品目名がおかしいです');
      const name = it.name.trim();
      if (name.length === 0 || name.length > MAX_NAME_LENGTH) throw new Error('品目名の長さがおかしいです');
      if (seenNames[name]) throw new Error('同じ名前の品目が重なっています');
      seenIds[it.id] = true;
      seenNames[name] = true;
      const avg = {};
      if (it.avg !== undefined) {
        if (!it.avg || typeof it.avg !== 'object') throw new Error('平均数のデータがおかしいです');
        Object.keys(it.avg).forEach(function (p) {
          if (placeIds.indexOf(p) < 0) throw new Error('知らない場所があります');
          if (!isValidAmount(it.avg[p])) throw new Error('平均数におかしな数字があります');
          avg[p] = it.avg[p];
        });
      }
      const item = { id: it.id, name: name, avg: avg };
      // 納品単位(unit)・発注点(point): なくてもよい。あれば、1つずつ確かめる (入っていない場所は無いまま)
      ORDER_FIELDS.forEach(function (field) {
        if (it[field] === undefined) return;
        if (!it[field] || typeof it[field] !== 'object' || Array.isArray(it[field])) throw new Error('発注の設定のデータがおかしいです');
        const m = {};
        Object.keys(it[field]).forEach(function (p) {
          if (placeIds.indexOf(p) < 0) throw new Error('知らない場所があります');
          if (!isValidAmount(it[field][p])) throw new Error('発注の設定におかしな数字があります');
          m[p] = it[field][p];
        });
        if (Object.keys(m).length > 0) item[field] = m;
      });
      db.items.push(item);
    });

    Object.keys(obj.entries).forEach(function (id) {
      if (!seenIds[id]) throw new Error('品目にない在庫・入庫のデータがあります');
      const byPlace = obj.entries[id];
      if (!byPlace || typeof byPlace !== 'object') throw new Error('在庫・入庫のデータがおかしいです');
      Object.keys(byPlace).forEach(function (p) {
        if (placeIds.indexOf(p) < 0) throw new Error('知らない場所があります');
        const byDay = byPlace[p];
        if (!byDay || typeof byDay !== 'object') throw new Error('在庫・入庫のデータがおかしいです');
        Object.keys(byDay).forEach(function (key) {
          const parsed = parseKey(key);
          if (!parsed || parsed.y < MIN_YEAR || parsed.y > MAX_YEAR) throw new Error('日付がおかしいデータがあります: ' + key);
          const c = byDay[key];
          if (!c || typeof c !== 'object') throw new Error('在庫・入庫のデータがおかしいです');
          ['s', 'r'].forEach(function (f) {
            if (c[f] === undefined) return;
            if (!isValidAmount(c[f])) throw new Error('おかしな数字があります: ' + key);
            setCell(db, id, p, key, f, c[f]);
          });
        });
      });
    });

    return db;
  }

  return {
    PLACES: PLACES, MIN_YEAR: MIN_YEAR, MAX_YEAR: MAX_YEAR,
    MAX_NAME_LENGTH: MAX_NAME_LENGTH, MAX_DIGITS: MAX_DIGITS, MAX_BACKUPS: MAX_BACKUPS,
    PERIOD_DAYS: PERIOD_DAYS, WARN_DAYS: WARN_DAYS,
    toKey: toKey, parseKey: parseKey, addDays: addDays, weekdayOf: weekdayOf,
    daysInMonth: daysInMonth, monthKeys: monthKeys, todayKey: todayKey, dayNumber: dayNumber,
    parseNumber: parseNumber, formatNumber: formatNumber, isValidAmount: isValidAmount,
    emptyDb: emptyDb, cloneDb: cloneDb, findItem: findItem,
    addItem: addItem, renameItem: renameItem, moveItem: moveItem, removeItem: removeItem,
    setAvg: setAvg, getAvg: getAvg, isAvgSet: isAvgSet,
    setOrderSetting: setOrderSetting, getOrderSetting: getOrderSetting,
    reorderQty: reorderQty, hasReorder: hasReorder,
    getCells: getCells, getCell: getCell, setCell: setCell, orderOf: orderOf,
    countInputs: countInputs, clearInputs: clearInputs,
    computeForecast: computeForecast,
    monthStart: monthStart, dateRange: dateRange, fitStart: fitStart, defaultStart: defaultStart,
    periodDays: periodDays, cutOptions: cutOptions, pruneBefore: pruneBefore,
    makeBackup: makeBackup, pushBackup: pushBackup,
    exportObject: exportObject, validateImport: validateImport,
  };
})();
