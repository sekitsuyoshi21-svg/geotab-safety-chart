/*
 * Geotab安全機能表示（MyGeotab Add-In）
 * GO Focus（カメラ）のビデオイベントを、ビデオイベント画面の分類ごとに積み上げグラフで表示する。
 * 外部ライブラリなし。MyGeotab 外で開くと2秒後にデモデータで表示する。
 */
/* global geotab */
var geotab = window.geotab || { addin: {} };
geotab.addin = geotab.addin || {};

geotab.addin.safetyChart = function () {
  'use strict';

  var VERSION = '1.4.1';
  var DAY = 86400000, JST = 9 * 3600000;

  // ---------- 項目（ビデオ → ビデオイベント の分類に合わせる） ----------
  // v1.2.0：ビデオイベント画面の分類のうち、利用者が選んだ15項目を、それぞれ別の色で表示する（「その他」にはまとめない）。
  //   対象外：ボタン押下・車内調整推奨・道路調整推奨・道路調整必要・システム生成・却下されたイベント（EXCLUDE_RE）
  //   前方衝突警告・車線逸脱はビデオイベント画面の分類にないため数えない。
  // 色は項目ごとに固定（件数の順位や表示・非表示で色が変わらないようにする）。積み上げで隣り合う項目は違う系統の色にしている。
  var CATS = [
    { key: 'tailgate', label: '車間距離不足',               color: '#257de0', re: /tailgat|close\s*following|車間/i },
    { key: 'stop',     label: '一時停止不停止',             color: '#f47230', re: /rolling\s*stop|一時停止/i },
    { key: 'distract', label: '脇見',                       color: '#00b894', re: /distract|脇見/i },
    { key: 'lookdown', label: '視線下向き',                 color: '#6a4ce2', re: /look(ing)?\s*down|視線/i },
    { key: 'headturn', label: '頭部回転',                   color: '#f2a600', re: /head\s*(turn|rotat)|頭部/i },
    { key: 'phone',    label: 'スマートフォン',             color: '#ec4647', re: /phone|スマ|携帯/i },
    { key: 'seatbelt', label: 'シートベルト',               color: '#0f4a96', re: /camera.*seat\s*belt|no\s*seat\s*belt|シートベルト/i },
    { key: 'yawn',     label: 'あくび',                     color: '#008a17', re: /yawn|あくび/i },
    { key: 'drink',    label: '食事と飲み物',               color: '#ee7fac', re: /drink|eating|飲食|食事/i },
    { key: 'smoke',    label: '喫煙',                       color: '#8a5a2b', re: /smok|喫煙/i },
    { key: 'fatigue',  label: '疲労',                       color: '#3fb0d9', re: /fatigue|drows|居眠り|疲労/i },
    { key: 'eyerub',   label: '目こすり',                   color: '#b8378a', re: /eye\s*rub|rubbing|目こすり/i },
    { key: 'dismount', label: 'ドライブレコーダー取り外し', color: '#5b8c00', re: /dismount|取り外し/i },
    { key: 'cabin',    label: '車内遮断',                   color: '#7f8c9a', re: /cabin\s*camera\s*obstruct|車内.*遮/i },
    { key: 'speedsign',label: '速度標識',                   color: '#c2410c', re: /speed\s*sign|速度標識/i }
  ];
  var EXCLUDE_RE = /button|ボタン|adjust|調整|cover\s*removed|カバー|system|システム|dismissed|却下/i;
  var CAT_BY_KEY = {}; CATS.forEach(function (c) { CAT_BY_KEY[c.key] = c; });
  var ME_RE = /^\s*ME(?![a-z])|mobileye|モービルアイ/i;
  var DEDUPE_MS = 15000;   // 同じ車両・同じ項目で15秒以内（新旧ルールの重複）は1件にまとめる

  function catOfRule(name) {
    name = String(name || '');
    if (ME_RE.test(name) || EXCLUDE_RE.test(name)) return null;
    for (var i = 0; i < CATS.length; i++) if (CATS[i].re.test(name)) return CATS[i];
    return null;
  }
  function seriesOf(cat) { return cat; }
  var SERIES = CATS;

  // ---------- 状態 ----------
  var api = null, state = null, demo = false, bound = false, loading = false;
  var data = null;            // { events, devices, drivers, from, to, prevFrom, days }
  var view = { hidden: {}, by: 'driver', group: '', driver: '', device: '' };
  var storageKey = 'safetyChart:demo';
  var root = null;

  function $(id) { return document.getElementById(id); }
  function esc(s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); }
  function load(k, d) { try { var v = localStorage.getItem(storageKey + ':' + k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } }
  function save(k, v) { try { localStorage.setItem(storageKey + ':' + k, JSON.stringify(v)); } catch (e) { /* 保存できなくても続行 */ } }
  function jstMidnight(t) { return Math.floor((t + JST) / DAY) * DAY - JST; }
  function fmtDay(t) { var d = new Date(t + JST); return (d.getUTCMonth() + 1) + '/' + d.getUTCDate(); }
  function fmtDayW(t) { var d = new Date(t + JST); return (d.getUTCMonth() + 1) + '/' + d.getUTCDate() + '(' + '日月火水木金土'[d.getUTCDay()] + ')'; }
  function num(n) { return Math.round(n).toLocaleString('ja-JP'); }

  function call(method, params) {
    return new Promise(function (ok, ng) { api.call(method, params, ok, ng); });
  }
  function multi(calls) {
    if (!calls.length) return Promise.resolve([]);
    return new Promise(function (ok, ng) { api.multiCall(calls, ok, ng); });
  }
  function idOf(ref) { return ref ? (typeof ref === 'string' ? ref : ref.id) : null; }

  function showMsg(text, err) {
    var m = $('sc-msg'); m.hidden = !text; m.textContent = text || ''; m.className = 'sc-msg' + (err ? ' err' : '');
  }

  // ---------- 期間 ----------
  function period() {
    var days = +$('sc-days').value || 30, now = Date.now();
    var from = jstMidnight(now) - (days - 1) * DAY;
    return { days: days, from: from, to: now, prevFrom: from - days * DAY };
  }

  // ---------- データの読み込み（MyGeotab） ----------
  function loadLive(p) {
    return call('Get', { typeName: 'Rule' }).then(function (rules) {
      var sel = (rules || []).map(function (r) { return { rule: r, cat: catOfRule(r.name) }; }).filter(function (x) { return x.cat; });
      if (!sel.length) throw new Error('カメラ（GO Focus）のルールが見つかりませんでした。');
      var groups = state && state.getGroupFilter ? state.getGroupFilter() : null;
      var calls = [
        ['Get', { typeName: 'Device', search: groups && groups.length ? { groups: groups } : {}, resultsLimit: 5000 }],
        ['Get', { typeName: 'User', search: { isDriver: true }, resultsLimit: 5000 }],
        ['Get', { typeName: 'Group', resultsLimit: 10000 }]
      ];
      sel.forEach(function (x) {
        calls.push(['Get', { typeName: 'ExceptionEvent', search: { ruleSearch: { id: x.rule.id }, fromDate: new Date(p.prevFrom).toISOString(), toDate: new Date(p.to).toISOString() }, resultsLimit: 50000 }]);
      });
      return multi(calls).then(function (r) {
        var devices = {}, drivers = {}, events = [], devRaw = {};
        (r[0] || []).forEach(function (d) { devices[d.id] = d.name || d.id; devRaw[d.id] = (d.groups || []).map(function (g) { return g.id; }); });
        // 運転手の名前：j21 では「名（First name）」の欄に苗字が入っているため「名の欄 → 姓の欄」の順
        (r[1] || []).forEach(function (u) { drivers[u.id] = ((u.firstName || '') + ' ' + (u.lastName || '')).trim() || u.name || u.id; });
        sel.forEach(function (x, i) {
          (r[3 + i] || []).forEach(function (e) {
            var dv = idOf(e.device); if (!devices[dv]) return;   // 選んだグループ以外の車両は除く
            events.push({ t: +new Date(e.activeFrom), devId: dv, drvId: idOf(e.driver), cat: x.cat });
          });
        });
        var out = { events: dedupe(events), devices: devices, drivers: drivers, hasRule: {} };
        sel.forEach(function (x) { out.hasRule[x.cat.key] = true; });
        setGroups(out, (r[2] || []).map(function (g) { return { id: g.id, name: g.name, children: (g.children || []).map(function (c) { return c.id; }) }; }), devRaw);
        return out;
      });
    });
  }

  // ---------- グループ（v1.1.0） ----------
  // 車両に設定したグループ（営業所・会社など）。上位のグループを選ぶと下位のグループの車両も含む。
  // Geotab標準の仕組み用グループ（GroupCompanyId など）と、車両が1台もないグループは選択肢に出さない。
  function setGroups(d, list, devRaw) {
    var byId = {}, parent = {};
    list.forEach(function (g) { byId[g.id] = g; });
    list.forEach(function (g) { g.children.forEach(function (c) { parent[c] = g.id; }); });
    var devGroups = {}, count = {};
    Object.keys(devRaw).forEach(function (dv) {
      var set = {};
      devRaw[dv].forEach(function (gid) { for (var g = gid, k = 0; g && k < 30; g = parent[g], k++) set[g] = 1; });
      devGroups[dv] = set;
      Object.keys(set).forEach(function (g) { count[g] = (count[g] || 0) + 1; });
    });
    var builtin = /^Group\w*Id$/, opts = [];
    function walk(gid, depth) {
      var g = byId[gid]; if (!g) return;
      var show = !builtin.test(gid) && count[gid];
      if (show) opts.push({ id: gid, name: g.name || gid, depth: depth, n: count[gid] });
      g.children.map(function (c) { return byId[c]; }).filter(Boolean)
        .sort(function (a, b) { return String(a.name).localeCompare(String(b.name), 'ja'); })
        .forEach(function (c) { walk(c.id, show ? depth + 1 : depth); });
    }
    list.filter(function (g) { return !parent[g.id]; }).forEach(function (g) { walk(g.id, 0); });
    d.groups = opts; d.devGroups = devGroups;
  }
  function inGroup(devId) { return !view.group || !!((data.devGroups || {})[devId] || {})[view.group]; }
  function fillGroups() {
    var sel = $('sc-group'), gs = data.groups || [];
    sel.innerHTML = '<option value="">すべてのグループ</option>' + gs.map(function (g) {
      return '<option value="' + esc(g.id) + '">' + new Array(g.depth + 1).join('　') + esc(g.name) + '（' + g.n + '台）</option>';
    }).join('');
    sel.value = gs.some(function (g) { return g.id === view.group; }) ? view.group : '';
    view.group = sel.value;
    sel.disabled = !gs.length;
  }
  function dedupe(events) {
    events.sort(function (a, b) { return a.devId < b.devId ? -1 : a.devId > b.devId ? 1 : a.cat.key < b.cat.key ? -1 : a.cat.key > b.cat.key ? 1 : a.t - b.t; });
    var out = [], last = null;
    events.forEach(function (e) {
      if (last && last.devId === e.devId && last.cat === e.cat && e.t - last.t <= DEDUPE_MS) return;
      out.push(e); last = e;
    });
    return out;
  }

  // ---------- デモデータ ----------
  function loadDemo(p) {
    var seed = 7; function rnd() { seed = (seed * 16807) % 2147483647; return (seed - 1) / 2147483646; }
    var devNames = ['名古屋102あ999', '名古屋102あ992', '名古屋101あ898', '名古屋800い2211', '八王子100あ7769', '尾張小牧100か1302', '名古屋102あ899', '名古屋800い2556', '豊田100さ4410', '岡崎400た1188'];
    var drvNames = ['渡壁 正博', '中村 孝志', '杉江 和久', '幅下 好政', '沢津橋 貴', '谷 良秀', '山田 聖貴', '横田 孝', '黒田 陽介'];
    var devices = {}, drivers = {}, events = [];
    devNames.forEach(function (n, i) { devices['b' + (i + 1)] = n; });
    drvNames.forEach(function (n, i) { drivers['u' + (i + 1)] = n; });
    // 項目ごとの1日あたりの件数の目安（全体）
    var rate = { tailgate: 9, stop: 4, distract: 7, lookdown: 5, headturn: 1.5, phone: 1.5, seatbelt: 0.8, yawn: 3.5, drink: 4, smoke: 0.7, fatigue: 0.9, eyerub: 1.1, dismount: 0.2, cabin: 0.6, speedsign: 0.5 };
    var devW = devNames.map(function () { return 0.4 + rnd() * 1.6; }), sumW = devW.reduce(function (a, b) { return a + b; }, 0);
    for (var day = jstMidnight(p.prevFrom); day < p.to; day += DAY) {
      var dow = new Date(day + JST).getUTCDay(), f = dow === 0 ? 0.35 : dow === 6 ? 0.6 : 1;
      Object.keys(rate).forEach(function (k) {
        var n = Math.round(rate[k] * f * (0.6 + rnd() * 0.8) * (day >= p.from ? 1 : 1.12));
        for (var j = 0; j < n; j++) {
          var x = rnd() * sumW, di = 0; while (x > devW[di] && di < devW.length - 1) { x -= devW[di]; di++; }
          var t = day + (5 + Math.floor(rnd() * 15)) * 3600000 + Math.floor(rnd() * 3600000);
          if (t > p.to) continue;
          events.push({ t: t, devId: 'b' + (di + 1), drvId: rnd() < 0.12 ? 'UnknownDriverId' : 'u' + (di % drvNames.length + 1), cat: CAT_BY_KEY[k] });
        }
      });
    }
    var out = { events: events, devices: devices, drivers: drivers }, devRaw = {};
    Object.keys(devices).forEach(function (id, i) { devRaw[id] = [i < 4 ? 'g11' : i < 7 ? 'g12' : 'g2']; });
    setGroups(out, [
      { id: 'GroupCompanyId', name: '会社', children: ['g1', 'g2'] },
      { id: 'g1', name: 'デモ運輸', children: ['g11', 'g12'] },
      { id: 'g11', name: '名古屋営業所', children: [] }, { id: 'g12', name: '小牧営業所', children: [] },
      { id: 'g2', name: 'デモ物流', children: [] }
    ], devRaw);
    return Promise.resolve(out);
  }

  // ---------- 集計 ----------
  function nameOf(kind, id) {
    if (kind === 'driver') return !id || id === 'UnknownDriverId' ? '（運転手未割当）' : (data.drivers[id] || '（運転手 ' + id + '）');
    return data.devices[id] || id;
  }
  function filtered(from, to) {
    return data.events.filter(function (e) {
      if (e.t < from || e.t > to) return false;
      if (view.group && !inGroup(e.devId)) return false;
      if (view.driver && e.drvId !== view.driver) return false;
      if (view.device && e.devId !== view.device) return false;
      return true;
    });
  }
  function visibleSeries() { return SERIES.filter(function (s) { return !view.hidden[s.key]; }); }

  // ---------- 描画 ----------
  function render() {
    if (!data) return;
    var cur = filtered(data.from, data.to), prev = filtered(data.prevFrom, data.from - 1);
    var vis = {}; visibleSeries().forEach(function (s) { vis[s.key] = true; });
    var shown = cur.filter(function (e) { return vis[seriesOf(e.cat).key]; });
    renderKpis(cur, prev);
    renderLegend(cur);
    renderTime(shown);
    renderRank(shown);
    renderTable(cur, prev);
  }

  // MyGeotab にその項目のルールがない（＝この画面では数えられない）か
  function noRule(cat) { return !!(data && data.hasRule && !data.hasRule[cat.key]); }
  function countByCat(list) {
    var m = {}; list.forEach(function (e) { m[e.cat.key] = (m[e.cat.key] || 0) + 1; }); return m;
  }

  function renderKpis(cur, prev) {
    $('k-total').textContent = num(cur.length);
    var d = cur.length - prev.length, kp = $('k-prev');
    kp.textContent = prev.length ? '前の期間 ' + num(prev.length) + '件（' + (d > 0 ? '+' : '') + num(d) + '）' : '前の期間 0件';
    kp.className = d > 0 ? 'up' : d < 0 ? 'down' : '';
    $('k-day').textContent = (cur.length / data.days).toFixed(1);
    var by = countByCat(cur), top = Object.keys(by).sort(function (a, b) { return by[b] - by[a]; })[0];
    $('k-top').textContent = top ? CAT_BY_KEY[top].label : '–';
    $('k-top-n').textContent = top ? num(by[top]) + '件（' + Math.round(by[top] * 100 / cur.length) + '%）' : '';
    var devs = {}; cur.forEach(function (e) { devs[e.devId] = 1; });
    $('k-dev').textContent = num(Object.keys(devs).length);
  }

  function renderLegend(cur) {
    var by = countByCat(cur), sByS = {};
    cur.forEach(function (e) { var k = seriesOf(e.cat).key; sByS[k] = (sByS[k] || 0) + 1; });
    $('sc-legend').innerHTML = SERIES.map(function (s) {
      return '<button type="button" data-key="' + s.key + '" class="' + (view.hidden[s.key] ? 'off' : '') + '" aria-pressed="' + !view.hidden[s.key] + '"' +
        ' title="' + (noRule(s) ? 'MyGeotabにこの項目のルールがないため数えられません' : 'クリックで表示／非表示') + '">' +
        '<i style="background:' + s.color + '"></i>' + esc(s.label) + ' <b>' + (noRule(s) ? '－' : num(sByS[s.key] || 0)) + '</b></button>';
    }).join('') +
      // v1.3.0：まとめて表示・非表示
      '<span class="sc-legend-all"><button type="button" data-act="all">全て表示</button><button type="button" data-act="none">全てクリア</button></span>';
  }

  // 期間の区切り：30日以下は日別、それより長いと週別（月曜はじまり）
  function buckets() {
    var out = [], weekly = data.days > 31;
    if (!weekly) {
      for (var t = data.from; t <= data.to; t += DAY) out.push({ from: t, to: t + DAY - 1, label: fmtDay(t), title: fmtDayW(t) });
    } else {
      var t0 = data.from, dow = (new Date(t0 + JST).getUTCDay() + 6) % 7;  // 月曜=0
      t0 -= dow * DAY;
      for (var w = t0; w <= data.to; w += 7 * DAY) {
        var a = Math.max(w, data.from), b = Math.min(w + 7 * DAY - 1, data.to);
        out.push({ from: a, to: b, label: fmtDay(a), title: fmtDayW(a) + '〜' + fmtDayW(jstMidnight(b)) });
      }
    }
    $('sc-time-title').textContent = (weekly ? '週別' : '日別') + 'のビデオイベント（項目別の積み上げ）';
    return out;
  }

  function stackOf(list) {
    var v = {}, sub = {};
    list.forEach(function (e) {
      var s = seriesOf(e.cat).key; v[s] = (v[s] || 0) + 1;
      if (s === 'other') sub[e.cat.key] = (sub[e.cat.key] || 0) + 1;
    });
    return { v: v, sub: sub, total: list.length };
  }
  // 目盛りは4本。1目盛りが 1・2・5・10… のきりのよい整数になるように上限を決める（v1.0.1：38・25 のような目盛りを避ける）
  function niceMax(m) {
    var raw = Math.max(1, m / 4), p = Math.pow(10, Math.floor(Math.log10(raw))), n = raw / p;
    var step = (n <= 1 ? 1 : n <= 1.5 && p >= 10 ? 1.5 : n <= 2 ? 2 : n <= 2.5 && p >= 10 ? 2.5 : n <= 5 ? 5 : 10) * p;
    return step * 4;
  }
  // 上（横棒は右）の角だけ丸めた四角
  function barPath(x, y, w, h, r, horiz) {
    r = Math.max(0, Math.min(r, w / 2, h / 2));
    if (!r) return 'M' + x + ',' + y + 'h' + w + 'v' + h + 'h' + (-w) + 'Z';
    if (horiz) return 'M' + x + ',' + y + 'h' + (w - r) + 'a' + r + ',' + r + ' 0 0 1 ' + r + ',' + r + 'v' + (h - 2 * r) + 'a' + r + ',' + r + ' 0 0 1 ' + (-r) + ',' + r + 'h' + (r - w) + 'Z';
    return 'M' + x + ',' + (y + h) + 'v' + (r - h) + 'a' + r + ',' + r + ' 0 0 1 ' + r + ',' + (-r) + 'h' + (w - 2 * r) + 'a' + r + ',' + r + ' 0 0 1 ' + r + ',' + r + 'v' + (h - r) + 'Z';
  }

  var tipRows = [];   // ホバー用：各棒の内訳
  function tipHtml(title, st) {
    var h = '<div class="t">' + esc(title) + '</div>';
    visibleSeries().slice().reverse().forEach(function (s) {
      var n = st.v[s.key] || 0; if (!n) return;
      h += '<div class="r"><i style="background:' + s.color + '"></i><span>' + esc(s.label) + '</span><b>' + num(n) + '</b></div>';
      if (s.key === 'other') Object.keys(st.sub).sort(function (a, b) { return st.sub[b] - st.sub[a]; }).forEach(function (k) {
        h += '<div class="r sub"><span>' + esc(CAT_BY_KEY[k].label) + '</span><b>' + num(st.sub[k]) + '</b></div>';
      });
    });
    return h + '<div class="sum"><span>合計</span><span>' + num(st.total) + '件</span></div>';
  }

  function emptyMsg() { return '<div class="sc-empty">' + (visibleSeries().length ? 'この条件のビデオイベントはありません' : '表示する項目を選んでください（上の項目のボタン、または「全て表示」）') + '</div>'; }
  function renderTime(list) {
    var el = $('sc-time'), bs = buckets(), W = Math.max(320, el.clientWidth || 800), H = 300;
    var m = { l: 40, r: 8, t: 18, b: 26 }, iw = W - m.l - m.r, ih = H - m.t - m.b;
    var stacks = bs.map(function (b) { return stackOf(list.filter(function (e) { return e.t >= b.from && e.t <= b.to; })); });
    var max = niceMax(Math.max.apply(null, stacks.map(function (s) { return s.total; }).concat([1])));
    var step = iw / bs.length, bw = Math.max(3, Math.min(36, step * 0.68));
    var y = function (v) { return m.t + ih - v / max * ih; };
    var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" height="' + H + '" role="img" aria-label="ビデオイベントの積み上げ棒グラフ">';
    for (var g = 0; g <= 4; g++) {
      var gv = max * g / 4, gy = y(gv);
      s += '<line x1="' + m.l + '" x2="' + (W - m.r) + '" y1="' + gy + '" y2="' + gy + '" stroke="' + (g ? '#e7e7e7' : '#c2c2c2') + '" stroke-width="1"/>' +
        '<text x="' + (m.l - 6) + '" y="' + (gy + 4) + '" text-anchor="end">' + num(gv) + '</text>';
    }
    var every = Math.max(1, Math.ceil(bs.length / Math.max(1, Math.floor(iw / 46))));
    var vis = visibleSeries(), maxI = 0;
    stacks.forEach(function (st, i) { if (st.total > stacks[maxI].total) maxI = i; });
    tipRows = [];
    bs.forEach(function (b, i) {
      var cx = m.l + step * i + step / 2, x = cx - bw / 2, acc = 0, st = stacks[i];
      var segs = vis.filter(function (sr) { return st.v[sr.key]; });
      segs.forEach(function (sr, k) {
        var n = st.v[sr.key], y0 = y(acc), y1 = y(acc + n), h = y0 - y1;
        var top = k === segs.length - 1;
        // 2px の隙間（下の段との間）
        var gap = k ? 2 : 0, hh = Math.max(0.5, h - gap);
        s += '<path d="' + barPath(x, y1, bw, hh, top ? 4 : 0) + '" fill="' + sr.color + '"/>';
        acc += n;
      });
      if (i === maxI && st.total) s += '<text class="sc-total" x="' + cx + '" y="' + (y(st.total) - 5) + '" text-anchor="middle">' + num(st.total) + '</text>';
      if (i % every === 0) s += '<text x="' + cx + '" y="' + (H - 8) + '" text-anchor="middle">' + esc(b.label) + '</text>';
      tipRows.push(tipHtml(b.title, st));
      s += '<rect class="hit" data-i="' + i + '" data-c="time" x="' + (m.l + step * i) + '" y="' + m.t + '" width="' + step + '" height="' + ih + '"/>';
    });
    s += '</svg>';
    el.innerHTML = list.length ? s : emptyMsg();
    el._tips = tipRows;
  }

  function renderRank(list) {
    var el = $('sc-rank'), by = view.by, groups = {};
    list.forEach(function (e) { var k = by === 'driver' ? (e.drvId || 'UnknownDriverId') : e.devId; (groups[k] = groups[k] || []).push(e); });
    var keys = Object.keys(groups).sort(function (a, b) { return groups[b].length - groups[a].length; }).slice(0, 15);
    if (!keys.length) { el.innerHTML = emptyMsg(); return; }
    var W = Math.max(320, el.clientWidth || 800), rowH = 26, m = { l: Math.min(170, W * 0.32), r: 48, t: 4 };
    var H = m.t + keys.length * rowH + 22, iw = W - m.l - m.r;
    var stacks = keys.map(function (k) { return stackOf(groups[k]); });
    var max = niceMax(stacks[0].total), xs = function (v) { return m.l + v / max * iw; };
    var s = '<svg viewBox="0 0 ' + W + ' ' + H + '" height="' + H + '" role="img" aria-label="運転手・車両別の積み上げ横棒グラフ">';
    for (var g = 0; g <= 4; g++) {
      var gx = xs(max * g / 4);
      s += '<line x1="' + gx + '" x2="' + gx + '" y1="' + m.t + '" y2="' + (H - 20) + '" stroke="' + (g ? '#e7e7e7' : '#c2c2c2') + '"/>' +
        '<text x="' + gx + '" y="' + (H - 6) + '" text-anchor="middle">' + num(max * g / 4) + '</text>';
    }
    var vis = visibleSeries(), tips = [];
    keys.forEach(function (k, i) {
      var st = stacks[i], y0 = m.t + i * rowH + 5, bh = rowH - 10, acc = 0, name = nameOf(by, k);
      var segs = vis.filter(function (sr) { return st.v[sr.key]; });
      s += '<text class="sc-name" x="' + (m.l - 8) + '" y="' + (y0 + bh / 2 + 4) + '" text-anchor="end">' + esc(name.length > 14 ? name.slice(0, 13) + '…' : name) + '</text>';
      segs.forEach(function (sr, j) {
        var n = st.v[sr.key], x0 = xs(acc), x1 = xs(acc + n), gap = j ? 2 : 0;
        s += '<path d="' + barPath(x0 + gap, y0, Math.max(0.5, x1 - x0 - gap), bh, j === segs.length - 1 ? 4 : 0, true) + '" fill="' + sr.color + '"/>';
        acc += n;
      });
      s += '<text class="sc-total" x="' + (xs(st.total) + 6) + '" y="' + (y0 + bh / 2 + 4) + '">' + num(st.total) + '</text>';
      tips.push(tipHtml(name, st));
      s += '<rect class="hit" data-i="' + i + '" data-c="rank" x="0" y="' + (m.t + i * rowH) + '" width="' + W + '" height="' + rowH + '"/>';
    });
    el.innerHTML = s + '</svg>';
    el._tips = tips;
  }

  function renderTable(cur, prev) {
    var a = countByCat(cur), b = countByCat(prev), total = cur.length || 1, rows = '';
    function row(label, color, n, p, sub) {
      var d = n - p;
      return '<tr><td class="' + (sub ? 'sub' : '') + '">' + (color ? '<i style="background:' + color + '"></i>' : '') + esc(label) + '</td>' +
        '<td class="num">' + num(n) + '</td><td class="num">' + (n * 100 / total).toFixed(1) + '%</td><td class="num">' + num(p) + '</td>' +
        '<td class="num ' + (d > 0 ? 'up' : d < 0 ? 'down' : '') + '">' + (d > 0 ? '+' : '') + num(d) + '</td></tr>';
    }
    SERIES.forEach(function (s) {
      rows += row(s.label + (noRule(s) ? '（対応するルールなし）' : ''), s.color, a[s.key] || 0, b[s.key] || 0);
    });
    $('sc-table').innerHTML = rows;
  }

  // ---------- ツールチップ ----------
  function onMove(ev) {
    var t = ev.target, tip = $('sc-tip');
    if (!t.classList || !t.classList.contains('hit')) { tip.hidden = true; return; }
    var el = t.closest('.sc-chart'), html = el && el._tips && el._tips[+t.getAttribute('data-i')];
    if (!html) { tip.hidden = true; return; }
    tip.innerHTML = html; tip.hidden = false;
    var rr = root.getBoundingClientRect(), tw = tip.offsetWidth, th = tip.offsetHeight;
    var x = ev.clientX - rr.left + 14, y = ev.clientY - rr.top + 14;
    if (x + tw > rr.width - 8) x = ev.clientX - rr.left - tw - 14;
    if (ev.clientY + 14 + th > window.innerHeight) y = ev.clientY - rr.top - th - 10;
    tip.style.left = Math.max(4, x) + 'px'; tip.style.top = Math.max(4, y) + 'px';
  }

  // ---------- 絞り込みの選択肢 ----------
  function fillSelects() {
    var dr = {}, dv = {};
    // 選んだグループの車両・運転手だけを選択肢に出す
    data.events.forEach(function (e) { if (!inGroup(e.devId)) return; dr[e.drvId || 'UnknownDriverId'] = 1; dv[e.devId] = 1; });
    function opts(sel, keys, kind, allLabel, cur) {
      var list = keys.map(function (k) { return { k: k, n: nameOf(kind, k) }; }).sort(function (a, b) { return a.n.localeCompare(b.n, 'ja'); });
      sel.innerHTML = '<option value="">' + allLabel + '</option>' + list.map(function (x) { return '<option value="' + esc(x.k) + '">' + esc(x.n) + '</option>'; }).join('');
      sel.value = dr[cur] || dv[cur] ? cur : '';
    }
    opts($('sc-driver'), Object.keys(dr), 'driver', 'すべての運転手', view.driver);
    opts($('sc-device'), Object.keys(dv), 'device', 'すべての車両', view.device);
    view.driver = $('sc-driver').value; view.device = $('sc-device').value;
  }

  // ---------- 更新 ----------
  function refresh() {
    if (loading) return;
    loading = true; showMsg('');
    var btn = $('sc-refresh'); btn.disabled = true; btn.textContent = '読み込み中…';
    var p = period();
    (demo ? loadDemo(p) : loadLive(p)).then(function (d) {
      data = Object.assign(d, p);
      fillGroups(); fillSelects(); render();
      if (!demo && !d.events.length) showMsg('この期間のビデオイベントはありませんでした。');
    }).catch(function (e) {
      showMsg('読み込めませんでした：' + (e && e.message || e), true);
    }).then(function () { loading = false; btn.disabled = false; btn.textContent = '更新'; });
  }

  // ---------- ヒートマップダッシュボードへ（v1.4.0） ----------
  // 同じ github.io のサイトにあるヒートマップダッシュボードに、今の条件をブラウザーに書いてから移動する。
  // ヒートマップダッシュボードは開いたときに読んで消す（10分より古いものは使わない）。
  var HEATMAP_PAGE = 'addin-camera_safety_dashboard-cameraSafety', HANDOFF_KEY = 'j21:handoff:heatmap';
  function toHeatmap() {
    if (!data) return;
    var vis = visibleSeries();
    if (!vis.length) { showMsg('地図に出す項目を選んでください（上の項目のボタン、または「全て表示」）。', true); return; }
    var who = [];
    if (view.driver) who.push(nameOf('driver', view.driver));
    if (view.device) who.push(nameOf('device', view.device));
    if (!who.length && view.group) {
      var g = (data.groups || []).filter(function (x) { return x.id === view.group; })[0];
      if (g) who.push(g.name);
    }
    var req = {
      src: 'safetyChart', from: data.from, to: data.to, ts: Date.now(),
      group: view.group || '', drv: view.driver || '', dev: view.device || '',
      types: vis.map(function (s) { return s.key; }), name: who.join('・')
    };
    try { localStorage.setItem(HANDOFF_KEY, JSON.stringify(req)); } catch (e) { /* 保存できなくても移動だけはする */ }
    var moved = false;
    if (!demo && state && typeof state.gotoPage === 'function') {
      try { state.gotoPage(HEATMAP_PAGE); moved = true; } catch (e) { moved = false; }
    }
    if (!moved) showMsg(demo ? 'デモ表示のため移動しません（MyGeotabの中では、ヒートマップダッシュボードがこの条件で開きます）。'
      : '自動で移動できませんでした。左のメニューから「ヒートマップダッシュボード」を開いてください（10分以内なら、この条件で表示されます）。', !demo);
  }

  var resizeTimer = null;
  function bind() {
    $('sc-refresh').addEventListener('click', refresh);
    $('sc-tomap').addEventListener('click', toHeatmap);
    $('sc-days').addEventListener('change', function () { save('days', $('sc-days').value); refresh(); });
    $('sc-group').addEventListener('change', function () { view.group = this.value; save('group', view.group); fillSelects(); render(); });
    $('sc-driver').addEventListener('change', function () { view.driver = this.value; render(); });
    $('sc-device').addEventListener('change', function () { view.device = this.value; render(); });
    $('sc-legend').addEventListener('click', function (ev) {
      var b = ev.target.closest('button'); if (!b) return;
      var act = b.getAttribute('data-act'), k = b.getAttribute('data-key');
      if (act === 'all') view.hidden = {};
      else if (act === 'none') { view.hidden = {}; SERIES.forEach(function (s) { view.hidden[s.key] = true; }); }
      else if (view.hidden[k]) delete view.hidden[k]; else view.hidden[k] = true;
      save('hidden', view.hidden); render();
    });
    root.querySelector('.sc-seg').addEventListener('click', function (ev) {
      var b = ev.target.closest('button'); if (!b) return;
      view.by = b.getAttribute('data-by'); save('by', view.by);
      Array.prototype.forEach.call(this.children, function (x) { x.classList.toggle('on', x === b); });
      render();
    });
    root.addEventListener('mousemove', onMove);
    root.addEventListener('mouseleave', function () { $('sc-tip').hidden = true; });
    window.addEventListener('resize', function () { clearTimeout(resizeTimer); resizeTimer = setTimeout(render, 150); });
  }

  function start(isDemo, a, s) {
    demo = isDemo; api = a; state = s; root = $('safetyChart');
    var badge = $('sc-source'); badge.textContent = (demo ? 'デモ' : 'ライブ') + ' v' + VERSION; badge.className = 'sc-badge' + (demo ? ' demo' : '');
    var ready = demo ? Promise.resolve() : new Promise(function (res) {
      // v1.0.2：getSession の2つ目は「新しくログインし直すか」の指定。ここに関数を渡すとログインし直しになり、
      //   返事が来ないまま MyGeotab の読み込み中の表示が続いたため、1つ目だけ渡す。念のため3秒で先へ進む
      var done = false, fin = function () { if (!done) { done = true; res(); } };
      try { api.getSession(function (sess) { if (sess && sess.database) storageKey = 'safetyChart:' + sess.database; fin(); }); } catch (e) { fin(); }
      setTimeout(fin, 3000);
    });
    return ready.then(function () {
      var d = load('days', null); if (d) $('sc-days').value = d;
      view.hidden = load('hidden', {}) || {};
      view.group = load('group', '') || '';   // 前回選んだグループ
      view.by = load('by', 'driver') === 'device' ? 'device' : 'driver';
      Array.prototype.forEach.call(root.querySelectorAll('.sc-seg button'), function (x) { x.classList.toggle('on', x.getAttribute('data-by') === view.by); });
      if (!bound) { bind(); bound = true; }
    });
  }

  return {
    // MyGeotab は callback が呼ばれるまで画面を「読み込み中」にするため、失敗しても必ず呼ぶ
    initialize: function (a, s, callback) { start(false, a, s).then(function () { callback(); }, function () { callback(); }); },
    focus: function (a, s) { api = a; state = s; refresh(); },
    blur: function () { $('sc-tip').hidden = true; },
    _standalone: function () { start(true, null, null).then(refresh); }
  };
};

// MyGeotab外（ローカルやGitHub Pagesで直接開いた場合）はデモで起動。
// MyGeotab内では initialize が呼ばれるので、2秒待っても呼ばれなければデモとみなす。
(function () {
  var orig = geotab.addin.safetyChart;
  geotab.addin.safetyChart = function () {
    var inst = orig();
    var init = inst.initialize;
    inst.initialize = function () { window.__safetyChartInit = true; return init.apply(inst, arguments); };
    return inst;
  };
  window.addEventListener('load', function () {
    setTimeout(function () { if (!window.__safetyChartInit) orig()._standalone(); }, 2000);
  });
})();
