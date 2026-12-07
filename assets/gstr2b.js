/* GSTR-2B matcher (gstr2b.niveshsahayak.in), a two-file tool: (1) the GSTR-2B JSON or Excel from the GST portal, one month or many;
   (2) the purchase register from any software (Excel / CSV export of Tally, Busy, Marg, own sheet; Tally Day Book XML; the portal's
   Matching Offline Tool template) or, when the person keeps books in NSBiz, the purchase bills saved in the data home. Both stay in
   the browser; nothing is saved unless the person presses "Save these bills to NSBiz". The working is in g2core.js (NSG2): the file
   readers, the match (ok / diff / numdiff / only2b / onlybooks / noitc / nofile), supplier follow-up messages and the combined report.
   Also: Purchase register for the portal's Matching Offline Tool, the GSTR-2 template and IMS suggestions (from the same bills), and
   Form GSTR-2B's summary. Screen words: NS.t('g2.*'). */
(function () {
  'use strict';
  var $ = NS.$, $$ = NS.$$, esc = NS.esc, num = NS.num, r2 = NS.r2, t = NS.t, money = NS.money, B = window.NSBooks, C = window.NSG2;
  var root = $('#g2');
  if (!root || !C) return;
  var SHEETJS = ['/assets/vendor/xlsx-0.20.3.full.min.js', ''];   /* reads the portal's 2B Excel and the registers (.xlsx, .xls) */
  var XLSX_JS = ['https://cdnjs.cloudflare.com/ajax/libs/exceljs/4.4.0/exceljs.min.js', 'sha384-Pqp51FUN2/qzfxZxBCtF0stpc9ONI6MYZpVqmo8m20SoaQCzf+arZvACkLkirlPz'];
  var MONF = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  function key(s) { return String(s || '').trim().toLowerCase().replace(/\s+/g, ' '); }
  var nkey = C.nkey;
  function g15(g) { return String(g || '').trim().toUpperCase(); }
  function show(isoD) { return isoD ? NS.fmtDate(isoD) : ''; }
  var SHOW = 200;   /* rows drawn per list at first; "Show all" draws the rest */

  var DOCS = [], BIZ = [], PARTIES = [], TWOB = null, R = null;
  var ST = { files: [], reg: null, regName: '', regBook: null, src: 'file', more: {}, sample: false, force: {} };   /* files: [{ name, data }] of 2B */
  var PAIRS = {};   /* lines joined by hand ("Use this match"): data home meta 'g2pairs' { 2B line key: bill key } (NSG2.pairKey) */
  var UNDO = null;   /* the last suggestion tapped: { text, fn } for the Undo line */
  function loadPairs() { return NSStore.meta('g2pairs').then(function (m) { PAIRS = m && typeof m === 'object' ? m : {}; }, function () { PAIRS = {}; }); }
  function savePairs() { return ST.sample ? Promise.resolve() : NSStore.meta('g2pairs', PAIRS).catch(function () {}); }
  var LAY = null;   /* remembered register layouts: data home meta 'g2layouts' { sig: { row, map, at } } */
  function layouts() {   /* never wait long for the data home: without it the headings alone are used */
    if (LAY) return Promise.resolve(LAY);
    var got = NSStore.meta('g2layouts').then(function (m) { LAY = m && typeof m === 'object' ? m : {}; return LAY; }, function () { LAY = {}; return LAY; });
    return Promise.race([got, new Promise(function (ok) { setTimeout(function () { ok(LAY || {}); }, 1500); })]);
  }

  /* ---------- the purchase bills: from the register file, or the ones saved in NSBiz ---------- */
  function nsbizBills() {
    var bz = $('#g2-biz').value;
    return DOCS.filter(function (d) { return (d.type === 'pbill' || d.type === 'note' && d.side === 'purchase') && key(d.seller && d.seller.name) === bz && !d.cancelled; }).map(function (d) {
      var pn = d.type === 'note', back = pn ? d.kind === 'debit' : d.kind === 'return', tt = B.itemTotals(d), s = back ? -1 : 1;
      return { id: d.id, gstin: g15(d.buyer && d.buyer.gstin), name: d.buyer && d.buyer.name || '', kind: back ? 'cn' : pn ? 'dn' : 'inv', no: d.no || '', date: d.date || '', value: s * tt.total,
        txv: s * tt.taxable, igst: s * tt.igst, cgst: s * tt.cgst, sgst: s * tt.sgst, cess: 0, noGst: pn ? d.withGst === false : !!d.noGst };
    }).filter(function (b) { return !b.noGst; });
  }
  function nsbizCount() { return DOCS.filter(function (d) { return d.type === 'pbill' && !d.cancelled; }).length; }
  function books() { return ST.src === 'nsbiz' ? nsbizBills() : ST.reg ? ST.reg.bills : []; }
  function opts() { return { tol: num($('#g2-tol').value), numdiff: $('#g2-nd').checked, cess: !$('#g2-nocess').checked, from: $('#g2-from').value, to: $('#g2-to').value, pairs: PAIRS }; }
  function inRange(d) { var f = $('#g2-from').value, to = $('#g2-to').value; return (!f || d >= f) && (!to || d <= to); }
  function tax(x) { return R && R.tax ? R.tax(x) : r2(Math.abs(x.igst) + Math.abs(x.cgst) + Math.abs(x.sgst) + Math.abs(x.cess || 0)); }

  /* ---------- screen ---------- */
  function m(n) { return money(n, false); }
  function list(id, items, head, cells, act) {
    var all = ST.more[id], rows = all ? items : items.slice(0, SHOW);
    return '<section class="g1-sec" data-sec="' + id + '"><div class="g1-sh"><h3>' + esc(t('g2.s.' + id)) + ' <small class="soft">(' + items.length + ')</small></h3>' +
      (items.length ? '<span class="g2-dl"><button type="button" class="btn sm" data-xl="' + id + '">Excel</button><button type="button" class="btn sm" data-csv="' + id + '">CSV</button></span>' : '') + '</div><p class="soft g2-help">' + esc(t('g2.h.' + id)) + '</p>' +
      (items.length ? '<div class="g1-tw"><table class="g1-t"><thead><tr>' + head.map(function (h) { return '<th>' + esc(h) + '</th>'; }).join('') + (act ? '<th class="gt-noprint"></th>' : '') + '</tr></thead><tbody>' +
        rows.map(function (x, i) { return '<tr>' + cells(x).map(function (c) { return '<td' + (typeof c === 'number' ? ' class="n"' : '') + '><bdi>' + esc(typeof c === 'number' ? m(c) : c) + '</bdi></td>'; }).join('') + (act ? '<td class="gt-noprint">' + act(x, i) + '</td>' : '') + '</tr>'; }).join('') + '</tbody></table></div>' +
        (rows.length < items.length ? '<p><button type="button" class="btn sm" data-more="' + id + '">' + esc(t('g2.more', { n: items.length - rows.length })) + '</button></p>' : '') : '') + '</section>';
  }
  var REP = null;
  /* "probably this bill": the person's tap joins a 2B line with a bill (kept in the data home) or writes the 2B number into the
     NSBiz purchase bill; both can be undone from the line above the lists. Nothing changes without a tap. */
  function canFix(p) { return ST.src === 'nsbiz' && p.b && p.b.id && nkey(p.b.no) !== nkey(p.x.no) && DOCS.some(function (d) { return d.id === p.b.id; }); }
  function unpairAct(arr, id) { return arr.some(function (p) { return p.byYou; }) ? function (p, i) { return p.byYou ? '<button type="button" class="btn sm" data-unpair="' + id + ':' + i + '">' + esc(t('g2.sg.unpair')) + '</button>' : ''; } : null; }
  function undoLine() { return UNDO ? '<p class="callout g2-undo gt-noprint" role="status">' + esc(UNDO.text) + ' <button type="button" class="btn sm" data-do="sgundo">' + esc(t('g2.sg.undo')) + '</button></p>' : ''; }
  function usePair(p) {
    var xk = C.pairKey(p.x), had = PAIRS[xk];
    PAIRS[xk] = C.pairKey(p.b); savePairs();
    UNDO = { text: t('g2.sg.used', { a: p.x.no, b: p.b.no }), fn: function () { if (had == null) delete PAIRS[xk]; else PAIRS[xk] = had; savePairs(); } };
    draw();
  }
  function unpair(p) {
    var xk = C.pairKey(p.x), had = PAIRS[xk]; if (had == null) return;
    delete PAIRS[xk]; savePairs();
    UNDO = { text: t('g2.sg.unpaired', { a: p.x.no }), fn: function () { PAIRS[xk] = had; savePairs(); } };
    draw();
  }
  function fixNo(p, btn) {
    var d = DOCS.filter(function (z) { return z.id === p.b.id; })[0]; if (!d) return;
    var old = d.no, rec = JSON.parse(JSON.stringify(d)); rec.no = p.x.no;
    btn.disabled = true;
    NSStore.put('doc', rec).then(function (sv) {
      DOCS[DOCS.indexOf(d)] = sv || rec;
      UNDO = { text: t('g2.sg.fixed', { a: old, b: p.x.no }), fn: function () {
        var cur = DOCS.filter(function (z) { return z.id === p.b.id; })[0]; if (!cur) return;
        var back = JSON.parse(JSON.stringify(cur)); back.no = old;
        return NSStore.put('doc', back).then(function (s2) { DOCS[DOCS.indexOf(cur)] = s2 || back; });
      } };
      draw();
    }, function (err) { btn.disabled = false; NS.toast(err.message, 'bad'); });
  }
  function undoLast() {
    var u = UNDO; if (!u) return; UNDO = null;
    Promise.resolve(u.fn()).then(function () { NS.toast(t('g2.sg.undone')); draw(); }, function (e) { NS.toast((e && e.message) || String(e), 'bad'); draw(); });
  }
  function why(p) { return (p.why || []).map(function (w) { return t('g2.why.' + w); }).join(', '); }
  function draw() {
    stepState();
    if (!TWOB) { $('#g2-out').innerHTML = ''; $('#g2-files').hidden = true; var o0 = $('#g2-off'); if (o0) o0.innerHTML = ''; return; }
    var mine = books();
    if (!mine.length && ST.src === 'file') { $('#g2-out').innerHTML = '<p class="callout">' + esc(t('g2.needreg')) + '</p>'; $('#g2-files').hidden = true; var o1 = $('#g2-off'); if (o1) o1.innerHTML = ''; return; }
    R = C.match(TWOB.rows, mine, opts());
    var r = R, H = [t('g2.c.sup'), t('g2.c.no'), t('g2.c.date'), t('g2.c.txv'), t('g2.c.tax')];
    var one = function (x) { return [x.name ? x.name + ' · ' + x.gstin : x.gstin, x.no, show(x.date), r2(x.txv), tax(x)]; };
    var pair = function (p) { return [(p.x.name || p.b.name) + ' · ' + p.x.gstin, p.b.no + (nkey(p.b.no) !== nkey(p.x.no) ? ' / 2B: ' + p.x.no : ''), show(p.b.date) + (p.x.date && p.x.date !== p.b.date ? ' / 2B: ' + show(p.x.date) : ''), r2(p.b.txv), r2(p.x.txv), tax(p.b), tax(p.x)]; };
    var PH = [t('g2.c.sup'), t('g2.c.no'), t('g2.c.date'), t('g2.c.txvb'), t('g2.c.txv2'), t('g2.c.taxb'), t('g2.c.tax2')];
    REP = C.report(r, { gstin: TWOB.gstin, period: perText(), src: srcText(), date: NS.today() }, t);
    var gst = TWOB.gstins.length > 1 ? '<p class="callout">' + esc(t('g2.w.many', { g: TWOB.gstins.join(', ') })) + '</p>' : '';
    var me = SELLER();
    var h = '<div class="g1-print-hd"><b>' + esc(t('g2.for', { g: TWOB.gstin || '', p: perText() })) + '</b><br>' + esc(srcText()) + '</div>' + (ST.sample ? '<p class="callout g2-sam">' + esc(t('g2.sam.on')) + '</p>' : '') +
      '<div class="g1-tiles"><div><span>' + esc(t('g2.k.2b')) + '</span><b>' + m(r.t2b) + '</b></div><div><span>' + esc(t(ST.src === 'nsbiz' ? 'g2.k.books' : 'g2.k.reg')) + '</span><b>' + m(r.tbooks) + '</b></div>' +
      '<div class="hi"><span>' + esc(t('g2.k.ok')) + '</span><b>' + m(r.tok) + '</b></div><div><span>' + esc(t('g2.k.n')) + '</span><b>' + r.ok.length + ' / ' + (r.ok.length + r.diff.length + r.numdiff.length + r.only2b.length) + '</b></div></div>' + gst +
      (ST.src === 'nsbiz' && TWOB.gstin && me && me.gstin && g15(me.gstin) !== g15(TWOB.gstin) ? '<p class="callout">' + esc(t('g2.w.gstin', { a: TWOB.gstin, b: me.gstin })) + '</p>' : '') +
      '<div class="g2-acts gt-noprint"><button type="button" class="btn primary" data-do="report" data-ic="xls">' + esc(t('g2.rep')) + '</button><button type="button" class="btn" data-do="print">' + esc(t('g1.print')) + '</button><button type="button" class="btn" data-do="share">' + esc(t('g1.share')) + '</button>' +
      (ST.src === 'file' && !ST.sample && ST.reg && ST.reg.bills.length ? '<button type="button" class="btn" data-do="savens">' + esc(t('g2.savens')) + '</button>' : '') + '</div>' +
      undoLine() +
      list('diff', r.diff, PH.concat([t('g2.c.why')]), function (p) { return pair(p).concat([why(p) + (p.byYou ? ' · ' + t('g2.sg.mine') : '')]); }, unpairAct(r.diff, 'diff')) +
      list('sugg', r.sugg, PH.concat([t('g2.c.why')]), function (p) { return pair(p).concat([why(p)]); }, function (p, i) {
        return '<button type="button" class="btn sm primary" data-sguse="' + i + '">' + esc(t('g2.sg.use')) + '</button>' + (canFix(p) ? ' <button type="button" class="btn sm" data-sgfix="sugg:' + i + '">' + esc(t('g2.sg.fix')) + '</button>' : ''); }) +
      list('only2b', r.only2b, H, one, ST.src === 'nsbiz' ? function (x, i) { return x.kind === 'dn' ? '' : '<button type="button" class="btn sm" data-add2b="' + i + '">' + esc(t('uf.add2b')) + '</button>'; } : null) +
      list('onlybooks', r.onlybooks, H, one) + list('nofile', r.nofile, [t('g2.c.sup'), 'GSTIN', t('g2.c.bills'), t('g2.c.tax')], function (s) { return [s.name, s.gstin, String(s.n), s.tax]; }) +
      follow(r) +
      list('numdiff', r.numdiff, PH, pair, ST.src === 'nsbiz' ? function (p, i) { return canFix(p) ? '<button type="button" class="btn sm" data-sgfix="numdiff:' + i + '">' + esc(t('g2.sg.fix')) + '</button>' : ''; } : null) + list('noitc', r.noitc, H.concat([t('g2.c.rsn')]), function (x) { return one(x).concat([x.rsn || '—']); }) + list('ok', r.ok, PH, function (p) { var c = pair(p); if (p.byYou) c[0] += ' · ' + t('g2.sg.mine'); return c; }, unpairAct(r.ok, 'ok'));
    $('#g2-out').innerHTML = h;
    var off = $('#g2-off'); if (off) off.innerHTML = official(r);
    $('#g2-files').hidden = false;
    if (ST.src === 'nsbiz') keep(r);
    var k0 = $('#g2-kept'); if (k0 && ST.src !== 'nsbiz') k0.remove();
  }
  function perText() {
    var ps = TWOB ? TWOB.periods : [], f = function (p) { return /^\d{6}$/.test(p) ? MONF[+p.slice(0, 2) - 1].slice(0, 3) + ' ' + p.slice(2) : p; };
    return !ps.length ? '—' : ps.length === 1 ? f(ps[0]) : f(ps[0]) + ' – ' + f(ps[ps.length - 1]) + ' (' + t('g2.nmon', { n: ps.length }) + ')';
  }
  function srcText() { return ST.src === 'nsbiz' ? t('g2.src.ns') : ST.regName ? t('g2.src.file', { f: ST.regName }) : ''; }

  /* ---------- supplier follow-up: WhatsApp and email, written out for each supplier; the person sends them ---------- */
  var FU = [];
  function contactOf(g) {
    var p = PARTIES.filter(function (x) { return g15(x.gstin) === g; })[0] || {};
    var mob = String(p.phone || p.mobile || '').replace(/\D/g, ''); try { var keep0 = JSON.parse(localStorage.getItem('ns-g2-fu') || '{}')[g] || {}; mob = mob || keep0.p || ''; return { phone: mob, email: p.email || keep0.e || '' }; } catch (e) { return { phone: mob, email: p.email || '' }; }
  }
  function remember(g, ph, em) { try { var o = JSON.parse(localStorage.getItem('ns-g2-fu') || '{}'); o[g] = { p: ph, e: em }; localStorage.setItem('ns-g2-fu', JSON.stringify(o)); } catch (e) {} }
  function msgOf(s) { var me = SELLER() || {}; return C.message(s, { gstin: TWOB.gstin || me.gstin || '', name: ST.sample ? '' : me.name || '' }, t, function (n) { return money(n); }, show); }
  function follow(r) {
    FU = C.followUp(r);
    if (!FU.length) return '';
    return '<section class="g1-sec g2-fu gt-noprint" data-sec="fu"><div class="g1-sh"><h3>' + esc(t('g2.fu.t')) + ' <small class="soft">(' + FU.length + ')</small></h3></div><p class="soft g2-help">' + esc(t('g2.fu.h')) + '</p>' +
      FU.slice(0, ST.more.fu ? FU.length : 30).map(function (s, i) {
        var c = contactOf(s.gstin);
        return '<details class="g2-card"><summary><b>' + esc(s.name || s.gstin) + '</b> <span class="soft">' + esc(s.gstin) + ' · ' + esc(t('g2.fu.n', { a: s.miss.length, b: s.diff.length })) + '</span></summary>' +
          '<div class="g2-fu-f"><label>' + esc(t('g2.fu.ph')) + '<input inputmode="tel" autocomplete="off" data-fuph="' + i + '" value="' + esc(c.phone) + '" placeholder="98xxxxxxxx"></label><label>' + esc(t('g2.fu.em')) + '<input type="email" autocomplete="off" data-fuem="' + i + '" value="' + esc(c.email) + '"></label></div>' +
          '<textarea class="g2-msg" rows="7" data-fumsg="' + i + '" aria-label="' + esc(t('g2.fu.msg')) + '">' + esc(msgOf(s)) + '</textarea>' +
          '<div class="g2-acts"><button type="button" class="btn sm" data-fu="wa" data-i="' + i + '" data-ic="wa">WhatsApp</button><button type="button" class="btn sm" data-fu="mail" data-i="' + i + '">' + esc(t('g2.fu.mail')) + '</button><button type="button" class="btn sm" data-fu="copy" data-i="' + i + '">' + esc(t('g2.fu.copy')) + '</button></div></details>';
      }).join('') + (FU.length > 30 && !ST.more.fu ? '<p><button type="button" class="btn sm" data-more="fu">' + esc(t('g2.more', { n: FU.length - 30 })) + '</button></p>' : '') + '<p class="soft">' + esc(t('g2.fu.never')) + '</p></section>';
  }
  function fuAct(how, i) {
    var s = FU[i]; if (!s) return;
    var txt = ($('[data-fumsg="' + i + '"]') || {}).value || msgOf(s), ph = (($('[data-fuph="' + i + '"]') || {}).value || '').replace(/\D/g, ''), em = (($('[data-fuem="' + i + '"]') || {}).value || '').trim();
    if (ph.length === 10) ph = '91' + ph;
    remember(s.gstin, ph, em);
    if (how === 'copy') { (navigator.clipboard ? navigator.clipboard.writeText(txt) : Promise.reject()).then(function () { NS.toast(t('g2.fu.copied')); }, function () { NS.toast(t('g2.fu.nocopy'), 'bad'); }); return; }
    var url = how === 'wa' ? 'https://wa.me/' + (ph.length >= 11 ? ph : '') + '?text=' + encodeURIComponent(txt) : 'mailto:' + encodeURIComponent(em) + '?subject=' + encodeURIComponent(t('g2.fu.subj', { g: TWOB.gstin || '' })) + '&body=' + encodeURIComponent(txt);
    if (how === 'wa') window.open(url, '_blank', 'noopener'); else location.href = url;
  }

  /* ---------- kept for GSTR-3B (NSBiz bills only) ----------
     S-6 (ERP round 1, r1-gst): data home meta 'gstr2b' '<business key>|<YYYY-MM of the 2B period>' = { at, ok, noitc, impg }. With
     several months open, each month is kept on its own. */
  var KEPT = '';
  function keep(r) {
    var bz = $('#g2-biz').value; if (!bz || !TWOB) return;
    var per = {};
    r.ok.concat(r.diff, r.numdiff).forEach(function (q) { var p = q.x.period; if (!/^\d{6}$/.test(p || '') || !q.b || !q.b.id) return; var o = per[p] || (per[p] = { ok: [], noitc: [], impg: { igst: 0, cess: 0 } }); (q.x.itc ? o.ok : o.noitc).push(q.b.id); });
    TWOB.periods.forEach(function (p) { if (/^\d{6}$/.test(p)) per[p] = per[p] || { ok: [], noitc: [], impg: { igst: 0, cess: 0 } }; });
    var ks = Object.keys(per); if (!ks.length) return;
    var sig = bz + JSON.stringify(per); if (sig === KEPT) return; KEPT = sig;
    NSStore.meta('gstr2b').then(function (M) {
      M = M || {}; ks.forEach(function (p) { var o = per[p]; o.ok.sort(); o.noitc.sort(); M[bz + '|' + p.slice(2) + '-' + p.slice(0, 2)] = Object.assign({ at: Date.now() }, o); });
      return NSStore.meta('gstr2b', M);
    }).then(function () {
      var n = ks.reduce(function (a, p) { return a + per[p].ok.length; }, 0), st = $('#g2-kept');
      if (!st) { st = document.createElement('p'); st.id = 'g2-kept'; st.className = 'soft'; $('#g2-out').insertAdjacentElement('beforebegin', st); }
      st.textContent = t('g2.kept', { n: n, p: perText() });
    }).catch(function () {});
  }
  /* a bill found only in GSTR-2B (NSBiz bills): save it as a purchase bill (unpaid), one line at the bill's tax rate */
  var RATES = [0, 0.1, 0.25, 1.5, 3, 5, 12, 18, 28, 40];
  function billDoc(x, s) {
    var txv = Math.abs(x.txv), g = txv ? (Math.abs(x.igst) + Math.abs(x.cgst) + Math.abs(x.sgst)) / txv * 100 : 0;
    var near = RATES.reduce(function (a, r) { return Math.abs(r - g) < Math.abs(a - g) ? r : a; }, 18);
    var sel = JSON.parse(JSON.stringify(s)); delete sel.id; delete sel.created; delete sel.updated;
    var d = { type: 'pbill', kind: x.kind === 'cn' ? 'return' : 'bill', app: 1, seller: sel, buyer: { name: x.name || x.gstin, gstin: x.gstin, state: x.gstin.slice(0, 2) }, no: x.no, date: x.date || NS.today(), round: false, noGst: false,
      items: [{ desc: 'Purchase as per ' + (x.src ? 'purchase register' : 'GSTR-2B'), hsn: '', qty: 1, unit: 'Nos', rate: txv, gst: Math.abs(near - g) <= 0.1 ? near : r2(g) }] };
    if (d.kind === 'return') d.orig = { no: '' }; else d.due = '';
    var tt = B.itemTotals(d); d.tax = { taxable: tt.taxable, cgst: tt.cgst, sgst: tt.sgst, igst: tt.igst }; d.total = r2(tt.taxable + tt.cgst + tt.sgst + tt.igst);
    return d;
  }
  function addBill(x, btn) {
    var s = SELLER(); if (!x || !s || !s.name) { NS.toast(t('g3.nobiz'), 'bad'); return; }
    if (!NS.okSync(t('uf.add2bq', { no: x.no, p: x.name || x.gstin }))) return;
    var d = billDoc(x, s); d.from2b = 1;
    btn.disabled = true;
    NSStore.put('doc', d).then(function (rec) { DOCS.push(rec); NS.toast(t('uf.add2bok', { no: x.no })); draw(); }, function (err) { btn.disabled = false; NS.toast(err.message, 'bad'); });
  }
  /* the register file's bills into NSBiz as purchase bills, only on the person's press; bills already there (same supplier GSTIN and
     number) are left out. Each bill is one line at its tax rate, as "Add to my purchases" does. */
  function saveToNsbiz() {
    if (!ST.reg || ST.sample) { NS.toast(t('g2.sam.nosave'), 'bad'); return; }
    var s = SELLER() || BIZ.filter(function (b) { return g15(b.gstin) === g15(TWOB && TWOB.gstin); })[0];
    if (!s || !s.name) { NS.toast(t('g2.savens.nobiz'), 'bad'); return; }
    var have = {}; DOCS.forEach(function (d) { if (d.type === 'pbill' && d.buyer) have[g15(d.buyer.gstin) + '|' + nkey(d.no)] = 1; });
    var todo = ST.reg.bills.filter(function (b) { return !have[b.gstin + '|' + nkey(b.no)]; });
    if (!todo.length) { NS.toast(t('g2.savens.none')); return; }
    if (!NS.okSync(t('g2.savens.q', { n: todo.length, b: s.name, k: ST.reg.bills.length - todo.length }))) return;
    var n = 0;
    NS.eachSeq(todo, function (b) { var d = billDoc(b, s); d.fromReg = 1; return NSStore.put('doc', d).then(function (rec) { DOCS.push(rec); n++; }); }, { label: t('g2.savens') })
      .then(function () { NS.toast(t('g2.savens.ok', { n: n, b: s.name })); fillBiz(); }, function (e) { NS.toast((e && e.message) || String(e), 'bad'); });
  }

  /* the statement as Form GSTR-2B lays out its summary (rule 60(7) of the CGST Rules): ITC available (Part A), ITC reversal (Part B),
     ITC not available, each with the GSTR-3B table it goes to; then the match with your purchase bills */
  function official(r) {
    var G = NS.gstForm; if (!G || !TWOB) return '';
    var s = SELLER() || {}, L = TWOB.rows, R = function (a) { return { cells: a }; };
    var sum = function (f) { var o = { igst: 0, cgst: 0, sgst: 0, cess: 0 }; L.filter(f).forEach(function (x) { o.igst = r2(o.igst + num(x.igst)); o.cgst = r2(o.cgst + num(x.cgst)); o.sgst = r2(o.sgst + num(x.sgst)); o.cess = r2(o.cess + num(x.cess)); }); return [o.igst, o.cgst, o.sgst, o.cess]; };
    var imp = function (x) { return x.sec === 'impg' || x.sec === 'impgsez'; }, base = function (x) { return x.itc && !imp(x) && x.sec !== 'isd'; };
    var per = String(TWOB.period || ''), pl = /^\d{6}$/.test(per) ? ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'][+per.slice(0, 2) - 1] + ' ' + per.slice(2) : per;
    var y = /^\d{6}$/.test(per) ? +per.slice(2) : 0, mo = /^\d{6}$/.test(per) ? +per.slice(0, 2) : 4, fy = y ? (mo >= 4 ? y + '-' + String(y + 1).slice(2) : (y - 1) + '-' + String(y).slice(2)) : '';
    var h = G.head('FORM GSTR-2B', '[See rule 60(7)]', 'Auto-drafted ITC Statement', [['Year', fy], ['Month', pl]], [
      ['1.', 'GSTIN', TWOB.gstin || s.gstin || ''], ['2(a).', 'Legal name of the registered person', (s.gst && s.gst.legal) || s.legal || s.name || ''], ['2(b).', 'Trade name, if any', s.name || ''], ['2(c).', 'Date of generation', '']]);
    var C = ['Heading', 'GSTR-3B table', 'Integrated Tax', 'Central Tax', 'State/UT Tax', 'Cess'];
    h += G.table('Part A', 'ITC Available: summary', C, [
      { sub: 'I. All other ITC: Supplies from registered persons' },
      R(['B2B: Invoices', '4(A)(5)'].concat(sum(function (x) { return base(x) && !x.rev && x.kind === 'inv' && x.sec !== 'amend'; }))),
      R(['B2B: Debit notes', '4(A)(5)'].concat(sum(function (x) { return base(x) && !x.rev && x.kind === 'dn' && x.sec !== 'amend'; }))),
      R(['B2B: Invoices and debit notes (Amendment)', '4(A)(5)'].concat(sum(function (x) { return base(x) && !x.rev && x.kind !== 'cn' && x.sec === 'amend'; }))),
      { sub: 'II. Inward Supplies from ISD' }, R(['ISD: Invoices', '4(A)(4)'].concat(sum(function (x) { return x.itc && x.sec === 'isd'; }))),
      { sub: 'III. Inward Supplies liable for reverse charge' }, R(['B2B: Invoices and debit notes', '3.1(d), 4(A)(3)'].concat(sum(function (x) { return base(x) && x.rev && x.kind !== 'cn'; }))),
      { sub: 'IV. Import of Goods' }, R(['IMPG: Import of goods from overseas and from SEZ', '4(A)(1)'].concat(sum(function (x) { return x.itc && imp(x); })))]);
    h += G.table('Part B', 'ITC Reversal: summary', C, [{ sub: 'I. Others' },
      R(['B2B: Credit notes', '4(B)(2)'].concat(sum(function (x) { return base(x) && !x.rev && x.kind === 'cn'; }))),
      R(['B2B: Credit notes (Reverse charge)', '4(B)(2)'].concat(sum(function (x) { return base(x) && x.rev && x.kind === 'cn'; })))]);
    h += G.table('', 'ITC Not Available: summary', C, [R(['Documents on which ITC is not available', '4(D)(2)'].concat(sum(function (x) { return !x.itc; })))]);
    h += G.table('', 'Match with your purchase bills (books)', ['Result', 'Bills', 'Tax'], [
      R(['Matched', String(r.ok.length), r.tok]), R(['Amount differs', String(r.diff.length), '']), R(['Bill number differs', String(r.numdiff.length), '']),
      R(['In GSTR-2B, not in your books', String(r.only2b.length), '']), R(['In your books, not in GSTR-2B', String(r.onlybooks.length), '']), { cells: ['Tax as per GSTR-2B / as per books', '', m(r.t2b) + ' / ' + m(r.tbooks)], tot: 1 }]);
    h += G.note('Summary worked out by NSBiz from the GSTR-2B file you opened (the portal generates the statement itself on the 14th). The details of each bill are under the working.');
    return G.wrap(h);
  }
  (function offBox() {
    var out = $('#g2-out'); if (!out || $('#g2-off')) return;
    var d = document.createElement('section'); d.id = 'g2-off'; d.className = 'off-box'; d.setAttribute('aria-label', 'Form GSTR-2B');
    if (NS.gstForm && NS.gstForm.inApp) { out.parentNode.insertBefore(d, out); NS.gstForm.fold(out, 'See every bill as the working'); } else out.parentNode.insertBefore(d, out.nextSibling);
  })();
  function SELLER() { var bz = $('#g2-biz').value; return BIZ.filter(function (b) { return key(b.name) === bz; })[0] || (DOCS.filter(function (d) { return key(d.seller && d.seller.name) === bz; })[0] || {}).seller; }
  function save(blob, name) { if (NS.saveFile) { NS.saveFile(blob, name); return; } var a = document.createElement('a'), u = URL.createObjectURL(blob); a.href = u; a.download = name; document.body.appendChild(a); a.click(); a.remove(); setTimeout(function () { URL.revokeObjectURL(u); }, 4000); }
  function fname(w, ext) { return 'GSTR-2B ' + (TWOB && TWOB.gstin ? TWOB.gstin + ' ' : '') + perText().replace(/[^\w\- ]+/g, ' ').replace(/\s+/g, ' ').trim() + ' ' + w + '.' + ext; }
  function csv(id) { save(new Blob(['﻿' + C.csv(REP.lists[id])], { type: 'text/csv;charset=utf-8' }), fname(t('g2.s.' + id), 'csv')); }
  function xlOf(sheets, name) { NS.loadLazy(['xlsx.js']).then(function () { save(NS.xlsx.write(sheets), name); }, function () { NS.toast(t('g1.xfail'), 'bad'); }); }
  function xl(id) { xlOf([[t('g2.s.' + id).slice(0, 31).replace(/[\\\/?*\[\]:]/g, ' '), REP.lists[id]]], fname(t('g2.s.' + id), 'xlsx')); }
  /* purchase register for the portal's Matching Offline Tool (PurchaseRegister_Template_v2.4: GSTIN C1, year E1, period E2, headers row 5) */
  function register() {
    var mine = books().filter(function (b) { return inRange(b.date); }), s = SELLER() || {}, f = $('#g2-from').value || NS.today(), g = ST.src === 'nsbiz' ? g15(s.gstin) : g15(TWOB && TWOB.gstin || s.gstin);
    if (!mine.length) { NS.toast(t('g2.noregbills'), 'bad'); return; }
    var y = +f.slice(0, 4), mo = +f.slice(5, 7), fy = mo >= 4 ? y + '-' + String(y + 1).slice(2) : (y - 1) + '-' + String(y).slice(2);
    NS.toast(t('g1.making'));
    NS.loadJs(XLSX_JS[0], XLSX_JS[1]).then(function () {
      var wb = new window.ExcelJS.Workbook(), ws = wb.addWorksheet('Purchase Register');
      wb.creator = 'Nivesh Sahayak';
      ws.getCell('B1').value = 'GSTIN of recipient* : '; ws.getCell('C1').value = g; ws.getCell('D1').value = 'Financial year* :'; ws.getCell('E1').value = fy;
      ws.getCell('B2').value = 'Trade/Legal name:'; ws.getCell('C2').value = s.name || ''; ws.getCell('D2').value = 'Tax period* : '; ws.getCell('E2').value = MONF[mo - 1];
      ws.getRow(5).values = ['GSTIN of Supplier/ECO *', 'Trade/Legal name', 'Type of inward supplies *', 'Document type *', 'Document number *', 'Document date *', 'Taxable value (₹) *', 'Integrated tax (₹) ', 'Central tax (₹) ', 'State/ UT tax (₹) ', 'Cess (₹) '];
      ws.getRow(5).font = { bold: true };
      mine.forEach(function (b, i) {
        var p = String(b.date || '').split('-');
        ws.getRow(6 + i).values = [b.gstin, b.name, 'B2B', b.kind === 'cn' ? 'Credit Note' : b.kind === 'dn' ? 'Debit Note' : 'Invoice', b.no, p.length === 3 ? p[2] + '/' + p[1] + '/' + p[0] : '', Math.abs(b.txv), Math.abs(b.igst), Math.abs(b.cgst), Math.abs(b.sgst), Math.abs(b.cess || 0)];
      });
      [18, 30, 14, 14, 18, 14, 16, 14, 14, 14, 10].forEach(function (w, i) { ws.getColumn(i + 1).width = w; });
      return wb.xlsx.writeBuffer();
    }).then(function (buf) { save(new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' }), 'Purchase register ' + g + ' ' + MONF[mo - 1] + ' ' + y + '.xlsx'); })
      .catch(function () { NS.toast(t('g1.xfail'), 'bad'); });
  }
  /* the department's "GSTR2 Excel Workbook Template" (inside the Returns Offline Tool): the purchase side laid out the way the
     Offline Tool imports it. One row per GST rate of each bill; registered suppliers in b2b, unregistered in b2bur, notes in
     cdnr, HSN summary in hsnsum. ITC eligibility from the bill or line (blocked / ineligible -> Ineligible, SAC 99 -> Input services). */
  /* units as the GST unit codes (same table as the GSTR-1 screen) */
  var UQC = { nos: 'NOS-NUMBERS', pcs: 'PCS-PIECES', kg: 'KGS-KILOGRAMS', gm: 'GMS-GRAMMES', ltr: 'LTR-LITRES', ml: 'MLT-MILILITRE', mtr: 'MTR-METERS', 'sq ft': 'SQF-SQUARE FEET',
    box: 'BOX-BOX', pack: 'PAC-PACKS', set: 'SET-SETS', pair: 'PRS-PAIRS', dozen: 'DOZ-DOZENS', bag: 'BAG-BAGS', ton: 'TON-TONNES', bottle: 'BTL-BOTTLES', roll: 'ROL-ROLLS', 'sq m': 'SQM-SQUARE METERS', quintal: 'QTL-QUINTAL', unit: 'UNT-UNITS' };
  var NREASON = { ret: '01-Sales Return', disc: '02-Post Sale Discount', price: '04-Correction in Invoice', tax: '04-Correction in Invoice', short: '07-Others', other: '07-Others' };
  function g2Rows(docs, me) {
    var r2 = function (n) { return Math.round((+n || 0) * 100) / 100; }, ms = String(me && (me.state || String(me.gstin || '').slice(0, 2)) || '');
    var out = { b2b: [], b2bur: [], cdnr: [], hsn: {} }, LINES = function (d) { return (d.items || []).concat(B.chargeLines ? B.chargeLines(d) : []); };
    var elig = function (d, it) { var v = it && it.itc || typeof d.itc === 'string' && d.itc || 'ok'; return /^(blocked|ineligible)$/.test(v) || d.itc === false ? 'Ineligible' : /^99/.test(String(it && it.hsn || '')) ? 'Input services' : 'Inputs'; };
    docs.forEach(function (d) {
      var sup = d.buyer || {}, gst = g15(sup.gstin), ss = String(sup.state || gst.slice(0, 2) || ms), inter = !!ss && !!ms && ss !== ms;
      var tt = B.itemTotals(d), val = r2(tt.total), rates = {};
      LINES(d).forEach(function (it) {
        var q = num(it.qty), rt = num(it.rate); if (!it.desc && !rt) return;
        var gross = q * rt, txv = r2(gross - gross * num(it.disc) / 100), g = d.noGst ? 0 : num(it.gst), e = elig(d, it), k = g + '|' + e, b = rates[k] || (rates[k] = { g: g, e: e, txv: 0, tax: 0 });
        b.txv = r2(b.txv + txv); b.tax = r2(b.tax + txv * g / 100);
        if (it.hsn) { var h = String(it.hsn).trim(), uq = /^99/.test(h) ? 'NA' : UQC[key(it.unit)] || 'OTH-OTHERS', hk = h + '|' + uq, x = out.hsn[hk] || (out.hsn[hk] = { hsn: h, desc: it.desc || '', uqc: uq, qty: 0, val: 0, txv: 0, igst: 0, cgst: 0, sgst: 0 });
          var hx = r2(txv * g / 100); x.qty = r2(x.qty + q); x.txv = r2(x.txv + txv); x.val = r2(x.val + txv + hx); if (inter) x.igst = r2(x.igst + hx); else { x.cgst = r2(x.cgst + hx / 2); x.sgst = r2(x.sgst + hx / 2); } }
      });
      var pos = ms, note = d.type === 'note', rc = d.rc || d.rcm ? 'Y' : 'N';
      Object.keys(rates).forEach(function (k) {
        var b = rates[k], ig = inter ? b.tax : 0, cg = inter ? 0 : r2(b.tax / 2), sg = inter ? 0 : r2(b.tax - r2(b.tax / 2)), av = b.e === 'Ineligible' ? [0, 0, 0, 0] : [ig, cg, sg, 0];
        var tax = [b.g, b.txv, ig, cg, sg, 0, b.e].concat(av);
        if (note) out.cdnr.push([gst, d.no || '', d.date, d.orig && d.orig.no || '', d.orig && d.orig.date || '', 'N', d.kind === 'debit' ? 'C' : 'D', NREASON[d.reason] || '07-Others', inter ? 'Inter State' : 'Intra State', val].concat(tax));
        else if (gst.length === 15) out.b2b.push([gst, d.no || '', d.date, val, pos, rc, 'Regular'].concat(tax));
        else out.b2bur.push([sup.name || '', d.no || '', d.date, val, pos, inter ? 'Inter State' : 'Intra State'].concat(tax));
      });
    });
    out.hsnsum = Object.keys(out.hsn).map(function (k) { var x = out.hsn[k]; return [x.hsn, x.desc, x.uqc, x.qty, x.val, x.txv, x.igst, x.cgst, x.sgst, 0]; });
    return out;
  }
  function fillG2(book, docs, me) {
    var X = NS.xlFill, need = ['b2b', 'b2bur', 'cdnr', 'hsnsum', 'imps', 'impg', 'cdnur', 'at', 'atadj', 'itcr'];
    if (need.some(function (n) { return book.sheets.indexOf(n) < 0; })) throw new Error('notg2');
    var o = g2Rows(docs, me);
    return book.sheet('master').then(function (M) { return M.listUnder('POS'); }, function () { return []; }).then(function (POS) {
      var fix = function (L, dateCols, posCol) { return L.map(function (r) { return r.map(function (v, j) { return dateCols.indexOf(j) >= 0 ? X.serial(v) : j === posCol ? X.posFrom(POS, v && String(v).length === 2 ? v + '-' : v) : v; }); }); };
      var put = { b2b: fix(o.b2b, [2], 4), b2bur: fix(o.b2bur, [2], 4), cdnr: fix(o.cdnr, [2, 4], -1), hsnsum: o.hsnsum, imps: [], impg: [], cdnur: [], at: [], atadj: [], itcr: [] };
      return Object.keys(put).reduce(function (p, n) { return p.then(function () { return book.sheet(n); }).then(function (S) { S.putRows(5, put[n]); }); }, Promise.resolve()).then(function () { return o; });
    });
  }
  function showTpl() { var e = $('[data-tpl="gstr2"]'); if (e && NS.xlFill) NS.xlFill.info('gstr2').then(function (k) { e.textContent = k ? ' Using ' + k.name : ''; }); }
  function fillG2Tpl(own) {
    if (!NS.xlFill) return;
    var me = SELLER() || {}, bz = $('#g2-biz').value, f0 = $('#g2-from').value, t0 = $('#g2-to').value;
    var docs = DOCS.filter(function (d) { return (d.type === 'pbill' || d.type === 'note' && d.side === 'purchase') && key(d.seller && d.seller.name) === bz && !d.cancelled && !d.deleted && inRange(d.date || ''); });
    if (!docs.length) { NS.toast('No purchase bills in the chosen dates.'); return; }
    var tp = null;
    NS.xlFill.template('gstr2', own).then(function (x) {
      tp = x; if (!tp) return; var f = tp.file;
      NS.toast('Filling ' + f.name + '…');
      return NS.xlFill.open(f).then(function (book) { return fillG2(book, docs, me).then(function (o) { NS.xlFill.good('gstr2', tp);
        var nm = 'GSTR2_' + (g15(me.gstin) || 'GSTIN') + '_' + (f0 || '') + (t0 && t0 !== f0 ? '_' + t0 : '') + ' NSBiz.xlsx';
        return book.save(nm).then(function (bl) { return NS.xlFill.toFolder(g15(me.gstin), 'GSTR-2 ' + (f0 || '') + (t0 && t0 !== f0 ? ' to ' + t0 : ''), nm, bl); }).then(function (inF) { NS.toast('Saved as "' + nm + '" (' + (o.b2b.length + o.b2bur.length + o.cdnr.length) + ' rows).' + (inF ? ' Also saved in NSBiz › GST Returns.' : '')); showTpl(); });
      }); });
    }).catch(function (e) {
      var w = e && e.message; if (/^(notg2|notxl)$/.test(w)) NS.xlFill.bad('gstr2', tp);
      NS.toast(w === 'notzip' ? 'Choose the zip downloaded from gst.gov.in, or the Excel template inside it.' : w === 'notinzip' ? 'That zip does not hold the GSTR-2 Excel template. Download the Returns Offline Tool from gst.gov.in › Downloads › Offline Tools.' : w === 'notg2' || w === 'notxl' ? 'That file is not the GSTR-2 Excel Workbook Template (it comes inside the Returns Offline Tool from gst.gov.in).' : 'Could not fill the template: ' + (w || e));
    });
  }
  /* ---------- IMS (Invoice Management System): actions suggested from the purchase bills ----------
     The records come from the portal: the person downloads them on the IMS dashboard and loads them into the department's IMS
     Offline Tool with its own button. NSBiz then reads that file and, for every supplier invoice, debit note and credit note still
     at "No Action", suggests: Accepted when the same supplier and document number is in the purchase bills with the tax within
     Re 1; Pending with a remark when the tax differs or the document is not in the bills. NSBiz never chooses Rejected: that is the
     person's decision. Rows already decided, and rows where Pending is not allowed (the tool marks them), are left as they are. */
  var IMS = [{ n: 'B2B', st: 'G', rem: 'N', np: 'X', kind: 'inv' }, { n: 'B2B-DN', st: 'G', rem: 'N', np: 'X', kind: 'dn' }, { n: 'B2B-CN', st: 'G', rem: 'S', np: 'AH', kind: 'cn' }];
  function imsAct(book) {
    if (IMS.some(function (x) { return book.sheets.indexOf(x.n) < 0; }) || book.sheets.indexOf('Home') < 0) return Promise.reject(new Error('notims'));
    var mine = books(), idx = {}, R = { acc: 0, pend: 0, diff: 0, kept: 0, rows: 0 };
    mine.forEach(function (b) { idx[b.gstin + '|' + b.kind + '|' + nkey(b.no)] = b; });
    var val = function (S, ref) { var c = S.get(ref); return c ? String(c.v == null ? '' : c.v).trim() : ''; };
    return IMS.reduce(function (p, x) {
      return p.then(function () { return book.sheet(x.n); }).then(function (S) {
        for (var r = 7; r < 20007; r++) {
          var g = g15(val(S, 'A' + r)); if (!g) break;
          R.rows++;
          var cur = val(S, x.st + r); if (cur && !/^no action$/i.test(cur)) { R.kept++; continue; }
          var no = val(S, 'C' + r), tax = ['J', 'K', 'L', 'M'].reduce(function (a, c) { return a + Math.abs(num(val(S, c + r))); }, 0);
          var b = idx[g + '|' + x.kind + '|' + nkey(no)], noPend = /^y$/i.test(val(S, x.np + r));
          if (b && Math.abs(Math.abs(tax) - Math.abs(tax2(b))) <= 1) { S.set(x.st + r, 'Accepted'); R.acc++; }
          else if (noPend) { R.kept++; }
          else {
            S.set(x.st + r, 'Pending');
            S.set(x.rem + r, b ? 'Tax in our bill ' + money(tax2(b), false) + ', here ' + money(tax, false) + ': check with the supplier' : 'Not in our purchase bills yet');
            if (b) R.diff++; else R.pend++;
          }
        }
      });
    }, Promise.resolve()).then(function () { return R; });
  }
  function tax2(b) { return Math.abs(b.igst) + Math.abs(b.cgst) + Math.abs(b.sgst) + Math.abs(b.cess || 0); }
  function imsUtil() {
    if (!NS.xlFill) return;
    NS.xlFill.pick('.xlsm').then(function (f) {
      if (!f) return;
      NS.toast('Reading ' + f.name + '…');
      return NS.xlFill.open(f).then(function (book) { return imsAct(book).then(function (R) {
        var me = SELLER() || {}, nm = f.name.replace(/\.xlsm$/i, '') + ' NSBiz.xlsm';
        return book.save(nm).then(function (bl) { return NS.xlFill.toFolder(g15(me.gstin), 'IMS ' + NS.today().slice(0, 7), nm, bl); }).then(function (inF) {
          NS.toast('Saved as "' + nm + '": ' + R.acc + ' accepted, ' + R.diff + ' with a different amount and ' + R.pend + ' not in your bills marked Pending, ' + R.kept + ' left as they were (of ' + R.rows + ').' + (inF ? ' Also saved in NSBiz › GST Returns.' : '') + ' Check each Pending one, change any you want to reject, then upload with the tool\'s own button.');
        });
      }); });
    }).catch(function (e) {
      var w = e && e.message;
      NS.toast(w === 'notims' || w === 'nosheet' || w === 'notxl' ? 'Choose the IMS Offline Tool file (.xlsm) into which you loaded the records downloaded from the IMS dashboard.' : 'Could not read the file: ' + (w || e), 'bad');
    });
  }

  /* ---------- step 1: the GSTR-2B files ---------- */
  function readSheets(file) {
    return file.arrayBuffer().then(function (buf) {
      return NS.loadJs(SHEETJS[0], SHEETJS[1]).then(function () {
        var X = window.XLSX, wb = X.read(new Uint8Array(buf), { type: 'array', dense: true });
        return wb.SheetNames.map(function (n) { return { name: n, rows: X.utils.sheet_to_json(wb.Sheets[n], { header: 1, raw: true, defval: '', blankrows: true }) }; });
      });
    });
  }
  function open2b(files) {
    var st = $('#g2-file-st');
    files = Array.prototype.slice.call(files || []);
    if (!files.length) return;
    if (ST.sample) clearAll();
    st.textContent = t('g2.reading', { f: files.map(function (f) { return f.name; }).join(', ') });
    Promise.all(files.map(function (f) {
      var p = /\.json$/i.test(f.name) || f.type === 'application/json' ? f.text().then(function (s) { return C.read2b(JSON.parse(s)); }) : readSheets(f).then(C.read2bSheets);
      return p.then(function (o) { return { name: f.name, data: o }; }, function () { return { name: f.name, bad: 1 }; });
    })).then(function (got) {
      var bad = got.filter(function (x) { return x.bad || !x.data.rows.length; });
      got.filter(function (x) { return !x.bad && x.data.rows.length; }).forEach(function (x) { ST.files.push(x); });
      after2b(bad.length ? t('g2.bad1', { f: bad.map(function (x) { return x.name; }).join(', ') }) : '');
    });
  }
  function after2b(note) {
    var st = $('#g2-file-st');
    if (!ST.files.length) { TWOB = null; st.textContent = note || t('g2.privacy'); draw(); return; }
    TWOB = C.join(ST.files);
    ST.files = ST.files.filter(function (f) { return TWOB.files.indexOf(f.name) >= 0; });
    var rg = C.range(TWOB.periods); if (rg[0]) { $('#g2-from').value = rg[0]; $('#g2-to').value = rg[1]; }
    var hit = TWOB.gstin && BIZ.concat(DOCS.map(function (d) { return d.seller; })).filter(function (x) { return x && g15(x.gstin) === g15(TWOB.gstin); })[0];
    if (hit && $('#g2-biz option[value="' + key(hit.name).replace(/"/g, '') + '"]')) $('#g2-biz').value = key(hit.name);
    st.innerHTML = '<b>' + esc(t('g2.read2', { n: TWOB.rows.length, f: ST.files.length, g: TWOB.gstin || '—', p: perText() })) + '</b>' + (TWOB.dup.length ? ' ' + esc(t('g2.dup', { f: TWOB.dup.join(', ') })) : '') + (note ? ' ' + esc(note) : '') +
      ' <button type="button" class="btn sm" data-do="clr2b">' + esc(t('g2.clear')) + '</button>';
    if (ST.regBook) readReg();   /* a rate-only register needs the business GSTIN from the 2B */
    else draw();
  }

  /* ---------- step 2: the purchase register ---------- */
  function openReg(file) {
    if (!file) return;
    if (ST.sample) clearAll();
    var st = $('#g2-reg-st');
    st.textContent = t('g2.reading', { f: file.name });
    ST.src = 'file'; ST.force = {}; srcRadios();
    var isXml = /\.xml$/i.test(file.name) || /^(text|application)\/xml$/.test(file.type);   /* an .xlsx is "application/vnd.openxmlformats-...": not Tally XML */
    if (isXml) { readTally(file); return; }
    var p = /\.(csv|txt)$/i.test(file.name) ? file.text().then(function (s) { return [{ name: file.name.replace(/\.[^.]+$/, ''), rows: C.readCsv(s) }]; }) : readSheets(file);
    p.then(function (book) { ST.regBook = book; ST.regName = file.name; readReg(); }, function () { st.textContent = t('g2.regbad'); });
  }
  /* Tally's day book: read in parts so a big file never freezes the page */
  function readTally(file) {
    var st = $('#g2-reg-st'), c = window.NSTallyIn && NSTallyIn.collector(), size = file.size, at = 0, PART = 4 << 20;
    if (!c) { st.textContent = t('g2.regbad'); return; }
    (function next() {
      if (at >= size) { c.end(); var R0 = C.tally(c.M); ST.regBook = null; ST.regName = file.name; ST.reg = R0; regDone(); return; }
      file.slice(at, at + PART).arrayBuffer().then(function (b) { c.feed(b); at += PART; st.textContent = t('g2.readpc', { f: file.name, p: Math.min(100, Math.round(at / size * 100)) }); setTimeout(next, 0); }, function () { st.textContent = t('g2.regbad'); });
    })();
  }
  function readReg() {
    layouts().then(function (L) {
      ST.reg = C.register(ST.regBook, { own: TWOB && TWOB.gstin || (SELLER() || {}).gstin || '', layouts: L, force: ST.force });
      regDone();
    });
  }
  var WHY = { total: 'g2.sk.total', nogstin: 'g2.sk.nogstin', empty: 'g2.sk.empty', badgstin: 'g2.sk.badgstin', chk: 'g2.sk.chk', nono: 'g2.sk.nono', baddate: 'g2.sk.baddate' };
  function regDone() {
    var st = $('#g2-reg-st'), Rg = ST.reg;
    if (!Rg.bills.length) {
      st.innerHTML = '<b>' + esc(t('g2.reg0')) + '</b> ' + (ST.regBook ? '<button type="button" class="btn sm" data-do="cols">' + esc(t('g2.cols')) + '</button>' : '');
      if (ST.regBook) colsBox();
      draw(); return;
    }
    var real = Rg.skipped.filter(function (s) { return s.why !== 'total' && !s.kept; }), groups = {};
    real.forEach(function (s) { (groups[s.why] = groups[s.why] || []).push(s); });
    var guess = Rg.bills.some(function (b) { return b._guess; });
    st.innerHTML = '<b>' + esc(t('g2.regok', { n: Rg.bills.length, r: Rg.read, f: ST.regName })) + '</b>' +
      (real.length ? ' ' + esc(t('g2.regsk', { n: real.length })) : '') + (Rg.left ? ' ' + esc(t('g2.tleft', { n: Rg.left })) : '') +
      (guess ? '<br><span class="soft">' + esc(t('g2.guess')) + '</span>' : '') +
      (Rg.sheets && Rg.sheets.length ? ' <button type="button" class="btn sm" data-do="cols">' + esc(t('g2.cols')) + '</button>' : '') + ' <button type="button" class="btn sm" data-do="clrreg">' + esc(t('g2.clear')) + '</button>' +
      (real.length ? '<details class="g2-sk"><summary>' + esc(t('g2.regsk2')) + '</summary><ul>' + Object.keys(groups).map(function (w) {
        var g = groups[w]; return '<li><b>' + esc(t(WHY[w] || 'g2.sk.empty')) + '</b> (' + g.length + '): ' + esc(g.slice(0, 8).map(function (s) { return t('g2.sk.row', { s: s.sheet, r: s.row }) + (s.txt ? ' ' + s.txt : ''); }).join('; ')) + (g.length > 8 ? ' …' : '') + '</li>';
      }).join('') + '</ul></details>' : '');
    var cb = $('#g2-cols'); if (cb) cb.hidden = true;
    if (!$('#g2-from').value && Rg.bills.length) { var ds = Rg.bills.map(function (b) { return b.date; }).filter(Boolean).sort(); $('#g2-from').value = ds[0] || ''; $('#g2-to').value = ds[ds.length - 1] || ''; }
    draw();
  }
  /* the Columns box: which column of the sheet is which; remembered for the next file with the same headings */
  function colsBox() {
    var box = $('#g2-cols'), Rg = ST.reg, book = ST.regBook; if (!box || !book) return;
    var sh = (Rg.sheets && Rg.sheets[0]) || null, name = sh ? sh.name : (Rg.unknown[0] && Rg.unknown[0].name) || book[0].name, rows = (book.filter(function (b) { return b.name === name; })[0] || book[0]).rows;
    var hr = ST.force[name] ? ST.force[name].row : sh ? sh.row : 0, heads = (rows[hr] || []), map = (ST.force[name] && ST.force[name].map) || (sh && sh.map) || {};
    var opt = function (f) { return '<option value="">—</option>' + heads.map(function (h, i) { var s = String(h == null ? '' : h).trim(); return s ? '<option value="' + i + '"' + (map[f] === i ? ' selected' : '') + '>' + esc(s.slice(0, 60)) + '</option>' : ''; }).join(''); };
    box.innerHTML = '<h3>' + esc(t('g2.cols.t', { s: name })) + '</h3><p class="soft">' + esc(t('g2.cols.h')) + '</p>' +
      (book.length > 1 ? '<div class="f"><label>' + esc(t('g2.cols.sheet')) + '<select data-colsheet>' + book.map(function (b) { return '<option' + (b.name === name ? ' selected' : '') + '>' + esc(b.name) + '</option>'; }).join('') + '</select></label></div>' : '') +
      '<div class="f"><label>' + esc(t('g2.cols.row')) + '<input type="number" min="1" max="40" value="' + (hr + 1) + '" data-colrow></label></div><div class="g2-colgrid">' +
      C.FIELDS.map(function (F) { return '<label>' + esc(t('g2.f.' + F.k)) + (F.need ? ' *' : '') + '<select data-colf="' + F.k + '">' + opt(F.k) + '</select></label>'; }).join('') +
      '</div><p class="g2-acts"><button type="button" class="btn primary" data-do="colsok" data-sheet="' + esc(name) + '">' + esc(t('g2.cols.ok')) + '</button><button type="button" class="btn" data-do="colsno">' + esc(t('g2.cols.no')) + '</button></p><p class="soft">' + esc(t('g2.cols.need')) + '</p>';
    box.hidden = false; box.dataset.sheet = name;
  }
  function colsSave(name) {
    var box = $('#g2-cols'), row = Math.max(0, (+$('[data-colrow]', box).value || 1) - 1), map = {};
    $$('[data-colf]', box).forEach(function (s) { if (s.value !== '') map[s.dataset.colf] = +s.value; });
    if (!('gstin' in map) || !('no' in map)) { NS.toast(t('g2.cols.need'), 'bad'); return; }
    var rows = (ST.regBook.filter(function (b) { return b.name === name; })[0] || ST.regBook[0]).rows, sg = C.sig(rows[row] || []);
    ST.force = {}; ST.force[name] = { row: row, map: map, sig: sg };
    layouts().then(function (L) { L[sg] = { row: row, map: map, at: Date.now() }; var ks = Object.keys(L); if (ks.length > 50) delete L[ks.sort(function (a, b) { return (L[a].at || 0) - (L[b].at || 0); })[0]]; return NSStore.meta('g2layouts', L); }).catch(function () {});
    readReg();
  }

  /* ---------- the sample files ---------- */
  function trySample() {
    var S = C.sample();
    clearAll(); ST.sample = true; ST.src = 'file'; srcRadios();
    ST.files = [{ name: 'Sample GSTR-2B April 2026.json', data: C.read2b(S.twob) }];
    ST.regBook = [{ name: 'Purchase register', rows: S.register }]; ST.regName = S.regName;
    after2b('');
    var dl = '<button type="button" class="btn sm" data-do="samdl">' + esc(t('g2.sam.dl')) + '</button>';
    $('#g2-file-st').insertAdjacentHTML('beforeend', ' ' + dl);
  }
  function sampleFiles() {
    var S = C.sample();
    save(new Blob([JSON.stringify(S.twob, null, 1)], { type: 'application/json' }), 'Sample GSTR-2B April 2026.json');
    setTimeout(function () { save(new Blob(['﻿' + C.csv(S.register)], { type: 'text/csv;charset=utf-8' }), S.regName); }, 600);
  }
  function clearAll() { ST.files = []; ST.reg = null; ST.regBook = null; ST.regName = ''; ST.sample = false; ST.force = {}; ST.more = {}; TWOB = null; $('#g2-file-st').textContent = t('g2.privacy'); if ($('#g2-reg-st')) $('#g2-reg-st').textContent = t('g2.regh0'); var cb = $('#g2-cols'); if (cb) cb.hidden = true; }

  /* ---------- where the purchase bills come from ---------- */
  function srcRadios() {
    var n = nsbizCount(), w = $('#g2-srcw');
    if (w) w.hidden = !n;
    $$('input[name="g2-src"]').forEach(function (r) { r.checked = r.value === ST.src; });
    if ($('#g2-regbox')) { $('#g2-regbox').hidden = ST.src !== 'file'; $('#g2-nsbox').hidden = ST.src !== 'nsbiz'; }
    $$('[data-nsonly]').forEach(function (e) { e.hidden = ST.src !== 'nsbiz'; });
  }
  function stepState() {
    var a = $('#g2-step1'), b = $('#g2-step2');
    if (a) a.classList.toggle('done', !!TWOB); if (b) b.classList.toggle('done', ST.src === 'nsbiz' ? nsbizBills().length > 0 : !!(ST.reg && ST.reg.bills.length));
  }
  function fillBiz() {
    var seen = {}, bl = [];
    BIZ.concat(DOCS.filter(function (d) { return d.type === 'pbill'; }).map(function (d) { return d.seller; })).forEach(function (s) { var k = key(s && s.name); if (k && !seen[k]) { seen[k] = 1; bl.push([k, s.name + (s.gstin ? ' (' + s.gstin + ')' : '')]); } });
    var cur = $('#g2-biz').value;
    $('#g2-biz').innerHTML = bl.length ? bl.map(function (b) { return '<option value="' + esc(b[0]) + '">' + esc(b[1]) + '</option>'; }).join('') : '<option value="">' + esc(t('g3.nobiz')) + '</option>';
    if (cur && seen[cur]) $('#g2-biz').value = cur;
    $('#g2-status').textContent = nsbizCount() ? t('g2.loaded', { n: nsbizCount() }) : t('g2.loaded0');
    srcRadios();
  }
  function wireDrop(id, fn) {
    var drop = $(id); if (!drop) return;
    ['dragover', 'dragenter'].forEach(function (e) { drop.addEventListener(e, function (ev) { ev.preventDefault(); drop.classList.add('over'); }); });
    ['dragleave', 'drop'].forEach(function (e) { drop.addEventListener(e, function () { drop.classList.remove('over'); }); });
    drop.addEventListener('drop', function (ev) { ev.preventDefault(); if (ev.dataTransfer.files.length) fn(ev.dataTransfer.files); });
  }
  function start() {
    var rg = $('[data-do="reg"]'); if (rg && !$('[data-do="g2tpl"]')) rg.insertAdjacentHTML('afterend', ' <button type="button" class="btn" data-do="g2tpl" data-ic="xls" data-nsonly title="Fills the official GSTR-2 Excel template of the Returns Offline Tool (gst.gov.in) from your purchase bills of these dates and saves it as a new file">Fill the GSTR-2 template (Excel)</button> <button type="button" class="btn sm" data-do="g2own" data-noic data-nsonly title="Choose a newer Returns Offline Tool download from gst.gov.in">Change template file</button><span class="soft xl-tpl" data-tpl="gstr2"></span> <button type="button" class="btn" data-do="ims" data-ic="xls" title="Choose your IMS Offline Tool file after loading the records downloaded from the IMS dashboard: NSBiz suggests Accepted or Pending for each supplier document from your purchase bills">Suggest IMS actions (Excel)</button>'); showTpl();
    document.addEventListener('ns-lang', function () { fillBiz(); if (TWOB) after2b(''); if (ST.reg) regDone(); else draw(); });   /* the language pack can arrive after the first drawing */
    function readAll() {
    NSStore.ready().then(function () { return Promise.all([NSStore.list('doc'), NSStore.list('biz'), NSStore.list('party').catch(function () { return []; }), loadPairs()]); }).then(function (x) {
      DOCS = x[0] || []; BIZ = x[1] || []; PARTIES = x[2] || [];
      fillBiz();
      if (!$('#g2-from').value && !TWOB) { var d = new Date(); d.setDate(1); d.setMonth(d.getMonth() - 1); var p = ('0' + (d.getMonth() + 1)).slice(-2) + d.getFullYear(), r0 = C.range([p]); $('#g2-from').value = r0[0]; $('#g2-to').value = r0[1]; }
      draw();
    }).catch(function () { $('#g2-status').textContent = t('g1.fail'); });
    }
    readAll();
    /* the data home can answer after the page gave up waiting (big books, several NSBiz screens open): read again when it does (owner 4 Dec 2026) */
    document.addEventListener('ns-data', function () { if (!DOCS.length) readAll(); });
    $('#g2-file').addEventListener('change', function () { if (this.files.length) open2b(this.files); this.value = ''; });
    if ($('#g2-regf')) $('#g2-regf').addEventListener('change', function () { if (this.files[0]) openReg(this.files[0]); this.value = ''; });
    wireDrop('#g2-drop', open2b); wireDrop('#g2-regdrop', function (f) { openReg(f[0]); });
    root.addEventListener('change', function (e) {
      var s = e.target;
      if (s.name === 'g2-src') { ST.src = s.value; srcRadios(); draw(); return; }
      if (s.matches('[data-colsheet]')) { ST.force = {}; var nm = s.value, bk = ST.regBook.filter(function (b) { return b.name === nm; })[0]; var L0 = bk ? C.layout(bk.rows, LAY) : null; ST.force[nm] = L0 ? { row: L0.row, map: L0.map } : { row: 0, map: {} }; ST.reg.sheets = [{ name: nm, row: ST.force[nm].row, map: ST.force[nm].map }]; colsBox(); return; }
      if (s.matches('[data-colrow]')) { var nm2 = $('#g2-cols').dataset.sheet; ST.force[nm2] = { row: Math.max(0, (+s.value || 1) - 1), map: {} }; ST.reg.sheets = [{ name: nm2, row: ST.force[nm2].row, map: {} }]; colsBox(); ST.force = {}; return; }
      if (s.closest('.g1-ctl') || s.id === 'g2-biz') { ST.more = {}; draw(); }
    });
    root.addEventListener('click', function (e) {
      var b = e.target.closest('button'); if (!b) return;
      var d = b.dataset.do;
      if (b.dataset.csv) csv(b.dataset.csv);
      else if (b.dataset.xl) xl(b.dataset.xl);
      else if (b.dataset.more) { ST.more[b.dataset.more] = 1; draw(); }
      else if (b.dataset.fu) fuAct(b.dataset.fu, +b.dataset.i);
      else if (b.dataset.add2b && R) addBill(R.only2b[+b.dataset.add2b], b);
      else if (b.dataset.sguse && R) usePair(R.sugg[+b.dataset.sguse]);
      else if (b.dataset.sgfix && R) { var sf = b.dataset.sgfix.split(':'); fixNo(R[sf[0]][+sf[1]], b); }
      else if (b.dataset.unpair && R) { var up = b.dataset.unpair.split(':'); unpair(R[up[0]][+up[1]]); }
      else if (d === 'sgundo') undoLast();
      else if (d === 'report' && REP) xlOf(REP.sheets, fname(t('g2.x.file'), 'xlsx'));
      else if (d === 'reg') register();
      else if (d === 'g2tpl') { if (ST.src !== 'nsbiz') NS.toast(t('g2.nsonly'), 'bad'); else fillG2Tpl(false); }
      else if (d === 'g2own') fillG2Tpl(true);
      else if (d === 'ims') imsUtil();
      else if (d === 'sample') trySample();
      else if (d === 'samdl') sampleFiles();
      else if (d === 'savens') saveToNsbiz();
      else if (d === 'cols') colsBox();
      else if (d === 'colsok') colsSave(b.dataset.sheet);
      else if (d === 'colsno') { $('#g2-cols').hidden = true; }
      else if (d === 'clr2b') { ST.files = []; if (ST.sample) clearAll(); after2b(''); }
      else if (d === 'clrreg') { ST.reg = null; ST.regBook = null; ST.regName = ''; if (ST.sample) clearAll(); $('#g2-reg-st').textContent = t('g2.regh0'); draw(); }
      else if (d === 'print') window.print();
      else if (d === 'share' && R) NS.sharePdf([$('#g2-out')], 'GSTR-2B match ' + perText(), 'a4', 'GSTR-2B match', 'GSTR-2B match');
    });
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', start); else start();
})();
