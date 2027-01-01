/* ot-asset-register-kit viewer. One file, no libraries, works offline.
   The checks below follow tools/checks.py exactly; the tests compare both. */
(function () {
  'use strict';
  var K = window.KIT;
  var $ = function (s) { return document.querySelector(s); };
  var $$ = function (s) { return Array.prototype.slice.call(document.querySelectorAll(s)); };
  var LEVELS = [0, 1, 2, 3, 3.5, 4, 5];
  var ASSET_CHECKS = K.checks.map(function (c) { return c.code; });
  var CONDUIT_CHECKS = K.conduit_checks.map(function (c) { return c.code; });
  var LABEL = {};
  K.checks.concat(K.conduit_checks).forEach(function (c) { LABEL[c.code] = c; });
  var ROLES = {};
  K.roles.forEach(function (r) { ROLES[r.id.toLowerCase()] = r; });
  var LEVEL_OF = {};
  K.levels.forEach(function (l) { LEVEL_OF[l.value.toLowerCase()] = l.level; });
  var HIGH_FIELDS = K.columns.filter(function (c) { return c.priority === 'High'; }).map(function (c) { return c.key; });
  var CRIT_AR = { high: 'عالية', medium: 'متوسطة', low: 'منخفضة' };

  var T = {
    en: {
      title: 'OT asset register viewer', tagline: 'Open your register and see what to fix. Nothing leaves your computer.',
      open: 'Open register', exWater: 'Example: water plant', exFactory: 'Example: factory',
      emptyTitle: 'What this page does',
      emptyText: "Open the OT Asset Inventory workbook from this kit (filled in), an inventory CSV, or pcap2inventory's assets.csv. The page checks every asset, draws your zones on the Purdue model, and shows which OTCC controls the inventory supports.",
      step1: "Click Open register and pick your .xlsx or .csv file. You can pick pcap2inventory's assets.csv, zones.csv and conduits.csv together.",
      step2: 'Read the overview, then the fix list: the most critical assets come first.',
      step3: 'Print or save as PDF for your team, or download the assets as a CSV to paste into the Asset Inventory sheet.',
      privacy: 'The file is read inside your browser. Nothing is uploaded or saved.',
      csv: 'Download assets CSV', print: 'Print or save as PDF',
      tOverview: 'Overview', tDiagram: 'Zone diagram', tFix: 'Fix list', tAssets: 'Assets', tOtcc: 'OTCC evidence',
      footer: 'ot-asset-register-kit',
      unofficial: 'Unofficial. Not affiliated with the NCA. OTCC titles are short summaries; the official Arabic text is binding.',
      asOf: 'as of {d}', kAssets: 'Assets in register', kIssues: 'Assets with issues', kHigh: 'High criticality',
      kHighIssues: 'High with issues', kComplete: 'Average completeness', kVerified: 'Verified within review period',
      kZones: 'Zones', kConduits: 'Conduits with issues',
      byLevel: 'Assets by Purdue level', byCrit: 'Assets by criticality', all: 'All', high: 'High criticality',
      noLevel: 'No level yet', notRated: 'Not rated yet', checksTitle: 'Check results',
      checksHelp: 'Each check looks for one thing OTCC asks for. 0 is good.',
      fixTitle: 'Fix list', fixHelp: 'Every asset with at least one issue, High criticality first.',
      noIssues: 'No issues found. Well done.', id: 'Asset ID', name: 'Hostname', type: 'Role / type', level: 'Level', zone: 'Zone',
      crit: 'Criticality', owner: 'Owner', issues: 'Check results', what: 'What to do',
      search: 'Search assets', onlyIssues: 'Only assets with issues', shown: '{n} of {m} assets',
      otccHelp: 'OTCC-1:2022 controls this inventory helps you show, and how far along you are.',
      control: 'Control', summary: 'Summary (unofficial)', how: 'How the inventory helps', indicator: 'Indicator',
      applies: 'Applies at your level', yes: 'Yes', no: 'No', countGood: 'found (0 is good)', none: '—',
      diagramHelp: 'Zones drawn on the Purdue model. Red lines and red numbers have issues. Hover a box or line for details.',
      zonesTitle: 'Zones', conduitsTitle: 'Conduits', assetsN: 'Assets', assetsCount: 'Assets: {n}', from: 'Zone A', to: 'Zone B',
      protocols: 'Protocols', purpose: 'Purpose', path: 'Path', remote: 'Remote access',
      p2iNotice: 'Loaded from pcap2inventory: roles, levels and zones are guesses from network traffic. Owner, criticality, logging and backups are not in a capture, so those checks show up until you fill them in the Asset Inventory sheet. Download the assets CSV to paste them in.',
      loaded: 'Loaded {n} assets', failed: 'Could not read the file: {e}', decom: 'decommissioned, not checked',
      xlsxNoAssets: 'no "Asset Inventory" sheet; use the workbook from this kit',
      csvUnknown: 'this CSV is not an inventory or pcap2inventory file',
      levelNames: {}
    },
    ar: {
      title: 'عارض سجل أصول OT', tagline: 'افتح سجلك وشوف وش تحتاج تصلّح. ولا شيء يطلع من جهازك.',
      open: 'افتح السجل', exWater: 'مثال: محطة مياه', exFactory: 'مثال: مصنع',
      emptyTitle: 'وش تسوي هذي الصفحة',
      emptyText: 'افتح ملف OT Asset Inventory من هذي العدة بعد تعبئته، أو ملف CSV للجرد، أو ملف assets.csv من pcap2inventory. الصفحة تفحص كل أصل، وترسم مناطقك على نموذج Purdue، وتوضح أي ضوابط OTCC يثبتها الجرد.',
      step1: 'اضغط افتح السجل واختر ملف xlsx أو csv. تقدر تختار assets.csv و zones.csv و conduits.csv من pcap2inventory مع بعض.',
      step2: 'اقرأ النظرة العامة، وبعدها قائمة الإصلاح: الأصول الأعلى حساسية تجي أول.',
      step3: 'اطبعها أو احفظها PDF لفريقك، أو نزّل الأصول كملف CSV والصقها في ورقة Asset Inventory.',
      privacy: 'الملف يُقرأ داخل متصفحك فقط، وما يُرفع ولا يُحفظ.',
      csv: 'تنزيل الأصول CSV', print: 'طباعة أو حفظ PDF',
      tOverview: 'نظرة عامة', tDiagram: 'مخطط المناطق', tFix: 'قائمة الإصلاح', tAssets: 'الأصول', tOtcc: 'أدلة OTCC',
      footer: 'ot-asset-register-kit',
      unofficial: 'غير رسمي ولا يتبع الهيئة الوطنية للأمن السيبراني. عناوين الضوابط ملخصات، والنص العربي الرسمي هو المرجع.',
      asOf: 'بتاريخ {d}', kAssets: 'أصول في السجل', kIssues: 'أصول عليها ملاحظات', kHigh: 'حساسية عالية',
      kHighIssues: 'عالية وعليها ملاحظات', kComplete: 'متوسط اكتمال البيانات', kVerified: 'تم التحقق خلال فترة المراجعة',
      kZones: 'المناطق', kConduits: 'اتصالات عليها ملاحظات',
      byLevel: 'الأصول حسب مستوى Purdue', byCrit: 'الأصول حسب الحساسية', all: 'الكل', high: 'حساسية عالية',
      noLevel: 'بدون مستوى', notRated: 'غير محددة', checksTitle: 'نتائج الفحص',
      checksHelp: 'كل فحص يدوّر على شيء واحد تطلبه OTCC، والصفر أفضل.',
      fixTitle: 'قائمة الإصلاح', fixHelp: 'كل أصل عليه ملاحظة، والأعلى حساسية أول.',
      noIssues: 'ما فيه ملاحظات. عمل ممتاز.', id: 'رقم الأصل', name: 'اسم الجهاز', type: 'النوع', level: 'المستوى', zone: 'المنطقة',
      crit: 'الحساسية', owner: 'المالك', issues: 'نتائج الفحص', what: 'وش تسوي',
      search: 'ابحث في الأصول', onlyIssues: 'الأصول اللي عليها ملاحظات فقط', shown: '{n} من {m} أصل',
      otccHelp: 'ضوابط OTCC-1:2022 اللي يساعدك السجل تثبتها، ووين وصلت فيها.',
      control: 'الضابط', summary: 'الملخص (غير رسمي)', how: 'كيف يساعدك السجل', indicator: 'المؤشر',
      applies: 'ينطبق على مستواك', yes: 'نعم', no: 'لا', countGood: 'ملاحظة (الصفر أفضل)', none: '—',
      diagramHelp: 'المناطق مرسومة على نموذج Purdue. الخطوط والأرقام الحمراء عليها ملاحظات. مرّر الماوس على أي مربع أو خط للتفاصيل.',
      zonesTitle: 'المناطق', conduitsTitle: 'الاتصالات بين المناطق', assetsN: 'الأصول', assetsCount: 'الأصول: {n}', from: 'المنطقة أ', to: 'المنطقة ب',
      protocols: 'البروتوكولات', purpose: 'الغرض', path: 'المسار', remote: 'الوصول عن بعد',
      p2iNotice: 'البيانات من pcap2inventory: النوع والمستوى والمنطقة تخمين من حركة الشبكة. المالك والحساسية والنسخ الاحتياطي وحالة الدعم ما تظهر في الالتقاط، فبتطلع فحوصاتها إلى أن تعبّيها في قالب Excel. نزّل الأصول CSV والصقها فيه.',
      loaded: 'تم تحميل {n} أصل', failed: 'تعذرت قراءة الملف: {e}', decom: 'خارج الخدمة، لا يُفحص',
      xlsxNoAssets: 'ما فيه ورقة Asset Inventory، استخدم ملف Excel من هذي العدة',
      csvUnknown: 'ملف CSV هذا ليس سجلاً ولا ملف pcap2inventory'
    }
  };
  var state = { lang: 'en', reg: null, res: null, tab: 'overview', q: '', only: false, p2i: false };
  try { state.lang = localStorage.getItem('oarLang') || (/^ar/i.test(navigator.language || '') ? 'ar' : 'en'); } catch (e) { /* storage off */ }

  function t(k, vars) {
    var s = (T[state.lang][k] != null ? T[state.lang][k] : T.en[k]) || k;
    if (vars) Object.keys(vars).forEach(function (v) { s = s.replace('{' + v + '}', vars[v]); });
    return s;
  }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c];
    });
  }
  function toast(msg) {
    var el = $('#toast'); el.textContent = msg; el.classList.add('show');
    clearTimeout(toast.h); toast.h = setTimeout(function () { el.classList.remove('show'); }, 3500);
  }

  // ------------------------------------------------------------ values
  function str(v) {
    if (v == null) return '';
    if (typeof v === 'number' && Math.floor(v) === v) return String(v);
    return String(v);
  }
  function key(v) { var s = str(v).trim(); return s ? s.toLowerCase() : ''; }
  function blank(v) { return str(v) === ''; }
  function toLevel(v) {
    if (v == null || v === '' || typeof v === 'boolean') return null;
    if (typeof v === 'number') return v;
    var lk = String(v).trim().toLowerCase();
    if (LEVEL_OF.hasOwnProperty(lk)) return LEVEL_OF[lk];
    var n = Number(String(v).trim());
    return String(v).trim() !== '' && isFinite(n) ? n : null;
  }
  function toDay(v) { // days since 1970-01-01 (UTC), or null
    if (v == null || v === '') return null;
    if (typeof v === 'number') return v > 20000 && v < 80000 ? Math.round(v) - 25569 : null; // Excel serial
    var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(String(v));
    return m ? Math.round(Date.UTC(+m[1], +m[2] - 1, +m[3]) / 864e5) : null;
  }
  function dayIso(d) { return d == null ? '' : new Date(d * 864e5).toISOString().slice(0, 10); }
  function levelLabel(l) { return l == null ? '' : (l === 3.5 ? '3.5' : String(l)); }
  function levelValue(l) { var it = K.levels.filter(function (x) { return x.level === l; })[0]; return it ? it.value : ''; }
  function num(v) { return typeof v === 'number' && isFinite(v) ? v : 0; }
  // a cell as a number, like Excel's IFERROR(--x,0): blank or text that is not a number counts as 0
  function number(v) { var x = typeof v === 'number' ? v : Number(str(v).trim()); return isFinite(x) ? x : 0; }

  // ------------------------------------------------------------ checks (mirror of tools/checks.py)
  function settingsOf(reg) {
    var s = reg.settings || {};
    var today = Math.floor(Date.now() / 864e5);
    return {
      asof: toDay(s.asof) != null ? toDay(s.asof) : today,
      review_days: parseInt(s.review_days, 10) > 0 ? parseInt(s.review_days, 10) : K.review_days,
      backup_days: parseInt(s.backup_days, 10) > 0 ? parseInt(s.backup_days, 10) : K.backup_days,
      organization: s.organization || '', site: s.site || ''
    };
  }
  function completeness(a) {
    if (blank(a.id)) return null;
    return HIGH_FIELDS.filter(function (k) { return !blank(a[k]) && key(a[k]) !== 'unknown'; }).length / HIGH_FIELDS.length;
  }
  function evaluate(reg) {
    var st = settingsOf(reg), asof = st.asof;
    var zones = reg.zones || [], zoneBy = {};
    zones.forEach(function (z) { if (!blank(z.name) && !zoneBy[key(z.name)]) zoneBy[key(z.name)] = z; });
    var assets = reg.assets || [], idCount = {}, ipCount = {};
    assets.forEach(function (a) {
      if (!blank(a.id)) idCount[key(a.id)] = (idCount[key(a.id)] || 0) + 1;
      if (!blank(a.ip)) ipCount[key(a.ip)] = (ipCount[key(a.ip)] || 0) + 1;
    });
    var rows = assets.map(function (a, i) {
      var hasAny = !(blank(a.id) && blank(a.hostname) && blank(a.role));
      var active = hasAny && key(a.status) !== 'decommissioned';
      var ro = ROLES[key(a.role)] || {};
      var z = zoneBy[key(a.zone)] || null;
      var zf = z ? toLevel(z.level_from) : null, zt = z ? toLevel(z.level_to) : null;
      var zsis = z ? key(z.sis) === 'yes' : false;
      var lvl = toLevel(a.level), ver = toDay(a.verified), bdate = toDay(a.backup_date);
      var f = {};
      ASSET_CHECKS.forEach(function (c) { f[c] = false; });
      if (active) {
        f.D1 = ['id', 'hostname', 'role', 'level', 'zone'].some(function (k) { return blank(a[k]); });
        f.D2 = !blank(a.id) && idCount[key(a.id)] > 1;
        f.D3 = !blank(a.ip) && ipCount[key(a.ip)] > 1;
        f.O1 = blank(a.owner);
        f.C1 = blank(a.criticality);
        f.V1 = ver == null || ver < asof - st.review_days;
        f.S1 = key(a.os).indexOf('eol') >= 0;
        var b = key(a.backup);
        f.P1 = key(a.passwords) === 'no';
        f.R1 = key(a.remote) === 'direct vendor access';
        f.B1 = !!ro.holds_program && (b === '' || b === 'none' || b === 'unknown');
        f.B2 = ['', 'none', 'unknown', 'n/a'].indexOf(b) < 0 && (bdate == null || bdate < asof - st.backup_days);
        f.L1 = key(a.logging) === 'none';
        f.U1 = number(a.vulns) > 0;
        f.Z1 = lvl != null && !!z && !ro.boundary && zf != null && zt != null && (lvl < zf || lvl > zt);
        f.Z2 = !!ro.sis && !!z && !zsis;
        f.Z3 = !blank(a.zone) && !z;
      }
      var codes = ASSET_CHECKS.filter(function (c) { return f[c]; });
      var cr = { high: 1, medium: 2, low: 3 }[key(a.criticality)] || 4;
      return { asset: a, index: i, active: active, flags: f, codes: codes, issues: codes.length, zone: z,
               completeness: completeness(a), crit_rank: cr };
    });
    var crows = (reg.conduits || []).map(function (c) {
      var za = zoneBy[key(c.zone_a)], zb = zoneBy[key(c.zone_b)], f = {};
      CONDUIT_CHECKS.forEach(function (k) { f[k] = false; });
      var hasAny = !(blank(c.id) && blank(c.zone_a) && blank(c.zone_b));
      function idx(v) { var l = toLevel(v); var i = LEVELS.indexOf(l); return l == null || i < 0 ? null : i; }
      if (hasAny) {
        if (za && zb) {
          var a1 = idx(za.level_from), a2 = idx(za.level_to), b1 = idx(zb.level_from), b2 = idx(zb.level_to);
          if ([a1, a2, b1, b2].every(function (x) { return x != null; })) {
            var gap = Math.max(b1 - a2, a1 - b2), p = key(c.path);
            f.K1 = gap > 1 && (p === '' || p === 'none' || p === 'unknown');
          }
        }
        f.K2 = key(c.remote) === 'direct vendor access';
        f.K3 = blank(c.purpose);
        var fa = za ? toLevel(za.level_from) : null, fb = zb ? toLevel(zb.level_from) : null;
        if (fa != null && fb != null) f.K4 = (fa === 5 && fb <= 3) || (fb === 5 && fa <= 3);
      }
      var codes = CONDUIT_CHECKS.filter(function (k) { return f[k]; });
      return { conduit: c, flags: f, codes: codes, issues: codes.length, active: hasAny, za: za, zb: zb };
    });
    var active = rows.filter(function (r) { return r.active; }), n = active.length;
    function pct(x) { return n ? x / n : 0; }
    var count = {};
    ASSET_CHECKS.forEach(function (c) { count[c] = rows.filter(function (r) { return r.flags[c]; }).length; });
    CONDUIT_CHECKS.forEach(function (k) { count[k] = crows.filter(function (r) { return r.flags[k]; }).length; });
    var auto = K.automatic_sources.map(function (s) { return s.toLowerCase(); });
    var comp = rows.map(function (r) { return r.completeness; }).filter(function (x) { return x != null; });
    var totals = {
      assets: n,
      decommissioned: assets.filter(function (a) { return key(a.status) === 'decommissioned'; }).length,
      with_issues: active.filter(function (r) { return r.issues > 0; }).length,
      high: active.filter(function (r) { return key(r.asset.criticality) === 'high'; }).length,
      high_with_issues: active.filter(function (r) { return r.issues > 0 && key(r.asset.criticality) === 'high'; }).length,
      completeness_avg: comp.length ? comp.reduce(function (x, y) { return x + y; }, 0) / comp.length : 0,
      verified_pct: pct(n - count.V1), owner_pct: pct(n - count.O1), criticality_pct: pct(n - count.C1),
      automatic_pct: pct(active.filter(function (r) { return auto.indexOf(key(r.asset.source)) >= 0; }).length),
      zones: zones.filter(function (z) { return !blank(z.name); }).length,
      conduits: crows.filter(function (c) { return c.active; }).length,
      conduits_with_issues: crows.filter(function (c) { return c.issues > 0; }).length,
      count: count
    };
    var action = active.filter(function (r) { return r.issues > 0; })
      .sort(function (x, y) { return x.crit_rank - y.crit_rank || x.index - y.index; });
    var zrows = zones.map(function (z) {
      var mine = active.filter(function (r) { return !blank(z.name) && key(r.asset.zone) === key(z.name); });
      return { zone: z, assets: mine.length, high: mine.filter(function (r) { return key(r.asset.criticality) === 'high'; }).length,
               with_issues: mine.filter(function (r) { return r.issues > 0; }).length };
    });
    return { settings: st, assets: rows, zones: zrows, conduits: crows, totals: totals, action: action };
  }
  function measure(res, name) {
    if (!name) return null;
    if (/_pct$/.test(name)) return res.totals[name];
    return name.replace(/^count_/, '').split('_').reduce(function (s, c) { return s + res.totals.count[c]; }, 0);
  }
  window.__oarEvaluate = function (reg) {
    var r = evaluate(reg);
    return { totals: r.totals, assets: r.assets.map(function (x) { return { codes: x.codes, active: x.active }; }),
             conduits: r.conduits.map(function (x) { return x.codes; }),
             zones: r.zones.map(function (x) { return [x.assets, x.high, x.with_issues]; }),
             action: r.action.map(function (x) { return x.index; }) };
  };

  // ------------------------------------------------------------ pcap2inventory
  function afterId(v) { var x = String(v || '').trim(); var i = x.indexOf(' '); return i > 0 ? x.slice(i + 1) : x; }
  function p2iAsset(row) {
    var role = (row.suggested_role || '').trim(), lv = (row.level || '').trim(), last = (row.last_seen || '').trim();
    var served = row.protocols_served || '', ports = [], m, re = /\((tcp|udp)\/(\d+)\)/g;
    while ((m = re.exec(served))) { var pt = m[2] + '/' + m[1]; if (ports.indexOf(pt) < 0) ports.push(pt); }
    return {
      id: (row.id || '').trim(), hostname: (row.name || '').trim() || (row.ip || '').trim(),
      role: K.p2i_roles[role] || 'Other', manufacturer: (row.mac_vendor || '').trim(), ip: (row.ip || '').trim(),
      mac: (row.mac || '').trim(),
      protocols: (row.protocols_served || '').trim() || (row.protocols_used || '').trim(),
      level: /^\d+(\.\d+)?$/.test(lv) ? Number(lv) : null, zone: afterId(row.suggested_zone),
      vlan: (row.vlans || '').trim(), ports: ports.join(', '),
      source: 'pcap2inventory', verified: /^\d{4}-\d{2}-\d{2}/.test(last) ? last.slice(0, 10) : null,
      notes: 'pcap2inventory: ' + role + ' (' + (row.confidence || '').trim() + ' confidence). ' + (row.role_meaning || '').trim()
    };
  }
  window.__oarP2i = p2iAsset;
  function p2iZone(row) {
    var lv = toLevel(row.level);
    return { name: (row.name || '').trim(), level_from: lv === 1 ? 0 : lv, level_to: lv,
             sis: 'No', purpose: (row.purpose || '').trim() };
  }
  function p2iConduit(row) {
    return { id: (row.id || '').trim(), zone_a: afterId(row.zone_a), zone_b: afterId(row.zone_b),
             protocols: (row.protocols || '').trim(), purpose: '', path: '', remote: '',
             notes: row.remote_access ? 'Remote access protocols seen: ' + row.remote_access : '' };
  }

  // ------------------------------------------------------------ CSV
  function parseCsv(text) {
    text = text.replace(/^\ufeff/, '');
    var rows = [], row = [], cur = '', q = false, i, ch;
    for (i = 0; i < text.length; i++) {
      ch = text[i];
      if (q) {
        if (ch === '"') { if (text[i + 1] === '"') { cur += '"'; i++; } else q = false; } else cur += ch;
      } else if (ch === '"') q = true;
      else if (ch === ',') { row.push(cur); cur = ''; }
      else if (ch === '\n' || ch === '\r') {
        if (ch === '\r' && text[i + 1] === '\n') i++;
        row.push(cur); rows.push(row); row = []; cur = '';
      } else cur += ch;
    }
    if (cur !== '' || row.length) { row.push(cur); rows.push(row); }
    return rows.filter(function (r) { return r.some(function (c) { return c !== ''; }); });
  }
  function csvObjects(text) {
    var rows = parseCsv(text);
    if (!rows.length) return { head: [], items: [] };
    var head = rows[0].map(function (h) { return h.trim(); });
    return { head: head, items: rows.slice(1).map(function (r) {
      var o = {}; head.forEach(function (h, i) { o[h] = r[i] != null ? r[i] : ''; }); return o;
    }) };
  }
  function headerKey(h) {
    var s = String(h || '').replace(/\s*\*$/, '').trim().toLowerCase();
    var hit = null;
    K.columns.forEach(function (c) { if (c.en.toLowerCase() === s || c.key === s) hit = c.key; });
    return hit;
  }
  function registerFromCsv(o) {
    return o.items.map(function (it) {
      var a = {};
      o.head.forEach(function (h) {
        var k = headerKey(h); if (!k) return;
        var v = String(it[h] || '').trim();
        if (v.charAt(0) === "'" && /^'[=+\-@]/.test(v)) v = v.slice(1);
        if (k === 'completeness') return;
        a[k] = v;
      });
      return a;
    }).filter(function (a) { return !blank(a.id) || !blank(a.hostname) || !blank(a.role); });
  }
  function toCsv(reg) {
    var cols = K.columns.filter(function (c) { return c.kind !== 'auto'; });
    var lines = [cols.map(function (c) { return c.en; })];
    reg.assets.forEach(function (a) {
      lines.push(cols.map(function (c) {
        var v = a[c.key];
        if (c.kind === 'date') v = toDay(v) != null ? dayIso(toDay(v)) : (v || '');
        if (c.key === 'level') v = toLevel(v) != null ? levelValue(toLevel(v)) : (v || '');
        v = str(v);
        if (/^[=+\-@]/.test(v)) v = "'" + v;
        return v;
      }));
    });
    return '\ufeff' + lines.map(function (r) {
      return r.map(function (v) { return /[",\r\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v; }).join(',');
    }).join('\r\n') + '\r\n';
  }

  // ------------------------------------------------------------ XLSX reader (zip + XML, no libraries)
  function readStream(stream) {
    var reader = stream.getReader(), chunks = [], len = 0;
    return (function pump() {
      return reader.read().then(function (r) {
        if (r.done) {
          var out = new Uint8Array(len), o = 0;
          chunks.forEach(function (c) { out.set(c, o); o += c.length; });
          return out;
        }
        chunks.push(r.value); len += r.value.length; return pump();
      });
    })();
  }
  function inflate(bytes) {
    if (typeof DecompressionStream === 'undefined') return Promise.reject(new Error('this browser cannot open .xlsx files; use a current Chrome, Edge, Firefox or Safari'));
    var src = new ReadableStream({ start: function (c) { c.enqueue(bytes); c.close(); } });
    return readStream(src.pipeThrough(new DecompressionStream('deflate-raw')));
  }
  function unzip(buf) {
    var dv = new DataView(buf), i = buf.byteLength - 22;
    while (i >= 0 && dv.getUint32(i, true) !== 0x06054b50) i--;
    if (i < 0) throw new Error('not a zip / xlsx file');
    var count = dv.getUint16(i + 10, true), off = dv.getUint32(i + 16, true), files = {};
    var dec = new TextDecoder('utf-8');
    for (var k = 0; k < count; k++) {
      if (dv.getUint32(off, true) !== 0x02014b50) throw new Error('damaged xlsx file');
      var method = dv.getUint16(off + 10, true), csize = dv.getUint32(off + 20, true);
      var nlen = dv.getUint16(off + 28, true), elen = dv.getUint16(off + 30, true), clen = dv.getUint16(off + 32, true);
      var lho = dv.getUint32(off + 42, true);
      files[dec.decode(new Uint8Array(buf, off + 46, nlen))] = { method: method, csize: csize, lho: lho };
      off += 46 + nlen + elen + clen;
    }
    return function read(fname) {
      var f = files[fname];
      if (!f) return Promise.resolve(null);
      var start = f.lho + 30 + dv.getUint16(f.lho + 26, true) + dv.getUint16(f.lho + 28, true);
      var data = new Uint8Array(buf, start, f.csize);
      var p = f.method === 0 ? Promise.resolve(data) : f.method === 8 ? inflate(data) : Promise.reject(new Error('unsupported compression'));
      return p.then(function (b) { return new DOMParser().parseFromString(dec.decode(b), 'application/xml'); });
    };
  }
  function els(node, tag) { return Array.prototype.slice.call(node.getElementsByTagNameNS('*', tag)); }
  function textOf(node) {
    return els(node, 't').filter(function (x) { return !(x.parentNode && x.parentNode.localName === 'rPh'); })
      .map(function (x) { return x.textContent; }).join('');
  }
  function readSheet(doc, shared) {
    var cells = {};
    els(doc, 'c').forEach(function (c) {
      var ref = c.getAttribute('r'), typ = c.getAttribute('t'), v = els(c, 'v')[0], val = null;
      if (c.getElementsByTagNameNS('*', 'f').length && typ !== 's' && typ !== 'inlineStr') return; // skip formulas
      if (typ === 's' && v) val = shared[Number(v.textContent)];
      else if (typ === 'inlineStr') val = textOf(c);
      else if (v) val = (typ === 'str' || typ === 'e' || typ === 'b') ? v.textContent : Number(v.textContent);
      if (val !== null && val !== '') cells[ref] = val;
    });
    return cells;
  }
  function colName(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
  function importXlsx(buf) {
    var read = unzip(buf), shared = [], rels = {}, sheets = {};
    return read('xl/sharedStrings.xml').then(function (doc) {
      if (doc) shared = els(doc, 'si').map(textOf);
      return read('xl/_rels/workbook.xml.rels');
    }).then(function (doc) {
      els(doc, 'Relationship').forEach(function (r) {
        var tg = r.getAttribute('Target');
        rels[r.getAttribute('Id')] = tg.charAt(0) === '/' ? tg.slice(1) : 'xl/' + tg;
      });
      return read('xl/workbook.xml');
    }).then(function (doc) {
      els(doc, 'sheet').forEach(function (s) {
        var rid = s.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || s.getAttribute('r:id');
        sheets[s.getAttribute('name')] = rels[rid];
      });
      if (!sheets['Asset Inventory']) throw new Error(t('xlsxNoAssets'));
      return Promise.all(['Asset Inventory', 'Zones', 'Conduits', 'Summary'].map(function (n) { return sheets[n] ? read(sheets[n]) : null; }));
    }).then(function (docs) {
      var a = readSheet(docs[0], shared), z = docs[1] ? readSheet(docs[1], shared) : {};
      var c = docs[2] ? readSheet(docs[2], shared) : {}, st = docs[3] ? readSheet(docs[3], shared) : {};
      // find columns by the English header in row 4
      var colOf = {};
      for (var ci = 0; ci < 60; ci++) { var k = headerKey(a[colName(ci) + '4']); if (k && k !== 'completeness' && !colOf[k]) colOf[k] = colName(ci); }
      var assets = [], emptyRun = 0;
      for (var r = 5; r < 5005 && emptyRun < 200; r++) {
        var o = {}, any = false;
        K.columns.forEach(function (col) {
          var cn = colOf[col.key]; if (!cn) return;
          var v = a[cn + r];
          if (v != null && v !== '') { any = true; o[col.key] = typeof v === 'string' ? v.trim() : v; }
        });
        if (!any) { emptyRun++; continue; }
        emptyRun = 0;
        if (typeof o.verified === 'number') o.verified = dayIso(toDay(o.verified));
        if (typeof o.backup_date === 'number') o.backup_date = dayIso(toDay(o.backup_date));
        assets.push(o);
      }
      function rowsOf(cells, keys, maxRows) {
        var out = [];
        for (var r = 5; r < 5 + maxRows; r++) {
          var o = {}, any = false;
          keys.forEach(function (k, i) { var v = cells[colName(i) + r]; if (v != null && v !== '') { any = true; o[k] = typeof v === 'string' ? v.trim() : v; } });
          if (any) out.push(o);
        }
        return out;
      }
      var zones = rowsOf(z, K.zone_columns.map(function (x) { return x.key; }), 100);
      var conduits = rowsOf(c, K.conduit_columns.map(function (x) { return x.key; }), 100);
      return { settings: { site: st.B5 || '', asof: typeof st.B6 === 'number' ? dayIso(toDay(st.B6)) : (st.B6 || ''),
                           review_days: st.B7, backup_days: st.B8 },
               assets: assets, zones: zones, conduits: conduits };
    });
  }
  window.__oarImportXlsx = importXlsx;

  function loadFiles(files) {
    var list = Array.prototype.slice.call(files);
    var x = list.filter(function (f) { return /\.xlsx$/i.test(f.name); })[0];
    if (x) {
      return readAs(x, 'buffer').then(importXlsx).then(function (reg) { show(reg, false); })
        .catch(function (e) { toast(t('failed', { e: e.message })); });
    }
    return Promise.all(list.map(function (f) { return readAs(f, 'text').then(function (txt) { return { name: f.name, o: csvObjects(txt) }; }); }))
      .then(function (parts) {
        var reg = { settings: {}, assets: [], zones: [], conduits: [] }, p2i = false, ok = false;
        parts.forEach(function (p) {
          var h = p.o.head;
          if (h.indexOf('suggested_role') >= 0) { reg.assets = reg.assets.concat(p.o.items.filter(function (r) { return (r.id || '').trim(); }).map(p2iAsset)); p2i = ok = true; }
          else if (h.indexOf('target_sl') >= 0 && h.indexOf('subnets') >= 0) { reg.zones = p.o.items.map(p2iZone); ok = true; }
          else if (h.indexOf('zone_a') >= 0 && h.indexOf('cleartext_admin') >= 0) { reg.conduits = p.o.items.map(p2iConduit); ok = true; }
          else if (h.some(function (x) { return headerKey(x) === 'id'; })) { reg.assets = reg.assets.concat(registerFromCsv(p.o)); ok = true; }
        });
        if (!ok) throw new Error(t('csvUnknown'));
        show(reg, p2i);
      }).catch(function (e) { toast(t('failed', { e: e.message })); });
  }
  function readAs(file, how) {
    return new Promise(function (resolve, reject) {
      var fr = new FileReader();
      fr.onload = function () { resolve(fr.result); };
      fr.onerror = function () { reject(new Error('read error')); };
      if (how === 'buffer') fr.readAsArrayBuffer(file); else fr.readAsText(file);
    });
  }

  // ------------------------------------------------------------ rendering
  function show(reg, fromP2i) {
    state.reg = reg; state.p2i = !!fromP2i; state.res = evaluate(reg);
    $('#empty').hidden = true; $('#app').hidden = false;
    renderAll();
    toast(t('loaded', { n: state.res.totals.assets }));
  }
  function crit(v) { return '<span class="crit-' + esc(str(v)) + '">' + esc(critName(v)) + '</span>'; }
  function critName(v) {
    if (blank(v)) return t('notRated');
    if (state.lang === 'ar') return CRIT_AR[key(v)] || str(v);
    return str(v);
  }
  function typeName(v) { return str(v); }
  function chip(code) {
    var c = LABEL[code];
    return '<span class="chip" title="' + esc(state.lang === 'ar' ? c.text_ar : c.text_en) + '">' + code + ' ' + esc(state.lang === 'ar' ? c.ar : c.en) + '</span>';
  }
  function levelName(l) {
    var it = K.levels.filter(function (x) { return x.level === l; })[0];
    return it ? (state.lang === 'ar' ? it.ar : it.value.replace(/^L[\d.]+ - /, '')) : '';
  }
  function bars(items, max) {
    return '<div class="bars">' + items.map(function (it) {
      var w1 = max ? (100 * it.hi / max) : 0, w2 = max ? (100 * (it.n - it.hi) / max) : 0;
      return '<div class="bar"><span>' + esc(it.label) + '</span><span class="track"><span class="fill hi" style="width:' + w1 +
        '%"></span><span class="fill' + (it.warn ? ' warn' : '') + '" style="width:' + w2 + '%"></span></span><span class="v">' + it.n + '</span></div>';
    }).join('') + '</div>';
  }
  function renderAll() {
    var L = state.lang;
    document.documentElement.lang = L; document.documentElement.dir = L === 'ar' ? 'rtl' : 'ltr';
    document.title = t('title');
    $('#lang').textContent = L === 'ar' ? 'English' : 'العربية';
    $$('[data-t]').forEach(function (el) { el.textContent = t(el.getAttribute('data-t')); });
    if (!state.res) return;
    var st = state.res.settings;
    $('#siteName').textContent = [st.organization, st.site].filter(Boolean).join(' · ') || t('title');
    $('#asOf').innerHTML = esc(t('asOf', { d: '\u0000' })).replace('\u0000', '<bdi dir="ltr">' + dayIso(st.asof) + '</bdi>');
    var n = $('#notice'); n.hidden = !state.p2i; n.textContent = state.p2i ? t('p2iNotice') : '';
    renderOverview(); renderDiagram(); renderFix(); renderAssets(); renderOtcc();
    labelTables();
    $$('.tabs button').forEach(function (b) { b.classList.toggle('on', b.dataset.tab === state.tab); });
    $$('.tab').forEach(function (s) { s.hidden = s.id !== 'tab-' + state.tab; });
  }
  function renderOverview() {
    var res = state.res, tt = res.totals, active = res.assets.filter(function (r) { return r.active; });
    function pc(x) { return Math.round(x * 100) + '%'; }
    var k = [[t('kAssets'), tt.assets], [t('kIssues'), tt.with_issues, tt.with_issues > 0], [t('kHigh'), tt.high],
      [t('kHighIssues'), tt.high_with_issues, tt.high_with_issues > 0], [t('kComplete'), pc(tt.completeness_avg)],
      [t('kVerified'), pc(tt.verified_pct)], [t('kZones'), tt.zones], [t('kConduits'), tt.conduits_with_issues, tt.conduits_with_issues > 0]];
    var html = '<div class="kpis">' + k.map(function (x) {
      return '<div class="kpi' + (x[2] ? ' bad' : '') + '"><div class="n">' + x[1] + '</div><div class="l">' + esc(x[0]) + '</div></div>';
    }).join('') + '</div>';
    var lv = K.levels.map(function (l) {
      var mine = active.filter(function (r) { return toLevel(r.asset.level) === l.level; });
      return { label: levelLabel(l.level) + ' · ' + levelName(l.level), n: mine.length,
               hi: mine.filter(function (r) { return key(r.asset.criticality) === 'high'; }).length };
    }).reverse();
    var nol = active.filter(function (r) { return toLevel(r.asset.level) == null; });
    if (nol.length) lv.push({ label: t('noLevel'), n: nol.length, hi: nol.filter(function (r) { return key(r.asset.criticality) === 'high'; }).length });
    var max = Math.max.apply(null, lv.map(function (x) { return x.n; }).concat([1]));
    var cr = K.lists.criticality.concat(['']).map(function (c) {
      var mine = active.filter(function (r) { return key(r.asset.criticality) === key(c); });
      return { label: critName(c), n: mine.length, hi: c === 'High' ? mine.length : 0 };
    });
    var maxc = Math.max.apply(null, cr.map(function (x) { return x.n; }).concat([1]));
    html += '<div class="grid2"><div class="card"><h3>' + esc(t('byLevel')) + '</h3>' + bars(lv, max) +
      '<div class="legend"><span><i style="background:#1f3864"></i>' + esc(t('high')) + '</span><span><i style="background:#8ea9db"></i>' + esc(t('all')) + '</span></div></div>' +
      '<div class="card"><h3>' + esc(t('byCrit')) + '</h3>' + bars(cr, maxc) + '</div></div>';
    html += '<div class="card"><h3>' + esc(t('checksTitle')) + '</h3><p class="muted">' + esc(t('checksHelp')) + '</p><div class="checklist">' +
      K.checks.concat(K.conduit_checks).map(function (c) {
        var v = tt.count[c.code];
        return '<div class="check' + (v ? '' : ' zero') + '"><span class="code">' + c.code + '</span><div><strong>' +
          esc(state.lang === 'ar' ? c.ar : c.en) + '</strong><small>' + esc(state.lang === 'ar' ? c.text_ar : c.text_en) +
          '</small><small>OTCC ' + esc(c.otcc.join(', ')) + '</small></div><span class="count' + (v ? ' has' : '') + '">' + v + '</span></div>';
      }).join('') + '</div></div>';
    $('#tab-overview').innerHTML = html;
  }
  function renderFix() {
    var rows = state.res.action;
    var html = '<div class="card"><h2>' + esc(t('fixTitle')) + '</h2><p class="muted">' + esc(t('fixHelp')) + '</p>';
    if (!rows.length && !state.res.conduits.some(function (c) { return c.issues; })) html += '<p>' + esc(t('noIssues')) + '</p>';
    else {
      html += '<div class="tablewrap"><table><thead><tr><th>#</th><th>' + [t('id'), t('name'), t('type'), t('zone'), t('crit'), t('issues'), t('owner')].map(esc).join('</th><th>') +
        '</th></tr></thead><tbody>' + rows.map(function (r, i) {
          var a = r.asset;
          return '<tr><td>' + (i + 1) + '</td><td>' + esc(a.id) + '</td><td>' + esc(a.hostname) + '</td><td>' + esc(typeName(a.role)) + '</td><td>' + esc(a.zone) +
            '</td><td>' + crit(a.criticality) + '</td><td>' + r.codes.map(chip).join('') + '</td><td>' + esc(a.owner) + '</td></tr>';
        }).join('') + '</tbody></table></div>';
      var cs = state.res.conduits.filter(function (c) { return c.issues; });
      if (cs.length) {
        html += '<h3 style="margin-top:16px">' + esc(t('conduitsTitle')) + '</h3><div class="tablewrap"><table><thead><tr><th>ID</th><th>' +
          [t('from'), t('to'), t('protocols'), t('issues')].map(esc).join('</th><th>') + '</th></tr></thead><tbody>' + cs.map(function (c) {
            return '<tr><td>' + esc(c.conduit.id) + '</td><td>' + esc(c.conduit.zone_a) + '</td><td>' + esc(c.conduit.zone_b) + '</td><td>' +
              esc(c.conduit.protocols) + '</td><td>' + c.codes.map(chip).join('') + '</td></tr>';
          }).join('') + '</tbody></table></div>';
      }
    }
    $('#tab-fix').innerHTML = html + '</div>';
  }
  function renderAssets() {
    var q = state.q.toLowerCase(), all = state.res.assets.filter(function (r) { return !(blank(r.asset.id) && blank(r.asset.hostname) && blank(r.asset.role)); });
    var rows = all.filter(function (r) {
      if (state.only && !r.issues) return false;
      if (!q) return true;
      var a = r.asset;
      return [a.id, a.hostname, a.role, a.zone, a.manufacturer, a.model, a.ip, a.owner, a.location, a.notes].some(function (v) { return str(v).toLowerCase().indexOf(q) >= 0; });
    });
    var html = '<div class="filters"><input type="search" id="q" placeholder="' + esc(t('search')) + '" value="' + esc(state.q) + '">' +
      '<label><input type="checkbox" id="only"' + (state.only ? ' checked' : '') + '> ' + esc(t('onlyIssues')) + '</label><span class="muted">' +
      esc(t('shown', { n: rows.length, m: all.length })) + '</span></div>';
    html += '<div class="tablewrap"><table><thead><tr><th>' + [t('id'), t('name'), t('type'), t('level'), t('zone'), t('crit'), t('owner'), t('issues')].map(esc).join('</th><th>') +
      '</th></tr></thead><tbody>' + rows.map(function (r) {
        var a = r.asset;
        var res = r.active ? (r.codes.length ? r.codes.map(chip).join('') : '<span class="chip ok">OK</span>') : '<span class="muted">' + esc(t('decom')) + '</span>';
        return '<tr><td>' + esc(a.id) + '</td><td>' + esc(a.hostname) + '<br><small class="muted">' + esc([a.manufacturer, a.model].filter(Boolean).join(' ')) + '</small></td><td>' + esc(typeName(a.role)) +
          '</td><td>' + esc(levelLabel(toLevel(a.level))) + '</td><td>' + esc(a.zone) + '</td><td>' + crit(a.criticality) + '</td><td>' + esc(a.owner) + '</td><td>' + res + '</td></tr>';
      }).join('') + '</tbody></table></div>';
    $('#tab-assets').innerHTML = html;
    $('#q').addEventListener('input', function (e) { state.q = e.target.value; var pos = e.target.selectionStart; renderAssets(); labelTables(); var el = $('#q'); el.focus(); el.setSelectionRange(pos, pos); });
    $('#only').addEventListener('change', function (e) { state.only = e.target.checked; renderAssets(); labelTables(); });
  }
  function renderOtcc() {
    var res = state.res;
    var html = '<div class="card"><h2>' + esc(t('tOtcc')) + '</h2><p class="muted">' + esc(t('otccHelp')) + '</p><div class="tablewrap"><table><thead><tr><th>' +
      [t('control'), t('summary'), t('how'), t('indicator')].map(esc).join('</th><th>') + '</th></tr></thead><tbody>';
    html += K.otcc_links.map(function (l) {
      var c = K.otcc[l.id], m = measure(res, l.measure), ind;
      if (l.measure && /_pct$/.test(l.measure)) ind = '<span class="pct">' + Math.round(m * 100) + '%</span>';
      else if (l.measure) ind = '<span class="pct" style="color:' + (m ? '#b42318' : '#006c35') + '">' + m + '</span> <small class="muted">' + esc(t('countGood')) + '</small>';
      else ind = t('none');
      return '<tr><td class="otccid">' + esc(l.id) + '</td><td>' + esc(state.lang === 'ar' ? c.ar : c.t) + '<br><small class="muted">L' + c.lv.join(', ') +
        '</small></td><td>' + esc(state.lang === 'ar' ? l.how_ar : l.how_en) + '</td><td>' + ind + '</td></tr>';
    }).join('');
    $('#tab-otcc').innerHTML = html + '</tbody></table></div></div>';
  }

  function labelTables() { // phone layout: each cell shows its column name (see .tablewrap CSS)
    $$('.tablewrap table').forEach(function (tb) {
      var heads = Array.prototype.map.call(tb.querySelectorAll('thead th'), function (th) { return th.textContent; });
      Array.prototype.forEach.call(tb.querySelectorAll('tbody tr'), function (tr) {
        Array.prototype.forEach.call(tr.children, function (td, i) { td.setAttribute('data-label', heads[i] || ''); });
      });
    });
  }

  // ------------------------------------------------------------ diagram
  function renderDiagram() {
    var res = state.res, zr = res.zones.filter(function (z) { return !blank(z.zone.name); });
    var bands = [5, 4, 3.5, 3, 2, 1, 0], BH = 74, LW = 150, ZW = 170, GAP = 18, TOP = 10;
    var placed = [], slots = [];
    zr.forEach(function (z) {
      var f = toLevel(z.zone.level_from), to = toLevel(z.zone.level_to);
      if (f == null && to == null) return;
      if (f == null) f = to; if (to == null) to = f;
      var lo = Math.min(f, to), hi = Math.max(f, to);
      var i1 = bands.indexOf(hi), i2 = bands.indexOf(lo);
      if (i1 < 0 || i2 < 0) return;
      var s = 0;
      while (slots[s] && slots[s].some(function (p) { return !(i2 < p[0] || i1 > p[1]); })) s++;
      (slots[s] = slots[s] || []).push([i1, i2]);
      placed.push({ z: z, i1: i1, i2: i2, slot: s });
    });
    var nSlots = Math.max(slots.length, 1), W = LW + nSlots * (ZW + GAP) + GAP, H = TOP + bands.length * BH + 10;
    var pos = {};
    var svg = ['<svg viewBox="0 0 ' + W + ' ' + H + '" width="' + W + '" height="' + H + '" xmlns="http://www.w3.org/2000/svg" role="img" aria-label="' + esc(t('tDiagram')) + '" font-family="Tahoma, Arial, sans-serif">'];
    bands.forEach(function (b, i) {
      var y = TOP + i * BH;
      svg.push('<rect x="0" y="' + y + '" width="' + W + '" height="' + BH + '" fill="' + (b === 3.5 ? '#fff7e6' : (i % 2 ? '#f6f8fc' : '#ffffff')) + '"/>');
      svg.push('<line x1="0" x2="' + W + '" y1="' + y + '" y2="' + y + '" stroke="#dde3ee"/>');
      svg.push('<text x="10" y="' + (y + 28) + '" font-size="15" font-weight="700" fill="#1f3864">L' + levelLabel(b) + '</text>');
      svg.push('<text x="10" y="' + (y + 48) + '" font-size="11" fill="#5d6779">' + esc(levelName(b)) + '</text>');
    });
    placed.forEach(function (p) {
      var x = LW + GAP + p.slot * (ZW + GAP), y = TOP + p.i1 * BH + 8, h = (p.i2 - p.i1 + 1) * BH - 16;
      pos[key(p.z.zone.name)] = { x: x, y: y, w: ZW, h: h };
    });
    res.conduits.forEach(function (c) {
      var a = pos[key(c.conduit.zone_a)], b = pos[key(c.conduit.zone_b)];
      if (!a || !b) return;
      var ax = a.x + a.w / 2, ay = a.y + a.h / 2, bx = b.x + b.w / 2, by = b.y + b.h / 2;
      var mx = (ax + bx) / 2 + (ax === bx ? 60 : 0), my = (ay + by) / 2;
      var bad = c.issues > 0, tip = esc(c.conduit.id + ': ' + (c.conduit.protocols || '') + (bad ? ' · ' + c.codes.join(', ') : ''));
      svg.push('<path d="M' + ax + ' ' + ay + ' Q ' + mx + ' ' + my + ' ' + bx + ' ' + by + '" fill="none" stroke="' + (bad ? '#b42318' : '#7f8ea8') +
        '" stroke-width="' + (bad ? 3 : 2) + '"' + (bad ? ' stroke-dasharray="7 4"' : '') + '><title>' + tip + '</title></path>');
    });
    placed.forEach(function (p) {
      var q = pos[key(p.z.zone.name)], z = p.z, sis = key(z.zone.sis) === 'yes';
      var tip = esc((z.zone.name || '') + ' · ' + t('assetsCount', { n: z.assets }) + (z.zone.purpose ? ' · ' + z.zone.purpose : ''));
      svg.push('<g><title>' + tip + '</title><rect x="' + q.x + '" y="' + q.y + '" width="' + q.w + '" height="' + q.h + '" rx="10" fill="' + (sis ? '#fdecea' : '#eaf0fa') +
        '" stroke="' + (sis ? '#b42318' : '#1f3864') + '" stroke-width="1.5"/>');
      var nm = str(z.zone.name); if (nm.length > 22) nm = nm.slice(0, 21) + '…';
      svg.push('<text x="' + (q.x + 10) + '" y="' + (q.y + 20) + '" font-size="13" font-weight="700" fill="#1f3864">' + esc(nm) + '</text>');
      svg.push('<text x="' + (q.x + 10) + '" y="' + (q.y + 37) + '" font-size="12" fill="#1b2333">' + (sis ? 'SIS' : '') + '</text>');
      svg.push('<text x="' + (q.x + 10) + '" y="' + (q.y + 54) + '" font-size="11" fill="#5d6779">' + esc(t('assetsCount', { n: z.assets })) + '</text>');
      if (z.with_issues) {
        svg.push('<circle cx="' + (q.x + q.w - 16) + '" cy="' + (q.y + 16) + '" r="11" fill="#b42318"/><text x="' + (q.x + q.w - 16) + '" y="' + (q.y + 20) +
          '" font-size="11" font-weight="700" fill="#fff" text-anchor="middle">' + z.with_issues + '</text>');
      }
      svg.push('</g>');
    });
    svg.push('</svg>');
    var html = '<div class="card"><h2>' + esc(t('tDiagram')) + '</h2><p class="muted">' + esc(t('diagramHelp')) + '</p><div class="diagram">' + svg.join('') + '</div></div>';
    html += '<div class="grid2"><div class="card"><h3>' + esc(t('zonesTitle')) + '</h3><div class="tablewrap"><table class="zone-list"><thead><tr><th>' +
      [t('zone'), t('level'), t('assetsN')].map(esc).join('</th><th>') + '</th></tr></thead><tbody>' + zr.map(function (z) {
        var f = levelLabel(toLevel(z.zone.level_from)), to = levelLabel(toLevel(z.zone.level_to));
        return '<tr><td>' + esc(z.zone.name) + '</td><td>' + esc(f === to ? f : f + '–' + to) + '</td><td>' + z.assets +
          (z.with_issues ? ' <span class="chip">' + z.with_issues + '</span>' : '') + '</td></tr>';
      }).join('') + '</tbody></table></div></div>';
    html += '<div class="card"><h3>' + esc(t('conduitsTitle')) + '</h3><div class="tablewrap"><table><thead><tr><th>ID</th><th>' +
      [t('from'), t('to'), t('path'), t('issues')].map(esc).join('</th><th>') + '</th></tr></thead><tbody>' + res.conduits.filter(function (c) { return c.active; }).map(function (c) {
        return '<tr><td>' + esc(c.conduit.id) + '</td><td>' + esc(c.conduit.zone_a) + '</td><td>' + esc(c.conduit.zone_b) + '</td><td>' + esc(c.conduit.path) + '</td><td>' +
          (c.codes.length ? c.codes.map(chip).join('') : '<span class="chip ok">OK</span>') + '</td></tr>';
      }).join('') + '</tbody></table></div></div></div>';
    $('#tab-diagram').innerHTML = html;
  }

  // ------------------------------------------------------------ events
  $('#lang').addEventListener('click', function () {
    state.lang = state.lang === 'ar' ? 'en' : 'ar';
    try { localStorage.setItem('oarLang', state.lang); } catch (e) { /* storage off */ }
    renderAll();
  });
  $$('.tabs button').forEach(function (b) { b.addEventListener('click', function () { state.tab = b.dataset.tab; renderAll(); }); });
  $('#file').addEventListener('change', function (e) { if (e.target.files.length) loadFiles(e.target.files); e.target.value = ''; });
  $('#exWater').addEventListener('click', function () { show(JSON.parse(JSON.stringify(K.examples['water-plant'])), false); });
  $('#exFactory').addEventListener('click', function () { show(JSON.parse(JSON.stringify(K.examples.factory)), false); });
  $('#print').addEventListener('click', function () { window.print(); });
  $('#csv').addEventListener('click', function () {
    var blob = new Blob([toCsv(state.reg)], { type: 'text/csv;charset=utf-8' });
    var a = document.createElement('a'); a.href = URL.createObjectURL(blob); a.download = 'ot-asset-inventory-assets.csv';
    document.body.appendChild(a); a.click(); setTimeout(function () { URL.revokeObjectURL(a.href); a.remove(); }, 500);
  });
  window.__oarShow = function (name, lang, tab) {
    if (lang) state.lang = lang; if (tab) state.tab = tab;
    show(JSON.parse(JSON.stringify(K.examples[name])), false);
  };
  var hash = /example=(water-plant|factory)/.exec(location.hash || '');
  renderAll();
  if (hash) show(JSON.parse(JSON.stringify(K.examples[hash[1]])), false);
})();
