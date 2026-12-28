/*
 * formula.js — محرك معادلات إكسل (JavaScript خالص، بلا مكتبات)
 * يعمل في المتصفح (window.FormulaEngine) وفي Node (module.exports).
 *
 * الواجهة:
 *   var engine = FormulaEngine.createEngine(getCell, opts);
 *   engine.evaluate(formula, sheetName, row, col)  -> قيمة أو {error:'#REF!'}
 *   engine.clearCache()        إبطال كاش النطاقات وفهارس SUMIFS (بعد أي تعديل بيانات)
 *   engine.clearCache(true)    إبطال كل شيء بما فيه كاش AST
 *   engine.parse(formula)      AST (للفحص) — يرمي {error} عند خطأ صياغة
 *   engine._stats()            عدّادات الكاش (للاختبارات/التشخيص)
 *
 * getCell(sheetName, row1based, col1based) يعيد قيمة الخلية الخام/المحسوبة:
 *   رقم | نص | true/false | null (خلية فارغة) | '' (نص فارغ، كقيمة ="" في إكسل)
 *   | {error:'#REF!'} لأي خطأ إكسل.
 *   ملاحظة: null و'' مختلفان: COUNTA تعدّ '' ولا تعدّ null (كدلالة إكسل)،
 *   وISBLANK('') = FALSE. على المستدعي تمرير null للخلايا الفارغة فعلاً.
 *
 * opts:
 *   sheetNames : مصفوفة أسماء الأوراق (اختياري) — مرجع لورقة غير موجودة = #REF!
 *                ويُمرَّر الاسم الرسمي (بأحرفه الأصلية) إلى getCell.
 *   isRowHidden(sheet,row) -> bool : لSUBTOTAL بالأكواد 101-111.
 *   getRange(sheet,r1,c1,r2,c2) -> مصفوفة صفوف [[...],...] (اختياري، مسار سريع
 *                لقراءة النطاقات بدل getCell لكل خلية).
 *   names      : {اسم: قيمة | '=معادلة' | {sheet,row,col}} أسماء معرّفة.
 *   now        : دالة تعيد Date (لTODAY/NOW، للاختبار).
 *   maxDepth   : حد عمق التقييم/التكرار عبر getCell (افتراضي 1000) — حماية دائرية.
 *   maxRow/maxCol : حدود النطاقات الكاملة A:A و1:1 (افتراضي حدود إكسل).
 *   cacheRanges:false لتعطيل كاش النطاقات والفهارس كلياً.
 *   astCacheSize / rangeCacheCells / indexCacheSize / indexThreshold : حدود الكاش.
 *
 * الكاش والأداء:
 *   - AST مترجم مخزّن حسب نص الصيغة (FIFO بحدّ).
 *   - مصفوفات النطاقات المقروءة مخزّنة حتى clearCache() — على المستدعي
 *     استدعاء clearCache() بعد تعديل البيانات أو بين جولات حساب تتغيّر فيها
 *     القيم التي يعيدها getCell. مراجع الخلية الواحدة لا تُخزّن.
 *   - SUMIFS/SUMIF/COUNTIF/COUNTIFS/AVERAGEIFS: عند تكرار نفس نطاق الجمع
 *     ونطاقات المعايير بمعايير مساواة بسيطة (بلا عوامل >= إلخ وبلا بطاقات)،
 *     يُبنى فهرس Map من مفتاح مركّب لقيم صفوف المعايير إلى [المجموع، العدد]
 *     ويُعاد استعماله مهما تغيّرت قيم المعايير. المعايير ذات العوامل/البطاقات
 *     تُقيَّم بالمسح المباشر على المصفوفات المخزّنة.
 *
 * دلالات مقصودة/حدود:
 *   - '' في حساب رقمي = 0 (تسامح مقصود)، والنص الرقمي يتحوّل.
 *   - نتيجة فارغة (مرجع لخلية فارغة) تعيد 0 كإكسل؛ INDEX/VLOOKUP لخلية
 *     فارغة يعيدان 0 أيضاً.
 *   - المقارنة: رقم < نص < منطقي، النص بلا حساسية لحالة الأحرف.
 *   - AND/OR تجميعيتان على المصفوفات (كدلالة إكسل الكلاسيكية)، وIF
 *     المصفوفية داخل SMALL مدعومة ببثّ المصفوفات.
 *   - لا مراجع منظّمة Table[Col]، لا نطاقات ثلاثية الأبعاد Sheet1:Sheet3!A1،
 *     لا تقاطع بمسافة ولا اتحاد بفاصلة بين النطاقات.
 *   - SUBTOTAL لا تستطيع استبعاد SUBTOTAL متداخلة داخل النطاق (القيم فقط متاحة).
 *   - TEXT: تنسيقات رقمية/تاريخ/وقت شائعة فقط؛ أسماء الشهور المختصرة إنجليزية
 *     ما لم تُمرَّر opts.monthNames (مصفوفة 12 اسماً).
 */
(function (root, factory) {
  if (typeof module !== 'undefined' && module.exports) module.exports = factory();
  else root.FormulaEngine = factory();
})(typeof self !== 'undefined' ? self : typeof globalThis !== 'undefined' ? globalThis : this, function () {
  'use strict';

  var VERSION = '1.0.0';
  var MAX_ROW = 1048576, MAX_COL = 16384;

  function XErr(code) { this.error = code; }
  function fail(code) { throw new XErr(code); }
  function isErr(v) {
    return v !== null && typeof v === 'object' && !v.__arr &&
      typeof v.error === 'string' && v.error.charAt(0) === '#';
  }
  function isArr(v) { return v !== null && typeof v === 'object' && v.__arr === 1; }

  function colToNum(s) {
    var n = 0;
    for (var i = 0; i < s.length; i++) n = n * 26 + (s.toUpperCase().charCodeAt(i) - 64);
    return n;
  }
  function numToCol(n) {
    var s = '';
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = (n - 1 - m) / 26; }
    return s;
  }

  /* ---------- التواريخ: رقم تسلسلي إكسل ---------- */
  var EPOCH = Date.UTC(1899, 11, 30);
  function dateToSerial(y, m, d) {
    var ms = Date.UTC(y, m - 1, d);
    var serial = Math.round((ms - EPOCH) / 86400000);
    if (ms < Date.UTC(1900, 2, 1)) serial -= 1; // خطأ السنة الكبيسة 1900 في إكسل
    return serial;
  }
  function serialToDate(serial) {
    var days = Math.floor(serial);
    var frac = serial - days;
    var adj = days < 60 ? days + 1 : days; // 60 = 29/02/1900 الوهمي -> يعرض 28/02
    var dt = new Date(EPOCH + adj * 86400000);
    return {
      y: dt.getUTCFullYear(), m: dt.getUTCMonth() + 1, d: dt.getUTCDate(),
      hh: Math.floor(frac * 24), mm: Math.floor(frac * 1440) % 60,
      ss: Math.floor(frac * 86400) % 60, frac: frac
    };
  }
  // يقبل dd/mm/yyyy وdd-mm-yyyy وdd.mm.yyyy وyyyy-mm-dd (يوم أولاً افتراضياً)
  function parseDateString(s) {
    if (typeof s !== 'string') return null;
    s = s.trim();
    var m = /^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})$/.exec(s);
    if (m) return validSerial(+m[1], +m[2], +m[3]);
    m = /^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})$/.exec(s);
    if (!m) return null;
    var a = +m[1], b = +m[2], y = +m[3];
    if (y < 100) y += (y <= 29 ? 2000 : 1900);
    var d = a, mo = b;
    if (a <= 12 && b > 12) { mo = a; d = b; } // mm/dd/yyyy واضح
    return validSerial(y, mo, d);
  }
  function validSerial(y, m, d) {
    if (m < 1 || m > 12 || d < 1 || d > 31 || y < 1900 || y > 9999) return null;
    var dt = new Date(Date.UTC(y, m - 1, d));
    if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== m - 1 || dt.getUTCDate() !== d) return null;
    return dateToSerial(y, m, d);
  }
  function parseTimeString(s) {
    var m = /^(\d{1,2}):(\d{2})(?::(\d{2}))?\s*([AaPp][Mm])?$/.exec(String(s).trim());
    if (!m) return null;
    var h = +m[1], mi = +m[2], se = m[3] ? +m[3] : 0;
    if (m[4]) { var pm = m[4].toLowerCase() === 'pm'; if (pm && h < 12) h += 12; if (!pm && h === 12) h = 0; }
    if (h > 24 || mi > 59 || se > 59) return null;
    return (h * 3600 + mi * 60 + se) / 86400;
  }

  /* ---------- تحويلات القيم ---------- */
  // نص رقمي -> رقم أو null. يعالج % والفواصل والمسافات والأقواس السالبة والتواريخ.
  function parseNumberString(s) {
    if (typeof s !== 'string') return null;
    var t = s.replace(/[\s  ]/g, '');
    if (t === '') return null;
    var pct = false;
    if (t.charAt(t.length - 1) === '%') { pct = true; t = t.slice(0, -1); }
    var neg = false;
    if (/^\(.*\)$/.test(t)) { neg = true; t = t.slice(1, -1); }
    if (t.charAt(t.length - 1) === '-') { neg = true; t = t.slice(0, -1); }
    // إزالة رموز عملة شائعة في الطرفين
    t = t.replace(/^[€$£¥]/, '').replace(/[€$£¥]$/, '');
    var hasDot = t.indexOf('.') >= 0, hasComma = t.indexOf(',') >= 0;
    if (hasDot && hasComma) {
      if (t.lastIndexOf(',') > t.lastIndexOf('.')) t = t.replace(/\./g, '').replace(',', '.');
      else t = t.replace(/,/g, '');
    } else if (hasComma) {
      if (/^[+-]?\d{1,3}(,\d{3})+$/.test(t)) t = t.replace(/,/g, '');
      else t = t.replace(',', '.');
    }
    if (!/^[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?$/.test(t)) {
      var ds = parseDateString(s.trim());
      if (ds !== null && !pct) return ds;
      var ts = parseTimeString(s.trim());
      if (ts !== null && !pct) return ts;
      return null;
    }
    var n = parseFloat(t);
    if (neg) n = -Math.abs(n);
    if (pct) n /= 100;
    return n;
  }

  function toNumber(v) {
    if (typeof v === 'number') return v;
    if (typeof v === 'boolean') return v ? 1 : 0;
    if (v === null || v === undefined || v === '') return 0;
    if (isErr(v)) fail(v.error);
    if (typeof v === 'string') {
      var n = parseNumberString(v);
      if (n === null) fail('#VALUE!');
      return n;
    }
    fail('#VALUE!');
  }
  function numToText(n) {
    if (!isFinite(n)) fail('#NUM!');
    if (n === 0) return '0';
    var s = String(Math.round(n * 1e12) / 1e12);
    if (s.indexOf('e') >= 0 || s.indexOf('E') >= 0) {
      s = n.toPrecision(15).replace(/\.?0+(e[+-]?\d+)$/i, '$1');
    }
    return s;
  }
  function toText(v) {
    if (typeof v === 'string') return v;
    if (typeof v === 'number') return numToText(v);
    if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE';
    if (v === null || v === undefined) return '';
    if (isErr(v)) fail(v.error);
    fail('#VALUE!');
  }
  function toBool(v) {
    if (typeof v === 'boolean') return v;
    if (typeof v === 'number') return v !== 0;
    if (v === null || v === undefined || v === '') return false;
    if (isErr(v)) fail(v.error);
    if (typeof v === 'string') {
      var t = v.trim().toUpperCase();
      if (t === 'TRUE') return true;
      if (t === 'FALSE') return false;
    }
    fail('#VALUE!');
  }
  // فك مصفوفة إلى قيمة مفردة مع تقاطع ضمني (implicit intersection) إن أمكن
  function scalar(v, ctx) {
    if (!isArr(v)) {
      if (isErr(v)) fail(v.error);
      return v === undefined ? null : v;
    }
    if (v.rows === 1 && v.cols === 1) {
      var c = v.data[0];
      if (isErr(c)) fail(c.error);
      return c === undefined ? null : c;
    }
    if (v.isRange && ctx) {
      if (v.cols === 1 && ctx.row >= v.r1 && ctx.row <= v.r2) return scalarCell(v.data[ctx.row - v.r1]);
      if (v.rows === 1 && ctx.col >= v.c1 && ctx.col <= v.c2) return scalarCell(v.data[ctx.col - v.c1]);
    }
    fail('#VALUE!');
  }
  function scalarCell(c) {
    if (isErr(c)) fail(c.error);
    return c === undefined ? null : c;
  }

  // مقارنة إكسل: رقم < نص < منطقي؛ الفارغ يأخذ نوع الطرف الآخر
  function typeRank(v) {
    if (typeof v === 'number') return 0;
    if (typeof v === 'string') return 1;
    return 2; // boolean
  }
  function compareValues(a, b) {
    if (isErr(a)) fail(a.error);
    if (isErr(b)) fail(b.error);
    var aBlank = a === null || a === undefined;
    var bBlank = b === null || b === undefined;
    if (aBlank && bBlank) return 0;
    if (aBlank) a = typeof b === 'number' ? 0 : typeof b === 'boolean' ? false : '';
    if (bBlank) b = typeof a === 'number' ? 0 : typeof a === 'boolean' ? false : '';
    var ra = typeRank(a), rb = typeRank(b);
    if (ra !== rb) return ra < rb ? -1 : 1;
    if (typeof a === 'number') return a < b ? -1 : a > b ? 1 : 0;
    if (typeof a === 'boolean') return a === b ? 0 : a ? 1 : -1;
    var sa = a.toLowerCase(), sb = b.toLowerCase();
    return sa < sb ? -1 : sa > sb ? 1 : 0;
  }
  // مساواة صارمة النوع (VLOOKUP/MATCH الدقيق): النص بلا حساسية حالة، مع بطاقات اختيارية
  function exactEqual(cell, lookup, wildcards) {
    if (isErr(cell)) return false;
    if (lookup === null || lookup === undefined) return cell === null || cell === undefined || cell === '';
    if (cell === null || cell === undefined) return lookup === '';
    if (typeof lookup === 'string' && typeof cell === 'string') {
      if (wildcards && hasWildcard(lookup)) return wildcardRegex(lookup).test(cell);
      return cell.toLowerCase() === lookup.toLowerCase();
    }
    if (typeof lookup !== typeof cell) return false;
    return cell === lookup;
  }

  /* ---------- معايير SUMIFS/COUNTIF ---------- */
  function hasWildcard(s) { return /(^|[^~])[*?]/.test(s); }
  var regexCache = new Map();
  function wildcardRegex(pattern) {
    var re = regexCache.get(pattern);
    if (re) return re;
    var out = '^';
    for (var i = 0; i < pattern.length; i++) {
      var ch = pattern.charAt(i);
      if (ch === '~' && i + 1 < pattern.length && '*?~'.indexOf(pattern.charAt(i + 1)) >= 0) {
        out += escapeRe(pattern.charAt(++i));
      } else if (ch === '*') out += '[\\s\\S]*';
      else if (ch === '?') out += '[\\s\\S]';
      else out += escapeRe(ch);
    }
    re = new RegExp(out + '$', 'i');
    if (regexCache.size > 2000) regexCache.clear();
    regexCache.set(pattern, re);
    return re;
  }
  function escapeRe(ch) { return /[.*+?^${}()|[\]\\]/.test(ch) ? '\\' + ch : ch; }

  // تحليل معيار: {kind:'blank'|'nonblank'|'cmp'|'eq', op, operand, simple, key}
  // simple=true يعني مساواة بسيطة قابلة للفهرسة، وkey مفتاحها المركّب الجزئي.
  function parseCriteria(v) {
    if (isErr(v)) fail(v.error);
    if (v === null || v === undefined || v === '') {
      return { kind: 'blank', simple: true, key: 'z:' };
    }
    if (typeof v === 'number') return { kind: 'eq', operand: v, simple: true, key: 'n:' + v };
    if (typeof v === 'boolean') return { kind: 'eq', operand: v, simple: true, key: 'b:' + (v ? 1 : 0) };
    var s = String(v);
    var m = /^(>=|<=|<>|>|<|=)([\s\S]*)$/.exec(s);
    var op = null, rest = s;
    if (m && !(m[1] === '=' && m[2] === '' && s.length > 1 && false)) { op = m[1]; rest = m[2]; }
    if (op === '=' && rest === '') return { kind: 'blank', simple: true, key: 'z:' };
    if (op === '<>' && rest === '') return { kind: 'nonblank', simple: false };
    if (op === null || op === '=') {
      // مساواة: بطاقة؟ رقم؟ تاريخ؟ منطقي؟ نص؟
      if (hasWildcard(rest)) return { kind: 'eq', operand: rest, wildcard: true, simple: false };
      var key = simpleKeyOfString(rest);
      return { kind: 'eq', operand: operandOfString(rest), simple: true, key: key };
    }
    // عامل مقارنة
    var operand = operandOfString(rest);
    return { kind: 'cmp', op: op, operand: operand, wildcard: hasWildcard(rest), simple: false };
  }
  function operandOfString(s) {
    var t = s.trim();
    if (/^true$/i.test(t)) return true;
    if (/^false$/i.test(t)) return false;
    var n = parseNumberString(t);
    if (n !== null) return n;
    return s;
  }
  function simpleKeyOfString(s) {
    var t = s.trim();
    if (/^true$/i.test(t)) return 'b:1';
    if (/^false$/i.test(t)) return 'b:0';
    var n = parseNumberString(t);
    if (n !== null) return 'n:' + n;
    return 't:' + s.toLowerCase();
  }
  // مفتاح خلية في فهرس المساواة — يجب أن يطابق مفاتيح المعايير البسيطة
  function cellKey(v) {
    if (v === null || v === undefined || v === '') return 'z:';
    if (typeof v === 'number') return 'n:' + v;
    if (typeof v === 'boolean') return 'b:' + (v ? 1 : 0);
    if (isErr(v)) return 'e:' + v.error;
    return simpleKeyOfString(String(v));
  }
  function matchCriteria(cell, crit) {
    if (isErr(cell)) return false;
    var blank = cell === null || cell === undefined;
    if (crit.kind === 'blank') return blank || cell === '';
    if (crit.kind === 'nonblank') return !blank;
    var operand = crit.operand;
    if (crit.kind === 'eq') {
      if (crit.wildcard) {
        return typeof cell === 'string' && wildcardRegex(operand).test(cell);
      }
      return cellKey(cell) === crit.key;
    }
    // مقارنة بعامل: النوع مقيّد بنوع المعامل (رقمي يقارن رقمياً فقط إلخ)
    var cellVal;
    if (typeof operand === 'number') {
      if (typeof cell === 'number') cellVal = cell;
      else if (typeof cell === 'string' && cell !== '') {
        var n = parseNumberString(cell);
        if (n === null) return crit.op === '<>';
        cellVal = n;
      } else return crit.op === '<>' && !blank;
    } else if (typeof operand === 'boolean') {
      if (typeof cell !== 'boolean') return crit.op === '<>' && !blank;
      cellVal = cell;
    } else {
      if (typeof cell !== 'string') return crit.op === '<>' && !blank;
      if (crit.wildcard && crit.op === '<>') return !wildcardRegex(operand).test(cell);
      cellVal = cell;
    }
    var cmp = compareValues(cellVal, operand);
    switch (crit.op) {
      case '>': return cmp > 0;
      case '<': return cmp < 0;
      case '>=': return cmp >= 0;
      case '<=': return cmp <= 0;
      case '<>': return cmp !== 0;
    }
    return false;
  }

  /* ---------- المحلّل اللفظي ---------- */
  var CELL_RE = /^\$?([A-Za-z]{1,3})\$?(\d+)$/;
  var COL_RE = /^\$?([A-Za-z]{1,3})$/;
  var ROW_RE = /^\$(\d+)$/;

  function classifyRefWord(w, sheet, nextCh) {
    var m = CELL_RE.exec(w);
    if (m) {
      var col = colToNum(m[1]), row = parseInt(m[2], 10);
      if (col < 1 || col > MAX_COL || row < 1 || row > MAX_ROW) return { type: 'err', value: '#REF!' };
      return { type: 'ref', sheet: sheet, col: col, row: row };
    }
    m = COL_RE.exec(w);
    if (m && nextCh === ':') {
      var c = colToNum(m[1]);
      if (c < 1 || c > MAX_COL) return { type: 'err', value: '#REF!' };
      return { type: 'ref', sheet: sheet, col: c, row: null };
    }
    m = ROW_RE.exec(w);
    if (m) {
      var r = parseInt(m[1], 10);
      if (r < 1 || r > MAX_ROW) return { type: 'err', value: '#REF!' };
      return { type: 'ref', sheet: sheet, col: null, row: r };
    }
    return { type: 'name', value: w, sheet: sheet };
  }
  function isWordStart(ch) {
    return /[A-Za-z_\\$]/.test(ch) || ch.charCodeAt(0) >= 128;
  }
  function isWordChar(ch) {
    return /[A-Za-z0-9_.$\\?]/.test(ch) || ch.charCodeAt(0) >= 128;
  }

  function tokenize(s) {
    var tokens = [], i = 0, n = s.length;
    function scanWord() {
      var start = i;
      while (i < n && isWordChar(s.charAt(i))) i++;
      return s.slice(start, i);
    }
    // بعد اسم ورقة و! : مرجع أو خطأ أو اسم
    function scanAfterBang(sheet) {
      if (s.charAt(i) === '#') {
        var em = /^#[A-Za-z0-9_.\/]+[!?]?/.exec(s.slice(i));
        if (em) { i += em[0].length; return { type: 'err', value: normalizeError(em[0]) }; }
      }
      if (i < n && (isWordStart(s.charAt(i)) || /\d/.test(s.charAt(i)))) {
        var w = scanWord();
        if (/^\d+$/.test(w)) { // صف كامل 1:1 بعد ورقة
          var r = parseInt(w, 10);
          if (r < 1 || r > MAX_ROW) return { type: 'err', value: '#REF!' };
          return { type: 'ref', sheet: sheet, col: null, row: r };
        }
        return classifyRefWord(w, sheet, s.charAt(i));
      }
      return { type: 'err', value: '#REF!' };
    }
    while (i < n) {
      var ch = s.charAt(i);
      if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r') { i++; continue; }
      if (ch === '"') {
        i++;
        var str = '';
        while (i < n) {
          if (s.charAt(i) === '"') {
            if (s.charAt(i + 1) === '"') { str += '"'; i += 2; }
            else { i++; break; }
          } else str += s.charAt(i++);
        }
        tokens.push({ type: 'str', value: str });
        continue;
      }
      if (ch === "'") {
        i++;
        var name = '';
        while (i < n) {
          if (s.charAt(i) === "'") {
            if (s.charAt(i + 1) === "'") { name += "'"; i += 2; }
            else { i++; break; }
          } else name += s.charAt(i++);
        }
        if (s.charAt(i) === '!') { i++; tokens.push(scanAfterBang(name)); }
        else tokens.push({ type: 'name', value: name, sheet: null });
        continue;
      }
      if (ch === '#') {
        var em2 = /^#[A-Za-z0-9_.\/]+[!?]?/.exec(s.slice(i));
        if (em2) { i += em2[0].length; tokens.push({ type: 'err', value: normalizeError(em2[0]) }); continue; }
        fail('#NAME?');
      }
      if (/\d/.test(ch) || (ch === '.' && /\d/.test(s.charAt(i + 1)))) {
        var nm = /^(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?/.exec(s.slice(i));
        var txt = nm[0];
        var after = s.charAt(i + txt.length);
        var prevType = tokens.length ? tokens[tokens.length - 1].type : null;
        // صف كامل: 1:1 أو $1:$2 (الرقم الصحيح متبوعاً بـ: ثم رقم/$، أو بعد :)
        if (/^\d+$/.test(txt) && ((after === ':' && /[\d$]/.test(s.charAt(i + txt.length + 1))) || prevType === ':')) {
          i += txt.length;
          var rr = parseInt(txt, 10);
          if (rr < 1 || rr > MAX_ROW) tokens.push({ type: 'err', value: '#REF!' });
          else tokens.push({ type: 'ref', sheet: null, col: null, row: rr });
          continue;
        }
        i += txt.length;
        tokens.push({ type: 'num', value: parseFloat(txt) });
        continue;
      }
      if (isWordStart(ch)) {
        var w = scanWord();
        var next = s.charAt(i);
        if (next === '!') { i++; tokens.push(scanAfterBang(w)); continue; }
        if (next === '(') {
          var fn = w.replace(/^_xlfn\./i, '').toUpperCase();
          tokens.push({ type: 'func', value: fn });
          continue;
        }
        if (/^true$/i.test(w)) { tokens.push({ type: 'bool', value: true }); continue; }
        if (/^false$/i.test(w)) { tokens.push({ type: 'bool', value: false }); continue; }
        var prevT = tokens.length ? tokens[tokens.length - 1].type : null;
        tokens.push(classifyRefWord(w, null, prevT === ':' ? ':' : next));
        continue;
      }
      var two = s.substr(i, 2);
      if (two === '<=' || two === '>=' || two === '<>') {
        tokens.push({ type: 'op', value: two }); i += 2; continue;
      }
      if ('=<>+-*/^&%(),:;{}@'.indexOf(ch) >= 0) {
        tokens.push({ type: ch, value: ch }); i++; continue;
      }
      fail('#NAME?');
    }
    tokens.push({ type: 'eof' });
    return tokens;
  }
  function normalizeError(e) {
    var u = e.toUpperCase();
    if (u === '#N/A') return '#N/A';
    if (u.charAt(u.length - 1) !== '!' && u.charAt(u.length - 1) !== '?') u += '!';
    return u;
  }

  /* ---------- المحلّل النحوي (AST) ---------- */
  function parseFormula(s) {
    var tokens = tokenize(s);
    var pos = 0, depth = 0;
    function peek() { return tokens[pos]; }
    function next() { return tokens[pos++]; }
    function expect(type) {
      if (peek().type !== type) fail('#VALUE!');
      pos++;
    }
    function parseExpr() { return parseComparison(); }
    function parseComparison() {
      var left = parseConcat();
      while (peek().type === 'op' || peek().type === '=' || peek().type === '<' || peek().type === '>') {
        var op = next().value;
        left = { t: 'bin', op: op, a: left, b: parseConcat() };
      }
      return left;
    }
    function parseConcat() {
      var left = parseAdd();
      while (peek().type === '&') { pos++; left = { t: 'bin', op: '&', a: left, b: parseAdd() }; }
      return left;
    }
    function parseAdd() {
      var left = parseMul();
      while (peek().type === '+' || peek().type === '-') {
        var op = next().type;
        left = { t: 'bin', op: op, a: left, b: parseMul() };
      }
      return left;
    }
    function parseMul() {
      var left = parsePower();
      while (peek().type === '*' || peek().type === '/') {
        var op = next().type;
        left = { t: 'bin', op: op, a: left, b: parsePower() };
      }
      return left;
    }
    function parsePower() {
      var left = parseUnary();
      while (peek().type === '^') { pos++; left = { t: 'bin', op: '^', a: left, b: parseUnary() }; }
      return left;
    }
    function parseUnary() {
      if (++depth > 500) fail('#VALUE!');
      var node;
      var tk = peek();
      if (tk.type === '-' || tk.type === '+') {
        pos++;
        node = { t: 'un', op: tk.type, a: parseUnary() };
      } else if (tk.type === '@') { // تقاطع ضمني حديث — يُتجاهل
        pos++;
        node = parseUnary();
      } else {
        node = parsePrimary();
        while (peek().type === '%') { pos++; node = { t: 'pct', a: node }; }
      }
      depth--;
      return node;
    }
    function refNode(tk) {
      if (tk.row !== null && tk.col !== null) {
        return { t: 'ref', sheet: tk.sheet, row: tk.row, col: tk.col };
      }
      // عمود/صف كامل وحده بلا نطاق = خطأ مرجع
      return { t: 'partial', sheet: tk.sheet, row: tk.row, col: tk.col };
    }
    function parsePrimary() {
      var tk = next();
      var node;
      switch (tk.type) {
        case 'num': node = { t: 'num', v: tk.value }; break;
        case 'str': node = { t: 'str', v: tk.value }; break;
        case 'bool': node = { t: 'bool', v: tk.value }; break;
        case 'err': node = { t: 'err', v: tk.value }; break;
        case 'name': node = { t: 'name', v: tk.value, sheet: tk.sheet }; break;
        case 'ref': node = refNode(tk); break;
        case '(': node = parseExpr(); expect(')'); break;
        case '{': node = parseArrayConst(); break;
        case 'func': {
          expect('(');
          var args = [];
          if (peek().type !== ')') {
            for (;;) {
              if (peek().type === ',' || peek().type === ';' || peek().type === ')') {
                args.push({ t: 'blank' });
              } else args.push(parseExpr());
              if (peek().type === ',' || peek().type === ';') { pos++; continue; }
              break;
            }
          }
          expect(')');
          node = { t: 'call', fn: tk.value, args: args };
          break;
        }
        default: fail('#VALUE!');
      }
      // عامل النطاق :
      if (peek().type === ':') {
        pos++;
        var tk2 = next();
        var right;
        if (tk2.type === 'ref') right = refNode(tk2);
        else if (tk2.type === 'err') right = { t: 'err', v: tk2.value };
        else if (tk2.type === '(') { right = parseExpr(); expect(')'); }
        else fail('#VALUE!');
        node = makeRange(node, right);
      }
      if (node.t === 'partial') fail('#REF!');
      return node;
    }
    function makeRange(a, b) {
      if (a.t === 'err' || b.t === 'err') return { t: 'err', v: '#REF!' };
      var aOk = a.t === 'ref' || a.t === 'partial';
      var bOk = b.t === 'ref' || b.t === 'partial';
      if (!aOk || !bOk) fail('#VALUE!');
      var sheet = a.sheet !== null && a.sheet !== undefined ? a.sheet : b.sheet;
      return {
        t: 'range', sheet: sheet,
        r1: a.row, c1: a.col, r2: b.row, c2: b.col
      };
    }
    function parseArrayConst() {
      var rows = [], row = [];
      for (;;) {
        var tk = peek();
        if (tk.type === '-' || tk.type === '+') {
          pos++;
          var inner = parsePrimary();
          row.push({ t: 'un', op: tk.type, a: inner });
        } else row.push(parsePrimary());
        if (peek().type === ',') { pos++; continue; }
        if (peek().type === ';') { pos++; rows.push(row); row = []; continue; }
        break;
      }
      rows.push(row);
      expect('}');
      return { t: 'array', rows: rows };
    }
    var ast = parseExpr();
    if (peek().type !== 'eof') fail('#VALUE!');
    return ast;
  }

  /* ---------- تقريب وتنسيق TEXT/FIXED ---------- */
  function roundHalfAway(n, digits) {
    var p = Math.pow(10, digits);
    var x = Math.abs(n) * p;
    x = Math.round(x + 1e-9 * Math.max(1, x));
    return (n < 0 ? -1 : 1) * x / p;
  }
  function groupThousands(intPart) {
    var s = String(intPart), out = '';
    while (s.length > 3) { out = ',' + s.slice(-3) + out; s = s.slice(0, -3); }
    return s + out;
  }
  var MONTHS_EN = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
  function pad2(n) { return (n < 10 ? '0' : '') + n; }

  function formatText(value, format, monthNames) {
    if (typeof value === 'string' && format !== '@') {
      var asNum = parseNumberString(value);
      if (asNum === null) return value;
      value = asNum;
    }
    if (typeof value === 'boolean') value = value ? 1 : 0;
    if (value === null || value === undefined) value = 0;
    if (typeof value !== 'number') fail('#VALUE!');
    var fmt = String(format);
    if (/^general$/i.test(fmt.trim())) return numToText(value);
    if (fmt.trim() === '@') return numToText(value);
    // أقسام: موجب;سالب;صفر;نص
    var sections = splitFormatSections(fmt);
    var section, negSign = false;
    if (sections.length >= 2 && value < 0) { section = sections[1]; value = Math.abs(value); }
    else if (sections.length >= 3 && value === 0) section = sections[2];
    else { section = sections[0]; if (value < 0) { negSign = true; value = Math.abs(value); } }
    var out = formatSection(value, section, monthNames);
    return (negSign ? '-' : '') + out;
  }
  function splitFormatSections(fmt) {
    var parts = [], cur = '', inQ = false;
    for (var i = 0; i < fmt.length; i++) {
      var ch = fmt.charAt(i);
      if (ch === '"') inQ = !inQ;
      if (ch === ';' && !inQ) { parts.push(cur); cur = ''; }
      else cur += ch;
    }
    parts.push(cur);
    return parts;
  }
  function formatSection(value, section, monthNames) {
    // فصل النصوص المقتبسة والمُهرَّبة عن رموز التنسيق
    var literals = [];
    var core = section.replace(/"([^"]*)"/g, function (_, t) {
      literals.push(t); return '\u0001' + (literals.length - 1) + '\u0002';
    }).replace(/\\(.)/g, function (_, t) {
      literals.push(t); return '\u0001' + (literals.length - 1) + '\u0002';
    });
    var bare = core.replace(/\u0001\d+\u0002/g, '');
    var isDate = /[yd]/i.test(bare) || (/\bm{1,4}\b/i.test(bare) && /[-\/]/.test(bare) && !/[0#]/.test(bare));
    var isTime = /h/i.test(bare) || /s{1,2}/i.test(bare) && /:/.test(bare);
    var result;
    if (isDate || isTime) result = formatDateTime(value, core, monthNames);
    else result = formatNumberSection(value, core);
    return result.replace(/\u0001(\d+)\u0002/g, function (_, i) { return literals[+i]; });
  }
  function formatDateTime(value, core, monthNames) {
    var p = serialToDate(value);
    var months = monthNames || MONTHS_EN;
    var out = '', i = 0;
    var hasHour = /h/i.test(core);
    while (i < core.length) {
      var rest = core.slice(i);
      var m;
      if ((m = /^aaaa/i.exec(rest))) { out += String(p.y); i += 4; }
      else if ((m = /^aaa/i.exec(rest))) { out += ['الأحد','الاثنين','الثلاثاء','الأربعاء','الخميس','الجمعة','السبت'][new Date(Date.UTC(p.y, p.m - 1, p.d)).getUTCDay()]; i += 3; }
      else if ((m = /^jj/i.exec(rest))) { out += pad2(p.d); i += 2; }
      else if ((m = /^j/i.exec(rest))) { out += p.d; i += 1; }
      else if ((m = /^yyyy/i.exec(rest))) { out += String(p.y); i += 4; }
      else if ((m = /^yy/i.exec(rest))) { out += pad2(p.y % 100); i += 2; }
      else if ((m = /^mmmm/i.exec(rest))) { out += months[p.m - 1]; i += 4; }
      else if ((m = /^mmm/i.exec(rest))) { out += months[p.m - 1]; i += 3; }
      else if ((m = /^mm/i.exec(rest))) {
        out += hasHour && /h[^m]*$/i.test(core.slice(0, i)) && out.indexOf(':') >= 0 ? pad2(p.mm) : pad2(p.m);
        i += 2;
      }
      else if ((m = /^m/i.exec(rest))) { out += hasHour && out.indexOf(':') >= 0 ? p.mm : p.m; i += 1; }
      else if ((m = /^dd/i.exec(rest))) { out += pad2(p.d); i += 2; }
      else if ((m = /^d/i.exec(rest))) { out += p.d; i += 1; }
      else if ((m = /^hh/i.exec(rest))) { out += pad2(p.hh); i += 2; }
      else if ((m = /^h/i.exec(rest))) { out += p.hh; i += 1; }
      else if ((m = /^ss/i.exec(rest))) { out += pad2(p.ss); i += 2; }
      else if ((m = /^s/i.exec(rest))) { out += p.ss; i += 1; }
      else if ((m = /^am\/pm/i.exec(rest))) { out += p.hh < 12 ? 'AM' : 'PM'; i += 5; }
      else { out += core.charAt(i); i++; }
    }
    return out;
  }
  function formatNumberSection(value, core) {
    var pct = core.indexOf('%') >= 0;
    if (pct) value *= 100;
    // نمط الرقم الأساسي
    var m = /[#0][#0,]*(?:\.[#0]+)?(?:[eE][+-][#0]+)?/.exec(core);
    if (!m) return core.replace(/%/g, '%');
    var pattern = m[0];
    var prefix = core.slice(0, m.index), suffix = core.slice(m.index + pattern.length);
    // فواصل قياس في آخر النمط: كل فاصلة أخيرة تقسم على 1000
    var scale = 0;
    var intPat = pattern, decPat = '';
    var dot = pattern.indexOf('.');
    if (dot >= 0) { intPat = pattern.slice(0, dot); decPat = pattern.slice(dot + 1); }
    var sci = /[eE]/.exec(decPat || intPat);
    var numStr;
    if (sci) {
      var decDigits = (decPat.match(/0/g) || []).length;
      numStr = value.toExponential(decDigits).replace('e', 'E');
      numStr = numStr.replace(/E([+-])(\d)$/, 'E$10$2');
    } else {
      while (/,$/.test(intPat)) { scale++; intPat = intPat.slice(0, -1); }
      if (scale) value /= Math.pow(1000, scale);
      var decimals = decPat.length;
      var rounded = roundHalfAway(value, decimals);
      var fixed = rounded.toFixed(decimals);
      var parts = fixed.split('.');
      var intPart = parts[0], fracPart = parts[1] || '';
      // إزالة أصفار كسرية زائدة عن خانات 0 الإلزامية
      var minFrac = (decPat.match(/0/g) || []).length;
      while (fracPart.length > minFrac && fracPart.charAt(fracPart.length - 1) === '0') {
        fracPart = fracPart.slice(0, -1);
      }
      var minInt = (intPat.match(/0/g) || []).length;
      while (intPart.length < minInt) intPart = '0' + intPart;
      if (intPat.indexOf(',') >= 0) intPart = groupThousands(intPart);
      if (intPart === '0' && minInt === 0 && fracPart) intPart = '';
      numStr = intPart + (fracPart ? '.' + fracPart : (decimals && minFrac ? '.' + fracPart : ''));
      if (numStr === '' || numStr === '.') numStr = '0';
    }
    return prefix + numStr + suffix;
  }
  function fixedText(n, decimals, noCommas) {
    var rounded = roundHalfAway(n, decimals);
    var s = Math.abs(rounded).toFixed(Math.max(0, decimals));
    if (decimals < 0) s = String(Math.abs(rounded));
    var parts = s.split('.');
    if (!noCommas) parts[0] = groupThousands(parts[0]);
    return (rounded < 0 ? '-' : '') + parts.join('.');
  }

  /* ---------- المحرك ---------- */
  function createEngine(getCell, opts) {
    if (getCell && typeof getCell === 'object') { opts = getCell; getCell = opts.getCell; }
    opts = opts || {};
    if (typeof getCell !== 'function') throw new Error('createEngine: getCell function required');
    var maxDepth = opts.maxDepth || 1000;
    var maxRow = opts.maxRow || MAX_ROW;
    var maxCol = opts.maxCol || MAX_COL;
    var cacheEnabled = opts.cacheRanges !== false;
    var astCacheSize = opts.astCacheSize || 20000;
    var rangeCacheCells = opts.rangeCacheCells || 2000000;
    var indexCacheSize = opts.indexCacheSize || 128;
    var indexThreshold = opts.indexThreshold != null ? opts.indexThreshold : 32;

    var sheetMap = null;
    if (opts.sheetNames) {
      sheetMap = new Map();
      opts.sheetNames.forEach(function (s) { sheetMap.set(String(s).toLowerCase(), String(s)); });
    }
    var namesMap = new Map();
    if (opts.names) {
      Object.keys(opts.names).forEach(function (k) { namesMap.set(k.toLowerCase(), opts.names[k]); });
    }

    var astCache = new Map();
    var rangeCache = new Map();   // key -> {data,rows,cols}
    var rangeCacheCellCount = 0;
    var indexCache = new Map();   // key -> Map(composite -> [sum,count,error])
    var stats = { indexBuilds: 0, rangeReads: 0, evaluations: 0 };
    var evalDepth = 0;

    function canonicalSheet(sheet, ctx) {
      var s = sheet === null || sheet === undefined ? (ctx && ctx.sheet) : sheet;
      if (s === null || s === undefined) fail('#REF!');
      if (sheetMap) {
        var canon = sheetMap.get(String(s).toLowerCase());
        if (canon === undefined) fail('#REF!');
        return canon;
      }
      return String(s);
    }
    function readCell(sheet, row, col) {
      var v = getCell(sheet, row, col);
      return v === undefined ? null : v;
    }
    function rangeKey(sheet, r1, c1, r2, c2) {
      return sheet + '\u0001' + r1 + ',' + c1 + ',' + r2 + ',' + c2;
    }
    // قراءة نطاق إلى مصفوفة مسطحة (صف-أولاً) مع كاش
    function readRange(sheet, r1, c1, r2, c2) {
      var rows = r2 - r1 + 1, cols = c2 - c1 + 1;
      var key = rangeKey(sheet, r1, c1, r2, c2);
      if (cacheEnabled) {
        var hit = rangeCache.get(key);
        if (hit) return hit;
      }
      stats.rangeReads++;
      var data = new Array(rows * cols);
      if (typeof opts.getRange === 'function') {
        var grid = opts.getRange(sheet, r1, c1, r2, c2) || [];
        for (var r = 0; r < rows; r++) {
          var grow = grid[r] || [];
          for (var c = 0; c < cols; c++) {
            var v = grow[c];
            data[r * cols + c] = v === undefined ? null : v;
          }
        }
      } else {
        var idx = 0;
        for (var r2i = r1; r2i <= r2; r2i++) {
          for (var c2i = c1; c2i <= c2; c2i++) data[idx++] = readCell(sheet, r2i, c2i);
        }
      }
      var entry = { data: data, rows: rows, cols: cols, key: key };
      if (cacheEnabled && rows * cols <= rangeCacheCells) {
        rangeCache.set(key, entry);
        rangeCacheCellCount += rows * cols;
        while (rangeCacheCellCount > rangeCacheCells && rangeCache.size > 1) {
          var firstKey = rangeCache.keys().next().value;
          var first = rangeCache.get(firstKey);
          rangeCache.delete(firstKey);
          rangeCacheCellCount -= first.data.length;
        }
      }
      return entry;
    }
    function boundsOf(node, ctx) {
      var sheet = canonicalSheet(node.sheet, ctx);
      var r1 = node.r1 == null ? 1 : node.r1;
      var r2 = node.r2 == null ? maxRow : node.r2;
      var c1 = node.c1 == null ? 1 : node.c1;
      var c2 = node.c2 == null ? maxCol : node.c2;
      if (r1 > r2) { var t = r1; r1 = r2; r2 = t; }
      if (c1 > c2) { var t2 = c1; c1 = c2; c2 = t2; }
      return { sheet: sheet, r1: r1, c1: c1, r2: r2, c2: c2 };
    }
    function rangeValue(node, ctx) {
      var b = boundsOf(node, ctx);
      var entry = readRange(b.sheet, b.r1, b.c1, b.r2, b.c2);
      return {
        __arr: 1, isRange: 1, sheet: b.sheet,
        r1: b.r1, c1: b.c1, r2: b.r2, c2: b.c2,
        rows: entry.rows, cols: entry.cols, data: entry.data, key: entry.key
      };
    }
    // معلومات نطاق/مصفوفة لحجة دالة: {data,rows,cols,sheet,r1,c1,key|null}
    function rangeInfo(node, ctx) {
      if (node.t === 'range') {
        var v = rangeValue(node, ctx);
        return v;
      }
      if (node.t === 'ref') {
        var sheet = canonicalSheet(node.sheet, ctx);
        return {
          __arr: 1, isRange: 1, sheet: sheet, r1: node.row, c1: node.col,
          r2: node.row, c2: node.col, rows: 1, cols: 1,
          data: [readCell(sheet, node.row, node.col)],
          key: rangeKey(sheet, node.row, node.col, node.row, node.col)
        };
      }
      var val = evalNode(node, ctx);
      if (isArr(val)) return val;
      if (isErr(val)) fail(val.error);
      return { __arr: 1, rows: 1, cols: 1, data: [val], key: null };
    }

    function compile(formula) {
      var src = String(formula);
      if (src.charAt(0) === '=') src = src.slice(1);
      var hit = astCache.get(src);
      if (hit) {
        if (hit.error) fail(hit.error);
        return hit;
      }
      try {
        var ast = parseFormula(src);
        if (astCache.size >= astCacheSize) astCache.delete(astCache.keys().next().value);
        astCache.set(src, ast);
        return ast;
      } catch (e) {
        if (e instanceof XErr) {
          if (astCache.size >= astCacheSize) astCache.delete(astCache.keys().next().value);
          astCache.set(src, { error: e.error });
        }
        throw e;
      }
    }

    function evalSafe(node, ctx) {
      try {
        var v = evalNode(node, ctx);
        return v;
      } catch (e) {
        if (e instanceof XErr) return { error: e.error };
        throw e;
      }
    }

    function evalNode(node, ctx) {
      if (++ctx.depth > maxDepth) { ctx.depth--; fail('#VALUE!'); }
      try {
        switch (node.t) {
          case 'num': case 'str': case 'bool': return node.v;
          case 'blank': return null;
          case 'err': fail(node.v); break;
          case 'ref': {
            var sheet = canonicalSheet(node.sheet, ctx);
            return readCell(sheet, node.row, node.col);
          }
          case 'range': return rangeValue(node, ctx);
          case 'array': {
            var rows = node.rows.length, cols = 0, data = [];
            node.rows.forEach(function (r) { if (r.length > cols) cols = r.length; });
            node.rows.forEach(function (r) {
              for (var i = 0; i < cols; i++) {
                if (i < r.length) {
                  var v = evalSafe(r[i], ctx);
                  data.push(isArr(v) ? scalar(v, ctx) : v);
                } else data.push({ error: '#N/A' });
              }
            });
            return { __arr: 1, rows: rows, cols: cols, data: data, key: null };
          }
          case 'name': return evalName(node, ctx);
          case 'un': {
            var a = evalSafe(node.a, ctx);
            return mapUnary(a, ctx, function (x) {
              var n = toNumber(x);
              return node.op === '-' ? -n : n;
            });
          }
          case 'pct': {
            var p = evalSafe(node.a, ctx);
            return mapUnary(p, ctx, function (x) { return toNumber(x) / 100; });
          }
          case 'bin': {
            var va = evalSafe(node.a, ctx);
            var vb = evalSafe(node.b, ctx);
            return applyBinary(node.op, va, vb, ctx);
          }
          case 'call': return callFunction(node, ctx);
        }
        fail('#VALUE!');
      } finally {
        ctx.depth--;
      }
    }
    function evalName(node, ctx) {
      var def = namesMap.get(String(node.v).toLowerCase());
      if (def === undefined) fail('#NAME?');
      if (typeof def === 'string' && def.charAt(0) === '=') {
        return evalNode(compile(def), ctx);
      }
      if (def && typeof def === 'object' && !isErr(def)) {
        if (def.row && def.col) return readCell(canonicalSheet(def.sheet, ctx), def.row, def.col);
        if (def.r1) return rangeValue({ t: 'range', sheet: def.sheet, r1: def.r1, c1: def.c1, r2: def.r2, c2: def.c2 }, ctx);
      }
      return def;
    }
    function mapUnary(v, ctx, fn) {
      if (isArr(v) && (v.rows > 1 || v.cols > 1)) {
        var data = new Array(v.data.length);
        for (var i = 0; i < v.data.length; i++) {
          try { data[i] = fn(scalarCell(v.data[i])); }
          catch (e) { if (e instanceof XErr) data[i] = { error: e.error }; else throw e; }
        }
        return { __arr: 1, rows: v.rows, cols: v.cols, data: data, key: null };
      }
      return fn(scalar(v, ctx));
    }
    function applyBinary(op, a, b, ctx) {
      var aArr = isArr(a) && (a.rows > 1 || a.cols > 1);
      var bArr = isArr(b) && (b.rows > 1 || b.cols > 1);
      if (!aArr && !bArr) return binaryScalar(op, scalar(a, ctx), scalar(b, ctx));
      var rows = Math.max(aArr ? a.rows : 1, bArr ? b.rows : 1);
      var cols = Math.max(aArr ? a.cols : 1, bArr ? b.cols : 1);
      var data = new Array(rows * cols);
      for (var r = 0; r < rows; r++) {
        for (var c = 0; c < cols; c++) {
          try {
            data[r * cols + c] = binaryScalar(op, elemAt(a, r, c, ctx), elemAt(b, r, c, ctx));
          } catch (e) {
            if (e instanceof XErr) data[r * cols + c] = { error: e.error };
            else throw e;
          }
        }
      }
      return { __arr: 1, rows: rows, cols: cols, data: data, key: null };
    }
    function elemAt(v, r, c, ctx) {
      if (!isArr(v)) return scalar(v, ctx);
      if (v.rows === 1 && v.cols === 1) return scalarCell(v.data[0]);
      var rr = v.rows === 1 ? 0 : r;
      var cc = v.cols === 1 ? 0 : c;
      if (rr >= v.rows || cc >= v.cols) fail('#N/A');
      return scalarCell(v.data[rr * v.cols + cc]);
    }
    function binaryScalar(op, a, b) {
      switch (op) {
        case '=': return compareValues(a, b) === 0;
        case '<>': return compareValues(a, b) !== 0;
        case '<': return compareValues(a, b) < 0;
        case '>': return compareValues(a, b) > 0;
        case '<=': return compareValues(a, b) <= 0;
        case '>=': return compareValues(a, b) >= 0;
        case '&': return toText(a) + toText(b);
      }
      var x = toNumber(a), y = toNumber(b), res;
      switch (op) {
        case '+': res = x + y; break;
        case '-': res = x - y; break;
        case '*': res = x * y; break;
        case '/':
          if (y === 0) fail('#DIV/0!');
          res = x / y; break;
        case '^':
          if (x === 0 && y === 0) fail('#NUM!');
          if (x < 0 && y !== Math.trunc(y)) fail('#NUM!');
          res = Math.pow(x, y); break;
        default: fail('#VALUE!');
      }
      if (typeof res !== 'number' || isNaN(res)) fail('#NUM!');
      return res;
    }
    // بثّ دالة مفردة على حجج قد تكون مصفوفات
    function scalarFn(values, ctx, fn) {
      var anyArr = false, rows = 1, cols = 1;
      values.forEach(function (v) {
        if (isArr(v) && (v.rows > 1 || v.cols > 1)) {
          anyArr = true;
          rows = Math.max(rows, v.rows); cols = Math.max(cols, v.cols);
        }
      });
      if (!anyArr) {
        return fn.apply(null, values.map(function (v) { return scalar(v, ctx); }));
      }
      var data = new Array(rows * cols);
      for (var r = 0; r < rows; r++) {
        for (var c = 0; c < cols; c++) {
          try {
            var args = values.map(function (v) { return elemAt(v, r, c, ctx); });
            data[r * cols + c] = fn.apply(null, args);
          } catch (e) {
            if (e instanceof XErr) data[r * cols + c] = { error: e.error };
            else throw e;
          }
        }
      }
      return { __arr: 1, rows: rows, cols: cols, data: data, key: null };
    }

    /* ----- مساعدات الحجج والتجميع ----- */
    function evalArgs(node, ctx) {
      return node.args.map(function (a) { return evalNode(a, ctx); });
    }
    function scalarArg(node, ctx, i) {
      if (i >= node.args.length) return null;
      return scalar(evalNode(node.args[i], ctx), ctx);
    }
    function numArg(node, ctx, i, dflt) {
      if (i >= node.args.length || node.args[i].t === 'blank') {
        if (dflt !== undefined) return dflt;
        fail('#VALUE!');
      }
      return toNumber(scalarArg(node, ctx, i));
    }
    function intArg(node, ctx, i, dflt) { return Math.trunc(numArg(node, ctx, i, dflt)); }
    function textArg(node, ctx, i, dflt) {
      if (i >= node.args.length || node.args[i].t === 'blank') {
        if (dflt !== undefined) return dflt;
        fail('#VALUE!');
      }
      return toText(scalarArg(node, ctx, i));
    }
    function boolArg(node, ctx, i, dflt) {
      if (i >= node.args.length || node.args[i].t === 'blank') {
        if (dflt !== undefined) return dflt;
        fail('#VALUE!');
      }
      return toBool(scalarArg(node, ctx, i));
    }
    // إحصاءات رقمية: داخل النطاقات تُتجاهل النصوص والمنطقيات والفراغات
    function statsOf(values, ctx) {
      var st = { sum: 0, count: 0, max: -Infinity, min: Infinity, product: 1 };
      values.forEach(function (v) {
        if (isArr(v)) {
          for (var i = 0; i < v.data.length; i++) {
            var c = v.data[i];
            if (typeof c === 'number') addNum(st, c);
            else if (isErr(c)) fail(c.error);
          }
        } else {
          var s = scalar(v, ctx);
          if (s === null) return;
          addNum(st, toNumber(s));
        }
      });
      return st;
    }
    function addNum(st, n) {
      st.sum += n; st.count++;
      if (n > st.max) st.max = n;
      if (n < st.min) st.min = n;
      st.product *= n;
    }
    function collectNumbers(values, ctx) {
      var out = [];
      values.forEach(function (v) {
        if (isArr(v)) {
          for (var i = 0; i < v.data.length; i++) {
            var c = v.data[i];
            if (typeof c === 'number') out.push(c);
            else if (isErr(c)) fail(c.error);
          }
        } else {
          var s = scalar(v, ctx);
          if (s !== null) out.push(toNumber(s));
        }
      });
      return out;
    }

    /* ----- SUMIFS وأخواتها مع الفهرسة ----- */
    function resizedInfo(node, likeInfo, ctx) {
      if (node.t === 'range' || node.t === 'ref') {
        var b = node.t === 'range' ? boundsOf(node, ctx)
          : { sheet: canonicalSheet(node.sheet, ctx), r1: node.row, c1: node.col, r2: node.row, c2: node.col };
        var rows = b.r2 - b.r1 + 1, cols = b.c2 - b.c1 + 1;
        if (rows !== likeInfo.rows || cols !== likeInfo.cols) {
          // إكسل: نطاق الجمع يُعاد تحجيمه لحجم نطاق المعيار من ركنه الأعلى
          var entry = readRange(b.sheet, b.r1, b.c1, b.r1 + likeInfo.rows - 1, b.c1 + likeInfo.cols - 1);
          return {
            __arr: 1, isRange: 1, sheet: b.sheet, r1: b.r1, c1: b.c1,
            r2: b.r1 + likeInfo.rows - 1, c2: b.c1 + likeInfo.cols - 1,
            rows: entry.rows, cols: entry.cols, data: entry.data, key: entry.key
          };
        }
      }
      return rangeInfo(node, ctx);
    }
    // kind: 'sum' | 'count' | 'average'
    function criteriaAggregate(kind, sumInfo, critInfos, critValues) {
      var positions = critInfos[0].data.length;
      var i, j;
      for (i = 0; i < critInfos.length; i++) {
        if (critInfos[i].rows !== critInfos[0].rows || critInfos[i].cols !== critInfos[0].cols) fail('#VALUE!');
      }
      if (sumInfo && (sumInfo.rows !== critInfos[0].rows || sumInfo.cols !== critInfos[0].cols)) fail('#VALUE!');
      var crits = critValues.map(parseCriteria);

      var canIndex = cacheEnabled && positions >= indexThreshold &&
        crits.every(function (c) { return c.simple; }) &&
        critInfos.every(function (inf) { return !!inf.key; }) &&
        (!sumInfo || !!sumInfo.key);
      if (canIndex) {
        var indexKey = (sumInfo ? sumInfo.key : '-') + '|' +
          critInfos.map(function (inf) { return inf.key; }).join('|');
        var index = indexCache.get(indexKey);
        if (!index) {
          index = buildIndex(sumInfo, critInfos, positions);
          if (indexCache.size >= indexCacheSize) indexCache.delete(indexCache.keys().next().value);
          indexCache.set(indexKey, index);
          stats.indexBuilds++;
        }
        var composite = crits.map(function (c) { return c.key; }).join('\u0001');
        var entry = index.get(composite);
        if (!entry) return kind === 'average' ? fail('#DIV/0!') : 0;
        if (entry[2]) fail(entry[2]);
        if (kind === 'sum') return entry[0];
        if (kind === 'count') return entry[1];
        if (entry[1] === 0) fail('#DIV/0!');
        return entry[0] / entry[1];
      }
      // مسح مباشر (عوامل/بطاقات/نطاقات صغيرة)
      var sum = 0, count = 0;
      for (i = 0; i < positions; i++) {
        var ok = true;
        for (j = 0; j < critInfos.length; j++) {
          if (!matchCriteria(critInfos[j].data[i], crits[j])) { ok = false; break; }
        }
        if (!ok) continue;
        count++;
        if (sumInfo) {
          var sv = sumInfo.data[i];
          if (typeof sv === 'number') sum += sv;
          else if (isErr(sv)) fail(sv.error);
        }
      }
      if (kind === 'sum') return sum;
      if (kind === 'count') return count;
      if (count === 0) fail('#DIV/0!');
      return sum / count;
    }
    function buildIndex(sumInfo, critInfos, positions) {
      var index = new Map();
      var nCrit = critInfos.length;
      for (var i = 0; i < positions; i++) {
        var composite = '';
        for (var j = 0; j < nCrit; j++) {
          if (j) composite += '\u0001';
          composite += cellKey(critInfos[j].data[i]);
        }
        var entry = index.get(composite);
        if (!entry) { entry = [0, 0, null]; index.set(composite, entry); }
        entry[1]++;
        if (sumInfo) {
          var sv = sumInfo.data[i];
          if (typeof sv === 'number') entry[0] += sv;
          else if (isErr(sv) && !entry[2]) entry[2] = sv.error;
        }
      }
      return index;
    }
    function criteriaPairs(node, ctx, startIdx) {
      var infos = [], values = [];
      for (var i = startIdx; i + 1 < node.args.length + 1 && i < node.args.length; i += 2) {
        if (i + 1 >= node.args.length) fail('#VALUE!');
        infos.push(rangeInfo(node.args[i], ctx));
        values.push(scalarArg(node, ctx, i + 1));
      }
      if (!infos.length) fail('#VALUE!');
      return { infos: infos, values: values };
    }

    /* ----- الدوال ----- */
    function callFunction(node, ctx) {
      var fn = node.fn, args = node.args;
      var i, v, values, st, nums;
      switch (fn) {
        /* كسولة / خاصة */
        case 'IF': {
          var cond = evalSafe(args[0], ctx);
          if (isArr(cond) && (cond.rows > 1 || cond.cols > 1)) {
            var thenV = args.length > 1 ? evalSafe(args[1], ctx) : null;
            var elseV = args.length > 2 ? evalSafe(args[2], ctx) : false;
            var rows = cond.rows, cols = cond.cols;
            [thenV, elseV].forEach(function (x) {
              if (isArr(x)) { rows = Math.max(rows, x.rows); cols = Math.max(cols, x.cols); }
            });
            var data = new Array(rows * cols);
            for (var r = 0; r < rows; r++) {
              for (var c = 0; c < cols; c++) {
                try {
                  var cv = elemAt(cond, r, c, ctx);
                  data[r * cols + c] = toBool(cv) ? elemAt(thenV, r, c, ctx) : elemAt(elseV, r, c, ctx);
                } catch (e) {
                  if (e instanceof XErr) data[r * cols + c] = { error: e.error };
                  else throw e;
                }
              }
            }
            return { __arr: 1, rows: rows, cols: cols, data: data, key: null };
          }
          var flag = toBool(scalar(cond, ctx));
          if (flag) return args.length > 1 ? evalNode(args[1], ctx) : true;
          return args.length > 2 ? evalNode(args[2], ctx) : false;
        }
        case 'IFERROR': case 'IFNA': {
          var res = evalSafe(args[0], ctx);
          var isTarget = function (code) { return fn === 'IFERROR' || code === '#N/A'; };
          if (isArr(res) && (res.rows > 1 || res.cols > 1)) {
            var fb = args.length > 1 ? evalSafe(args[1], ctx) : null;
            var d2 = new Array(res.data.length);
            for (i = 0; i < res.data.length; i++) {
              var cell = res.data[i];
              if (isErr(cell) && isTarget(cell.error)) {
                try { d2[i] = elemAt(fb, Math.floor(i / res.cols), i % res.cols, ctx); }
                catch (e2) { d2[i] = e2 instanceof XErr ? { error: e2.error } : fail('#VALUE!'); }
              } else d2[i] = cell;
            }
            return { __arr: 1, rows: res.rows, cols: res.cols, data: d2, key: null };
          }
          if (isErr(res) && isTarget(res.error)) {
            return args.length > 1 ? evalNode(args[1], ctx) : null;
          }
          return res;
        }
        case 'IFS': {
          for (i = 0; i + 1 < args.length; i += 2) {
            if (toBool(scalarArg(node, ctx, i))) return evalNode(args[i + 1], ctx);
          }
          fail('#N/A');
          break;
        }
        case 'SWITCH': {
          var target = scalarArg(node, ctx, 0);
          for (i = 1; i + 1 < args.length; i += 2) {
            if (exactEqual(scalarArg(node, ctx, i), target, false)) return evalNode(args[i + 1], ctx);
          }
          if (args.length % 2 === 0) return evalNode(args[args.length - 1], ctx);
          fail('#N/A');
          break;
        }
        case 'CHOOSE': {
          var idx = intArg(node, ctx, 0);
          if (idx < 1 || idx >= args.length) fail('#VALUE!');
          return evalNode(args[idx], ctx);
        }
        case 'AND': case 'OR': {
          var found = false, result = fn === 'AND';
          values = evalArgs(node, ctx);
          values.forEach(function (val) {
            if (isArr(val)) {
              for (var k = 0; k < val.data.length; k++) {
                var cell = val.data[k];
                if (typeof cell === 'boolean' || typeof cell === 'number') {
                  found = true;
                  if (fn === 'AND') result = result && !!cell; else result = result || !!cell;
                } else if (isErr(cell)) fail(cell.error);
              }
            } else {
              var s = scalar(val, ctx);
              if (s !== null) {
                found = true;
                var b = toBool(s);
                if (fn === 'AND') result = result && b; else result = result || b;
              }
            }
          });
          if (!found) fail('#VALUE!');
          return result;
        }
        case 'NOT':
          return scalarFn(evalArgs(node, ctx), ctx, function (x) { return !toBool(x); });
        case 'TRUE': return true;
        case 'FALSE': return false;
        case 'NA': fail('#N/A'); break;
        case 'ISNUMBER': case 'ISTEXT': case 'ISBLANK': case 'ISERROR':
        case 'ISERR': case 'ISNA': case 'ISLOGICAL': case 'ISNONTEXT': {
          var raw = evalSafe(args[0], ctx);
          var test = function (x) {
            switch (fn) {
              case 'ISNUMBER': return typeof x === 'number';
              case 'ISTEXT': return typeof x === 'string';
              case 'ISNONTEXT': return typeof x !== 'string';
              case 'ISBLANK': return x === null || x === undefined;
              case 'ISERROR': return isErr(x);
              case 'ISERR': return isErr(x) && x.error !== '#N/A';
              case 'ISNA': return isErr(x) && x.error === '#N/A';
              case 'ISLOGICAL': return typeof x === 'boolean';
            }
          };
          if (isArr(raw) && (raw.rows > 1 || raw.cols > 1)) {
            return {
              __arr: 1, rows: raw.rows, cols: raw.cols, key: null,
              data: raw.data.map(function (x) { return test(x === undefined ? null : x); })
            };
          }
          if (isArr(raw)) raw = raw.data[0];
          return test(raw === undefined ? null : raw);
        }
        case 'ROW': case 'COLUMN': {
          if (!args.length || args[0].t === 'blank') return fn === 'ROW' ? ctx.row : ctx.col;
          var a0 = args[0];
          if (a0.t === 'ref') return fn === 'ROW' ? a0.row : a0.col;
          if (a0.t === 'range') {
            var bnd = boundsOf(a0, ctx);
            if (fn === 'ROW') {
              if (bnd.r1 === bnd.r2) return bnd.r1;
              var rd = [];
              for (i = bnd.r1; i <= bnd.r2; i++) rd.push(i);
              return { __arr: 1, rows: rd.length, cols: 1, data: rd, key: null };
            }
            if (bnd.c1 === bnd.c2) return bnd.c1;
            var cd = [];
            for (i = bnd.c1; i <= bnd.c2; i++) cd.push(i);
            return { __arr: 1, rows: 1, cols: cd.length, data: cd, key: null };
          }
          fail('#VALUE!');
          break;
        }
        case 'ROWS': case 'COLUMNS': {
          var a1 = args[0];
          if (a1.t === 'range') {
            var bb = boundsOf(a1, ctx);
            return fn === 'ROWS' ? bb.r2 - bb.r1 + 1 : bb.c2 - bb.c1 + 1;
          }
          v = evalNode(a1, ctx);
          if (isArr(v)) return fn === 'ROWS' ? v.rows : v.cols;
          return 1;
        }
        case 'OFFSET': {
          var base = args[0];
          var bb2;
          if (base.t === 'range') bb2 = boundsOf(base, ctx);
          else if (base.t === 'ref') {
            bb2 = { sheet: canonicalSheet(base.sheet, ctx), r1: base.row, c1: base.col, r2: base.row, c2: base.col };
          } else fail('#VALUE!');
          var dr = intArg(node, ctx, 1), dc = intArg(node, ctx, 2);
          var h = args.length > 3 && args[3].t !== 'blank' ? intArg(node, ctx, 3) : bb2.r2 - bb2.r1 + 1;
          var w = args.length > 4 && args[4].t !== 'blank' ? intArg(node, ctx, 4) : bb2.c2 - bb2.c1 + 1;
          if (h < 1 || w < 1) fail('#REF!');
          var nr1 = bb2.r1 + dr, nc1 = bb2.c1 + dc;
          if (nr1 < 1 || nc1 < 1 || nr1 + h - 1 > MAX_ROW || nc1 + w - 1 > MAX_COL) fail('#REF!');
          return rangeValue({ t: 'range', sheet: bb2.sheet, r1: nr1, c1: nc1, r2: nr1 + h - 1, c2: nc1 + w - 1 }, ctx);
        }
        case 'INDIRECT': {
          var refText = textArg(node, ctx, 0);
          if (args.length > 1 && !boolArg(node, ctx, 1, true)) fail('#REF!'); // R1C1 غير مدعوم
          return evalNode(compile(refText), ctx);
        }
        case 'INDEX': {
          var info = rangeInfo(args[0], ctx);
          var rowNum = args.length > 1 && args[1].t !== 'blank' ? intArg(node, ctx, 1) : 0;
          var colNum = args.length > 2 && args[2].t !== 'blank' ? intArg(node, ctx, 2) : null;
          if (colNum === null) {
            if (info.rows === 1 && info.cols > 1) { colNum = rowNum; rowNum = 1; }
            else if (info.cols === 1) colNum = 1;
            else colNum = 0;
          }
          if (rowNum < 0 || colNum < 0) fail('#VALUE!');
          if (rowNum === 0 && colNum === 0) return info;
          if (rowNum === 0) {
            if (colNum > info.cols) fail('#REF!');
            var colData = [];
            for (i = 0; i < info.rows; i++) colData.push(info.data[i * info.cols + colNum - 1]);
            return {
              __arr: 1, rows: info.rows, cols: 1, data: colData, key: null,
              isRange: info.isRange, sheet: info.sheet,
              r1: info.r1, r2: info.r2, c1: info.c1 + colNum - 1, c2: info.c1 + colNum - 1
            };
          }
          if (colNum === 0) {
            if (rowNum > info.rows) fail('#REF!');
            return {
              __arr: 1, rows: 1, cols: info.cols, key: null,
              isRange: info.isRange, sheet: info.sheet,
              r1: info.r1 + rowNum - 1, r2: info.r1 + rowNum - 1, c1: info.c1, c2: info.c2,
              data: info.data.slice((rowNum - 1) * info.cols, rowNum * info.cols)
            };
          }
          if (rowNum > info.rows || colNum > info.cols) fail('#REF!');
          v = info.data[(rowNum - 1) * info.cols + colNum - 1];
          return v === null || v === undefined ? 0 : v;
        }
        case 'MATCH': {
          var lookup = scalarArg(node, ctx, 0);
          var minfo = rangeInfo(args[1], ctx);
          var mtype = args.length > 2 ? intArg(node, ctx, 2) : 1;
          return matchIn(lookup, minfo.data, mtype);
        }
        case 'VLOOKUP': case 'HLOOKUP': {
          var lk = scalarArg(node, ctx, 0);
          var tinfo = rangeInfo(args[1], ctx);
          var idxNum = intArg(node, ctx, 2);
          var approx = args.length > 3 && args[3].t !== 'blank' ? boolArg(node, ctx, 3) : true;
          var vert = fn === 'VLOOKUP';
          var limit = vert ? tinfo.cols : tinfo.rows;
          if (idxNum < 1) fail('#VALUE!');
          if (idxNum > limit) fail('#REF!');
          var keys = [];
          var count = vert ? tinfo.rows : tinfo.cols;
          for (i = 0; i < count; i++) keys.push(vert ? tinfo.data[i * tinfo.cols] : tinfo.data[i]);
          var pos = approx ? approxPos(lk, keys) : exactPos(lk, keys);
          if (pos < 0) fail('#N/A');
          v = vert ? tinfo.data[pos * tinfo.cols + idxNum - 1]
                   : tinfo.data[(idxNum - 1) * tinfo.cols + pos];
          return v === null || v === undefined ? 0 : v;
        }
        case 'XLOOKUP': {
          var lk2 = scalarArg(node, ctx, 0);
          var linfo = rangeInfo(args[1], ctx);
          var rinfo = rangeInfo(args[2], ctx);
          var mmode = args.length > 4 && args[4].t !== 'blank' ? intArg(node, ctx, 4) : 0;
          var foundPos = -1;
          for (i = 0; i < linfo.data.length; i++) {
            if (exactEqual(linfo.data[i], lk2, mmode === 2)) { foundPos = i; break; }
          }
          if (foundPos < 0 && (mmode === -1 || mmode === 1)) {
            var best = null;
            for (i = 0; i < linfo.data.length; i++) {
              var cmp = compareValues(linfo.data[i], lk2);
              if (mmode === -1 && cmp < 0 && (best === null || compareValues(linfo.data[i], best) > 0)) {
                best = linfo.data[i]; foundPos = i;
              }
              if (mmode === 1 && cmp > 0 && (best === null || compareValues(linfo.data[i], best) < 0)) {
                best = linfo.data[i]; foundPos = i;
              }
            }
          }
          if (foundPos < 0) {
            if (args.length > 3) return evalNode(args[3], ctx);
            fail('#N/A');
          }
          v = rinfo.data[Math.min(foundPos, rinfo.data.length - 1)];
          return v === null || v === undefined ? 0 : v;
        }

        /* معايير */
        case 'SUMIFS': {
          var sp = criteriaPairs(node, ctx, 1);
          return criteriaAggregate('sum', rangeInfo(args[0], ctx), sp.infos, sp.values);
        }
        case 'COUNTIFS': {
          var cp = criteriaPairs(node, ctx, 0);
          return criteriaAggregate('count', null, cp.infos, cp.values);
        }
        case 'AVERAGEIFS': {
          var ap = criteriaPairs(node, ctx, 1);
          return criteriaAggregate('average', rangeInfo(args[0], ctx), ap.infos, ap.values);
        }
        case 'SUMIF': case 'AVERAGEIF': {
          var critInfo = rangeInfo(args[0], ctx);
          var critVal = scalarArg(node, ctx, 1);
          var sumInfo = args.length > 2 ? resizedInfo(args[2], critInfo, ctx) : critInfo;
          return criteriaAggregate(fn === 'SUMIF' ? 'sum' : 'average', sumInfo, [critInfo], [critVal]);
        }
        case 'COUNTIF': {
          var ci = rangeInfo(args[0], ctx);
          return criteriaAggregate('count', null, [ci], [scalarArg(node, ctx, 1)]);
        }
        case 'SUBTOTAL': {
          var code = intArg(node, ctx, 0);
          var ignoreHidden = code > 100;
          var base = code % 100;
          if (base < 1 || base > 11) fail('#VALUE!');
          nums = []; var countA = 0;
          for (i = 1; i < args.length; i++) {
            var sinfo = rangeInfo(args[i], ctx);
            for (var k2 = 0; k2 < sinfo.data.length; k2++) {
              if (ignoreHidden && sinfo.isRange && typeof opts.isRowHidden === 'function') {
                var rr = sinfo.r1 + Math.floor(k2 / sinfo.cols);
                if (opts.isRowHidden(sinfo.sheet, rr)) continue;
              }
              var cell2 = sinfo.data[k2];
              if (cell2 !== null && cell2 !== undefined) countA++;
              if (typeof cell2 === 'number') nums.push(cell2);
              else if (isErr(cell2)) fail(cell2.error);
            }
          }
          st = statsOfNums(nums);
          switch (base) {
            case 1: if (!st.count) fail('#DIV/0!'); return st.sum / st.count;
            case 2: return st.count;
            case 3: return countA;
            case 4: return st.count ? st.max : 0;
            case 5: return st.count ? st.min : 0;
            case 6: return st.count ? st.product : 0;
            case 7: return stdevOf(nums, true);
            case 8: return stdevOf(nums, false);
            case 9: return st.sum;
            case 10: return varianceOf(nums, true);
            case 11: return varianceOf(nums, false);
          }
          break;
        }
        case 'SUMPRODUCT': {
          var infos = args.map(function (a) { return rangeInfo(a, ctx); });
          var total = 0, len = infos[0].data.length;
          infos.forEach(function (inf) {
            if (inf.rows !== infos[0].rows || inf.cols !== infos[0].cols) fail('#VALUE!');
          });
          for (i = 0; i < len; i++) {
            var prod = 1;
            for (var j2 = 0; j2 < infos.length; j2++) {
              var cv2 = infos[j2].data[i];
              if (typeof cv2 === 'number') prod *= cv2;
              else if (isErr(cv2)) fail(cv2.error);
              else prod = 0;
            }
            total += prod;
          }
          return total;
        }
        /* تجميعات */
        case 'SUM': return statsOf(evalArgs(node, ctx), ctx).sum;
        case 'AVERAGE': case 'AVERAGEA': {
          st = statsOf(evalArgs(node, ctx), ctx);
          if (!st.count) fail('#DIV/0!');
          return st.sum / st.count;
        }
        case 'MAX': case 'MAXA':
          st = statsOf(evalArgs(node, ctx), ctx); return st.count ? st.max : 0;
        case 'MIN': case 'MINA':
          st = statsOf(evalArgs(node, ctx), ctx); return st.count ? st.min : 0;
        case 'PRODUCT':
          st = statsOf(evalArgs(node, ctx), ctx); return st.count ? st.product : 0;
        case 'COUNT': {
          var cnt = 0;
          evalArgs(node, ctx).forEach(function (val) {
            if (isArr(val)) {
              val.data.forEach(function (c) { if (typeof c === 'number') cnt++; });
            } else {
              var s = scalar(val, ctx);
              if (typeof s === 'number' || typeof s === 'boolean') cnt++;
              else if (typeof s === 'string' && parseNumberString(s) !== null) cnt++;
            }
          });
          return cnt;
        }
        case 'COUNTA': {
          var cntA = 0;
          evalArgs(node, ctx).forEach(function (val) {
            if (isArr(val)) {
              val.data.forEach(function (c) { if (c !== null && c !== undefined) cntA++; });
            } else if (scalar(val, ctx) !== null) cntA++;
          });
          return cntA;
        }
        case 'COUNTBLANK': {
          var cntB = 0;
          evalArgs(node, ctx).forEach(function (val) {
            if (isArr(val)) {
              val.data.forEach(function (c) { if (c === null || c === undefined || c === '') cntB++; });
            } else {
              var s = scalar(val, ctx);
              if (s === null || s === '') cntB++;
            }
          });
          return cntB;
        }
        case 'LARGE': case 'SMALL': {
          var kNum = intArg(node, ctx, 1);
          nums = collectNumbers([evalNode(args[0], ctx)], ctx);
          if (kNum < 1 || kNum > nums.length) fail('#NUM!');
          nums.sort(function (a, b) { return a - b; });
          return fn === 'SMALL' ? nums[kNum - 1] : nums[nums.length - kNum];
        }
        case 'MEDIAN': {
          nums = collectNumbers(evalArgs(node, ctx), ctx);
          if (!nums.length) fail('#NUM!');
          nums.sort(function (a, b) { return a - b; });
          var mid = Math.floor(nums.length / 2);
          return nums.length % 2 ? nums[mid] : (nums[mid - 1] + nums[mid]) / 2;
        }
        case 'STDEV': case 'STDEV.S': case 'STDEVA':
          return stdevOf(collectNumbers(evalArgs(node, ctx), ctx), true);
        case 'STDEVP': case 'STDEV.P': case 'STDEVPA':
          return stdevOf(collectNumbers(evalArgs(node, ctx), ctx), false);
        case 'VAR': case 'VAR.S': case 'VARA':
          return varianceOf(collectNumbers(evalArgs(node, ctx), ctx), true);
        case 'VARP': case 'VAR.P': case 'VARPA':
          return varianceOf(collectNumbers(evalArgs(node, ctx), ctx), false);

        /* رياضيات مفردة (تُبثّ على المصفوفات) */
        case 'ABS': return scalarFn(evalArgs(node, ctx), ctx, function (x) { return Math.abs(toNumber(x)); });
        case 'SIGN': return scalarFn(evalArgs(node, ctx), ctx, function (x) { var n = toNumber(x); return n > 0 ? 1 : n < 0 ? -1 : 0; });
        case 'INT': return scalarFn(evalArgs(node, ctx), ctx, function (x) { return Math.floor(toNumber(x)); });
        case 'TRUNC': return scalarFn(evalArgs(node, ctx), ctx, function (x, d) {
          var p = Math.pow(10, d == null ? 0 : Math.trunc(toNumber(d)));
          return Math.trunc(toNumber(x) * p) / p;
        });
        case 'ROUND': return scalarFn(evalArgs(node, ctx), ctx, function (x, d) {
          return roundHalfAway(toNumber(x), d == null ? 0 : Math.trunc(toNumber(d)));
        });
        case 'ROUNDUP': return scalarFn(evalArgs(node, ctx), ctx, function (x, d) {
          var n = toNumber(x), p = Math.pow(10, d == null ? 0 : Math.trunc(toNumber(d)));
          return (n < 0 ? -1 : 1) * Math.ceil(Math.abs(n) * p - 1e-9) / p;
        });
        case 'ROUNDDOWN': return scalarFn(evalArgs(node, ctx), ctx, function (x, d) {
          var n = toNumber(x), p = Math.pow(10, d == null ? 0 : Math.trunc(toNumber(d)));
          return Math.trunc(n * p) / p;
        });
        case 'MOD': return scalarFn(evalArgs(node, ctx), ctx, function (x, y) {
          var a = toNumber(x), b = toNumber(y);
          if (b === 0) fail('#DIV/0!');
          return a - b * Math.floor(a / b);
        });
        case 'POWER': return scalarFn(evalArgs(node, ctx), ctx, function (x, y) {
          return binaryScalar('^', x, y);
        });
        case 'SQRT': return scalarFn(evalArgs(node, ctx), ctx, function (x) {
          var n = toNumber(x); if (n < 0) fail('#NUM!'); return Math.sqrt(n);
        });
        case 'EXP': return scalarFn(evalArgs(node, ctx), ctx, function (x) { return Math.exp(toNumber(x)); });
        case 'LN': return scalarFn(evalArgs(node, ctx), ctx, function (x) {
          var n = toNumber(x); if (n <= 0) fail('#NUM!'); return Math.log(n);
        });
        case 'LOG10': return scalarFn(evalArgs(node, ctx), ctx, function (x) {
          var n = toNumber(x); if (n <= 0) fail('#NUM!'); return Math.log10(n);
        });
        case 'LOG': return scalarFn(evalArgs(node, ctx), ctx, function (x, b) {
          var n = toNumber(x), base = b == null ? 10 : toNumber(b);
          if (n <= 0 || base <= 0 || base === 1) fail('#NUM!');
          return Math.log(n) / Math.log(base);
        });
        case 'CEILING': case 'CEILING.MATH': return scalarFn(evalArgs(node, ctx), ctx, function (x, s) {
          var sig = s == null ? 1 : toNumber(s);
          if (sig === 0) return 0;
          return Math.ceil(toNumber(x) / sig) * sig;
        });
        case 'FLOOR': case 'FLOOR.MATH': return scalarFn(evalArgs(node, ctx), ctx, function (x, s) {
          var sig = s == null ? 1 : toNumber(s);
          if (sig === 0) return 0;
          return Math.floor(toNumber(x) / sig) * sig;
        });
        case 'MROUND': return scalarFn(evalArgs(node, ctx), ctx, function (x, s) {
          var sig = toNumber(s);
          if (sig === 0) return 0;
          return roundHalfAway(toNumber(x) / sig, 0) * sig;
        });
        case 'GCD': case 'LCM': {
          nums = collectNumbers(evalArgs(node, ctx), ctx).map(function (n) { return Math.abs(Math.trunc(n)); });
          var g = nums.reduce(function (a, b) {
            while (b) { var t = a % b; a = b; b = t; } return a;
          }, 0);
          if (fn === 'GCD') return g;
          return nums.reduce(function (a, b) { return a === 0 || b === 0 ? 0 : Math.abs(a * b) / gcd2(a, b); }, 1);
        }
        case 'PI': return Math.PI;
        case 'RAND': return Math.random();
        case 'RANDBETWEEN': {
          var lo = intArg(node, ctx, 0), hi = intArg(node, ctx, 1);
          return lo + Math.floor(Math.random() * (hi - lo + 1));
        }

        /* نصوص */
        case 'VALUE': return scalarFn(evalArgs(node, ctx), ctx, function (x) {
          if (typeof x === 'number') return x;
          if (typeof x === 'string') {
            if (x.trim() === '') fail('#VALUE!');
            var n = parseNumberString(x);
            if (n === null) fail('#VALUE!');
            return n;
          }
          fail('#VALUE!');
        });
        case 'TEXT': return scalarFn(evalArgs(node, ctx), ctx, function (x, f) {
          return formatText(x, toText(f), opts.monthNames);
        });
        case 'FIXED': return scalarFn(evalArgs(node, ctx), ctx, function (x, d, nc) {
          return fixedText(toNumber(x), d == null ? 2 : Math.trunc(toNumber(d)), nc == null ? false : toBool(nc));
        });
        case 'LEN': return scalarFn(evalArgs(node, ctx), ctx, function (x) { return toText(x).length; });
        case 'UPPER': return scalarFn(evalArgs(node, ctx), ctx, function (x) { return toText(x).toUpperCase(); });
        case 'LOWER': return scalarFn(evalArgs(node, ctx), ctx, function (x) { return toText(x).toLowerCase(); });
        case 'PROPER': return scalarFn(evalArgs(node, ctx), ctx, function (x) {
          return toText(x).toLowerCase().replace(/(^|[^A-Za-z\u00C0-\u024F])([A-Za-z\u00C0-\u024F])/g,
            function (_, pre, ch) { return pre + ch.toUpperCase(); });
        });
        case 'TRIM': return scalarFn(evalArgs(node, ctx), ctx, function (x) {
          return toText(x).replace(/[  ]/g, ' ').replace(/ +/g, ' ').replace(/^ | $/g, '');
        });
        case 'CLEAN': return scalarFn(evalArgs(node, ctx), ctx, function (x) {
          return toText(x).replace(/[\x00-\x1F]/g, '');
        });
        case 'LEFT': return scalarFn(evalArgs(node, ctx), ctx, function (x, n) {
          var cnt = n == null ? 1 : Math.trunc(toNumber(n));
          if (cnt < 0) fail('#VALUE!');
          return toText(x).slice(0, cnt);
        });
        case 'RIGHT': return scalarFn(evalArgs(node, ctx), ctx, function (x, n) {
          var cnt = n == null ? 1 : Math.trunc(toNumber(n));
          if (cnt < 0) fail('#VALUE!');
          var s = toText(x);
          return cnt === 0 ? '' : s.slice(-cnt);
        });
        case 'MID': return scalarFn(evalArgs(node, ctx), ctx, function (x, start, n) {
          var st2 = Math.trunc(toNumber(start)), cnt = Math.trunc(toNumber(n));
          if (st2 < 1 || cnt < 0) fail('#VALUE!');
          return toText(x).slice(st2 - 1, st2 - 1 + cnt);
        });
        case 'REPT': return scalarFn(evalArgs(node, ctx), ctx, function (x, n) {
          var cnt = Math.trunc(toNumber(n));
          if (cnt < 0) fail('#VALUE!');
          var s = toText(x).repeat(cnt);
          if (s.length > 32767) fail('#VALUE!');
          return s;
        });
        case 'EXACT': return scalarFn(evalArgs(node, ctx), ctx, function (a, b) {
          return toText(a) === toText(b);
        });
        case 'SEARCH': case 'FIND': return scalarFn(evalArgs(node, ctx), ctx, function (pat, text, start) {
          var p = toText(pat), t = toText(text);
          var from = start == null ? 1 : Math.trunc(toNumber(start));
          if (from < 1 || from > t.length + 1) fail('#VALUE!');
          if (fn === 'FIND') {
            var at = t.indexOf(p, from - 1);
            if (at < 0) fail('#VALUE!');
            return at + 1;
          }
          var m = searchRegex(p).exec(t.slice(from - 1));
          if (!m) fail('#VALUE!');
          return from + m.index;
        });
        case 'SUBSTITUTE': return scalarFn(evalArgs(node, ctx), ctx, function (text, oldT, newT, inst) {
          var t = toText(text), o = toText(oldT), nw = toText(newT);
          if (o === '') return t;
          if (inst == null) return t.split(o).join(nw);
          var want = Math.trunc(toNumber(inst));
          if (want < 1) fail('#VALUE!');
          var pos = -1, from = 0;
          for (var k3 = 0; k3 < want; k3++) {
            pos = t.indexOf(o, from);
            if (pos < 0) return t;
            from = pos + o.length;
          }
          return t.slice(0, pos) + nw + t.slice(pos + o.length);
        });
        case 'REPLACE': return scalarFn(evalArgs(node, ctx), ctx, function (text, start, n, newT) {
          var t = toText(text), st3 = Math.trunc(toNumber(start)), cnt = Math.trunc(toNumber(n));
          if (st3 < 1 || cnt < 0) fail('#VALUE!');
          return t.slice(0, st3 - 1) + toText(newT) + t.slice(st3 - 1 + cnt);
        });
        case 'CHAR': return scalarFn(evalArgs(node, ctx), ctx, function (x) {
          var n = Math.trunc(toNumber(x));
          if (n < 1 || n > 255) fail('#VALUE!');
          return String.fromCharCode(n);
        });
        case 'UNICHAR': return scalarFn(evalArgs(node, ctx), ctx, function (x) {
          return String.fromCodePoint(Math.trunc(toNumber(x)));
        });
        case 'CODE': case 'UNICODE': return scalarFn(evalArgs(node, ctx), ctx, function (x) {
          var s = toText(x);
          if (!s) fail('#VALUE!');
          return fn === 'CODE' ? s.charCodeAt(0) : s.codePointAt(0);
        });
        case 'CONCATENATE': case 'CONCAT': {
          var out = '';
          evalArgs(node, ctx).forEach(function (val) {
            if (isArr(val)) val.data.forEach(function (c) { out += toText(c); });
            else out += toText(scalar(val, ctx));
          });
          return out;
        }
        case 'TEXTJOIN': {
          var delim = textArg(node, ctx, 0);
          var ignoreEmpty = boolArg(node, ctx, 1, false);
          var parts = [];
          for (i = 2; i < args.length; i++) {
            v = evalNode(args[i], ctx);
            if (isArr(v)) v.data.forEach(function (c) { parts.push(toText(c)); });
            else parts.push(toText(scalar(v, ctx)));
          }
          if (ignoreEmpty) parts = parts.filter(function (p) { return p !== ''; });
          return parts.join(delim);
        }
        case 'HYPERLINK':
          return args.length > 1 ? textArg(node, ctx, 1) : textArg(node, ctx, 0);
        case 'ADDRESS': {
          var arow = intArg(node, ctx, 0), acol = intArg(node, ctx, 1);
          var absNum = args.length > 2 ? intArg(node, ctx, 2) : 1;
          var colPart = (absNum === 1 || absNum === 3 ? '$' : '') + numToCol(acol);
          var rowPart = (absNum === 1 || absNum === 2 ? '$' : '') + arow;
          var sheetPart = args.length > 4 ? "'" + textArg(node, ctx, 4).replace(/'/g, "''") + "'!" : '';
          return sheetPart + colPart + rowPart;
        }

        /* تواريخ */
        case 'DATEVALUE': return scalarFn(evalArgs(node, ctx), ctx, function (x) {
          if (typeof x === 'number') return Math.floor(x);
          var s = parseDateString(toText(x));
          if (s === null) fail('#VALUE!');
          return s;
        });
        case 'TIMEVALUE': return scalarFn(evalArgs(node, ctx), ctx, function (x) {
          var t = parseTimeString(toText(x));
          if (t === null) fail('#VALUE!');
          return t;
        });
        case 'DATE': {
          var yy = intArg(node, ctx, 0), mo = intArg(node, ctx, 1), dd = intArg(node, ctx, 2);
          if (yy >= 0 && yy < 1900) yy += 1900;
          var dt = new Date(Date.UTC(yy, mo - 1, dd));
          var serial = dateToSerial(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
          if (serial < 1) fail('#NUM!');
          return serial;
        }
        case 'TIME': {
          var hh = numArg(node, ctx, 0), mi = numArg(node, ctx, 1), ss = numArg(node, ctx, 2);
          var frac = (hh * 3600 + mi * 60 + ss) / 86400;
          if (frac < 0) fail('#NUM!');
          return frac % 1;
        }
        case 'DAY': case 'MONTH': case 'YEAR':
        case 'HOUR': case 'MINUTE': case 'SECOND': {
          return scalarFn(evalArgs(node, ctx), ctx, function (x) {
            var serial = toSerial(x);
            if (serial < 0) fail('#NUM!');
            if (serial < 1 && (fn === 'DAY' || fn === 'MONTH' || fn === 'YEAR')) {
              return fn === 'DAY' ? 0 : fn === 'MONTH' ? 1 : 1900;
            }
            var p = serialToDate(serial);
            switch (fn) {
              case 'DAY': return p.d;
              case 'MONTH': return p.m;
              case 'YEAR': return p.y;
              case 'HOUR': return p.hh;
              case 'MINUTE': return p.mm;
              case 'SECOND': return p.ss;
            }
          });
        }
        case 'WEEKDAY': return scalarFn(evalArgs(node, ctx), ctx, function (x, type) {
          var serial = Math.floor(toSerial(x));
          var dow = ((serial % 7) + 7) % 7; // 0=الأحد (serial 1 = الأحد 01/01/1900)
          var t = type == null ? 1 : Math.trunc(toNumber(type));
          if (t === 1) return dow + 1;
          if (t === 2) return ((dow + 6) % 7) + 1;
          if (t === 3) return (dow + 6) % 7;
          fail('#NUM!');
        });
        case 'EDATE': case 'EOMONTH': return scalarFn(evalArgs(node, ctx), ctx, function (x, months) {
          var serial = toSerial(x);
          var p = serialToDate(serial);
          var totalMonths = p.y * 12 + (p.m - 1) + Math.trunc(toNumber(months));
          var ny = Math.floor(totalMonths / 12), nm = totalMonths % 12 + 1;
          var lastDay = new Date(Date.UTC(ny, nm, 0)).getUTCDate();
          var nd = fn === 'EOMONTH' ? lastDay : Math.min(p.d, lastDay);
          return dateToSerial(ny, nm, nd) + p.frac;
        });
        case 'TODAY': case 'NOW': {
          var now = typeof opts.now === 'function' ? opts.now() : new Date();
          var todaySerial = dateToSerial(now.getFullYear(), now.getMonth() + 1, now.getDate());
          if (fn === 'TODAY') return todaySerial;
          return todaySerial + (now.getHours() * 3600 + now.getMinutes() * 60 + now.getSeconds()) / 86400;
        }
        case 'N': {
          v = scalar(evalSafe(args[0], ctx), ctx);
          if (typeof v === 'number') return v;
          if (typeof v === 'boolean') return v ? 1 : 0;
          return 0;
        }
        case 'T': {
          v = scalar(evalSafe(args[0], ctx), ctx);
          return typeof v === 'string' ? v : '';
        }
        case 'TYPE': {
          v = evalSafe(args[0], ctx);
          if (isArr(v)) return 64;
          if (isErr(v)) return 16;
          if (typeof v === 'number') return 1;
          if (typeof v === 'string') return 2;
          if (typeof v === 'boolean') return 4;
          return 1;
        }
        default:
          fail('#NAME?');
      }
    }
    function gcd2(a, b) { while (b) { var t = a % b; a = b; b = t; } return a; }
    function statsOfNums(nums) {
      var st = { sum: 0, count: 0, max: -Infinity, min: Infinity, product: 1 };
      nums.forEach(function (n) { addNum(st, n); });
      return st;
    }
    function varianceOf(nums, sample) {
      if (nums.length < (sample ? 2 : 1)) fail('#DIV/0!');
      var mean = nums.reduce(function (a, b) { return a + b; }, 0) / nums.length;
      var ss = nums.reduce(function (a, b) { return a + (b - mean) * (b - mean); }, 0);
      return ss / (nums.length - (sample ? 1 : 0));
    }
    function stdevOf(nums, sample) { return Math.sqrt(varianceOf(nums, sample)); }
    function toSerial(x) {
      if (typeof x === 'number') return x;
      if (typeof x === 'string') {
        var s = parseDateString(x);
        if (s !== null) return s;
        var n = parseNumberString(x);
        if (n !== null) return n;
      }
      if (x === null || x === undefined || x === '') return 0;
      fail('#VALUE!');
    }
    function searchRegex(pattern) {
      var out = '';
      for (var i = 0; i < pattern.length; i++) {
        var ch = pattern.charAt(i);
        if (ch === '~' && i + 1 < pattern.length && '*?~'.indexOf(pattern.charAt(i + 1)) >= 0) {
          out += escapeRe(pattern.charAt(++i));
        } else if (ch === '*') out += '[\\s\\S]*';
        else if (ch === '?') out += '[\\s\\S]';
        else out += escapeRe(ch);
      }
      return new RegExp(out, 'i');
    }
    function exactPos(lookup, keys) {
      for (var i = 0; i < keys.length; i++) {
        if (exactEqual(keys[i], lookup, true)) return i;
      }
      return -1;
    }
    function approxPos(lookup, keys) {
      // أكبر قيمة <= lookup بافتراض ترتيب تصاعدي
      var lo = 0, hi = keys.length - 1, ans = -1;
      while (lo <= hi) {
        var mid = (lo + hi) >> 1;
        var cmp;
        try { cmp = compareValues(keys[mid], lookup); }
        catch (e) { if (e instanceof XErr) fail('#N/A'); throw e; }
        if (cmp <= 0) { ans = mid; lo = mid + 1; } else hi = mid - 1;
      }
      return ans;
    }
    function matchIn(lookup, data, type) {
      if (type === 0) {
        var pos = exactPos(lookup, data);
        if (pos < 0) fail('#N/A');
        return pos + 1;
      }
      if (type === 1) {
        var p1 = approxPos(lookup, data);
        if (p1 < 0) fail('#N/A');
        return p1 + 1;
      }
      if (type === -1) {
        // ترتيب تنازلي: أصغر قيمة >= lookup
        var lo = 0, hi = data.length - 1, ans = -1;
        while (lo <= hi) {
          var mid = (lo + hi) >> 1;
          var cmp = compareValues(data[mid], lookup);
          if (cmp >= 0) { ans = mid; lo = mid + 1; } else hi = mid - 1;
        }
        if (ans < 0) fail('#N/A');
        return ans + 1;
      }
      fail('#VALUE!');
    }

    /* ----- الواجهة العامة ----- */
    function clearCache(all) {
      rangeCache.clear();
      indexCache.clear();
      rangeCacheCellCount = 0;
      if (all) astCache.clear();
    }
    function evaluate(formula, sheetName, row, col, evalOpts) {
      if (typeof formula !== 'string') {
        return formula === undefined ? 0 : formula;
      }
      if (evalOpts && evalOpts.fresh) clearCache(false);
      if (evalDepth >= maxDepth) return { error: '#VALUE!' }; // حماية دائرية/تكرار
      stats.evaluations++;
      evalDepth++;
      try {
        var ctx = {
          sheet: sheetName, row: row || 1, col: col || 1, depth: 0
        };
        var result = evalNode(compile(formula), ctx);
        if (isArr(result)) result = scalar(result, ctx);
        if (result === null || result === undefined) return 0;
        if (isErr(result)) return { error: result.error };
        return result;
      } catch (e) {
        if (e instanceof XErr) return { error: e.error };
        if (e instanceof RangeError) return { error: '#VALUE!' };
        throw e;
      } finally {
        evalDepth--;
      }
    }
    return {
      evaluate: evaluate,
      clearCache: clearCache,
      invalidate: clearCache,
      parse: function (formula) { return compile(formula); },
      _stats: function () {
        return {
          evaluations: stats.evaluations,
          astCache: astCache.size,
          rangeCache: rangeCache.size,
          rangeCacheCells: rangeCacheCellCount,
          indexCache: indexCache.size,
          indexBuilds: stats.indexBuilds,
          rangeReads: stats.rangeReads
        };
      },
      version: VERSION
    };
  }

  return { createEngine: createEngine, version: VERSION };
});
