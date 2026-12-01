/* ═══════════════════════════════════════════════════════════════
   محرّك تقارير مذكرات التسوية — راكان
   نموذج بيانات واحد لكل تقرير ← ورقة طباعة A4 (HTML) + Excel منسّق + CSV
   ═══════════════════════════════════════════════════════════════ */
'use strict';
window.RR = (() => {
  const SEC = ['bank_credits', 'book_credits', 'bank_debits', 'book_debits'];
  const SEC_T = { bank_credits: 'يضاف إلى مدين الدفاتر', book_credits: 'يخصم من دائن الدفاتر', bank_debits: 'يضاف إلى دائن الدفاتر', book_debits: 'يخصم من مدين الدفاتر' };
  const SEC_X = { bank_credits: 'إيداعات ظاهرة بكشف المصرف وغير مقيدة بالدفاتر', book_credits: 'مدفوعات مقيدة بالدفاتر ولم تظهر بكشف المصرف', bank_debits: 'خصومات ظاهرة بكشف المصرف وغير مقيدة بالدفاتر', book_debits: 'إيداعات مقيدة بالدفاتر ولم تظهر بكشف المصرف' };
  const SIGN = k => (k === 'bank_credits' || k === 'book_credits') ? '+' : '−';
  const AGE = [['حتى 30 يوماً', 0, 30], ['31–90 يوماً', 31, 90], ['91–180 يوماً', 91, 180], ['181–365 يوماً', 181, 365], ['أكثر من سنة', 366, 1e9]];
  const TYPES = {
    pos: { t: 'موقف المصارف', g: 'لوحة الموقف', d: 'حالة كل مصرف وقسم — للطباعة والعرض في المكتب' },
    st: { t: 'الموقف المستقل ونقاط البيع', g: 'لوحة الموقف', d: 'مصارف الزهراء ونقاط البيع POS لكل جهة' },
    cs: { t: 'الملخص التجميعي', g: 'تجميعية', d: 'موقف كل مصرف + الأقسام + الأعمار' },
    cd: { t: 'التفصيلي التجميعي', g: 'تجميعية', d: 'كل البنود لكل المصارف' },
    ss: { t: 'ملخص قسم', g: 'حسب القسم', d: 'توزيع القسم على المصارف + أكبر البنود' },
    sd: { t: 'تفصيلي قسم', g: 'حسب القسم', d: 'كل حركات القسم مجمّعة حسب المصرف' },
    bsum: { t: 'ملخص مصرف', g: 'حسب المصرف', d: 'مذكرة رسمية في صفحة واحدة' },
    bdet: { t: 'تفصيلي مصرف', g: 'حسب المصرف', d: 'المذكرة كاملة بكل البنود' },
    overdue: { t: 'البنود المتأخرة', g: 'متابعة', d: 'البنود الأقدم من عدد أيام تختاره' },
  };
  const DEFAULT_SETTINGS = {
    company: 'راكان لاستيراد المواد الغذائية والتوزيع',
    prefix: 'ت.م',
    showSignatures: true,
    signatures: [
      { role: 'أعدّه', name: 'أحمد العكاري', title: 'رئيس قسم التسوية المصرفية', show: true },
      { role: 'اعتمده', name: 'علي عقيلة', title: 'المدير المالي', show: true },
      { role: 'اطّلع عليه', name: 'عبدالرؤوف بعيشو', title: 'المدير التنفيذي', show: true },
    ],
    memo: { show: true, from: 'أحمد العكاري — رئيس قسم التسوية المصرفية', to: 'الأستاذ علي عقيلة — المدير المالي' },
    overdueDays: 90,
    followDays: 30,
    freshDays: 15,
    staleDays: 30,
  };

  /* ───────── أدوات ───────── */
  const esc = s => String(s ?? '').replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
  const fmt = (v, d = 3) => Number(v || 0).toLocaleString('en-US', { minimumFractionDigits: d, maximumFractionDigits: d });
  const dmy = s => s ? s.split('-').reverse().join('/') : '—';
  const sec = (b, k) => (b.sections || []).find(s => s.key === k) || { key: k, items: [], total: 0, count: 0, sign: SIGN(k) === '+' ? 'add' : 'sub' };
  const addTot = b => SEC.filter(k => SIGN(k) === '+').reduce((a, k) => a + sec(b, k).total, 0);
  const subTot = b => SEC.filter(k => SIGN(k) === '−').reduce((a, k) => a + sec(b, k).total, 0);
  const itemsOf = b => SEC.flatMap(k => sec(b, k).items.map(it => ({ ...it, sec: k })));
  const oldest = its => its.filter(i => i.date).sort((a, c) => a.date < c.date ? -1 : 1)[0];
  const bucket = its => AGE.map(([l, a, z]) => { const x = its.filter(i => i.age != null && i.age >= a && i.age <= z); return { l, n: x.length, v: x.reduce((s, i) => s + i.amount, 0) }; });
  const sum = (arr, f) => arr.reduce((a, x) => a + f(x), 0);
  const range = bs => [bs.map(b => b.period[0]).filter(Boolean).sort()[0], bs.map(b => b.period[1]).filter(Boolean).sort().at(-1)];

  /* ───────── كتل البناء ───────── */
  const H2 = (text, aside, sign) => ({ t: 'h2', text, aside, sign });
  const H3 = (text, aside, sign) => ({ t: 'h3', text, aside, sign });
  const TBL = (cols, rows, foot, cls) => ({ t: 'table', cols, rows, foot, cls });
  const C = (h, k, type = 'text', o = {}) => ({ h, k, type, ...o });
  const itemCols = (withBank) => [
    C('#', 'n', 'int', { w: 28, xw: 6, center: true }),
    ...(withBank ? [C('المصرف', 'bank', 'bank', { xw: 14 })] : []),
    C('التاريخ', 'date', 'date', { w: 70, xw: 12, center: true }),
    C('البيان', 'desc', 'wrap', { xw: 58 }),
    C('الرقم المرجعي', 'ref', 'ref', { w: 120, xw: 30 }),
    C('العمر (يوم)', 'age', 'age', { w: 56, xw: 11, center: true }),
    C('المبلغ', 'amount', 'money', { w: 110, xw: 18 }),
  ];
  const itemRows = (its, withBank) => its.map((it, i) => ({ n: i + 1, bank: it.bank, date: it.date, desc: it.desc, note: it.note, ref: it.ref, age: it.age, amount: it.amount }));
  const itemsTable = (its, label, withBank) => its.length
    ? TBL(itemCols(withBank), itemRows(its, withBank), { label: `${label} (${its.length} بنداً)`, sum: ['amount'] }, 'items')
    : { t: 'empty', text: 'لا توجد بنود معلّقة — تمت تسوية هذا القسم بالكامل' };
  const reconTable = b => TBL([C('البيان', 'label', 'label'), C('المبلغ', 'amount', 'money', { w: 150, xw: 20 })], [
    { label: `رصيد الإقفال الدفتري في ${dmy(b.period[1])}`, amount: b.summary.book_closing, _cls: 'grp' },
    ...SEC.map(k => ({ label: `${SIGN(k)} ${SEC_T[k]} (${sec(b, k).count} بنداً)`, sign: SIGN(k), amount: SIGN(k) === '+' ? sec(b, k).total : -sec(b, k).total })),
    { label: 'الرصيد الدفتري المعدّل', amount: b.check.book, _cls: 'subt' },
    { label: 'رصيد كشف المصرف', amount: b.check.bank },
  ], { label: 'الفرق', vals: { amount: b.check.book - b.check.bank }, ok: b.integrity && b.integrity.balanced }, 'recon');
  const movesTable = b => TBL([C('البيان', 'label', 'label'), C('المبلغ', 'amount', 'money', { w: 150, xw: 20 })], [
    { label: 'الرصيد الافتتاحي الدفتري', amount: b.summary.opening },
    { label: 'إجمالي حركة المدين', amount: b.summary.debit_mov },
    { label: 'إجمالي حركة الدائن', amount: -b.summary.credit_mov },
  ], { label: 'رصيد الإقفال الدفتري', vals: { amount: b.summary.book_closing } }, 'recon');
  const agingTable = (rowsSpec) => TBL([C(rowsSpec.first, 'name', 'bank', { xw: 16 }), ...AGE.map((a, i) => C(a[0], 'a' + i, 'money0c', { xw: 15 })), ...(rowsSpec.extra || [])],
    rowsSpec.rows, rowsSpec.foot);


  /* ───────── الموقف المستقل ونقاط البيع (ملف «موقف مصارف الزهراء و حركات نقاط البيع») ───────── */
  const BANK_IDS = { 'النوران': 'nuran', 'التجاري': 'tejari', 'التجاري الوطني': 'tejari', 'الاسلامي': 'islamic', 'الاسلامي الليبي': 'islamic', 'الجمهورية': 'jumhouria',
    'الاندلس': 'andalus', 'اليقين': 'yaqeen', 'الصحاري': 'sahara', 'المتحد': 'muttahid', 'المتحد للتجارة والاستثمار': 'muttahid', 'الواحة': 'waha', 'الوحدة': 'wahda' };
  const bankKey = n => String(n || '').replace(/[إأآ]/g, 'ا').replace(/ـ/g, '').replace(/^\s*(مصرف|مصر|بنك)\s+/, '').split(/\s*[-–(]/)[0].trim();
  const bankLogo = n => { const k = bankKey(n), id = BANK_IDS[k] || BANK_IDS[k.split(' ')[0]]; return id ? `assets/banks/${id}.webp` : ''; };
  const bankShort = n => bankKey(n).replace(/[اإأ]/g, m => m) || n;
  const NO_PROB = /^(لا\s*توجد|لايوجد|لا\s*يوجد|لا شيء|-|—|0)?$/;
  function stModel(D, o = {}) {
    const st = D && D.status; if (!st || !st.groups) return null;
    const FR = Number(o.fresh || 15), STL = Math.max(FR + 1, Number(o.stale || 30));
    const td = o.today ? new Date(o.today + 'T00:00:00') : new Date(); td.setHours(0, 0, 0, 0);
    const it = x => {
      const days = x.date ? Math.max(0, Math.round((td - new Date(x.date + 'T00:00:00')) / 864e5)) : null;
      const k = days == null ? 'pr' : days <= FR ? 'ok' : days <= STL ? 'wa' : 'la';
      const prob = NO_PROB.test((x.problems || '').trim()) ? '' : x.problems.trim();
      return { ...x, short: String(x.bank || '').replace(/^\s*(مصرف|مصر|بنك)\s+/, '').trim() || x.bank, logo: bankLogo(x.bank), days, k, label: days == null ? (x.text || 'لا يوجد تاريخ') : { ok: 'محدّثة', wa: 'تقترب', la: 'متأخرة' }[k], prob };
    };
    const banks = st.groups.filter(g => g.kind === 'banks').map(g => ({ ...g, items: g.items.map(it) }));
    const pos = st.groups.filter(g => g.kind === 'pos').map(g => ({ ...g, items: g.items.map(it) }));
    const allPos = pos.flatMap(g => g.items.map(x => ({ ...x, entity: g.entity })));
    const allBanks = banks.flatMap(g => g.items);
    const cnt = a => ({ ok: a.filter(x => x.k === 'ok').length, wa: a.filter(x => x.k === 'wa').length, la: a.filter(x => x.k === 'la').length, pr: a.filter(x => x.k === 'pr').length, prob: a.filter(x => x.prob).length });
    const p2 = n => String(n).padStart(2, '0');
    return { banks, pos, allPos, allBanks, cb: cnt(allBanks), cp: cnt(allPos), FR, STL, file: st.file, error: st.error,
      today: `${p2(td.getDate())}/${p2(td.getMonth() + 1)}/${td.getFullYear()}`,
      oldestPos: allPos.filter(x => x.days != null).sort((a, c) => c.days - a.days)[0] };
  }

  /* ───────── بناء التقارير ───────── */
  function build(type, D, o = {}) {
    const all = D.banks.filter(b => b.check);
    const bs = o.banks && o.banks.length ? all.filter(b => o.banks.includes(b.bank.id)) : all;
    const bank = all.find(b => b.bank.id === o.bank) || all[0];
    const k = SEC.includes(o.section) ? o.section : 'bank_credits';
    const days = Number(o.days || 90);
    const M = { type, sheets: [], kpis: [], period: range(bs), banksLabel: bs.map(b => b.bank.short).join('، ') };
    const one = (name, blocks) => M.sheets.push({ name, blocks });

    if (type === 'cs') {
      const its = bs.flatMap(itemsOf), old = its.filter(i => i.age > 365), ok = bs.filter(b => b.integrity.balanced).length;
      Object.assign(M, { kicker: 'تقرير ملخص تجميعي — المصارف المختارة', title: 'الموقف الموحّد لمذكرات التسوية المصرفية', sub: 'آخر مذكرة تسوية لكل مصرف كما في ملفات «مذكرة الزهراء»', subject: 'الموقف الموحّد لتسويات الحسابات المصرفية', file: 'الملخص_التجميعي' });
      M.kpis = [{ l: 'إجمالي أرصدة المصارف بعد التسوية', v: sum(bs, b => b.check.bank), t: 'money', s: `${bs.length} حسابات مصرفية` },
        { l: 'المصارف المطابقة', v: `${ok} / ${bs.length}`, t: 'text', s: 'الفرق = صفر' },
        { l: 'البنود المعلّقة', v: its.length, t: 'int', s: `بقيمة ${fmt(sum(its, i => i.amount), 0)} د.ل` },
        { l: 'بنود أقدم من سنة', v: old.length, t: 'int', s: `بقيمة ${fmt(sum(old, i => i.amount), 0)} د.ل` }];
      const blocks = [H2('موقف التسوية لكل مصرف'),
        TBL([C('المصرف', 'bank', 'bank', { sub: 'acct', xw: 16 }), C('رقم الحساب', 'acct', 'text', { only: 'xl', xw: 18 }), C('التسوية', 'memo', 'text', { center: true, sub: 'per', xw: 14 }), C('الفترة', 'per', 'text', { only: 'xl', xw: 24 }),
          C('رصيد الدفاتر', 'closing', 'money', { xw: 17 }), C('يضاف', 'add', 'money', { xw: 16 }), C('يطرح', 'sub', 'money', { xw: 17 }), C('الرصيد المعدّل', 'book', 'money', { xw: 17 }), C('رصيد المصرف', 'bankbal', 'money', { xw: 17 }), C('الفرق', 'diff', 'diff', { xw: 12 })],
          bs.map(b => ({ bank: b.bank.short, acct: b.bank.account, memo: `رقم ${b.memo_no}`, per: `${dmy(b.period[0])} — ${dmy(b.period[1])}`, closing: b.summary.book_closing, add: addTot(b), sub: -subTot(b), book: b.check.book, bankbal: b.check.bank, diff: b.check.book - b.check.bank })),
          { label: 'الإجمالي', sum: ['closing', 'add', 'sub', 'book', 'bankbal', 'diff'] }, 'tight'),
        H2('البنود المعلّقة حسب القسم والمصرف', 'العدد والقيمة'),
        TBL([C('القسم', 'name', 'sec', { xw: 26 }), ...bs.map(b => C(b.bank.short, b.bank.id, 'money0c', { xw: 15 })), C('الإجمالي', 'tot', 'money0c', { strong: true, xw: 16 })],
          SEC.map(kk => { const r = { name: SEC_T[kk], sign: SIGN(kk), tot: { v: sum(bs, b => sec(b, kk).total), n: sum(bs, b => sec(b, kk).count) } }; bs.forEach(b => r[b.bank.id] = { v: sec(b, kk).total, n: sec(b, kk).count }); return r; })),
        H2('أعمار البنود المعلّقة', 'من تاريخ الحركة حتى نهاية فترة المذكرة'),
        agingTable({ first: 'المصرف', rows: bs.map(b => { const x = itemsOf(b), bk = bucket(x), o1 = oldest(x), r = { name: b.bank.short, old: o1 ? o1.date : null, oldAge: o1 ? o1.age : null }; bk.forEach((q, i) => r['a' + i] = { v: q.v, n: q.n }); return r; }),
          extra: [C('أقدم بند', 'old', 'date', { center: true, sub: 'oldAge', xw: 12 })] })];
      if (old.length) blocks.push({ t: 'note', text: `للمتابعة: يوجد ${old.length} بنداً معلّقاً منذ أكثر من سنة بقيمة ${fmt(sum(old, i => i.amount))} د.ل، يُقترح مراجعتها مع المصارف المعنية وتسويتها بقيود تصحيحية.` });
      one('الملخص التجميعي', blocks);
    }

    if (type === 'cd') {
      Object.assign(M, { kicker: 'تقرير تفصيلي تجميعي — المصارف المختارة', title: 'التفاصيل الكاملة لمذكرات التسوية المصرفية', subject: 'تفاصيل مذكرات التسوية المصرفية', file: 'التفصيلي_التجميعي', breakSheets: true });
      one('الملخص', [H2('موقف التسوية لكل مصرف'), TBL([C('المصرف', 'bank', 'bank', { xw: 16 }), C('التسوية', 'memo', 'text', { center: true, xw: 14 }), C('البنود', 'n', 'int', { center: true, xw: 9 }), C('رصيد الدفاتر', 'closing', 'money', { xw: 17 }), C('يضاف', 'add', 'money', { xw: 16 }), C('يطرح', 'sub', 'money', { xw: 17 }), C('رصيد المصرف', 'bankbal', 'money', { xw: 17 })],
        bs.map(b => ({ bank: b.bank.short, memo: `رقم ${b.memo_no}`, n: itemsOf(b).length, closing: b.summary.book_closing, add: addTot(b), sub: -subTot(b), bankbal: b.check.bank })), { label: 'الإجمالي', sum: ['n', 'closing', 'add', 'sub', 'bankbal'] }, 'tight')]);
      bs.forEach((b, i) => one(b.bank.short, [H2(b.bank.name), { t: 'band', b }, reconTable(b),
        ...SEC.flatMap(kk => [H3(SEC_T[kk], SEC_X[kk], SIGN(kk)), itemsTable(sec(b, kk).items, 'إجمالي ' + SEC_T[kk])])]));
    }

    if (type === 'ss' || type === 'sd') {
      const rows = bs.map(b => { const s = sec(b, k); return { b, s, o1: oldest(s.items), bk: bucket(s.items) }; });
      const tot = sum(rows, r => r.s.total), cnt = sum(rows, r => r.s.count);
      const summaryTbl = TBL([C('المصرف', 'name', 'bank', { xw: 16 }), C('عدد البنود', 'n', 'int', { center: true, xw: 11 }), C('إجمالي القسم', 'tot', 'money', { xw: 18 }), C('النسبة', 'pct', 'pct', { center: true, xw: 10 }),
        ...(type === 'ss' ? AGE.map((a, i) => C(a[0], 'a' + i, 'money0', { xw: 14 })) : []), C('أقدم بند', 'old', 'date', { center: true, xw: 12 })],
        rows.map(r => { const o = { name: r.b.bank.short, n: r.s.count, tot: r.s.total, pct: tot ? r.s.total / tot : 0, old: r.o1 ? r.o1.date : null }; r.bk.forEach((q, i) => o['a' + i] = q.v); return o; }),
        { label: 'الإجمالي', sum: ['n', 'tot', 'pct', 'a0', 'a1', 'a2', 'a3', 'a4'] }, type === 'ss' ? 'tight' : '');
      if (type === 'ss') {
        const allIts = rows.flatMap(r => r.s.items.map(i => ({ ...i, bank: r.b.bank.short })));
        Object.assign(M, { kicker: `تقرير ملخص حسب القسم — ${SIGN(k) === '+' ? 'بنود الإضافة' : 'بنود الطرح'}`, title: SEC_T[k], sub: SEC_X[k], subject: `ملخص بنود «${SEC_T[k]}»`, file: `ملخص_قسم_${SEC_T[k]}` });
        M.kpis = [{ l: `إجمالي «${SEC_T[k]}»`, v: tot, t: 'money', s: `${cnt} بنداً في ${rows.filter(r => r.s.count).length} مصارف` },
          { l: 'أكبر بند', v: Math.max(0, ...allIts.map(i => i.amount)), t: 'money' },
          { l: 'بنود أقدم من 90 يوماً', v: allIts.filter(i => i.age > 90).length, t: 'int' },
          { l: 'متوسط عمر البند', v: allIts.length ? Math.round(sum(allIts, i => i.age || 0) / allIts.length) + ' يوماً' : '—', t: 'text' }];
        const top = allIts.sort((a, c) => c.amount - a.amount).slice(0, 10).map((i, n) => ({ ...i, n: n + 1 }));
        one(SEC_T[k], [H2('التوزيع حسب المصرف'), summaryTbl, H2('أكبر 10 بنود في القسم'), top.length ? TBL(itemCols(true), top, null, 'items') : { t: 'empty', text: 'لا توجد بنود' }]);
      } else {
        Object.assign(M, { kicker: 'تقرير تفصيلي حسب القسم — كل الحركات مجمّعة حسب المصرف', title: SEC_T[k], sub: SEC_X[k], subject: `تفاصيل بنود «${SEC_T[k]}» للمصارف المختارة`, file: `تفصيلي_قسم_${SEC_T[k]}` });
        const blocks = [H2('ملخص القسم حسب المصرف'), summaryTbl];
        rows.forEach(r => blocks.push(H2(r.b.bank.name, `${r.s.count} بنداً · ${fmt(r.s.total)} د.ل`), itemsTable(r.s.items, 'إجمالي ' + r.b.bank.short)));
        blocks.push({ t: 'grand', label: `الإجمالي العام لقسم «${SEC_T[k]}» — ${cnt} بنداً`, v: tot });
        one(SEC_T[k], blocks);
        // في Excel: ورقة لكل مصرف إضافة إلى الورقة الجامعة
        M.xlExtra = rows.filter(r => r.s.count).map(r => ({ name: r.b.bank.short, blocks: [H2(`${SEC_T[k]} — ${r.b.bank.name}`), itemsTable(r.s.items, 'الإجمالي')] }));
      }
    }

    if (type === 'bsum' || type === 'bdet') {
      const b = bank, its = itemsOf(b), o1 = oldest(its);
      M.period = [b.period[0], b.period[1]]; M.banksLabel = b.bank.short;
      Object.assign(M, { kicker: type === 'bdet' ? 'تقرير تفصيلي حسب المصرف' : 'تقرير ملخص حسب المصرف', title: `مذكرة تسوية ${b.bank.name}`, sub: `المصدر: ورقة «${b.source_sheet}» من ملف المذكرة`, subject: `مذكرة تسوية ${b.bank.name} — ${b.source_sheet}`, file: `${type === 'bdet' ? 'تفصيلي' : 'ملخص'}_مصرف_${b.bank.short}` });
      M.kpis = [{ l: 'رصيد كشف المصرف', v: b.check.bank, t: 'money', s: b.integrity.balanced ? 'مطابق للرصيد الدفتري المعدّل' : 'يوجد فرق' },
        { l: 'رصيد الإقفال الدفتري', v: b.summary.book_closing, t: 'money' }, { l: 'البنود المعلّقة', v: its.length, t: 'int' },
        { l: 'أقدم بند', v: o1 ? dmy(o1.date) : '—', t: 'text', s: o1 ? `${o1.age} يوماً` : '' }];
      const bk = bucket(its), ag = { name: 'كل الأقسام' }; bk.forEach((q, i) => ag['a' + i] = { v: q.v, n: q.n });
      const blocks = [{ t: 'band', b }, { t: 'cols', a: [H2('حركة الدفاتر خلال الفترة'), movesTable(b)], b: [H2('قائمة التسوية'), reconTable(b)] },
        H2('أعمار البنود المعلّقة'), agingTable({ first: 'البيان', rows: [ag] })];
      if (type === 'bdet') SEC.forEach(kk => blocks.push(H2(SEC_T[kk], SEC_X[kk], SIGN(kk)), itemsTable(sec(b, kk).items, 'إجمالي ' + SEC_T[kk])));
      one(b.bank.short, blocks);
    }

    if (type === 'overdue') {
      const rows = bs.map(b => ({ b, its: itemsOf(b).filter(i => i.age != null && i.age > days).sort((a, c) => c.age - a.age) }));
      const all2 = rows.flatMap(r => r.its), tot = sum(all2, i => i.amount);
      Object.assign(M, { kicker: 'تقرير متابعة', title: `البنود المعلّقة الأقدم من ${days} يوماً`, sub: 'بنود تحتاج متابعة مع المصارف أو قيوداً تصحيحية', subject: `البنود المتأخرة (أكثر من ${days} يوماً)`, file: `البنود_المتأخرة_${days}_يوم` });
      M.kpis = [{ l: 'إجمالي البنود المتأخرة', v: tot, t: 'money', s: `${all2.length} بنداً` }, { l: 'أقدم بند', v: all2.length ? Math.max(...all2.map(i => i.age)) + ' يوماً' : '—', t: 'text' },
        { l: 'منها أكثر من سنة', v: all2.filter(i => i.age > 365).length, t: 'int' }, { l: 'المصارف المعنية', v: rows.filter(r => r.its.length).length, t: 'int' }];
      const blocks = [H2('الملخص حسب المصرف'), TBL([C('المصرف', 'name', 'bank', { xw: 16 }), C('عدد البنود', 'n', 'int', { center: true, xw: 11 }), C('الإجمالي', 'tot', 'money', { xw: 18 }), C('منها أكثر من سنة', 'y', 'int', { center: true, xw: 14 }), C('أقدم بند', 'old', 'date', { center: true, xw: 12 })],
        rows.map(r => ({ name: r.b.bank.short, n: r.its.length, tot: sum(r.its, i => i.amount), y: r.its.filter(i => i.age > 365).length, old: r.its[0] ? r.its[0].date : null })), { label: 'الإجمالي', sum: ['n', 'tot', 'y'] })];
      rows.filter(r => r.its.length).forEach(r => blocks.push(H2(r.b.bank.name, `${r.its.length} بنداً · ${fmt(sum(r.its, i => i.amount))} د.ل`),
        TBL([C('#', 'n', 'int', { w: 28, xw: 6, center: true }), C('القسم', 'secn', 'text', { w: 120, xw: 24 }), C('التاريخ', 'date', 'date', { w: 70, xw: 12, center: true }), C('البيان', 'desc', 'wrap', { xw: 54 }), C('العمر (يوم)', 'age', 'age', { w: 56, xw: 11, center: true }), C('المبلغ', 'amount', 'money', { w: 110, xw: 18 })],
          r.its.map((i, n) => ({ n: n + 1, secn: SEC_T[i.sec], date: i.date, desc: i.desc, note: i.note, age: i.age, amount: i.amount })), { label: 'الإجمالي', sum: ['amount'] }, 'items')));
      one('البنود المتأخرة', blocks);
    }

    if (type === 'sec1') {   // قسم واحد لمصرف واحد — بالبنود الظاهرة في صفحة المصرف
      const b = bank, its = o.items || sec(b, k).items;
      M.period = [b.period[0], b.period[1]]; M.banksLabel = b.bank.short;
      Object.assign(M, { kicker: `قسم من مذكرة تسوية ${b.bank.short}`, title: SEC_T[k], sub: `${b.bank.name} — ${SEC_X[k]}${o.filterNote ? ' · ' + o.filterNote : ''}`, subject: `بنود «${SEC_T[k]}» — ${b.bank.name}`, file: `${b.bank.short}_${SEC_T[k]}` });
      one(SEC_T[k], [{ t: 'band', b }, itemsTable(its, 'الإجمالي')]);
    }

    if (type === 'pos') {
      const OD = days, FU = Math.max(1, Math.min(Number(o.follow || 30), OD - 1)), FR = Number(o.fresh || 15), STL = Math.max(FR + 1, Number(o.stale || 30));
      const lay = ['board', 'formal', 'cards'].includes(o.layout) ? o.layout : 'board';
      const td = o.today ? new Date(o.today + 'T00:00:00') : new Date(); td.setHours(0, 0, 0, 0);
      const RANK = { ok: 0, fr: 1, wa: 2, la: 3 };
      const stat = s0 => {
        const ages = s0.items.map(i => i.age).filter(a => a != null), mx = ages.length ? Math.max(...ages) : 0;
        return { k: s0.count === 0 ? 'ok' : mx > OD ? 'la' : mx > FU ? 'wa' : 'fr', mx, count: s0.count, total: s0.total,
          b1: ages.filter(a => a <= FU).length, b2: ages.filter(a => a > FU && a <= OD).length, b3: ages.filter(a => a > OD).length,
          lateAmt: s0.items.filter(i => i.age > OD).reduce((a, i) => a + i.amount, 0) };
      };
      const rows = bs.map(b => {
        const S = {}; SEC.forEach(kk => S[kk] = stat(sec(b, kk)));
        const ov = SEC.map(kk => S[kk].k).sort((a, c) => RANK[c] - RANK[a])[0];
        const since = b.period[1] ? Math.max(0, Math.round((td - new Date(b.period[1] + 'T00:00:00')) / 864e5)) : null;
        const fk = since == null ? 'la' : since <= FR ? 'ok' : since <= STL ? 'wa' : 'la';
        return { b, S, ov, since, fk, match: Math.abs(b.check.book - b.check.bank) < 0.0005 };
      });
      const allS = rows.flatMap(r => SEC.map(kk => r.S[kk]));
      const K = { n: rows.length, match: rows.filter(r => r.match).length, okSec: allS.filter(x => x.k === 'ok').length, secs: allS.length,
        pend: sum(allS, x => x.count), pendAmt: sum(allS, x => x.total), late: sum(allS, x => x.b3), lateAmt: sum(allS, x => x.lateAmt),
        oldest: rows.map(r => r.b.period[1]).filter(Boolean).sort()[0] };
      const p2 = n => String(n).padStart(2, '0');
      M.pos = { lay, rows, K, OD, FU, FR, STL, today: `${p2(td.getDate())}/${p2(td.getMonth() + 1)}/${td.getFullYear()}` };
      const LN = { board: 'لوحة_المكتب', formal: 'رسمي', cards: 'بطاقات' };
      Object.assign(M, { kicker: { board: 'لوحة موقف المصارف — للعرض في المكتب', formal: 'تقرير موقف — للعرض والمتابعة', cards: 'بطاقة موقف المصارف' }[lay],
        title: lay === 'formal' ? 'موقف التسوية المصرفية لكل مصرف' : 'موقف التسوية المصرفية', file: `موقف_المصارف_${LN[lay]}` });
      // ملاحظات الموقف (تُستخدم في النموذج الرسمي وفي Excel)
      const notes = [];
      const w = rows.map(r => ({ r, kk: SEC.reduce((a, kk) => r.S[kk].mx > r.S[a].mx ? kk : a, SEC[0]) })).sort((a, c) => c.r.S[c.kk].mx - a.r.S[a.kk].mx)[0];
      if (w && w.r.S[w.kk].count) notes.push({ h: 'أقدم بند معلّق', t: `${w.r.b.bank.short} — قسم «${SEC_T[w.kk]}» منذ ${w.r.S[w.kk].mx} يوماً.` });
      const bg = rows.map(r => ({ r, kk: SEC.reduce((a, kk) => r.S[kk].lateAmt > r.S[a].lateAmt ? kk : a, SEC[0]) })).sort((a, c) => c.r.S[c.kk].lateAmt - a.r.S[a.kk].lateAmt)[0];
      if (bg && bg.r.S[bg.kk].lateAmt) notes.push({ h: 'أكبر قيمة متأخرة', t: `${bg.r.b.bank.short} — قسم «${SEC_T[bg.kk]}»`, v: bg.r.S[bg.kk].lateAmt, t2: ` في بنود أقدم من ${OD} يوماً.` });
      const stale = rows.filter(r => r.fk !== 'ok');
      notes.push(stale.length ? { h: 'تسويات تحتاج تحديثاً', t: stale.map(r => `${r.b.bank.short} (آخر تسوية منذ ${r.since} يوماً)`).join('، ') + '.' } : { h: 'تاريخ التسويات', t: `كل المصارف مسوّاة خلال آخر ${FR} يوماً.` });
      notes.push({ h: 'المطابقة', t: K.match === K.n ? 'أرصدة الدفاتر مطابقة لكشوف المصارف في كل المصارف.' : `${K.n - K.match} من ${K.n} مصارف فيها فرق مطابقة: ${rows.filter(r => !r.match).map(r => r.b.bank.short).join('، ')}.` });
      M.pos.notes = notes;
      // نسخة جدولية لـ Excel و CSV
      const STT = { ok: 'مُسوّى', fr: 'ضمن المدة', wa: 'متابعة', la: 'متأخر' };
      M.kpis = [{ l: 'المصارف المتابَعة', v: K.n, t: 'int', s: `${K.match} منها مطابقة` }, { l: 'الأقسام المُسوّاة', v: `${K.okSec} من ${K.secs}`, t: 'text' },
        { l: 'البنود المعلّقة', v: K.pend, t: 'int' }, { l: `بنود أقدم من ${OD} يوماً`, v: K.late, t: 'int', s: `بقيمة ${fmt(K.lateAmt, 2)} د.ل` }];
      one('موقف المصارف', [H2('موقف كل مصرف'),
        TBL([C('المصرف', 'name', 'bank', { xw: 14 }), C('رقم الحساب', 'acct', 'text', { xw: 18 }), C('آخر تسوية', 'end', 'date', { center: true, xw: 12 }), C('المذكرة', 'memo', 'int', { center: true, xw: 9 }), C('منذ (يوم)', 'since', 'int', { center: true, xw: 9 }), C('المطابقة', 'match', 'text', { center: true, xw: 10 }),
          ...SEC.flatMap(kk => [C(`${SIGN(kk)} ${SEC_T[kk]} — الحالة`, kk + '_s', 'text', { center: true, xw: 13 }), C(`${SIGN(kk)} ${SEC_T[kk]} — القيمة`, kk + '_v', 'money0c', { xw: 15 })]), C('الحالة العامة', 'ov', 'text', { center: true, xw: 12 })],
          rows.map(r => { const x = { name: r.b.bank.short, acct: r.b.bank.account, end: r.b.period[1], memo: r.b.memo_no, since: r.since, match: r.match ? 'مطابقة' : 'فرق', ov: STT[r.ov] };
            SEC.forEach(kk => { x[kk + '_s'] = STT[r.S[kk].k]; x[kk + '_v'] = { v: r.S[kk].total, n: r.S[kk].count }; }); return x; })),
        H2('أعمار البنود المعلّقة'),
        agingTable({ first: 'المصرف', rows: rows.map(r => { const bk = bucket(itemsOf(r.b)), x = { name: r.b.bank.short }; bk.forEach((q, i) => x['a' + i] = { v: q.v, n: q.n }); return x; }) }),
        { t: 'note', text: notes.map(n => `${n.h}: ${n.t}${n.v != null ? ' ' + fmt(n.v, 2) + ' د.ل' + (n.t2 || '') : ''}`).join(' — ') },
        { t: 'empty', text: `دليل الحالة: مُسوّى = لا بنود معلّقة · ضمن المدة = كل البنود حتى ${FU} يوماً · متابعة = أقدم بند ${FU + 1}–${OD} يوماً · متأخر = يوجد بند أقدم من ${OD} يوماً` }]);
    }

    if (type === 'st') {
      const S = stModel(D, { fresh: o.fresh, stale: o.stale, today: o.today });
      M.period = null; M.banksLabel = 'مصارف الزهراء ونقاط البيع';
      Object.assign(M, { kicker: 'الموقف المستقل — للعرض والمتابعة', title: 'موقف مصارف الزهراء ونقاط البيع POS', file: 'الموقف_المستقل_ونقاط_البيع', st: S });
      if (S) {
        const ent = S.banks.map(g => g.entity).join('، ');
        M.kpis = [{ l: `مصارف ${ent || 'الزهراء'}`, v: S.allBanks.length, t: 'int', s: S.cb.pr ? `${S.cb.pr} قيد الإجراء` : `${S.cb.ok} محدّثة` },
          { l: 'نقاط البيع POS', v: S.allPos.length, t: 'int', s: `في ${S.pos.length} جهات` },
          { l: `نقاط محدّثة (حتى ${S.FR} يوماً)`, v: S.cp.ok, t: 'int' }, { l: `نقاط متأخرة (أكثر من ${S.STL} يوماً)`, v: S.cp.la, t: 'int' }];
        const blocks = [];
        S.banks.forEach(g => blocks.push(H2(g.title, `${g.items.length} مصارف`), TBL([C('المصرف', 'name', 'bank', { xw: 22 }), C('آخر تسوية', 'date', 'date', { center: true, xw: 14 }), C('منذ (يوم)', 'days', 'int', { center: true, xw: 10 }), C('الحالة', 'label', 'text', { center: true, xw: 16 }), C('المشاكل', 'prob', 'wrap', { xw: 40 })],
          g.items.map(x => ({ name: x.bank, date: x.date, days: x.days ?? '—', label: x.label, prob: x.prob || 'لا توجد' })))));
        blocks.push(H2('نقاط البيع POS حسب الجهة', `${S.allPos.length} نقاط`), TBL([C('الجهة', 'ent', 'bank', { xw: 14 }), C('المصرف', 'name', 'text', { xw: 22 }), C('آخر تسوية', 'date', 'date', { center: true, xw: 14 }), C('منذ (يوم)', 'days', 'int', { center: true, xw: 10 }), C('الحالة', 'label', 'text', { center: true, xw: 14 }), C('المشاكل', 'prob', 'wrap', { xw: 36 })],
          S.allPos.map(x => ({ ent: x.entity, name: x.bank, date: x.date, days: x.days ?? '—', label: x.label, prob: x.prob || 'لا توجد' }))));
        blocks.push({ t: 'empty', text: `المصدر: ${(S.file || {}).name || ''} — دليل الحالة: محدّثة حتى ${S.FR} يوماً · تقترب ${S.FR + 1}–${S.STL} يوماً · متأخرة أكثر من ${S.STL} يوماً` });
        one('الموقف المستقل', blocks);
      } else one('الموقف المستقل', [{ t: 'empty', text: 'لم يُقرأ ملف الموقف بعد — تأكد من وجود الملف في مجلد «مصارف» وتشغيل المزامنة' }]);
    }
    M.typeLabel = (TYPES[type] || { t: 'قسم من مذكرة' }).t;
    return M;
  }

  /* ═════════ عرض HTML (ورقة A4) ═════════ */
  const money = (v, d = 3) => (v === null || v === undefined || v === '') ? '<span class="dash">—</span>' :
    `<span class="n${v < 0 ? ' neg' : ''}">${v < 0 ? '(' + fmt(-v, d) + ')' : fmt(v, d)}</span><span class="c">د.ل</span>`;
  const n_ = v => `<span class="n">${esc(v)}</span>`;
  const signTag = s => s ? `<span class="sg ${s === '+' ? 'p' : 'm'}">${s}</span>` : '';
  function cellHTML(c, r) {
    const v = r[c.k];
    let h;
    switch (c.type) {
      case 'money': h = money(v); break;
      case 'money0': h = v ? money(v, 0) : '<span class="dash">—</span>'; break;
      case 'money0c': h = v && v.n ? money(v.v, 0) + `<div class="cnt">${v.n} بنداً</div>` : '<span class="dash">—</span>'; if (c.strong && v && v.n) h = '<b>' + h + '</b>'; break;
      case 'int': h = n_(v ?? '—'); break;
      case 'pct': h = n_((v * 100).toFixed(1) + '%'); break;
      case 'date': h = v ? n_(dmy(v)) : '—'; break;
      case 'age': h = v != null ? `<span class="age${v > 90 ? ' old' : ''}">${v}</span>` : '—'; break;
      case 'ref': h = v ? esc(v) : '—'; break;
      case 'diff': h = Math.abs(v) < 0.0005 ? '<span class="okc">✓ 0.000</span>' : money(v); break;
      case 'sec': h = signTag(r.sign) + esc(v); break;
      case 'label': h = signTag(r.sign) + esc(r.sign ? String(v).slice(2) : v); break;
      case 'wrap': h = esc(v) + (r.note ? `<div class="note">${esc(r.note)}</div>` : ''); break;
      default: h = esc(v);
    }
    if (c.sub && r[c.sub] != null && r[c.sub] !== '') h += `<div class="cnt">${c.type === 'date' ? esc(r[c.sub]) + ' يوماً' : esc(r[c.sub])}</div>`;
    const cls = [c.type === 'bank' ? 'bk' : '', c.center ? 'ctr' : '', c.type === 'ref' ? 'ref' : '', c.type === 'wrap' ? 'wrap' : ''].filter(Boolean).join(' ');
    return `<td${cls ? ` class="${cls}"` : ''}>${h}</td>`;
  }
  function tableHTML(T) {
    const cols = T.cols.filter(c => c.only !== 'xl');
    let h = `<table class="${T.cls || ''}"><thead><tr>${cols.map(c => `<th${c.w ? ` style="width:${c.w}px"` : ''}>${esc(c.h)}</th>`).join('')}</tr></thead><tbody>`;
    for (const r of T.rows) h += `<tr${r._cls ? ` class="${r._cls}"` : ''}>${cols.map(c => cellHTML(c, r)).join('')}</tr>`;
    h += '</tbody>';
    if (T.foot) {
      const vals = T.foot.vals || {};
      (T.foot.sum || []).forEach(k => vals[k] = sum(T.rows, r => { const v = r[k]; return typeof v === 'object' && v ? v.v : (Number(v) || 0); }));
      const firstVal = cols.findIndex(c => c.k in vals);
      const span = firstVal > 0 ? firstVal : 1;
      h += `<tfoot><tr><td colspan="${span}">${esc(T.foot.label)}</td>`;
      cols.slice(span).forEach(c => {
        if (!(c.k in vals)) return h += '<td></td>';
        const v = vals[c.k];
        h += `<td${c.center ? ' class="ctr"' : ''}>${c.type === 'int' ? n_(v) : c.type === 'pct' ? n_((v * 100).toFixed(0) + '%') : c.type === 'diff' ? (Math.abs(v) < 0.0005 ? '<span class="okc">✓ 0.000</span>' : money(v)) : (T.foot.ok && T.cls === 'recon' ? '<span class="okc">✓ مطابقة — 0.000 د.ل</span>' : money(v, c.type === 'money0' || c.type === 'money0c' ? 0 : 3))}</td>`;
      });
      h += '</tr></tfoot>';
    }
    return h + '</table>';
  }
  function blockHTML(B, ctx) {
    switch (B.t) {
      case 'h2': return `<h2><span class="ci">${++ctx.n}</span>${signTag(B.sign)}${esc(B.text)}${B.aside ? `<small>${esc(B.aside)}</small>` : ''}</h2>`;
      case 'h3': return `<h3>${signTag(B.sign)}${esc(B.text)}${B.aside ? `<small>${esc(B.aside)}</small>` : ''}</h3>`;
      case 'table': return tableHTML(B);
      case 'empty': return `<div class="empty">✓ ${esc(B.text)}</div>`;
      case 'note': return `<div class="call"><b>للمتابعة:</b> ${esc(B.text.replace(/^للمتابعة:\s*/, ''))}</div>`;
      case 'grand': return `<table class="grand"><tfoot><tr><td>${esc(B.label)}</td><td>${money(B.v)}</td></tr></tfoot></table>`;
      case 'cols': return `<div class="cols"><div>${B.a.map(x => blockHTML(x, ctx)).join('')}</div><div>${B.b.map(x => blockHTML(x, ctx)).join('')}</div></div>`;
      case 'band': { const b = B.b; return `<div class="bband"><img src="${esc(b.bank.logo)}" alt=""><div><b>${esc(b.bank.name)}</b><span>رقم الحساب ${n_(b.bank.account)} · IBAN ${n_(b.bank.iban)}</span></div><div class="bm"><span class="mno">تسوية رقم ${b.memo_no}</span><span>من ${n_(dmy(b.period[0]))} إلى ${n_(dmy(b.period[1]))}</span></div></div>`; }
    }
    return '';
  }
  function toHTML(M, S, meta) {
    S = { ...DEFAULT_SETTINGS, ...(S || {}) };
    if (M.type === 'pos') return posHTML(M, S, meta);
    if (M.type === 'st') return stHTML(M, S, meta);
    const showSig = meta.signatures ?? S.showSignatures;
    const showMemo = (meta.memo ?? (S.memo && S.memo.show)) && M.subject;
    const sigs = (S.signatures || []).filter(s => s.show !== false);
    const kp = M.kpis.length ? `<div class="kpis">${M.kpis.map((k, i) => `<div class="kpi${i === 0 ? ' hero' : ''}"><div class="l">${esc(k.l)}</div><div class="v">${k.t === 'money' ? money(k.v) : n_(k.v)}</div>${k.s ? `<div class="s">${esc(k.s)}</div>` : ''}</div>`).join('')}</div>` : '';
    const memo = showMemo ? `<dl class="memo"><dt>إلى</dt><dd>${esc(S.memo.to)}</dd><dt>من</dt><dd>${esc(S.memo.from)}</dd><dt>الموضوع</dt><dd>${esc(M.subject)}</dd></dl>` : '';
    const ctx = { n: 0 };
    let body = M.sheets.map((sh, i) => `<section class="${M.breakSheets && i > 0 ? 'bank-sec' : ''}">${sh.blocks.map(b => blockHTML(b, ctx)).join('')}</section>`).join('');
    const sigHTML = showSig && sigs.length ? `<div class="sigs" style="grid-template-columns:repeat(${sigs.length},1fr)">${sigs.map(s => `<div class="sig"><b>${esc(s.role)}</b><em>${esc(s.name)}</em><span>${esc(s.title)}</span></div>`).join('')}</div>` : '';
    if (sigHTML) { const cut = body.lastIndexOf('<table'); body = cut > -1 ? body.slice(0, cut) + '<div class="endblock">' + body.slice(cut).replace(/<\/section>$/, '') + sigHTML + '</div></section>' : body + sigHTML; }
    const per = M.period && M.period[0] ? `<span class="per">الفترة من <b>${dmy(M.period[0])}</b> إلى <b>${dmy(M.period[1])}</b></span>` : '';
    return `<article class="doc">
      <div class="topbar"></div>
      <header class="dh"><img src="assets/rakan.webp" alt="راكان"><div class="meta">
        <div>رقم التقرير: <b class="n">${esc(meta.number || '—')}</b>${meta.temp ? ' <span class="tmp">(مؤقت)</span>' : ''}</div>
        <div>تاريخ الإصدار: <b class="n">${esc(meta.issued)}</b></div>
        <div>آخر مزامنة للبيانات: <b class="n">${esc(meta.synced)}</b></div><span class="conf">سري — للاستخدام الداخلي</span></div></header>
      <div class="tb"><div class="kick">${esc(M.kicker)}</div><h1>${esc(M.title)}</h1>${M.sub ? `<p class="sub">${esc(M.sub)}</p>` : ''}${per}</div>
      ${memo}${kp}${body}</article>`;
  }


  /* ═════════ تقرير «موقف المصارف» — ثلاثة نماذج ═════════ */
  const PIC = {
    ok: '<svg viewBox="0 0 12 12"><circle cx="6" cy="6" r="6" fill="currentColor"/><path d="M3.3 6.2l1.8 1.8 3.6-3.8" stroke="#fff" stroke-width="1.6" fill="none" stroke-linecap="round" stroke-linejoin="round"/></svg>',
    fr: '<svg viewBox="0 0 12 12"><circle cx="6" cy="6" r="6" fill="currentColor"/><path d="M6 3v3.2l2 1.3" stroke="#fff" stroke-width="1.5" fill="none" stroke-linecap="round"/></svg>',
    wa: '<svg viewBox="0 0 12 12"><path d="M6 .6l5.6 10.2H.4z" fill="currentColor"/><path d="M6 4.3v3" stroke="#fff" stroke-width="1.5" stroke-linecap="round"/><circle cx="6" cy="9" r=".85" fill="#fff"/></svg>',
    la: '<svg viewBox="0 0 12 12"><path d="M3.5 0h5L12 3.5v5L8.5 12h-5L0 8.5v-5z" fill="currentColor"/><path d="M6 3v3.6" stroke="#fff" stroke-width="1.6" stroke-linecap="round"/><circle cx="6" cy="8.8" r=".9" fill="#fff"/></svg>' };
  const PST = { ok: 'مُسوّى', fr: 'ضمن المدة', wa: 'متابعة', la: 'متأخر' };
  const chip = (k, t) => `<span class="qst ${k}">${PIC[k]}${esc(t || PST[k])}</span>`;
  const m2 = v => `<span class="n">${fmt(v, 2)}</span><span class="c">د.ل</span>`;
  const dd = n => n === 1 ? 'يوم واحد' : n === 2 ? 'يومان' : n <= 10 ? `${n} أيام` : `${n} يوماً`;
  const nn = n => n === 1 ? 'بند واحد' : n === 2 ? 'بندان' : n <= 10 ? `${n} بنود` : `${n} بنداً`;
  function posHTML(M, S, meta) {
    const P = M.pos, K = P.K, lay = P.lay;
    const head = `<div class="topbar"></div><header class="qhd"><div class="qlg"><img src="assets/rakan.webp" alt="راكان"></div>
      <div class="tt"><div class="kick">${esc(M.kicker)}</div><h1>${esc(M.title)}</h1><span class="asof">الموقف حتى <b class="n">${P.today}</b></span></div>
      <div class="meta"><div>رقم التقرير: <b class="n">${esc(meta.number || '—')}</b>${meta.temp ? ' <span class="tmp">(مؤقت)</span>' : ''}</div><div>تاريخ الإصدار: <b class="n">${esc(meta.issued)}</b></div><div>آخر مزامنة: <b class="n">${esc(meta.synced)}</b></div><span class="conf">سري — للاستخدام الداخلي</span></div></header>`;
    const sumBox = (cells) => `<div class="qsum" style="grid-template-columns:1.15fr ${cells.slice(1).map(() => '1fr').join(' ')}">${cells.map((c, i) => `<div class="${i === 0 ? 'hero' : c.warn ? 'warn' : ''}"><div class="l">${c.l}</div><div class="v">${c.v}</div><div class="s">${c.s}</div></div>`).join('')}</div>`;
    const cells = [{ l: 'المصارف المتابَعة', v: `<span class="n">${K.n}</span>`, s: `${K.match} من ${K.n} أرصدتها مطابقة` },
      { l: 'الأقسام المُسوّاة', v: `<span class="n">${K.okSec}</span> <small>من ${K.secs}</small>`, s: 'قسم بلا بنود معلّقة' },
      lay === 'formal' && K.oldest ? { l: 'أقدم تاريخ تسوية', v: `<span class="n sm">${dmy(K.oldest)}</span>`, s: esc(P.rows.find(r => r.b.period[1] === K.oldest).b.bank.short) }
        : { l: 'إجمالي البنود المعلّقة', v: `<span class="n">${K.pend}</span>`, s: 'في كل المصارف والأقسام' },
      { l: `بنود أقدم من ${P.OD} يوماً`, v: `<span class="n">${K.late}</span>`, s: K.late ? `بقيمة ${m2(K.lateAmt)}` : 'لا توجد', warn: K.late > 0 }];
    const legend = `<div class="qlegend"><b>دليل الحالة:</b>${chip('ok')}<span>لا بنود معلّقة</span>${chip('fr')}<span>كل البنود حتى ${P.FU} يوماً</span>${chip('wa')}<span>أقدم بند ${P.FU + 1}–${P.OD} يوماً</span>${chip('la')}<span>يوجد بند أقدم من ${P.OD} يوماً</span></div>`;
    const ft = r => ({ ok: 'محدّثة', wa: 'تقترب من الاستحقاق', la: 'متأخرة' }[r.fk]);
    const showSig = meta.signatures ?? S.showSignatures, sigs = (S.signatures || []).filter(x => x.show !== false);
    const sigHTML = showSig && sigs.length ? `<div class="sigs" style="grid-template-columns:repeat(${sigs.length},1fr)">${sigs.map(x => `<div class="sig"><b>${esc(x.role)}</b><em>${esc(x.name)}</em><span>${esc(x.title)}</span></div>`).join('')}</div>` : '';
    let body = '';

    if (lay === 'board') {
      body = sumBox(cells) + `<div class="qcols" style="grid-template-columns:repeat(${P.rows.length},1fr)">${P.rows.map(r => `<div class="qcol">
        <div class="qch"><img src="${esc(r.b.bank.logo)}" alt=""><b>${esc(r.b.bank.short)}</b><span>حساب <span class="n">${esc(r.b.bank.account)}</span></span></div>
        <div class="qov ${r.ov}">الحالة العامة: ${PST[r.ov]}</div>
        <div class="qld"><div class="l">تاريخ آخر تسوية</div><div class="d n">${dmy(r.b.period[1])}</div><div class="m">مذكرة رقم <b>${r.b.memo_no}</b> · <span class="qm ${r.match ? '' : 'bad'}">${r.match ? '✓ الرصيد مطابق' : '✕ يوجد فرق'}</span></div>${r.since != null ? `<span class="ag ${r.fk}">منذ ${dd(r.since)} · ${ft(r)}</span>` : ''}</div>
        <div class="qsecs">${SEC.map(kk => { const x = r.S[kk]; return `<div class="qsec ${x.k}"><div class="t"><i>${SIGN(kk)}</i> ${SEC_T[kk]}</div>
          <div class="r">${chip(x.k)}<span class="q">${x.count ? nn(x.count) : ''}</span></div>
          ${x.count ? `<div class="a">${m2(x.total)}</div><div class="o">أقدم بند: ${dd(x.mx)}${x.b3 ? ` · ${x.b3} منها فوق ${P.OD} يوماً` : ''}</div>` : '<div class="a none">لا توجد بنود معلّقة</div>'}</div>`; }).join('')}</div></div>`).join('')}</div>` + legend;
    }

    if (lay === 'formal') {
      body = sumBox(cells) + `<h2><span class="ci">1</span>مصفوفة الموقف</h2>
        <table class="qtbl"><thead><tr><th>المصرف</th><th>آخر تسوية</th>${SEC.map(kk => `<th>${SIGN(kk)} ${SEC_T[kk]}</th>`).join('')}<th>الحالة العامة</th></tr></thead><tbody>
        ${P.rows.map(r => `<tr><td class="bk"><img src="${esc(r.b.bank.logo)}" alt=""><b>${esc(r.b.bank.short)}</b><span class="n">${esc(r.b.bank.account)}</span></td>
          <td><div class="d n">${dmy(r.b.period[1])}</div><div class="m">مذكرة ${r.b.memo_no}${r.since != null ? ` · منذ ${dd(r.since)}` : ''}</div><div class="mt">${r.match ? chip('ok', 'مطابقة') : chip('la', 'فرق')}</div></td>
          ${SEC.map(kk => { const x = r.S[kk]; return `<td>${chip(x.k)}${x.count ? `<div class="q">${nn(x.count)} · أقدمها ${dd(x.mx)}</div><div class="a">${m2(x.total)}</div>` : '<div class="q">—</div>'}</td>`; }).join('')}
          <td class="ov">${chip(r.ov)}</td></tr>`).join('')}</tbody></table>${legend}
        <h2><span class="ci">2</span>أبرز ما يستدعي المتابعة</h2>
        <ul class="qnotes">${P.notes.map(n => `<li><b>${esc(n.h)}:</b> ${esc(n.t)}${n.v != null ? ' بقيمة ' + m2(n.v) + esc(n.t2 || '') : ''}</li>`).join('')}</ul>
        <h2><span class="ci">3</span>أعمار البنود المعلّقة لكل مصرف<small>عدد البنود · القيمة</small></h2>
        <table class="qages"><thead><tr><th>المصرف</th>${AGE.map(a => `<th>${a[0]}</th>`).join('')}<th>الإجمالي</th></tr></thead><tbody>
        ${P.rows.map(r => { const its = itemsOf(r.b), bk = bucket(its); return `<tr><td class="bn">${esc(r.b.bank.short)}</td>${bk.map(q => q.n ? `<td><b>${q.n}</b> · ${m2(q.v)}</td>` : '<td class="dash">—</td>').join('')}<td><b>${its.length}</b> · ${m2(sum(its, i => i.amount))}</td></tr>`; }).join('')}</tbody></table>
        ${sigHTML ? `<div class="endblock">${sigHTML}</div>` : ''}`;
    }

    if (lay === 'cards') {
      body = sumBox(cells) + P.rows.map(r => `<div class="qband">
        <div class="qbi"><img src="${esc(r.b.bank.logo)}" alt=""><b>${esc(r.b.bank.short)}</b><span class="ac">حساب <span class="n">${esc(r.b.bank.account)}</span></span>${chip(r.ov, 'الحالة: ' + PST[r.ov])}</div>
        <div class="qss">${SEC.map(kk => { const x = r.S[kk], t = x.count || 1; return `<div class="qsx ${x.k}"><div class="t"><i>${SIGN(kk)}</i>${SEC_T[kk]}</div>${chip(x.k)}
          ${x.count ? `<div class="a">${m2(x.total)}</div><div class="q">${nn(x.count)} · أقدمها ${dd(x.mx)}</div><div class="qbar">${x.b1 ? `<i class="b1" style="width:${x.b1 / t * 100}%"></i>` : ''}${x.b2 ? `<i class="b2" style="width:${x.b2 / t * 100}%"></i>` : ''}${x.b3 ? `<i class="b3" style="width:${x.b3 / t * 100}%"></i>` : ''}</div>` : '<div class="a none">لا توجد بنود معلّقة</div>'}</div>`; }).join('')}</div>
        <div class="qlr"><div class="qring ${r.fk}"><div><b class="n">${r.since ?? '—'}</b><small>يوماً</small></div></div><div class="l">آخر تسوية</div><div class="d n">${dmy(r.b.period[1])}</div><div class="m${r.match ? '' : ' bad'}">${r.match ? '✓ مطابقة' : '✕ فرق'} · مذكرة ${r.b.memo_no}</div></div>
      </div>`).join('') + legend + `<div class="qkey">شريط الأعمار:<span><i class="b1"></i>حتى ${P.FU} يوماً</span><span><i class="b2"></i>${P.FU + 1}–${P.OD} يوماً</span><span><i class="b3"></i>أكثر من ${P.OD} يوماً</span><span>· الدائرة = عدد الأيام منذ آخر تسوية</span></div>`;
    }
    return `<article class="doc pos ${lay}${lay === 'board' ? ' land' : ''}">${head}${body}</article>`;
  }


  /* ═════════ تقرير «الموقف المستقل ونقاط البيع» (A4 بالطول) ═════════ */
  const POS_SVG = '<svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><rect x="5" y="2" width="14" height="20" rx="2.5"/><rect x="8" y="5" width="8" height="5" rx="1"/><path d="M8.5 14h.01M12 14h.01M15.5 14h.01M8.5 17.5h.01M12 17.5h.01M15.5 17.5h.01"/></svg>';
  const stLogo = (x, cls = '') => `<div class="slg ${cls}">${x.logo ? `<img src="${esc(x.logo)}" alt="">` : `<span class="mono"><b>${esc((x.short || '?').replace(/^ال/, '')[0] || '?')}</b>${esc(x.short)}</span>`}</div>`;
  const stPosLogo = x => `<div class="spos">${stLogo(x)}<span class="posb">${POS_SVG}POS</span></div>`;
  const stChip = x => `<span class="qst ${x.k}">${x.k === 'pr' ? '' : ''}${esc(x.label)}</span>`;
  function stHTML(M, Sx, meta) {
    const S = M.st;
    const head = `<div class="topbar"></div><header class="qhd"><div class="qlg"><img src="assets/rakan.webp" alt="راكان"></div>
      <div class="tt"><div class="kick">${esc(M.kicker)}</div><h1>${esc(M.title)}</h1><span class="asof">الموقف حتى <b class="n">${S ? S.today : ''}</b></span></div>
      <div class="meta"><div>رقم التقرير: <b class="n">${esc(meta.number || '—')}</b>${meta.temp ? ' <span class="tmp">(مؤقت)</span>' : ''}</div><div>تاريخ الإصدار: <b class="n">${esc(meta.issued)}</b></div><div>آخر مزامنة: <b class="n">${esc(meta.synced)}</b></div><span class="conf">سري — للاستخدام الداخلي</span></div></header>`;
    if (!S) return `<article class="doc pos st">${head}<div class="empty">لم يُقرأ ملف الموقف بعد.</div></article>`;
    const sum = `<div class="qsum" style="grid-template-columns:1.15fr 1fr 1fr 1fr">${M.kpis.map((k, i) => `<div class="${i === 0 ? 'hero' : i === 3 && k.v ? 'warn' : ''}"><div class="l">${esc(k.l)}</div><div class="v"><span class="n">${k.v}</span></div><div class="s">${esc(k.s || '')}</div></div>`).join('')}</div>`;
    let n = 0;
    const banks = S.banks.map(g => `<h2><span class="ci">${++n}</span>${esc(g.title)}<small>${g.items.length} مصارف</small></h2>
      <div class="sgrid">${g.items.map(x => `<div class="sbk ${x.k}">${stLogo(x)}<div class="r"><b>مصرف ${esc(x.short)}</b><span class="qst ${x.k}">${esc(x.label)}</span></div>
        <div class="r m"><span>آخر تسوية</span><b class="n">${x.date ? dmy(x.date) : '—'}</b></div>${x.days != null ? `<div class="r m"><span>منذ</span><b>${x.days} يوماً</b></div>` : ''}
        <div class="pb ${x.prob ? 'bad' : ''}">المشاكل: ${esc(x.prob || 'لا توجد')}</div></div>`).join('')}</div>`).join('');
    const pos = S.pos.length ? `<h2><span class="ci">${++n}</span><span class="posi">${POS_SVG}POS</span> نقاط البيع حسب الجهة<small>${S.allPos.length} نقاط</small></h2>
      <div class="sents" style="grid-template-columns:repeat(${Math.min(3, S.pos.length)},1fr)">${S.pos.map(g => `<div class="sent"><div class="eh"><span class="posi">${POS_SVG}POS</span>${esc(g.entity)}<small>${g.items.length} ${g.items.length === 1 ? 'نقطة' : 'نقاط'}</small></div>
        ${g.items.map(x => `<div class="sp">${stPosLogo(x)}<div class="i"><b>مصرف ${esc(x.short)}</b><span>آخر تسوية <span class="n">${x.date ? dmy(x.date) : '—'}</span></span>${x.prob ? `<span class="bad">⚠ ${esc(x.prob)}</span>` : ''}</div><div class="dy ${x.k}">${x.days != null ? `<b class="n">${x.days}</b><span>يوماً · ${esc(x.label)}</span>` : `<span>${esc(x.label)}</span>`}</div></div>`).join('')}</div>`).join('')}</div>` : '';
    const legend = `<div class="qlegend"><b>دليل الحالة:</b><span class="qst ok">محدّثة</span><span>حتى ${S.FR} يوماً</span><span class="qst wa">تقترب</span><span>${S.FR + 1}–${S.STL} يوماً</span><span class="qst la">متأخرة</span><span>أكثر من ${S.STL} يوماً</span><span class="qst pr">قيد الإجراء</span><span>لم يُسجَّل تاريخ بعد</span></div>
      <div class="ssrc">المصدر: ${esc((S.file || {}).name || '')}${S.file && S.file.modified ? ` · آخر تعديل ${esc(S.file.modified.replace('T', ' ').slice(0, 16))}` : ''}</div>`;
    const showSig = meta.signatures ?? Sx.showSignatures, sigs = (Sx.signatures || []).filter(x => x.show !== false);
    const sigHTML = showSig && sigs.length ? `<div class="endblock"><div class="sigs" style="grid-template-columns:repeat(${sigs.length},1fr)">${sigs.map(x => `<div class="sig"><b>${esc(x.role)}</b><em>${esc(x.name)}</em><span>${esc(x.title)}</span></div>`).join('')}</div></div>` : '';
    return `<article class="doc pos st">${head}${sum}${banks}${pos}${legend}${sigHTML}</article>`;
  }

  /* ═════════ CSV ═════════ */
  function toCSV(M) {
    const q = v => '"' + String(v ?? '').replace(/"/g, '""') + '"';
    const L = [[M.title], [M.sub || ''], M.period && M.period[0] ? ['الفترة', dmy(M.period[0]), dmy(M.period[1])] : [], []];
    const walk = (blocks) => blocks.forEach(B => {
      if (B.t === 'h2' || B.t === 'h3') L.push([(B.sign ? B.sign + ' ' : '') + B.text]);
      if (B.t === 'cols') { walk(B.a); walk(B.b); }
      if (B.t === 'band') L.push([B.b.bank.name, 'رقم الحساب', B.b.bank.account, 'التسوية', B.b.memo_no]);
      if (B.t === 'grand') L.push([B.label, B.v.toFixed(3)]);
      if (B.t === 'table') {
        L.push(B.cols.map(c => c.h));
        B.rows.forEach(r => L.push(B.cols.map(c => { const v = r[c.k]; if (v && typeof v === 'object') return v.v.toFixed(3); if (c.type.startsWith('money') && typeof v === 'number') return v.toFixed(3); if (c.type === 'date') return dmy(v); if (c.type === 'pct') return (v * 100).toFixed(1) + '%'; return v ?? ''; })));
        L.push([]);
      }
    });
    M.sheets.forEach(s => { L.push(['— ' + s.name + ' —']); walk(s.blocks); L.push([]); });
    return '﻿' + L.map(r => r.map(q).join(',')).join('\r\n');
  }

  /* ═════════ Excel منسّق (ExcelJS) ═════════ */
  let logoPNG = null;
  async function loadLogo() {
    if (logoPNG) return logoPNG;
    const img = new Image(); img.src = 'assets/rakan.webp'; await img.decode();
    const cv = document.createElement('canvas'); cv.width = 240; cv.height = 240 * img.height / img.width;
    const cx = cv.getContext('2d'); cx.fillStyle = '#fff'; cx.fillRect(0, 0, cv.width, cv.height); cx.drawImage(img, 0, 0, cv.width, cv.height);
    return (logoPNG = cv.toDataURL('image/png'));
  }
  async function ensureExcelJS() {
    if (window.ExcelJS) return;
    await new Promise((ok, no) => { const s = document.createElement('script'); s.src = 'vendor/exceljs.min.js'; s.onload = ok; s.onerror = () => no(new Error('تعذّر تحميل مكتبة Excel')); document.head.appendChild(s); });
  }
  async function toExcel(M, S, meta) {
    S = { ...DEFAULT_SETTINGS, ...(S || {}) };
    await ensureExcelJS();
    const wb = new ExcelJS.Workbook(); wb.creator = S.company; wb.created = new Date();
    const logoId = wb.addImage({ base64: await loadLogo(), extension: 'png' });
    const F = 'Arial', BLUE = 'FF0C4CA2', DEEP = 'FF08386F', OR = 'FFF15C22', OT = 'FFFEF1EB', LINE = 'FFDCE3EE', TINT = 'FFF2F6FC';
    const NF = '#,##0.000;[Red](#,##0.000);"—"', NF0 = '#,##0;[Red](#,##0);"—"';
    const thin = { style: 'thin', color: { argb: LINE } }, box = { top: thin, left: thin, bottom: thin, right: thin };
    const sheets = [...M.sheets, ...(M.xlExtra || [])];
    const used = new Set();
    sheets.forEach((sh, si) => {
      let nm = sh.name.replace(/[\\/?*\[\]:]/g, ' ').slice(0, 31); while (used.has(nm)) nm = (nm + '_').slice(-31); used.add(nm);
      const ws = wb.addWorksheet(nm, { views: [{ rightToLeft: true, showGridLines: false }], properties: { defaultRowHeight: 17 } });
      ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0, margins: { left: .4, right: .4, top: .5, bottom: .6, header: .2, footer: .3 } };
      ws.headerFooter.oddFooter = `&R&8${S.company} — ${M.title}&L&8صفحة &P من &N`;
      const widths = {};
      let r = 1;
      // الرأس
      ws.getRow(1).height = 6;
      ws.addImage(logoId, { tl: { col: 0, row: 1 }, ext: { width: 92, height: 92 * 0.62 } });
      const head = (row, text, font, h) => { const c = ws.getCell(row, 2); c.value = text; c.font = { name: F, ...font }; c.alignment = { horizontal: 'right', vertical: 'middle' }; if (h) ws.getRow(row).height = h; };
      head(2, `${S.company} — قسم التسوية المصرفية`, { bold: true, color: { argb: OR }, size: 10 });
      head(3, M.title + (si > 0 && sheets.length > 1 ? ` — ${sh.name}` : ''), { bold: true, color: { argb: DEEP }, size: 15 }, 24);
      head(4, [M.period && M.period[0] ? `الفترة من ${dmy(M.period[0])} إلى ${dmy(M.period[1])}` : '', `رقم التقرير: ${meta.number}`, `الإصدار: ${meta.issued}`, 'سري — للاستخدام الداخلي'].filter(Boolean).join('   ·   '), { color: { argb: 'FF5B6678' }, size: 9.5 });
      r = 6;
      const maxCols = Math.max(4, ...sh.blocks.flatMap(b => b.t === 'table' ? [b.cols.filter(c => c.only !== 'html').length] : b.t === 'cols' ? [2] : [1]));
      for (let c = 1; c <= maxCols; c++) ws.getCell(1, c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: c <= Math.ceil(maxCols * .72) ? BLUE : OR } };
      // KPIs في الورقة الأولى
      if (si === 0 && M.kpis.length) {
        M.kpis.forEach((k, i) => {
          const a = ws.getCell(r, 1 + i * 2), b = ws.getCell(r + 1, 1 + i * 2);
          ws.mergeCells(r, 1 + i * 2, r, 2 + i * 2); ws.mergeCells(r + 1, 1 + i * 2, r + 1, 2 + i * 2);
          a.value = k.l; a.font = { name: F, size: 9, color: { argb: i === 0 ? 'FFCFE0F7' : 'FF5B6678' } };
          b.value = k.t === 'money' || k.t === 'int' ? k.v : String(k.v); b.font = { name: F, bold: true, size: 13, color: { argb: i === 0 ? 'FFFFFFFF' : DEEP } };
          if (k.t === 'money') b.numFmt = NF;
          [a, b].forEach(c => { c.alignment = { horizontal: 'right', vertical: 'middle' }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: i === 0 ? BLUE : TINT } }; });
        });
        ws.getRow(r + 1).height = 22; r += 3;
      }
      const titleRow = (text, color, size = 12) => { ws.mergeCells(r, 1, r, maxCols); const c = ws.getCell(r, 1); c.value = text; c.font = { name: F, bold: true, size, color: { argb: color } }; c.alignment = { horizontal: 'right' }; ws.getRow(r).height = 20; r++; };
      const writeTable = (T) => {
        const cols = T.cols.filter(c => c.only !== 'html');
        cols.forEach((c, i) => { widths[i + 1] = Math.max(widths[i + 1] || 0, c.xw || (c.type === 'wrap' ? 50 : 15)); });
        const hr = ws.getRow(r);
        cols.forEach((c, i) => { const x = hr.getCell(i + 1); x.value = c.h; x.font = { name: F, bold: true, color: { argb: 'FFFFFFFF' }, size: 10 }; x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: BLUE } }; x.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; x.border = { top: thin, bottom: thin, left: { style: 'thin', color: { argb: 'FF3B6DB3' } }, right: { style: 'thin', color: { argb: 'FF3B6DB3' } } }; });
        hr.height = 28; const first = ++r;
        T.rows.forEach((row, j) => {
          const R = ws.getRow(r);
          cols.forEach((c, i) => {
            const x = R.getCell(i + 1); let v = row[c.k];
            if (v && typeof v === 'object') v = v.v;
            if (c.type === 'date') v = v ? dmy(v) : '';
            if (c.type === 'label' && row.sign) v = String(v);
            if (c.type === 'wrap' && row.note) v = `${v}\n${row.note}`;
            x.value = (v === undefined || v === null) ? '' : v;
            x.font = { name: F, size: 10, bold: c.type === 'bank' || row._cls === 'subt' || row._cls === 'grp', color: { argb: c.type === 'bank' ? DEEP : 'FF1B2433' } };
            x.border = box;
            const num = ['money', 'money0', 'money0c', 'diff'].includes(c.type);
            if (num) x.numFmt = c.type === 'money0' || c.type === 'money0c' ? NF0 : NF;
            if (c.type === 'pct') x.numFmt = '0.0%';
            x.alignment = { horizontal: num ? 'left' : c.center ? 'center' : 'right', vertical: 'middle', wrapText: c.type === 'wrap' || c.type === 'ref' };
            if (row._cls === 'grp') x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: TINT } };
            else if (j % 2) x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFAFBFE' } };
            if (c.type === 'ref') x.font = { name: F, size: 8.5, color: { argb: 'FF5B6678' } };
          });
          r++;
        });
        const last = r - 1;
        if (T.foot && T.rows.length) {
          const R = ws.getRow(r), vals = T.foot.vals || {}, sums = T.foot.sum || [];
          const firstVal = cols.findIndex(c => sums.includes(c.k) || c.k in vals);
          if (firstVal > 1) ws.mergeCells(r, 1, r, firstVal);
          R.getCell(1).value = T.foot.label;
          cols.forEach((c, i) => {
            const x = R.getCell(i + 1);
            if (sums.includes(c.k)) { const L = ws.getColumn(i + 1).letter; x.value = { formula: `SUM(${L}${first}:${L}${last})` }; }
            else if (c.k in vals) x.value = vals[c.k];
            const num = ['money', 'money0', 'money0c', 'diff'].includes(c.type);
            if (num) { x.numFmt = c.type === 'money0' || c.type === 'money0c' ? NF0 : NF; x.alignment = { horizontal: 'left' }; }
            if (c.type === 'pct') x.numFmt = '0%';
            x.font = { name: F, bold: true, size: 10.5 }; x.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: OT } };
            x.border = { left: thin, right: thin, bottom: thin, top: { style: 'medium', color: { argb: OR } } };
          });
          r++;
        }
        r++;
      };
      const walk = blocks => blocks.forEach(B => {
        if (B.t === 'h2') titleRow((B.sign ? B.sign + '  ' : '') + B.text + (B.aside ? `   (${B.aside})` : ''), BLUE);
        else if (B.t === 'h3') titleRow((B.sign ? B.sign + '  ' : '') + B.text, B.sign === '−' ? OR : BLUE, 11);
        else if (B.t === 'band') titleRow(`${B.b.bank.name} — رقم الحساب ${B.b.bank.account} — IBAN ${B.b.bank.iban} — تسوية رقم ${B.b.memo_no}`, DEEP, 10.5);
        else if (B.t === 'table') writeTable(B);
        else if (B.t === 'cols') { walk(B.a); walk(B.b); }
        else if (B.t === 'empty') { ws.getCell(r, 1).value = B.text; ws.getCell(r, 1).font = { name: F, color: { argb: 'FF5B6678' }, italic: true }; r += 2; }
        else if (B.t === 'note') { ws.mergeCells(r, 1, r, maxCols); const c = ws.getCell(r, 1); c.value = B.text; c.font = { name: F, color: { argb: 'FFB23E10' }, bold: true }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: OT } }; c.alignment = { wrapText: true, horizontal: 'right' }; ws.getRow(r).height = 32; r += 2; }
        else if (B.t === 'grand') { ws.mergeCells(r, 1, r, maxCols - 1); const a = ws.getCell(r, 1), b = ws.getCell(r, maxCols); a.value = B.label; b.value = B.v; b.numFmt = NF; [a, b].forEach(c => { c.font = { name: F, bold: true, size: 11 }; c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: OT } }; c.border = { top: { style: 'medium', color: { argb: OR } } }; }); r += 2; }
      });
      walk(sh.blocks);
      // التوقيعات في الورقة الأخيرة
      if (si === sheets.length - 1 && (meta.signatures ?? S.showSignatures)) {
        const sg = (S.signatures || []).filter(s => s.show !== false); r += 1;
        sg.forEach((s, i) => { const col = 1 + i * 2; [[s.role, true, 11], [s.name, true, 10.5], [s.title, false, 9.5]].forEach(([t, b, z], j) => { const c = ws.getCell(r + j, col); c.value = t; c.font = { name: F, bold: b, size: z, color: { argb: j === 1 ? DEEP : 'FF1B2433' } }; if (j === 0) c.border = { top: { style: 'thin', color: { argb: 'FF1B2433' } } }; }); });
      }
      Object.entries(widths).forEach(([i, w]) => ws.getColumn(Number(i)).width = w);
      if (!widths[1]) ws.getColumn(1).width = 16;
    });
    const buf = await wb.xlsx.writeBuffer();
    return new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  }

  return { build, toHTML, toCSV, toExcel, TYPES, SEC, SEC_T, SEC_X, DEFAULT_SETTINGS, dmy, fmt, stModel, bankLogo, bankKey, POS_SVG };
})();
