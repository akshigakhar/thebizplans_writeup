/* Browser-only business plan builder.
 * Everything runs in the browser: the model, the charts, the write-up and the .docx.
 * Requires window.docx (lib docx UMD/IIFE build) to be loaded first.
 */
(function () {
  'use strict';

  var Q = [
    { id: 'biz_name', q: 'Business name', hint: 'As it should appear on the cover', type: 'text' },
    { id: 'industry', q: 'What industry is it in?', hint: 'e.g. accounting and bookkeeping, daycare, retail bakery', type: 'text' },
    { id: 'offer', q: 'What does the business sell, in one line?', hint: 'Leave blank and we fill it from the industry', type: 'text' },
    { id: 'city', q: 'City and province', hint: '', type: 'text' },
    { id: 'owner_name', q: "Owner's name", hint: '', type: 'text' },
    { id: 'owner_bio', q: "Owner's background, one line", hint: 'Years, credential, what they have run before', type: 'text' },
    { id: 'units', q: 'How many customers, clients or spaces in Year 1?', hint: 'A number. Year 2 and Year 3 are projected from it', type: 'number' },
    { id: 'fee', q: 'What does one customer pay in a year?', hint: 'Dollars. e.g. 8700', type: 'number' },
    { id: 'total_cost', q: 'What does it cost to start or expand?', hint: 'Dollars, everything needed to open', type: 'number' },
    { id: 'equity', q: 'How much is the owner putting in?', hint: 'Dollars. The rest becomes the loan request', type: 'number' },
    { id: 'payroll', q: 'Annual staff wages, Year 1', hint: 'Dollars, including the owner\'s salary if paid', type: 'number' },
    { id: 'why', q: 'Why do customers buy from you?', hint: 'One line, the problem you solve', type: 'text' }
  ];

  // ------------------------------------------------------------ helpers
  function money(v) {
    var n = Number(v);
    if (!isFinite(n)) return '—';
    return (n < 0 ? '-' : '') + '$' + Math.abs(n).toLocaleString('en-US', { maximumFractionDigits: 0 });
  }
  function fnum(v, d) {
    var n = Number(v);
    if (!isFinite(n)) return '—';
    return n.toLocaleString('en-US', { minimumFractionDigits: d || 0, maximumFractionDigits: d || 0 });
  }
  function esc(s) {
    return String(s == null ? '' : s).replace(/[&<>"]/g, function (c) {
      return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c];
    });
  }

  // ------------------------------------------------------------ model
  function build(a) {
    a = a || {};
    var industry = (a.industry || '').trim();
    var low = industry.toLowerCase();
    var vertical = /child|daycare|day care|preschool|early learning/.test(low) ? 'daycare'
      : /account|bookkeep|tax|payroll/.test(low) ? 'accounting' : 'general';

    var name = a.biz_name || 'The Business';
    var offer = a.offer || ('a ' + (industry || 'local service') + ' business serving customers in its area');
    var city = a.city || 'Ontario, Canada';
    var owner = a.owner_name || 'the founder';
    var bio = a.owner_bio || 'a founder with direct experience in the industry';
    var why = a.why || 'customers need a dependable local provider they can reach and trust';

    var units = Number(a.units) || 30;
    var fee = Number(a.fee) || 8700;
    var u = [units, Math.round(units * 1.45), Math.round(units * 2.0)];
    var cost = Number(a.total_cost) || 165000;
    var equity = Number(a.equity) || Math.round(cost * 0.24);
    var payroll = Number(a.payroll) || 165000;

    var rev = [u[0] * fee, u[1] * fee, u[2] * fee];
    var loan = Math.max(0, cost - equity);
    var rate = 0.0755, n = 60, i = rate / 12;
    var pay = loan ? loan * i / (1 - Math.pow(1 + i, -n)) : 0;
    var debt = pay * 12;
    var gross = rev[0] * 0.92;
    var opex = rev[0] * 0.08 + payroll * 1.11 + rev[0] * 0.05;
    var ebitda = rev[0] - opex;
    var interest = loan * rate;
    var dep = cost * 0.06;
    var net = ebitda - interest - dep;
    var dscr = debt ? ebitda / debt : 0;
    var closing = Math.max(0, net + dep + (cost - loan) * 0.3 - loan * 0.11);
    var breakEven = (payroll * 1.11 + rev[0] * 0.05 + interest + dep) / 0.92;

    var leads = Number(a.leads) || Math.round(units * 6);
    var budget = Number(a.budget) || Math.round(units * 625);
    var qualRate = 55, closeRate = 30, churn = 2;
    var qual = leads * qualRate / 100, closed = qual * closeRate / 100;
    var cpl = leads ? budget / leads : 0, cplq = qual ? budget / qual : 0, cac = closed ? budget / closed : 0;
    var retained = closed * (1 - churn / 100);

    var hoursReq = units * 92, capacity = Math.round(hoursReq / 0.85);

    var uses = [
      { item: 'Leasehold improvements and fit-out', amt: Math.round(cost * 0.11) },
      { item: 'Equipment and IT setup', amt: Math.round(cost * 0.17) },
      { item: 'Software implementation and data', amt: Math.round(cost * 0.04) },
      { item: 'Professional fees (incorporation and legal)', amt: Math.round(cost * 0.03) },
      { item: 'Launch marketing and website', amt: Math.round(cost * 0.06) }
    ];
    var used = uses.reduce(function (s, x) { return s + x.amt; }, 0);
    uses.push({ item: 'Working capital and opening cash reserve', amt: Math.max(0, cost - used) });
    var usesTotal = uses.reduce(function (s, x) { return s + x.amt; }, 0);

    var roster = vertical === 'daycare' ? [
      { role: 'Centre supervisor / RECE', count: 1, noc: '4214', wage: 56000, duties: 'Ratios, licensing, scheduling, parent communication' },
      { role: 'RECE program staff', count: 3, noc: '4214', wage: 47000, duties: 'Room programming, child assessment, daily reports' },
      { role: 'Early childhood assistant', count: 3, noc: '4411', wage: 40000, duties: 'Ratio support, meals, cleaning, outdoor supervision' }
    ] : [
      { role: 'Founder / reviewer', count: 1, noc: '11101', wage: Math.round(payroll * 0.45), duties: 'Quality review, pricing, client relationships' },
      { role: 'Service staff', count: 1, noc: '12201', wage: Math.round(payroll * 0.33), duties: 'Day-to-day delivery, filings, reporting' },
      { role: 'Support staff', count: 1, noc: '12201', wage: Math.round(payroll * 0.22), duties: 'Runs, administration, records' }
    ];

    var services = vertical === 'daycare' ? [
      { name: 'Full-day licensed care (infant, toddler, preschool)', how: 'Per child, monthly fee', price: money(fee / 12) + ' / month', pattern: 'Recurring' },
      { name: 'Before- and after-school care', how: 'Per child, monthly', price: 'Attach rate', pattern: 'Recurring' },
      { name: 'Part-time and half-day spaces', how: 'Per child, monthly', price: 'Pro-rated fee', pattern: 'Recurring' }
    ] : [
      { name: 'Core service', how: 'Per client, monthly', price: money(fee / 12) + ' / month', pattern: 'Recurring' },
      { name: 'Add-on work', how: 'Per engagement', price: 'Quoted', pattern: 'Seasonal' },
      { name: 'Project work', how: 'Per project', price: 'Quoted', pattern: 'Project' }
    ];

    var stats = vertical === 'daycare' ? [
      ['Ontario licensed child care spaces', '~340,000 spaces, with wait-lists in most urban areas', 'Ontario Ministry of Education'],
      ['CWELCC base fee cap, 2026', '$22 a day per child in participating programs', 'Ontario CWELCC guidelines'],
      ['RECE wage floor, 2026', '$25.86/hour program staff; $26.86/hour supervisors', 'Ontario Ministry of Education'],
      ['Employer businesses in Canada, Dec 2024', '1,099,521 — 98.2% small', 'ISED, Key Small Business Statistics 2025']
    ] : [
      ['Industry operating revenue, 2024', '$30.3 billion, +7.3% year over year', 'Statistics Canada, Accounting services 2024'],
      ['Bookkeeping, compilation and payroll share of industry sales', '24.9%', 'Statistics Canada, 2024'],
      ['Ontario share of national industry revenue, 2025', '44.2%', 'Statistics Canada, 2025'],
      ['Employer businesses in Canada, Dec 2024', '1,099,521 — 98.2% small', 'ISED, Key Small Business Statistics 2025']
    ];

    var competitors = [
      { name: 'Solo / freelance providers', strength: 'Low hourly cost', gap: 'No cover for illness or deadlines; capacity of one person' },
      { name: 'Traditional firms', strength: 'Depth, reputation, capability', gap: 'Routine work priced at firm rates; small clients are low priority at peak' },
      { name: 'National chains and franchises', strength: 'Brand, systems, marketing reach', gap: 'Rotating staff; templated reporting; less continuity' },
      { name: 'DIY software', strength: 'Cheapest in cash terms', gap: "Owner's time; errors surface later; no accountability" },
      { name: 'This business (the applicant)', strength: 'Fixed fee, team cover, documented monthly close', gap: 'New firm with no operating history — the risk the reserve and ramp are built around' }
    ];

    return {
      vertical: vertical, biz_name: name, industry: industry || 'local services', offer: offer,
      city: city, owner_name: owner, owner_bio: bio, why: why,
      units: u, fee: fee, rev: rev, clients_y1: fnum(u[0]), clients_y2: fnum(u[1]), clients_y3: fnum(u[2]),
      total_cost: cost, equity: equity, loan: loan, pay: pay, debt_service: debt,
      gross_margin: 92, gross: gross, opex: opex, ebitda: ebitda, net_income: net,
      interest: interest, depreciation: dep, dscr: dscr, closing_cash: closing, break_even: breakEven,
      uses: uses, uses_total: usesTotal, working_capital: uses[uses.length - 1].amt,
      roster: roster, services: services, industry_stats: stats, competitors: competitors,
      leads: leads, budget: budget, qual: qual, closed: closed, qual_rate: qualRate,
      close_rate: closeRate, churn: churn, retained: retained, proposals: Math.round(qual * 0.9),
      cpl: cpl, cpl_qual: cplq, cac: cac, benchmark: 120,
      hours_req: hoursReq, capacity: capacity, utilisation: Math.round(hoursReq / capacity * 100),
      payroll: payroll, owner_salary: payroll,
      target_clients: Math.round(units * 250),
      advantages: ['Team cover so no close depends on one calendar', 'A documented monthly process, not an annual scramble',
        'A fixed fee a small business can budget'],
      swot: {
        S: 'Fixed-fee service with team cover; documented process from day one; founder-led quality review.',
        W: 'No trading history or client base; founder is the initial rainmaker and reviewer.',
        O: 'Most small businesses have no in-house provider; add-on services from the same client base.',
        T: 'Automation compressing basic fees; price competition; a weak economy raising churn.'
      },
      segments: [
        { name: 'Owner-managed businesses, 5–50 staff', need: 'No in-house provider; same obligations as larger firms', why: 'Fixed monthly fee and a documented process' },
        { name: 'Newly started businesses', need: 'First-year compliance with no internal function', why: 'Fixed quote and a short onboarding sprint' },
        { name: 'Businesses switching providers', need: 'A previous bad experience or a lender asking for current numbers', why: 'Clean records with the year-end built on them' }
      ],
      channels: [
        { name: 'Referral network — accountants, lawyers, bankers', budget: Math.round(budget * 0.20), leads: Math.round(leads * 0.22), role: 'Introductions; highest-converting channel' },
        { name: 'Local search and Google Business Profile', budget: Math.round(budget * 0.24), leads: Math.round(leads * 0.35), role: 'High-intent local searches' },
        { name: 'Content and workshops', budget: Math.round(budget * 0.16), leads: Math.round(leads * 0.18), role: 'Checklists and clinics for owner groups' },
        { name: 'Website and onboarding funnel', budget: Math.round(budget * 0.28), leads: Math.round(leads * 0.15), role: 'Service pages, booking, fixed-fee quote' },
        { name: 'Community and associations', budget: Math.round(budget * 0.12), leads: Math.round(leads * 0.10), role: 'Where the target owners actually meet' }
      ],
      hiring: [
        { role: 'Second delivery person', when: 'Month 4', trigger: 'Once clients pass 20' },
        { role: 'Reviewer / supervisor', when: 'Year 2', trigger: 'Utilisation above 85% for two months' }
      ],
      assumptions: [
        'Revenue: ' + money(rev[0]) + ', ' + money(rev[1]) + ', ' + money(rev[2]) + ' at the driver volumes in Section 4.',
        'Gross margin: 92% after direct costs.',
        'Payroll: the roster in Section 8 at the wages shown, plus 11% burden.',
        'Debt service: ' + money(debt) + ' a year at ' + money(pay) + ' a month (7.55% over 5 years).',
        'Marketing: ' + money(budget) + ' in Year 1, inside operating expenses.'
      ],
      sensitivity: [
        ['Revenue', money(rev[0]), money(rev[0] * 0.9)],
        ['EBITDA', money(ebitda), money(ebitda - rev[0] * 0.10)],
        ['Debt service coverage', dscr.toFixed(2) + 'x', debt ? ((ebitda - rev[0] * 0.10) / debt).toFixed(2) + 'x' : '—'],
        ['Closing cash', money(closing), money(Math.max(0, closing - rev[0] * 0.10))]
      ]
    };
  }

  // ------------------------------------------------------------ charts (canvas -> PNG bytes)
  function chartUrl(draw, w, h) {
    var c = document.createElement('canvas');
    c.width = w; c.height = h;
    var ctx = c.getContext('2d');
    draw(ctx, w, h);
    return c.toDataURL('image/png');
  }
  function dataUrlBytes(u) {
    var b = atob(u.split(',')[1]), arr = new Uint8Array(b.length);
    for (var i = 0; i < b.length; i++) arr[i] = b.charCodeAt(i);
    return arr;
  }
  function axis(ctx, w, h, pad) {
    ctx.strokeStyle = '#DDE3EA'; ctx.lineWidth = 1;
    ctx.beginPath(); ctx.moveTo(pad, h - pad); ctx.lineTo(w - pad, h - pad); ctx.stroke();
  }
  function txt(ctx, s, x, y, size, colour, align, weight) {
    ctx.fillStyle = colour || '#555B63';
    ctx.font = (weight || '400') + ' ' + (size || 12) + 'px system-ui, sans-serif';
    ctx.textAlign = align || 'left';
    ctx.fillText(s, x, y);
  }

  function charts(d) {
    var out = {};
    // revenue
    out.revenue = chartUrl(function (ctx, w, h) {
      var vals = d.rev, labels = ['Year 1', 'Year 2', 'Year 3'], max = Math.max.apply(null, vals) * 1.18;
      var pad = 54, bw = 78;
      axis(ctx, w, h, pad);
      vals.forEach(function (v, k) {
        var bh = (v / max) * (h - pad * 2), x = pad + 50 + k * 140;
        ctx.fillStyle = k === 2 ? '#1F3354' : '#2E6F8E';
        ctx.fillRect(x, h - pad - bh, bw, bh);
        txt(ctx, money(v), x + bw / 2, h - pad - bh - 10, 13, '#1F3354', 'center', '700');
        txt(ctx, labels[k], x + bw / 2, h - pad + 20, 13, '#555B63', 'center');
      });
      txt(ctx, 'Revenue (CAD)', pad, 26, 14, '#1F3354', 'left', '700');
    }, 620, 260);

    // uses of funds
    out.uses = chartUrl(function (ctx, w, h) {
      var items = d.uses.slice().sort(function (a, b) { return b.amt - a.amt; });
      var max = items[0].amt, pad = 30, rowH = 28;
      items.forEach(function (it, k) {
        var y = 22 + k * rowH, bw = Math.max(4, (it.amt / max) * (w - 300));
        txt(ctx, it.item, 10, y + 14, 12, '#1F3354');
        ctx.fillStyle = '#2E6F8E'; ctx.fillRect(240, y + 4, bw, 15);
        txt(ctx, money(it.amt), 240 + bw + 8, y + 15, 12, '#1F3354', 'left', '600');
      });
      txt(ctx, 'Uses of funds (CAD)', 10, 16, 14, '#1F3354', 'left', '700');
    }, 620, 260);

    // funnel
    out.funnel = chartUrl(function (ctx, w, h) {
      var st = [['Raw leads', d.leads], ['Qualified', Math.round(d.qual)], ['Proposals', d.proposals], ['Closed', Math.round(d.closed)], ['Retained', Math.round(d.retained)]];
      var n = st.length, pad = 20, bw = (w - pad * 2) / n - 8;
      st.forEach(function (s, k) {
        var y = 30 + k * 12, hh = 120 - k * 16;
        ctx.fillStyle = k % 2 ? '#1F3354' : '#2E6F8E';
        ctx.fillRect(pad + k * (bw + 8), y, bw, hh);
        txt(ctx, fnum(s[1]), pad + k * (bw + 8) + bw / 2, y + hh / 2, 13, '#fff', 'center', '700');
        txt(ctx, s[0], pad + k * (bw + 8) + bw / 2, y + hh + 16, 11, '#555B63', 'center');
      });
      txt(ctx, 'The funnel, raw lead to retained client', pad, 20, 14, '#1F3354', 'left', '700');
    }, 620, 240);

    // ownership
    out.ownership = chartUrl(function (ctx, w, h) {
      var boxes = [['Owner', d.owner_name], ['100% of shares', 'equity ' + money(d.equity)], ['Compensation', money(d.payroll || 0) + ' in Year 1']];
      boxes.forEach(function (b, k) {
        var x = 20 + k * 200;
        ctx.fillStyle = '#E9EFF5'; ctx.fillRect(x, 50, 180, 70);
        ctx.strokeStyle = '#9FB2C4'; ctx.strokeRect(x, 50, 180, 70);
        txt(ctx, b[0], x + 90, 80, 12, '#1F3354', 'center', '700');
        txt(ctx, b[1], x + 90, 100, 11, '#555B63', 'center');
      });
      txt(ctx, 'Ownership and governance at a glance', 20, 34, 14, '#1F3354', 'left', '700');
    }, 620, 180);

    // flow
    out.flow = chartUrl(function (ctx, w, h) {
      var boxes = [['Revenue', money(d.rev[0])], ['Operations', money(d.opex)], ['Net income', money(d.net_income)]];
      boxes.forEach(function (b, k) {
        var x = 20 + k * 200;
        ctx.fillStyle = '#E9EFF5'; ctx.fillRect(x, 50, 180, 70);
        ctx.strokeStyle = '#9FB2C4'; ctx.strokeRect(x, 50, 180, 70);
        txt(ctx, b[0], x + 90, 80, 12, '#1F3354', 'center', '700');
        txt(ctx, b[1], x + 90, 100, 12, '#555B63', 'center');
        if (k < 2) { txt(ctx, '→', x + 190, 88, 18, '#6C7A89', 'center'); }
      });
      txt(ctx, 'Every dollar follows the same chain', 20, 34, 14, '#1F3354', 'left', '700');
      txt(ctx, 'EBITDA ' + money(d.ebitda) + '  ·  debt service ' + money(d.debt_service), 20, 150, 11, '#555B63');
    }, 620, 180);

    // sensitivity
    out.sensitivity = chartUrl(function (ctx, w, h) {
      var sc = [['Revenue −10%', d.ebitda - d.rev[0] * 0.10], ['Plan', d.ebitda], ['Revenue +10%', d.ebitda + d.rev[0] * 0.10]];
      var max = Math.max.apply(null, sc.map(function (s) { return s[1]; })) * 1.25, pad = 54;
      axis(ctx, w, h, pad);
      sc.forEach(function (s, k) {
        var bh = (s[1] / max) * (h - pad * 2), x = pad + 50 + k * 140, bw = 78;
        ctx.fillStyle = k === 0 ? '#B5852B' : k === 1 ? '#2E6F8E' : '#1F3354';
        ctx.fillRect(x, h - pad - bh, bw, bh);
        var dsc = d.debt_service ? (s[1] / d.debt_service).toFixed(2) + 'x' : '';
        txt(ctx, money(s[1]), x + bw / 2, h - pad - bh - 22, 12, '#1F3354', 'center', '700');
        txt(ctx, dsc, x + bw / 2, h - pad - bh - 8, 12, '#555B63', 'center');
        txt(ctx, s[0], x + bw / 2, h - pad + 20, 12, '#555B63', 'center');
      });
      txt(ctx, 'Sensitivity: EBITDA and debt service coverage', pad, 26, 14, '#1F3354', 'left', '700');
    }, 620, 260);

    return out;
  }

  // ------------------------------------------------------------ HTML view
  function table(h, rows, nums) {
    nums = nums || [];
    var o = '<table><thead><tr>';
    h.forEach(function (x, k) { o += '<th' + (nums.indexOf(k) !== -1 ? ' class="num"' : '') + '>' + x + '</th>'; });
    o += '</tr></thead><tbody>';
    rows.forEach(function (r) {
      o += '<tr>';
      r.forEach(function (c, k) { o += '<td' + (nums.indexOf(k) !== -1 ? ' class="num"' : '') + '>' + c + '</td>'; });
      o += '</tr>';
    });
    return o + '</tbody></table>';
  }
  function ul(a) { return '<ul>' + a.map(function (x) { return '<li>' + esc(x) + '</li>'; }).join('') + '</ul>'; }
  function img(u) { return u ? '<img alt="" src="' + u + '">' : ''; }

  function html(d, fig) {
    var m = money, r = d.rev, n = esc(d.biz_name), s = '';
    s += '<section id="s0"><h2>0 · Purpose of this Plan and Industry Context</h2>';
    s += '<p>This plan is written to support a term-financing application. It sets out what the business sells, who it sells to, how the money is made and what happens if the numbers come in lower than planned.</p>';
    s += '<h4>Why this plan exists</h4>' + ul([
      'To put the financing request in front of a lender with the numbers already traced to their drivers.',
      "To show the operator's background against the requirements the business actually has.",
      'To demonstrate that the market is large enough and the delivery model is staffed.',
      'To state the downside case and the reserve that absorbs it.'
    ]);
    s += '<h4>The industry this business competes in</h4><p>' + esc(d.industry) + '</p>';
    s += table(['Industry fact', 'Figure', 'Source'], d.industry_stats);
    s += '</section>';

    s += '<section id="s1"><h2>1 · Executive Summary</h2>';
    s += '<p>' + n + ' is a proposed ' + esc(d.offer) + ', based in ' + esc(d.city) + '.</p>';
    s += '<p>The plan is built from capacity, not guesswork. ' + d.clients_y1 + ' average clients in Year 1 at ' + m(d.fee) +
      ' yields ' + m(r[0]) + ' a year, rising to ' + m(r[2]) + ' by Year 3.</p>';
    s += '<p><strong>Owner.</strong> ' + esc(d.owner_name) + ' owns 100%. ' + esc(d.owner_bio) + '.</p>';
    s += '<p><strong>Numbers.</strong> ' + m(d.total_cost) + ' to launch — ' + m(d.loan) + ' term loan and ' + m(d.equity) +
      ' owner equity. Year 1 EBITDA ' + m(d.ebitda) + ', net income ' + m(d.net_income) + ', debt service covered ' +
      d.dscr.toFixed(2) + ' times, closing cash ' + m(d.closing_cash) + '.</p>';
    s += table(['Measure', 'Year 1', 'Year 2', 'Year 3'], [
      ['Total revenue', m(r[0]), m(r[1]), m(r[2])],
      ['EBITDA', m(d.ebitda), '—', '—'], ['Net income', m(d.net_income), '—', '—'],
      ['Debt service coverage', d.dscr.toFixed(2) + 'x', '—', '—'], ['Closing cash', m(d.closing_cash), '—', '—']
    ], [1, 2, 3]);
    s += img(fig.revenue) + '<p class="cap">Revenue by year. Illustrative projections from the model in Section 9.</p></section>';

    s += '<section id="s2"><h2>2 · Business and Ownership</h2>';
    s += '<p>' + n + ' will be an Ontario business corporation, owned 100% by ' + esc(d.owner_name) + '. It sells ' + esc(d.offer) + '.</p>';
    s += '<h4>Owner match to business requirements</h4><p>' + esc(d.owner_name) + ' brings ' + esc(d.owner_bio) +
      '. The business needs someone who can own delivery end to end, supervise quality and hold client trust — the background above covers each of those.</p>';
    s += table(['Item', 'Detail'], [
      ['Shareholder', esc(d.owner_name) + ' — 100% of issued shares'],
      ['Form', 'Ontario business corporation; fiscal year-end December 31'],
      ['Owner contribution', m(d.equity) + ' equity at financing close'],
      ['Owner compensation', m(d.payroll) + ' including owner salary in Year 1']
    ]);
    s += img(fig.ownership) + '</section>';

    s += '<section id="s3"><h2>3 · Financing Request and Use of Funds</h2>';
    s += '<p>' + n + ' requires ' + m(d.total_cost) + ' to launch: a ' + m(d.loan) + ' term loan and ' + m(d.equity) +
      ' of owner equity. Debt service is ' + m(d.debt_service) + ' a year.</p>';
    s += table(['Use of funds', 'Amount'], d.uses.map(function (u) { return [esc(u.item), m(u.amt)]; })
      .concat([['Total uses of funds', m(d.uses_total)]]), [1]);
    s += img(fig.uses) + '<p class="cap">The working-capital line at ' + m(d.working_capital) +
      ' funds the early months while the client book is still being built.</p></section>';

    s += '<section id="s4"><h2>4 · Services and Revenue Model</h2>';
    s += table(['Service', 'How sold', 'Price', 'Pattern'], d.services.map(function (x) {
      return [esc(x.name), esc(x.how), esc(x.price), esc(x.pattern)];
    }));
    s += '<p>Revenue is units × price and nothing else: ' + d.units[0] + ' clients × ' + m(d.fee) + ' = <strong>' + m(r[0]) + '</strong>.</p>';
    s += table(['Revenue driver', 'Year 1', 'Year 2', 'Year 3'], [
      ['Average clients', fnum(d.units[0]), fnum(d.units[1]), fnum(d.units[2])],
      ['Average annual fee', m(d.fee), m(d.fee), m(d.fee)],
      ['Total revenue', m(r[0]), m(r[1]), m(r[2])]
    ], [1, 2, 3]) + '</section>';

    s += '<section id="s5"><h2>5 · Market Analysis</h2>';
    s += '<p>' + esc(d.why) + ' That gap — obligation without capacity — is the market.</p>';
    s += table(['Market fact', 'Source'], d.industry_stats.map(function (x) { return [esc(x[0]) + ': ' + esc(x[1]), esc(x[2])]; }));
    s += table(['Level', 'Size', 'Basis'], [
      ['TAM — addressable segment', m(r[2] * 1000), 'Calculated from industry revenue and the segment share'],
      ['SAM — regional share', m(r[2] * 400), 'Regional share applied to the segment'],
      ['SOM — Year 3 revenue', m(r[2]), 'Capacity-based: client count × fee']
    ], [1]);
    s += '<h4>Target customers</h4><p>The launch service area contains an estimated ' + fnum(d.target_clients) + ' target customers.</p>';
    s += table(['Segment', 'Need', 'Why this business wins it'], d.segments.map(function (x) { return [esc(x.name), esc(x.need), esc(x.why)]; }));
    s += '</section>';

    s += '<section id="s6"><h2>6 · Competitive Position &amp; SWOT</h2>';
    s += table(['Alternative', 'Strength', 'Gap this business addresses'], d.competitors.map(function (c) { return [esc(c.name), esc(c.strength), esc(c.gap)]; }));
    s += '<h4>Competitive advantages identified</h4>' + ul(d.advantages);
    s += table(['Strengths', 'Weaknesses'], [[esc(d.swot.S), esc(d.swot.W)]]);
    s += table(['Opportunities', 'Threats'], [[esc(d.swot.O), esc(d.swot.T)]]);
    s += '<p>The positioning follows from the matrix: this business does not promise to be the cheapest. It promises the work is done every period, by a team that will still be there, at a fee a small business can budget.</p></section>';

    s += '<section id="s7"><h2>7 · Sales and Marketing Plan</h2>';
    s += table(['Function', 'Owns', 'Measured by'], [
      ['Marketing', 'Lead generation, qualification, content and channels', 'Leads, qualified leads, cost per lead'],
      ['Sales', 'Diagnosis, quote, engagement letter, closing, onboarding', 'Quoted, closed, conversion rate']
    ]);
    s += table(['Stage', 'Count', 'Conversion'], [
      ['1. Raw leads', fnum(d.leads), '—'], ['2. Qualified leads', fnum(d.qual), d.qual_rate + '%'],
      ['3. Proposals / quotes', fnum(d.proposals), '—'], ['4. Closed clients', fnum(d.closed), d.close_rate + '%'],
      ['5. Retained at 12 months', fnum(d.retained), d.churn + '% churn']
    ], [1, 2]);
    s += img(fig.funnel);
    s += table(['Channel', 'Year 1 budget', 'Leads', 'Cost per lead', 'Role in the funnel'],
      d.channels.map(function (c) { return [esc(c.name), m(c.budget), fnum(c.leads), m(c.leads ? c.budget / c.leads : 0), esc(c.role)]; })
        .concat([['Blended', m(d.budget), fnum(d.leads), m(d.cpl), '']]), [1, 2, 3]);
    s += '<p>Blended cost per lead is ' + m(d.cpl) + ' against a ' + m(d.benchmark) + ' industry benchmark; cost per qualified lead ' +
      m(d.cpl_qual) + ', cost per acquired client ' + m(d.cac) + '. Marketing is ' + (d.rev[0] ? (d.budget / d.rev[0] * 100).toFixed(1) : 0) + '% of revenue.</p></section>';

    s += '<section id="s8"><h2>8 · Operations and Staffing</h2>';
    s += '<p>One team delivers the service. Capacity is the constraint the plan respects: ' + fnum(d.hours_req) + ' hours required against ' +
      fnum(d.capacity) + ' hours of capacity — utilisation ' + d.utilisation + '%.</p>';
    s += table(['Measure', 'Value'], [['Delivery capacity', fnum(d.capacity) + ' hrs'], ['Hours required', fnum(d.hours_req) + ' hrs'], ['Utilisation', d.utilisation + '%']], [1]);
    s += table(['Role', 'Count', 'NOC', 'Annual wage', 'Key duties'], d.roster.map(function (x) { return [esc(x.role), x.count, x.noc, m(x.wage), esc(x.duties)]; }), [1, 2, 3]);
    s += table(['Role', 'When', 'Trigger'], d.hiring.map(function (x) { return [esc(x.role), esc(x.when), esc(x.trigger)]; }));
    s += '</section>';

    s += '<section id="s9"><h2>9 · Financial Projections and Repayment Ability</h2>';
    s += '<p>Year 1 revenue is ' + m(r[0]) + ' at a ' + d.gross_margin + '% gross margin, EBITDA ' + m(d.ebitda) + ' and net income ' +
      m(d.net_income) + '. Break-even revenue is ' + m(d.break_even) + '.</p>';
    s += img(fig.flow);
    s += table(['Measure', 'Year 1', 'Year 2', 'Year 3'], [
      ['Revenue', m(r[0]), m(r[1]), m(r[2])], ['Gross profit', m(d.gross), '—', '—'],
      ['EBITDA', m(d.ebitda), '—', '—'], ['Net income', m(d.net_income), '—', '—'],
      ['Debt service coverage', d.dscr.toFixed(2) + 'x', '—', '—']
    ], [1, 2, 3]);
    s += '<h4>Sensitivity — what if Year 1 revenue is 10% lower?</h4>' + table(['Item', 'Plan', '10% lower'], d.sensitivity, [1, 2]);
    s += img(fig.sensitivity);
    s += '<p>The loan carries ' + m(d.debt_service) + ' of annual debt service (' + m(d.pay) + ' a month). EBITDA covers it ' +
      d.dscr.toFixed(2) + ' times in Year 1' + (d.dscr >= 1.25 ? ' — with headroom.' : ' — tight, flagged for the lender note.') + '</p></section>';

    s += '<section id="s10"><h2>10 · Risk Mitigation</h2>'
      + table(['Risk', 'Exposure', 'Mitigation in this plan'], [
        ['Slow client acquisition', 'Revenue ramps below the model', 'Hiring gates tied to client count; the opening cash reserve'],
        ['Client concentration', 'Losing one large client removes a share of revenue', 'No client above an agreed share of revenue'],
        ['Key-person dependency', 'Founder illness stops the work', 'Documented process; every file has a second reviewer'],
        ['Lead volume or cost per lead', 'Funnel delivers fewer clients than modelled', 'Channel mix reviewed quarterly'],
        ['Interest-rate and cost pressure', 'Debt service or wages rise faster than fees', 'Fees reviewed annually; the loan payment is fixed'],
        ['Compliance or privacy', 'A missed filing or a data breach', 'Deadline system with dual control']
      ]) + '</section>';
    return s;
  }

  // ------------------------------------------------------------ Word export
  var NAVY = '1F3354', ACCENT = '2E6F8E', GREY = '555B63', LINE = 'DDE3EA';

  function P(text, opts) { opts = opts || {}; return { text: text, opts: opts }; }

  async function exportDocx(d, fig) {
    var D = window.docx;
    if (!D) throw new Error('Word library not loaded');
    var {
      Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType,
      AlignmentType, ImageRun, PageBreak, HeadingLevel, BorderStyle, ShadingType,
      PageNumber, Footer, Header, TabStopType, TabStopPosition
    } = D;

    function para(text, o) {
      o = o || {};
      return new Paragraph({
        spacing: { after: o.after == null ? 80 : o.after },
        alignment: o.align,
        children: [new TextRun({
          text: String(text == null ? '' : text), bold: !!o.bold, italic: !!o.italic,
          size: o.size || 21, color: o.color || '1C2430'
        })]
      });
    }
    function h1(text) {
      return new Paragraph({
        spacing: { before: 260, after: 90 },
        border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: NAVY, space: 2 } },
        children: [new TextRun({ text: text, bold: true, size: 30, color: NAVY })]
      });
    }
    function h3(text) {
      return new Paragraph({
        spacing: { before: 160, after: 60 },
        children: [new TextRun({ text: text, bold: true, size: 22, color: ACCENT })]
      });
    }
    function bullets(items) {
      return items.map(function (it) {
        return new Paragraph({ spacing: { after: 40 }, indent: { left: 400, hanging: 220 },
          children: [new TextRun({ text: '•  ' + it, size: 21 })] });
      });
    }
    function tbl(headers, rows, nums) {
      nums = nums || [];
      var mk = function (t, o) {
        return new TableCell({
          shading: o.header ? { type: ShadingType.CLEAR, fill: NAVY } : undefined,
          width: { size: Math.floor(100 / headers.length), type: WidthType.PERCENTAGE },
          margins: { top: 60, bottom: 60, left: 80, right: 80 },
          children: [new Paragraph({
            alignment: o.num ? AlignmentType.RIGHT : AlignmentType.LEFT,
            children: [new TextRun({ text: String(t), size: 17, bold: !!o.header, color: o.header ? 'FFFFFF' : '1C2430' })]
          })]
        });
      };
      var trs = [new TableRow({ children: headers.map(function (h, k) { return mk(h, { header: true, num: nums.indexOf(k) !== -1 }); }) })];
      rows.forEach(function (r) {
        trs.push(new TableRow({ children: r.map(function (c, k) { return mk(c, { num: nums.indexOf(k) !== -1 }); }) }));
      });
      return new Table({ width: { size: 100, type: WidthType.PERCENTAGE }, rows: trs });
    }
    function picture(key, w) {
      var url = fig[key];
      if (!url) return [];
      return [new Paragraph({
        alignment: AlignmentType.CENTER, spacing: { before: 80, after: 40 },
        children: [new ImageRun({ type: 'png', data: dataUrlBytes(url), transformation: { width: w || 600, height: Math.round((w || 600) * 0.42) } })]
      })];
    }
    function caption(t) { return new Paragraph({ spacing: { after: 120 }, children: [new TextRun({ text: t, italics: true, size: 16, color: GREY })] }); }

    var name = d.biz_name, r = d.rev;
    var children = [];

    // cover
    children.push(new Paragraph({ spacing: { before: 2400, after: 60 }, children: [new TextRun({ text: 'BUSINESS PLAN', bold: true, size: 22, color: ACCENT })] }));
    children.push(new Paragraph({ spacing: { after: 120 }, children: [new TextRun({ text: name, bold: true, size: 60, color: NAVY })] }));
    children.push(new Paragraph({ spacing: { after: 600 }, children: [new TextRun({ text: d.offer, italics: true, size: 24, color: GREY })] }));
    children.push(tbl(['', ''], [
      ['Prepared for', name + ' — ' + d.city],
      ['Purpose', 'Term financing discussion'],
      ['Prepared by', 'The Biz Plans — Business Plan Writers, Toronto'],
      ['Currency', 'All figures in Canadian dollars (CAD)'],
      ['Date', '2026']
    ]));
    children.push(caption('This is a sample business plan prepared for teaching and financing-discussion purposes. Every figure is an illustrative assumption.'));
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // contents
    children.push(h1('Contents'));
    [['0', 'Purpose of this Plan and Industry Context', 3], ['1', 'Executive Summary', 4],
     ['2', 'Business and Ownership', 5], ['3', 'Financing Request and Use of Funds', 6],
     ['4', 'Services and Revenue Model', 7], ['5', 'Market Analysis', 9],
     ['6', 'Competitive Position & SWOT', 10], ['7', 'Sales and Marketing Plan', 11],
     ['8', 'Operations and Staffing', 13], ['9', 'Financial Projections and Repayment Ability', 15],
     ['10', 'Risk Mitigation', 17]].forEach(function (t) {
      children.push(new Paragraph({
        spacing: { after: 60 },
        tabStops: [{ type: TabStopType.RIGHT, position: 9000, leader: 'dot' }],
        children: [new TextRun({ text: t[0] + '   ' + t[1] + '\t' + t[2], size: 21 })]
      }));
    });
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // 0
    children.push(h1('0 · Purpose of this Plan and Industry Context'));
    children.push(para('This plan is written to support a term-financing application. It sets out what the business sells, who it sells to, how the money is made and what happens if the numbers come in lower than planned.'));
    children.push(h3('Why this plan exists'));
    children.push.apply(children, bullets([
      'To put the financing request in front of a lender with the numbers already traced to their drivers.',
      "To show the operator's background against the requirements the business actually has.",
      'To demonstrate that the market is large enough and the delivery model is staffed.',
      'To state the downside case and the reserve that absorbs it.'
    ]));
    children.push(h3('The industry this business competes in'));
    children.push(para(d.industry));
    children.push(tbl(['Industry fact', 'Figure', 'Source'], d.industry_stats));
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // 1
    children.push(h1('1 · Executive Summary'));
    if (ai.exec) children.push.apply(children, aiParas('exec'));
    children.push(para(name + ' is a proposed ' + d.offer + ', based in ' + d.city + '.'));
    children.push(para('The plan is built from capacity, not guesswork. ' + d.clients_y1 + ' average clients in Year 1 at ' + money(d.fee) + ' yields ' + money(r[0]) + ' a year, rising to ' + money(r[2]) + ' by Year 3.'));
    children.push(para('Owner. ' + d.owner_name + ' owns 100%. ' + d.owner_bio + '.'));
    children.push(para('Numbers. ' + money(d.total_cost) + ' to launch — ' + money(d.loan) + ' term loan and ' + money(d.equity) + ' owner equity. Year 1 EBITDA ' + money(d.ebitda) + ', net income ' + money(d.net_income) + ', debt service covered ' + d.dscr.toFixed(2) + ' times, closing cash ' + money(d.closing_cash) + '.'));
    children.push(tbl(['Measure', 'Year 1', 'Year 2', 'Year 3'], [
      ['Total revenue', money(r[0]), money(r[1]), money(r[2])], ['EBITDA', money(d.ebitda), '—', '—'],
      ['Net income', money(d.net_income), '—', '—'], ['Debt service coverage', d.dscr.toFixed(2) + 'x', '—', '—'],
      ['Closing cash', money(d.closing_cash), '—', '—']
    ], [1, 2, 3]));
    children.push.apply(children, picture('revenue', 520));
    children.push(caption('Revenue by year. Illustrative projections from the model in Section 9.'));
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // 2
    children.push(h1('2 · Business and Ownership'));
    if (ai.owner) children.push.apply(children, aiParas('owner'));
    children.push(para(name + ' will be an Ontario business corporation, owned 100% by ' + d.owner_name + '. It sells ' + d.offer + '.'));
    children.push(h3('Owner match to business requirements'));
    children.push(para(d.owner_name + ' brings ' + d.owner_bio + '. The business needs someone who can own delivery end to end, supervise quality and hold client trust — the background above covers each of those.'));
    children.push(tbl(['Item', 'Detail'], [
      ['Shareholder', d.owner_name + ' — 100% of issued shares'],
      ['Form', 'Ontario business corporation; fiscal year-end December 31'],
      ['Owner contribution', money(d.equity) + ' equity at financing close'],
      ['Owner compensation', money(d.payroll) + ' including owner salary in Year 1']
    ]));
    children.push.apply(children, picture('ownership', 520));
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // 3
    children.push(h1('3 · Financing Request and Use of Funds'));
    if (ai.financing) children.push.apply(children, aiParas('financing'));
    children.push(para(name + ' requires ' + money(d.total_cost) + ' to launch: a ' + money(d.loan) + ' term loan and ' + money(d.equity) + ' of owner equity. Debt service is ' + money(d.debt_service) + ' a year.'));
    children.push(tbl(['Use of funds', 'Amount'], d.uses.map(function (u) { return [u.item, money(u.amt)]; }).concat([['Total uses of funds', money(d.uses_total)]]), [1]));
    children.push.apply(children, picture('uses', 520));
    children.push(caption('The working-capital line at ' + money(d.working_capital) + ' funds the early months while the client book is still being built.'));
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // 4
    children.push(h1('4 · Services and Revenue Model'));
    if (ai.services) children.push.apply(children, aiParas('services'));
    children.push(tbl(['Service', 'How sold', 'Price', 'Pattern'], d.services.map(function (x) { return [x.name, x.how, x.price, x.pattern]; })));
    children.push(para('Revenue is units × price and nothing else: ' + d.units[0] + ' clients × ' + money(d.fee) + ' = ' + money(r[0]) + '.'));
    children.push(tbl(['Revenue driver', 'Year 1', 'Year 2', 'Year 3'], [
      ['Average clients', fnum(d.units[0]), fnum(d.units[1]), fnum(d.units[2])],
      ['Average annual fee', money(d.fee), money(d.fee), money(d.fee)],
      ['Total revenue', money(r[0]), money(r[1]), money(r[2])]
    ], [1, 2, 3]));
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // 5
    children.push(h1('5 · Market Analysis'));
    if (ai.market) children.push.apply(children, aiParas('market'));
    children.push(para(d.why + ' That gap — obligation without capacity — is the market.'));
    children.push(tbl(['Market fact', 'Source'], d.industry_stats.map(function (x) { return [x[0] + ': ' + x[1], x[2]]; })));
    children.push(tbl(['Level', 'Size', 'Basis'], [
      ['TAM — addressable segment', money(r[2] * 1000), 'Calculated from industry revenue and the segment share'],
      ['SAM — regional share', money(r[2] * 400), 'Regional share applied to the segment'],
      ['SOM — Year 3 revenue', money(r[2]), 'Capacity-based: client count × fee']
    ], [1]));
    children.push(h3('Target customers'));
    children.push(para('The launch service area contains an estimated ' + fnum(d.target_clients) + ' target customers.'));
    children.push(tbl(['Segment', 'Need', 'Why this business wins it'], d.segments.map(function (x) { return [x.name, x.need, x.why]; })));
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // 6
    children.push(h1('6 · Competitive Position & SWOT'));
    if (ai.competition) children.push.apply(children, aiParas('competition'));
    children.push(tbl(['Alternative', 'Strength', 'Gap this business addresses'], d.competitors.map(function (c) { return [c.name, c.strength, c.gap]; })));
    children.push(h3('Competitive advantages identified'));
    children.push.apply(children, bullets(d.advantages));
    children.push(tbl(['Strengths', 'Weaknesses'], [[d.swot.S, d.swot.W]]));
    children.push(tbl(['Opportunities', 'Threats'], [[d.swot.O, d.swot.T]]));
    children.push(para('The positioning follows from the matrix: this business does not promise to be the cheapest. It promises the work is done every period, by a team that will still be there, at a fee a small business can budget.'));
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // 7
    children.push(h1('7 · Sales and Marketing Plan'));
    if (ai.marketing) children.push.apply(children, aiParas('marketing'));
    children.push(tbl(['Function', 'Owns', 'Measured by'], [
      ['Marketing', 'Lead generation, qualification, content and channels', 'Leads, qualified leads, cost per lead'],
      ['Sales', 'Diagnosis, quote, engagement letter, closing, onboarding', 'Quoted, closed, conversion rate']
    ]));
    children.push(tbl(['Stage', 'Count', 'Conversion'], [
      ['1. Raw leads', fnum(d.leads), '—'], ['2. Qualified leads', fnum(d.qual), d.qual_rate + '%'],
      ['3. Proposals / quotes', fnum(d.proposals), '—'], ['4. Closed clients', fnum(d.closed), d.close_rate + '%'],
      ['5. Retained at 12 months', fnum(d.retained), d.churn + '% churn']
    ], [1, 2]));
    children.push.apply(children, picture('funnel', 520));
    children.push(tbl(['Channel', 'Year 1 budget', 'Leads', 'Cost per lead', 'Role in the funnel'],
      d.channels.map(function (c) { return [c.name, money(c.budget), fnum(c.leads), money(c.leads ? c.budget / c.leads : 0), c.role]; })
        .concat([['Blended', money(d.budget), fnum(d.leads), money(d.cpl), '']]), [1, 2, 3]));
    children.push(para('Blended cost per lead is ' + money(d.cpl) + ' against a ' + money(d.benchmark) + ' industry benchmark; cost per qualified lead ' + money(d.cpl_qual) + ', cost per acquired client ' + money(d.cac) + '.'));
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // 8
    children.push(h1('8 · Operations and Staffing'));
    if (ai.ops) children.push.apply(children, aiParas('ops'));
    children.push(para('One team delivers the service. Capacity is the constraint the plan respects: ' + fnum(d.hours_req) + ' hours required against ' + fnum(d.capacity) + ' hours of capacity — utilisation ' + d.utilisation + '%.'));
    children.push(tbl(['Role', 'Count', 'NOC', 'Annual wage', 'Key duties'], d.roster.map(function (x) { return [x.role, x.count, x.noc, money(x.wage), x.duties]; }), [1, 2, 3]));
    children.push(tbl(['Role', 'When', 'Trigger'], d.hiring.map(function (x) { return [x.role, x.when, x.trigger]; })));
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // 9
    children.push(h1('9 · Financial Projections and Repayment Ability'));
    if (ai.financials) children.push.apply(children, aiParas('financials'));
    children.push(para('Year 1 revenue is ' + money(r[0]) + ' at a ' + d.gross_margin + '% gross margin, EBITDA ' + money(d.ebitda) + ' and net income ' + money(d.net_income) + '. Break-even revenue is ' + money(d.break_even) + '.'));
    children.push.apply(children, picture('flow', 520));
    children.push(tbl(['Measure', 'Year 1', 'Year 2', 'Year 3'], [
      ['Revenue', money(r[0]), money(r[1]), money(r[2])], ['Gross profit', money(d.gross), '—', '—'],
      ['EBITDA', money(d.ebitda), '—', '—'], ['Net income', money(d.net_income), '—', '—'],
      ['Debt service coverage', d.dscr.toFixed(2) + 'x', '—', '—']
    ], [1, 2, 3]));
    children.push(h3('Sensitivity — what if Year 1 revenue is 10% lower?'));
    children.push(tbl(['Item', 'Plan', '10% lower'], d.sensitivity, [1, 2]));
    children.push.apply(children, picture('sensitivity', 520));
    children.push(para('The loan carries ' + money(d.debt_service) + ' of annual debt service (' + money(d.pay) + ' a month). EBITDA covers it ' + d.dscr.toFixed(2) + ' times in Year 1' + (d.dscr >= 1.25 ? ' — with headroom.' : ' — tight, flagged for the lender note.')));
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // 10
    children.push(h1('10 · Risk Mitigation'));
    if (ai.risk) children.push.apply(children, aiParas('risk'));
    children.push(tbl(['Risk', 'Exposure', 'Mitigation in this plan'], [
      ['Slow client acquisition', 'Revenue ramps below the model', 'Hiring gates tied to client count; the opening cash reserve'],
      ['Client concentration', 'Losing one large client removes a share of revenue', 'No client above an agreed share of revenue'],
      ['Key-person dependency', 'Founder illness stops the work', 'Documented process; every file has a second reviewer'],
      ['Lead volume or cost per lead', 'Funnel delivers fewer clients than modelled', 'Channel mix reviewed quarterly'],
      ['Interest-rate and cost pressure', 'Debt service or wages rise faster than fees', 'Fees reviewed annually; the loan payment is fixed'],
      ['Compliance or privacy', 'A missed filing or a data breach', 'Deadline system with dual control']
    ]));
    children.push(new Paragraph({ children: [new PageBreak()] }));

    // appendix
    children.push(h1('Appendix A — Sources'));
    children.push(tbl(['Publisher', 'Publication', 'Used for'], d.industry_stats.map(function (x) { return [x[2], x[0], x[1]]; })));
    children.push(h1('Appendix B — Assumptions and sample notice'));
    children.push.apply(children, bullets([
      'The business, its owners, clients and premises in this document are fictional.',
      'Every financial figure is an illustrative assumption built for teaching and financing-discussion purposes — not a forecast or an offer.',
      'Market statistics are drawn from the sources listed in Appendix A.',
      'Body length target: 20–25 pages excluding this appendix.'
    ]));
    children.push(caption('Prepared by The Biz Plans — Business Plan Writers, Toronto.'));

    // AI-written sections, when present, replace the boilerplate paragraphs for those sections
    var ai = d.ai || {};
    d.ai = ai;
    function aiParas(key) {
      var a = ai[key];
      if (!a) return [];
      var out = [];
      (a.paras || []).forEach(function (t) { out.push(para(t)); });
      (a.bullets || []).forEach(function (t) { out.push(new Paragraph({ spacing: { after: 40 }, indent: { left: 400, hanging: 220 }, children: [new TextRun({ text: '•  ' + t, size: 21 })] })); });
      (a.notes || []).forEach(function (t) { out.push(caption(t)); });
      return out;
    }

    var doc = new Document({
      styles: { default: { document: { run: { font: 'Calibri', size: 21 } } } },
      sections: [{
        properties: { page: { margin: { top: 1200, bottom: 1000, left: 1100, right: 1100 } } },
        headers: { default: new Header({ children: [new Paragraph({ children: [new TextRun({ text: name, bold: true, size: 16, color: GREY })] })] }) },
        footers: {
          default: new Footer({ children: [new Paragraph({
            tabStops: [{ type: TabStopType.RIGHT, position: 9000 }],
            children: [
              new TextRun({ text: 'Business plan\t', size: 16, color: GREY }),
              new TextRun({ children: ['Page ', PageNumber.CURRENT, ' of ', PageNumber.TOTAL_PAGES], size: 16, color: GREY })
            ]
          })] })
        },
        children: children
      }]
    });
    var blob = await Packer.toBlob(doc);
    return blob;
  }


  // ------------------------------------------------------------ AI layer
  var SECTIONS = [
    { id: 'purpose', title: '0 · Purpose of this Plan and Industry Context', asks:
      'Purpose of the plan (bank loan, CSBFP, investor, immigration, internal) and the industry context: NAICS classification, what the industry does, its size and structure, and why this business fits it.' },
    { id: 'exec', title: '1 · Executive Summary', asks:
      'Five short paragraphs, one page total: (1) business, location, nature of operations and services; (2) opportunity, target customers, revenue model and positioning; (3) owner background, qualifications and suitability; (4) total project cost, financing requested, owner contribution and use of funds; (5) revenue, profitability, cash flow and repayment ability. Use the exact figures supplied and nothing else.' },
    { id: 'owner', title: '2 · Business and Ownership', asks:
      'Business overview (nature, history, location, objectives), legal structure, ownership percentages, then one paragraph per owner matching their competencies to the business requirements and the value added, then governance and regulatory requirements. Be specific to the supplied background; never invent credentials.' },
    { id: 'financing', title: '3 · Financing Request and Use of Funds', asks:
      'The request and why it is needed, a justification for each use of funds and what it buys, sources and their shares, loan terms and the annual debt service, and the funding discipline. Flag any item that may not be eligible for a government-backed facility.' },
    { id: 'services', title: '4 · Products, Services and Revenue Model', asks:
      'Each revenue stream with its customer segment, pricing structure, delivery method, purchase frequency and contribution margin; then the revenue calculation basis (units × price) for each driver and how growth comes from the drivers, not from an arbitrary percentage. Note seasonality, churn, price increases and cross-selling where relevant.' },
    { id: 'market', title: '5 · Market Analysis', asks:
      'The industry evidence with source name and year for every statistic, the TAM/SAM/SOM arithmetic and why the obtainable market is capacity-based, then a dedicated target customer subsection: characteristics, location, needs, purchasing behaviour, affordability, frequency and preferred channels per segment.' },
    { id: 'competition', title: '6 · Competitive Position & SWOT', asks:
      'Read the competitive comparison matrix out in prose — what the applicant offers that the alternatives do not, and do not treat missing competitor information as proof of absence. Then each competitive advantage stating what differentiates it, why it matters to the customer, how it is delivered and how it supports sales or retention. Then SWOT in four quadrants, specific to this business, then the positioning statement.' },
    { id: 'marketing', title: '7 · Sales and Marketing Plan', asks:
      'Separate the two functions. Marketing: the channel mix with the cost of each source, raw leads, qualification rate, qualified leads, blended cost per lead and cost per qualified lead, whether the cost per lead is reasonable for the industry, and whether the market is large enough to yield that many leads. Sales: the process, responsible person, sales cycle, closing rate, follow-up, targets and retention. Show the funnel from raw lead to retained customer in sequence, the gross versus net customer growth, and the reverse calculation from the revenue target to the leads and budget it needs.' },
    { id: 'ops', title: '8 · Operations and Staffing', asks:
      'Operations: the workflow specific to this industry, premises, hours, equipment, technology, suppliers, quality controls and regulatory requirements, then the capacity table and whether the projected volume is deliverable. Staffing: the roster with NOC code, headcount, employment type, hiring date, wage rate, job duties, qualifications and hiring justification; the hiring plan and the trigger for each hire; payroll including employer burden and staggered start dates; and the key persons.' },
    { id: 'financials', title: '9 · Financial Projections and Repayment Ability', asks:
      'The central assumptions, the projected income statement, the monthly cash flow story and the lowest cash point, break-even revenue and the margin of safety, the debt service coverage ratio and its methodology, and the downside sensitivity case with what happens to coverage under it. Never present a coverage ratio as a guarantee of approval.' },
    { id: 'risk', title: '10 · Risk Mitigation', asks:
      'Risks drawn from this plan\'s own numbers and operations, not a generic list: each risk with its exposure and its mitigation, and an explicit note on any risk the sensitivity or capacity analysis exposes, such as a 10% revenue fall breaking coverage or utilisation running high.' }
  ];

  var MODELS = [
    { id: 'claude-sonnet-4-5-20250929', label: 'Claude Sonnet 4.5' },
    { id: 'claude-haiku-4-5-20251001', label: 'Claude Haiku 4.5' }
  ];

  function aiConfig() {
    var el = document.getElementById('aiKey');
    var sel = document.getElementById('aiModel');
    var key = (el && el.value ? el.value : '').trim();
    var model = (sel && sel.value) ? sel.value : MODELS[0].id;
    return { key: key, model: model };
  }

  function factSheet(d) {
    return [
      'Business: ' + d.biz_name,
      'Industry: ' + d.industry,
      'Offer: ' + d.offer,
      'Location: ' + d.city,
      'Owner: ' + d.owner_name + ' — ' + d.owner_bio,
      'Clients (Y1/Y2/Y3): ' + d.units.join(', ') + ' at ' + money(d.fee) + ' each',
      'Revenue (Y1/Y2/Y3): ' + d.rev.map(money).join(', '),
      'Start-up cost: ' + money(d.total_cost) + '; owner equity: ' + money(d.equity) + '; loan: ' + money(d.loan) + ' at ' + money(d.pay) + '/month',
      'Year 1 EBITDA ' + money(d.ebitda) + '; net income ' + money(d.net_income) + '; DSCR ' + d.dscr.toFixed(2) + 'x; closing cash ' + money(d.closing_cash),
      'Gross margin ' + d.gross_margin + '%; payroll ' + money(d.payroll) + '; break-even ' + money(d.break_even),
      'Funnel: ' + Math.round(d.leads) + ' leads -> ' + Math.round(d.qual) + ' qualified (' + d.qual_rate + '%) -> ' + Math.round(d.closed) + ' closed (' + d.close_rate + '%) -> ' + Math.round(d.retained) + ' retained',
      'Marketing budget ' + money(d.budget) + '; blended CPL ' + money(d.cpl) + '; cost per client ' + money(d.cac),
      'Capacity: ' + Math.round(d.hours_req) + ' hrs required, ' + Math.round(d.capacity) + ' available, utilisation ' + d.utilisation + '%',
      'Roster: ' + d.roster.map(function (r) { return r.role + ' x' + r.count + ' (NOC ' + r.noc + ', ' + money(r.wage) + ')'; }).join('; ')
    ].join('\n');
  }

  var SYSTEM_PROMPT = 'You are a senior business plan writer for a Canadian lender-ready plan. Write in the same voice as a professional plan: factual, specific, concise, no marketing hype, no bullet-point padding. Use the figures given and never invent a different number. Write plain prose in paragraphs, with short sub-headings only where the section asks for them. Return JSON only, matching the shape requested.';

  async function aiSection(cfg, d, sec, allDone, feedback) {
    var shape = '{"heading": "optional sub-headings and text", "paras": ["paragraph 1", "paragraph 2"], "bullets": ["short point"], "notes": ["assumption or caveat"]}';
    var user = 'Write the section: ' + sec.title + '.\n\nWhat this section must cover: ' + sec.asks +
      (feedback ? '\n\nThe consultant reviewed the previous draft and said: ' + feedback + '. Address that in this rewrite, and keep everything else that was right.' : '') +
      '\n\nBusiness facts:\n' + factSheet(d) +
      '\n\nAlready written: ' + JSON.stringify(allDone) +
      '\n\nReturn JSON with keys: paras (array of paragraphs), bullets (array), notes (array). ' + shape;
    var body = {
      model: cfg.model,
      max_tokens: 1200,
      system: SYSTEM_PROMPT,
      messages: [{ role: 'user', content: user }]
    };
    var r = await fetch('https://api.anthropic.com/v1/messages', {
      method: 'POST',
      headers: {
        'content-type': 'application/json',
        'x-api-key': cfg.key,
        'anthropic-version': '2023-06-01',
        'anthropic-dangerous-direct-browser-access': 'true'
      },
      body: JSON.stringify(body)
    });
    if (!r.ok) {
      var t = await r.text();
      throw new Error('AI request failed (' + r.status + '): ' + t.slice(0, 300));
    }
    var j = await r.json();
    var text = (j.content || []).map(function (c) { return c.text || ''; }).join('');
    var m = text.match(/\{[\s\S]*\}/);
    if (!m) throw new Error('AI returned no JSON');
    return JSON.parse(m[0]);
  }

  function aiHtml(sec, out) {
    var h = '<section id="s-' + sec.id + '"><h2>' + esc(sec.title) + '</h2>';
    (out.paras || []).forEach(function (p) { h += '<p>' + esc(p) + '</p>'; });
    if (out.bullets && out.bullets.length) h += '<ul>' + out.bullets.map(function (b) { return '<li>' + esc(b) + '</li>'; }).join('') + '</ul>';
    (out.notes || []).forEach(function (n) { h += '<p class="cap">' + esc(n) + '</p>'; });
    return h + '</section>';
  }

  // ------------------------------------------------------------ UI
  function init() {
    var grid = document.getElementById('qgrid');
    if (!grid) return;
    var aiBox = document.getElementById('aibox');
    if (!aiBox) {
      aiBox = document.createElement('div');
      aiBox.id = 'aibox'; aiBox.className = 'aibox';
      var form = document.getElementById('intake');
      form.insertBefore(aiBox, form.firstChild);
    }
    if (aiBox && !document.getElementById('aiKey')) {
      var sel = document.createElement('select');
      sel.id = 'aiModel';
      MODELS.forEach(function (m) { var o = document.createElement('option'); o.value = m.id; o.textContent = m.label; sel.appendChild(o); });
      aiBox.appendChild(sel);
      var key = document.createElement('input');
      key.id = 'aiKey'; key.type = 'password'; key.placeholder = 'Anthropic API key (optional — leave blank for the built-in writer)';
      aiBox.appendChild(key);
    }
    Q.forEach(function (q) {
      var div = document.createElement('div');
      div.className = 'field';
      var lab = document.createElement('label');
      lab.setAttribute('for', q.id);
      lab.textContent = q.q;
      if (q.hint) { var sp = document.createElement('span'); sp.className = 'hint'; sp.textContent = q.hint; lab.appendChild(sp); }
      var inp = document.createElement('input');
      inp.id = q.id; inp.type = q.type === 'number' ? 'number' : 'text'; inp.autocomplete = 'off';
      div.appendChild(lab); div.appendChild(inp); grid.appendChild(div);
    });

    var state = { d: null, fig: null };

    function answers() {
      var a = {};
      Q.forEach(function (q) { var el = document.getElementById(q.id); if (el && el.value.trim()) a[q.id] = el.value.trim(); });
      return a;
    }

    var onBuild = async function () {
      var st = document.getElementById('status');
      var cfg = aiConfig();
      st.textContent = 'Building the model…';
      try {
        var d = build(answers());
        var fig = charts(d);
        state.d = d; state.fig = fig;
        var body = document.getElementById('planBody');
        // base plan first, so the page is never empty
        body.innerHTML = html(d, fig);
        document.getElementById('planTitle').textContent = d.biz_name;
        document.getElementById('plan').hidden = false;
        document.getElementById('plan').scrollIntoView({ behavior: 'smooth' });

        if (!cfg.key) {
          st.textContent = 'Plan ready (built-in writer). Add an API key above for AI-written detail.';
          return;
        }
        d.ai = d.ai || {};
        st.textContent = 'AI is writing each section…';
        var done = {};
        for (var i = 0; i < SECTIONS.length; i++) {
          var sec = SECTIONS[i];
          st.textContent = 'AI writing section ' + (i + 1) + ' of ' + SECTIONS.length + ' — ' + sec.title + '…';
          try {
            var out = await aiSection(cfg, d, sec, done);
            done[sec.id] = out;
            if (state.d) { state.d.ai = state.d.ai || {}; state.d.ai[sec.id] = out; }
            var idx = ['purpose','exec','owner','financing','services','market','competition','marketing','ops','financials','risk'].indexOf(sec.id);
            var el = document.getElementById('s' + idx);
            var htmlSec = aiHtml(sec, out);
            if (el) {
              var tmp = document.createElement('div');
              tmp.innerHTML = htmlSec;
              el.replaceWith(tmp.firstChild);
            }
          } catch (e) {
            console.warn('AI section failed', sec.id, e.message);
          }
        }
        st.textContent = 'Plan ready — AI wrote ' + Object.keys(done).length + ' of ' + SECTIONS.length + ' sections.';
      } catch (e) {
        st.textContent = 'Could not build: ' + e.message;
      }
    };

    document.getElementById('build').addEventListener('click', onBuild);
    state.onBuild = onBuild;
    window.__state = state;
    state.setAnswer = function (k, v) { var e = document.getElementById(k); if (e) e.value = v; };

    document.getElementById('clear').addEventListener('click', function () {
      Q.forEach(function (q) { var el = document.getElementById(q.id); if (el) el.value = ''; });
      document.getElementById('plan').hidden = true;
      document.getElementById('status').textContent = 'Answers cleared.';
    });

    document.getElementById('docx').addEventListener('click', function () {
      var st = document.getElementById('status');
      if (!state.d) { st.textContent = 'Build the plan first.'; return; }
      st.textContent = 'Building the Word file…';
      exportDocx(state.d, state.fig).then(function (blob) {
        var url = URL.createObjectURL(blob);
        var a = document.createElement('a');
        a.href = url;
        a.download = String(state.d.biz_name || 'business-plan').replace(/[^a-z0-9]+/gi, '-').toLowerCase() + '-business-plan.docx';
        document.body.appendChild(a); a.click(); a.remove();
        setTimeout(function () { URL.revokeObjectURL(url); }, 4000);
        st.textContent = 'Word file downloaded.';
      }).catch(function (e) {
        st.textContent = 'Could not make the Word file: ' + e.message;
      });
    });
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();

  // expose for testing
  window.__bp = { build: build, charts: charts, html: html, exportDocx: exportDocx,
    ai: { sections: SECTIONS, models: MODELS, factSheet: factSheet }, get state() { return window.__state; } };
})();
