(function () {
  const U = window.Util;
  const S = window.Store;
  const X = window.Xlsx;
  const $ = (s) => document.querySelector(s);
  const esc = (v) => String(v == null ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;').replace(/'/g, '&#39;');
  const TABS = ['home', 'add', 'stats', 'me'];
  const TITLES = {
    home: '有钱记账', add: '记一笔', stats: '统计', me: '我的',
    search: '搜索筛选', detail: '账单详情', manage: '管理',
    recurring: '周期记账', budget: '预算设置', export: '下载账单',
  };
  const EMOJIS = ['📒', '🧳', '💼', '🏠', '🎯', '💰', '💵', '🏦', '🅰️', '💬', '💳', '🍜', '🚕', '🛍️', '🎮', '💊', '📚', '🎁', '✈️', '🧾', '🍵', '🐱', '✨', '🏆'];
  const COLORS = ['#2B7BF6', '#22B573', '#FF6B57', '#F5A623', '#8B7BF5', '#FF6B9D', '#43B7E8', '#98A2B3'];
  const WEEKS = ['周日', '周一', '周二', '周三', '周四', '周五', '周六'];

  let ui = {
    page: 'home',
    stack: [],
    month: U.nowMonth(),
    bookId: S.getState().activeBookId,
    sMonth: U.nowMonth(),
    sBookId: 'all',
    search: { keyword: '', type: 'all', showFilter: false, bookId: 'all', accountId: 'all', categoryId: 'all', tagId: 'all', startDate: '', endDate: '', minAmount: '', maxAmount: '' },
    form: null,
    manageType: 'book',
    manageForm: null,
    recurringForm: null,
    exp: { range: 'all', bookId: 'all', startDate: U.shiftMonth(U.nowMonth(), -2) + '-01', endDate: U.formatDate(new Date()) },
    sheet: null,
  };

  function toast(msg) {
    const el = $('#toast');
    el.textContent = msg;
    el.classList.add('show');
    clearTimeout(toast._t);
    toast._t = setTimeout(() => el.classList.remove('show'), 1800);
  }

  function blankForm() {
    const s = S.getState();
    const cats = s.categories.filter((c) => c.type === 'expense');
    return {
      id: null, type: 'expense', amount: '', categoryId: cats[0] ? cats[0].id : null,
      accountId: s.accounts[0] ? s.accounts[0].id : null,
      toAccountId: s.accounts[1] ? s.accounts[1].id : null,
      bookId: s.activeBookId, tagIds: [], note: '', date: U.formatDate(new Date()),
      time: U.nowTime(), images: [],
    };
  }

  function go(page, params) {
    ui.stack.push(ui.page);
    ui.page = page;
    if (params) Object.assign(ui, params);
    if (page === 'add' && !ui.form) ui.form = blankForm();
    render();
    window.scrollTo(0, 0);
  }
  function tab(page) {
    ui.stack = [];
    ui.page = page;
    if (page === 'add') ui.form = blankForm();
    render();
    window.scrollTo(0, 0);
  }
  function back() {
    const prev = ui.stack.pop() || 'home';
    ui.page = prev;
    render();
    window.scrollTo(0, 0);
  }

  function openSheet(html) {
    ui.sheet = html;
    renderSheet();
  }
  function closeSheet() {
    ui.sheet = null;
    renderSheet();
  }
  function renderSheet() {
    const root = $('#sheet');
    root.innerHTML = ui.sheet ? '<div class="sheet-mask" data-act="closeSheet"></div><div class="sheet-box">' + ui.sheet + '</div>' : '';
    root.classList.toggle('show', !!ui.sheet);
  }

  function renderTopbar() {
    const isTab = TABS.indexOf(ui.page) >= 0;
    $('#topbar').innerHTML = (isTab ? '' : '<button class="back" data-act="back" aria-label="返回">‹</button>') +
      '<span>' + esc(TITLES[ui.page] || '有钱记账') + '</span>';
  }
  function renderTabbar() {
    const el = $('#tabbar');
    if (TABS.indexOf(ui.page) < 0) { el.classList.add('hide'); return; }
    el.classList.remove('hide');
    const items = [
      ['home', '🏠', '首页'],
      ['add', '+', '记一笔'],
      ['stats', '📊', '统计'],
      ['me', '👤', '我的'],
    ];
    el.innerHTML = items.map(([key, ico, label]) =>
      '<button class="tab-item ' + (ui.page === key ? 'active' : '') + (key === 'add' ? ' add' : '') + '" data-act="tab" data-page="' + key + '">' +
      (key === 'add' ? '<span class="tab-add">+</span>' : '<span class="tab-ico">' + ico + '</span>') +
      '<span>' + label + '</span></button>'
    ).join('');
  }

  /* ---------- views ---------- */

  function billRows(bills, s) {
    return bills.map((b) => {
      const cat = b.type === 'transfer' ? { icon: '⇄', name: '账户转账', color: '#8B7BF5' } : S.getCategory(b.categoryId, s);
      const acc = S.getAccount(b.accountId, s);
      let title = b.note || cat.name;
      let amountText = '';
      let amountClass = '';
      if (b.type === 'expense') { amountText = '-' + U.formatMoney(b.amount); amountClass = 'expense-text'; }
      else if (b.type === 'income') { amountText = '+' + U.formatMoney(b.amount); amountClass = 'income-text'; }
      else {
        title = b.note || (acc.name + ' → ' + S.getAccount(b.toAccountId, s).name);
        amountText = U.formatMoney(b.amount);
      }
      const tags = (b.tagIds || []).map((tid) => { const t = S.getTag(tid, s); return t ? '<span class="tag">' + esc(t.name) + '</span>' : ''; }).join('');
      return '<div class="bill-row" data-act="detail" data-id="' + b.id + '">' +
        '<div class="cat-ico" style="background:' + esc(cat.color || '#98A2B3') + '22">' + esc(cat.icon) + '</div>' +
        '<div class="bill-main"><div class="bill-title"><span class="txt">' + esc(title) + '</span>' + tags + '</div>' +
        '<span class="bill-sub">' + esc(acc.name) + (b.time ? ' · ' + esc(b.time) : '') + ((b.images && b.images.length) ? ' · 📎' : '') + '</span></div>' +
        '<span class="bill-amount num ' + amountClass + '">' + amountText + '</span></div>';
    }).join('');
  }

  function viewHome() {
    const s = S.getState();
    const stats = S.getMonthStats(ui.month, ui.bookId);
    const book = ui.bookId === 'all' ? { icon: '📒', name: '全部账本' } : S.getBook(ui.bookId, s);
    const bills = S.sortBills(s.bills.filter((b) => U.monthOf(b.date) === ui.month && (ui.bookId === 'all' || b.bookId === ui.bookId)));
    const map = {};
    bills.forEach((b) => { (map[b.date] = map[b.date] || []).push(b); });
    const groups = Object.keys(map).sort().reverse().map((date) => {
      let exp = 0, inc = 0;
      map[date].forEach((b) => { if (b.type === 'expense') exp += Number(b.amount || 0); if (b.type === 'income') inc += Number(b.amount || 0); });
      return '<div class="card day-group"><div class="day-head"><div><b>' + U.dateLabel(date) + '</b><span class="week">' + U.weekdayLabel(date) + '</span></div>' +
        '<div class="totals">' + (exp ? '<span>支 ' + U.formatMoney(exp) + '</span>' : '') + (inc ? '<span>收 ' + U.formatMoney(inc) + '</span>' : '') + '</div></div>' +
        billRows(map[date], s) + '</div>';
    }).join('');
    const total = Number(s.budget.total || 0);
    const pct = total ? Math.min(100, Math.round(stats.expense / total * 100)) : 0;
    const over = total > 0 && stats.expense > total;
    const tip = total ? (over ? '已超支 ¥' + U.formatMoney(stats.expense - total) + ' · 点击调整' : '已用 ' + pct + '% · 剩余 ¥' + U.formatMoney(total - stats.expense)) : '点击设置月度预算';
    return '<div class="hero"><div class="hero-top">' +
      '<button class="pill-btn" data-act="pickBook">' + esc(book.icon) + ' ' + esc(book.name) + ' ▾</button>' +
      '<div class="month-nav"><button data-act="month" data-delta="-1">‹</button><span>' + U.monthLabel(ui.month) + '</span>' +
      '<button data-act="month" data-delta="1" ' + (ui.month >= U.nowMonth() ? 'disabled' : '') + '>›</button></div></div>' +
      '<div class="hero-label">本月支出（元）</div><div class="hero-amount num">' + U.formatMoney(stats.expense) + '</div>' +
      '<div class="hero-summary"><div class="col"><span>收入</span><span class="num">' + U.formatMoney(stats.income) + '</span></div><div class="sep"></div>' +
      '<div class="col"><span>结余</span><span class="num">' + U.formatMoney(stats.balance) + '</span></div><div class="sep"></div>' +
      '<div class="col" data-act="go" data-page="budget"><span>预算</span><span class="num">' + (total ? U.formatMoney(total) : '设置') + '</span></div></div>' +
      (total > 0 ? '<div class="budget-track" data-act="go" data-page="budget"><div class="budget-fill ' + (over ? 'over' : '') + '" style="width:' + pct + '%"></div></div><span class="budget-tip" data-act="go" data-page="budget">' + tip + '</span>' : '') +
      '</div>' +
      '<div class="card quick-row">' +
      quick('⌕', '搜索筛选', '#EEF4FF', '#2B7BF6', 'go', 'search') +
      quick('↻', '周期记账', '#E9F8F2', '#22B573', 'go', 'recurring') +
      quick('↓', '下载账单', '#FFF3E8', '#F59A3D', 'go', 'export') +
      quick('◎', '预算设置', '#F1EEFF', '#8B7BF5', 'go', 'budget') +
      '</div>' +
      '<div class="list-head"><span class="section-title">账单明细</span><span class="muted">共 ' + bills.length + ' 笔</span></div>' +
      (groups || '<div class="card empty-wrap"><div class="empty-icon">📭</div><div class="empty-title">本月还没有账单</div><div class="empty-desc">记下第一笔，或先载入示例数据体验</div><button class="btn-ghost" data-act="loadDemo">载入示例数据</button></div>');
  }

  function quick(ico, label, bg, color, act, page) {
    return '<button class="quick-item" data-act="' + act + '" data-page="' + page + '"><span class="quick-ico" style="background:' + bg + ';color:' + color + '">' + ico + '</span>' + label + '</button>';
  }

  function viewAdd() {
    const s = S.getState();
    const f = ui.form;
    const cats = s.categories.filter((c) => c.type === (f.type === 'income' ? 'income' : 'expense'));
    const catHtml = f.type === 'transfer' ? '' : '<div class="card block"><div class="block-title">选择分类</div><div class="cat-grid">' +
      cats.map((c) => '<button class="cat-cell ' + (c.id === f.categoryId ? 'active' : '') + '" data-act="cat" data-id="' + c.id + '">' +
        '<span class="cat-circle" style="' + (c.id === f.categoryId ? 'background:' + esc(c.color) : '') + '">' + esc(c.icon) + '</span>' +
        '<span class="cat-name">' + esc(c.name) + '</span></button>').join('') + '</div></div>';
    const accPills = (field) => '<div class="chip-row">' + s.accounts.map((a) =>
      '<button class="chip ' + (f[field] === a.id ? 'selected' : '') + '" data-act="acc" data-field="' + field + '" data-id="' + a.id + '">' + esc(a.icon) + ' ' + esc(a.name) + '</button>'
    ).join('') + '</div>';
    const tagHtml = '<div class="chip-row">' + s.tags.map((t) =>
      '<button class="chip ' + (f.tagIds.indexOf(t.id) >= 0 ? 'selected' : '') + '" data-act="tag" data-id="' + t.id + '">' + esc(t.name) + '</button>'
    ).join('') + '</div>';
    const imgHtml = (f.images || []).map((src, i) =>
      '<div class="img-cell"><img src="' + esc(src) + '" data-act="previewImg" data-idx="' + i + '"><button class="img-del" data-act="delImg" data-idx="' + i + '">×</button></div>'
    ).join('') + ((f.images || []).length < 3 ? '<button class="img-add" data-act="pickImg">+</button>' : '');
    return '<div class="card block" style="padding:4px"><div class="seg">' +
      ['expense', 'income', 'transfer'].map((t) => '<button class="seg-item ' + (f.type === t ? 'active ' + (t === 'expense' ? 'exp' : t === 'income' ? 'inc' : '') : '') + '" data-act="type" data-type="' + t + '">' + ({ expense: '支出', income: '收入', transfer: '转账' })[t] + '</button>').join('') +
      '</div></div>' +
      '<div class="card amount-card"><span class="currency">¥</span><input id="amountInput" type="text" inputmode="decimal" placeholder="0.00" value="' + esc(f.amount) + '" data-field="amount"></div>' +
      catHtml +
      '<div class="card block"><div class="block-title">' + (f.type === 'transfer' ? '转出账户' : '账户') + '</div>' + accPills('accountId') +
      (f.type === 'transfer' ? '<div class="divider" style="margin:10px 0"></div><div class="block-title">转入账户</div>' + accPills('toAccountId') : '') + '</div>' +
      '<div class="card block"><div class="block-title">标签</div>' + tagHtml + '</div>' +
      '<div class="card block">' +
      formLine('账本', '<select data-field="bookId">' + s.books.map((b) => '<option value="' + b.id + '" ' + (f.bookId === b.id ? 'selected' : '') + '>' + esc(b.name) + '</option>').join('') + '</select>') +
      formLine('日期', '<input type="date" value="' + esc(f.date) + '" data-field="date">') +
      formLine('时间', '<input type="time" value="' + esc(f.time) + '" data-field="time">') +
      '<div class="form-line"><label>备注</label><input type="text" maxlength="80" placeholder="写点什么，方便以后回忆" value="' + esc(f.note) + '" data-field="note"></div>' +
      '</div>' +
      '<div class="card block"><div class="block-title between"><span>凭证图片（最多 3 张）</span><span class="muted">拍照 / 相册</span></div><div class="img-grid">' + imgHtml + '</div></div>' +
      '<input type="file" id="imgInput" accept="image/*" multiple hidden>' +
      '<button class="btn-primary" data-act="saveBill">' + (f.id ? '保存修改' : '保存账单') + '</button>' +
      (f.id ? '<button class="btn-danger" style="margin-top:10px" data-act="delBill">删除这笔账单</button>' : '');
  }

  function formLine(label, control) {
    return '<div class="form-line"><label>' + label + '</label>' + control + '</div>';
  }

  function viewStats() {
    const s = S.getState();
    const stats = S.getMonthStats(ui.sMonth, ui.sBookId);
    const total = Number(s.budget.total || 0);
    const pct = total ? Math.min(100, Math.round(stats.expense / total * 100)) : 0;
    const over = total > 0 && stats.expense > total;
    const maxRatio = stats.categories.length ? stats.categories[0].ratio : 1;
    const catHtml = stats.categories.map((c) => {
      const cb = Number((s.budget.categories || {})[c.category.id] || 0);
      return '<div class="cat-stat"><div class="head"><span>' + esc(c.category.icon) + ' ' + esc(c.category.name) + (cb && c.amount > cb ? ' <span class="tag" style="color:#FF6B57;background:#FFF1EF">超预算</span>' : '') + '</span>' +
        '<span><b class="num">¥' + U.formatMoney(c.amount) + '</b> <span class="muted">' + Math.round(c.ratio * 100) + '%</span></span></div>' +
        '<div class="pct-track"><div class="pct-fill" style="width:' + Math.max(6, Math.round(c.ratio / maxRatio * 100)) + '%;background:' + esc(c.category.color) + '"></div></div></div>';
    }).join('');
    const trend = [];
    let maxAmt = 0;
    for (let i = 5; i >= 0; i--) {
      const m = U.shiftMonth(ui.sMonth, -i);
      const st = S.getMonthStats(m, ui.sBookId);
      maxAmt = Math.max(maxAmt, st.expense, st.income);
      trend.push({ label: Number(m.split('-')[1]) + '月', expense: st.expense, income: st.income });
    }
    const chart = trend.map((t) => '<div class="col"><div class="bars">' +
      '<div class="bar exp" style="height:' + (maxAmt ? Math.max(2, Math.round(t.expense / maxAmt * 96)) : 0) + 'px"></div>' +
      '<div class="bar inc" style="height:' + (maxAmt ? Math.max(2, Math.round(t.income / maxAmt * 96)) : 0) + 'px"></div>' +
      '</div><span class="lbl">' + t.label + '</span></div>').join('');
    const bookName = ui.sBookId === 'all' ? '全部账本' : S.getBook(ui.sBookId, s).name;
    return '<div class="card month-bar"><button data-act="smonth" data-delta="-1">‹</button><span class="title">' + U.monthLabel(ui.sMonth) + '</span>' +
      '<button data-act="smonth" data-delta="1" ' + (ui.sMonth >= U.nowMonth() ? 'disabled' : '') + '>›</button>' +
      '<button class="btn-mini" data-act="pickStatsBook">' + esc(bookName) + ' ▾</button></div>' +
      '<div class="card summary-card">' +
      '<div class="col"><span class="label">支出</span><span class="val num expense-text">' + U.formatMoney(stats.expense) + '</span></div>' +
      '<div class="col"><span class="label">收入</span><span class="val num income-text">' + U.formatMoney(stats.income) + '</span></div>' +
      '<div class="col"><span class="label">结余</span><span class="val num">' + U.formatMoney(stats.balance) + '</span></div></div>' +
      '<div class="card block" data-act="go" data-page="budget"><div class="between"><span class="section-title">月度预算</span><span class="muted">调整 ›</span></div>' +
      (total ? '<div class="between" style="margin:10px 0 6px;font-size:12px;color:#667085"><span>已用 ¥' + U.formatMoney(stats.expense) + ' / ¥' + U.formatMoney(total) + '</span><span class="' + (over ? 'expense-text' : 'income-text') + '">' + pct + '%</span></div>' +
        '<div class="pct-track" style="height:7px"><div class="pct-fill" style="width:' + pct + '%;background:' + (over ? '#FF6B57' : '#2B7BF6') + '"></div></div>' : '<div class="muted" style="margin-top:8px">尚未设置月度预算，点击设置</div>') +
      '</div>' +
      '<div class="card block"><div class="between" style="margin-bottom:14px"><span class="section-title">支出分类占比</span><span class="muted">共 ' + stats.categories.length + ' 类</span></div>' +
      (catHtml || '<div class="empty-wrap"><div class="empty-icon">📊</div><div class="empty-desc">本月暂无支出数据</div></div>') + '</div>' +
      '<div class="card block"><div class="between" style="margin-bottom:14px"><span class="section-title">近 6 个月趋势</span><span class="muted"><span style="color:#FF6B57">■</span> 支出 <span style="color:#22B573">■</span> 收入</span></div>' +
      '<div class="chart">' + chart + '</div></div>';
  }

  function viewMe() {
    const s = S.getState();
    let net = 0;
    s.accounts.forEach((a) => { net += S.getAccountBalance(a.id, s); });
    const row = (ico, bg, text, sub, act, page, danger) =>
      '<div class="menu-row" data-act="' + act + '" ' + (page ? 'data-page="' + page + '"' : '') + (act === 'manage' ? ' data-type="' + bg.split('|')[1] + '"' : '') + '>' +
      '<span class="menu-ico" style="background:' + bg.split('|')[0] + '">' + ico + '</span>' +
      '<span class="menu-txt ' + (danger ? 'danger' : '') + '">' + text + '</span>' +
      (sub ? '<span class="menu-val">' + sub + '</span>' : '') + '<span class="menu-arrow">›</span></div>';
    return '<div class="hero-net"><div class="label">净资产（元）</div><div class="amount num">' + U.signedYuan(net) + '</div>' +
      '<div class="meta">' + s.accounts.length + ' 个账户 · ' + s.books.length + ' 个账本 · ' + s.bills.length + ' 笔账单</div></div>' +
      '<div class="card menu-group">' +
      row('📒', '#EEF4FF|book', '账本管理', '', 'manage', 'book') +
      row('💳', '#E9F8F2|account', '账户管理', s.accounts.length + ' 个', 'manage', 'account') +
      row('🏷️', '#FFF3E8|category', '分类管理', s.categories.length + ' 个', 'manage', 'category') +
      row('✨', '#F1EEFF|tag', '标签管理', s.tags.length + ' 个', 'manage', 'tag') + '</div>' +
      '<div class="card menu-group">' +
      row('↻', '#E9F8F2|', '周期记账', s.recurring.length + ' 条规则', 'go', 'recurring') +
      row('◎', '#EEF4FF|', '预算设置', '', 'go', 'budget') + '</div>' +
      '<div class="card menu-group">' +
      row('↓', '#EEF4FF|', '下载账单（Excel）', '', 'go', 'export') +
      row('📄', '#FFF3E8|', '载入示例数据', '', 'loadDemo') +
      row('🗑️', '#FFF1EF|', '清空所有账单', '', 'clearBills', '', true) +
      row('♻️', '#F4F6FA|', '恢复初始设置', '', 'resetAll', '', true) + '</div>' +
      '<div class="footnote">数据仅保存在当前浏览器本地，无需登录，不会上传。换设备请用「下载账单」导出备份。</div>';
  }

  function searchResultsHtml() {
    const s = S.getState();
    const d = ui.search;
    const kw = d.keyword.trim().toLowerCase();
    const min = d.minAmount ? U.parseYuan(d.minAmount) : 0;
    const max = d.maxAmount ? U.parseYuan(d.maxAmount) : Number.MAX_SAFE_INTEGER;
    let expense = 0, income = 0;
    const matched = S.sortBills(s.bills.filter((b) => {
      if (d.type !== 'all' && b.type !== d.type) return false;
      if (d.bookId !== 'all' && b.bookId !== d.bookId) return false;
      if (d.accountId !== 'all' && b.accountId !== d.accountId && b.toAccountId !== d.accountId) return false;
      if (d.categoryId !== 'all' && b.categoryId !== d.categoryId) return false;
      if (d.tagId !== 'all' && (b.tagIds || []).indexOf(d.tagId) < 0) return false;
      if (d.startDate && b.date < d.startDate) return false;
      if (d.endDate && b.date > d.endDate) return false;
      const amt = Number(b.amount || 0);
      if (!isFinite(min) || !isFinite(max) || amt < min || amt > max) return false;
      if (kw) {
        const cat = S.getCategory(b.categoryId, s);
        const acc = S.getAccount(b.accountId, s);
        const tags = (b.tagIds || []).map((tid) => { const t = S.getTag(tid, s); return t ? t.name : ''; }).join(' ');
        if ([b.note || '', cat.name, acc.name, tags, b.date].join(' ').toLowerCase().indexOf(kw) < 0) return false;
      }
      if (b.type === 'expense') expense += amt;
      if (b.type === 'income') income += amt;
      return true;
    }));
    if (!matched.length) return '<div class="card empty-wrap"><div class="empty-icon">🔍</div><div class="empty-title">没有符合条件的账单</div><div class="empty-desc">试试放宽筛选条件</div></div>';
    return '<div class="list-head"><span>找到 ' + matched.length + ' 笔</span><span class="muted">支出 ¥' + U.formatMoney(expense) + ' · 收入 ¥' + U.formatMoney(income) + '</span></div>' +
      '<div class="card">' + billRows(matched, s) + '</div>';
  }

  function viewSearch() {
    const s = S.getState();
    const d = ui.search;
    const opt = (list, value, allLabel) => '<option value="all"' + (value === 'all' ? ' selected' : '') + '>' + allLabel + '</option>' +
      list.map((x) => '<option value="' + x.id + '"' + (value === x.id ? ' selected' : '') + '>' + esc(x.name) + '</option>').join('');
    const filter = d.showFilter ? '<div class="card block" style="margin-top:10px">' +
      formLine('账本', '<select data-sf="bookId">' + opt(s.books, d.bookId, '全部账本') + '</select>') +
      formLine('账户', '<select data-sf="accountId">' + opt(s.accounts, d.accountId, '全部账户') + '</select>') +
      formLine('分类', '<select data-sf="categoryId">' + opt(s.categories, d.categoryId, '全部分类') + '</select>') +
      formLine('标签', '<select data-sf="tagId">' + opt(s.tags, d.tagId, '全部标签') + '</select>') +
      formLine('开始日期', '<input type="date" data-sf="startDate" value="' + d.startDate + '">') +
      formLine('结束日期', '<input type="date" data-sf="endDate" value="' + d.endDate + '">') +
      '<div class="form-line"><label>金额区间</label><span><input type="text" inputmode="decimal" style="width:64px;text-align:center;border:none;background:#F4F6FA;border-radius:6px;padding:5px" placeholder="最低" data-sf="minAmount" value="' + d.minAmount + '"> ~ <input type="text" inputmode="decimal" style="width:64px;text-align:center;border:none;background:#F4F6FA;border-radius:6px;padding:5px" placeholder="最高" data-sf="maxAmount" value="' + d.maxAmount + '"></span></div>' +
      '<button class="btn-ghost" style="margin-top:10px" data-act="resetSearch">重置筛选</button></div>' : '';
    return '<div class="card block" style="display:flex;align-items:center;padding:10px 12px"><span style="font-size:18px;color:#98A2B3;margin-right:8px">⌕</span>' +
      '<input id="searchInput" type="text" placeholder="搜索备注、分类、账户、标签" value="' + esc(d.keyword) + '" data-field="searchKeyword" style="flex:1;border:none;outline:none;background:transparent">' +
      (d.keyword ? '<button data-act="clearKeyword" style="color:#98A2B3;font-size:18px">×</button>' : '') + '</div>' +
      '<div class="between" style="margin-bottom:4px"><div class="seg" style="flex:1">' +
      [['all', '全部'], ['expense', '支出'], ['income', '收入'], ['transfer', '转账']].map(([k, v]) =>
        '<button class="seg-item ' + (d.type === k ? 'active' : '') + '" data-act="stype" data-type="' + k + '">' + v + '</button>').join('') +
      '</div><button class="btn-mini" style="margin-left:8px" data-act="toggleFilter">' + (d.showFilter ? '收起 ▲' : '筛选 ▼') + '</button></div>' +
      filter + '<div id="searchResults">' + searchResultsHtml() + '</div>';
  }

  function viewDetail() {
    const b = S.byId(S.getState().bills, ui.detailId);
    if (!b) return '<div class="card empty-wrap"><div class="empty-title">账单不存在</div><button class="btn-ghost" data-act="back">返回</button></div>';
    const s = S.getState();
    const cat = b.type === 'transfer' ? { icon: '⇄', name: '账户转账' } : S.getCategory(b.categoryId, s);
    const typeLabel = b.type === 'expense' ? '支出' : b.type === 'income' ? '收入' : '转账';
    const amountText = b.type === 'expense' ? '-' + U.formatMoney(b.amount) : b.type === 'income' ? '+' + U.formatMoney(b.amount) : U.formatMoney(b.amount);
    const tags = (b.tagIds || []).map((tid) => { const t = S.getTag(tid, s); return t ? '<span class="tag">' + esc(t.name) + '</span>' : ''; }).join('');
    return '<div class="hero" style="text-align:center;padding:20px 16px"><div style="font-size:13px;opacity:.9">' + esc(cat.icon) + ' ' + esc(cat.name) + '</div>' +
      '<div class="hero-amount num" style="color:#fff">' + amountText + '</div><div style="font-size:11px;opacity:.75;margin-top:5px">' + typeLabel + '</div></div>' +
      '<div class="card block">' +
      infoRow('分类', esc(cat.icon) + ' ' + esc(cat.name)) +
      (b.type === 'transfer' ? infoRow('转出账户', esc(S.getAccount(b.accountId, s).name)) + infoRow('转入账户', esc(S.getAccount(b.toAccountId, s).name)) : infoRow('账户', esc(S.getAccount(b.accountId, s).name))) +
      infoRow('账本', esc(S.getBook(b.bookId, s).name)) +
      infoRow('时间', esc(b.date) + ' ' + esc(b.time || '')) +
      ((b.tagIds || []).length ? infoRow('标签', tags) : '') +
      (b.note ? infoRow('备注', esc(b.note)) : '') + '</div>' +
      ((b.images && b.images.length) ? '<div class="card block"><div class="block-title">凭证图片</div><div class="img-grid">' +
        b.images.map((src, i) => '<div class="img-cell"><img src="' + esc(src) + '" data-act="previewImg" data-idx="' + i + '"></div>').join('') +
        '</div></div>' : '') +
      '<button class="btn-primary" data-act="editBill">编辑账单</button>' +
      '<button class="btn-danger" style="margin-top:10px" data-act="delBill">删除账单</button>';
  }
  function infoRow(k, v) { return '<div class="info-row"><span class="k">' + k + '</span><span>' + v + '</span></div>'; }

  function viewManage() {
    const s = S.getState();
    const key = ({ book: 'books', account: 'accounts', category: 'categories', tag: 'tags' })[ui.manageType];
    const label = ({ book: '账本', account: '账户', category: '分类', tag: '标签' })[ui.manageType];
    const items = s[key].map((it) => {
      let sub = '';
      if (ui.manageType === 'account') sub = '余额 ¥' + U.formatMoney(S.getAccountBalance(it.id, s));
      if (ui.manageType === 'category') sub = it.type === 'income' ? '收入分类' : '支出分类';
      return '<div class="menu-row" data-act="editManage" data-id="' + it.id + '">' +
        '<span class="menu-ico" style="background:' + esc(it.color || '#2B7BF6') + '22">' + esc(it.icon || '🏷️') + '</span>' +
        '<span class="menu-txt">' + esc(it.name) + (sub ? '<div class="muted" style="font-weight:400">' + sub + '</div>' : '') + '</span>' +
        '<button class="btn-mini" style="margin-right:8px;color:#FF6B57;background:#FFF1EF" data-act="delManage" data-id="' + it.id + '">删除</button><span class="menu-arrow">›</span></div>';
    }).join('');
    return '<div class="muted" style="margin:2px 4px 10px">点击条目可编辑</div><div class="card menu-group">' + items + '</div>' +
      '<button class="btn-primary" data-act="addManage">+ 新增' + label + '</button>';
  }

  function viewRecurring() {
    const s = S.getState();
    const rules = s.recurring.map((r) => {
      const cat = r.type === 'expense' ? S.getCategory(r.categoryId, s) : { icon: '💰', color: '#22B573' };
      const cycle = r.cycle === 'monthly' ? '每月 ' + r.day + ' 号' : r.cycle === 'weekly' ? '每' + WEEKS[Number(r.day || 1)] : '每天';
      return '<div class="menu-row"><span class="menu-ico" style="background:' + esc(cat.color || '#2B7BF6') + '22">' + esc(cat.icon) + '</span>' +
        '<span class="menu-txt">' + esc(r.name) + '<div class="muted" style="font-weight:400">' + cycle + ' · ' + esc(S.getAccount(r.accountId, s).name) + '</div></span>' +
        '<span class="num ' + (r.type === 'expense' ? 'expense-text' : 'income-text') + '" style="font-weight:600;margin-right:8px">' + (r.type === 'expense' ? '-' : '+') + U.formatMoney(r.amount) + '</span>' +
        '<button class="btn-mini" style="margin-right:6px" data-act="editRecurring" data-id="' + r.id + '">编辑</button>' +
        '<button class="btn-mini" style="color:#FF6B57;background:#FFF1EF" data-act="delRecurring" data-id="' + r.id + '">删除</button></div>';
    }).join('');
    return '<div class="muted" style="margin:2px 4px 10px">到期时打开页面自动生成账单，同一周期只生成一次</div>' +
      (rules ? '<div class="card menu-group">' + rules + '</div>' : '<div class="card empty-wrap"><div class="empty-icon">↻</div><div class="empty-title">还没有周期规则</div><div class="empty-desc">适合房租、工资、订阅等固定收支</div></div>') +
      '<button class="btn-primary" data-act="addRecurring">+ 新增周期规则</button>';
  }

  function viewBudget() {
    const s = S.getState();
    const b = s.budget || { total: 0, categories: {} };
    const month = U.nowMonth();
    let used = 0;
    const usedCat = {};
    s.bills.forEach((x) => {
      if (x.type === 'expense' && U.monthOf(x.date) === month) {
        used += Number(x.amount || 0);
        usedCat[x.categoryId] = (usedCat[x.categoryId] || 0) + Number(x.amount || 0);
      }
    });
    const cats = s.categories.filter((c) => c.type === 'expense').map((c) => {
      const bud = Number((b.categories || {})[c.id] || 0);
      const spent = usedCat[c.id] || 0;
      return '<div class="form-line"><label>' + esc(c.icon) + ' ' + esc(c.name) + '<div class="muted">已用 ¥' + U.formatMoney(spent) + '</div></label>' +
        '<input type="text" inputmode="decimal" style="width:110px;background:#F4F6FA;border-radius:8px;padding:7px 9px;text-align:right" placeholder="不限" data-bc="' + c.id + '" value="' + (bud ? U.fenToYuan(bud) : '') + '"></div>';
    }).join('');
    return '<div class="card block"><div class="section-title">月度总预算</div><div class="amount-card" style="margin:10px 0 4px"><span class="currency">¥</span>' +
      '<input id="budgetTotal" type="text" inputmode="decimal" placeholder="0.00" value="' + (b.total ? U.fenToYuan(b.total) : '') + '"></div>' +
      '<div class="muted">本月已支出 ¥' + U.formatMoney(used) + '，结余预算 ¥' + U.formatMoney(Number(b.total || 0) - used) + '</div></div>' +
      '<div class="card block"><div class="between" style="margin-bottom:8px"><span class="section-title">分类预算</span><span class="muted">可选，留空不限</span></div>' + cats + '</div>' +
      '<button class="btn-primary" data-act="saveBudget">保存预算</button>';
  }

  function expBills() {
    const s = S.getState();
    const e = ui.exp;
    let start = '', end = '';
    if (e.range === 'month') { start = U.nowMonth() + '-01'; end = U.formatDate(new Date()); }
    else if (e.range === '3month') { start = U.shiftMonth(U.nowMonth(), -2) + '-01'; end = U.formatDate(new Date()); }
    else if (e.range === 'custom') { start = e.startDate || '0000-00-00'; end = e.endDate || '9999-99-99'; }
    return S.sortBills(s.bills.filter((b) => {
      if (e.bookId !== 'all' && b.bookId !== e.bookId) return false;
      if (start && b.date < start) return false;
      if (end && b.date > end) return false;
      return true;
    }));
  }

  function viewExport() {
    const s = S.getState();
    const e = ui.exp;
    const bills = expBills();
    let exp = 0, inc = 0;
    bills.forEach((b) => { if (b.type === 'expense') exp += Number(b.amount || 0); if (b.type === 'income') inc += Number(b.amount || 0); });
    return '<div class="card block"><div class="section-title">导出范围</div><div class="seg" style="margin-top:12px">' +
      [['all', '全部'], ['month', '本月'], ['3month', '近3月'], ['custom', '自定义']].map(([k, v]) =>
        '<button class="seg-item ' + (e.range === k ? 'active' : '') + '" data-act="erange" data-range="' + k + '">' + v + '</button>').join('') + '</div>' +
      (e.range === 'custom' ? '<div class="between" style="margin-top:12px"><input type="date" data-ef="startDate" value="' + e.startDate + '" style="border:none;background:#F4F6FA;border-radius:8px;padding:7px">' +
        '<span class="muted">至</span><input type="date" data-ef="endDate" value="' + e.endDate + '" style="border:none;background:#F4F6FA;border-radius:8px;padding:7px"></div>' : '') +
      formLine('账本', '<select data-ef="bookId"><option value="all"' + (e.bookId === 'all' ? ' selected' : '') + '>全部账本</option>' +
        s.books.map((b) => '<option value="' + b.id + '"' + (e.bookId === b.id ? ' selected' : '') + '>' + esc(b.name) + '</option>').join('') + '</select>') + '</div>' +
      '<div class="card block"><div class="section-title">导出内容预览</div><div class="preview-grid">' +
      '<div class="col"><div class="n num">' + bills.length + '</div><div class="l">笔账单</div></div>' +
      '<div class="col"><div class="n num expense-text">¥' + U.formatMoney(exp) + '</div><div class="l">总支出</div></div>' +
      '<div class="col"><div class="n num income-text">¥' + U.formatMoney(inc) + '</div><div class="l">总收入</div></div></div>' +
      '<div class="muted" style="text-align:center">Excel 含 3 个工作表：账单明细、分类汇总、账户余额</div></div>' +
      '<button class="btn-primary" data-act="downloadXlsx">生成并下载 Excel (.xlsx)</button>';
  }

  function render() {
    renderTopbar();
    renderTabbar();
    const views = { home: viewHome, add: viewAdd, stats: viewStats, me: viewMe, search: viewSearch, detail: viewDetail, manage: viewManage, recurring: viewRecurring, budget: viewBudget, export: viewExport };
    $('#view').innerHTML = (views[ui.page] || viewHome)();
  }

  /* ---------- sheets ---------- */

  function pickBookSheet(target) {
    const s = S.getState();
    const list = [{ id: 'all', icon: '📒', name: '全部账本' }].concat(s.books);
    openSheet('<div class="sheet-head"><span class="section-title">选择账本</span><button class="sheet-close" data-act="closeSheet">×</button></div>' +
      list.map((b) => '<div class="menu-row" data-act="chooseBook" data-target="' + target + '" data-id="' + b.id + '"><span class="menu-ico" style="background:#EEF4FF">' + esc(b.icon) + '</span><span class="menu-txt">' + esc(b.name) + '</span><span class="menu-arrow">›</span></div>').join(''));
  }

  function manageFormSheet() {
    const s = S.getState();
    const f = ui.manageForm;
    const key = ({ book: 'books', account: 'accounts', category: 'categories', tag: 'tags' })[ui.manageType];
    const label = ({ book: '账本', account: '账户', category: '分类', tag: '标签' })[ui.manageType];
    openSheet('<div class="sheet-head"><span class="section-title">' + (f.id ? '编辑' : '新增') + label + '</span><button class="sheet-close" data-act="closeSheet">×</button></div>' +
      '<div class="field-block"><label>名称</label><input class="input-box" data-mf="name" value="' + esc(f.name) + '" placeholder="请输入名称" maxlength="12"></div>' +
      (ui.manageType === 'account' ? '<div class="field-block"><label>初始余额（元）</label><input class="input-box" type="text" inputmode="decimal" data-mf="balance" value="' + esc(f.balance) + '"></div>' : '') +
      (ui.manageType === 'category' ? '<div class="field-block"><label>类型</label><div class="seg">' +
        [['expense', '支出分类'], ['income', '收入分类']].map(([k, v]) => '<button class="seg-item ' + (f.categoryType === k ? 'active' : '') + '" data-act="mfType" data-ct="' + k + '">' + v + '</button>').join('') + '</div></div>' : '') +
      '<div class="field-block"><label>图标</label><div class="emoji-grid">' + EMOJIS.map((e) => '<button class="emoji-cell ' + (f.icon === e ? 'active' : '') + '" data-act="mfIcon" data-icon="' + e + '">' + e + '</button>').join('') + '</div></div>' +
      '<div class="field-block"><label>颜色</label><div class="color-row">' + COLORS.map((c) => '<button class="color-dot ' + (f.color === c ? 'active' : '') + '" style="background:' + c + '" data-act="mfColor" data-color="' + c + '"></button>').join('') + '</div></div>' +
      '<button class="btn-primary" data-act="saveManage">保存</button>');
  }

  function recurringFormSheet() {
    const s = S.getState();
    const f = ui.recurringForm;
    const cats = s.categories.filter((c) => c.type === (f.type === 'income' ? 'income' : 'expense'));
    openSheet('<div class="sheet-head"><span class="section-title">' + (f.id ? '编辑规则' : '新增规则') + '</span><button class="sheet-close" data-act="closeSheet">×</button></div>' +
      '<div class="field-block"><label>名称</label><input class="input-box" data-rf="name" value="' + esc(f.name) + '" placeholder="如：房租、工资"></div>' +
      '<div class="field-block"><label>类型</label><div class="seg">' + [['expense', '支出'], ['income', '收入']].map(([k, v]) =>
        '<button class="seg-item ' + (f.type === k ? 'active' : '') + '" data-act="rfType" data-ct="' + k + '">' + v + '</button>').join('') + '</div></div>' +
      '<div class="field-block"><label>金额（元）</label><input class="input-box" type="text" inputmode="decimal" data-rf="amount" value="' + esc(f.amount) + '" placeholder="0.00"></div>' +
      '<div class="field-block"><label>分类</label><select class="input-box" data-rf="categoryId">' + cats.map((c) => '<option value="' + c.id + '"' + (f.categoryId === c.id ? ' selected' : '') + '>' + esc(c.name) + '</option>').join('') + '</select></div>' +
      '<div class="field-block"><label>账户</label><select class="input-box" data-rf="accountId">' + s.accounts.map((a) => '<option value="' + a.id + '"' + (f.accountId === a.id ? ' selected' : '') + '>' + esc(a.name) + '</option>').join('') + '</select></div>' +
      '<div class="field-block"><label>重复周期</label><div class="seg">' + [['monthly', '每月'], ['weekly', '每周'], ['daily', '每天']].map(([k, v]) =>
        '<button class="seg-item ' + (f.cycle === k ? 'active' : '') + '" data-act="rfCycle" data-cy="' + k + '">' + v + '</button>').join('') + '</div></div>' +
      (f.cycle === 'monthly' ? '<div class="field-block"><label>每月几号（1-28）</label><select class="input-box" data-rf="day">' + Array.from({ length: 28 }, (_, i) => String(i + 1)).map((d) => '<option value="' + d + '"' + (Number(f.day) === Number(d) ? ' selected' : '') + '>' + d + ' 号</option>').join('') + '</select></div>' : '') +
      (f.cycle === 'weekly' ? '<div class="field-block"><label>星期几</label><select class="input-box" data-rf="day">' + WEEKS.map((w, i) => '<option value="' + i + '"' + (Number(f.day) === i ? ' selected' : '') + '>' + w + '</option>').join('') + '</select></div>' : '') +
      '<div class="field-block"><label>备注（可选）</label><input class="input-box" data-rf="note" value="' + esc(f.note) + '"></div>' +
      '<button class="btn-primary" data-act="saveRecurring">保存规则</button>');
  }

  /* ---------- actions ---------- */

  function compressImage(file) {
    return new Promise((resolve, reject) => {
      const reader = new FileReader();
      reader.onload = () => {
        const img = new Image();
        img.onload = () => {
          const scale = Math.min(1, 800 / Math.max(img.width, img.height));
          const c = document.createElement('canvas');
          c.width = Math.round(img.width * scale);
          c.height = Math.round(img.height * scale);
          c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
          resolve(c.toDataURL('image/jpeg', 0.7));
        };
        img.onerror = reject;
        img.src = reader.result;
      };
      reader.onerror = reject;
      reader.readAsDataURL(file);
    });
  }

  function saveBill() {
    const f = ui.form;
    const amount = U.parseYuan(f.amount);
    if (!isFinite(amount) || amount <= 0) return toast('请输入有效金额');
    if (f.type !== 'transfer' && !f.categoryId) return toast('请选择分类');
    if (!f.accountId) return toast('请选择账户');
    if (f.type === 'transfer' && f.accountId === f.toAccountId) return toast('转出与转入账户不能相同');
    const payload = {
      type: f.type, amount, categoryId: f.categoryId, accountId: f.accountId,
      toAccountId: f.type === 'transfer' ? f.toAccountId : null,
      bookId: f.bookId, tagIds: f.tagIds, note: String(f.note || '').trim(),
      date: f.date, time: f.time, images: f.images || [],
    };
    try {
      if (f.id) S.updateBill(f.id, payload); else S.addBill(payload);
    } catch (e) { return toast('本地存储空间不足，请减少凭证图片'); }
    toast(f.id ? '已保存' : '记账成功');
    if (f.id) { ui.form = blankForm(); back(); }
    else { ui.form = blankForm(); render(); }
  }

  function downloadXlsx() {
    const s = S.getState();
    const bills = expBills();
    if (!bills.length) return toast('当前范围没有账单');
    const amountOf = (fen) => Math.round(Number(fen || 0)) / 100;
    const detailRows = [['日期', '时间', '类型', '分类', '金额(元)', '账户', '转入账户', '账本', '标签', '备注']];
    const catTotals = {}, catCounts = {};
    let totalExpense = 0, totalIncome = 0;
    bills.forEach((b) => {
      const cat = b.type === 'transfer' ? { name: '账户转账' } : S.getCategory(b.categoryId, s);
      const tags = (b.tagIds || []).map((tid) => { const t = S.getTag(tid, s); return t ? t.name : ''; }).filter(Boolean).join('、');
      const yuan = amountOf(b.amount);
      detailRows.push([b.date, b.time || '', b.type === 'expense' ? '支出' : b.type === 'income' ? '收入' : '转账', cat.name,
        b.type === 'expense' ? -yuan : yuan, S.getAccount(b.accountId, s).name,
        b.toAccountId ? S.getAccount(b.toAccountId, s).name : '', S.getBook(b.bookId, s).name, tags, b.note || '']);
      if (b.type === 'expense') {
        totalExpense += Number(b.amount || 0);
        const cid = b.categoryId || 'c_other_e';
        catTotals[cid] = (catTotals[cid] || 0) + Number(b.amount || 0);
        catCounts[cid] = (catCounts[cid] || 0) + 1;
      }
      if (b.type === 'income') totalIncome += Number(b.amount || 0);
    });
    const catRows = [['分类', '笔数', '支出金额(元)', '占支出比例']];
    Object.keys(catTotals).sort((a, b) => catTotals[b] - catTotals[a]).forEach((cid) => {
      catRows.push([S.getCategory(cid, s).name, catCounts[cid] || 0, amountOf(catTotals[cid]),
        totalExpense ? (catTotals[cid] / totalExpense * 100).toFixed(1) + '%' : '0%']);
    });
    catRows.push(['合计', bills.filter((b) => b.type === 'expense').length, amountOf(totalExpense), '100%']);
    const accRows = [['账户', '初始余额(元)', '当前余额(元)', '净变动(元)']];
    let totalBalance = 0;
    s.accounts.forEach((a) => {
      const init = amountOf(a.initialBalance);
      const cur = amountOf(S.getAccountBalance(a.id, s));
      totalBalance += S.getAccountBalance(a.id, s);
      accRows.push([a.name, init, cur, Math.round((cur - init) * 100) / 100]);
    });
    accRows.push(['合计', '', amountOf(totalBalance), '']);
    const buf = X.buildXlsx([
      { name: '账单明细', rows: detailRows, widths: [14, 8, 8, 12, 14, 14, 14, 12, 16, 32] },
      { name: '分类汇总', rows: catRows, widths: [16, 10, 16, 14] },
      { name: '账户余额', rows: accRows, widths: [16, 16, 16, 16] },
    ]);
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = '有钱记账_' + U.formatDate(new Date()).replace(/-/g, '') + '_' + bills.length + '笔.xlsx';
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 1500);
    toast('Excel 已下载');
  }

  /* ---------- event delegation ---------- */

  document.addEventListener('click', (e) => {
    if (e.target.classList && e.target.classList.contains('sheet-mask')) { closeSheet(); return; }
    const el = e.target.closest('[data-act]');
    if (!el) return;
    const act = el.dataset.act;
    const s = S.getState();
    switch (act) {
      case 'back': back(); break;
      case 'tab': tab(el.dataset.page); break;
      case 'go': go(el.dataset.page); break;
      case 'closeSheet': closeSheet(); break;
      case 'pickBook': pickBookSheet('home'); break;
      case 'pickStatsBook': pickBookSheet('stats'); break;
      case 'chooseBook': {
        const id = el.dataset.id;
        const target = el.dataset.target;
        if (target === 'home') {
          if (id !== 'all') S.mutate((st) => { st.activeBookId = id; });
          ui.bookId = id;
        } else ui.sBookId = id;
        closeSheet(); render(); break;
      }
      case 'month': {
        const next = U.shiftMonth(ui.month, Number(el.dataset.delta));
        if (next > U.nowMonth()) return toast('不能查看未来月份');
        ui.month = next; render(); break;
      }
      case 'smonth': {
        const next = U.shiftMonth(ui.sMonth, Number(el.dataset.delta));
        if (next > U.nowMonth()) return toast('不能查看未来月份');
        ui.sMonth = next; render(); break;
      }
      case 'detail': go('detail', { detailId: el.dataset.id }); break;
      case 'loadDemo':
        if (confirm('将覆盖当前所有账单为 11 笔本月示例数据，确定继续？')) { S.loadDemo(); render(); toast('已载入'); }
        break;
      case 'clearBills':
        if (confirm('将删除全部 ' + s.bills.length + ' 笔账单，设置保留。建议先下载备份，确定继续？')) { S.clearBills(); render(); toast('已清空'); }
        break;
      case 'resetAll':
        if (confirm('将清空全部数据并恢复默认设置，不可撤销。确定继续？')) { S.resetAll(); ui.bookId = S.getState().activeBookId; render(); toast('已恢复'); }
        break;
      case 'type': {
        const t = el.dataset.type;
        ui.form.type = t;
        if (t === 'transfer') ui.form.categoryId = null;
        else {
          const cats = s.categories.filter((c) => c.type === (t === 'income' ? 'income' : 'expense'));
          if (!cats.some((c) => c.id === ui.form.categoryId)) ui.form.categoryId = cats[0] ? cats[0].id : null;
        }
        render(); break;
      }
      case 'cat': ui.form.categoryId = el.dataset.id; render(); break;
      case 'acc': ui.form[el.dataset.field] = el.dataset.id; render(); break;
      case 'tag': {
        const idx = ui.form.tagIds.indexOf(el.dataset.id);
        if (idx >= 0) ui.form.tagIds.splice(idx, 1); else ui.form.tagIds.push(el.dataset.id);
        render(); break;
      }
      case 'pickImg': $('#imgInput').click(); break;
      case 'delImg': ui.form.images.splice(Number(el.dataset.idx), 1); render(); break;
      case 'previewImg': {
        const arr = ui.page === 'add' ? ui.form.images : (S.byId(s.bills, ui.detailId) || {}).images || [];
        window.open(arr[Number(el.dataset.idx)], '_blank'); break;
      }
      case 'saveBill': saveBill(); break;
      case 'delBill': {
        const id = ui.page === 'detail' ? ui.detailId : (ui.form && ui.form.id);
        if (!id) return;
        if (confirm('删除后不可恢复，确定继续？')) {
          S.deleteBill(id);
          ui.form = blankForm();
          toast('已删除');
          if (ui.page === 'detail') back(); else render();
        }
        break;
      }
      case 'editBill': {
        const b = S.byId(s.bills, ui.detailId);
        if (!b) return;
        ui.form = Object.assign({}, blankForm(), {
          id: b.id, type: b.type, amount: U.fenToYuan(b.amount), categoryId: b.categoryId,
          accountId: b.accountId, toAccountId: b.toAccountId, bookId: b.bookId,
          tagIds: (b.tagIds || []).slice(), note: b.note || '', date: b.date,
          time: b.time || U.nowTime(), images: (b.images || []).slice(),
        });
        tab('add'); break;
      }
      case 'stype': ui.search.type = el.dataset.type; render(); break;
      case 'toggleFilter': ui.search.showFilter = !ui.search.showFilter; render(); break;
      case 'clearKeyword': ui.search.keyword = ''; render(); break;
      case 'resetSearch':
        ui.search = Object.assign({}, ui.search, { keyword: '', type: 'all', bookId: 'all', accountId: 'all', categoryId: 'all', tagId: 'all', startDate: '', endDate: '', minAmount: '', maxAmount: '' });
        render(); break;
      case 'manage': ui.manageType = el.dataset.type; go('manage'); break;
      case 'addManage': {
        const icon = ui.manageType === 'category' ? '🍜' : ui.manageType === 'account' ? '💳' : ui.manageType === 'tag' ? '🏷️' : '📒';
        ui.manageForm = { id: null, name: '', icon, color: '#2B7BF6', balance: '0.00', categoryType: 'expense' };
        manageFormSheet(); break;
      }
      case 'editManage': {
        const key = ({ book: 'books', account: 'accounts', category: 'categories', tag: 'tags' })[ui.manageType];
        const it = S.byId(s[key], el.dataset.id);
        if (!it) return;
        ui.manageForm = { id: it.id, name: it.name, icon: it.icon || '📒', color: it.color || '#2B7BF6',
          balance: it.initialBalance != null ? U.fenToYuan(it.initialBalance) : '0.00', categoryType: it.type || 'expense' };
        manageFormSheet(); break;
      }
      case 'delManage': {
        const key = ({ book: 'books', account: 'accounts', category: 'categories', tag: 'tags' })[ui.manageType];
        if (s[key].length <= 1) return toast('至少保留 1 个');
        const it = S.byId(s[key], el.dataset.id);
        if (!confirm('确定删除「' + (it ? it.name : '') + '」？')) return;
        S.mutate((st) => {
          st[key] = st[key].filter((x) => x.id !== el.dataset.id);
          if (ui.manageType === 'book' && st.activeBookId === el.dataset.id) st.activeBookId = st.books[0].id;
        });
        render(); break;
      }
      case 'mfType': ui.manageForm.categoryType = el.dataset.ct; manageFormSheet(); break;
      case 'mfIcon': ui.manageForm.icon = el.dataset.icon; manageFormSheet(); break;
      case 'mfColor': ui.manageForm.color = el.dataset.color; manageFormSheet(); break;
      case 'saveManage': {
        const f = ui.manageForm;
        const name = String(f.name || '').trim();
        if (!name) return toast('请输入名称');
        const key = ({ book: 'books', account: 'accounts', category: 'categories', tag: 'tags' })[ui.manageType];
        const payload = { name, icon: f.icon, color: f.color };
        if (ui.manageType === 'account') {
          const bal = U.parseYuan(f.balance || '0');
          if (!isFinite(bal)) return toast('初始余额格式不对');
          payload.initialBalance = bal;
        }
        if (ui.manageType === 'category') payload.type = f.categoryType;
        S.mutate((st) => {
          if (f.id) { const idx = st[key].findIndex((x) => x.id === f.id); if (idx >= 0) st[key][idx] = Object.assign({}, st[key][idx], payload); }
          else st[key].push(Object.assign({ id: U.uid(ui.manageType[0]) }, payload));
        });
        closeSheet(); render(); toast('已保存'); break;
      }
      case 'addRecurring':
        ui.recurringForm = { id: null, name: '', type: 'expense', amount: '', categoryId: s.categories.filter((c) => c.type === 'expense')[0].id,
          accountId: s.accounts[0].id, cycle: 'monthly', day: 1, note: '' };
        recurringFormSheet(); break;
      case 'editRecurring': {
        const r = S.byId(s.recurring, el.dataset.id);
        if (!r) return;
        ui.recurringForm = Object.assign({}, r, { amount: U.fenToYuan(r.amount) });
        recurringFormSheet(); break;
      }
      case 'delRecurring':
        if (!confirm('仅删除规则，已生成的账单不会删除。确定继续？')) return;
        S.mutate((st) => { st.recurring = st.recurring.filter((r) => r.id !== el.dataset.id); });
        render(); break;
      case 'rfType': {
        ui.recurringForm.type = el.dataset.ct;
        const cats = s.categories.filter((c) => c.type === (el.dataset.ct === 'income' ? 'income' : 'expense'));
        ui.recurringForm.categoryId = cats[0] ? cats[0].id : null;
        recurringFormSheet(); break;
      }
      case 'rfCycle': ui.recurringForm.cycle = el.dataset.cy; ui.recurringForm.day = el.dataset.cy === 'weekly' ? 1 : 1; recurringFormSheet(); break;
      case 'saveRecurring': {
        const f = ui.recurringForm;
        const amount = U.parseYuan(f.amount);
        if (!isFinite(amount) || amount <= 0) return toast('请输入有效金额');
        const payload = {
          name: String(f.name || '').trim() || f.note || '周期记账', type: f.type, amount,
          categoryId: f.type === 'expense' ? f.categoryId : null, accountId: f.accountId,
          bookId: s.activeBookId, cycle: f.cycle, day: Number(f.day || 1),
          note: String(f.note || '').trim(), generated: [],
        };
        S.mutate((st) => {
          if (f.id) {
            const idx = st.recurring.findIndex((r) => r.id === f.id);
            if (idx >= 0) { payload.generated = st.recurring[idx].generated || []; st.recurring[idx] = Object.assign({}, st.recurring[idx], payload); }
          } else st.recurring.push(Object.assign({ id: U.uid('r') }, payload));
        });
        const created = S.generateDueRecurring();
        closeSheet(); render(); toast(created ? '已保存并生成账单' : '已保存'); break;
      }
      case 'saveBudget': {
        const totalFen = U.parseYuan($('#budgetTotal').value || '0');
        if (!isFinite(totalFen) || totalFen < 0) return toast('总预算金额无效');
        const categories = {};
        document.querySelectorAll('[data-bc]').forEach((inp) => {
          const raw = inp.value.trim();
          if (!raw) return;
          const fen = U.parseYuan(raw);
          if (!isFinite(fen) || fen < 0) { categories.__invalid = true; return; }
          categories[inp.dataset.bc] = fen;
        });
        if (categories.__invalid) { delete categories.__invalid; return toast('分类预算金额无效'); }
        S.mutate((st) => { st.budget = { total: totalFen, categories }; });
        toast('已保存'); back(); break;
      }
      case 'erange': ui.exp.range = el.dataset.range; render(); break;
      case 'downloadXlsx': downloadXlsx(); break;
    }
  });

  document.addEventListener('input', (e) => {
    const t = e.target;
    if (t.dataset.field === 'amount') { ui.form.amount = t.value; return; }
    if (t.dataset.field === 'note') { ui.form.note = t.value; return; }
    if (t.dataset.field === 'searchKeyword') {
      ui.search.keyword = t.value;
      const box = $('#searchResults');
      if (box) box.innerHTML = searchResultsHtml();
      return;
    }
    if (t.dataset.mf) { ui.manageForm[t.dataset.mf] = t.value; return; }
    if (t.dataset.rf) { ui.recurringForm[t.dataset.rf] = t.value; return; }
    if (t.dataset.sf) {
      ui.search[t.dataset.sf] = t.value;
      const box = $('#searchResults');
      if (box) box.innerHTML = searchResultsHtml();
    }
  });

  document.addEventListener('change', (e) => {
    const t = e.target;
    if (t.id === 'imgInput' && t.files && t.files.length) {
      const remain = 3 - ui.form.images.length;
      const files = Array.from(t.files).slice(0, remain);
      Promise.all(files.map(compressImage)).then((list) => {
        ui.form.images = ui.form.images.concat(list);
        render();
      }).catch(() => toast('图片读取失败'));
      t.value = '';
      return;
    }
    if (t.dataset.field && t.dataset.field !== 'amount' && t.dataset.field !== 'note') {
      ui.form[t.dataset.field] = t.value;
      return;
    }
    if (t.dataset.sf) {
      ui.search[t.dataset.sf] = t.value;
      const box = $('#searchResults');
      if (box) box.innerHTML = searchResultsHtml();
      return;
    }
    if (t.dataset.ef) {
      ui.exp[t.dataset.ef] = t.value;
      render();
      return;
    }
    if (t.dataset.rf) ui.recurringForm[t.dataset.rf] = t.value;
  });

  S.generateDueRecurring();
  render();
})();
