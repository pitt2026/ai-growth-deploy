const util = window.Util;

const STORAGE_KEY = 'yiqian_ledger_v1';
let _state = null;

function defaultCategories() {
  return [
    { id: 'c_food', name: '餐饮', type: 'expense', icon: '🍜', color: '#FF8A5B' },
    { id: 'c_transport', name: '交通', type: 'expense', icon: '🚕', color: '#4B9CFF' },
    { id: 'c_shopping', name: '购物', type: 'expense', icon: '🛍️', color: '#FF6B9D' },
    { id: 'c_home', name: '居住', type: 'expense', icon: '🏠', color: '#7B7BF5' },
    { id: 'c_fun', name: '娱乐', type: 'expense', icon: '🎮', color: '#F5B33D' },
    { id: 'c_medical', name: '医疗', type: 'expense', icon: '💊', color: '#38C6A4' },
    { id: 'c_study', name: '学习', type: 'expense', icon: '📚', color: '#5EA8E8' },
    { id: 'c_social', name: '人情', type: 'expense', icon: '🎁', color: '#E873A8' },
    { id: 'c_travel', name: '旅行', type: 'expense', icon: '✈️', color: '#43B7E8' },
    { id: 'c_other_e', name: '其他', type: 'expense', icon: '🧾', color: '#98A2B3' },
    { id: 'c_salary', name: '工资', type: 'income', icon: '💰', color: '#22B573' },
    { id: 'c_bonus', name: '奖金', type: 'income', icon: '🏆', color: '#F5A623' },
    { id: 'c_invest', name: '理财', type: 'income', icon: '📈', color: '#3B9AE1' },
    { id: 'c_parttime', name: '兼职', type: 'income', icon: '💼', color: '#8B7BF5' },
    { id: 'c_other_i', name: '其他收入', type: 'income', icon: '✨', color: '#67C4A7' },
  ];
}

function defaultAccounts() {
  return [
    { id: 'a_cash', name: '现金', icon: '💵', color: '#38C6A4', initialBalance: 50000 },
    { id: 'a_bank', name: '银行卡', icon: '🏦', color: '#3B82F6', initialBalance: 2800000 },
    { id: 'a_alipay', name: '支付宝', icon: '🅰️', color: '#1677FF', initialBalance: 120000 },
    { id: 'a_wechat', name: '微信钱包', icon: '💬', color: '#22B573', initialBalance: 86000 },
    { id: 'a_credit', name: '信用卡', icon: '💳', color: '#F5895B', initialBalance: 0 },
  ];
}

function defaultBooks() {
  return [
    { id: 'book_daily', name: '日常账本', icon: '📒', color: '#2B7BF6' },
    { id: 'book_travel', name: '旅行账本', icon: '🧳', color: '#22B573' },
  ];
}

function defaultTags() {
  return [
    { id: 't_need', name: '必需', color: '#2B7BF6' },
    { id: 't_impulse', name: '冲动消费', color: '#FF6B57' },
    { id: 't_reimburse', name: '待报销', color: '#F5A623' },
    { id: 't_party', name: '聚餐', color: '#9B7BF5' },
  ];
}

function createDefaultState() {
  return {
    version: 1,
    activeBookId: 'book_daily',
    books: defaultBooks(),
    accounts: defaultAccounts(),
    categories: defaultCategories(),
    tags: defaultTags(),
    bills: [],
    budget: { total: 300000, categories: {} },
    recurring: [],
    settings: { demoLoaded: false },
  };
}

function demoBills() {
  const now = new Date();
  const month = util.formatDate(now).slice(0, 7);
  const maxDay = now.getDate();
  const d = (day) => month + '-' + util.pad(Math.min(day, maxDay));
  const rows = [
    ['income', 1800000, 'c_salary', 'a_bank', null, 1, '09:30', '本月工资', ['t_need'], ''],
    ['expense', 320000, 'c_home', 'a_bank', null, 2, '10:00', '房租', ['t_need'], ''],
    ['expense', 1850, 'c_food', 'a_wechat', null, 3, '08:15', '早餐 · 豆浆油条', [], ''],
    ['expense', 3200, 'c_food', 'a_alipay', null, 4, '12:20', '午餐 · 公司食堂', [], ''],
    ['expense', 600, 'c_transport', 'a_alipay', null, 5, '08:40', '地铁通勤', ['t_need'], ''],
    ['expense', 15680, 'c_shopping', 'a_credit', null, 6, '20:10', '超市日用品采购', ['t_need'], ''],
    ['expense', 2800, 'c_food', 'a_wechat', null, 8, '15:30', '下午茶咖啡', ['t_impulse'], ''],
    ['income', 12635, 'c_invest', 'a_alipay', null, 9, '11:00', '基金收益', [], ''],
    ['expense', 8800, 'c_fun', 'a_wechat', null, 10, '19:45', '周末电影票', [], ''],
    ['expense', 23800, 'c_food', 'a_credit', null, 12, '20:30', '朋友聚餐', ['t_party'], ''],
    ['transfer', 50000, null, 'a_bank', 'a_wechat', 13, '14:00', '银行卡转入微信', [], ''],
  ];
  return rows.map((r, idx) => ({
    id: 'demo_' + idx + '_' + Date.now().toString(36),
    type: r[0],
    amount: r[1],
    categoryId: r[2],
    accountId: r[3],
    toAccountId: r[4],
    bookId: 'book_daily',
    tagIds: r[8],
    note: r[7],
    images: [],
    date: d(r[5]),
    time: r[6],
    createdAt: Date.now() - (rows.length - idx) * 60000,
  }));
}

function normalize(raw) {
  const base = createDefaultState();
  if (!raw || typeof raw !== 'object') return base;
  const s = Object.assign({}, base, raw);
  s.books = Array.isArray(raw.books) && raw.books.length ? raw.books : base.books;
  s.accounts = Array.isArray(raw.accounts) && raw.accounts.length ? raw.accounts : base.accounts;
  s.categories = Array.isArray(raw.categories) && raw.categories.length ? raw.categories : base.categories;
  s.tags = Array.isArray(raw.tags) ? raw.tags : base.tags;
  s.bills = Array.isArray(raw.bills) ? raw.bills : [];
  s.recurring = Array.isArray(raw.recurring) ? raw.recurring : [];
  s.budget = Object.assign({}, base.budget, raw.budget || {});
  s.settings = Object.assign({}, base.settings, raw.settings || {});
  if (!s.books.some((b) => b.id === s.activeBookId)) s.activeBookId = s.books[0].id;
  return s;
}

function load() {
  if (_state) return _state;
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) {
      _state = normalize(typeof raw === 'string' ? JSON.parse(raw) : raw);
      return _state;
    }
  } catch (e) {
    console.error('load store failed', e);
  }
  _state = createDefaultState();
  _state.bills = demoBills();
  _state.settings.demoLoaded = true;
  save();
  return _state;
}

function save() {
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(_state));
    return true;
  } catch (e) {
    console.error('save store failed', e);
    console.warn("localStorage full");
    return false;
  }
}

function getState() {
  return load();
}

function mutate(fn) {
  const s = load();
  const res = fn(s);
  save();
  return res;
}

function byId(list, id) {
  return (list || []).find((x) => x.id === id) || null;
}

function getCategory(id, state) {
  const s = state || load();
  return byId(s.categories, id) || { id: '', name: '未分类', icon: '🧾', color: '#98A2B3' };
}

function getAccount(id, state) {
  const s = state || load();
  return byId(s.accounts, id) || { id: '', name: '未指定账户', icon: '💳', color: '#98A2B3' };
}

function getBook(id, state) {
  const s = state || load();
  return byId(s.books, id) || { id: '', name: '全部账本', icon: '📒', color: '#2B7BF6' };
}

function getTag(id, state) {
  const s = state || load();
  return byId(s.tags, id) || null;
}

function getAccountBalance(accountId, state) {
  const s = state || load();
  const acc = byId(s.accounts, accountId);
  let balance = acc ? Number(acc.initialBalance || 0) : 0;
  s.bills.forEach((b) => {
    if (b.type === 'expense' && b.accountId === accountId) balance -= Number(b.amount || 0);
    if (b.type === 'income' && b.accountId === accountId) balance += Number(b.amount || 0);
    if (b.type === 'transfer' && b.accountId === accountId) balance -= Number(b.amount || 0);
    if (b.type === 'transfer' && b.toAccountId === accountId) balance += Number(b.amount || 0);
  });
  return balance;
}

function getMonthStats(month, bookId) {
  const s = load();
  let expense = 0;
  let income = 0;
  const byCategory = {};
  s.bills.forEach((b) => {
    if (util.monthOf(b.date) !== month) return;
    if (bookId && bookId !== 'all' && b.bookId !== bookId) return;
    const amt = Number(b.amount || 0);
    if (b.type === 'expense') {
      expense += amt;
      const cid = b.categoryId || 'c_other_e';
      byCategory[cid] = (byCategory[cid] || 0) + amt;
    } else if (b.type === 'income') {
      income += amt;
    }
  });
  const categories = Object.keys(byCategory).map((cid) => ({
    category: getCategory(cid, s),
    amount: byCategory[cid],
    ratio: expense ? byCategory[cid] / expense : 0,
  })).sort((a, b) => b.amount - a.amount);
  return { expense, income, balance: income - expense, categories };
}

function sortBills(bills) {
  return bills.slice().sort((a, b) => {
    const ka = (a.date || '') + ' ' + (a.time || '');
    const kb = (b.date || '') + ' ' + (b.time || '');
    if (ka === kb) return (b.createdAt || 0) - (a.createdAt || 0);
    return kb.localeCompare(ka);
  });
}

function addBill(bill) {
  return mutate((s) => {
    const item = Object.assign({
      id: util.uid('b'),
      type: 'expense',
      amount: 0,
      categoryId: null,
      accountId: s.accounts[0] && s.accounts[0].id,
      toAccountId: null,
      bookId: s.activeBookId,
      tagIds: [],
      note: '',
      images: [],
      date: util.formatDate(new Date()),
      time: util.nowTime(),
      createdAt: Date.now(),
    }, bill);
    s.bills.push(item);
    return item;
  });
}

function updateBill(id, patch) {
  return mutate((s) => {
    const idx = s.bills.findIndex((b) => b.id === id);
    if (idx < 0) return null;
    s.bills[idx] = Object.assign({}, s.bills[idx], patch, { updatedAt: Date.now() });
    return s.bills[idx];
  });
}

function deleteBill(id) {
  return mutate((s) => {
    const idx = s.bills.findIndex((b) => b.id === id);
    if (idx < 0) return false;
    s.bills.splice(idx, 1);
    return true;
  });
}

function periodKeyOf(rule, date) {
  const d = date instanceof Date ? date : new Date(date);
  const day = util.formatDate(d);
  if (rule.cycle === 'daily') return day;
  if (rule.cycle === 'weekly') {
    const wd = d.getDay();
    const monday = new Date(d.getFullYear(), d.getMonth(), d.getDate() - ((wd + 6) % 7));
    return util.formatDate(monday);
  }
  return day.slice(0, 7);
}

function targetDateOf(rule, now) {
  const y = now.getFullYear();
  const m = now.getMonth();
  if (rule.cycle === 'daily') return util.formatDate(now);
  if (rule.cycle === 'weekly') {
    const diff = (now.getDay() - Number(rule.day || 1) + 7) % 7;
    const target = new Date(y, m, now.getDate() - diff);
    return util.formatDate(target);
  }
  const daysInMonth = new Date(y, m + 1, 0).getDate();
  const day = Math.min(Math.max(1, Number(rule.day || 1)), daysInMonth);
  if (day > now.getDate()) return '';
  return util.formatDate(new Date(y, m, day));
}

function generateDueRecurring() {
  const s = load();
  if (!s.recurring.length) return 0;
  const now = new Date();
  let count = 0;
  s.recurring.forEach((rule) => {
    const key = periodKeyOf(rule, now);
    rule.generated = Array.isArray(rule.generated) ? rule.generated : [];
    if (rule.generated.indexOf(key) >= 0) return;
    const date = targetDateOf(rule, now);
    if (!date) return;
    rule.generated.push(key);
    s.bills.push({
      id: util.uid('b'),
      type: rule.type,
      amount: Number(rule.amount || 0),
      categoryId: rule.categoryId,
      accountId: rule.accountId,
      toAccountId: rule.toAccountId,
      bookId: rule.bookId || s.activeBookId,
      tagIds: rule.tagIds || [],
      note: rule.note || rule.name || '周期记账',
      images: [],
      date,
      time: util.nowTime(),
      createdAt: Date.now(),
      recurringId: rule.id,
    });
    count++;
  });
  if (count) save();
  return count;
}

function clearBills() {
  return mutate((s) => {
    s.bills = [];
    s.settings.demoLoaded = false;
  });
}

function loadDemo() {
  return mutate((s) => {
    s.bills = demoBills();
    s.settings.demoLoaded = true;
  });
}

function resetAll() {
  _state = createDefaultState();
  save();
  return _state;
}

window.Store = {
  STORAGE_KEY,
  load,
  save,
  getState,
  mutate,
  byId,
  getCategory,
  getAccount,
  getBook,
  getTag,
  getAccountBalance,
  getMonthStats,
  sortBills,
  addBill,
  updateBill,
  deleteBill,
  generateDueRecurring,
  clearBills,
  loadDemo,
  resetAll,
};
