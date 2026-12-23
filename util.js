function pad(n) {
  return n < 10 ? '0' + n : '' + n;
}

function uid(prefix) {
  return (prefix || 'id') + '_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 8);
}

function fenToYuan(fen) {
  const n = Number(fen || 0);
  return (Math.round(Math.abs(n)) / 100).toFixed(2);
}

function signedYuan(fen) {
  const n = Number(fen || 0);
  return (n < 0 ? '-' : '') + fenToYuan(n);
}

function formatMoney(fen) {
  const s = fenToYuan(fen);
  const parts = s.split('.');
  return parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',') + '.' + parts[1];
}

function parseYuan(str) {
  const s = String(str || '').trim();
  if (!/^\d+(\.\d{0,2})?$/.test(s)) return NaN;
  const parts = s.split('.');
  const yuan = parseInt(parts[0], 10);
  const cent = parts[1] ? parseInt((parts[1] + '00').slice(0, 2), 10) : 0;
  return yuan * 100 + cent;
}

function formatDate(d) {
  const date = d instanceof Date ? d : new Date(d);
  return date.getFullYear() + '-' + pad(date.getMonth() + 1) + '-' + pad(date.getDate());
}

function nowTime() {
  const d = new Date();
  return pad(d.getHours()) + ':' + pad(d.getMinutes());
}

function nowMonth() {
  return formatDate(new Date()).slice(0, 7);
}

function monthOf(dateStr) {
  return String(dateStr || '').slice(0, 7);
}

function shiftMonth(month, delta) {
  const parts = String(month).split('-');
  const d = new Date(Number(parts[0]), Number(parts[1]) - 1 + delta, 1);
  return formatDate(d).slice(0, 7);
}

function monthLabel(month) {
  const parts = String(month).split('-');
  return Number(parts[0]) + '年' + Number(parts[1]) + '月';
}

function dateLabel(dateStr) {
  const today = formatDate(new Date());
  const yesterday = formatDate(new Date(Date.now() - 86400000));
  if (dateStr === today) return '今天';
  if (dateStr === yesterday) return '昨天';
  const parts = String(dateStr).split('-');
  return Number(parts[1]) + '月' + Number(parts[2]) + '日';
}

function weekdayLabel(dateStr) {
  const parts = String(dateStr).split('-');
  const d = new Date(Number(parts[0]), Number(parts[1]) - 1, Number(parts[2]));
  return ['周日', '周一', '周二', '周三', '周四', '周五', '周六'][d.getDay()];
}

function escapeXml(s) {
  return String(s == null ? '' : s)
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&apos;');
}

window.Util = {
  pad,
  uid,
  fenToYuan,
  signedYuan,
  formatMoney,
  parseYuan,
  formatDate,
  nowTime,
  nowMonth,
  monthOf,
  shiftMonth,
  monthLabel,
  dateLabel,
  weekdayLabel,
  escapeXml,
};
