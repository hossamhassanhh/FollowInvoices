const XLSX = require('D:/Applications/FollowInvoices/FollowInvoices/wwwroot/js/xlsx.full.min.js');
eval(require('fs').readFileSync('C:/Users/4779/AppData/Local/Temp/opencode/datelib.js', 'utf8'));

const rows = [
  ['name', 'date'],
  ['a', toExcelDate('01/05/2024')],
  ['b', toExcelDate('2024-01-05')],
  ['c', 'not a date'],
  ['d', toExcelDate('٠٥/٠١/٢٠٢٤')],
  ['e', 1234.56],
];
const wb = XLSX.utils.book_new();
const ws = XLSX.utils.aoa_to_sheet(rows, { cellDates: true });
for (const k in ws) { if (ws[k] && ws[k].t === 'd') ws[k].z = 'yyyy-mm-dd'; }
XLSX.utils.book_append_sheet(wb, ws, 'Sheet1');
const buf = XLSX.write(wb, { type: 'buffer', bookType: 'xlsx' });
require('fs').writeFileSync('C:/Users/4779/AppData/Local/Temp/opencode/test-dates.xlsx', buf);

const wb2 = XLSX.read(buf, { type: 'buffer', cellDates: true });
const ws2 = wb2.Sheets['Sheet1'];
for (let r = 1; r <= 5; r++) { const cell = ws2['B' + r]; console.log('B' + r, JSON.stringify(cell)); }
