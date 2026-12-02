// ساخت app/index.html از src/ (JSZip و لوگو داخل یک فایل قرار می‌گیرند)
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..');
const rd = f => fs.readFileSync(path.join(root, f), 'utf8');
const logo = 'data:image/png;base64,' + fs.readFileSync(path.join(root, 'assets/logo-wide.png')).toString('base64');
const html = rd('src/index.tpl.html')
  .split('/*JSZIP*/').join(rd('vendor/jszip.min.js'))
  .split('/*APP*/').join(rd('src/app.js'))
  .split('/*LOGO*/').join(logo);
fs.mkdirSync(path.join(root, 'app'), { recursive: true });
fs.writeFileSync(path.join(root, 'app/index.html'), html);
fs.copyFileSync(path.join(root, 'app/index.html'), path.join(root, 'ConvertQA.html'));
console.log('app/index.html و ConvertQA.html ساخته شد (' + Math.round(html.length / 1024) + ' KB)');
