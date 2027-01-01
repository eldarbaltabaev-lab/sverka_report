/* Весь сайт одним файлом, чтобы открывать с компьютера без интернета: node build.js «куда.html» */
const fs = require('fs'),
  path = require('path'),
  rd = (f) => fs.readFileSync(path.join(__dirname, f), 'utf8');
let h = rd('index.html');
/* одному файлу общая шапка сайтов не нужна: её рядом нет */
h = h.replace(/<!-- общая шапка[\s\S]*?suite\.js"><\/script>\n/, '').replace(/<link rel="stylesheet" href="suite\.css[^>]*>\n/, '').replace('<suite-bar></suite-bar>\n', '');
h = h.replace(/<link rel="stylesheet" href="([^"?]+)[^>]*>/g, (_, f) => `<style>\n${rd(f).replace(/url\((fonts\/[^)]+)\)/g, (_, u) => `url(data:font/woff2;base64,${fs.readFileSync(path.join(__dirname, u)).toString('base64')})`)}</style>`);
h = h.replace(/<link rel="icon"[^>]*>/, () => `<link rel="icon" href="data:image/svg+xml;base64,${Buffer.from(rd('favicon.svg')).toString('base64')}">`);
h = h.replace(/<script src="([^"?]+)[^>]*><\/script>/g, (_, f) => `<script>\n${rd(f).replace(/<\/script/gi, '<\\/script')}\n</script>`);
fs.writeFileSync(process.argv[2] || 'one.html', h);
