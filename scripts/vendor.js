// Copies browser libraries from node_modules into www/vendor so the app works without a CDN.
const fs = require('fs');
const path = require('path');

const root = path.join(__dirname, '..');
const out = path.join(root, 'www', 'vendor');
fs.mkdirSync(out, { recursive: true });

const files = [
  ['jszip/dist/jszip.min.js', 'jszip.min.js', true],
  ['pdfjs-dist/build/pdf.min.js', 'pdf.min.js', true],
  ['pdfjs-dist/build/pdf.worker.min.js', 'pdf.worker.min.js', true],
  ['html2canvas/dist/html2canvas.min.js', 'html2canvas.min.js', true],
  ['@capacitor/core/dist/capacitor.js', 'capacitor.js', true]
];

let failed = false;
for (const [src, dest, required] of files) {
  const from = path.join(root, 'node_modules', src);
  if (fs.existsSync(from)) {
    fs.copyFileSync(from, path.join(out, dest));
    console.log('vendor: ' + src + ' -> www/vendor/' + dest);
  } else if (required) {
    console.error('vendor: MISSING ' + src + ' (jalankan npm install dulu)');
    failed = true;
  } else {
    console.log('vendor: skip optional ' + src);
  }
}
if (failed) process.exit(1);
