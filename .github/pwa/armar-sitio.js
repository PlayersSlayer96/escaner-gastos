// Arma la app del celular (GitHub Pages) a partir de la pantalla de Apps Script.
// La única fuente es apps-script/Index.html: aquí solo se le agregan las líneas de la PWA
// (manifest, ícono, color) justo después de <meta charset> y se copian los archivos de la PWA.
// Uso: node .github/pwa/armar-sitio.js <carpeta de salida>
const fs = require('fs');
const path = require('path');

const raiz = path.join(__dirname, '..', '..');
const salida = path.resolve(process.argv[2] || '_site');
const pantalla = fs.readFileSync(path.join(raiz, 'apps-script', 'Index.html'), 'utf8').replace(/\r\n/g, '\n');
const cabecera = fs.readFileSync(path.join(__dirname, 'cabecera.html'), 'utf8').replace(/\r\n/g, '\n');

const ancla = '<meta charset="utf-8">\n';
if (pantalla.split(ancla).length !== 2) throw new Error('apps-script/Index.html debe tener una sola línea ' + ancla.trim());

fs.mkdirSync(salida, { recursive: true });
fs.writeFileSync(path.join(salida, 'index.html'), pantalla.replace(ancla, ancla + cabecera));
['manifest.webmanifest', 'sw.js', 'icono-192.png', 'icono-512.png', 'icono-maskable-512.png'].forEach(function (archivo) {
  fs.copyFileSync(path.join(raiz, archivo), path.join(salida, archivo));
});
console.log('Sitio armado en ' + salida);
