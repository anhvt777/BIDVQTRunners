// Tạo icons.js (chỉ gồm các biểu tượng index.html dùng) và chép chart.umd.js.
const fs = require('fs');
const path = require('path');
const root = path.join(__dirname, '..');
const lucide = require('lucide');
const html = fs.readFileSync(path.join(root, 'index.html'), 'utf8');
const names = new Set();
for (const m of html.matchAll(/data-lucide="([a-z0-9-]+)"|\bicon: '([a-z0-9-]+)'/g)) names.add(m[1] || m[2]);
const nodes = {};
for (const n of [...names].sort()) {
  const node = lucide.icons[n.replace(/(^|-)([a-z0-9])/g, (_, _d, c) => c.toUpperCase())];
  if (!node) throw new Error('Không có biểu tượng: ' + n);
  nodes[n] = node[2]; // [svg, thuộc tính, các nét vẽ]
}
const inner = kids => kids.map(([tag, a]) => `<${tag} ${Object.entries(a).filter(([k]) => k !== 'key').map(([k, v]) => `${k}="${v}"`).join(' ')}/>`).join('');
const out = Object.fromEntries(Object.entries(nodes).map(([k, v]) => [k, inner(v)]));
fs.writeFileSync(path.join(root, 'icons.js'), `/* Tạo tự động bởi tools/build.js từ lucide (giấy phép ISC). Không sửa tay. */
(function () {
  var I = ${JSON.stringify(out)};
  window.lucide = { createIcons: function () {
    document.querySelectorAll('i[data-lucide]').forEach(function (el) {
      var n = el.getAttribute('data-lucide');
      if (!I[n]) return;
      var s = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
      var a = { width: 24, height: 24, viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor', 'stroke-width': 2, 'stroke-linecap': 'round', 'stroke-linejoin': 'round', 'aria-hidden': 'true' };
      for (var k in a) s.setAttribute(k, a[k]);
      if (el.id) s.id = el.id;
      s.setAttribute('data-lucide', n);
      s.setAttribute('class', 'lucide lucide-' + n + ' ' + el.className);
      s.innerHTML = I[n];
      el.replaceWith(s);
    });
  } };
})();
`);
const chart = fs.readFileSync(path.join(root, 'node_modules/chart.js/dist/chart.umd.js'), 'utf8').replace(/\n?\/\/# sourceMappingURL=.*\s*$/, '\n');
fs.writeFileSync(path.join(root, 'chart.umd.js'), chart);
console.log(names.size + ' biểu tượng');
