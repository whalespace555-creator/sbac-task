#!/usr/bin/env bash
# Rebuild the Tailwind CSS stored inside gas_project/Index.html.
# Run after adding or changing Tailwind classes in Index.html or ProjectUi.html.
# Needs Node.js. Usage: bash tools/build_css.sh
set -euo pipefail
cd "$(dirname "$0")/.."
work=$(mktemp -d)
trap 'rm -rf "$work"' EXIT

# Scan copies without the old generated CSS, so unused classes drop out.
sed '/TAILWIND:START/,/TAILWIND:END/d' gas_project/Index.html > "$work/Index.html"
cp gas_project/ProjectUi.html "$work/"
echo "module.exports = { content: ['$work/*.html'] }" > "$work/tailwind.config.js"
echo '@tailwind base; @tailwind components; @tailwind utilities;' > "$work/in.css"
npx --yes tailwindcss@3.4.17 -c "$work/tailwind.config.js" -i "$work/in.css" -o "$work/out.css" --minify

node - "$work/out.css" <<'JS'
const fs = require('fs');
const file = 'gas_project/Index.html';
const css = fs.readFileSync(process.argv[2], 'utf8').trim();
const html = fs.readFileSync(file, 'utf8');
const block = /(<!-- TAILWIND:START[^\n]*\n)[\s\S]*?( *<!-- TAILWIND:END -->)/;
if (!block.test(html)) throw new Error('TAILWIND markers not found in ' + file);
fs.writeFileSync(file, html.replace(block, (_, start, end) => `${start}  <style>${css}</style>\n${end}`));
console.log(`Tailwind CSS updated: ${Math.round(css.length / 1024)} KB`);
JS
