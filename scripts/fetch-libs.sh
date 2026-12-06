#!/usr/bin/env bash
set -euo pipefail

mkdir -p www/libs

echo "1/2. Скачивание офлайн JS-библиотек в www/libs/..."
curl -fsSL "https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js" -o www/libs/xlsx.full.min.js
curl -fsSL "https://unpkg.com/lucide@0.460.0/dist/umd/lucide.min.js" -o www/libs/lucide.min.js
curl -fsSL "https://unpkg.com/html5-qrcode@2.3.8/html5-qrcode.min.js" -o www/libs/html5-qrcode.min.js

echo "2/2. Компиляция статического Tailwind CSS (www/libs/tailwind.min.css) для быстрого офлайн APK..."
cat << 'EOF' > /tmp/tw-input.css
@tailwind base;
@tailwind components;
@tailwind utilities;
EOF

npx --yes tailwindcss@3.4.17 \
  -i /tmp/tw-input.css \
  --content "./www/index.html" \
  -o www/libs/tailwind.min.css \
  --minify

rm -f /tmp/tw-input.css
echo "Готово! Локальные офлайн-библиотеки собраны в www/libs/:"
ls -lh www/libs/
