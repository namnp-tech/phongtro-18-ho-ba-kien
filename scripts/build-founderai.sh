#!/usr/bin/env bash
# Tạo founderai.html: bản index.html với ảnh trỏ về GitHub Pages,
# để dán nguyên trang vào Founder AI mà không bị vỡ ảnh.
set -euo pipefail
cd "$(dirname "$0")/.."
BASE="https://namnp-tech.github.io/phongtro-18-ho-ba-kien/"
sed -E "s#(src|data-src)=\"(p[0-9]+\.jpg)\"#\1=\"${BASE}\2\"#g" index.html > founderai.html
echo "Đã tạo founderai.html"
