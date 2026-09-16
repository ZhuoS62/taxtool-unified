#!/usr/bin/env bash
set -euo pipefail
check_page() {
  local name="$1" url="$2" marker="$3"
  local body
  body="$(curl -fsSL --max-time 20 "${url}?workspace-check=1")"
  grep -Fq "$marker" <<<"$body"
  printf '✅ %-18s %s\n' "$name" "$url"
}
check_health() {
  local name="$1" url="$2" marker="$3"
  local body
  body="$(curl -fsSL --max-time 20 "$url")"
  grep -Fq '"ok":true' <<<"${body// /}"
  grep -Fq "$marker" <<<"$body"
  printf '✅ %-18s %s\n' "$name" "$url"
}

check_page "财务工具主页" "https://taxtool.top/" "财务工具中心"
check_page "收卡记录" "https://card.taxtool.top/" "收卡记录同步助手"
check_page "袋鼠报税" "https://tax.taxtool.top/" "袋鼠报税"
check_page "对账处理" "https://match.taxtool.top/" "对账处理"
check_page "匹配代理汇率" "https://recon.taxtool.top/" "匹配代理汇率"
check_health "收卡健康检查" "https://card.taxtool.top/api/health" '"ok": true'
check_health "对账健康检查" "https://match.taxtool.top/api/health" '"tool":"reconcile"'
check_health "匹配健康检查" "https://recon.taxtool.top/api/health" '"tool":"match"'
