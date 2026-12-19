#!/usr/bin/env bash
# ============================================================================
#  Vocabulary Tracker for Everyone by Dyu — Quick Downloader (macOS / Linux)
#  Run in 1 line:
#    curl -fsSL https://raw.githubusercontent.com/Thitrongdan202/Vocabulary-tracker-for-everyone-by-Dyu/main/install.sh | bash
# ============================================================================
set -euo pipefail

REPO_RAW="https://raw.githubusercontent.com/Thitrongdan202/Vocabulary-tracker-for-everyone-by-Dyu/main"

if [ -t 1 ]; then
  C_RESET=$'\033[0m'; C_BOLD=$'\033[1m'; C_CYAN=$'\033[36m'
  C_GREEN=$'\033[32m'; C_YELLOW=$'\033[33m'; C_MAGENTA=$'\033[35m'
  C_RED=$'\033[31m'; C_DIM=$'\033[2m'
else
  C_RESET=""; C_BOLD=""; C_CYAN=""; C_GREEN=""; C_YELLOW=""; C_MAGENTA=""; C_RED=""; C_DIM=""
fi

EDITION_ARG=""
SELECT_ARG=""
OUT_DIR_ARG=""
ALL_FLAG=0
CHECK_ONLY=0
NO_OPEN=0

while [ "$#" -gt 0 ]; do
  case "$1" in
    -e|--edition) EDITION_ARG="${2:-}"; shift 2 ;;
    -s|--select|-t|--templates) SELECT_ARG="${2:-}"; shift 2 ;;
    -g|--group) SELECT_ARG="${2:-}"; shift 2 ;;
    -o|--out-dir) OUT_DIR_ARG="${2:-}"; shift 2 ;;
    -a|--all) ALL_FLAG=1; shift ;;
    --check-only) CHECK_ONLY=1; shift ;;
    --no-open) NO_OPEN=1; shift ;;
    -h|--help)
      echo "Usage: install.sh [--edition pro_macro|excel_universal_offline|google_sheets_edition|mobile_portrait_sheets|all] [--select 1,6,11|cats|all] [--all] [--out-dir DIR] [--check-only] [--no-open]"
      exit 0
      ;;
    *) shift ;;
  esac
done

TMP_MANIFEST="$(mktemp)"
trap 'rm -f "$TMP_MANIFEST"' EXIT

MANIFEST_SRC=""
SCRIPT_DIR=""
if [ -n "${BASH_SOURCE[0]:-}" ] && [ -f "${BASH_SOURCE[0]}" ]; then
  SCRIPT_DIR="$(cd "$(dirname "${BASH_SOURCE[0]}")" && pwd)"
fi

if [ -n "$SCRIPT_DIR" ] && [ -f "${SCRIPT_DIR}/manifest.json" ]; then
  cp "${SCRIPT_DIR}/manifest.json" "$TMP_MANIFEST"
  MANIFEST_SRC="${SCRIPT_DIR}/manifest.json"
elif [ -f "./manifest.json" ]; then
  cp "./manifest.json" "$TMP_MANIFEST"
  MANIFEST_SRC="./manifest.json"
else
  curl -fsSL --retry 2 --retry-delay 1 "${REPO_RAW}/manifest.json" -o "$TMP_MANIFEST"
  MANIFEST_SRC="${REPO_RAW}/manifest.json"
fi

parse_manifest_tsv() {
  if command -v python3 >/dev/null 2>&1; then
    python3 - "$TMP_MANIFEST" << 'PYEOF'
import json, sys
with open(sys.argv[1], "r", encoding="utf-8") as f:
    m = json.load(f)
print(f"META\t{m.get('version','v6.0')}\t{m.get('total_templates',0)}\t{m.get('total_files',0)}")
for g in m.get("groups", []):
    print(f"GRP\t{g['id']}\t{g['range']}\t{g['count']}\t{g['name_vi']}\t{g.get('emoji','')}")
gs = m.get("extras", {}).get("google_apps_script")
if gs:
    print(f"EXTRA\tgoogle_apps_script\t{gs['path']}\t{gs['url']}")
for t in m.get("templates", []):
    eds = t["editions"]
    print("\t".join([
        "TPL", str(t["id"]), t["num"], t["group"], t["stem"], t["en_name"], t["vn_name"],
        eds["pro_macro"]["path"], eds["pro_macro"]["url"],
        eds["excel_universal_offline"]["path"], eds["excel_universal_offline"]["url"],
        eds["google_sheets_edition"]["path"], eds["google_sheets_edition"]["url"],
        eds["mobile_portrait_sheets"]["path"], eds["mobile_portrait_sheets"]["url"],
    ]))
PYEOF
  elif command -v python >/dev/null 2>&1; then
    python - "$TMP_MANIFEST" << 'PYEOF'
import json, sys
with open(sys.argv[1], "r", encoding="utf-8") as f:
    m = json.load(f)
print(f"META\t{m.get('version','v6.0')}\t{m.get('total_templates',0)}\t{m.get('total_files',0)}")
for g in m.get("groups", []):
    print(f"GRP\t{g['id']}\t{g['range']}\t{g['count']}\t{g['name_vi']}\t{g.get('emoji','')}")
gs = m.get("extras", {}).get("google_apps_script")
if gs:
    print(f"EXTRA\tgoogle_apps_script\t{gs['path']}\t{gs['url']}")
for t in m.get("templates", []):
    eds = t["editions"]
    print("\t".join([
        "TPL", str(t["id"]), t["num"], t["group"], t["stem"], t["en_name"], t["vn_name"],
        eds["pro_macro"]["path"], eds["pro_macro"]["url"],
        eds["excel_universal_offline"]["path"], eds["excel_universal_offline"]["url"],
        eds["google_sheets_edition"]["path"], eds["google_sheets_edition"]["url"],
        eds["mobile_portrait_sheets"]["path"], eds["mobile_portrait_sheets"]["url"],
    ]))
PYEOF
  elif command -v jq >/dev/null 2>&1; then
    jq -r '
      "META\t\(.version)\t\(.total_templates)\t\(.total_files)",
      (.groups[] | "GRP\t\(.id)\t\(.range)\t\(.count)\t\(.name_vi)\t\(.emoji // "")"),
      (if .extras.google_apps_script then "EXTRA\tgoogle_apps_script\t\(.extras.google_apps_script.path)\t\(.extras.google_apps_script.url)" else empty end),
      (.templates[] | "TPL\t\(.id)\t\(.num)\t\(.group)\t\(.stem)\t\(.en_name)\t\(.vn_name)\t\(.editions.pro_macro.path)\t\(.editions.pro_macro.url)\t\(.editions.excel_universal_offline.path)\t\(.editions.excel_universal_offline.url)\t\(.editions.google_sheets_edition.path)\t\(.editions.google_sheets_edition.url)\t\(.editions.mobile_portrait_sheets.path)\t\(.editions.mobile_portrait_sheets.url)")
    ' "$TMP_MANIFEST"
  else
    echo "ERROR: Cần python3 hoặc jq để đọc manifest.json." >&2
    exit 1
  fi
}

VERSION="v6.0"
TOTAL_TPL=0
TOTAL_FILES=0
GRP_IDS=(); GRP_RANGES=(); GRP_COUNTS=(); GRP_NAMES=(); GRP_EMOJIS=()
EXTRA_GS_PATH=""; EXTRA_GS_URL=""

TPL_NUM=(); TPL_GRP=(); TPL_STEM=(); TPL_EN=(); TPL_VN=()
P_PRO=(); U_PRO=()
P_OFF=(); U_OFF=()
P_GSD=(); U_GSD=()
P_MOB=(); U_MOB=()

while IFS=$'\t' read -r kind f1 f2 f3 f4 f5 f6 f7 f8 f9 f10 f11 f12 f13 f14; do
  case "$kind" in
    META)
      VERSION="$f1"; TOTAL_TPL="$f2"; TOTAL_FILES="$f3"
      ;;
    GRP)
      GRP_IDS+=("$f1"); GRP_RANGES+=("$f2"); GRP_COUNTS+=("$f3"); GRP_NAMES+=("$f4"); GRP_EMOJIS+=("${f5:-}")
      ;;
    EXTRA)
      if [ "$f1" = "google_apps_script" ]; then EXTRA_GS_PATH="$f2"; EXTRA_GS_URL="$f3"; fi
      ;;
    TPL)
      idx="$f1"
      TPL_NUM[$idx]="$f2"; TPL_GRP[$idx]="$f3"; TPL_STEM[$idx]="$f4"
      TPL_EN[$idx]="$f5"; TPL_VN[$idx]="$f6"
      P_PRO[$idx]="$f7";  U_PRO[$idx]="$f8"
      P_OFF[$idx]="$f9";  U_OFF[$idx]="$f10"
      P_GSD[$idx]="$f11"; U_GSD[$idx]="$f12"
      P_MOB[$idx]="$f13"; U_MOB[$idx]="$f14"
      ;;
  esac
done < <(parse_manifest_tsv | tr -d '\r')

if [ "$CHECK_ONLY" -eq 1 ]; then
  echo "[CHECK] Nguồn manifest: $MANIFEST_SRC"
  echo "[CHECK] Số nhóm: ${#GRP_IDS[@]} | Số mẫu: $TOTAL_TPL | Số file: $TOTAL_FILES"
  local_root=""
  if [ -n "$SCRIPT_DIR" ] && [ -d "${SCRIPT_DIR}/templates" ]; then
    local_root="$SCRIPT_DIR"
  elif [ -d "./templates" ]; then
    local_root="."
  fi
  cnt=0
  for i in "${!TPL_NUM[@]}"; do
    for p in "${P_PRO[$i]}" "${P_OFF[$i]}" "${P_GSD[$i]}" "${P_MOB[$i]}"; do
      [ -z "$p" ] && { echo "[MISSING] empty path for #$i" >&2; exit 1; }
      if [ -n "$local_root" ] && [ ! -f "${local_root}/${p}" ]; then
        echo "[MISSING] ${local_root}/${p}" >&2
        exit 1
      fi
      cnt=$((cnt + 1))
    done
  done
  echo "[CHECK] Đã xác minh $cnt/$TOTAL_FILES tệp hợp lệ 100%!"
  exit 0
fi

read_input() {
  local prompt="$1" out=""
  printf "%s" "$prompt"
  if [ -r /dev/tty ]; then
    read -r out </dev/tty
  else
    read -r out || true
  fi
  REPLY="$out"
}

validate_zip() {
  local f="$1"
  [ -f "$f" ] || return 1
  local sz
  sz=$(wc -c < "$f" | tr -d '[:space:]')
  [ "${sz:-0}" -ge 10240 ] || return 1
  local magic
  magic=$(head -c 2 "$f" 2>/dev/null || true)
  [ "$magic" = "PK" ] || return 1
  return 0
}

download_with_retry() {
  local url="$1" dest="$2" is_wb="$3"
  mkdir -p "$(dirname "$dest")"
  local attempt=1
  while [ "$attempt" -le 3 ]; do
    if curl -fsSL --retry 2 --retry-delay 1 "$url" -o "$dest"; then
      if [ "$is_wb" = "1" ] && ! validate_zip "$dest"; then
        rm -f "$dest"
      else
        return 0
      fi
    fi
    rm -f "$dest"
    attempt=$((attempt + 1))
    sleep 1
  done
  return 1
}

# ============================================================================
# BANNER & STEP 1: CHON PHIEN BAN
# ============================================================================
printf "\n%s========================================================================%s\n" "$C_MAGENTA" "$C_RESET"
printf "%s   🐾 VOCABULARY TRACKER FOR EVERYONE BY DYU (%s)%s\n" "$C_YELLOW" "$VERSION" "$C_RESET"
printf "%s   30 Bé Thú Cưng Chibi × 4 Phiên Bản (120 Tệp Miễn Phí 100%%)%s\n" "$C_CYAN" "$C_RESET"
printf "%s========================================================================%s\n\n" "$C_MAGENTA" "$C_RESET"

ED_RAW="$EDITION_ARG"
if [ -z "$ED_RAW" ]; then
  printf "  %sBƯỚC 1 — CHỌN PHIÊN BẢN MUỐN TẢI:%s\n" "$C_BOLD" "$C_RESET"
  printf "  %s----------------------------------------------------------------------%s\n" "$C_DIM" "$C_RESET"
  printf "  %s[1] Excel Pro Macro (.xlsm)%s  %s[Đầy đủ hiệu ứng mượt, nút Đổ Xúc Xắc, tự lưu]%s\n" "$C_GREEN" "$C_RESET" "$C_DIM" "$C_RESET"
  printf "  %s[2] Excel Universal Offline (.xlsx)%s  %s[Khuyên dùng Mac nếu không dùng Macro — 0 cảnh báo]%s\n" "$C_CYAN" "$C_RESET" "$C_DIM" "$C_RESET"
  printf "  %s[3] Google Sheets Desktop (.xlsx)%s  %s[Tải về import lên Google Drive + Apps Script]%s\n" "$C_YELLOW" "$C_RESET" "$C_DIM" "$C_RESET"
  printf "  %s[4] Google Sheets Mobile (.xlsx)%s  %s[Bố cục 1 cột dọc cho điện thoại / iPad]%s\n" "$C_MAGENTA" "$C_RESET" "$C_DIM" "$C_RESET"
  printf "  %s[5] Tải trọn bộ tất cả 4 phiên bản (120 tệp)%s\n" "$C_BOLD" "$C_RESET"
  printf "  %s[0] Thoát%s\n\n" "$C_DIM" "$C_RESET"
  read_input "  > Nhập số phiên bản (1-5, mặc định [2] Offline cho Mac): "
  ED_RAW="${REPLY:-2}"
fi

ED_KEY="$(printf "%s" "$ED_RAW" | tr '[:upper:]' '[:lower:]' | tr -d '[:space:]')"
SEL_EDITIONS=()
case "$ED_KEY" in
  0|q|quit|exit)
    printf "  %sTạm biệt! Chúc bạn học từ vựng thật vui mỗi ngày!%s\n" "$C_CYAN" "$C_RESET"
    exit 0
    ;;
  1|pro|pro_macro|xlsm) SEL_EDITIONS=("pro_macro") ;;
  ""|2|offline|universal|excel_universal_offline) SEL_EDITIONS=("excel_universal_offline") ;;
  3|gs|sheets|google_sheets|google_sheets_edition) SEL_EDITIONS=("google_sheets_edition") ;;
  4|m|mobile|mobile_portrait|mobile_portrait_sheets) SEL_EDITIONS=("mobile_portrait_sheets") ;;
  5|all|full|a) SEL_EDITIONS=("pro_macro" "excel_universal_offline" "google_sheets_edition" "mobile_portrait_sheets") ;;
  *) SEL_EDITIONS=("excel_universal_offline") ;;
esac

# ============================================================================
# STEP 2: CHON NHOM THU CUNG HOAC MAU LE
# ============================================================================
SEL_RAW=""
if [ "$ALL_FLAG" -eq 1 ]; then
  SEL_RAW="ALL"
elif [ -n "$SELECT_ARG" ]; then
  SEL_RAW="$SELECT_ARG"
fi

if [ -z "$SEL_RAW" ]; then
  printf "\n  %sBƯỚC 2 — CHỌN NHÓM THÚ CƯNG HOẶC MẪU LẺ (01–30):%s\n" "$C_BOLD" "$C_RESET"
  printf "  %s----------------------------------------------------------------------%s\n" "$C_DIM" "$C_RESET"
  for gidx in "${!GRP_IDS[@]}"; do
    gid="${GRP_IDS[$gidx]}"
    printf "  %s[%s] %s %s (%s)%s\n" "$C_CYAN" "$gid" "${GRP_EMOJIS[$gidx]}" "${GRP_NAMES[$gidx]}" "${GRP_RANGES[$gidx]}" "$C_RESET"
    for i in $(seq 1 30); do
      if [ "${TPL_GRP[$i]:-}" = "$gid" ]; then
        printf "      [%s] %-28s — %s\n" "${TPL_NUM[$i]}" "${TPL_EN[$i]}" "${TPL_VN[$i]}"
      fi
    done
  done
  printf "  %s----------------------------------------------------------------------%s\n" "$C_DIM" "$C_RESET"
  printf "  %s[All]%s Tải cả 30 mẫu  |  Hoặc nhập tên nhóm: christmas, wild, cats, dogs, capybaras, bears, friends\n" "$C_GREEN" "$C_RESET"
  printf "  %s[0]%s   Thoát          |  Hoặc nhập số lẻ / dải số: vd 1, 6, 11, 26, 30  hoặc  26-30\n\n" "$C_YELLOW" "$C_RESET"
  read_input "  > Lựa chọn của bạn (mặc định [All]): "
  SEL_RAW="${REPLY:-ALL}"
fi

SEL_IDS=()
DO_ALL=0
CLEAN_SEL="$(printf "%s" "$SEL_RAW" | tr ',;' '  ')"
for tok in $CLEAN_SEL; do
  up="$(printf "%s" "$tok" | tr '[:lower:]' '[:upper:]')"
  case "$up" in
    0|Q|QUIT|EXIT)
      printf "  %sTạm biệt! Chúc bạn học từ vựng thật vui mỗi ngày!%s\n" "$C_CYAN" "$C_RESET"
      exit 0
      ;;
    A|ALL|\*) DO_ALL=1 ;;
    CAT|CATS|MEO|C)
      for i in $(seq 1 25); do [ "${TPL_GRP[$i]:-}" = "cats" ] && SEL_IDS+=("$i"); done ;;
    DOG|DOGS|CHO|CUN|D)
      for i in $(seq 1 25); do [ "${TPL_GRP[$i]:-}" = "dogs" ] && SEL_IDS+=("$i"); done ;;
    CAPY|CAPYBARA|CAPYBARAS|Y)
      for i in $(seq 1 25); do [ "${TPL_GRP[$i]:-}" = "capybaras" ] && SEL_IDS+=("$i"); done ;;
    BEAR|BEARS|GAU|PANDA|LOTSO|B)
      for i in $(seq 1 25); do [ "${TPL_GRP[$i]:-}" = "bears" ] && SEL_IDS+=("$i"); done ;;
    FRIEND|FRIENDS|THO|SEAL|PENGUIN|F)
      for i in $(seq 1 25); do [ "${TPL_GRP[$i]:-}" = "friends" ] && SEL_IDS+=("$i"); done ;;
    WILD|W|REDPANDA|OTTER|RAICA|QUOKKA|FENNEC|HAMSTER)
      for i in $(seq 1 30); do [ "${TPL_GRP[$i]:-}" = "wild" ] && SEL_IDS+=("$i"); done ;;
    X|XMAS|NOEL|CHRISTMAS|REINDEER|OWL|SHIMA|SQUIRREL|HEDGEHOG)
      for i in $(seq 1 30); do [ "${TPL_GRP[$i]:-}" = "christmas" ] && SEL_IDS+=("$i"); done ;;
    *-*)
      a="${up%%-*}"; b="${up##*-}"
      if [[ "$a" =~ ^[0-9]+$ ]] && [[ "$b" =~ ^[0-9]+$ ]]; then
        [ "$a" -gt "$b" ] && { tmp="$a"; a="$b"; b="$tmp"; }
        for ((n=a; n<=b; n++)); do
          [ "$n" -ge 1 ] && [ "$n" -le 30 ] && SEL_IDS+=("$n")
        done
      fi
      ;;
    *)
      if [[ "$up" =~ ^[0-9]+$ ]]; then
        n=$((10#$up))
        [ "$n" -ge 1 ] && [ "$n" -le 30 ] && SEL_IDS+=("$n")
      fi
      ;;
  esac
done

if [ "$DO_ALL" -eq 1 ]; then
  SEL_IDS=()
  for n in $(seq 1 30); do SEL_IDS+=("$n"); done
fi

UNIQUE_IDS=()
for id in "${SEL_IDS[@]:-}"; do
  [ -z "$id" ] && continue
  seen=0
  for u in "${UNIQUE_IDS[@]:-}"; do
    [ "$u" = "$id" ] && { seen=1; break; }
  done
  [ "$seen" -eq 0 ] && UNIQUE_IDS+=("$id")
done

if [ "${#UNIQUE_IDS[@]}" -eq 0 ]; then
  printf "  %sKhông có mẫu nào được chọn. Tạm biệt!%s\n" "$C_YELLOW" "$C_RESET"
  exit 0
fi

# ============================================================================
# STEP 3: CHON THU MUC LUU
# ============================================================================
DEFAULT_DIR="${VOCAB_OUT_DIR:-$HOME/Desktop/Vocabulary-Tracker-by-Dyu}"
TARGET_DIR="$OUT_DIR_ARG"
IS_NON_INTERACTIVE=0
if [ "$ALL_FLAG" -eq 1 ] || [ -n "$EDITION_ARG" ] || [ -n "$SELECT_ARG" ] || [ -n "$OUT_DIR_ARG" ]; then
  IS_NON_INTERACTIVE=1
fi

if [ -z "$TARGET_DIR" ]; then
  if [ "$IS_NON_INTERACTIVE" -eq 1 ]; then
    TARGET_DIR="$DEFAULT_DIR"
  else
    printf "\n  %sBƯỚC 3 — CHỌN THƯ MỤC LƯU FILE:%s\n" "$C_BOLD" "$C_RESET"
    printf "  Mặc định: %s%s%s\n" "$C_CYAN" "$DEFAULT_DIR" "$C_RESET"
    read_input "  > Nhấn Enter để dùng mặc định, hoặc nhập đường dẫn khác: "
    TARGET_DIR="${REPLY:-$DEFAULT_DIR}"
  fi
fi
mkdir -p "$TARGET_DIR"

# ============================================================================
# DOWNLOAD QUEUE
# ============================================================================
Q_URL=()
Q_DST=()
Q_LBL=()
Q_CHK=()
INCLUDE_GS=0

for ed in "${SEL_EDITIONS[@]}"; do
  if [ "$ed" = "google_sheets_edition" ] || [ "$ed" = "mobile_portrait_sheets" ]; then
    INCLUDE_GS=1
  fi
  for id in "${UNIQUE_IDS[@]}"; do
    case "$ed" in
      pro_macro)               rel="${P_PRO[$id]}"; url="${U_PRO[$id]}" ;;
      excel_universal_offline) rel="${P_OFF[$id]}"; url="${U_OFF[$id]}" ;;
      google_sheets_edition)   rel="${P_GSD[$id]}"; url="${U_GSD[$id]}" ;;
      mobile_portrait_sheets)  rel="${P_MOB[$id]}"; url="${U_MOB[$id]}" ;;
    esac
    leaf="$(basename "$rel")"
    if [ "${#SEL_EDITIONS[@]}" -gt 1 ]; then
      dst="${TARGET_DIR}/${ed}/${leaf}"
    else
      dst="${TARGET_DIR}/${leaf}"
    fi
    Q_URL+=("$url"); Q_DST+=("$dst"); Q_LBL+=("$leaf"); Q_CHK+=("1")
  done
done

if [ "$INCLUDE_GS" -eq 1 ] && [ -n "$EXTRA_GS_URL" ]; then
  gs_leaf="$(basename "$EXTRA_GS_PATH")"
  Q_URL+=("$EXTRA_GS_URL"); Q_DST+=("${TARGET_DIR}/${gs_leaf}"); Q_LBL+=("$gs_leaf"); Q_CHK+=("0")
fi

TOTAL="${#Q_URL[@]}"
printf "\n  %sĐang tải %d tệp về: %s ...%s\n" "$C_CYAN" "$TOTAL" "$TARGET_DIR" "$C_RESET"
OK=0
for ((idx=0; idx<TOTAL; idx++)); do
  printf "  %s[%d/%d]%s " "$C_DIM" "$((idx+1))" "$TOTAL" "$C_RESET"
  if download_with_retry "${Q_URL[$idx]}" "${Q_DST[$idx]}" "${Q_CHK[$idx]}"; then
    sz_kb=$(( $(wc -c < "${Q_DST[$idx]}" | tr -d '[:space:]') / 1024 ))
    printf "%s[OK] %s (%s KB)%s\n" "$C_GREEN" "${Q_LBL[$idx]}" "$sz_kb" "$C_RESET"
    OK=$((OK + 1))
  else
    printf "%s[LỖI] Không tải được %s%s\n" "$C_RED" "${Q_LBL[$idx]}" "$C_RESET"
  fi
done

printf "\n%s========================================================================%s\n" "$C_MAGENTA" "$C_RESET"
printf "  %sHOÀN TẤT: Đã tải thành công %d / %d tệp!%s\n" "$C_GREEN" "$OK" "$TOTAL" "$C_RESET"
printf "  Thư mục:  %s\n" "$TARGET_DIR"
printf "%s========================================================================%s\n" "$C_MAGENTA" "$C_RESET"

if [ "$NO_OPEN" -eq 0 ] && [ "$IS_NON_INTERACTIVE" -eq 0 ]; then
  read_input "  Mở thư mục vừa tải ngay bây giờ? (Y/n): "
  OPEN_ANS="$REPLY"
  if [ -z "$OPEN_ANS" ] || [[ "$OPEN_ANS" =~ ^[Yy]$ ]]; then
    if command -v open >/dev/null 2>&1; then
      open "$TARGET_DIR"
    elif command -v xdg-open >/dev/null 2>&1; then
      xdg-open "$TARGET_DIR" >/dev/null 2>&1 &
    fi
  fi
fi
