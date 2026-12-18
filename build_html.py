import base64
import json
import re
from pathlib import Path
import openpyxl

# 배움마당 Google Apps Script 웹 앱 배포 URL (JSONP 시트 조회 + ?mode=log 이력 기록)
GAS_WEBAPP_URL = "https://script.google.com/macros/s/AKfycbzmXti5B86V4iQxs27T8vTPF26ne0KGEvvVmVFm0BxNlN4lMwBVLrFQejPm3r78LJy9rw/exec"


CATEGORY_IMAGE_FILES = {
    "AV": "home-audio_20260928_134546.png",
    "TV": "tvs_20260928_134545.png",
    "공기청정기": "air-purifier_20260928_140615.png",
    "광파오븐/전자레인지": "microwaves-and-ovens_20260928_140154.png",
    "김치냉장고": "김치냉장고_20261029_172040.png",
    "냉장고": "냉장고_20261029_172040.png",
    "모니터": "monitors_20260928_135920.png",
    "세탁기": "세탁기_20261026_155116.png",
    "스타일러": "의류관리기_20261104_132757.png",
    "시스템 에어컨": "시스템에어컨_20261019_132317.png",
    "식기세척기": "식기세척기_20261026_160019.png",
    "식물생활가전": "식물생활_20261026_160019.png",
    "안마의자": "안마의자_20261026_160019.png",
    "에어컨": "에어컨_20261019_132317.png",
    "전기레인지": "전기레인지_20261029_172040.png",
    "정수기": "정수기_20261019_132452.png",
    "제습/가습기": "제습기_20261019_132317.png",
    "청소기": "청소기_20261026_160018.png",
    "프로젝터": "projectors_20260928_134546.png",
    # 향후 시트에 추가될 수 있는 제품군용 사전 매핑
    "노트북": "노트북_20261029_171915.png",
    "PC": "노트북_20261029_171915.png",
    "일체형데스크톱": "일체형데스크톱_20261019_131848.png",
    "의류건조기": "의류건조기_20261019_132055.png",
    "건조기": "건조기_20261026_160018.png",
    "세탁건조기": "세탁건조기2_20261026_155115.png",
    "와인셀러": "winecellar_20260928_140154.png",
    "신발관리기": "신발관리기2_20261019_132055.png",
    "홈브루": "lg-homebrew_20260928_140154.png",
    "가습기": "가습기_20261026_160018.png",
    "가습공기청정기": "가습공기청정기_20260930_153956.png",
    "스탠바이미": "스탠바이미_20261019_131953.png",
    "선풍기": "fan_20260928_140615.png",
    "바스에어시스템": "바스에어시스템_20261019_132317.png",
    "환기시스템": "환기시스템_20261019_132317.png",
    "뷰티의료기": "뷰티의료기_20261027_135733.png",
    "조리기기": "조리기기_20261026_160019.png",
}


def load_category_images(base_dir: Path):
    img_dir = base_dir / "가전 구독 혜택 비교와 베스트 랭킹 모음 _ LG전자 구독_files"
    result = {}
    for cat, filename in CATEGORY_IMAGE_FILES.items():
        file_path = img_dir / filename
        if file_path.exists():
            b64 = base64.b64encode(file_path.read_bytes()).decode("ascii")
            result[cat] = f"data:image/png;base64,{b64}"
    return result


def parse_models(raw_value):
    if raw_value is None:
        return []
    text = str(raw_value).replace("\r", "\n")
    parts = re.split(r"[,\n]+", text)
    seen = set()
    result = []
    for part in parts:
        cleaned = part.strip()
        if cleaned and cleaned not in seen:
            seen.add(cleaned)
            result.append(cleaned)
    return result


def parse_tags(raw_value):
    if raw_value is None:
        return []
    parts = str(raw_value).split("#")
    seen = set()
    result = []
    for part in parts:
        cleaned = part.strip()
        if cleaned and cleaned not in seen:
            seen.add(cleaned)
            result.append(cleaned)
    return result


def format_date(raw_value):
    if raw_value is None:
        return ""
    if hasattr(raw_value, "strftime"):
        return raw_value.strftime("%Y-%m-%d")
    return str(raw_value).strip()[:10]


def load_excel_items(xlsx_path: Path):
    wb = openpyxl.load_workbook(xlsx_path, read_only=True, data_only=True)
    ws = wb["배움마당"]
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise ValueError("엑셀 시트가 비어 있습니다.")

    items = []
    for idx, row in enumerate(rows[1:], start=1):
        if not row or not row[2]:
            continue
        duration_sec = int(row[5]) if isinstance(row[5], (int, float)) else None
        raw_url = str(row[3]).strip() if row[3] is not None else ""
        # Store encoded path token instead of raw URL to prevent casual copying
        encoded_token = "".join(chr(ord(c) ^ 7) for c in raw_url)
        items.append({
            "id": str(row[8]).strip() if row[8] is not None else str(idx),
            "category": str(row[0]).strip() if row[0] is not None else "",
            "subCategory": str(row[1]).strip() if row[1] is not None else "",
            "title": str(row[2]).strip(),
            "token": encoded_token,
            "uploadDate": format_date(row[4]),
            "durationSec": duration_sec,
            "models": parse_models(row[6]),
            "tags": parse_tags(row[7]),
            "subCategoryCode": str(row[10]).strip() if len(row) > 10 and row[10] is not None else "",
        })
    return items


HTML_TEMPLATE = r"""<!DOCTYPE html>
<html lang="ko">
<head>
  <meta charset="UTF-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1.0, viewport-fit=cover" />
  <title>배움마당 영상 검색</title>
  <link rel="preconnect" href="https://fonts.googleapis.com" />
  <link rel="preconnect" href="https://fonts.gstatic.com" crossorigin />
  <!-- 구글 시트 API 연결 지연을 줄이기 위해 사전 연결(preconnect)을 수행한다 -->
  <link rel="preconnect" href="https://docs.google.com" crossorigin />
  <link href="https://fonts.googleapis.com/css2?family=Noto+Sans+KR:wght@400;500;600;700&display=swap" rel="stylesheet" />
  <style>
    :root {
      --primary: #a50034;
      --primary-light: #c5003e;
      --primary-dark: #850029;
      --primary-tint: rgba(165, 0, 52, 0.06);
      --brand-gradient: linear-gradient(135deg, #6b53a8 0%, #942955 58%, #b32d48 100%);
      --brand-gradient-hover: linear-gradient(135deg, #5b4496 0%, #7d2047 58%, #99223b 100%);
      --bg: #f6f3ef;
      --card: #ffffff;
      --text-main: hsl(220, 18%, 12%);
      --text-sub: hsl(220, 10%, 42%);
      --border: rgba(0, 0, 0, 0.08);
      --success: #10b981;
      --warning: #fbbf24;
      --error: #ef4444;
      --slate-50: #f8fafc;
      --slate-100: #f1f5f9;
      --slate-200: rgba(0, 0, 0, 0.08);
      --slate-300: rgba(0, 0, 0, 0.14);
      --slate-500: hsl(220, 10%, 42%);
      --slate-700: hsl(220, 15%, 24%);
      --slate-900: hsl(220, 18%, 12%);
      --shadow-soft: 0 1px 2px rgba(15, 23, 42, 0.04), 0 8px 24px rgba(15, 23, 42, 0.06);
    }

    *, *::before, *::after {
      box-sizing: border-box;
    }

    body {
      margin: 0;
      min-height: 100vh;
      overflow-x: hidden;
      font-family: "Noto Sans KR", -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, sans-serif;
      background:
        radial-gradient(circle at 15% 0%, rgba(140, 109, 82, 0.06) 0%, transparent 50%),
        radial-gradient(circle at 85% 100%, rgba(120, 92, 68, 0.05) 0%, transparent 50%),
        var(--bg);
      color: var(--text-main);
      line-height: 1.5;
      -webkit-font-smoothing: antialiased;
    }

    .container {
      width: 100%;
      max-width: 1280px;
      margin: 0 auto;
      padding: 0 24px;
    }

    /* Header */
    .app-header {
      background: rgba(255, 255, 255, 0.88);
      border-bottom: 1px solid var(--border);
      position: sticky;
      top: 0;
      z-index: 40;
      backdrop-filter: blur(12px);
    }

    .header-inner {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 16px;
      padding-top: 14px;
      padding-bottom: 14px;
    }

    .brand {
      display: flex;
      align-items: center;
      gap: 14px;
      min-width: 0;
    }

    .brand-logo {
      width: 40px;
      height: 40px;
      border-radius: 12px;
      background: var(--brand-gradient);
      display: inline-flex;
      align-items: center;
      justify-content: center;
      color: #fff;
      box-shadow: 0 6px 18px rgba(124, 58, 237, 0.24);
      flex-shrink: 0;
    }

    .brand-logo svg {
      width: 20px;
      height: 20px;
    }

    .brand-title {
      margin: 0;
      font-size: 1.22rem;
      font-weight: 700;
      letter-spacing: -0.025em;
      color: var(--slate-900);
    }

    .header-meta {
      display: flex;
      align-items: center;
      gap: 8px;
      flex-shrink: 0;
    }

    .total-badge {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 6px 13px;
      border-radius: 999px;
      font-size: 0.8rem;
      font-weight: 600;
      white-space: nowrap;
      flex-shrink: 0;
      color: var(--primary);
      background: var(--primary-tint);
      border: 1px solid rgba(165, 0, 52, 0.14);
    }

    .sync-badge {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      height: 32px;
      padding: 0 11px;
      border-radius: 999px;
      font-family: inherit;
      font-size: 0.76rem;
      font-weight: 600;
      white-space: nowrap;
      flex-shrink: 0;
      color: var(--text-sub);
      background: var(--slate-50);
      border: 1px solid var(--border);
      cursor: pointer;
      transition: all 0.15s ease;
    }

    .sync-badge:hover {
      background: var(--slate-100);
      color: var(--text-main);
    }

    .sync-dot {
      width: 7px;
      height: 7px;
      border-radius: 50%;
      background: #94a3b8;
      flex-shrink: 0;
    }

    .sync-badge.live .sync-dot {
      background: var(--success);
      box-shadow: 0 0 0 3px rgba(16, 185, 129, 0.18);
    }

    .sync-badge.live {
      color: #047857;
      background: rgba(16, 185, 129, 0.08);
      border-color: rgba(16, 185, 129, 0.25);
    }

    .sync-badge.cached .sync-dot {
      background: var(--warning);
    }

    .sync-badge.syncing .sync-dot {
      background: var(--primary);
      animation: pulseDot 1s infinite ease-in-out;
    }

    @keyframes pulseDot {
      0%, 100% { opacity: 0.35; transform: scale(0.9); }
      50% { opacity: 1; transform: scale(1.15); }
    }

    /* Main */
    .main-content {
      padding-top: 24px;
      padding-bottom: 64px;
    }

    .card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 20px;
      box-shadow: var(--shadow-soft);
    }

    /* Search Panel */
    .search-panel {
      padding: 22px 24px 20px;
      margin-bottom: 22px;
    }

    .search-grid {
      display: grid;
      grid-template-columns: 1fr 1.25fr;
      gap: 18px;
    }

    .search-field-wrap {
      display: flex;
      flex-direction: column;
      justify-content: space-between;
      gap: 8px;
    }

    .label-row {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
      min-height: 28px;
      flex-wrap: wrap;
    }

    .field-label {
      display: inline-flex;
      align-items: center;
      gap: 7px;
      font-size: 0.94rem;
      font-weight: 600;
      color: var(--slate-700);
    }

    .label-dot {
      width: 8px;
      height: 8px;
      border-radius: 50%;
      background: var(--primary);
    }

    .label-dot.secondary {
      background: var(--slate-700);
    }

    .scope-pills {
      display: inline-flex;
      gap: 4px;
      background: var(--slate-100);
      padding: 3px;
      border-radius: 999px;
    }

    .scope-pill {
      border: none;
      background: transparent;
      color: var(--text-sub);
      font-family: inherit;
      font-size: 0.82rem;
      font-weight: 600;
      padding: 4px 10px;
      border-radius: 999px;
      cursor: pointer;
      transition: all 0.15s ease;
    }

    .scope-pill:hover {
      color: var(--text-main);
    }

    .scope-pill.active {
      background: var(--card);
      color: var(--primary);
      box-shadow: 0 1px 3px rgba(15, 23, 42, 0.1);
    }

    .autocomplete-box {
      position: relative;
    }

    .input-wrapper {
      position: relative;
      display: flex;
      align-items: center;
    }

    .input-icon {
      position: absolute;
      left: 14px;
      width: 17px;
      height: 17px;
      color: var(--text-sub);
      pointer-events: none;
    }

    .search-input {
      width: 100%;
      height: 46px;
      padding: 0 38px 0 42px;
      border: 1.5px solid var(--slate-200);
      border-radius: 13px;
      background: var(--slate-50);
      font-family: inherit;
      font-size: 0.94rem;
      color: var(--text-main);
      transition: border-color 0.15s ease, background-color 0.15s ease, box-shadow 0.15s ease;
    }

    .search-input::placeholder {
      color: #94a3b8;
      font-size: 0.87rem;
    }

    .search-input:focus {
      outline: none;
      background: var(--card);
      border-color: var(--primary);
      box-shadow: 0 0 0 4px var(--primary-tint);
    }

    .clear-btn {
      position: absolute;
      right: 11px;
      width: 24px;
      height: 24px;
      border: none;
      border-radius: 50%;
      background: var(--slate-100);
      color: var(--text-sub);
      font-size: 1rem;
      line-height: 1;
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
    }

    .clear-btn[hidden] {
      display: none;
    }

    .clear-btn:hover {
      background: var(--slate-200);
      color: var(--text-main);
    }

    /* Autocomplete Dropdown */
    .suggestions-list {
      position: absolute;
      top: calc(100% + 6px);
      left: 0;
      right: 0;
      margin: 0;
      padding: 6px;
      list-style: none;
      background: var(--card);
      border: 1px solid var(--slate-300);
      border-radius: 14px;
      box-shadow: 0 16px 36px rgba(15, 23, 42, 0.14);
      max-height: 310px;
      overflow-y: auto;
      z-index: 60;
    }

    .suggestions-list[hidden] {
      display: none;
    }

    .suggestion-item {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 10px;
      padding: 9px 12px;
      border-radius: 9px;
      cursor: pointer;
      font-size: 0.88rem;
      transition: background-color 0.12s ease;
    }

    .suggestion-item:hover,
    .suggestion-item.highlighted {
      background: var(--primary-tint);
    }

    .suggestion-left {
      display: flex;
      align-items: center;
      gap: 8px;
      min-width: 0;
    }

    .suggestion-type {
      flex-shrink: 0;
      font-size: 0.71rem;
      font-weight: 600;
      padding: 2px 7px;
      border-radius: 6px;
      background: var(--slate-100);
      color: var(--slate-700);
    }

    .suggestion-type.model {
      background: var(--primary-tint);
      color: var(--primary);
    }

    .suggestion-text {
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      color: var(--text-main);
    }

    .suggestion-count {
      flex-shrink: 0;
      font-size: 0.76rem;
      color: var(--text-sub);
    }

    mark {
      background: rgba(107, 83, 168, 0.09);
      color: inherit;
      padding: 0 2px;
      border-radius: 3px;
      box-shadow: inset 0 -2px 0 rgba(148, 41, 85, 0.28);
      font-weight: 600;
    }

    /* Product Icon Rail */
    .category-rail-section {
      margin-top: 20px;
      padding-top: 18px;
      border-top: 1px solid var(--border);
    }

    .rail-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 12px;
      flex-wrap: wrap;
    }

    .rail-title {
      font-size: 0.94rem;
      font-weight: 600;
      color: var(--slate-700);
      display: flex;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
    }

    .rail-title span {
      font-weight: 400;
      font-size: 0.85rem;
      color: var(--text-sub);
    }

    .rail-wrapper {
      position: relative;
      display: flex;
      align-items: center;
    }

    .rail-nav-btn {
      position: absolute;
      top: 50%;
      transform: translateY(-56%);
      width: 32px;
      height: 32px;
      border-radius: 50%;
      border: 1px solid var(--slate-300);
      background: rgba(255, 255, 255, 0.95);
      color: var(--slate-700);
      box-shadow: 0 4px 12px rgba(15, 23, 42, 0.1);
      cursor: pointer;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      z-index: 5;
      transition: all 0.15s ease;
    }

    .rail-nav-btn:hover {
      background: var(--brand-gradient);
      border-color: transparent;
      color: #fff;
    }

    .rail-nav-btn.prev { left: -10px; }
    .rail-nav-btn.next { right: -10px; }

    .category-rail {
      display: flex;
      align-items: flex-start;
      gap: 10px;
      overflow-x: auto;
      -webkit-overflow-scrolling: touch;
      scroll-behavior: smooth;
      padding: 4px 4px 10px;
      width: 100%;
      scrollbar-width: thin;
      scrollbar-color: rgba(0, 0, 0, 0.14) transparent;
    }

    .category-rail::-webkit-scrollbar {
      height: 5px;
    }

    .category-rail::-webkit-scrollbar-thumb {
      background: rgba(0, 0, 0, 0.14);
      border-radius: 999px;
    }

    .cat-icon-btn {
      flex: 0 0 auto;
      width: 86px;
      padding: 6px 4px 8px;
      border-radius: 14px;
      border: none;
      background: transparent;
      display: flex;
      flex-direction: column;
      align-items: center;
      gap: 9px;
      cursor: pointer;
      font-family: inherit;
      transition: transform 0.18s ease;
      position: relative;
    }

    .cat-icon-btn:hover {
      transform: translateY(-2px);
    }

    .cat-icon-box {
      width: 68px;
      height: 68px;
      border-radius: 50%;
      background: #ffffff;
      border: 1.5px solid var(--border);
      box-shadow: 0 2px 10px rgba(15, 23, 42, 0.04);
      display: flex;
      align-items: center;
      justify-content: center;
      position: relative;
      transition: all 0.18s ease;
    }

    .cat-icon-btn:hover .cat-icon-box {
      border-color: var(--slate-300);
      box-shadow: 0 6px 18px rgba(15, 23, 42, 0.08);
    }

    .cat-icon-btn.active .cat-icon-box {
      background: linear-gradient(#ffffff, #ffffff) padding-box, var(--brand-gradient) border-box;
      border: 2.5px solid transparent;
      box-shadow: 0 6px 18px rgba(124, 58, 237, 0.16);
    }

    .cat-icon-box svg {
      width: 38px;
      height: 38px;
      display: block;
    }

    .cat-icon-box img.cat-prod-img {
      width: 46px;
      height: 46px;
      object-fit: contain;
      display: block;
    }

    .breadcrumb-badge img.cat-prod-img {
      width: 16px;
      height: 16px;
      object-fit: contain;
      display: block;
      flex-shrink: 0;
    }

    .cat-all-text {
      font-size: 0.95rem;
      font-weight: 700;
      letter-spacing: 0.03em;
      color: var(--slate-900);
    }

    .cat-icon-btn.active .cat-all-text {
      color: var(--primary);
    }

    .cat-count-pill {
      position: absolute;
      top: -2px;
      right: -2px;
      min-width: 22px;
      height: 20px;
      padding: 0 6px;
      border-radius: 999px;
      background: var(--slate-100);
      color: var(--slate-700);
      border: 2px solid #fff;
      font-size: 0.68rem;
      font-weight: 700;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      box-shadow: 0 1px 4px rgba(15, 23, 42, 0.08);
    }

    .cat-icon-btn.active .cat-count-pill {
      background: var(--brand-gradient);
      color: #fff;
    }

    .cat-icon-label {
      font-size: 0.88rem;
      font-weight: 500;
      color: var(--slate-700);
      text-align: center;
      line-height: 1.28;
      word-break: keep-all;
    }

    .cat-icon-btn.active .cat-icon-label {
      color: var(--slate-900);
      font-weight: 700;
    }

    .filter-controls {
      display: flex;
      align-items: center;
      gap: 8px;
      flex-shrink: 0;
    }

    .select-control {
      height: 38px;
      padding: 0 12px;
      border-radius: 10px;
      border: 1px solid var(--slate-300);
      background: var(--card);
      color: var(--text-main);
      font-family: inherit;
      font-size: 0.92rem;
      font-weight: 500;
      cursor: pointer;
    }

    .select-control:focus {
      outline: none;
      border-color: var(--primary);
    }

    /* Active Filters */
    .active-filters {
      margin-top: 12px;
      padding-top: 12px;
      border-top: 1px dashed var(--border);
      display: flex;
      align-items: center;
      gap: 8px;
      flex-wrap: wrap;
    }

    .active-filters[hidden] {
      display: none;
    }

    .active-tag {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      padding: 5px 12px;
      border-radius: 999px;
      font-size: 0.86rem;
      font-weight: 600;
      background: var(--primary-tint);
      color: var(--primary-dark);
      border: 1px solid rgba(165, 0, 52, 0.18);
    }

    .active-tag button {
      border: none;
      background: none;
      color: inherit;
      cursor: pointer;
      font-size: 0.95rem;
      line-height: 1;
      padding: 0;
    }

    /* Results Header */
    .results-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 14px;
      padding: 0 4px;
      flex-wrap: wrap;
    }

    .results-header[hidden],
    .results-grid[hidden] {
      display: none;
    }

    .results-count {
      font-size: 0.96rem;
      font-weight: 500;
      color: var(--text-main);
    }

    .results-count strong {
      background: var(--brand-gradient);
      -webkit-background-clip: text;
      -webkit-text-fill-color: transparent;
      font-weight: 700;
    }

    .results-hint {
      font-size: 0.8rem;
      color: var(--text-sub);
    }

    /* Results Grid */
    .results-grid {
      display: grid;
      grid-template-columns: repeat(auto-fill, minmax(350px, 1fr));
      gap: 18px;
    }

    .video-card {
      background: var(--card);
      border: 1px solid var(--border);
      border-radius: 16px;
      padding: 18px 20px;
      box-shadow: var(--shadow-soft);
      display: flex;
      flex-direction: column;
      gap: 12px;
      position: relative;
      overflow: hidden;
      transition: transform 0.18s ease, box-shadow 0.18s ease, border-color 0.18s ease;
    }

    .video-card::before {
      content: "";
      position: absolute;
      top: 0;
      left: 0;
      right: 0;
      height: 3px;
      background: var(--brand-gradient);
      opacity: 0;
      transition: opacity 0.18s ease;
    }

    .video-card:hover {
      transform: translateY(-3px);
      border-color: rgba(165, 0, 52, 0.25);
      box-shadow: 0 12px 32px rgba(15, 23, 42, 0.09);
    }

    .video-card:hover::before {
      opacity: 1;
    }

    /* Compact Video Mini-Player Trigger (No text label, pure video feel) */
    .video-mini-player {
      flex: 1;
      height: 38px;
      padding: 0 12px 0 8px;
      border-radius: 10px;
      background: linear-gradient(135deg, #26232d 0%, #3a2433 65%, #4a2334 100%);
      border: 1px solid rgba(255, 255, 255, 0.08);
      display: inline-flex;
      align-items: center;
      gap: 10px;
      text-decoration: none;
      cursor: pointer;
      box-shadow: 0 2px 8px rgba(15, 23, 42, 0.14);
      transition: transform 0.15s ease, box-shadow 0.15s ease, filter 0.15s ease;
    }

    .video-mini-player:hover {
      transform: translateY(-1px);
      box-shadow: 0 5px 14px rgba(107, 83, 168, 0.25);
      filter: brightness(1.08);
    }

    .mini-play-circle {
      width: 24px;
      height: 24px;
      border-radius: 50%;
      background: var(--brand-gradient);
      color: #fff;
      display: inline-flex;
      align-items: center;
      justify-content: center;
      flex-shrink: 0;
      box-shadow: 0 2px 6px rgba(0, 0, 0, 0.25);
      transition: transform 0.15s ease;
    }

    .video-mini-player:hover .mini-play-circle {
      transform: scale(1.1);
    }

    .mini-play-circle svg {
      width: 11px;
      height: 11px;
      margin-left: 1px;
    }

    .mini-timeline {
      flex: 1;
      height: 4px;
      border-radius: 999px;
      background: rgba(255, 255, 255, 0.2);
      position: relative;
      overflow: hidden;
    }

    .mini-timeline-fill {
      position: absolute;
      left: 0;
      top: 0;
      bottom: 0;
      width: 34%;
      border-radius: 999px;
      background: linear-gradient(90deg, #a78bfa, #f43f5e);
      transition: width 0.25s ease;
    }

    .video-mini-player:hover .mini-timeline-fill {
      width: 58%;
    }

    .mini-duration {
      font-size: 0.72rem;
      font-weight: 600;
      color: rgba(255, 255, 255, 0.88);
      font-variant-numeric: tabular-nums;
      flex-shrink: 0;
    }

    .card-top {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 8px;
    }

    .breadcrumb-badge {
      display: inline-flex;
      align-items: center;
      gap: 6px;
      font-size: 0.76rem;
      font-weight: 600;
      color: var(--primary);
      background: var(--primary-tint);
      padding: 4px 10px;
      border-radius: 8px;
    }

    .breadcrumb-badge svg {
      width: 15px;
      height: 15px;
      flex-shrink: 0;
    }

    .meta-right {
      display: inline-flex;
      align-items: center;
      gap: 8px;
      font-size: 0.76rem;
      color: var(--text-sub);
      flex-shrink: 0;
    }

    .duration-pill {
      background: var(--slate-100);
      color: var(--slate-700);
      padding: 2px 8px;
      border-radius: 6px;
      font-weight: 600;
      font-variant-numeric: tabular-nums;
    }

    .card-title {
      margin: 0;
      font-size: 1.03rem;
      font-weight: 700;
      line-height: 1.45;
      letter-spacing: -0.015em;
      color: var(--slate-900);
      overflow-wrap: anywhere;
    }

    .card-models {
      display: flex;
      flex-wrap: wrap;
      gap: 5px;
      align-items: center;
    }

    .model-chip {
      font-family: inherit;
      font-size: 0.74rem;
      font-weight: 600;
      padding: 3px 8px;
      border-radius: 6px;
      background: var(--slate-100);
      color: var(--slate-700);
      border: 1px solid var(--border);
      cursor: pointer;
      transition: all 0.12s ease;
    }

    .model-chip:hover {
      background: var(--primary-tint);
      border-color: rgba(165, 0, 52, 0.25);
      color: var(--primary);
    }

    .model-more-btn {
      font-family: inherit;
      font-size: 0.74rem;
      font-weight: 600;
      color: var(--primary);
      background: none;
      border: none;
      padding: 3px 6px;
      cursor: pointer;
    }

    .model-more-btn:hover {
      text-decoration: underline;
    }

    .card-tags {
      display: flex;
      flex-wrap: wrap;
      gap: 5px;
    }

    .tag-chip {
      font-family: inherit;
      font-size: 0.73rem;
      color: var(--text-sub);
      background: var(--slate-50);
      border: 1px solid var(--border);
      padding: 2px 8px;
      border-radius: 999px;
      cursor: pointer;
      transition: all 0.12s ease;
    }

    .tag-chip:hover {
      color: var(--primary);
      border-color: rgba(165, 0, 52, 0.25);
      background: var(--primary-tint);
    }

    .card-actions {
      margin-top: auto;
      padding-top: 12px;
      border-top: 1px solid var(--border);
      display: flex;
      align-items: center;
      gap: 8px;
    }

    .card-actions .btn-secondary {
      height: 38px;
      padding: 0 12px;
      font-size: 0.81rem;
      border-radius: 10px;
    }

    /* Buttons */
    .btn-primary {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      gap: 6px;
      height: 36px;
      padding: 0 15px;
      border-radius: 10px;
      border: none;
      background: var(--brand-gradient);
      color: #fff;
      font-family: inherit;
      font-size: 0.83rem;
      font-weight: 600;
      text-decoration: none;
      cursor: pointer;
      box-shadow: 0 2px 6px rgba(107, 83, 168, 0.16);
      transition: all 0.15s ease;
    }

    .btn-primary:hover {
      background: var(--brand-gradient-hover);
      box-shadow: 0 4px 10px rgba(107, 83, 168, 0.24);
    }

    .btn-secondary {
      display: inline-flex;
      align-items: center;
      justify-content: center;
      height: 38px;
      padding: 0 13px;
      border-radius: 10px;
      border: 1px solid var(--slate-300);
      background: var(--card);
      color: var(--slate-700);
      font-family: inherit;
      font-size: 0.82rem;
      font-weight: 500;
      cursor: pointer;
      transition: background-color 0.15s ease;
    }

    .btn-secondary:hover {
      background: var(--slate-100);
    }

    .btn-ghost {
      height: 34px;
      padding: 0 13px;
      border-radius: 9px;
      border: 1px solid var(--border);
      background: transparent;
      color: var(--text-sub);
      font-family: inherit;
      font-size: 0.82rem;
      font-weight: 500;
      white-space: nowrap;
      flex-shrink: 0;
      cursor: pointer;
    }

    .btn-ghost:hover {
      background: var(--slate-100);
      color: var(--text-main);
    }

    .card-actions .btn-primary {
      flex: 1;
    }

    /* Empty State */
    .empty-state {
      padding: 60px 24px;
      text-align: center;
    }

    .empty-state[hidden] {
      display: none;
    }

    .empty-icon {
      width: 54px;
      height: 54px;
      margin: 0 auto 14px;
      color: var(--text-sub);
    }

    .empty-state h2 {
      margin: 0 0 6px;
      font-size: 1.1rem;
    }

    .empty-state p {
      margin: 0 0 18px;
      font-size: 0.9rem;
      color: var(--text-sub);
    }

    /* Modal */
    .modal-backdrop {
      position: fixed;
      inset: 0;
      background: rgba(15, 23, 42, 0.48);
      backdrop-filter: blur(4px);
      display: flex;
      align-items: center;
      justify-content: center;
      padding: 20px;
      z-index: 100;
    }

    .modal-backdrop[hidden] {
      display: none;
    }

    .modal-card {
      width: 100%;
      max-width: 650px;
      max-height: 85vh;
      overflow-y: auto;
      background: var(--card);
      border-radius: 20px;
      padding: 24px 26px;
      box-shadow: 0 24px 64px rgba(15, 23, 42, 0.24);
    }

    .modal-header {
      display: flex;
      align-items: center;
      justify-content: space-between;
      gap: 12px;
      margin-bottom: 10px;
    }

    .modal-close {
      width: 34px;
      height: 34px;
      border: none;
      border-radius: 10px;
      background: var(--slate-100);
      color: var(--text-main);
      font-size: 1.25rem;
      cursor: pointer;
    }

    .modal-title {
      margin: 0 0 8px;
      font-size: 1.2rem;
      line-height: 1.4;
    }

    .modal-meta {
      display: flex;
      gap: 14px;
      font-size: 0.84rem;
      color: var(--text-sub);
      margin-bottom: 18px;
      flex-wrap: wrap;
    }

    .modal-section {
      margin-bottom: 18px;
    }

    .modal-section[hidden] {
      display: none;
    }

    .modal-section h3 {
      margin: 0 0 8px;
      font-size: 0.86rem;
      color: var(--slate-700);
    }

    .modal-chip-list {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
    }

    .modal-actions {
      display: flex;
      justify-content: flex-end;
      gap: 10px;
      padding-top: 14px;
      border-top: 1px solid var(--border);
    }

    /* Toast */
    .toast {
      position: fixed;
      bottom: 24px;
      left: 50%;
      transform: translateX(-50%);
      background: var(--slate-900);
      color: #fff;
      padding: 10px 18px;
      border-radius: 999px;
      font-size: 0.85rem;
      font-weight: 500;
      box-shadow: 0 10px 24px rgba(15, 23, 42, 0.25);
      z-index: 120;
    }

    .toast[hidden] {
      display: none;
    }

    /* Galaxy Z Fold 6 Unfolded (Main Display ~640-900px) */
    @media (max-width: 900px) {
      .rail-nav-btn {
        display: none;
      }
      .results-grid {
        grid-template-columns: repeat(2, minmax(0, 1fr));
        gap: 14px;
      }
    }

    @media (max-width: 680px) {
      .search-grid {
        grid-template-columns: 1fr;
      }
      .results-grid {
        grid-template-columns: 1fr;
      }
      .header-inner {
        flex-wrap: wrap;
        gap: 10px;
      }
      .filter-controls {
        width: 100%;
        display: grid;
        grid-template-columns: auto 1fr 1fr;
        gap: 8px;
      }
      .select-control {
        width: 100%;
        min-width: 0;
      }
    }

    /* Galaxy Z Fold 6 Cover Display (~344-420px) */
    @media (max-width: 480px) {
      .container {
        padding: 0 12px;
      }
      .header-inner {
        padding-top: 10px;
        padding-bottom: 10px;
      }
      .brand-logo {
        width: 34px;
        height: 34px;
        border-radius: 10px;
      }
      .brand-title {
        font-size: 1.06rem;
      }
      .header-meta {
        width: 100%;
        justify-content: space-between;
      }
      .search-panel {
        padding: 15px 14px;
        border-radius: 16px;
      }
      .search-input {
        font-size: 16px;
        height: 44px;
      }
      .cat-icon-btn {
        width: 74px;
        gap: 6px;
      }
      .cat-icon-box {
        width: 56px;
        height: 56px;
      }
      .cat-icon-box img.cat-prod-img {
        width: 38px;
        height: 38px;
      }
      .cat-icon-label {
        font-size: 0.82rem;
      }
      .video-card {
        padding: 15px 14px;
      }
    }
  </style>
</head>
<body>
  <header class="app-header">
    <div class="container header-inner">
      <div class="brand">
        <div class="brand-logo" aria-hidden="true">
          <svg viewBox="0 0 24 24" fill="currentColor">
            <path d="M8 5.14v14l11-7-11-7z"/>
          </svg>
        </div>
        <div>
          <h1 class="brand-title">배움마당 영상 검색</h1>
        </div>
      </div>
      <div class="header-meta">
        <button type="button" class="sync-badge" id="syncStatusBtn" title="구글 시트 연동 상태 (클릭하여 재동기화)">
          <span class="sync-dot" aria-hidden="true"></span>
          <span id="syncStatusText">내장 데이터</span>
        </button>
        <span class="total-badge" id="totalCountBadge">전체 0건</span>
        <button type="button" class="btn-ghost" id="resetAllBtn" title="모든 검색 조건 초기화">초기화</button>
      </div>
    </div>
  </header>

  <main class="container main-content">
    <section class="search-panel card" aria-label="영상 검색">
      <div class="search-grid">
        <!-- Model Search -->
        <div class="search-field-wrap">
          <div class="label-row">
            <label for="modelSearchInput" class="field-label">
              <span class="label-dot"></span>
              모델명 전용 검색
            </label>
          </div>
          <div class="autocomplete-box">
            <div class="input-wrapper">
              <svg class="input-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true">
                <rect x="3" y="4" width="18" height="14" rx="2"></rect>
                <path d="M8 21h8M12 18v3"></path>
              </svg>
              <input
                type="text"
                id="modelSearchInput"
                class="search-input"
                placeholder="모델코드 일부 입력 (예: M7, FX25, QNED, WD72)"
                autocomplete="off"
                aria-autocomplete="list"
                aria-controls="modelSuggestions"
                aria-expanded="false"
              />
              <button type="button" class="clear-btn" id="clearModelBtn" aria-label="모델 검색어 지우기" hidden>&times;</button>
            </div>
            <ul class="suggestions-list" id="modelSuggestions" role="listbox" hidden></ul>
          </div>
        </div>

        <!-- General Search -->
        <div class="search-field-wrap">
          <div class="label-row">
            <label for="generalSearchInput" class="field-label">
              <span class="label-dot secondary"></span>
              제품군 · 세부제품 · 제목 · 태그 검색
            </label>
            <div class="scope-pills" role="group" aria-label="통합 검색 범위">
              <button type="button" class="scope-pill active" data-scope="all">전체</button>
              <button type="button" class="scope-pill" data-scope="title">제목</button>
              <button type="button" class="scope-pill" data-scope="tags">태그</button>
              <button type="button" class="scope-pill" data-scope="category">제품군/세부</button>
            </div>
          </div>
          <div class="autocomplete-box">
            <div class="input-wrapper">
              <svg class="input-icon" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" aria-hidden="true">
                <circle cx="11" cy="11" r="8"></circle>
                <path d="m21 21-4.35-4.35"></path>
              </svg>
              <input
                type="text"
                id="generalSearchInput"
                class="search-input"
                placeholder="키워드 일부 입력 (예: 분해, 사운드바, #PCB, 제습기)"
                autocomplete="off"
                aria-autocomplete="list"
                aria-controls="generalSuggestions"
                aria-expanded="false"
              />
              <button type="button" class="clear-btn" id="clearGeneralBtn" aria-label="키워드 지우기" hidden>&times;</button>
            </div>
            <ul class="suggestions-list" id="generalSuggestions" role="listbox" hidden></ul>
          </div>
        </div>
      </div>

      <!-- Product Icon Rail -->
      <div class="category-rail-section">
        <div class="rail-header">
          <div class="rail-title">
            제품군 선택
            <span>아이콘을 클릭해 제품군별로 모아보세요</span>
          </div>
          <div class="filter-controls">
            <select id="workTypeSelect" class="select-control" aria-label="작업 구분 선택">
              <option value="">전체</option>
              <option value="disassembly">분해</option>
              <option value="assembly">조립</option>
              <option value="etc">기타</option>
            </select>
            <select id="subCategorySelect" class="select-control" aria-label="세부제품 선택">
              <option value="">세부제품 전체</option>
            </select>
            <select id="sortSelect" class="select-control" aria-label="정렬 기준">
              <option value="newest">최신 업로드순</option>
              <option value="oldest">오래된순</option>
              <option value="title">제목순</option>
              <option value="duration">영상 길이순</option>
            </select>
          </div>
        </div>

        <div class="rail-wrapper">
          <button type="button" class="rail-nav-btn prev" id="railPrevBtn" aria-label="이전 제품군">&#8249;</button>
          <div class="category-rail" id="categoryRail" role="tablist" aria-label="제품군 아이콘 목록"></div>
          <button type="button" class="rail-nav-btn next" id="railNextBtn" aria-label="다음 제품군">&#8250;</button>
        </div>
      </div>

      <!-- Active Filters -->
      <div class="active-filters" id="activeFilters" hidden></div>
    </section>

    <section class="results-header" id="resultsHeader" hidden>
      <div class="results-count" id="resultsCount">검색 결과 <strong>0</strong>건</div>
      <div class="results-hint">하단 플레이어 바를 클릭하면 새 창에서 배움마당 영상이 열립니다.</div>
    </section>

    <section class="results-grid" id="resultsGrid" aria-live="polite" hidden></section>

    <section class="empty-state card" id="emptyState" hidden>
      <div class="empty-icon" aria-hidden="true">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.6">
          <circle cx="11" cy="11" r="8"></circle>
          <path d="m21 21-4.35-4.35"></path>
          <path d="M8 11h6"></path>
        </svg>
      </div>
      <h2>일치하는 영상이 없습니다</h2>
      <p>모델명 철자를 확인하거나 다른 제품군, 태그로 검색해 보세요.</p>
      <button type="button" class="btn-primary" id="emptyResetBtn">검색 조건 초기화</button>
    </section>
  </main>

  <!-- Detail Modal -->
  <div class="modal-backdrop" id="detailModal" role="dialog" aria-modal="true" aria-labelledby="modalTitle" hidden>
    <div class="modal-card">
      <div class="modal-header">
        <div class="modal-badges" id="modalBadges"></div>
        <button type="button" class="modal-close" id="modalCloseBtn" aria-label="닫기">&times;</button>
      </div>
      <h2 class="modal-title" id="modalTitle"></h2>
      <div class="modal-meta" id="modalMeta"></div>

      <div class="modal-section">
        <h3>적용 모델코드 (<span id="modalModelCount">0</span>)</h3>
        <div class="modal-chip-list" id="modalModels"></div>
      </div>

      <div class="modal-section" id="modalTagsSection">
        <h3>관련 태그</h3>
        <div class="modal-chip-list" id="modalTags"></div>
      </div>

      <div class="modal-actions">
        <button type="button" class="btn-primary" id="modalWatchBtn">영상 보러가기</button>
      </div>
    </div>
  </div>

  <div class="toast" id="toast" role="status" aria-live="polite" hidden></div>

  <script>
    window.LEARNING_DATA = __LEARNING_DATA__;
    window.PRODUCT_IMAGES = __PRODUCT_IMAGES__;
    window.GAS_WEBAPP_URL = __GAS_WEBAPP_URL__;
  </script>
  <script>
    (function () {
      const BASE_DATA = Array.isArray(window.LEARNING_DATA) ? window.LEARNING_DATA : [];
      const GAS_WEBAPP_URL = (window.GAS_WEBAPP_URL || "").trim();
      const SHEET_ID = "17YIrkX4XhpRGWv6t0XRl0hf_WID5x1qGeVmwsC-MQRQ";
      const SHEET_CACHE_KEY = `learningnet_sheet_cache_v1_${SHEET_ID}`;
      const SHEET_GVIZ_BASE = `https://docs.google.com/spreadsheets/d/${SHEET_ID}/gviz/tq`;
      // 구글 시트 Apps Script 웹 앱 배포 URL(.../exec)을 입력하면 조회/검색 이력이 시트에 자동 저장된다
      const LOG_WEBAPP_URL = "https://script.google.com/macros/s/AKfycbxMb9HPwSFVlCdE03VuVKeN1jndSN3W60iaWx1pjEwCneX9M44rTDFKHqTvXEqKCMSmAQ/exec";
      const LOG_RETRY_QUEUE_KEY = `learningnet_log_queue_v1_${SHEET_ID}`;

      // 기존 내장 데이터와 URL 난독화 규칙(XOR 7)을 일치시켜 재생 기능을 그대로 유지한다
      function encodeToken(rawUrl) {
        if (!rawUrl) return "";
        return Array.from(rawUrl, (ch) => String.fromCharCode(ch.charCodeAt(0) ^ 7)).join("");
      }

      function parseModels(rawValue) {
        if (rawValue === null || rawValue === undefined) return [];
        const parts = String(rawValue).replace(/\r/g, "\n").split(/[,\n]+/);
        const seen = new Set();
        const result = [];
        parts.forEach((part) => {
          const cleaned = part.trim();
          if (cleaned && !seen.has(cleaned)) {
            seen.add(cleaned);
            result.push(cleaned);
          }
        });
        return result;
      }

      function parseTags(rawValue) {
        if (rawValue === null || rawValue === undefined) return [];
        const parts = String(rawValue).split("#");
        const seen = new Set();
        const result = [];
        parts.forEach((part) => {
          const cleaned = part.trim();
          if (cleaned && !seen.has(cleaned)) {
            seen.add(cleaned);
            result.push(cleaned);
          }
        });
        return result;
      }

      function formatSheetDate(cell) {
        if (!cell) return "";
        if (cell.f) return String(cell.f).trim().slice(0, 10);
        const val = cell.v;
        if (val === null || val === undefined) return "";
        const str = String(val).trim();
        const match = str.match(/^Date\((\d+),(\d+),(\d+)/);
        if (match) {
          const y = match[1];
          const m = String(Number(match[2]) + 1).padStart(2, "0");
          const d = String(Number(match[3])).padStart(2, "0");
          return `${y}-${m}-${d}`;
        }
        return str.slice(0, 10);
      }

      function parseSheetTable(table) {
        const rows = table && Array.isArray(table.rows) ? table.rows : [];
        const items = [];
        rows.forEach((row, idx) => {
          const cells = row && Array.isArray(row.c) ? row.c : [];
          const getText = (i) => (cells[i] && cells[i].v !== null && cells[i].v !== undefined ? String(cells[i].v).trim() : "");
          const title = getText(2);
          if (!title) return;

          const durCell = cells[5];
          const durationSec = durCell && typeof durCell.v === "number" && !Number.isNaN(durCell.v)
            ? Math.round(durCell.v)
            : null;
          const rawUrl = getText(3);
          const id = getText(8) || String(idx + 1);

          items.push({
            id,
            category: getText(0),
            subCategory: getText(1),
            title,
            token: encodeToken(rawUrl),
            uploadDate: formatSheetDate(cells[4]),
            durationSec,
            models: parseModels(getText(6)),
            tags: parseTags(getText(7)),
            subCategoryCode: getText(10),
          });
        });
        return items;
      }

      // 동일 콘텐츠ID가 다른 제품군/세부제품에 중복 등록된 경우에도 누락 없이 병합하기 위해 복합 키를 사용한다
      function makeMergeKey(item, occurrenceMap) {
        const baseKey = `${item.id}::${item.category || ""}::${item.subCategory || ""}`;
        const count = (occurrenceMap.get(baseKey) || 0) + 1;
        occurrenceMap.set(baseKey, count);
        return `${baseKey}::${count}`;
      }

      // 내장 데이터를 기본으로 보존하면서, 시트에 있는 동일 항목은 최신 내용으로 덮어쓰고 신규 항목은 추가한다
      function mergeLearningData(baseItems, sheetItems) {
        if (!Array.isArray(sheetItems) || sheetItems.length === 0) return baseItems.slice();
        const mergedMap = new Map();
        const baseOcc = new Map();
        baseItems.forEach((item) => {
          if (item && item.id) mergedMap.set(makeMergeKey(item, baseOcc), item);
        });
        const sheetOcc = new Map();
        sheetItems.forEach((item) => {
          if (item && item.id) mergedMap.set(makeMergeKey(item, sheetOcc), item);
        });
        return Array.from(mergedMap.values());
      }

      function readSheetCache() {
        try {
          const raw = localStorage.getItem(SHEET_CACHE_KEY);
          if (!raw) return [];
          const parsed = JSON.parse(raw);
          return Array.isArray(parsed) ? parsed : [];
        } catch (err) {
          console.warn("로컬 시트 캐시를 읽지 못했습니다:", err);
          return [];
        }
      }

      function writeSheetCache(items) {
        try {
          localStorage.setItem(SHEET_CACHE_KEY, JSON.stringify(items));
        } catch (err) {
          console.warn("로컬 시트 캐시를 저장하지 못했습니다:", err);
        }
      }

      // 초기 0ms 렌더링을 위해 내장 데이터 + 직전 캐시를 즉시 병합한다
      let DATA = mergeLearningData(BASE_DATA, readSheetCache());

      // Product SVG Illustrations (Clean product-style vector icons)
      const PRODUCT_ICONS = {
        "": `<span class="cat-all-text">ALL</span>`,
        "정수기": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="13" y="6" width="22" height="36" rx="4" fill="#f8fafc" stroke="#334155" stroke-width="2"/>
          <rect x="16" y="9" width="16" height="10" rx="2" fill="#1e293b"/>
          <circle cx="24" cy="14" r="2" fill="#38bdf8"/>
          <path d="M24 22v6" stroke="#334155" stroke-width="2.5" stroke-linecap="round"/>
          <path d="M24 30c-1.5 2-2 3.2-2 4.2a2 2 0 1 0 4 0c0-1-.5-2.2-2-4.2Z" fill="#0ea5e9"/>
          <rect x="16" y="38" width="16" height="2" rx="1" fill="#94a3b8"/>
        </svg>`,
        "세탁기": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="10" y="6" width="28" height="36" rx="4" fill="#334155" stroke="#1e293b" stroke-width="2"/>
          <rect x="14" y="10" width="20" height="4" rx="1.5" fill="#64748b"/>
          <circle cx="31" cy="12" r="1.5" fill="#a50034"/>
          <circle cx="24" cy="27" r="9.5" fill="#0f172a" stroke="#cbd5e1" stroke-width="2.5"/>
          <circle cx="24" cy="27" r="5" fill="#38bdf8" fill-opacity="0.25" stroke="#94a3b8" stroke-width="1.2"/>
        </svg>`,
        "김치냉장고": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="12" y="5" width="24" height="38" rx="3" fill="#e2e8f0" stroke="#334155" stroke-width="2"/>
          <line x1="24" y1="5" x2="24" y2="23" stroke="#475569" stroke-width="1.6"/>
          <line x1="12" y1="23" x2="36" y2="23" stroke="#475569" stroke-width="1.8"/>
          <line x1="12" y1="33" x2="36" y2="33" stroke="#475569" stroke-width="1.8"/>
          <rect x="15" y="26" width="18" height="2" rx="1" fill="#64748b"/>
          <rect x="15" y="36" width="18" height="2" rx="1" fill="#64748b"/>
          <rect x="27" y="11" width="5" height="3" rx="1" fill="#1e293b"/>
        </svg>`,
        "냉장고": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="11" y="5" width="26" height="38" rx="3.5" fill="#f8fafc" stroke="#334155" stroke-width="2"/>
          <line x1="24" y1="5" x2="24" y2="43" stroke="#475569" stroke-width="1.6"/>
          <line x1="11" y1="27" x2="37" y2="27" stroke="#475569" stroke-width="1.6"/>
          <rect x="26" y="8" width="9" height="16" rx="1.5" fill="#1e293b"/>
          <rect x="27.5" y="10" width="6" height="12" rx="1" fill="#38bdf8" fill-opacity="0.18"/>
        </svg>`,
        "공기청정기": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="15" y="18" width="18" height="24" rx="4" fill="#cbd5e1" stroke="#334155" stroke-width="2"/>
          <circle cx="24" cy="13" r="6" fill="#f8fafc" stroke="#334155" stroke-width="2"/>
          <circle cx="24" cy="13" r="3" fill="#1e293b"/>
          <line x1="19" y1="25" x2="29" y2="25" stroke="#64748b" stroke-width="1.5" stroke-linecap="round"/>
          <line x1="19" y1="30" x2="29" y2="30" stroke="#64748b" stroke-width="1.5" stroke-linecap="round"/>
          <line x1="19" y1="35" x2="29" y2="35" stroke="#64748b" stroke-width="1.5" stroke-linecap="round"/>
        </svg>`,
        "제습/가습기": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="15" y="8" width="18" height="34" rx="8" fill="#f1f5f9" stroke="#334155" stroke-width="2"/>
          <rect x="17" y="10" width="14" height="5" rx="2" fill="#d97706" fill-opacity="0.35"/>
          <circle cx="24" cy="24" r="3.5" fill="#38bdf8" fill-opacity="0.5" stroke="#0284c7" stroke-width="1.5"/>
          <path d="M24 31v5" stroke="#64748b" stroke-width="2" stroke-linecap="round"/>
        </svg>`,
        "TV": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="6" y="10" width="36" height="23" rx="2.5" fill="#1e293b" stroke="#0f172a" stroke-width="2"/>
          <rect x="8.5" y="12.5" width="31" height="18" rx="1.5" fill="url(#tvGrad)"/>
          <path d="M18 33l-2 5M30 33l2 5M14 38h20" stroke="#475569" stroke-width="2" stroke-linecap="round"/>
          <defs>
            <linearGradient id="tvGrad" x1="8" y1="12" x2="39" y2="30" gradientUnits="userSpaceOnUse">
              <stop stop-color="#a50034"/>
              <stop offset="0.55" stop-color="#3b82f6"/>
              <stop offset="1" stop-color="#06b6d4"/>
            </linearGradient>
          </defs>
        </svg>`,
        "모니터": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="7" y="9" width="34" height="22" rx="2.5" fill="#0f172a" stroke="#334155" stroke-width="2"/>
          <rect x="9.5" y="11.5" width="29" height="17" rx="1" fill="#38bdf8" fill-opacity="0.22"/>
          <path d="M24 31v7M17 38h14" stroke="#475569" stroke-width="2.2" stroke-linecap="round"/>
        </svg>`,
        "식기세척기": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="10" y="7" width="28" height="34" rx="3" fill="#e2e8f0" stroke="#334155" stroke-width="2"/>
          <rect x="13" y="10" width="22" height="4" rx="1" fill="#1e293b"/>
          <path d="M10 21l28-3v20a2 2 0 0 1-2 2H12a2 2 0 0 1-2-2V21Z" fill="#f8fafc" stroke="#475569" stroke-width="1.8"/>
          <circle cx="24" cy="30" r="4" stroke="#38bdf8" stroke-width="1.6"/>
        </svg>`,
        "전기레인지": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="7" y="13" width="34" height="24" rx="3" fill="#1e293b" stroke="#0f172a" stroke-width="2"/>
          <circle cx="17" cy="23" r="5" stroke="#a50034" stroke-width="1.8"/>
          <circle cx="31" cy="23" r="4" stroke="#f87171" stroke-width="1.6"/>
          <circle cx="24" cy="32" r="1.5" fill="#94a3b8"/>
        </svg>`,
        "광파오븐/전자레인지": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="7" y="11" width="34" height="26" rx="3" fill="#f1f5f9" stroke="#334155" stroke-width="2"/>
          <rect x="11" y="15" width="20" height="18" rx="2" fill="#1e293b"/>
          <rect x="14" y="18" width="14" height="12" rx="1" fill="#fbbf24" fill-opacity="0.25"/>
          <circle cx="36" cy="19" r="2" fill="#475569"/>
          <circle cx="36" cy="26" r="2" fill="#a50034"/>
        </svg>`,
        "AV": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="6" y="17" width="36" height="12" rx="4" fill="#1e293b" stroke="#0f172a" stroke-width="2"/>
          <circle cx="14" cy="23" r="3" fill="#475569"/>
          <circle cx="24" cy="23" r="3" fill="#a50034"/>
          <circle cx="34" cy="23" r="3" fill="#475569"/>
          <path d="M16 12c4-3 12-3 16 0" stroke="#a50034" stroke-width="2" stroke-linecap="round"/>
        </svg>`,
        "스타일러": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="14" y="5" width="20" height="38" rx="3" fill="#334155" stroke="#1e293b" stroke-width="2"/>
          <rect x="17" y="8" width="14" height="32" rx="1.5" fill="#475569"/>
          <path d="M24 14l-4 3h8l-4-3Z" stroke="#e2e8f0" stroke-width="1.5" stroke-linejoin="round"/>
          <line x1="24" y1="12" x2="24" y2="14" stroke="#e2e8f0" stroke-width="1.5"/>
          <circle cx="28" cy="26" r="1.5" fill="#38bdf8"/>
        </svg>`,
        "에어컨": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="16" y="6" width="16" height="36" rx="5" fill="#f8fafc" stroke="#334155" stroke-width="2"/>
          <circle cx="24" cy="15" r="4.5" fill="#e2e8f0" stroke="#475569" stroke-width="1.6"/>
          <circle cx="24" cy="26" r="4.5" fill="#e2e8f0" stroke="#475569" stroke-width="1.6"/>
          <path d="M35 16c2 2 2 5 0 7M38 14c3 3 3 8 0 11" stroke="#38bdf8" stroke-width="1.8" stroke-linecap="round"/>
        </svg>`,
        "시스템 에어컨": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="8" y="10" width="32" height="28" rx="4" fill="#f8fafc" stroke="#334155" stroke-width="2"/>
          <rect x="15" y="17" width="18" height="14" rx="2" fill="#e2e8f0" stroke="#64748b" stroke-width="1.5"/>
          <line x1="13" y1="13" x2="35" y2="13" stroke="#38bdf8" stroke-width="2" stroke-linecap="round"/>
          <line x1="13" y1="35" x2="35" y2="35" stroke="#38bdf8" stroke-width="2" stroke-linecap="round"/>
        </svg>`,
        "청소기": `<svg viewBox="0 0 48 48" fill="none">
          <path d="M18 8l8 24" stroke="#334155" stroke-width="3" stroke-linecap="round"/>
          <rect x="14" y="8" width="9" height="12" rx="3" transform="rotate(-18 14 8)" fill="#a50034"/>
          <rect x="18" y="34" width="18" height="6" rx="2.5" fill="#1e293b"/>
          <circle cx="22" cy="37" r="1.5" fill="#94a3b8"/>
        </svg>`,
        "프로젝터": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="9" y="16" width="30" height="16" rx="4" fill="#f1f5f9" stroke="#334155" stroke-width="2"/>
          <circle cx="30" cy="24" r="5" fill="#1e293b" stroke="#475569" stroke-width="1.8"/>
          <circle cx="30" cy="24" r="2" fill="#38bdf8"/>
          <line x1="14" y1="22" x2="20" y2="22" stroke="#64748b" stroke-width="2" stroke-linecap="round"/>
          <line x1="14" y1="26" x2="20" y2="26" stroke="#64748b" stroke-width="2" stroke-linecap="round"/>
        </svg>`,
        "안마의자": `<svg viewBox="0 0 48 48" fill="none">
          <path d="M15 11c0-2.5 2-4 5-4h8c3 0 5 1.5 5 4v14l5 6v6a3 3 0 0 1-3 3H14a3 3 0 0 1-3-3v-7l4-5V11Z" fill="#cbd5e1" stroke="#334155" stroke-width="2" stroke-linejoin="round"/>
          <path d="M19 14h10v9H19z" fill="#475569" rx="2"/>
        </svg>`,
        "식물생활가전": `<svg viewBox="0 0 48 48" fill="none">
          <rect x="12" y="10" width="24" height="28" rx="3" fill="#f8fafc" stroke="#334155" stroke-width="2"/>
          <path d="M24 31V21" stroke="#10b981" stroke-width="2" stroke-linecap="round"/>
          <path d="M24 23c0-4 4-6 6-6 0 4-2 6-6 6ZM24 25c0-4-4-6-6-6 0 4 2 6 6 6Z" fill="#10b981"/>
          <rect x="15" y="31" width="18" height="4" rx="1" fill="#334155"/>
        </svg>`
      };

      const FALLBACK_ICON = `<svg viewBox="0 0 48 48" fill="none">
        <rect x="8" y="8" width="14" height="14" rx="4" fill="#a50034" fill-opacity="0.14" stroke="#a50034" stroke-width="2"/>
        <rect x="26" y="8" width="14" height="14" rx="4" fill="#f1f5f9" stroke="#475569" stroke-width="2"/>
        <rect x="8" y="26" width="14" height="14" rx="4" fill="#f1f5f9" stroke="#475569" stroke-width="2"/>
        <rect x="26" y="26" width="14" height="14" rx="4" fill="#f1f5f9" stroke="#475569" stroke-width="2"/>
      </svg>`;
      const PRODUCT_IMAGES = window.PRODUCT_IMAGES || {};

      function getCategoryIcon(category) {
        if (!category) return PRODUCT_ICONS[""];
        if (PRODUCT_IMAGES[category]) {
          return `<img class="cat-prod-img" src="${PRODUCT_IMAGES[category]}" alt="" loading="lazy" />`;
        }
        const compact = category.replace(/\s+/g, "");
        if (PRODUCT_IMAGES[compact]) {
          return `<img class="cat-prod-img" src="${PRODUCT_IMAGES[compact]}" alt="" loading="lazy" />`;
        }
        return PRODUCT_ICONS[category] || PRODUCT_ICONS[compact] || FALLBACK_ICON;
      }

      const state = {
        modelQuery: "",
        generalQuery: "",
        scope: "all",
        category: null, // null = initial state (not yet selected), "" = ALL selected
        workType: "",
        subCategory: "",
        sort: "newest",
      };

      const el = {
        syncStatusBtn: document.getElementById("syncStatusBtn"),
        syncStatusText: document.getElementById("syncStatusText"),
        totalCountBadge: document.getElementById("totalCountBadge"),
        resetAllBtn: document.getElementById("resetAllBtn"),
        emptyResetBtn: document.getElementById("emptyResetBtn"),
        modelInput: document.getElementById("modelSearchInput"),
        clearModelBtn: document.getElementById("clearModelBtn"),
        modelSuggestions: document.getElementById("modelSuggestions"),
        generalInput: document.getElementById("generalSearchInput"),
        clearGeneralBtn: document.getElementById("clearGeneralBtn"),
        generalSuggestions: document.getElementById("generalSuggestions"),
        scopePills: document.querySelectorAll(".scope-pill"),
        categoryRail: document.getElementById("categoryRail"),
        railPrevBtn: document.getElementById("railPrevBtn"),
        railNextBtn: document.getElementById("railNextBtn"),
        workTypeSelect: document.getElementById("workTypeSelect"),
        subCategorySelect: document.getElementById("subCategorySelect"),
        sortSelect: document.getElementById("sortSelect"),
        activeFilters: document.getElementById("activeFilters"),
        resultsHeader: document.getElementById("resultsHeader"),
        resultsCount: document.getElementById("resultsCount"),
        resultsGrid: document.getElementById("resultsGrid"),
        emptyState: document.getElementById("emptyState"),
        detailModal: document.getElementById("detailModal"),
        modalCloseBtn: document.getElementById("modalCloseBtn"),
        modalBadges: document.getElementById("modalBadges"),
        modalTitle: document.getElementById("modalTitle"),
        modalMeta: document.getElementById("modalMeta"),
        modalModelCount: document.getElementById("modalModelCount"),
        modalModels: document.getElementById("modalModels"),
        modalTagsSection: document.getElementById("modalTagsSection"),
        modalTags: document.getElementById("modalTags"),
        modalWatchBtn: document.getElementById("modalWatchBtn"),
        toast: document.getElementById("toast"),
      };

      // Precompute indexes
      let uniqueModels = [];
      let uniqueCategories = [];
      let uniqueSubCategories = [];
      let uniqueTags = [];

      // 시트 동기화로 DATA가 갱신될 때 자동완성·카테고리 집계를 즉시 재계산한다
      function rebuildIndexes() {
        const modelCountMap = new Map();
        const categoryCountMap = new Map();
        const subCategoryCountMap = new Map();
        const tagCountMap = new Map();

        DATA.forEach((item) => {
          if (item.category) {
            categoryCountMap.set(item.category, (categoryCountMap.get(item.category) || 0) + 1);
          }
          if (item.subCategory) {
            subCategoryCountMap.set(item.subCategory, (subCategoryCountMap.get(item.subCategory) || 0) + 1);
          }
          const seenModels = new Set();
          item.models.forEach((m) => {
            if (!seenModels.has(m)) {
              seenModels.add(m);
              modelCountMap.set(m, (modelCountMap.get(m) || 0) + 1);
            }
          });
          const seenTags = new Set();
          item.tags.forEach((t) => {
            if (!seenTags.has(t)) {
              seenTags.add(t);
              tagCountMap.set(t, (tagCountMap.get(t) || 0) + 1);
            }
          });
        });

        uniqueModels = Array.from(modelCountMap.entries())
          .map(([value, count]) => ({ value, count }))
          .sort((a, b) => a.value.localeCompare(b.value, "ko"));

        uniqueCategories = Array.from(categoryCountMap.entries())
          .sort((a, b) => a[0].localeCompare(b[0], "ko"));

        uniqueSubCategories = Array.from(subCategoryCountMap.entries())
          .map(([value, count]) => ({ value, count }))
          .sort((a, b) => a.value.localeCompare(b.value, "ko"));

        uniqueTags = Array.from(tagCountMap.entries())
          .map(([value, count]) => ({ value, count }))
          .sort((a, b) => b.count - a.count || a.value.localeCompare(b.value, "ko"));
      }

      rebuildIndexes();

      function escapeHtml(str) {
        return String(str)
          .replace(/&/g, "&amp;")
          .replace(/</g, "&lt;")
          .replace(/>/g, "&gt;")
          .replace(/"/g, "&quot;")
          .replace(/'/g, "&#39;");
      }

      function highlightText(text, query) {
        const safeText = escapeHtml(text);
        const cleanQuery = query.trim().replace(/^#/, "");
        if (!cleanQuery) return safeText;
        // Skip highlighting when the query matches nearly the entire title to avoid visual clutter
        if (cleanQuery.length >= text.trim().length * 0.85 && text.toLowerCase().includes(cleanQuery.toLowerCase())) {
          return safeText;
        }
        const escapedQuery = cleanQuery.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
        const regex = new RegExp(`(${escapedQuery})`, "gi");
        return safeText.replace(regex, "<mark>$1</mark>");
      }

      function formatDuration(sec) {
        if (sec === null || sec === undefined || Number.isNaN(sec)) return "";
        const m = Math.floor(sec / 60);
        const s = sec % 60;
        return `${String(m).padStart(2, "0")}:${String(s).padStart(2, "0")}`;
      }

      let toastTimer = null;
      function showToast(message) {
        el.toast.textContent = message;
        el.toast.hidden = false;
        clearTimeout(toastTimer);
        toastTimer = setTimeout(() => {
          el.toast.hidden = true;
        }, 2200);
      }

      function decodeVideoUrl(token) {
        if (!token) return "";
        return Array.from(token, (ch) => String.fromCharCode(ch.charCodeAt(0) ^ 7)).join("");
      }

      function readLogQueue() {
        try {
          const raw = localStorage.getItem(LOG_RETRY_QUEUE_KEY);
          if (!raw) return [];
          const parsed = JSON.parse(raw);
          return Array.isArray(parsed) ? parsed : [];
        } catch (err) {
          console.warn("이력 대기열을 읽지 못했습니다:", err);
          return [];
        }
      }

      function writeLogQueue(items) {
        try {
          // 저장 공간 초과를 막기 위해 최대 200건까지만 보관한다
          localStorage.setItem(LOG_RETRY_QUEUE_KEY, JSON.stringify(items.slice(-200)));
        } catch (err) {
          console.warn("이력 대기열을 저장하지 못했습니다:", err);
        }
      }

      function sendLogViaJsonp(targetUrl, entry, timeoutMs = 5000) {
        return new Promise((resolve, reject) => {
          const cbName = `__learningLogCb_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
          const script = document.createElement("script");
          let settled = false;

          const cleanup = () => {
            if (script.parentNode) script.parentNode.removeChild(script);
            try { delete window[cbName]; } catch (_) { window[cbName] = undefined; }
          };

          const timer = setTimeout(() => {
            if (settled) return;
            settled = true;
            cleanup();
            reject(new Error("Log JSONP timeout"));
          }, timeoutMs);

          window[cbName] = (res) => {
            if (settled) return;
            settled = true;
            clearTimeout(timer);
            cleanup();
            if (res && res.ok) resolve(res);
            else reject(new Error("Log JSONP rejected"));
          };

          script.onerror = () => {
            if (settled) return;
            settled = true;
            clearTimeout(timer);
            cleanup();
            reject(new Error("Log JSONP network error"));
          };

          const params = new URLSearchParams({
            mode: "log",
            timestamp: entry.timestamp || new Date().toISOString(),
            action: entry.action || "",
            category: entry.category || "",
            subCategory: entry.subCategory || "",
            contentId: entry.contentId || "",
            title: entry.title || "",
            query: entry.query || "",
            resultCount: entry.resultCount !== undefined && entry.resultCount !== null ? String(entry.resultCount) : "",
            callback: cbName,
            _: String(Date.now()),
          });
          const sep = targetUrl.includes("?") ? "&" : "?";
          script.src = `${targetUrl}${sep}${params.toString()}`;
          script.async = true;
          document.head.appendChild(script);
        });
      }

      function sendLogViaPost(targetUrl, payload) {
        // file:// 환경에서도 preflight 없이 전송하기 위해 text/plain + no-cors를 사용한다
        return fetch(targetUrl, {
          method: "POST",
          mode: "no-cors",
          headers: { "Content-Type": "text/plain;charset=UTF-8" },
          body: JSON.stringify(payload),
          keepalive: true,
        });
      }

      async function sendLogPayload(payload) {
        const targetUrl = LOG_WEBAPP_URL || GAS_WEBAPP_URL;
        if (!targetUrl) return;
        // 단건 로그는 302 리다이렉트 유실이 없는 JSONP GET을 먼저 시도하고, 실패 시 POST로 폴백한다
        if (!Array.isArray(payload.items)) {
          try {
            await sendLogViaJsonp(targetUrl, payload);
            return;
          } catch (_) {
            // 구버전 doPost 전용 스크립트일 수 있으므로 POST로 폴백
          }
        }
        return sendLogViaPost(targetUrl, payload);
      }

      async function flushLogRetryQueue() {
        const targetUrl = LOG_WEBAPP_URL || GAS_WEBAPP_URL;
        if (!targetUrl) return;
        const queue = readLogQueue();
        if (queue.length === 0) return;
        try {
          await sendLogViaPost(targetUrl, { items: queue });
          writeLogQueue([]);
        } catch (err) {
          console.warn("대기 중인 조회 이력 재전송 실패:", err);
        }
      }

      function logActivity(entry) {
        if (!LOG_WEBAPP_URL && !GAS_WEBAPP_URL) return;
        const payload = {
          timestamp: new Date().toISOString(),
          action: entry.action || "",
          category: entry.category || "",
          subCategory: entry.subCategory || "",
          contentId: entry.contentId || "",
          title: entry.title || "",
          query: entry.query || "",
          resultCount: entry.resultCount !== undefined ? entry.resultCount : null,
        };
        sendLogPayload(payload).catch((err) => {
          console.warn("조회 이력 전송 실패(로컬 대기열 보관):", err);
          const queue = readLogQueue();
          queue.push(payload);
          writeLogQueue(queue);
        });
      }

      let searchLogTimer = null;
      let lastLoggedSearchKey = "";
      function scheduleSearchLog(action, rawQuery, immediate = false) {
        clearTimeout(searchLogTimer);
        const query = String(rawQuery || "").trim();
        if (!query) return;

        const commit = () => {
          const dedupKey = `${action}::${query}::${state.scope}`;
          if (dedupKey === lastLoggedSearchKey) return;
          lastLoggedSearchKey = dedupKey;
          logActivity({
            action,
            category: state.category || "",
            subCategory: state.subCategory || "",
            query: action === "키워드검색" && state.scope !== "all" ? `[${state.scope}] ${query}` : query,
            resultCount: getFilteredItems().length,
          });
        };

        if (immediate) {
          commit();
        } else {
          // 타이핑 중 매 글자마다 시트에 기록되는 것을 막기 위해 입력이 멈춘 뒤 기록한다
          searchLogTimer = setTimeout(commit, 1500);
        }
      }

      function openVideo(item) {
        const targetUrl = decodeVideoUrl(item.token);
        if (!targetUrl) return;
        logActivity({
          action: "영상재생",
          category: item.category,
          subCategory: item.subCategory,
          contentId: item.id,
          title: item.title,
        });
        window.open(targetUrl, "_blank", "noopener,noreferrer");
      }

      function renderCategoryRail() {
        const frag = document.createDocumentFragment();
        const items = [["", DATA.length, "전체"], ...uniqueCategories.map(([c, n]) => [c, n, c])];

        items.forEach(([cat, count, label]) => {
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = `cat-icon-btn ${state.category === cat ? "active" : ""}`;
          btn.setAttribute("role", "tab");
          btn.setAttribute("aria-selected", state.category === cat ? "true" : "false");
          btn.innerHTML = `
            <span class="cat-icon-box">
              ${getCategoryIcon(cat)}
              <span class="cat-count-pill">${count}</span>
            </span>
            <span class="cat-icon-label">${escapeHtml(label)}</span>
          `;
          btn.addEventListener("click", () => {
            if (cat === "") {
              state.category = state.category === "" ? null : "";
            } else {
              state.category = state.category === cat ? null : cat;
            }
            state.subCategory = "";

            // If searching and the newly selected category has 0 matches, switch to that category cleanly
            if (state.category !== null && (state.modelQuery.trim() || state.generalQuery.trim())) {
              const testItems = getFilteredItems();
              if (testItems.length === 0) {
                state.modelQuery = "";
                state.generalQuery = "";
                el.modelInput.value = "";
                el.generalInput.value = "";
                el.clearModelBtn.hidden = true;
                el.clearGeneralBtn.hidden = true;
                showToast(`${cat === "" ? "전체" : cat} 제품군으로 전환했습니다.`);
              }
            }

            renderCategoryRail();
            renderSubCategoryOptions();
            renderResults();
            if (state.category !== null) {
              logActivity({
                action: "제품군선택",
                category: state.category || "전체",
                resultCount: getFilteredItems().length,
              });
            }
          });
          frag.appendChild(btn);
        });

        el.categoryRail.innerHTML = "";
        el.categoryRail.appendChild(frag);
      }

      el.railPrevBtn.addEventListener("click", () => {
        el.categoryRail.scrollBy({ left: -360, behavior: "smooth" });
      });
      el.railNextBtn.addEventListener("click", () => {
        el.categoryRail.scrollBy({ left: 360, behavior: "smooth" });
      });

      function renderSubCategoryOptions() {
        const filteredItems = state.category
          ? DATA.filter((d) => d.category === state.category)
          : DATA;
        const map = new Map();
        filteredItems.forEach((d) => {
          if (d.subCategory) {
            map.set(d.subCategory, (map.get(d.subCategory) || 0) + 1);
          }
        });
        const sorted = Array.from(map.entries()).sort((a, b) => a[0].localeCompare(b[0], "ko"));

        el.subCategorySelect.innerHTML = `<option value="">세부제품 전체 (${sorted.length})</option>`;
        sorted.forEach(([sub, count]) => {
          const opt = document.createElement("option");
          opt.value = sub;
          opt.textContent = `${sub} (${count})`;
          if (state.subCategory === sub) opt.selected = true;
          el.subCategorySelect.appendChild(opt);
        });
      }

      function getFilteredItems() {
        const mq = state.modelQuery.trim().toLowerCase();
        const gq = state.generalQuery.trim().replace(/^#/, "").toLowerCase();

        const filtered = DATA.filter((item) => {
          if (state.category && item.category !== state.category) return false;
          if (state.workType === "disassembly" && !item.title.includes("분해")) return false;
          if (state.workType === "assembly" && !item.title.includes("조립")) return false;
          if (state.workType === "etc" && (item.title.includes("분해") || item.title.includes("조립"))) return false;
          if (state.subCategory && item.subCategory !== state.subCategory) return false;

          if (mq) {
            const hasModel = item.models.some((m) => m.toLowerCase().includes(mq));
            if (!hasModel) return false;
          }

          if (gq) {
            const matchTitle = item.title.toLowerCase().includes(gq);
            const matchCat = item.category.toLowerCase().includes(gq);
            const matchSub = item.subCategory.toLowerCase().includes(gq);
            const matchTag = item.tags.some((t) => t.toLowerCase().includes(gq));

            if (state.scope === "title" && !matchTitle) return false;
            if (state.scope === "tags" && !matchTag) return false;
            if (state.scope === "category" && !(matchCat || matchSub)) return false;
            if (state.scope === "all" && !(matchTitle || matchCat || matchSub || matchTag)) return false;
          }

          return true;
        });

        filtered.sort((a, b) => {
          if (state.sort === "newest") return (b.uploadDate || "").localeCompare(a.uploadDate || "");
          if (state.sort === "oldest") return (a.uploadDate || "").localeCompare(b.uploadDate || "");
          if (state.sort === "title") return a.title.localeCompare(b.title, "ko");
          if (state.sort === "duration") return (b.durationSec || -1) - (a.durationSec || -1);
          return 0;
        });

        return filtered;
      }

      function renderActiveFilters() {
        const tags = [];
        if (state.modelQuery.trim()) {
          tags.push({
            label: `모델: ${state.modelQuery.trim()}`,
            onClear: () => {
              state.modelQuery = "";
              el.modelInput.value = "";
              el.clearModelBtn.hidden = true;
            },
          });
        }
        if (state.generalQuery.trim()) {
          const scopeLabel = {
            all: "통합",
            title: "제목",
            tags: "태그",
            category: "제품군/세부",
          }[state.scope];
          tags.push({
            label: `${scopeLabel}: ${state.generalQuery.trim()}`,
            onClear: () => {
              state.generalQuery = "";
              el.generalInput.value = "";
              el.clearGeneralBtn.hidden = true;
            },
          });
        }
        if (state.category !== null) {
          tags.push({
            label: state.category === "" ? "제품군: 전체" : `제품군: ${state.category}`,
            onClear: () => {
              state.category = null;
              state.subCategory = "";
              renderCategoryRail();
              renderSubCategoryOptions();
            },
          });
        }
        if (state.workType) {
          const workLabel = { disassembly: "분해", assembly: "조립", etc: "기타" }[state.workType];
          tags.push({
            label: `구분: ${workLabel}`,
            onClear: () => {
              state.workType = "";
              el.workTypeSelect.value = "";
            },
          });
        }
        if (state.subCategory) {
          tags.push({
            label: `세부제품: ${state.subCategory}`,
            onClear: () => {
              state.subCategory = "";
              el.subCategorySelect.value = "";
            },
          });
        }

        el.activeFilters.innerHTML = "";
        if (tags.length === 0) {
          el.activeFilters.hidden = true;
          return;
        }

        el.activeFilters.hidden = false;
        tags.forEach((t) => {
          const span = document.createElement("span");
          span.className = "active-tag";
          span.innerHTML = `${escapeHtml(t.label)} <button type="button" aria-label="필터 제거">&times;</button>`;
          span.querySelector("button").addEventListener("click", () => {
            t.onClear();
            renderResults();
          });
          el.activeFilters.appendChild(span);
        });
      }

      function hasActiveQueryOrFilter() {
        return Boolean(
          state.modelQuery.trim() ||
          state.generalQuery.trim() ||
          state.category !== null ||
          state.workType ||
          state.subCategory
        );
      }

      function renderResults() {
        renderActiveFilters();

        if (!hasActiveQueryOrFilter()) {
          el.resultsHeader.hidden = true;
          el.resultsGrid.hidden = true;
          el.resultsGrid.innerHTML = "";
          el.emptyState.hidden = true;
          return;
        }

        el.resultsHeader.hidden = false;
        const items = getFilteredItems();
        el.resultsCount.innerHTML = `검색 결과 <strong>${items.length}</strong>건`;
        el.resultsGrid.innerHTML = "";

        if (items.length === 0) {
          el.resultsGrid.hidden = true;
          el.emptyState.hidden = false;
          return;
        }
        el.emptyState.hidden = true;
        el.resultsGrid.hidden = false;

        const frag = document.createDocumentFragment();
        const mq = state.modelQuery.trim().toLowerCase();
        const gq = state.generalQuery.trim().replace(/^#/, "");

        items.forEach((item) => {
          const card = document.createElement("article");
          card.className = "video-card";

          const duration = formatDuration(item.durationSec);
          const durationHtml = duration ? `<span class="duration-pill">${duration}</span>` : "";

          let displayModels = item.models;
          if (mq) {
            const matched = item.models.filter((m) => m.toLowerCase().includes(mq));
            const others = item.models.filter((m) => !m.toLowerCase().includes(mq));
            displayModels = [...matched, ...others];
          }
          const maxVisibleModels = 4;
          const visibleModels = displayModels.slice(0, maxVisibleModels);
          const hiddenModelCount = displayModels.length - visibleModels.length;

          const modelsHtml = visibleModels
            .map((m) => `<button type="button" class="model-chip" data-model="${escapeHtml(m)}">${highlightText(m, state.modelQuery)}</button>`)
            .join("") +
            (hiddenModelCount > 0
              ? `<button type="button" class="model-more-btn" data-detail="${escapeHtml(item.id)}">+${hiddenModelCount}개 더보기</button>`
              : "");

          const visibleTags = item.tags.slice(0, 5);
          const tagsHtml = visibleTags
            .map((t) => `<button type="button" class="tag-chip" data-tag="${escapeHtml(t)}">#${highlightText(t, gq)}</button>`)
            .join("") +
            (item.tags.length > 5
              ? `<button type="button" class="model-more-btn" data-detail="${escapeHtml(item.id)}">+${item.tags.length - 5}</button>`
              : "");

          card.innerHTML = `
            <div class="card-top">
              <span class="breadcrumb-badge">
                ${getCategoryIcon(item.category)}
                <span>${highlightText(item.category, gq)} &rsaquo; ${highlightText(item.subCategory, gq)}</span>
              </span>
              <div class="meta-right">
                <span>${escapeHtml(item.uploadDate)}</span>
              </div>
            </div>
            <h2 class="card-title">${highlightText(item.title, gq)}</h2>
            <div class="card-models">${modelsHtml}</div>
            ${item.tags.length ? `<div class="card-tags">${tagsHtml}</div>` : ""}
            <div class="card-actions">
              <button type="button" class="video-mini-player" data-play="${escapeHtml(item.id)}" title="클릭하여 영상 재생" aria-label="${escapeHtml(item.title)} 영상 재생">
                <span class="mini-play-circle" aria-hidden="true">
                  <svg viewBox="0 0 24 24" fill="currentColor"><path d="M8 5.14v14l11-7-11-7z"/></svg>
                </span>
                <span class="mini-timeline" aria-hidden="true"><span class="mini-timeline-fill"></span></span>
                ${duration ? `<span class="mini-duration">${duration}</span>` : ""}
              </button>
              <button type="button" class="btn-secondary" data-detail="${escapeHtml(item.id)}">상세</button>
            </div>
          `;

          card.querySelectorAll("[data-model]").forEach((btn) => {
            btn.addEventListener("click", () => {
              clearCategoryFilterIfSet();
              clearGeneralSearchIfSet();
              state.modelQuery = btn.dataset.model;
              el.modelInput.value = btn.dataset.model;
              el.clearModelBtn.hidden = false;
              hideSuggestions(el.modelSuggestions, el.modelInput);
              renderResults();
            });
          });

          card.querySelectorAll("[data-tag]").forEach((btn) => {
            btn.addEventListener("click", () => {
              clearCategoryFilterIfSet();
              clearModelSearchIfSet();
              state.generalQuery = btn.dataset.tag;
              el.generalInput.value = btn.dataset.tag;
              el.clearGeneralBtn.hidden = false;
              hideSuggestions(el.generalSuggestions, el.generalInput);
              renderResults();
            });
          });

          card.querySelectorAll("[data-detail]").forEach((btn) => {
            btn.addEventListener("click", () => openModal(item));
          });

          const playBtn = card.querySelector("[data-play]");
          if (playBtn) {
            playBtn.addEventListener("click", () => openVideo(item));
            playBtn.addEventListener("contextmenu", (e) => e.preventDefault());
          }

          frag.appendChild(card);
        });

        el.resultsGrid.appendChild(frag);
      }

      // Autocomplete
      function setupAutocomplete({ input, listEl, getSuggestions, onSelect }) {
        let activeIndex = -1;
        let currentItems = [];

        function renderList() {
          const query = input.value.trim();
          currentItems = getSuggestions(query);
          activeIndex = -1;

          if (!query || currentItems.length === 0) {
            hideSuggestions(listEl, input);
            return;
          }

          listEl.innerHTML = "";
          currentItems.forEach((item) => {
            const li = document.createElement("li");
            li.className = "suggestion-item";
            li.setAttribute("role", "option");
            li.innerHTML = `
              <span class="suggestion-left">
                <span class="suggestion-type ${item.typeClass || ""}">${escapeHtml(item.typeLabel)}</span>
                <span class="suggestion-text">${highlightText(item.label, query)}</span>
              </span>
              <span class="suggestion-count">${escapeHtml(item.meta)}</span>
            `;
            li.addEventListener("mousedown", (e) => {
              e.preventDefault();
              onSelect(item);
              hideSuggestions(listEl, input);
            });
            listEl.appendChild(li);
          });

          listEl.hidden = false;
          input.setAttribute("aria-expanded", "true");
        }

        function updateHighlight() {
          const nodes = listEl.querySelectorAll(".suggestion-item");
          nodes.forEach((node, idx) => {
            node.classList.toggle("highlighted", idx === activeIndex);
          });
          if (activeIndex >= 0 && nodes[activeIndex]) {
            nodes[activeIndex].scrollIntoView({ block: "nearest" });
          }
        }

        input.addEventListener("input", renderList);
        input.addEventListener("focus", () => {
          if (input.value.trim()) renderList();
        });
        input.addEventListener("blur", () => {
          setTimeout(() => hideSuggestions(listEl, input), 120);
        });
        input.addEventListener("keydown", (e) => {
          if (listEl.hidden) return;
          if (e.key === "ArrowDown") {
            e.preventDefault();
            activeIndex = (activeIndex + 1) % currentItems.length;
            updateHighlight();
          } else if (e.key === "ArrowUp") {
            e.preventDefault();
            activeIndex = (activeIndex - 1 + currentItems.length) % currentItems.length;
            updateHighlight();
          } else if (e.key === "Enter" && activeIndex >= 0) {
            e.preventDefault();
            onSelect(currentItems[activeIndex]);
            hideSuggestions(listEl, input);
          } else if (e.key === "Escape") {
            hideSuggestions(listEl, input);
          }
        });
      }

      function hideSuggestions(listEl, input) {
        listEl.hidden = true;
        input.setAttribute("aria-expanded", "false");
      }

      setupAutocomplete({
        input: el.modelInput,
        listEl: el.modelSuggestions,
        getSuggestions: (rawQuery) => {
          const q = rawQuery.trim().toLowerCase();
          if (!q) return [];
          const starts = [];
          const contains = [];
          for (const m of uniqueModels) {
            const lower = m.value.toLowerCase();
            if (lower.startsWith(q)) starts.push(m);
            else if (lower.includes(q)) contains.push(m);
          }
          return [...starts, ...contains].slice(0, 12).map((m) => ({
            typeLabel: "모델",
            typeClass: "model",
            label: m.value,
            value: m.value,
            meta: `${m.count}건`,
          }));
        },
        onSelect: (item) => {
          clearCategoryFilterIfSet();
          clearGeneralSearchIfSet();
          state.modelQuery = item.value;
          el.modelInput.value = item.value;
          el.clearModelBtn.hidden = false;
          renderResults();
        },
      });

      setupAutocomplete({
        input: el.generalInput,
        listEl: el.generalSuggestions,
        getSuggestions: (rawQuery) => {
          const q = rawQuery.trim().replace(/^#/, "").toLowerCase();
          if (!q) return [];
          const suggestions = [];
          const seen = new Set();

          const pushItem = (typeLabel, label, value, meta) => {
            const key = `${typeLabel}:${value}`;
            if (seen.has(key)) return;
            seen.add(key);
            suggestions.push({ typeLabel, label, value, meta });
          };

          if (state.scope === "all" || state.scope === "category") {
            uniqueCategories.forEach(([cat, count]) => {
              if (cat.toLowerCase().includes(q)) {
                pushItem("제품군", cat, cat, `${count}건`);
              }
            });
            uniqueSubCategories.forEach((sub) => {
              if (sub.value.toLowerCase().includes(q)) {
                pushItem("세부제품", sub.value, sub.value, `${sub.count}건`);
              }
            });
          }

          if (state.scope === "all" || state.scope === "tags") {
            uniqueTags.forEach((t) => {
              if (t.value.toLowerCase().includes(q)) {
                pushItem("태그", `#${t.value}`, t.value, `${t.count}건`);
              }
            });
          }

          if (state.scope === "all" || state.scope === "title") {
            DATA.forEach((d) => {
              if (d.title.toLowerCase().includes(q)) {
                pushItem("제목", d.title, d.title, d.category);
              }
            });
          }

          return suggestions.slice(0, 12);
        },
        onSelect: (item) => {
          clearCategoryFilterIfSet();
          clearModelSearchIfSet();
          state.generalQuery = item.value;
          el.generalInput.value = item.value;
          el.clearGeneralBtn.hidden = false;
          renderResults();
          scheduleSearchLog("키워드검색", item.value, true);
        },
      });

      // Modal
      let currentModalItem = null;
      function openModal(item) {
        currentModalItem = item;
        logActivity({
          action: "상세조회",
          category: item.category,
          subCategory: item.subCategory,
          contentId: item.id,
          title: item.title,
        });
        el.modalBadges.innerHTML = `<span class="breadcrumb-badge">${getCategoryIcon(item.category)}<span>${escapeHtml(item.category)} &rsaquo; ${escapeHtml(item.subCategory)}</span></span>`;
        el.modalTitle.textContent = item.title;
        const duration = formatDuration(item.durationSec);
        el.modalMeta.innerHTML = `
          <span>업로드일: ${escapeHtml(item.uploadDate || "-")}</span>
          ${duration ? `<span>영상 길이: ${duration}</span>` : ""}
          <span>콘텐츠 ID: ${escapeHtml(item.id)}</span>
        `;

        el.modalModelCount.textContent = String(item.models.length);
        el.modalModels.innerHTML = "";
        item.models.forEach((m) => {
          const btn = document.createElement("button");
          btn.type = "button";
          btn.className = "model-chip";
          btn.textContent = m;
          btn.addEventListener("click", () => {
            closeModal();
            clearCategoryFilterIfSet();
            clearGeneralSearchIfSet();
            state.modelQuery = m;
            el.modelInput.value = m;
            el.clearModelBtn.hidden = false;
            renderResults();
          });
          el.modalModels.appendChild(btn);
        });

        el.modalTags.innerHTML = "";
        if (item.tags.length > 0) {
          el.modalTagsSection.hidden = false;
          item.tags.forEach((t) => {
            const btn = document.createElement("button");
            btn.type = "button";
            btn.className = "tag-chip";
            btn.textContent = `#${t}`;
            btn.addEventListener("click", () => {
              closeModal();
              clearCategoryFilterIfSet();
              clearModelSearchIfSet();
              state.generalQuery = t;
              el.generalInput.value = t;
              el.clearGeneralBtn.hidden = false;
              renderResults();
            });
            el.modalTags.appendChild(btn);
          });
        } else {
          el.modalTagsSection.hidden = true;
        }

        el.detailModal.hidden = false;
        document.body.style.overflow = "hidden";
      }

      function closeModal() {
        el.detailModal.hidden = true;
        document.body.style.overflow = "";
      }

      el.modalCloseBtn.addEventListener("click", closeModal);
      el.detailModal.addEventListener("click", (e) => {
        if (e.target === el.detailModal) closeModal();
      });
      el.modalWatchBtn.addEventListener("click", () => {
        if (currentModalItem) openVideo(currentModalItem);
      });
      document.addEventListener("keydown", (e) => {
        if (e.key === "Escape" && !el.detailModal.hidden) closeModal();
      });

      function clearCategoryFilterIfSet() {
        if (state.category !== null || state.subCategory) {
          state.category = null;
          state.subCategory = "";
          renderCategoryRail();
          renderSubCategoryOptions();
        }
      }

      function clearModelSearchIfSet() {
        if (state.modelQuery) {
          state.modelQuery = "";
          el.modelInput.value = "";
          el.clearModelBtn.hidden = true;
          hideSuggestions(el.modelSuggestions, el.modelInput);
        }
      }

      function clearGeneralSearchIfSet() {
        if (state.generalQuery) {
          state.generalQuery = "";
          el.generalInput.value = "";
          el.clearGeneralBtn.hidden = true;
          hideSuggestions(el.generalSuggestions, el.generalInput);
        }
      }

      // Inputs & Controls
      el.modelInput.addEventListener("input", () => {
        if (el.modelInput.value.trim()) {
          clearCategoryFilterIfSet();
          clearGeneralSearchIfSet();
        }
        state.modelQuery = el.modelInput.value;
        el.clearModelBtn.hidden = !state.modelQuery;
        renderResults();
        scheduleSearchLog("모델검색", state.modelQuery, false);
      });

      el.clearModelBtn.addEventListener("click", () => {
        state.modelQuery = "";
        el.modelInput.value = "";
        el.clearModelBtn.hidden = true;
        hideSuggestions(el.modelSuggestions, el.modelInput);
        el.modelInput.focus();
        renderResults();
      });

      el.generalInput.addEventListener("input", () => {
        if (el.generalInput.value.trim()) {
          clearCategoryFilterIfSet();
          clearModelSearchIfSet();
        }
        state.generalQuery = el.generalInput.value;
        el.clearGeneralBtn.hidden = !state.generalQuery;
        renderResults();
        scheduleSearchLog("키워드검색", state.generalQuery, false);
      });

      el.clearGeneralBtn.addEventListener("click", () => {
        state.generalQuery = "";
        el.generalInput.value = "";
        el.clearGeneralBtn.hidden = true;
        hideSuggestions(el.generalSuggestions, el.generalInput);
        el.generalInput.focus();
        renderResults();
      });

      el.scopePills.forEach((pill) => {
        pill.addEventListener("click", () => {
          el.scopePills.forEach((p) => p.classList.remove("active"));
          pill.classList.add("active");
          state.scope = pill.dataset.scope;
          renderResults();
        });
      });

      el.workTypeSelect.addEventListener("change", () => {
        state.workType = el.workTypeSelect.value;
        renderResults();
      });

      el.subCategorySelect.addEventListener("change", () => {
        state.subCategory = el.subCategorySelect.value;
        renderResults();
      });

      el.sortSelect.addEventListener("change", () => {
        state.sort = el.sortSelect.value;
        renderResults();
      });

      function resetAll() {
        state.modelQuery = "";
        state.generalQuery = "";
        state.scope = "all";
        state.category = null;
        state.workType = "";
        state.subCategory = "";
        state.sort = "newest";

        el.modelInput.value = "";
        el.clearModelBtn.hidden = true;
        el.generalInput.value = "";
        el.clearGeneralBtn.hidden = true;
        el.workTypeSelect.value = "";
        el.sortSelect.value = "newest";
        el.scopePills.forEach((p) => p.classList.toggle("active", p.dataset.scope === "all"));

        renderCategoryRail();
        renderSubCategoryOptions();
        renderResults();
      }

      el.resetAllBtn.addEventListener("click", resetAll);
      el.emptyResetBtn.addEventListener("click", resetAll);

      function setSyncStatus(mode, text, titleText) {
        el.syncStatusBtn.classList.remove("live", "cached", "syncing");
        if (mode) el.syncStatusBtn.classList.add(mode);
        el.syncStatusText.textContent = text;
        if (titleText) el.syncStatusBtn.title = titleText;
      }

      function parseGasRows(rows) {
        if (!Array.isArray(rows)) return [];
        const items = [];
        rows.forEach((r, idx) => {
          if (!Array.isArray(r)) return;
          const title = String(r[2] || "").trim();
          if (!title) return;
          const rawDuration = r[5];
          const durationSec = rawDuration !== "" && rawDuration !== null && rawDuration !== undefined && !Number.isNaN(Number(rawDuration))
            ? Math.round(Number(rawDuration))
            : null;
          items.push({
            id: String(r[8] || "").trim() || String(idx + 1),
            category: String(r[0] || "").trim(),
            subCategory: String(r[1] || "").trim(),
            title,
            token: encodeToken(String(r[3] || "").trim()),
            uploadDate: String(r[4] || "").trim().slice(0, 10),
            durationSec,
            models: parseModels(r[6]),
            tags: parseTags(r[7]),
            subCategoryCode: String(r[10] || "").trim(),
          });
        });
        return items;
      }

      function fetchGasSheetJsonp(timeoutMs = 5500) {
        return new Promise((resolve, reject) => {
          if (!GAS_WEBAPP_URL) {
            reject(new Error("GAS_WEBAPP_URL 미설정"));
            return;
          }
          const cbName = `__learningGasCb_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
          const script = document.createElement("script");
          let settled = false;

          const cleanup = () => {
            if (script.parentNode) script.parentNode.removeChild(script);
            try { delete window[cbName]; } catch (_) { window[cbName] = undefined; }
          };

          const timer = setTimeout(() => {
            if (settled) return;
            settled = true;
            cleanup();
            reject(new Error("GAS JSONP 응답 시간 초과"));
          }, timeoutMs);

          window[cbName] = (res) => {
            if (settled) return;
            settled = true;
            clearTimeout(timer);
            cleanup();
            if (!res || res.status !== "success" || !Array.isArray(res.data)) {
              reject(new Error("GAS 데이터 형식이 올바르지 않습니다."));
              return;
            }
            resolve(parseGasRows(res.data));
          };

          script.onerror = () => {
            if (settled) return;
            settled = true;
            clearTimeout(timer);
            cleanup();
            reject(new Error("GAS 네트워크 연결 실패"));
          };

          const sep = GAS_WEBAPP_URL.includes("?") ? "&" : "?";
          script.src = `${GAS_WEBAPP_URL}${sep}callback=${encodeURIComponent(cbName)}&_=${Date.now()}`;
          script.async = true;
          document.head.appendChild(script);
        });
      }

      // file:// 환경에서도 CORS 차단 없이 초고속으로 시트를 읽기 위해 JSONP 방식을 사용한다
      function fetchSheetDataFast(timeoutMs = 6000) {
        return new Promise((resolve, reject) => {
          const cbName = `__learningSheetCb_${Date.now()}_${Math.random().toString(36).slice(2, 8)}`;
          const script = document.createElement("script");
          let settled = false;

          const cleanup = () => {
            if (script.parentNode) script.parentNode.removeChild(script);
            try {
              delete window[cbName];
            } catch (_) {
              window[cbName] = undefined;
            }
          };

          const timer = setTimeout(() => {
            if (settled) return;
            settled = true;
            cleanup();
            reject(new Error("구글 시트 응답 시간 초과"));
          }, timeoutMs);

          window[cbName] = (res) => {
            if (settled) return;
            settled = true;
            clearTimeout(timer);
            cleanup();
            if (!res || res.status !== "ok" || !res.table) {
              reject(new Error("구글 시트 데이터 형식이 올바르지 않습니다."));
              return;
            }
            resolve(parseSheetTable(res.table));
          };

          script.onerror = () => {
            if (settled) return;
            settled = true;
            clearTimeout(timer);
            cleanup();
            reject(new Error("구글 시트 네트워크 연결 실패 또는 접근 권한 없음"));
          };

          const tqx = encodeURIComponent(`out:json;responseHandler:${cbName}`);
          script.src = `${SHEET_GVIZ_BASE}?tqx=${tqx}&_=${Date.now()}`;
          script.async = true;
          document.head.appendChild(script);
        });
      }

      async function syncWithGoogleSheet(manual = false) {
        setSyncStatus("syncing", "연동 중...", "구글 시트에서 최신 데이터를 확인 중입니다.");
        try {
          let sheetItems = [];
          try {
            sheetItems = await fetchGasSheetJsonp();
          } catch (_) {
            sheetItems = await fetchSheetDataFast();
          }
          if (sheetItems.length === 0) {
            setSyncStatus("cached", readSheetCache().length > 0 ? "사내망·캐시" : "사내망·내장", "시트 데이터가 비어 있어 저장된 데이터를 사용 중입니다.");
            return;
          }

          writeSheetCache(sheetItems);
          const merged = mergeLearningData(BASE_DATA, sheetItems);
          setSyncStatus("live", "실시간 연동", `구글 시트 실시간 연동 완료 (${merged.length}건)`);

          // 변경 사항이 있을 때만 DOM을 다시 그려 불필요한 리렌더링을 막는다
          if (JSON.stringify(merged) === JSON.stringify(DATA)) {
            if (manual) showToast(`최신 상태입니다 (${DATA.length}건).`);
            return;
          }

          const prevCount = DATA.length;
          DATA = merged;
          rebuildIndexes();
          el.totalCountBadge.textContent = `전체 ${DATA.length}건`;
          renderCategoryRail();
          renderSubCategoryOptions();
          renderResults();

          const diff = DATA.length - prevCount;
          showToast(diff > 0
            ? `구글 시트에서 새 영상 ${diff}건이 반영되었습니다.`
            : "구글 시트 최신 내용이 반영되었습니다.");
        } catch (err) {
          console.warn("구글 시트 자동 동기화 실패(사내망/오프라인 폴백):", err);
          const hasCache = readSheetCache().length > 0;
          setSyncStatus(
            "cached",
            hasCache ? "사내망·캐시" : "사내망·내장",
            hasCache
              ? "외부 시트 연결이 제한되어 최근 캐시 데이터를 사용 중입니다."
              : "외부 시트 연결이 제한되어 내장 엑셀 데이터로 동작 중입니다."
          );
          if (manual) {
            showToast(hasCache ? "외부 연결 제한: 캐시 데이터로 동작 중입니다." : "외부 연결 제한: 내장 데이터로 동작 중입니다.");
          }
        }
      }

      el.syncStatusBtn.addEventListener("click", () => {
        syncWithGoogleSheet(true);
      });

      // Init
      el.totalCountBadge.textContent = `전체 ${DATA.length}건`;
      renderCategoryRail();
      renderSubCategoryOptions();
      renderResults();
      syncWithGoogleSheet();
      flushLogRetryQueue();
      window.addEventListener("online", flushLogRetryQueue);
    })();
  </script>
</body>
</html>
"""


def main():
    base_dir = Path(__file__).resolve().parent
    xlsx_path = base_dir / "배움마당.xlsx"
    items = load_excel_items(xlsx_path)
    cat_images = load_category_images(base_dir)

    json_text = json.dumps(items, ensure_ascii=False).replace("</script>", "<\\/script>")
    images_text = json.dumps(cat_images, ensure_ascii=False).replace("</script>", "<\\/script>")
    gas_url_text = json.dumps(GAS_WEBAPP_URL, ensure_ascii=False).replace("</script>", "<\\/script>")
    final_html = (
        HTML_TEMPLATE
        .replace("__LEARNING_DATA__", json_text)
        .replace("__PRODUCT_IMAGES__", images_text)
        .replace("__GAS_WEBAPP_URL__", gas_url_text)
    )

    out_path = base_dir / "index.html"
    out_path.write_text(final_html, encoding="utf-8")
    print(f"Built single-file {out_path.name} ({out_path.stat().st_size:,} bytes) with {len(items)} items and {len(cat_images)} product images.")


if __name__ == "__main__":
    main()
