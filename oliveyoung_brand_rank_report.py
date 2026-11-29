# -*- coding: utf-8 -*-
"""
올리브영 올영세일(브세) TOP100 브랜드 순위 — 올인원 스크립트
======================================================================
크롤링 → 엑셀 누적 → HTML 리포트 생성 → GitHub Pages 배포까지 한 번에 처리한다.
모든 입출력(엑셀/HTML/크롬 프로필)은 이 스크립트가 있는 폴더 안에서만 이루어진다.

데이터 소스는 단 하나:  oliveyoung_brand_rankings_wide.xlsx
  (행 = 크롤링한 날짜, 열 = 크롤링날짜/요일/1위..100위)
세일 기간(3·6·9·12월 탭)은 날짜만 보고 자동으로 묶는다 → 중간 변환 엑셀이 필요 없다.

사용법:
  python oliveyoung_brand_rank_report.py                # 크롤 + HTML생성 + 배포 (기본)
  python oliveyoung_brand_rank_report.py --no-crawl     # 크롤 생략, 기존 데이터로 리포트만
  python oliveyoung_brand_rank_report.py --no-deploy    # 배포 생략, 로컬 HTML만
  python oliveyoung_brand_rank_report.py --no-crawl --no-deploy

GitHub 인증(배포 시):
  1) 환경변수 GITHUB_TOKEN (+ 선택 GITHUB_REPO, GITHUB_OWNER)
  2) 같은 폴더 github_config_brandrank.json {"token":"...","repo":"...","owner":"..."}
  3) 같은 폴더 github_config.json 의 token 재사용(랭킹 대시보드용과 공용)
  토큰을 못 찾으면 배포만 건너뛰고 HTML 생성까지는 수행한다.
"""
import argparse
import base64
import json
import logging
import os
import time
from datetime import datetime, date
from pathlib import Path

import openpyxl  # noqa: F401  (pandas 엔진용으로 설치 확인)
import pandas as pd
import requests

logging.basicConfig(level=logging.INFO, format="%(levelname)s: %(message)s")
log = logging.getLogger("brandrank")

# ──────────────────────────────────────────────────────────────────────
# 경로 (전부 스크립트 폴더 기준 → 어디서 실행해도 동일)
# ──────────────────────────────────────────────────────────────────────
BASE_DIR = Path(__file__).resolve().parent
WIDE_XLSX = BASE_DIR / "oliveyoung_brand_rankings_wide.xlsx"
TEMPLATE_HTML = BASE_DIR / "_brand_rank_report_template.html"
OUTPUT_HTML = BASE_DIR / "올리브영_브세_순위리포트.html"
CHROME_PROFILE_DIR = BASE_DIR / "chrome_profile"  # 폴더 내부 전용 프로필(크롬 충돌 방지)

WEEKDAY_KOR = "월화수목금토일"  # date.weekday(): 0=월 … 6=일
WIDE_COLS = ["크롤링날짜", "요일"] + [f"{i}위" for i in range(1, 101)]

# ══════════════════════════════════════════════════════════════════════
# 1) 크롤링 → wide xlsx 누적
#    (selenium 은 크롤할 때만 지연 import → --no-crawl 은 selenium 불필요)
# ══════════════════════════════════════════════════════════════════════
RANK_URL = "https://m.oliveyoung.co.kr/m/mtn?menu=ranking&tab=brands&timeSaleDayFilter=tomorrow"
PAGE_LOAD_TIMEOUT = 25
SCROLL_STEP_RATIO = 0.45
SLEEP_AFTER_PARSE = 0.28
SLEEP_AFTER_SCROLL = 0.28
NO_NEW_COOLDOWN = 0.6
NO_NEW_BUMP_SEC = 3.0
MAX_DOWN_TRIES = 1600
UP_PASS_STEPS = 120


def _build_driver():
    from selenium import webdriver
    from selenium.webdriver.chrome.service import Service as ChromeService
    from selenium.webdriver.chrome.options import Options

    options = Options()
    options.add_argument("--start-maximized")
    options.add_argument("--disable-gpu")
    options.add_argument("--disable-dev-shm-usage")
    options.add_argument("--no-sandbox")
    options.add_argument("--disable-blink-features=AutomationControlled")
    options.add_experimental_option("excludeSwitches", ["enable-automation"])
    options.add_experimental_option("useAutomationExtension", False)
    options.add_experimental_option("mobileEmulation", {
        "deviceMetrics": {"width": 390, "height": 844, "pixelRatio": 3},
        "userAgent": ("Mozilla/5.0 (Linux; Android 12; SM-G996N) AppleWebKit/537.36 "
                      "(KHTML, like Gecko) Chrome/139.0.0.0 Mobile Safari/537.36"),
    })
    # 폴더 내부 전용 프로필 사용 → 사용자가 띄워둔 크롬과 충돌하지 않음
    CHROME_PROFILE_DIR.mkdir(exist_ok=True)
    options.add_argument(f"--user-data-dir={CHROME_PROFILE_DIR}")

    driver = webdriver.Chrome(options=options, service=ChromeService())
    driver.execute_cdp_cmd("Page.addScriptToEvaluateOnNewDocument", {
        "source": "Object.defineProperty(navigator, 'webdriver', {get: () => undefined});"
    })
    return driver


def _robust_scroll(driver, ratio, up=False):
    sign = -1 if up else 1
    js = r"""
    (function(ratio, up){
      var step = (ratio>1)?Math.floor(ratio):Math.floor(window.innerHeight*ratio);
      step = up ? -step : step;
      var winEl = document.scrollingElement || document.documentElement || document.body;
      var cand = up
        ? [document.querySelector('[data-virtuoso-scroller="true"]'), winEl].filter(Boolean)
        : [winEl, document.querySelector('[data-virtuoso-scroller="true"]'),
           document.querySelector('.swiper-slide-active'),
           document.querySelector('#main-inner-swiper-ranking')].filter(Boolean);
      for (var i=0;i<cand.length;i++){
        var el=cand[i], before=el.scrollTop||0, max=(el.scrollHeight-el.clientHeight);
        el.scrollTop = Math.max(0, Math.min(before+step, el.scrollHeight));
        var after=el.scrollTop||0;
        if (after!==before || (!up && max>0 && after>=max) || (up && after===0)) return true;
      }
      window.scrollBy(0, step);
      return true;
    })(arguments[0], arguments[1]);
    """
    try:
        return bool(driver.execute_script(js, ratio, up))
    except Exception:
        pass
    try:
        from selenium.webdriver.common.action_chains import ActionChains
        h = driver.get_window_size()["height"]
        ActionChains(driver).scroll_by_amount(0, sign * int(h * min(ratio, 1))).perform()
        return True
    except Exception:
        return False


def _goto_ranking(driver):
    from selenium.webdriver.common.by import By
    from selenium.webdriver.support.ui import WebDriverWait
    from selenium.webdriver.support import expected_conditions as EC

    log.info("브랜드 랭킹 페이지 접속 중…")
    driver.get(RANK_URL)
    WebDriverWait(driver, PAGE_LOAD_TIMEOUT).until(
        lambda d: d.execute_script("return document.readyState") == "complete")
    try:
        tab = WebDriverWait(driver, 5).until(
            EC.presence_of_element_located((By.CSS_SELECTOR, 'a[data-tab="brands"]')))
        if "TabItem_active" not in (tab.get_attribute("class") or ""):
            driver.execute_script("arguments[0].click()", tab)
            time.sleep(0.8)
    except Exception:
        pass
    WebDriverWait(driver, PAGE_LOAD_TIMEOUT).until(lambda d: (
        d.find_elements(By.CSS_SELECTOR, '[class^="BestBrandsList_brand__"]')
        or d.find_elements(By.CSS_SELECTOR, '[data-virtuoso-scroller="true"]')))
    try:
        sc = driver.find_element(By.CSS_SELECTOR, '[data-virtuoso-scroller="true"]')
        driver.execute_script("arguments[0].scrollTop = 0;", sc)
    except Exception:
        pass
    log.info("리스트 감지 완료.")


def _parse_visible(driver):
    from selenium.webdriver.common.by import By
    pairs = []
    for card in driver.find_elements(By.CSS_SELECTOR, '[class^="BestBrandsList_brand__"]'):
        try:
            rank = card.find_element(By.CSS_SELECTOR, '[class^="BestBrandsList_rank__"] strong').text.strip()
            name = card.find_element(By.CSS_SELECTOR, '[class^="BestBrandsList_header__"] p').text.strip()
            if rank.isdigit():
                pairs.append((int(rank), name))
        except Exception:
            continue
    return pairs


def _collect(driver):
    log.info("느리게 스크롤하며 수집 시작…")
    dedup, seen_max, last_new = {}, 0, time.time()
    for i in range(MAX_DOWN_TRIES):
        added = 0
        for r, n in _parse_visible(driver):
            if 1 <= r <= 100 and r not in dedup:
                dedup[r] = n
                added += 1
                seen_max = max(seen_max, r)
        if added:
            last_new = time.time()
        if i % 30 == 0:
            log.info("진행: %d개 수집, 최대랭크 %d", len(dedup), seen_max)
        if seen_max >= 100 and len(dedup) >= 60:
            log.info("100위 감지 → 보정 패스")
            time.sleep(0.8)
            break
        time.sleep(SLEEP_AFTER_PARSE)
        _robust_scroll(driver, SCROLL_STEP_RATIO)
        time.sleep(SLEEP_AFTER_SCROLL)
        if time.time() - last_new > NO_NEW_BUMP_SEC:
            time.sleep(NO_NEW_COOLDOWN)
            last_new = time.time()
    if seen_max >= 100:
        for _ in range(UP_PASS_STEPS):
            for r, n in _parse_visible(driver):
                if 1 <= r <= 100 and r not in dedup:
                    dedup[r] = n
            time.sleep(SLEEP_AFTER_PARSE)
            _robust_scroll(driver, SCROLL_STEP_RATIO * 0.9, up=True)
            time.sleep(SLEEP_AFTER_SCROLL)
            if len(dedup) >= 100:
                break
    return [(r, dedup[r]) for r in sorted(dedup)]


def _append_today(final):
    today = datetime.now()
    row = {"크롤링날짜": today.strftime("%Y-%m-%d"), "요일": WEEKDAY_KOR[today.weekday()]}
    for r, n in final:
        row[f"{r}위"] = n
    df_new = pd.DataFrame([row], columns=WIDE_COLS)
    if WIDE_XLSX.exists():
        try:
            df_old = pd.read_excel(WIDE_XLSX, dtype={"크롤링날짜": str})
            for c in WIDE_COLS:
                if c not in df_old.columns:
                    df_old[c] = None
            df_all = pd.concat([df_old[WIDE_COLS], df_new], ignore_index=True)
        except Exception as e:
            log.warning("기존 wide 읽기 실패(%s) → 새로 생성", e)
            df_all = df_new
    else:
        df_all = df_new
    df_all.to_excel(WIDE_XLSX, index=False)
    log.info("엑셀 누적 저장 → %s (총 %d행)", WIDE_XLSX.name, len(df_all))


def crawl_today():
    """오늘자 랭킹을 크롤링해 wide xlsx 에 한 줄 누적. 실패해도 예외 대신 False 반환."""
    driver = None
    try:
        driver = _build_driver()
        _goto_ranking(driver)
        final = _collect(driver)
        log.info("수집 개수: %d", len(final))
        if not final:
            log.warning("수집 결과가 비어있어 저장을 건너뜁니다.")
            return False
        _append_today(final)
        return True
    except Exception as e:
        log.error("크롤링 실패(%s) → 기존 데이터로 리포트만 생성합니다.", e)
        return False
    finally:
        try:
            if driver:
                driver.quit()
        except Exception:
            pass


# ══════════════════════════════════════════════════════════════════════
# 2) wide xlsx → 세일 기간별 period 구조
# ══════════════════════════════════════════════════════════════════════
def sale_key(d: date):
    """세일 기간 키. 말일(>=25일)에 시작하는 세일은 '다음 달' 세일로 간주.
    예) 2025-08-29~09-04 → (2025, 9) '25년 9월',  2025-11-30~12-24 → (2025, 12)."""
    y, m = d.year, d.month
    if d.day >= 25:
        m += 1
        if m == 13:
            m, y = 1, y + 1
    return (y, m)


def period_title(y, m):
    return f"{y % 100:02d}년 {m}월 올리브영 올영세일 브랜드 순위"


def _build_period(title, dates, weekdays, rank_by_day):
    """generate_brand_rank_report.build_period 와 동일한 출력 구조(템플릿 호환)."""
    n = len(dates)
    brand_rank_by_day = {}
    for di, dm in enumerate(rank_by_day):
        for rank, brand in dm.items():
            brand_rank_by_day.setdefault(brand, [None] * n)[di] = rank
    last_data_idx = max((i for i in range(n) if rank_by_day[i]), default=-1)
    rows = []
    for brand, ranks in brand_rank_by_day.items():
        latest = ranks[last_data_idx] if last_data_idx >= 0 else None
        rows.append({"brand": brand, "ranks": ranks, "latest_rank": latest})
    rows.sort(key=lambda x: (x["latest_rank"] is None,
                             x["latest_rank"] if x["latest_rank"] is not None else 9999))
    return {"title": title, "dates": dates, "weekdays": weekdays,
            "last_data_idx": last_data_idx, "rows": rows}


def load_periods():
    if not WIDE_XLSX.exists():
        raise SystemExit(f"데이터 파일이 없습니다: {WIDE_XLSX}")
    df = pd.read_excel(WIDE_XLSX, dtype={"크롤링날짜": str})

    groups = {}  # (y,m) -> list[(date_str, date, row)]
    for _, row in df.iterrows():
        ds = str(row["크롤링날짜"]).strip()[:10]
        try:
            d = datetime.strptime(ds, "%Y-%m-%d").date()
        except ValueError:
            continue
        groups.setdefault(sale_key(d), []).append((ds, d, row))

    periods = []
    for (y, m), items in groups.items():
        items.sort(key=lambda x: x[0])
        dates = [it[0] for it in items]
        weekdays = [WEEKDAY_KOR[it[1].weekday()] for it in items]
        rank_by_day = []
        for _, _, row in items:
            dm = {}
            for rank in range(1, 101):
                b = row.get(f"{rank}위")
                if b is None or (isinstance(b, float) and pd.isna(b)) or not str(b).strip():
                    continue
                dm[rank] = str(b).strip()
            rank_by_day.append(dm)
        periods.append(_build_period(period_title(y, m), dates, weekdays, rank_by_day))

    periods.sort(key=lambda p: p["dates"][0] if p["dates"] else "9999")
    for p in periods:
        log.info("  - %s: 브랜드 %d개, 날짜 %d일(%s~%s)", p["title"], len(p["rows"]),
                 len(p["dates"]), p["dates"][0], p["dates"][-1])
    return periods


# ══════════════════════════════════════════════════════════════════════
# 3) HTML 생성
# ══════════════════════════════════════════════════════════════════════
def render_html(periods):
    if not TEMPLATE_HTML.exists():
        raise SystemExit(f"템플릿이 없습니다: {TEMPLATE_HTML}")
    tpl = TEMPLATE_HTML.read_text(encoding="utf-8")
    html = tpl.replace("/*__PERIODS_JSON__*/", json.dumps(periods, ensure_ascii=False))
    OUTPUT_HTML.write_text(html, encoding="utf-8")
    log.info("HTML 생성 완료 → %s", OUTPUT_HTML.name)
    return html


# ══════════════════════════════════════════════════════════════════════
# 4) GitHub Pages 배포
# ══════════════════════════════════════════════════════════════════════
GITHUB_API = "https://api.github.com"
BRANDRANK_CONFIG_FILE = BASE_DIR / "github_config_brandrank.json"
LEGACY_CONFIG_FILE = BASE_DIR / "github_config.json"
DEFAULT_REPO = "oliveyoung-brand-sale-rank"
BRANCH = "main"
PATH_IN_REPO = "index.html"

SOURCE_FILES_TO_PUBLISH = [
    (BASE_DIR / "oliveyoung_brand_rank_report.py", "oliveyoung_brand_rank_report.py"),
    (BASE_DIR / "_brand_rank_report_template.html", "_brand_rank_report_template.html"),
    (BASE_DIR / "BRAND_RANK_README.md", "README.md"),
]


def load_deploy_config():
    token = os.getenv("GITHUB_TOKEN", "").strip()
    repo = os.getenv("GITHUB_REPO", "").strip()
    owner = os.getenv("GITHUB_OWNER", "").strip()
    cfg = {}
    if BRANDRANK_CONFIG_FILE.exists():
        try:
            cfg = json.loads(BRANDRANK_CONFIG_FILE.read_text(encoding="utf-8"))
        except Exception as e:
            log.error("github_config_brandrank.json 읽기 실패: %s", e)
    token = token or str(cfg.get("token", "")).strip()
    if not token and LEGACY_CONFIG_FILE.exists():
        try:
            token = str(json.loads(LEGACY_CONFIG_FILE.read_text(encoding="utf-8")).get("token", "")).strip()
            if token:
                log.info("github_config.json(랭킹 대시보드용) 토큰 재사용")
        except Exception as e:
            log.error("github_config.json 읽기 실패: %s", e)
    repo = repo or str(cfg.get("repo", "")).strip() or DEFAULT_REPO
    owner = owner or str(cfg.get("owner", "")).strip()
    return token, repo, owner, cfg


def save_deploy_config(cfg, **updates):
    cfg.update(updates)
    BRANDRANK_CONFIG_FILE.write_text(json.dumps(cfg, ensure_ascii=False, indent=2), encoding="utf-8")


def gh(method, path, token, **kw):
    headers = kw.pop("headers", {})
    headers.update({"Authorization": f"Bearer {token}",
                    "Accept": "application/vnd.github+json",
                    "X-GitHub-Api-Version": "2022-11-28"})
    return requests.request(method, f"{GITHUB_API}{path}", headers=headers, timeout=60, **kw)


def ensure_repo(token, owner, repo, private=False):
    r = gh("GET", f"/repos/{owner}/{repo}", token)
    if r.status_code == 200:
        return True
    if r.status_code == 404:
        log.info("저장소 없음 → 생성(%s): %s/%s", "private" if private else "public", owner, repo)
        c = gh("POST", "/user/repos", token, json={
            "name": repo, "private": private, "auto_init": True,
            "description": "올리브영 올영세일(브세) TOP100 브랜드 순위 리포트 (자동 갱신)"})
        if c.status_code in (200, 201):
            time.sleep(2)
            return True
        log.error("저장소 생성 실패 status=%s: %s", c.status_code, c.text[:300])
        return False
    log.error("저장소 확인 실패 status=%s: %s", r.status_code, r.text[:300])
    return False


def put_file(token, owner, repo, content_text, path=PATH_IN_REPO, commit_message=None):
    sha = None
    g = gh("GET", f"/repos/{owner}/{repo}/contents/{path}?ref={BRANCH}", token)
    if g.status_code == 200:
        sha = g.json().get("sha")
    payload = {"message": commit_message or f"update {path} {time.strftime('%Y-%m-%d %H:%M')}",
               "content": base64.b64encode(content_text.encode("utf-8")).decode("ascii"),
               "branch": BRANCH}
    if sha:
        payload["sha"] = sha
    p = gh("PUT", f"/repos/{owner}/{repo}/contents/{path}", token, json=payload)
    if p.status_code in (200, 201):
        return True
    log.error("파일 커밋 실패(%s) status=%s: %s", path, p.status_code, p.text[:300])
    return False


def push_source_files(token, owner, repo):
    for local_path, repo_path in SOURCE_FILES_TO_PUBLISH:
        if not local_path.exists():
            log.warning("소스 파일 없음, 건너뜀: %s", local_path.name)
            continue
        if put_file(token, owner, repo, local_path.read_text(encoding="utf-8"),
                    path=repo_path, commit_message=f"update {repo_path} {time.strftime('%Y-%m-%d %H:%M')}"):
            log.info("소스 커밋 완료: %s", repo_path)


def ensure_pages(token, owner, repo):
    r = gh("GET", f"/repos/{owner}/{repo}/pages", token)
    if r.status_code == 200:
        return r.json().get("html_url", "")
    c = gh("POST", f"/repos/{owner}/{repo}/pages", token,
           json={"source": {"branch": BRANCH, "path": "/"}})
    if c.status_code in (200, 201):
        return c.json().get("html_url", "")
    if c.status_code == 409:
        r2 = gh("GET", f"/repos/{owner}/{repo}/pages", token)
        return r2.json().get("html_url", "") if r2.status_code == 200 else ""
    log.warning("Pages 활성화 응답 status=%s: %s", c.status_code, c.text[:200])
    return ""


def deploy_to_github_pages(html_text):
    token, repo, owner, cfg = load_deploy_config()
    if not token:
        log.warning("GitHub 토큰 없음 → 배포 건너뜀 (HTML 은 생성됨).")
        return "skip"
    if not owner:
        u = gh("GET", "/user", token)
        if u.status_code != 200:
            log.error("GitHub 사용자 조회 실패 status=%s", u.status_code)
            return False
        owner = u.json().get("login", "")
        save_deploy_config(cfg, token=token, repo=repo, owner=owner)
    if not ensure_repo(token, owner, repo):
        return False
    if not put_file(token, owner, repo, html_text):
        return False
    log.info("index.html 커밋 완료 (%s/%s)", owner, repo)
    push_source_files(token, owner, repo)
    url = ensure_pages(token, owner, repo) or f"https://{owner}.github.io/{repo}/"
    log.info("배포 완료 → %s (반영까지 최대 1~2분)", url)
    save_deploy_config(cfg, token=token, repo=repo, owner=owner, pages_url=url)
    return True


# ══════════════════════════════════════════════════════════════════════
def main():
    ap = argparse.ArgumentParser(description="올리브영 브세 브랜드 순위 올인원(크롤→생성→배포)")
    ap.add_argument("--no-crawl", action="store_true", help="오늘 크롤링을 건너뛴다")
    ap.add_argument("--no-deploy", action="store_true", help="GitHub 배포를 건너뛴다")
    args = ap.parse_args()

    if args.no_crawl:
        log.info("[1/3] 크롤링 건너뜀(--no-crawl)")
    else:
        log.info("[1/3] 오늘자 랭킹 크롤링")
        crawl_today()

    log.info("[2/3] 리포트 생성")
    periods = load_periods()
    if not periods:
        raise SystemExit("세일 기간을 찾지 못했습니다. wide 엑셀을 확인하세요.")
    html = render_html(periods)

    if args.no_deploy:
        log.info("[3/3] 배포 건너뜀(--no-deploy). 로컬 파일: %s", OUTPUT_HTML)
    else:
        log.info("[3/3] GitHub Pages 배포")
        deploy_to_github_pages(html)


if __name__ == "__main__":
    main()
