#!/usr/bin/env python3
from __future__ import annotations

import argparse
import atexit
import csv
import random
import re
import sys
import time
from dataclasses import dataclass
from pathlib import Path
from typing import Dict, Iterable, List, Optional
from urllib.parse import urlencode, urljoin

import browser_cookie3
import requests
from bs4 import BeautifulSoup, Tag
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from playwright.sync_api import Browser, BrowserContext, Page, Playwright, sync_playwright


BASE_URL = "https://book.douban.com"
PAGE_SIZE = 30
PUBLIC_SORTS = ("time", "title", "rating")
ROOT = Path(__file__).resolve().parent
CACHE_DIR = ROOT / "cache"
OUTPUT_DIR = ROOT / "outputs"

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/135.0.0.0 Safari/537.36"
    ),
    "Accept": (
        "text/html,application/xhtml+xml,application/xml;q=0.9,"
        "image/avif,image/webp,image/apng,*/*;q=0.8"
    ),
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
    "Cache-Control": "no-cache",
    "Pragma": "no-cache",
    "Referer": f"{BASE_URL}/",
    "Upgrade-Insecure-Requests": "1",
}

FIELDNAMES = [
    "编号",
    "书名",
    "ISBN",
    "作者",
    "译者",
    "出版社",
    "出品方/出版公司",
    "豆瓣评分",
    "读完时间",
    "我的评价",
    "豆瓣链接",
]

AUTHOR_LOOKUP_TIMEOUT = 20


class ProgressPrinter:
    def __init__(self) -> None:
        self.inline_active = False

    def _finish_inline(self) -> None:
        if self.inline_active:
            sys.stdout.write("\n")
            sys.stdout.flush()
            self.inline_active = False

    def status(self, message: str) -> None:
        self._finish_inline()
        print(message, flush=True)

    def update(self, stage: str, current: int, total: int, detail: str = "") -> None:
        total = max(total, 1)
        current = min(max(current, 0), total)
        percent = current / total
        width = 24
        filled = int(width * percent)
        bar = "#" * filled + "-" * (width - filled)
        text = f"\r[{stage}] [{bar}] {percent * 100:6.2f}% ({current}/{total})"
        if detail:
            text += f" {detail}"
        sys.stdout.write(text)
        sys.stdout.flush()
        self.inline_active = True
        if current >= total:
            self._finish_inline()


def normalize_space(value: str) -> str:
    value = value.replace("\xa0", " ")
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def safe_slug(value: str) -> str:
    return re.sub(r"[^A-Za-z0-9._-]+", "_", value.strip()) or "douban_books"


def normalize_user_identifier(raw: str) -> str:
    text = raw.strip()
    match = re.search(r"/people/([^/]+)/", text)
    if match:
        return match.group(1)
    return text.strip("/")


def is_challenge_page(html: str) -> bool:
    markers = (
        "<title>豆瓣</title>",
        'id="sec"',
        "点我继续浏览",
        "正在处理,请稍候",
    )
    return all(marker in html for marker in markers[:3]) or (
        markers[0] in html and markers[3] in html
    )


def canonical_book_text(value: str) -> str:
    return re.sub(r"[^0-9a-z\u4e00-\u9fff]+", "", value.lower())


def titles_confident_match(left: str, right: str) -> bool:
    a = canonical_book_text(left)
    b = canonical_book_text(right)
    return bool(a and b and (a in b or b in a))


@dataclass
class CollectItem:
    subject_id: str
    subject_url: str
    title: str
    finished_date: str
    my_comment: str
    source_sort: str


class DoubanScraper:
    def __init__(
        self,
        user_id: str,
        refresh: bool = False,
        cookie_file: Optional[str] = None,
    ) -> None:
        self.user_id = normalize_user_identifier(user_id)
        if not self.user_id:
            raise ValueError("Douban user id cannot be empty.")

        self.user_slug = safe_slug(self.user_id)
        self.user_path = f"/people/{self.user_id}/collect"
        self.refresh = refresh
        self.cookie_file = str(Path(cookie_file).expanduser()) if cookie_file else None

        self.session = requests.Session()
        self.session.headers.update(HEADERS)

        self.random = random.Random(20260423)
        self.request_count = 0
        self.browser_fetch_count = 0
        self.is_authenticated = False
        self.playwright: Optional[Playwright] = None
        self.browser: Optional[Browser] = None
        self.browser_context: Optional[BrowserContext] = None
        self.browser_page: Optional[Page] = None
        atexit.register(self.close_browser)

        self.public_list_cache_dir = CACHE_DIR / "collect_pages" / self.user_slug
        self.auth_list_cache_dir = CACHE_DIR / "auth_collect_pages" / self.user_slug
        self.public_subject_cache_dir = CACHE_DIR / "subjects"
        self.auth_subject_cache_dir = CACHE_DIR / "auth_subjects"
        self.output_dir = OUTPUT_DIR / self.user_slug
        self.report_path = self.output_dir / f"{self.user_slug}_public_gap_report.txt"

        self.ensure_dirs()
        self.load_chrome_cookies()

    def ensure_dirs(self) -> None:
        self.public_list_cache_dir.mkdir(parents=True, exist_ok=True)
        self.auth_list_cache_dir.mkdir(parents=True, exist_ok=True)
        self.public_subject_cache_dir.mkdir(parents=True, exist_ok=True)
        self.auth_subject_cache_dir.mkdir(parents=True, exist_ok=True)
        self.output_dir.mkdir(parents=True, exist_ok=True)

    def load_chrome_cookies(self) -> None:
        try:
            cookie_jar = browser_cookie3.chrome(
                domain_name="douban.com",
                cookie_file=self.cookie_file,
            )
            cookies = list(cookie_jar)
            if cookies:
                self.session.cookies.update(cookie_jar)
                self.is_authenticated = any(
                    cookie.name in {"dbcl2", "ck", "frodotk_db"} for cookie in cookies
                )
                source = self.cookie_file or "默认 Chrome Profile"
                print(
                    f"[登录态] 已从{source}读取 {len(cookies)} 个 Cookie；"
                    f"已登录豆瓣={self.is_authenticated}",
                    flush=True,
                )
        except Exception as exc:  # noqa: BLE001
            print(f"[登录态] 读取 Chrome Cookie 失败：{exc}", flush=True)

    def polite_sleep(self, browser_mode: bool = False) -> None:
        self.request_count += 1
        if browser_mode:
            self.browser_fetch_count += 1
            time.sleep(self.random.uniform(1.1, 2.2))
            if self.browser_fetch_count % 15 == 0:
                time.sleep(self.random.uniform(6.0, 12.0))
            if self.browser_fetch_count % 80 == 0:
                time.sleep(self.random.uniform(40.0, 70.0))
            return

        if self.is_authenticated:
            time.sleep(self.random.uniform(0.75, 1.35))
            if self.request_count % 25 == 0:
                time.sleep(self.random.uniform(3.0, 6.0))
        else:
            time.sleep(self.random.uniform(0.35, 0.85))
            if self.request_count % 20 == 0:
                time.sleep(self.random.uniform(1.2, 2.2))

    def ensure_browser(self) -> None:
        if self.browser_page is not None:
            return

        self.playwright = sync_playwright().start()
        self.browser = self.playwright.chromium.launch(channel="chrome", headless=True)
        self.browser_context = self.browser.new_context(
            locale="zh-CN",
            user_agent=HEADERS["User-Agent"],
        )
        self.browser_context.route(
            "**/*",
            lambda route: route.abort()
            if route.request.resource_type in {"image", "font", "media", "stylesheet"}
            else route.continue_(),
        )
        self.browser_page = self.browser_context.new_page()
        self.browser_page.set_default_navigation_timeout(60_000)

    def close_browser(self) -> None:
        if self.browser_page is not None:
            self.browser_page.close()
            self.browser_page = None
        if self.browser_context is not None:
            self.browser_context.close()
            self.browser_context = None
        if self.browser is not None:
            self.browser.close()
            self.browser = None
        if self.playwright is not None:
            self.playwright.stop()
            self.playwright = None

    def fetch_via_browser(self, url: str, cache_path: Path) -> str:
        last_error: Optional[Exception] = None
        for attempt in range(1, 9):
            try:
                self.ensure_browser()
                response = self.browser_page.goto(url, wait_until="domcontentloaded")
                status = response.status if response else None

                if status == 200:
                    html = self.browser_page.content()
                    if is_challenge_page(html):
                        last_error = RuntimeError(f"Challenge page returned for {url}")
                        cooldown = min(600, attempt * 90 + self.random.uniform(20, 50))
                        print(
                            f"[浏览器重试] 遇到挑战页：{url}；等待 {cooldown:.1f} 秒后重试",
                            file=sys.stderr,
                            flush=True,
                        )
                        self.close_browser()
                        time.sleep(cooldown)
                        continue
                    cache_path.write_text(html, encoding="utf-8")
                    self.polite_sleep(browser_mode=True)
                    return html

                last_error = RuntimeError(f"Browser fetch got status {status} for {url}")
                if status in {403, 429}:
                    cooldown = min(600, attempt * 75 + self.random.uniform(10, 35))
                    print(
                        f"[浏览器重试] {url} 返回状态码 {status}；等待 {cooldown:.1f} 秒后重试",
                        file=sys.stderr,
                        flush=True,
                    )
                    self.close_browser()
                    time.sleep(cooldown)
                    continue
            except Exception as exc:  # noqa: BLE001
                last_error = exc

            wait = min(120, attempt * 20 + self.random.uniform(3, 10))
            print(
                f"[浏览器重试] 第 {attempt} 次请求异常：{url}；等待 {wait:.1f} 秒后重试",
                file=sys.stderr,
                flush=True,
            )
            self.close_browser()
            time.sleep(wait)

        raise RuntimeError(f"Browser fetch failed for {url}: {last_error}") from last_error

    def fetch(self, url: str, cache_path: Path, prefer_browser: bool = False) -> str:
        if not self.refresh and cache_path.exists():
            return cache_path.read_text(encoding="utf-8")

        if prefer_browser:
            return self.fetch_via_browser(url, cache_path)

        last_error: Optional[Exception] = None
        for attempt in range(1, 6):
            try:
                response = self.session.get(url, timeout=25)
                if response.status_code == 200:
                    response.encoding = response.apparent_encoding or "utf-8"
                    html = response.text
                    cache_path.write_text(html, encoding="utf-8")
                    self.polite_sleep()
                    return html
                last_error = RuntimeError(f"HTTP {response.status_code} for {url}")
            except Exception as exc:  # noqa: BLE001
                last_error = exc

            wait = min(20, 2**attempt + self.random.uniform(0.2, 1.1))
            print(
                f"[请求重试] 第 {attempt} 次请求失败：{url}；等待 {wait:.1f} 秒后重试",
                file=sys.stderr,
                flush=True,
            )
            time.sleep(wait)

        raise RuntimeError(f"Failed to fetch {url}: {last_error}") from last_error

    def list_cache_path(self, sort: str, start: int) -> Path:
        base_dir = self.auth_list_cache_dir if self.is_authenticated else self.public_list_cache_dir
        return base_dir / f"{sort}_start_{start:03d}.html"

    def subject_cache_path(self, subject_id: str) -> Path:
        base_dir = self.auth_subject_cache_dir if self.is_authenticated else self.public_subject_cache_dir
        return base_dir / f"{subject_id}.html"

    def collect_page_url(self, sort: str, start: int) -> str:
        params = {
            "sort": sort,
            "start": start,
            "mode": "list",
        }
        if sort == "time":
            params["rating"] = "all"
            params["filter"] = "all"
        else:
            params["tags_sort"] = "count"
        return f"{BASE_URL}{self.user_path}?{urlencode(params)}"

    def fetch_collect_page(self, sort: str, start: int) -> str:
        return self.fetch(self.collect_page_url(sort, start), self.list_cache_path(sort, start))

    def fetch_subject_page(self, subject_id: str, subject_url: str) -> str:
        return self.fetch(
            subject_url,
            self.subject_cache_path(subject_id),
            prefer_browser=not self.is_authenticated,
        )


def split_info_lines(info: Tag) -> Iterable[str]:
    chunk: List[object] = []
    for child in info.children:
        if isinstance(child, Tag) and child.name == "br":
            if chunk:
                text = " ".join(
                    item.get_text(" ", strip=True) if isinstance(item, Tag) else str(item).strip()
                    for item in chunk
                )
                text = normalize_space(text)
                if text:
                    yield text
                chunk = []
            continue
        chunk.append(child)

    if chunk:
        text = " ".join(
            item.get_text(" ", strip=True) if isinstance(item, Tag) else str(item).strip()
            for item in chunk
        )
        text = normalize_space(text)
        if text:
            yield text


def parse_key_value_lines(info: Optional[Tag]) -> Dict[str, str]:
    result: Dict[str, str] = {}
    if not info:
        return result

    for line in split_info_lines(info):
        match = re.match(r"^([^:：]+)\s*[:：]\s*(.*)$", line)
        if not match:
            continue
        key = normalize_space(match.group(1))
        value = normalize_space(match.group(2))
        result[key] = value
    return result


def extract_title(soup: BeautifulSoup) -> str:
    node = soup.select_one('span[property="v:itemreviewed"]')
    if node:
        return normalize_space(node.get_text(" ", strip=True))
    title = soup.title.get_text(" ", strip=True) if soup.title else ""
    return normalize_space(title.replace("(豆瓣)", ""))


def extract_douban_rating(soup: BeautifulSoup) -> str:
    node = soup.select_one('strong[property="v:average"]')
    return normalize_space(node.get_text()) if node else ""


def extract_collect_items(html: str, source_sort: str) -> List[CollectItem]:
    soup = BeautifulSoup(html, "lxml")
    items: List[CollectItem] = []

    for li in soup.select("li.item"):
        title_link = li.select_one(".title a")
        if not title_link:
            continue

        subject_url = urljoin(BASE_URL, title_link.get("href", "").strip())
        title = normalize_space(title_link.get_text(" ", strip=True))
        match = re.search(r"/subject/(\d+)/", subject_url)
        if not match:
            raise RuntimeError(f"Unable to extract subject id from {subject_url}")
        subject_id = match.group(1)

        date_node = li.select_one(".date")
        finished_date = ""
        if date_node:
            date_match = re.search(
                r"\b(\d{4}-\d{2}-\d{2})\b",
                normalize_space(date_node.get_text(" ", strip=True)),
            )
            finished_date = date_match.group(1) if date_match else ""

        comment_node = li.select_one(".comment")
        my_comment = normalize_space(comment_node.get_text(" ", strip=True)) if comment_node else ""

        items.append(
            CollectItem(
                subject_id=subject_id,
                subject_url=subject_url,
                title=title,
                finished_date=finished_date,
                my_comment=my_comment,
                source_sort=source_sort,
            )
        )

    return items


def parse_subject(html: str, collect_item: CollectItem) -> Dict[str, str]:
    soup = BeautifulSoup(html, "lxml")
    info = parse_key_value_lines(soup.select_one("#info"))

    author = info.get("作者") or info.get("编者") or info.get("主编") or ""
    row = {
        "书名": extract_title(soup),
        "ISBN": info.get("ISBN", ""),
        "作者": author,
        "译者": info.get("译者", ""),
        "出版社": info.get("出版社", ""),
        "出品方/出版公司": info.get("出品方", "") or info.get("出版公司", ""),
        "豆瓣评分": extract_douban_rating(soup),
        "读完时间": collect_item.finished_date,
        "我的评价": collect_item.my_comment,
        "豆瓣链接": collect_item.subject_url,
    }

    if row["书名"] in {"条目不存在", "页面不存在", ""}:
        row["书名"] = collect_item.title

    return {key: normalize_space(value) for key, value in row.items()}


def extract_total_count(html: str) -> int:
    match = re.search(r"读过的书\((\d+)\)", html)
    if not match:
        raise RuntimeError("Unable to locate total book count on collect page.")
    return int(match.group(1))


def merge_collect_item(existing: CollectItem, new: CollectItem) -> CollectItem:
    finished_date = existing.finished_date or new.finished_date
    my_comment = existing.my_comment or new.my_comment
    source_sort = existing.source_sort if existing.source_sort == "time" else new.source_sort
    return CollectItem(
        subject_id=existing.subject_id,
        subject_url=existing.subject_url,
        title=existing.title or new.title,
        finished_date=finished_date,
        my_comment=my_comment,
        source_sort=source_sort,
    )


def validate_rows(rows: List[Dict[str, str]]) -> None:
    seen = set()
    for row in rows:
        key = row["豆瓣链接"]
        if key in seen:
            raise RuntimeError(f"Duplicate subject found: {key}")
        seen.add(key)


def export_csv(rows: List[Dict[str, str]], output_csv: Path) -> None:
    with output_csv.open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.DictWriter(f, fieldnames=FIELDNAMES)
        writer.writeheader()
        for index, row in enumerate(rows, start=1):
            writer.writerow({"编号": index, **row})


def export_xlsx(rows: List[Dict[str, str]], output_xlsx: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "Books"
    ws.freeze_panes = "A2"
    ws.append(FIELDNAMES)

    header_fill = PatternFill(fill_type="solid", fgColor="E8F0FE")
    header_font = Font(bold=True)
    header_alignment = Alignment(vertical="center", wrap_text=True)

    for col_idx, title in enumerate(FIELDNAMES, start=1):
        cell = ws.cell(row=1, column=col_idx, value=title)
        cell.fill = header_fill
        cell.font = header_font
        cell.alignment = header_alignment

    for index, row in enumerate(rows, start=1):
        values = [
            index,
            row["书名"],
            row["ISBN"],
            row["作者"],
            row["译者"],
            row["出版社"],
            row["出品方/出版公司"],
            row["豆瓣评分"],
            row["读完时间"],
            row["我的评价"],
            row["豆瓣链接"],
        ]
        ws.append(values)

    widths = {
        "A": 8,
        "B": 36,
        "C": 18,
        "D": 32,
        "E": 18,
        "F": 20,
        "G": 20,
        "H": 10,
        "I": 14,
        "J": 48,
        "K": 34,
    }
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width

    for row_idx in range(2, len(rows) + 2):
        ws[f"C{row_idx}"].number_format = "@"
        ws[f"C{row_idx}"].value = str(ws[f"C{row_idx}"].value or "")
        ws[f"I{row_idx}"].number_format = "@"
        ws[f"I{row_idx}"].value = str(ws[f"I{row_idx}"].value or "")
        ws[f"K{row_idx}"].hyperlink = ws[f"K{row_idx}"].value
        ws[f"K{row_idx}"].style = "Hyperlink"
        for col in ("B", "D", "E", "F", "G", "J", "K"):
            ws[f"{col}{row_idx}"].alignment = Alignment(vertical="top", wrap_text=True)

    ws.auto_filter.ref = f"A1:K{len(rows) + 1}"
    output_xlsx.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_xlsx)


def enrich_missing_authors(rows: List[Dict[str, str]]) -> int:
    session = requests.Session()
    updated = 0

    for row in rows:
        if row["作者"] or not row["ISBN"]:
            continue

        try:
            response = session.get(
                "https://www.googleapis.com/books/v1/volumes",
                params={"q": f"isbn:{row['ISBN']}"},
                timeout=AUTHOR_LOOKUP_TIMEOUT,
            )
            response.raise_for_status()
            items = response.json().get("items", [])
        except Exception:
            continue

        for item in items:
            volume = item.get("volumeInfo", {})
            identifiers = volume.get("industryIdentifiers") or []
            isbn_hits = {
                identifier.get("identifier", "")
                for identifier in identifiers
                if identifier.get("type") in {"ISBN_10", "ISBN_13"}
            }
            authors = volume.get("authors") or []
            title = volume.get("title", "")

            if row["ISBN"] not in isbn_hits:
                continue
            if not authors or not titles_confident_match(row["书名"], title):
                continue

            row["作者"] = " / ".join(authors)
            updated += 1
            break

    return updated


def write_gap_report(report_path: Path, total: int, visible_count: int) -> None:
    missing_count = total - visible_count
    report_path.write_text(
        "\n".join(
            [
                f"豆瓣页面显示总数: {total}",
                f"未登录可见总数: {visible_count}",
                f"缺口: {missing_count}",
                "",
                "说明:",
                "1. 匿名模式下已分别抓取按时间、按标题、按评价三个排序并做并集。",
                "2. 若 visible_count 小于 total，说明未登录可见页面没有完整暴露所有收藏。",
                "3. 要拿到完整个人阅读记录，建议先在本机 Chrome 登录豆瓣，再运行本程序。",
            ]
        ),
        encoding="utf-8",
    )


def default_output_path(scraper: DoubanScraper, total_count: int) -> Path:
    return scraper.output_dir / f"{scraper.user_slug}_books_{total_count}.xlsx"


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Export a Douban user's read-book list to Excel."
    )
    parser.add_argument(
        "--user",
        required=True,
        help="Douban people id or collect URL, e.g. spookfox or https://book.douban.com/people/spookfox/collect",
    )
    parser.add_argument(
        "--cookie-file",
        default=None,
        help="Optional Chrome Cookies file path. Useful when the Douban login is in a non-default Chrome profile.",
    )
    parser.add_argument(
        "--output",
        default=None,
        help="Optional output .xlsx path.",
    )
    parser.add_argument(
        "--also-csv",
        action="store_true",
        help="Also export a CSV alongside the XLSX.",
    )
    parser.add_argument(
        "--limit",
        type=int,
        default=None,
        help="Only scrape the first N books for smoke testing.",
    )
    parser.add_argument(
        "--refresh",
        action="store_true",
        help="Ignore local cache and fetch fresh HTML from Douban.",
    )
    parser.add_argument(
        "--no-author-enrichment",
        action="store_true",
        help="Disable conservative ISBN-based author enrichment for rows where Douban itself omits the author.",
    )
    return parser.parse_args()


def main() -> None:
    args = parse_args()
    progress = ProgressPrinter()
    progress.status("[开始] 初始化抓取任务")
    scraper = DoubanScraper(
        user_id=args.user,
        refresh=args.refresh,
        cookie_file=args.cookie_file,
    )

    progress.status(f"[步骤 1/5] 读取用户书单首页：{scraper.user_id}")
    first_page_html = scraper.fetch_collect_page("time", 0)
    total = extract_total_count(first_page_html)
    starts = list(range(0, total, PAGE_SIZE))
    merged_items: Dict[str, CollectItem] = {}
    time_order: List[str] = []

    active_sorts = ("time",) if scraper.is_authenticated else PUBLIC_SORTS
    progress.status(
        f"[步骤 2/5] 抓取书单列表页，共 {total} 本；"
        f"模式={'登录态完整抓取' if scraper.is_authenticated else '公开页并集抓取'}"
    )
    for sort in active_sorts:
        sort_items_count = 0
        sort_name = {"time": "按时间", "title": "按标题", "rating": "按评价"}.get(sort, sort)
        for idx, start in enumerate(starts, start=1):
            html = first_page_html if sort == "time" and start == 0 else scraper.fetch_collect_page(sort, start)
            page_items = extract_collect_items(html, sort)
            sort_items_count += len(page_items)
            for item in page_items:
                if item.subject_id not in merged_items:
                    merged_items[item.subject_id] = item
                    if sort == "time":
                        time_order.append(item.subject_id)
                else:
                    merged_items[item.subject_id] = merge_collect_item(merged_items[item.subject_id], item)
            progress.update(
                f"列表抓取-{sort_name}",
                idx,
                len(starts),
                f"当前页 {len(page_items)} 本，去重后累计 {len(merged_items)} 本",
            )

        progress.status(
            f"[列表完成] {sort_name}抓取结束：该排序页共看到 {sort_items_count} 条，"
            f"去重后累计 {len(merged_items)} 本"
        )

    all_items = list(merged_items.values())
    time_order_set = set(time_order)
    extra_items = [item for item in all_items if item.subject_id not in time_order_set]
    extra_items.sort(key=lambda item: (item.finished_date, item.subject_id), reverse=True)
    ordered_items = [merged_items[subject_id] for subject_id in time_order] + extra_items

    visible_count = len(ordered_items)
    if not scraper.is_authenticated and visible_count < total:
        write_gap_report(scraper.report_path, total=total, visible_count=visible_count)
        progress.status(
            f"[提示] 当前未登录可见 {visible_count}/{total} 本；缺口报告已写入 {scraper.report_path}"
        )

    target_items = ordered_items[: args.limit] if args.limit else ordered_items
    if args.limit:
        progress.status(f"[步骤 3/5] 已启用测试模式，只抓前 {len(target_items)} 本图书详情")
    else:
        progress.status(f"[步骤 3/5] 开始抓取图书详情，共 {len(target_items)} 本")
    rows: List[Dict[str, str]] = []
    for index, collect_item in enumerate(target_items, start=1):
        subject_html = scraper.fetch_subject_page(collect_item.subject_id, collect_item.subject_url)
        rows.append(parse_subject(subject_html, collect_item))

        missing_isbn = sum(1 for item in rows if not item["ISBN"])
        progress.update(
            "详情抓取",
            index,
            len(target_items),
            f"当前《{collect_item.title[:18]}{'...' if len(collect_item.title) > 18 else ''}》；暂缺 ISBN {missing_isbn} 本",
        )

    if not args.no_author_enrichment:
        progress.status("[步骤 4/5] 补全缺失作者信息（仅对 ISBN 精确命中且书名匹配的条目）")
        updated = enrich_missing_authors(rows)
        progress.status(f"[补全完成] 通过 ISBN 保守补全作者 {updated} 条")
    else:
        progress.status("[步骤 4/5] 已跳过作者补全")

    if not args.limit:
        validate_rows(rows)

    progress.status("[步骤 5/5] 生成 Excel 文件")
    output_xlsx = (
        Path(args.output).expanduser().resolve()
        if args.output
        else default_output_path(scraper, len(rows))
    )
    export_xlsx(rows, output_xlsx)

    if args.also_csv:
        export_csv(rows, output_xlsx.with_suffix(".csv"))

    missing_isbn = sum(1 for row in rows if not row["ISBN"])
    missing_author = sum(1 for row in rows if not row["作者"])
    missing_rating = sum(1 for row in rows if not row["豆瓣评分"])

    progress.status(f"[完成] 共导出 {len(rows)} 本，文件已写入：{output_xlsx}")
    progress.status(
        f"[结果摘要] 缺失 ISBN {missing_isbn} 本；缺失作者 {missing_author} 本；缺失豆瓣评分 {missing_rating} 本"
    )


if __name__ == "__main__":
    main()
