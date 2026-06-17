import html as html_lib
import os
import re
import sys
import tempfile
import threading
import time
from collections import deque
from concurrent.futures import ThreadPoolExecutor, as_completed
from dataclasses import dataclass
from io import BytesIO
from typing import Iterable
from urllib.parse import urljoin, urlparse, urlunparse

import requests
from openpyxl import Workbook
from openpyxl.drawing.image import Image as XLImage
from openpyxl.styles import Alignment, Font
from PIL import Image as PILImage


ROOT_CATEGORY_NAME = "생활가전"
ROOT_CATEGORY_URL = "https://www.coupang.com/np/categories/178627"
FIRECRAWL_URL = "https://api.firecrawl.dev/v1/scrape"
MAX_PRODUCTS_PER_CATEGORY = 10
OUTPUT_XLSX = "coupang_category_report.xlsx"

MANUAL_CATEGORY_CHILDREN = {
    "https://www.coupang.com/np/categories/178627": [
        ("공기청정기", "https://www.coupang.com/np/categories/178663"),
        ("다리미/재봉/보풀", "https://www.coupang.com/np/categories/178658"),
        ("도어록/비디오폰", "https://www.coupang.com/np/categories/178667"),
        ("비데/온수기", "https://www.coupang.com/np/categories/178673"),
        ("전동칫솔/살균기", "https://www.coupang.com/np/categories/178685"),
        ("학습용 스탠드", "https://www.coupang.com/np/categories/178702"),
        ("전화기/무전기", "https://www.coupang.com/np/categories/178703"),
    ],
    "https://www.coupang.com/np/categories/178663": [
        ("공기청정기", "https://www.coupang.com/np/categories/178665"),
        ("공기청정기 액세서리", "https://www.coupang.com/np/categories/403237"),
        ("미세먼지측정기", "https://www.coupang.com/np/categories/403240"),
    ],
}

SKIP_LINK_TEXTS = {
    "전체",
    "홈",
    "카테고리",
    "카테고리 전체",
    "판매량순",
    "판매량",
    "신상품순",
    "신상품",
    "가격낮은순",
    "가격높은순",
    "가격",
    "정렬",
    "필터",
}


@dataclass
class CategoryPage:
    name: str
    url: str
    parent_url: str | None = None
    depth: int = 0


@dataclass
class ProductRow:
    category: str
    rank: int
    name: str
    price: str
    monthly_sales: str
    url: str
    image_url: str


def log_status(message: str) -> None:
    print(f"[진행] {message}", flush=True)


def print_progress(label: str, current: int, total: int) -> None:
    total = max(total, 1)
    percent = int(current * 100 / total)
    if sys.stdout.isatty():
        end = "\n" if current >= total else ""
        print(f"\r[진행] {label}: {current}/{total} ({percent}%)", end=end, flush=True)
    else:
        print(f"[진행] {label}: {current}/{total} ({percent}%)", flush=True)


def print_phase(label: str, current: int, total: int, suffix: str = "") -> None:
    total = max(total, 1)
    percent = int(current * 100 / total)
    extra = f" {suffix}" if suffix else ""
    if sys.stdout.isatty():
        end = "\n" if current >= total else ""
        print(f"\r[진행] {label}: {current}/{total} ({percent}%)" + extra, end=end, flush=True)
    else:
        print(f"[진행] {label}: {current}/{total} ({percent}%)" + extra, flush=True)


class Spinner:
    frames = "|/-\\"

    def __init__(self, label: str):
        self.label = label
        self._stop = threading.Event()
        self._thread = threading.Thread(target=self._run, daemon=True)

    def __enter__(self):
        self._thread.start()
        return self

    def __exit__(self, exc_type, exc, tb):
        self._stop.set()
        self._thread.join()
        if sys.stdout.isatty():
            print(f"\r[완료] {self.label}{' ' * 20}", flush=True)
        else:
            print(f"[완료] {self.label}", flush=True)

    def _run(self) -> None:
        idx = 0
        while not self._stop.is_set():
            frame = self.frames[idx % len(self.frames)]
            if sys.stdout.isatty():
                print(f"\r[진행 {frame}] {self.label}", end="", flush=True)
            else:
                print(f"[진행] {self.label}", flush=True)
                break
            idx += 1
            time.sleep(0.12)


def load_api_key() -> str:
    env_path = os.path.join(os.getcwd(), ".env")
    if os.path.exists(env_path):
        with open(env_path, "r", encoding="utf-8") as fh:
            for line in fh:
                text = line.strip()
                if not text or text.startswith("#") or "=" not in text:
                    continue
                key, value = text.split("=", 1)
                if key.strip() == "FIRECRAWL_API_KEY":
                    value = value.strip().strip('"').strip("'")
                    if value:
                        return value

    value = os.environ.get("FIRECRAWL_API_KEY", "").strip()
    if value:
        return value

    raise RuntimeError("FIRECRAWL_API_KEY is missing")


def firecrawl_scrape(url: str, api_key: str, formats: Iterable[str]) -> dict:
    payload = {"url": url, "formats": list(formats)}
    session = requests.Session()
    session.trust_env = False
    resp = session.post(
        FIRECRAWL_URL,
        headers={
            "Authorization": f"Bearer {api_key}",
            "Content-Type": "application/json",
        },
        json=payload,
        timeout=60,
    )
    resp.raise_for_status()
    return resp.json()


def extract_text_field(data: dict, field: str) -> str:
    return data.get("data", {}).get(field) or data.get(field) or ""


def normalize_whitespace(text: str) -> str:
    return re.sub(r"\s+", " ", text).strip()


def normalize_category_url(url: str) -> str:
    parsed = urlparse(url)
    return urlunparse((parsed.scheme, parsed.netloc, parsed.path, "", "", ""))


def normalize_coupang_url(url: str, base_url: str = "https://www.coupang.com") -> str:
    if not url:
        return ""

    cleaned = html_lib.unescape(url.strip())
    if cleaned.startswith("//"):
        cleaned = "https:" + cleaned
    elif cleaned.startswith("/"):
        cleaned = urljoin(base_url, cleaned)

    return cleaned


def extract_image_url(html: str) -> str:
    if not html:
        return ""

    patterns = [
        r'<meta[^>]+property="og:image"[^>]+content="([^"]+)"',
        r'<meta[^>]+content="([^"]+)"[^>]+property="og:image"',
        r'<img[^>]+src="([^"]+)"[^>]*>',
    ]
    for pattern in patterns:
        match = re.search(pattern, html, re.IGNORECASE | re.DOTALL)
        if match:
            return normalize_coupang_url(match.group(1))
    return ""


def extract_category_products(html: str, limit: int = MAX_PRODUCTS_PER_CATEGORY) -> list[tuple[str, str, str, str]]:
    if not html:
        return []

    marker = "ProductList_productList__"
    start = html.find(marker)
    if start != -1:
        html = html[start:]

    pattern = re.compile(
        r'<li class="ProductUnit_productUnit__[^"]+".*?'
        r'<a href="(?P<url>[^"]*?/vp/products/\d+[^"]*)".*?'
        r'<div class="ProductUnit_productNameV2__[^"]+">(?P<name>[^<]+)</div>.*?'
        r'<strong class="Price_priceValue__[^"]+">(?P<price>[^<]+)</strong>',
        re.DOTALL,
    )

    products: list[tuple[str, str, str, str]] = []
    for match in pattern.finditer(html):
        name = html_lib.unescape(normalize_whitespace(match.group("name")))
        url = normalize_coupang_url(match.group("url"))
        price = html_lib.unescape(normalize_whitespace(match.group("price")))
        image_url = extract_image_url(match.group(0))
        products.append((name, url, price, image_url))
        if len(products) >= limit:
            break

    return products


def extract_monthly_sales(markdown: str) -> str:
    patterns = [
        r"(?:\d{1,3}(?:,\d{3})+\uBA85\s*\uC774\uC0C1\s*\uAD6C\uB9E4\uD588\uC5B4\uC694)",
        r"(?:\d{1,3}(?:,\d{3})+\uAC1C\s*\uD310\uB9E4)",
        r"(?:\d{1,3}(?:,\d{3})+\uAC74\s*\uD310\uB9E4)",
        r"(?:\uCD5C\uADFC\s*\d+[^\n]{0,20}(?:\uAD6C\uB9E4|\uD310\uB9E4)[^\n]*)",
    ]
    for pattern in patterns:
        match = re.search(pattern, markdown)
        if match:
            return normalize_whitespace(match.group(0))
    return "unavailable"


def discover_category_tree(root: CategoryPage, api_key: str) -> list[CategoryPage]:
    queue = deque([root])
    visited: set[str] = set()
    discovered: list[CategoryPage] = []

    while queue:
        page = queue.popleft()
        if page.url in visited:
            continue
        visited.add(page.url)
        discovered.append(page)
        print_phase("카테고리 탐색", len(discovered), len(discovered) + len(queue), f"- {page.name}")
        log_status(f"카테고리 탐색 중: {page.name} ({len(discovered)}개 발견)")

        try:
            with Spinner(f"카테고리 탐색 중: {page.name}"):
                raw = firecrawl_scrape(page.url, api_key, formats=("html", "markdown"))
        except Exception:
            log_status(f"카테고리 탐색 실패: {page.name}")
            continue

        child_specs = MANUAL_CATEGORY_CHILDREN.get(page.url, [])
        if not child_specs:
            log_status(f"하위 카테고리 정의 없음: {page.name}")
            continue

        unique_children: list[CategoryPage] = []
        seen_urls: set[str] = set()
        for child_name, child_url in child_specs:
            if child_url == page.url or child_url in visited or child_url in seen_urls:
                continue
            seen_urls.add(child_url)
            unique_children.append(
                CategoryPage(
                    name=child_name,
                    url=child_url,
                    parent_url=page.url,
                    depth=page.depth + 1,
                )
            )

        queue.extend(unique_children)

    log_status(f"카테고리 탐색 완료: {len(discovered)}개")
    return discovered


def fetch_product_rows(category: CategoryPage, api_key: str) -> list[ProductRow]:
    log_status(f"상품 목록 가져오는 중: {category.name}")
    with Spinner(f"상품 목록 가져오는 중: {category.name}"):
        raw = firecrawl_scrape(category.url, api_key, formats=("markdown", "html"))
    category_html = extract_text_field(raw, "html")
    products = extract_category_products(category_html, limit=MAX_PRODUCTS_PER_CATEGORY)
    if not products:
        log_status(f"상품 없음: {category.name}")
        return []
    log_status(f"상품 후보 수: {category.name} ({len(products)}개)")

    def fetch_detail(item: tuple[int, tuple[str, str, str, str]]) -> ProductRow:
        idx, (name, url, price, image_url) = item
        try:
            detail_raw = firecrawl_scrape(url, api_key, formats=("markdown", "html"))
            detail_md = extract_text_field(detail_raw, "markdown")
            detail_html = extract_text_field(detail_raw, "html")
            monthly_sales = extract_monthly_sales(detail_md)
            if not image_url:
                image_url = extract_image_url(detail_html)
        except Exception:
            monthly_sales = "unavailable"
        return ProductRow(
            category=category.name,
            rank=idx,
            name=name,
            price=price,
            monthly_sales=monthly_sales,
            url=url,
            image_url=image_url,
        )

    with ThreadPoolExecutor(max_workers=5) as executor:
        futures = [executor.submit(fetch_detail, item) for item in enumerate(products, start=1)]
        results: list[ProductRow] = []
        for completed_idx, future in enumerate(as_completed(futures), start=1):
            results.append(future.result())
            print_phase(f"{category.name} 상품 상세 수집", completed_idx, len(futures), f"- {len(results)}개 완료")
        results.sort(key=lambda row: row.rank)
        return results


def print_summary(category_rows: list[tuple[CategoryPage, list[ProductRow]]]) -> None:
    print("| Category | Products |")
    print("|---|---:|")
    for category, rows in category_rows:
        print(f"| {category.name} | {len(rows)} |")


def safe_sheet_name(name: str, used: set[str]) -> str:
    cleaned = re.sub(r"[\\/*?:\[\]]", "_", name).strip() or "Sheet"
    cleaned = cleaned[:31]
    candidate = cleaned
    counter = 2
    while candidate in used:
        suffix = f"_{counter}"
        candidate = f"{cleaned[: 31 - len(suffix)]}{suffix}"
        counter += 1
    used.add(candidate)
    return candidate


def download_image(image_url: str) -> str:
    if not image_url:
        return ""

    session = requests.Session()
    session.trust_env = False
    resp = session.get(image_url, timeout=60)
    resp.raise_for_status()

    try:
        with PILImage.open(BytesIO(resp.content)) as img:
            converted = img.convert("RGB")
            tmp = tempfile.NamedTemporaryFile(delete=False, suffix=".jpg")
            with tmp as fh:
                converted.save(fh, format="JPEG", quality=90)
            return tmp.name
    except Exception:
        return ""


def export_excel(
    category_rows: list[tuple[CategoryPage, list[ProductRow]]],
    output_path: str = OUTPUT_XLSX,
) -> str:
    wb = Workbook()
    default_sheet = wb.active
    wb.remove(default_sheet)

    summary = wb.create_sheet("Summary")
    summary.append(["Category", "URL", "Sheet", "Products"])
    for cell in summary[1]:
        cell.font = Font(bold=True)
        cell.alignment = Alignment(horizontal="center")
    summary.column_dimensions["A"].width = 24
    summary.column_dimensions["B"].width = 60
    summary.column_dimensions["C"].width = 20
    summary.column_dimensions["D"].width = 10

    used_names: set[str] = set()
    image_temp_files: list[str] = []

    try:
        for category, rows in category_rows:
            sheet_name = safe_sheet_name(category.name, used_names)
            ws = wb.create_sheet(sheet_name)
            ws.freeze_panes = "A2"

            headers = ["Rank", "Product", "Price", "Monthly sales", "URL", "Image URL"]
            ws.append(headers)
            for cell in ws[1]:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(horizontal="center", vertical="center")

            ws.column_dimensions["A"].width = 8
            ws.column_dimensions["B"].width = 60
            ws.column_dimensions["C"].width = 14
            ws.column_dimensions["D"].width = 28
            ws.column_dimensions["E"].width = 55
            ws.column_dimensions["F"].width = 18

            for row_idx, row in enumerate(rows, start=2):
                ws.cell(row=row_idx, column=1, value=row.rank)
                product_cell = ws.cell(row=row_idx, column=2, value=row.name)
                product_cell.hyperlink = row.url
                product_cell.style = "Hyperlink"
                ws.cell(row=row_idx, column=3, value=row.price)
                ws.cell(row=row_idx, column=4, value=row.monthly_sales)
                ws.cell(row=row_idx, column=5, value=row.url)
                ws.cell(row=row_idx, column=6, value=row.image_url or "unavailable")

                if row.image_url:
                    try:
                        image_path = download_image(row.image_url)
                        image_temp_files.append(image_path)
                        img = XLImage(image_path)
                        img.format = "jpeg"
                        img.width = 96
                        img.height = 96
                        ws.add_image(img, f"F{row_idx}")
                        ws.row_dimensions[row_idx].height = 72
                    except Exception:
                        pass

            summary.append([category.name, category.url, sheet_name, len(rows)])

        wb.save(output_path)
    finally:
        for path in image_temp_files:
            try:
                os.unlink(path)
            except OSError:
                pass

    return output_path


def main() -> int:
    api_key = load_api_key()
    log_status("API 키 로드 완료")

    root_category = CategoryPage(name=ROOT_CATEGORY_NAME, url=ROOT_CATEGORY_URL, parent_url=None, depth=0)
    log_status("카테고리 탐색 시작")
    categories = discover_category_tree(root_category, api_key)
    if not categories:
        print("No categories found.", file=sys.stderr)
        return 1

    category_rows: list[tuple[CategoryPage, list[ProductRow]]] = []
    for index, category in enumerate(categories, start=1):
        print_phase("카테고리 처리", index - 1, len(categories), f"- {category.name}")
        log_status(f"카테고리 상품 수집 대상: {category.name}")
        rows = fetch_product_rows(category, api_key)
        if rows:
            category_rows.append((category, rows))
        print_phase("카테고리 처리", index, len(categories), f"- 누적 {len(category_rows)}개")

    if not category_rows:
        print("No products found for the discovered categories.", file=sys.stderr)
        return 1

    print_summary(category_rows)
    output_path = export_excel(category_rows)
    print(f"Excel saved to: {output_path}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
