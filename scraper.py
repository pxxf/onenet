"""
PM001.net 论坛帖子爬虫
爬取帖子标题、作者、更新时间、买卖价格、联系方式，保存至 xlsx 文件。
"""
 
import re
import time
import random
import logging
from dataclasses import dataclass, field, fields
from urllib.parse import urljoin
 
import requests
from bs4 import BeautifulSoup
from openpyxl import Workbook
from openpyxl.styles import Font, Alignment
 
# ---------------------------------------------------------------------------
# Configuration
# ---------------------------------------------------------------------------
BASE_URL = "http://www2.pm001.net"
BOARD_URL = f"{BASE_URL}/index.asp?boardid=151&page="
# How many listing pages to scrape (set to 0 to scrape all pages)
MAX_PAGES = 5
# Delay range (seconds) between requests to be polite
DELAY_MIN = 1.0
DELAY_MAX = 3.0
# Output file
OUTPUT_FILE = "pm001_posts.xlsx"
# Encoding used by the site (classic ASP Chinese sites typically use GBK)
ENCODING = "gbk"
 
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
    "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
    "Referer": BASE_URL,
}
 
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] %(message)s",
)
log = logging.getLogger(__name__)
 
 
# ---------------------------------------------------------------------------
# Data model
# ---------------------------------------------------------------------------
@dataclass
class PostInfo:
    标题: str = ""
    作者: str = ""
    最后更新时间: str = ""
    买入价: str = ""
    卖出价: str = ""
    联系方式: str = ""
    帖子链接: str = ""
 
 
# ---------------------------------------------------------------------------
# HTTP helpers
# ---------------------------------------------------------------------------
def create_session() -> requests.Session:
    session = requests.Session()
    session.headers.update(HEADERS)
    return session
 
 
def fetch_page(session: requests.Session, url: str, retries: int = 3) -> str | None:
    """Fetch a URL and return decoded HTML text."""
    for attempt in range(retries):
        try:
            resp = session.get(url, timeout=15)
            resp.encoding = ENCODING
            return resp.text
        except requests.RequestException as exc:
            log.warning("请求失败 (%d/%d) %s: %s", attempt + 1, retries, url, exc)
            time.sleep(2 ** attempt)
    log.error("放弃请求: %s", url)
    return None
 
 
def polite_sleep():
    time.sleep(random.uniform(DELAY_MIN, DELAY_MAX))
 
 
# ---------------------------------------------------------------------------
# Parsing: listing page
# ---------------------------------------------------------------------------
def parse_listing_page(html: str) -> list[dict]:
    """
    Parse one listing page and return a list of dicts with:
      title, author, last_update, detail_url
    """
    soup = BeautifulSoup(html, "lxml")
    posts = []
 
    # Dvbbs forums typically list posts in <tr> rows inside the main table.
    # Each post row usually contains links to the topic (dispbbs.asp) and
    # shows author + date info in <td> cells.
    #
    # We look for all links to dispbbs.asp (individual post pages).
    for link in soup.find_all("a", href=re.compile(r"dispbbs\.asp", re.I)):
        title = link.get_text(strip=True)
        if not title:
            continue
 
        detail_url = urljoin(BASE_URL + "/", link["href"])
 
        # Walk up to the containing <tr> to grab author and date columns.
        tr = link.find_parent("tr")
        if tr is None:
            continue
 
        tds = tr.find_all("td")
        author = ""
        last_update = ""
 
        if len(tds) >= 4:
            # Common Dvbbs layout:
            #   td[0]: icon/type
            #   td[1]: title (contains our link)
            #   td[2]: author
            #   td[3]: replies / views
            #   td[4]: last reply time
            author = tds[2].get_text(strip=True) if len(tds) > 2 else ""
            last_update = tds[-1].get_text(strip=True)
 
        posts.append({
            "title": title,
            "author": author,
            "last_update": last_update,
            "detail_url": detail_url,
        })
 
    return posts
 
 
def get_total_pages(html: str) -> int:
    """Try to detect total number of listing pages."""
    soup = BeautifulSoup(html, "lxml")
    # Look for common pagination patterns: "页次:1/10" or page links
    page_text = soup.get_text()
 
    # Pattern: 页次:X/Y  or  共 Y 页
    m = re.search(r"页次[：:]\s*\d+\s*/\s*(\d+)", page_text)
    if m:
        return int(m.group(1))
 
    m = re.search(r"共\s*(\d+)\s*页", page_text)
    if m:
        return int(m.group(1))
 
    # Fallback: count page links
    page_links = soup.find_all("a", href=re.compile(r"page=\d+"))
    if page_links:
        pages = []
        for a in page_links:
            pm = re.search(r"page=(\d+)", a["href"])
            if pm:
                pages.append(int(pm.group(1)))
        if pages:
            return max(pages)
 
    return 1
 
 
# ---------------------------------------------------------------------------
# Parsing: detail page
# ---------------------------------------------------------------------------
 
# Patterns to match prices (Chinese + digits)
PRICE_PATTERNS = [
    # 卖价 / 售价 / 出售价
    (r"sell", re.compile(
        r"(?:卖[出]?价|售价|出售[价]?|出让价|转让价|卖)\s*[：:￥]?\s*([\d,.]+\s*[元万千百]?)",
        re.I,
    )),
    # 买价 / 收购价 / 收价
    (r"buy", re.compile(
        r"(?:买[入]?价|收购[价]?|收价|求购[价]?|买)\s*[：:￥]?\s*([\d,.]+\s*[元万千百]?)",
        re.I,
    )),
    # Generic 价格 / 价钱
    (r"price", re.compile(
        r"(?:价格|价钱|单价|每[张枚套])\s*[：:￥]?\s*([\d,.]+\s*[元万千百]?)",
        re.I,
    )),
]
 
# Contact patterns
CONTACT_PATTERNS = [
    # Phone / mobile
    re.compile(r"(?:电话|手机|联系电话|联系方式|Tel|Phone)[：:\s]*([1]\d{10})", re.I),
    re.compile(r"(?:电话|手机|联系电话|联系方式|Tel|Phone)[：:\s]*([\d\-]{7,12})", re.I),
    # WeChat
    re.compile(r"(?:微信|wx|WeChat)[：:\s]*(\S{5,30})", re.I),
    # QQ
    re.compile(r"(?:QQ|qq)[：:\s]*(\d{5,12})", re.I),
    # Generic phone number in text
    re.compile(r"(1[3-9]\d{9})"),
]
 
 
def parse_detail_page(html: str) -> dict:
    """
    Parse a post detail page and extract sell/buy prices and contact info.
    Returns dict with keys: sell_price, buy_price, contact
    """
    soup = BeautifulSoup(html, "lxml")
 
    # Get the post body text. Dvbbs stores post content in various ways.
    # Common containers: <div class="tpc_content">, <td class="postcontent">,
    # or we can just grab the main text area.
    body_text = ""
 
    # Try known content containers
    for selector in [
        {"class_": re.compile(r"tpc_content|post_content|postcontent|t_msgfont", re.I)},
        {"id": re.compile(r"post_content|message", re.I)},
    ]:
        containers = soup.find_all(["div", "td", "span"], **selector)
        if containers:
            body_text = "\n".join(c.get_text() for c in containers)
            break
 
    # Fallback: use all text from the page body
    if not body_text:
        body_tag = soup.find("body")
        body_text = body_tag.get_text() if body_tag else soup.get_text()
 
    # Extract prices
    sell_price = ""
    buy_price = ""
 
    for ptype, pattern in PRICE_PATTERNS:
        m = pattern.search(body_text)
        if m:
            if ptype == "sell" and not sell_price:
                sell_price = m.group(1).strip()
            elif ptype == "buy" and not buy_price:
                buy_price = m.group(1).strip()
            elif ptype == "price":
                # Assign to whichever is empty
                if not sell_price:
                    sell_price = m.group(1).strip()
                if not buy_price:
                    buy_price = m.group(1).strip()
 
    # Extract contact info
    contacts = []
    seen = set()
    for pattern in CONTACT_PATTERNS:
        for m in pattern.finditer(body_text):
            val = m.group(1).strip()
            if val not in seen:
                seen.add(val)
                contacts.append(val)
 
    return {
        "sell_price": sell_price,
        "buy_price": buy_price,
        "contact": " / ".join(contacts) if contacts else "",
    }
 
 
# ---------------------------------------------------------------------------
# Excel export
# ---------------------------------------------------------------------------
COLUMN_HEADERS = ["标题", "作者", "最后更新时间", "买入价", "卖出价", "联系方式", "帖子链接"]
 
 
def save_to_xlsx(posts: list[PostInfo], filename: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "帖子数据"
 
    # Header row
    header_font = Font(bold=True, size=12)
    for col_idx, header in enumerate(COLUMN_HEADERS, 1):
        cell = ws.cell(row=1, column=col_idx, value=header)
        cell.font = header_font
        cell.alignment = Alignment(horizontal="center")
 
    # Data rows
    for row_idx, post in enumerate(posts, 2):
        ws.cell(row=row_idx, column=1, value=post.标题)
        ws.cell(row=row_idx, column=2, value=post.作者)
        ws.cell(row=row_idx, column=3, value=post.最后更新时间)
        ws.cell(row=row_idx, column=4, value=post.买入价)
        ws.cell(row=row_idx, column=5, value=post.卖出价)
        ws.cell(row=row_idx, column=6, value=post.联系方式)
        ws.cell(row=row_idx, column=7, value=post.帖子链接)
 
    # Auto-adjust column widths
    for col in ws.columns:
        max_len = 0
        col_letter = col[0].column_letter
        for cell in col:
            if cell.value:
                # Approximate: Chinese chars are ~2 width units
                val_len = sum(2 if ord(c) > 127 else 1 for c in str(cell.value))
                max_len = max(max_len, val_len)
        ws.column_dimensions[col_letter].width = min(max_len + 4, 60)
 
    wb.save(filename)
    log.info("已保存 %d 条记录到 %s", len(posts), filename)
 
 
# ---------------------------------------------------------------------------
# Main scraper
# ---------------------------------------------------------------------------
def scrape():
    session = create_session()
    all_posts: list[PostInfo] = []
 
    # --- Step 1: Determine total pages ---
    log.info("正在获取第一页以确定总页数...")
    first_page_html = fetch_page(session, BOARD_URL + "1")
    if not first_page_html:
        log.error("无法获取列表首页，退出。")
        return
 
    total_pages = get_total_pages(first_page_html)
    pages_to_scrape = min(total_pages, MAX_PAGES) if MAX_PAGES > 0 else total_pages
    log.info("总页数: %d, 将爬取: %d 页", total_pages, pages_to_scrape)
 
    # --- Step 2: Scrape listing pages ---
    listing_items = []
 
    # Parse first page (already fetched)
    items = parse_listing_page(first_page_html)
    listing_items.extend(items)
    log.info("第 1 页: 找到 %d 条帖子", len(items))
 
    for page_num in range(2, pages_to_scrape + 1):
        polite_sleep()
        url = BOARD_URL + str(page_num)
        html = fetch_page(session, url)
        if not html:
            continue
        items = parse_listing_page(html)
        listing_items.extend(items)
        log.info("第 %d 页: 找到 %d 条帖子", page_num, len(items))
 
    log.info("共找到 %d 条帖子，开始爬取详情页...", len(listing_items))
 
    # --- Step 3: Scrape detail pages ---
    for idx, item in enumerate(listing_items, 1):
        polite_sleep()
        log.info("(%d/%d) 正在爬取: %s", idx, len(listing_items), item["title"])
 
        detail = {"sell_price": "", "buy_price": "", "contact": ""}
        detail_html = fetch_page(session, item["detail_url"])
        if detail_html:
            detail = parse_detail_page(detail_html)
 
        post = PostInfo(
            标题=item["title"],
            作者=item["author"],
            最后更新时间=item["last_update"],
            买入价=detail["buy_price"],
            卖出价=detail["sell_price"],
            联系方式=detail["contact"],
            帖子链接=item["detail_url"],
        )
        all_posts.append(post)
 
    # --- Step 4: Save to Excel ---
    if all_posts:
        save_to_xlsx(all_posts, OUTPUT_FILE)
    else:
        log.warning("没有找到任何帖子数据。")
 
 
if __name__ == "__main__":
    scrape()