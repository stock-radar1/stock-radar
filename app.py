# -*- coding: utf-8 -*-
"""
갤럭시/스마트폰용 무료 모바일 급등주 검색기 (Streamlit 웹앱)
- 네이버 금융 공개 시세 기반 (코스피/코스닥)
- 스마트폰 화면 최적화 카드 뷰 + 표 보기 + 엑셀(.xlsx) 바로 다운로드
"""

import gzip
import io
import json
import math
import re
import time
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime, timedelta, timezone

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter
import streamlit as st


# ============================================================
# 1. 기본 설정 및 유틸리티
# ============================================================
KST = timezone(timedelta(hours=9))

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Linux; Android 14; SM-S928N) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/128.0.0.0 Mobile Safari/537.36"
    ),
    "Referer": "https://m.stock.naver.com/",
    "Accept-Language": "ko-KR,ko;q=0.9,en-US;q=0.8",
}

EXCLUDE_KEYWORDS = (
    "KODEX", "TIGER", "KBSTAR", "RISE", "ACE", "SOL", "HANARO", "ARIRANG",
    "PLUS", "KOSEF", "KINDEX", "TIMEFOLIO", "WOORI", "WON", "ETN", "ETF",
    "스팩", "SPAC", "리츠", "REIT", "인버스", "레버리지", "선물", "채권",
    "국고채", "달러", "머니마켓", "CD금리", "KOFR", "액티브",
)


def now_kst() -> datetime:
    return datetime.now(KST)


def http_get_text(url: str, encoding: str = "utf-8", timeout: int = 10) -> str:
    req = urllib.request.Request(url, headers=HEADERS)
    with urllib.request.urlopen(req, timeout=timeout) as resp:
        raw = resp.read()
        if resp.headers.get("Content-Encoding", "").lower() == "gzip":
            raw = gzip.decompress(raw)
        return raw.decode(encoding, errors="replace")


def is_excluded_stock(name: str, code: str = "") -> bool:
    """ETF, ETN, 스팩, 리츠, 우선주 등 초보자 단타 제외 종목 판별"""
    if not name:
        return True
    upper_name = name.upper().replace(" ", "")
    for kw in EXCLUDE_KEYWORDS:
        if kw.upper() in upper_name:
            return True
    if re.search(r"(\d*우[A-Z]?|우\(전환\))$", name.strip()):
        return True
    if len(code) == 6 and code.isdigit() and code[-1] != "0":
        return True
    return False


def parse_number(val) -> float:
    if val is None:
        return 0.0
    if isinstance(val, (int, float)):
        return float(val)
    s = str(val).strip().replace(",", "").replace("%", "").replace("+", "")
    m = re.search(r"-?\d+(?:\.\d+)?", s)
    return float(m.group(0)) if m else 0.0


def parse_market_cap_eok(raw_val) -> float:
    """시가총액 문자열을 억원 단위로 통일"""
    if raw_val is None:
        return 0.0
    s = str(raw_val).strip().replace(",", "").replace("원", "")
    if not s:
        return 0.0
    if "조" in s or "억" in s:
        total_eok = 0.0
        m_jo = re.search(r"(\d+(?:\.\d+)?)\s*조", s)
        m_eok = re.search(r"(\d+(?:\.\d+)?)\s*억", s)
        if m_jo:
            total_eok += float(m_jo.group(1)) * 10000.0
        if m_eok:
            total_eok += float(m_eok.group(1))
        return total_eok
    num = parse_number(s)
    if num >= 10_000_000_000:
        return num / 100_000_000.0
    return num


def parse_trading_value_eok(raw_val, price: int, volume: int) -> float:
    """거래대금을 억원 단위로 정확히 변환"""
    approx_eok = (price * volume) / 100_000_000.0 if (price > 0 and volume > 0) else 0.0
    if raw_val is None or str(raw_val).strip() == "":
        return round(approx_eok, 1)

    s = str(raw_val).strip().replace(",", "").replace("원", "")
    if "조" in s or "억" in s:
        return round(parse_market_cap_eok(s), 1)
    if "백만" in s:
        return round(parse_number(s) / 100.0, 1)

    num = parse_number(s)
    if num <= 0:
        return round(approx_eok, 1)

    if approx_eok > 0.1:
        candidates = [num / 100.0, num, num / 100_000_000.0]
        best = min(candidates, key=lambda c: abs(math.log((c + 1e-6) / (approx_eok + 1e-6))))
        if 0.2 <= (best / approx_eok) <= 5.0:
            return round(best, 1)
        return round(approx_eok, 1)
    return round(num / 100.0, 1)


def get_krx_tick_size(price: int) -> int:
    if price < 2_000:
        return 1
    if price < 5_000:
        return 5
    if price < 20_000:
        return 10
    if price < 50_000:
        return 50
    if price < 200_000:
        return 100
    if price < 500_000:
        return 500
    return 1_000


def round_to_krx_tick(raw_price: float, direction: str = "nearest") -> int:
    p = max(1, int(round(raw_price)))
    tick = get_krx_tick_size(p)
    if direction == "down":
        return max(tick, (p // tick) * tick)
    if direction == "up":
        return ((p + tick - 1) // tick) * tick
    return max(tick, int(round(p / tick)) * tick)


def compute_surge_score(rate: float, amount_eok: float, mcap_eok: float) -> int:
    """초보자 직관용 급등 매력 점수 (0~100점)"""
    turnover_pct = (amount_eok / mcap_eok * 100.0) if mcap_eok > 0 else 0.0
    score_turnover = min(45.0, turnover_pct * 3.0)

    if 4.0 <= rate <= 12.0:
        score_rate = 30.0
    elif 3.0 <= rate < 4.0:
        score_rate = 22.0 + (rate - 3.0) * 8.0
    elif 12.0 < rate <= 18.0:
        score_rate = max(15.0, 30.0 - (rate - 12.0) * 2.5)
    else:
        score_rate = 12.0

    if 500 <= mcap_eok <= 1500:
        score_mcap = 25.0
    elif 1500 < mcap_eok <= 3000:
        score_mcap = 25.0 - ((mcap_eok - 1500) / 1500.0) * 10.0
    elif mcap_eok < 500:
        score_mcap = 18.0
    else:
        score_mcap = 10.0

    return int(round(min(100.0, score_turnover + score_rate + score_mcap)))


# ============================================================
# 2. 네이버 금융 수집기 (모바일 JSON API + PC HTML 백업)
# ============================================================
class NaverStockScanner:
    def fetch_market_cap_from_item_page(self, code: str) -> float:
        try:
            url = f"https://finance.naver.com/item/main.naver?code={code}"
            html = http_get_text(url, encoding="euc-kr", timeout=6)
            m = re.search(r'id="_market_sum"[^>]*>(.*?)</em>', html, flags=re.DOTALL | re.IGNORECASE)
            if m:
                clean = " ".join(re.sub(r"<[^>]+>", " ", m.group(1)).split())
                return parse_market_cap_eok(clean)
        except Exception:
            pass
        return 0.0

    def _fetch_via_mobile_api(self, market: str, min_rate: float, max_pages: int = 5):
        items = []
        market_label = "코스피" if market == "KOSPI" else "코스닥"

        for page in range(1, max_pages + 1):
            url = f"https://m.stock.naver.com/api/stocks/up/{market}?page={page}&pageSize=100"
            raw_text = http_get_text(url, encoding="utf-8", timeout=10)
            data = json.loads(raw_text)
            stocks = data.get("stocks", [])
            if not stocks:
                break

            lowest_rate = 999.0
            for s in stocks:
                code = str(s.get("itemCode", "")).strip()
                name = str(s.get("stockName", "")).strip()
                price = int(parse_number(s.get("closePrice", 0)))
                rate = parse_number(s.get("fluctuationsRatio", 0))
                volume = int(parse_number(s.get("accumulatedTradingVolume", 0)))
                amount_eok = parse_trading_value_eok(
                    s.get("accumulatedTradingValue"), price, volume
                )
                raw_mcap = s.get("marketValue") or s.get("marketValueHangeul")
                mcap_eok = parse_market_cap_eok(raw_mcap)

                lowest_rate = min(lowest_rate, rate)
                items.append({
                    "market": market_label,
                    "code": code,
                    "name": name,
                    "price": price,
                    "rate": round(rate, 2),
                    "volume": volume,
                    "amount_eok": amount_eok,
                    "mcap_eok": round(mcap_eok, 0),
                })

            if lowest_rate < min_rate:
                break
            time.sleep(0.08)

        return items

    def _fetch_via_pc_html(self, market: str):
        sosok = "0" if market == "KOSPI" else "1"
        market_label = "코스피" if market == "KOSPI" else "코스닥"
        url = f"https://finance.naver.com/sise/sise_rise.naver?sosok={sosok}"
        html = http_get_text(url, encoding="euc-kr", timeout=10)

        items = []
        for tr in re.findall(r"<tr[^>]*>(.*?)</tr>", html, flags=re.DOTALL | re.IGNORECASE):
            m_link = re.search(r'href="/item/main\.naver\?code=(\d{6})"[^>]*>([^<]+)</a>', tr)
            if not m_link:
                continue
            code = m_link.group(1).strip()
            name = m_link.group(2).strip()
            tds = re.findall(r"<td[^>]*>(.*?)</td>", tr, flags=re.DOTALL | re.IGNORECASE)
            if len(tds) < 6:
                continue
            clean_tds = [" ".join(re.sub(r"<[^>]+>", " ", td).split()) for td in tds]
            price = int(parse_number(clean_tds[2]))
            rate = parse_number(clean_tds[4])
            volume = int(parse_number(clean_tds[5]))
            amount_eok = round((price * volume) / 100_000_000.0, 1)
            items.append({
                "market": market_label,
                "code": code,
                "name": name,
                "price": price,
                "rate": round(rate, 2),
                "volume": volume,
                "amount_eok": amount_eok,
                "mcap_eok": 0.0,
            })
        return items

    def scan(self, params: dict):
        markets = []
        if params["use_kospi"]:
            markets.append("KOSPI")
        if params["use_kosdaq"]:
            markets.append("KOSDAQ")

        raw_stocks = []
        for m in markets:
            try:
                fetched = self._fetch_via_mobile_api(m, min_rate=params["min_rate"])
                if not fetched:
                    fetched = self._fetch_via_pc_html(m)
            except Exception:
                fetched = self._fetch_via_pc_html(m)
            raw_stocks.extend(fetched)

        pre_filtered = []
        seen = set()
        for item in raw_stocks:
            code = item["code"]
            if not code or code in seen:
                continue
            seen.add(code)

            if params["exclude"] and is_excluded_stock(item["name"], code):
                continue
            if not (params["min_rate"] <= item["rate"] <= params["max_rate"]):
                continue
            if item["amount_eok"] < params["min_amount"]:
                continue
            if item["price"] <= 0:
                continue
            pre_filtered.append(item)

        missing_mcap = [x for x in pre_filtered if x["mcap_eok"] <= 0]
        if missing_mcap:
            with ThreadPoolExecutor(max_workers=6) as ex:
                fut_map = {
                    ex.submit(self.fetch_market_cap_from_item_page, it["code"]): it
                    for it in missing_mcap
                }
                for fut in as_completed(fut_map):
                    it = fut_map[fut]
                    try:
                        it["mcap_eok"] = round(fut.result(), 0)
                    except Exception:
                        it["mcap_eok"] = 0.0

        results = []
        budget_won = max(0.0, params["budget"]) * 10_000.0
        for item in pre_filtered:
            mcap = item["mcap_eok"]
            if not (params["min_mcap"] <= mcap <= params["max_mcap"]):
                continue
            price = item["price"]
            item["stop_price"] = round_to_krx_tick(price * (1.0 - abs(params["stop_loss"]) / 100.0), "down")
            item["profit_price"] = round_to_krx_tick(price * (1.0 + abs(params["take_profit"]) / 100.0), "up")
            item["buy_qty"] = int(budget_won // price) if price > 0 else 0
            item["score"] = compute_surge_score(item["rate"], item["amount_eok"], mcap)
            results.append(item)

        results.sort(key=lambda x: (x["score"], x["amount_eok"]), reverse=True)
        return results


# ============================================================
# 3. 엑셀(.xlsx) 메모리 파일 생성 (스마트폰 바로 다운로드용)
# ============================================================
def build_excel_bytes(results: list, params: dict) -> bytes:
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "급등후보_목록"

    navy_fill = PatternFill("solid", fgColor="1E3A5F")
    sub_fill = PatternFill("solid", fgColor="EBF1F6")
    zebra_fill = PatternFill("solid", fgColor="F8FAFC")
    red_text = Font(name="맑은 고딕", size=10, bold=True, color="C0392B")
    blue_text = Font(name="맑은 고딕", size=10, bold=True, color="1F618D")
    header_font = Font(name="맑은 고딕", size=10, bold=True, color="FFFFFF")
    title_font = Font(name="맑은 고딕", size=14, bold=True, color="1E3A5F")
    body_font = Font(name="맑은 고딕", size=10, color="222222")
    thin_border = Border(
        left=Side(style="thin", color="D5DBDB"),
        right=Side(style="thin", color="D5DBDB"),
        top=Side(style="thin", color="D5DBDB"),
        bottom=Side(style="thin", color="D5DBDB"),
    )

    now_str = now_kst().strftime("%Y-%m-%d %H:%M:%S (KST)")
    ws.merge_cells("A1:M1")
    ws["A1"] = f"모바일 급등주 검색 결과 ({now_str})"
    ws["A1"].font = title_font
    ws.row_dimensions[1].height = 28

    ws.merge_cells("A2:M2")
    ws["A2"] = (
        f"조건: 시총 {params['min_mcap']:.0f}~{params['max_mcap']:.0f}억 | "
        f"등락률 +{params['min_rate']:.1f}~+{params['max_rate']:.1f}% | "
        f"거래대금 {params['min_amount']:.0f}억 이상 | "
        f"손절 -{params['stop_loss']:.1f}% / 익절 +{params['take_profit']:.1f}% | "
        f"예산 {params['budget']:.0f}만 원"
    )
    ws["A2"].font = Font(name="맑은 고딕", size=9, color="4A5568")
    ws["A2"].fill = sub_fill
    ws.row_dimensions[2].height = 20

    headers = [
        "순위", "시장", "종목명", "종목코드", "현재가(원)", "등락률(%)",
        "거래대금(억)", "시가총액(억)", "거래량(주)",
        f"추천손절가(-{params['stop_loss']:.1f}%)",
        f"추천익절가(+{params['take_profit']:.1f}%)",
        "매수가능주수", "급등점수"
    ]
    ws.row_dimensions[4].height = 24
    for col_idx, text in enumerate(headers, start=1):
        c = ws.cell(row=4, column=col_idx, value=text)
        c.font = header_font
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border

    for idx, item in enumerate(results, start=1):
        r = 4 + idx
        ws.row_dimensions[r].height = 21
        vals = [
            idx, item["market"], item["name"], item["code"], item["price"],
            item["rate"] / 100.0, item["amount_eok"], item["mcap_eok"],
            item["volume"], item["stop_price"], item["profit_price"],
            item["buy_qty"], item["score"],
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row=r, column=c_idx, value=val)
            cell.font = body_font
            cell.border = thin_border
            if idx % 2 == 0:
                cell.fill = zebra_fill

            if c_idx in (1, 2, 4, 13):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            elif c_idx == 3:
                cell.alignment = Alignment(horizontal="left", vertical="center")
                cell.hyperlink = f"https://m.stock.naver.com/domestic/stock/{item['code']}/total"
                cell.font = Font(name="맑은 고딕", size=10, bold=True, color="1A5276", underline="single")
            else:
                cell.alignment = Alignment(horizontal="right", vertical="center")

            if c_idx in (5, 9, 10, 11, 12):
                cell.number_format = "#,##0"
            elif c_idx == 6:
                cell.number_format = "+0.00%"
                cell.font = red_text
            elif c_idx in (7, 8):
                cell.number_format = "#,##0.0"

        ws.cell(row=r, column=10).font = blue_text
        ws.cell(row=r, column=11).font = red_text

    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A4:M{max(4, 4 + len(results))}"
    for i, w in enumerate([7, 9, 20, 11, 13, 11, 13, 13, 14, 16, 16, 13, 10], start=1):
        ws.column_dimensions[get_column_letter(i)].width = w

    ws2 = wb.create_sheet(title="초보자_매매일지")
    ws2["A1"] = "초보자 단타 연습 일지 (모의투자 / 소액 연습용)"
    ws2["A1"].font = title_font
    memo_headers = ["날짜", "종목명", "매수가", "매도가", "수익률(%)", "자동손절/익절 적용 여부", "오늘 배운 점"]
    ws2.row_dimensions[3].height = 24
    for col_idx, text in enumerate(memo_headers, start=1):
        c = ws2.cell(row=3, column=col_idx, value=text)
        c.font = header_font
        c.fill = navy_fill
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = thin_border
    for r in range(4, 24):
        ws2.row_dimensions[r].height = 22
        for c_idx in range(1, 8):
            c = ws2.cell(row=r, column=c_idx)
            c.border = thin_border
            c.font = body_font
            if c_idx == 5:
                c.value = f'=IF(AND(C{r}>0,D{r}>0),(D{r}-C{r})/C{r},"")'
                c.number_format = "+0.00%;-0.00%;0.00%"
    for i, w in enumerate([13, 18, 12, 12, 12, 22, 42], start=1):
        ws2.column_dimensions[get_column_letter(i)].width = w

    buf = io.BytesIO()
    wb.save(buf)
    return buf.getvalue()


# ============================================================
# 4. 스마트폰(갤럭시) 최적화 Streamlit UI
# ============================================================
def render_stock_card(idx: int, item: dict, stop_loss: float, take_profit: float):
    is_hot = item["score"] >= 75
    badge_bg = "#C0392B" if is_hot else "#1E3A5F"
    card_bg = "#FFFDFD" if is_hot else "#FFFFFF"
    border_col = "#F5B7B1" if is_hot else "#D5DBDB"
    chart_url = f"https://m.stock.naver.com/domestic/stock/{item['code']}/total"

    html = f"""
    <div style="
        background:{card_bg};
        border:1.5px solid {border_col};
        border-radius:14px;
        padding:14px 16px;
        margin-bottom:12px;
        box-shadow:0 2px 6px rgba(0,0,0,0.04);
    ">
      <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:6px;">
        <div>
          <span style="background:#EBF1F6; color:#1E3A5F; font-weight:700; font-size:12px; padding:2px 7px; border-radius:6px; margin-right:5px;">
            {idx}위 · {item['market']}
          </span>
          <span style="font-size:17px; font-weight:800; color:#111827;">{item['name']}</span>
          <span style="font-size:12px; color:#6B7280; margin-left:4px;">{item['code']}</span>
        </div>
        <span style="background:{badge_bg}; color:white; font-weight:700; font-size:13px; padding:3px 9px; border-radius:999px;">
          {item['score']}점
        </span>
      </div>

      <div style="display:flex; justify-content:space-between; align-items:baseline; margin:8px 0;">
        <div style="font-size:21px; font-weight:800; color:#111827;">
          {item['price']:,}원
        </div>
        <div style="font-size:18px; font-weight:800; color:#C0392B;">
          +{item['rate']:.2f}%
        </div>
      </div>

      <div style="display:flex; justify-content:space-between; font-size:13px; color:#4B5563; background:#F8FAFC; padding:8px 10px; border-radius:8px; margin-bottom:10px;">
        <div>거래대금 <b>{item['amount_eok']:,.1f}억</b></div>
        <div>시총 <b>{item['mcap_eok']:,.0f}억</b></div>
        <div>매수 <b>{item['buy_qty']:,}주</b></div>
      </div>

      <div style="display:flex; gap:8px; margin-bottom:10px;">
        <div style="flex:1; background:#EBF5FB; border-radius:8px; padding:8px; text-align:center;">
          <div style="font-size:11px; color:#1F618D;">추천 손절가 (-{stop_loss:.1f}%)</div>
          <div style="font-size:15px; font-weight:800; color:#1F618D;">{item['stop_price']:,}원</div>
        </div>
        <div style="flex:1; background:#FDEDEC; border-radius:8px; padding:8px; text-align:center;">
          <div style="font-size:11px; color:#C0392B;">추천 익절가 (+{take_profit:.1f}%)</div>
          <div style="font-size:15px; font-weight:800; color:#C0392B;">{item['profit_price']:,}원</div>
        </div>
      </div>

      <a href="{chart_url}" target="_blank" style="
          display:block; text-align:center; background:#1E3A5F; color:white;
          text-decoration:none; font-weight:700; font-size:14px;
          padding:9px 0; border-radius:9px;
      ">네이버 모바일 차트 바로 보기 ↗</a>
    </div>
    """
    st.markdown(html, unsafe_allow_html=True)


def run_app():
    st.set_page_config(
        page_title="모바일 급등주 검색기",
        page_icon="📈",
        layout="centered",
        initial_sidebar_state="collapsed",
    )

    st.markdown(
        """
        <style>
          .block-container { padding-top: 1.1rem; padding-bottom: 2.5rem; max-width: 680px; }
          div.stButton > button[kind="primary"] {
            background-color: #1E3A5F; color: white; font-size: 17px; font-weight: 700;
            padding: 0.65rem 1rem; border-radius: 12px; border: none;
          }
          div.stDownloadButton > button {
            background-color: #1E8449; color: white; font-size: 15px; font-weight: 700;
            padding: 0.55rem 1rem; border-radius: 10px; border: none;
          }
        </style>
        """,
        unsafe_allow_html=True,
    )

    # 상단 배너
    st.markdown(
        """
        <div style="background:linear-gradient(135deg,#1E3A5F,#2B547E); color:white; padding:16px 18px; border-radius:14px; margin-bottom:14px;">
          <div style="font-size:20px; font-weight:800;">📈 모바일 급등주 검색기</div>
          <div style="font-size:13px; color:#D6EAF8; margin-top:4px;">
            네이버 금융 실시간 후보 레이더 · 손절가/익절가 자동 계산
          </div>
        </div>
        """,
        unsafe_allow_html=True,
    )

    # 검색 조건 접이식 패널 (모바일 화면 깔끔하게 유지)
    with st.expander("⚙️ 검색 조건 및 연습 예산 바꾸기 (초보자 추천값 적용 중)", expanded=False):
        c1, c2, c3 = st.columns(3)
        use_kospi = c1.checkbox("코스피", value=True)
        use_kosdaq = c2.checkbox("코스닥", value=True)
        exclude = c3.checkbox("ETF·스팩 제외", value=True)

        m1, m2 = st.columns(2)
        min_mcap = m1.number_input("최소 시가총액(억)", min_value=0, max_value=500000, value=500, step=100)
        max_mcap = m2.number_input("최대 시가총액(억)", min_value=100, max_value=500000, value=3000, step=500)

        r1, r2 = st.columns(2)
        min_rate = r1.number_input("최소 등락률(%)", min_value=0.0, max_value=29.0, value=3.0, step=0.5)
        max_rate = r2.number_input("최대 등락률(%)", min_value=1.0, max_value=30.0, value=15.0, step=1.0)

        min_amount = st.number_input("최소 거래대금(억)", min_value=0, max_value=10000, value=50, step=10)

        s1, s2, s3 = st.columns(3)
        stop_loss = s1.number_input("손절(-%)", min_value=0.5, max_value=20.0, value=2.0, step=0.5)
        take_profit = s2.number_input("익절(+%)", min_value=0.5, max_value=30.0, value=3.0, step=0.5)
        budget = s3.number_input("1종목 예산(만 원)", min_value=10, max_value=10000, value=100, step=10)

    params = {
        "use_kospi": use_kospi,
        "use_kosdaq": use_kosdaq,
        "exclude": exclude,
        "min_mcap": float(min_mcap),
        "max_mcap": float(max_mcap),
        "min_rate": float(min_rate),
        "max_rate": float(max_rate),
        "min_amount": float(min_amount),
        "stop_loss": float(stop_loss),
        "take_profit": float(take_profit),
        "budget": float(budget),
    }

    # 메인 실행 버튼
    if st.button("🔍 지금 급등주 찾기", type="primary", use_container_width=True):
        if not use_kospi and not use_kosdaq:
            st.warning("코스피 또는 코스닥 중 최소 하나는 체크해 주세요.")
        else:
            with st.spinner("네이버 금융에서 급등 후보를 찾고 있습니다... (약 3~5초)"):
                try:
                    scanner = NaverStockScanner()
                    results = scanner.scan(params)
                    st.session_state["results"] = results
                    st.session_state["params"] = params
                    st.session_state["updated_at"] = now_kst().strftime("%Y-%m-%d %H:%M:%S")
                except Exception as e:
                    st.error(
                        "네이버 금융 데이터를 불러오는 중 일시적인 연결 오류가 발생했습니다. "
                        "잠시 뒤 버튼을 한 번 더 눌러주세요."
                    )
                    st.caption(f"참고 오류: {e}")

    # 검색 결과 표시
    if "results" in st.session_state:
        results = st.session_state["results"]
        saved_params = st.session_state["params"]
        updated_at = st.session_state["updated_at"]

        st.caption(f"최근 조회: {updated_at} (한국시간)")

        if not results:
            st.info(
                "현재 조건에 맞는 급등 후보가 없습니다. "
                "위의 [⚙️ 검색 조건 바꾸기]에서 최소 거래대금을 20억으로, 최소 등락률을 2%로 낮춰 다시 검색해 보세요."
            )
        else:
            # 상단 요약
            k1, k2, k3 = st.columns(3)
            k1.metric("발견 종목", f"{len(results)}개")
            k2.metric("최고 급등점수", f"{max(x['score'] for x in results)}점")
            k3.metric("최고 등락률", f"+{max(x['rate'] for x in results):.1f}%")

            # 엑셀 파일 다운로드 버튼
            excel_bytes = build_excel_bytes(results, saved_params)
            fname = f"급등주_검색결과_{now_kst().strftime('%Y%m%d_%H%M')}.xlsx"
            st.download_button(
                label="📥 검색 결과 + 매매일지 엑셀(.xlsx) 저장하기",
                data=excel_bytes,
                file_name=fname,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                use_container_width=True,
            )

            # 정렬 선택
            sort_opt = st.selectbox(
                "정렬 순서",
                ["급등점수 높은 순 (추천)", "등락률 높은 순", "거래대금 큰 순", "시가총액 가벼운 순"],
            )
            sorted_res = list(results)
            if sort_opt == "등락률 높은 순":
                sorted_res.sort(key=lambda x: x["rate"], reverse=True)
            elif sort_opt == "거래대금 큰 순":
                sorted_res.sort(key=lambda x: x["amount_eok"], reverse=True)
            elif sort_opt == "시가총액 가벼운 순":
                sorted_res.sort(key=lambda x: x["mcap_eok"])
            else:
                sorted_res.sort(key=lambda x: (x["score"], x["amount_eok"]), reverse=True)

            tab_card, tab_table = st.tabs(["📱 모바일 카드 보기 (추천)", "📊 한눈에 표로 보기"])

            with tab_card:
                for idx, item in enumerate(sorted_res, start=1):
                    render_stock_card(idx, item, saved_params["stop_loss"], saved_params["take_profit"])

            with tab_table:
                table_rows = [
                    {
                        "순위": i,
                        "종목명": x["name"],
                        "현재가": f"{x['price']:,}",
                        "등락률": f"+{x['rate']:.2f}%",
                        "거래대금(억)": x["amount_eok"],
                        "시총(억)": int(x["mcap_eok"]),
                        "손절가": f"{x['stop_price']:,}",
                        "익절가": f"{x['profit_price']:,}",
                        "점수": x["score"],
                    }
                    for i, x in enumerate(sorted_res, start=1)
                ]
                st.dataframe(table_rows, use_container_width=True, hide_index=True)

    st.divider()
    st.caption(
        "※ 본 웹앱은 네이버 금융 공개 시세를 이용한 참고용 검색기이며 실제 자동 주문을 실행하지 않습니다. "
        "실제 매매는 증권사 앱의 자동감시주문(스탑로스)을 함께 활용해 안전하게 연습하세요."
    )


if __name__ == "__main__":
    run_app()
