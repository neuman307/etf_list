"""
KOFIA(금융투자협회) 전자공시서비스 "펀드별 보수비용비교"에서
상장 ETF의 TER(총보수, A+B) 데이터를 가져오는 스크립트.

원리:
  1) 먼저 조회 화면(GET)에 한 번 접속해서 세션 쿠키(JSESSIONID, WMONID)를 확보한다.
  2) 그 쿠키를 들고 실제 데이터를 주는 XML 서비스(POST)를 호출한다.
  3) 응답 XML에서 tmpV1~tmpV16 필드를 우리가 이해하는 컬럼명으로 매핑해서 파싱한다.
  4) 결과를 CSV(기록용) + SQLite(누적 이력) + JSON(계산기 도구가 바로 읽을 최신 스냅샷)로 저장한다.

SQLite 스키마(etf_ter.db, 테이블 etf_ter):
  기준일자(base_date) + 표준코드(std_code)를 기본키로 삼아서, 매달 실행해도 같은 달 데이터는
  덮어쓰기만 되고 중복 저장되지 않는다. 여러 달 실행하면 자연스럽게 월별 이력이 쌓인다.

JSON 내보내기(etf_ter_latest.json):
  DB에서 "가장 최근 기준일자" 스냅샷만 뽑아 가벼운 형태로 저장. ETF 비교 계산기(HTML)가
  이 파일을 불러와서 ETF 목록/TER을 자동으로 채워 넣는 데 쓴다.

주의:
  - tmpV1~tmpV16 매핑은 KOFIA 화면에서 다운로드한 엑셀의 컬럼 순서(운용회사, 펀드명, 펀드유형,
    설정일, 운용, 판매, 수탁, 사무관리, 합계(A), 유사유형평균보수율, 기타비용(B), TER(A+B),
    판매수수료 선취/후취, 매매중개수수료율(D), 표준코드)를 근거로 추정한 것입니다.
    실제로 돌려보시고 아래 "첫 번째 행" 출력을 KOFIA 화면과 대조해서 꼭 검증해주세요.
  - 이 스크립트는 제 실행 환경 네트워크 정책상 dis.kofia.or.kr에 접근이 안 돼서
    제가 직접 테스트해보지 못했습니다. 로컬에서 실행해보시고 에러/이상한 값 나오면 알려주세요.
  - 상업적 활용이나 대량/고빈도 요청은 KOFIA 이용약관을 확인한 뒤 진행하시는 걸 권장합니다.
    (한 달에 한 번 정도의 저빈도 조회는 통상적인 개인 스크레이핑 범주로 보입니다.)
"""

import csv
import json
import sqlite3
import time
from datetime import date, timedelta

import requests
import xml.etree.ElementTree as ET

BASE_URL = "https://dis.kofia.or.kr"
ENDPOINT = f"{BASE_URL}/proframeWeb/XMLSERVICES/"
PAGE_URL = (
    f"{BASE_URL}/websquare/index.jsp"
    "?w2xPath=/wq/fundann/DISFundFeeCMS.xml"
    "&divisionId=MDIS01005001000000&serviceId=SDIS01005001000"
)

HEADERS_COMMON = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
        "(KHTML, like Gecko) Chrome/125.0 Safari/537.36"
    ),
}

# 응답 tmpV1~tmpV16 -> 우리가 쓸 컬럼명 매핑 (엑셀 다운로드 컬럼 순서 기준 추정치)
FIELD_MAP = {
    "tmpV1": "운용회사",
    "tmpV2": "펀드명",
    "tmpV3": "펀드유형",
    "tmpV4": "설정일",
    "tmpV5": "운용보수(%)",
    "tmpV6": "판매보수(%)",
    "tmpV7": "수탁보수(%)",
    "tmpV8": "사무관리보수(%)",
    "tmpV9": "보수합계A(%)",
    "tmpV10": "유사유형평균보수율(%)",
    "tmpV11": "기타비용B(%)",
    "tmpV12": "TER_A+B(%)",   # <- 우리가 필요한 핵심 값
    "tmpV13": "판매수수료선취(%)",
    "tmpV14": "판매수수료후취(%)",
    "tmpV15": "표준코드",
    "tmpV16": "매매중개수수료율D(%)",
}

DB_PATH = "etf_ter.db"
JSON_PATH = "etf_ter_latest.json"


def get_session() -> requests.Session:
    """페이지를 한 번 방문해서 세션 쿠키를 확보한다."""
    s = requests.Session()
    s.headers.update(HEADERS_COMMON)
    resp = s.get(PAGE_URL, timeout=15)
    resp.raise_for_status()
    return s


def build_request_xml(base_date: str, name_query: str) -> str:
    """
    base_date: 'YYYYMMDD' 기준일자
    name_query: 펀드명 검색어. '상장지수'로 넣으면 진짜 상장 ETF만 서버 단에서 걸러진다.
    """
    return f"""<?xml version="1.0" encoding="utf-8"?>
<message>
  <proframeHeader>
    <pfmAppName>FS-DIS2</pfmAppName>
    <pfmSvcName>DISFundFeeCmsSO</pfmSvcName>
    <pfmFnName>select</pfmFnName>
  </proframeHeader>
  <systemHeader></systemHeader>
  <DISCondFuncDTO>
    <tmpV30>{base_date}</tmpV30>
    <tmpV11></tmpV11>
    <tmpV12>{name_query}</tmpV12>
    <tmpV3></tmpV3>
    <tmpV5></tmpV5>
    <tmpV4></tmpV4>
  </DISCondFuncDTO>
</message>"""


def fetch_fund_fees(session: requests.Session, base_date: str, name_query: str = "상장지수") -> str:
    xml_body = build_request_xml(base_date, name_query)
    headers = {
        **HEADERS_COMMON,
        "Content-Type": "text/xml",
        "Origin": BASE_URL,
        "Referer": PAGE_URL,
    }
    resp = session.post(ENDPOINT, data=xml_body.encode("utf-8"), headers=headers, timeout=30)
    resp.raise_for_status()
    resp.encoding = "utf-8"
    return resp.text


def parse_rows(xml_text: str) -> list[dict]:
    root = ET.fromstring(xml_text)
    rows = []
    # tmpV1, tmpV2를 동시에 자식으로 가진 요소를 "한 행"으로 간주.
    # 실제 반복 컨테이너 태그 이름이 무엇이든 상관없이 동작하도록 일부러 이렇게 짰습니다.
    for el in root.iter():
        if el.find("tmpV1") is not None and el.find("tmpV2") is not None:
            row = {}
            for src, label in FIELD_MAP.items():
                child = el.find(src)
                row[label] = child.text.strip() if (child is not None and child.text) else ""
            rows.append(row)
    return rows


# 표준코드(펀드고유코드)를 종목코드처럼 취급해서, 같은 종목의 여러 달 기록을 쌓아둘 수 있게
# (기준일자, 표준코드) 조합을 기본키로 잡는다.
SQL_CREATE_TABLE = """
CREATE TABLE IF NOT EXISTS etf_ter (
    base_date TEXT NOT NULL,
    std_code TEXT NOT NULL,
    company TEXT,
    fund_name TEXT,
    fund_type TEXT,
    listed_date TEXT,
    mgmt_fee REAL,
    sales_fee REAL,
    trust_fee REAL,
    admin_fee REAL,
    total_a REAL,
    similar_avg REAL,
    other_b REAL,
    ter REAL,
    front_load REAL,
    back_load REAL,
    brokerage_fee REAL,
    fetched_at TEXT NOT NULL,
    PRIMARY KEY (base_date, std_code)
);
"""


def _to_float(s: str):
    try:
        return float(s) if s not in ("", None) else None
    except ValueError:
        return None


def save_to_sqlite(rows: list[dict], base_date: str, db_path: str = DB_PATH):
    """파싱된 행들을 SQLite에 upsert(있으면 덮어쓰기, 없으면 추가)한다.
    같은 (기준일자, 표준코드) 조합은 재실행해도 중복 저장되지 않는다."""
    conn = sqlite3.connect(db_path)
    try:
        conn.execute(SQL_CREATE_TABLE)
        now = time.strftime("%Y-%m-%d %H:%M:%S")
        for r in rows:
            std_code = r.get("표준코드", "").strip()
            if not std_code:
                continue  # 표준코드 없는 행은 식별이 안 되니 건너뜀
            conn.execute(
                """
                INSERT INTO etf_ter (
                    base_date, std_code, company, fund_name, fund_type, listed_date,
                    mgmt_fee, sales_fee, trust_fee, admin_fee, total_a, similar_avg,
                    other_b, ter, front_load, back_load, brokerage_fee, fetched_at
                ) VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?,?)
                ON CONFLICT(base_date, std_code) DO UPDATE SET
                    company=excluded.company,
                    fund_name=excluded.fund_name,
                    fund_type=excluded.fund_type,
                    listed_date=excluded.listed_date,
                    mgmt_fee=excluded.mgmt_fee,
                    sales_fee=excluded.sales_fee,
                    trust_fee=excluded.trust_fee,
                    admin_fee=excluded.admin_fee,
                    total_a=excluded.total_a,
                    similar_avg=excluded.similar_avg,
                    other_b=excluded.other_b,
                    ter=excluded.ter,
                    front_load=excluded.front_load,
                    back_load=excluded.back_load,
                    brokerage_fee=excluded.brokerage_fee,
                    fetched_at=excluded.fetched_at
                """,
                (
                    base_date,
                    std_code,
                    r.get("운용회사"),
                    r.get("펀드명"),
                    r.get("펀드유형"),
                    r.get("설정일"),
                    _to_float(r.get("운용보수(%)")),
                    _to_float(r.get("판매보수(%)")),
                    _to_float(r.get("수탁보수(%)")),
                    _to_float(r.get("사무관리보수(%)")),
                    _to_float(r.get("보수합계A(%)")),
                    _to_float(r.get("유사유형평균보수율(%)")),
                    _to_float(r.get("기타비용B(%)")),
                    _to_float(r.get("TER_A+B(%)")),
                    _to_float(r.get("판매수수료선취(%)")),
                    _to_float(r.get("판매수수료후취(%)")),
                    _to_float(r.get("매매중개수수료율D(%)")),
                    now,
                ),
            )
        conn.commit()
    finally:
        conn.close()


def export_latest_json(db_path: str = DB_PATH, json_path: str = JSON_PATH):
    """DB에 쌓인 데이터 중 가장 최근 기준일자 스냅샷만 뽑아서, ETF 비교 계산기가
    바로 읽어 쓸 수 있는 가벼운 JSON으로 내보낸다."""
    conn = sqlite3.connect(db_path)
    try:
        cur = conn.execute("SELECT MAX(base_date) FROM etf_ter")
        latest = cur.fetchone()[0]
        if not latest:
            print("DB에 데이터가 없어 JSON을 내보내지 못했습니다.")
            return

        cur = conn.execute(
            """
            SELECT std_code, fund_name, company, fund_type, ter, mgmt_fee,
                   sales_fee, trust_fee, admin_fee, other_b
            FROM etf_ter
            WHERE base_date = ?
            ORDER BY fund_name
            """,
            (latest,),
        )
        items = []
        for row in cur.fetchall():
            items.append({
                "code": row[0],
                "name": row[1],
                "company": row[2],
                "type": row[3],
                "ter": row[4],
                "mgmtFee": row[5],
                "salesFee": row[6],
                "trustFee": row[7],
                "adminFee": row[8],
                "otherB": row[9],
            })

        payload = {"baseDate": latest, "generatedAt": time.strftime("%Y-%m-%d %H:%M:%S"), "items": items}
        with open(json_path, "w", encoding="utf-8") as f:
            json.dump(payload, f, ensure_ascii=False, indent=2)
        print(f"JSON 내보내기 완료: {json_path} ({len(items)}건, 기준일자 {latest})")
    finally:
        conn.close()


def latest_month_end() -> str:
    """
    이 서비스는 매일 갱신되는 시세가 아니라 월말 기준으로 공시되는 데이터라서,
    '오늘 날짜'로 조회하면 대부분 빈 결과가 나온다. KOFIA 화면의 기본값도
    '최신일 기준'이 오늘이 아니라 전월 말일로 잡혀있던 것과 같은 이유.
    """
    today = date.today()
    first_of_this_month = today.replace(day=1)
    last_day_prev_month = first_of_this_month - timedelta(days=1)
    while last_day_prev_month.weekday() >= 5:  # 5=토, 6=일
        last_day_prev_month -= timedelta(days=1)
    return last_day_prev_month.strftime("%Y%m%d")


def month_end_before(base_date_str: str) -> str:
    """base_date_str(YYYYMMDD) 이전 달의 말일을 계산 (재시도용)."""
    d = date(int(base_date_str[:4]), int(base_date_str[4:6]), int(base_date_str[6:8]))
    first_of_that_month = d.replace(day=1)
    prev_month_end = first_of_that_month - timedelta(days=1)
    while prev_month_end.weekday() >= 5:
        prev_month_end -= timedelta(days=1)
    return prev_month_end.strftime("%Y%m%d")


def main():
    session = get_session()
    base_date = latest_month_end()

    xml_text = fetch_fund_fees(session, base_date, name_query="상장지수")
    rows = parse_rows(xml_text)

    # 전월 말일 데이터도 아직 없으면(공시 시차 등) 한 달 더 전으로 재시도
    if not rows:
        print(f"{base_date} 기준 결과가 없어 한 달 전 날짜로 재시도합니다...")
        base_date = month_end_before(base_date)
        xml_text = fetch_fund_fees(session, base_date, name_query="상장지수")
        rows = parse_rows(xml_text)

    print(f"기준일자: {base_date}")
    print(f"수집된 행 수: {len(rows)}")

    if rows:
        print("\n[매핑 검증용] 첫 번째 행 - KOFIA 화면과 대조해보세요:")
        for k, v in rows[0].items():
            print(f"  {k}: {v}")
    else:
        print("여전히 결과가 비어있습니다. 요청 형식/세션이 예상과 다를 수 있어요.")
        print("아래 원본 응답 앞부분을 확인해보세요:")
        print(xml_text[:1000])
        return

    out_path = f"etf_ter_{base_date}.csv"
    with open(out_path, "w", newline="", encoding="utf-8-sig") as f:
        writer = csv.DictWriter(f, fieldnames=rows[0].keys())
        writer.writeheader()
        writer.writerows(rows)
    print(f"\n저장 완료: {out_path}")

    save_to_sqlite(rows, base_date)
    print(f"SQLite 저장 완료: {DB_PATH} (같은 기준일자로 재실행해도 중복 없이 덮어씁니다)")

    export_latest_json()


if __name__ == "__main__":
    main()
