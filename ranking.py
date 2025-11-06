"""
requirements:
  pip install requests beautifulsoup4 lxml pandas openpyxl
"""

import re
import time
from typing import List, Dict, Optional, Tuple

import requests
from bs4 import BeautifulSoup
import pandas as pd

# ----------------------------------------------------
# 파일 경로
# ----------------------------------------------------
JOBS_CSV = "jobs.csv"  # 컬럼: 파벌,직업,전직명
RANK_ALIAS_CSV = "rank_alias.csv"  # 컬럼: rank,파벌,외호
OUTPUT_XLSX = "hon_ranking_by_faction.xlsx"


# ----------------------------------------------------
# 전직명 -> 파벌 매핑 로더
# ----------------------------------------------------
def load_job_to_faction(csv_path: str) -> Dict[str, str]:
    df = pd.read_csv(csv_path, encoding="utf-8-sig")
    required = {"파벌", "직업", "전직명"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"CSV에 다음 컬럼이 없습니다: {sorted(missing)}")

    # 문자열 정리
    df["파벌"] = df["파벌"].astype(str).str.strip()
    df["직업"] = df["직업"].astype(str).str.strip()
    df["전직명"] = df["전직명"].astype(str).str.strip()

    mapping: Dict[str, str] = {}
    conflicts = []
    for _, row in df.iterrows():
        job_name = row["전직명"]
        faction = row["파벌"]
        if not job_name or not faction:
            continue
        prev = mapping.get(job_name)
        if prev is None:
            mapping[job_name] = faction
        elif prev != faction:
            conflicts.append((job_name, prev, faction))  # 필요시 처리 정책 변경

    if conflicts:
        print("⚠️ 전직명-파벌 충돌(처음 값 유지):")
        for name, a, b in conflicts:
            print(f"  - {name}: {a} vs {b}")
    return mapping


# 전직명→파벌, 필터 대상
JOB_TO_FACTION = load_job_to_faction(JOBS_CSV)
JOB_FILTER = set(JOB_TO_FACTION.keys())

# ----------------------------------------------------
# 랭크 구간 버킷 정의 (1~10)
# ----------------------------------------------------
RANK_BUCKETS: Dict[int, Tuple[int, int]] = {
    1: (1, 1),
    2: (2, 3),
    3: (4, 7),
    4: (8, 14),
    5: (15, 22),
    6: (23, 32),
    7: (33, 48),
    8: (49, 72),
    9: (73, 108),
    10: (109, 10**9),  # 그 외
}


def _bucket_of(rank: int) -> int:
    for bucket_id, (lo, hi) in RANK_BUCKETS.items():
        if lo <= rank <= hi:
            return bucket_id
    return 10


# ----------------------------------------------------
# (버킷, 파벌) -> 외호 매핑 로더
# ----------------------------------------------------
def load_rank_label_map(csv_path: str) -> Dict[Tuple[int, str], str]:
    df = pd.read_csv(csv_path, encoding="utf-8-sig")
    required = {"rank", "파벌", "외호"}
    missing = required - set(df.columns)
    if missing:
        raise ValueError(f"CSV에 다음 컬럼이 없습니다: {sorted(missing)}")

    df["rank"] = df["rank"].apply(lambda x: int(str(x).strip()))
    df["파벌"] = df["파벌"].astype(str).str.strip()
    df["외호"] = df["외호"].astype(str).str.strip()

    label_map: Dict[Tuple[int, str], str] = {}
    for _, row in df.iterrows():
        label_map[(int(row["rank"]), row["파벌"])] = row["외호"]
    return label_map


RANK_LABEL_MAP = load_rank_label_map(RANK_ALIAS_CSV)


def rank_to_label(rank: int, faction: str) -> str:
    bucket = _bucket_of(rank)
    return RANK_LABEL_MAP.get((bucket, faction), "-")


def parse_int_any(value: str) -> Optional[int]:
    if not value:
        return None
    m = re.search(r"\d+", str(value))
    return int(m.group()) if m else None


# ----------------------------------------------------
# 크롤링 설정
# ----------------------------------------------------
BASE_URL = "https://hon.mgame.com/ranking/"
COMMON_PARAMS = {
    "rtype": "R",
    "searchName": "chname",
    "searchWord": "",
    "partition": "",
    "ajaxList": "true",
}
HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Macintosh; Intel Mac OS X 10_15_7) "
        "AppleWebKit/537.36 (KHTML, like Gecko) "
        "Chrome/120.0.0.0 Safari/537.36"
    ),
    "Referer": BASE_URL,
    "Accept-Language": "ko,ko-KR;q=0.9,en;q=0.8",
}


def fetch_page_html(
    page: int, retries: int = 3, backoff_sec: float = 1.0
) -> Optional[str]:
    params = {**COMMON_PARAMS, "page": page}
    for attempt in range(1, retries + 1):
        try:
            res = requests.get(BASE_URL, params=params, headers=HEADERS, timeout=15)
            if not res.encoding or res.encoding.lower() in ("iso-8859-1", "ascii"):
                res.encoding = res.apparent_encoding
            res.raise_for_status()
            return res.text
        except Exception as e:
            if attempt == retries:
                print(f"[p{page}] ❌ 요청 실패: {e}")
                return None
            time.sleep(backoff_sec * attempt)
    return None


def parse_fragment(html: str) -> Tuple[List[Dict[str, str]], List[str]]:
    soup = BeautifulSoup(html, "lxml")
    table = soup.select_one("table")
    if table is None:
        return [], []
    rows = table.select("tr")
    if len(rows) < 2:
        return [], []
    ths = rows[0].select("th")
    headers = (
        [th.get_text(strip=True) for th in ths]
        if ths
        else [td.get_text(strip=True) for td in rows[0].select("td")]
    )
    out: List[Dict[str, str]] = []
    for tr in rows[1:]:
        tds = tr.select("td")
        if not tds:
            continue
        values = [td.get_text(strip=True) for td in tds]
        if len(values) < len(headers):
            values += [""] * (len(headers) - len(values))
        values = values[: len(headers)]
        row = dict(zip(headers, values))
        out.append(row)
    return out, headers


def filter_rows_by_job(rows: List[Dict[str, str]]) -> List[Dict[str, str]]:
    return [r for r in rows if r.get("직업", "").strip() in JOB_FILTER]


def collect_filtered(
    min_count: int = 108,
    start_page: int = 1,
    first_pass_end: int = 40,
    delay_sec: float = 0.6,
    max_extra_pages: int = 200,
) -> List[Dict[str, str]]:
    collected: List[Dict[str, str]] = []
    headers_ref: Optional[List[str]] = None

    page = start_page
    while page <= first_pass_end:
        html = fetch_page_html(page)
        if html is None:
            page += 1
            continue
        chunk, headers = parse_fragment(html)
        if headers_ref is None and headers:
            headers_ref = headers
        if not chunk:
            print(f"[p{page}] 데이터 없음 → 건너뜀")
            page += 1
            continue

        filtered = filter_rows_by_job(chunk)
        for r in filtered:
            r["_page"] = str(page)
        collected.extend(filtered)
        print(
            f"[p{page}] 수집 {len(chunk)}행 → 필터 {len(filtered)}행 | 누적 {len(collected)}"
        )
        time.sleep(delay_sec)
        page += 1

    extra_checked = 0
    while len(collected) < min_count and extra_checked < max_extra_pages:
        html = fetch_page_html(page)
        if html is None:
            page += 1
            extra_checked += 1
            continue
        chunk, _ = parse_fragment(html)
        if not chunk:
            print(f"[p{page}] 더 이상 데이터가 없습니다. (조기 종료)")
            break
        filtered = filter_rows_by_job(chunk)
        for r in filtered:
            r["_page"] = str(page)
        collected.extend(filtered)
        print(
            f"[p{page}] 추가 수집 {len(chunk)}행 → 필터 {len(filtered)}행 | 누적 {len(collected)}/{min_count}"
        )
        time.sleep(delay_sec)
        page += 1
        extra_checked += 1

    if len(collected) < min_count:
        print(f"⚠️ 목표 {min_count}개에 미달 (누적 {len(collected)}개)")
    return collected


def attach_labels_and_faction(rows: List[Dict[str, str]]) -> List[Dict[str, str]]:
    def sort_key(r: Dict[str, str]):
        for k in ("서열", "순위", "랭킹", "Rank", "순번"):
            if k in r:
                v = parse_int_any(r.get(k, ""))
                if v is not None:
                    return (0, v)
        return (1, id(r))

    sorted_rows = sorted(rows, key=sort_key)
    out = []
    for i, r in enumerate(sorted_rows, start=1):
        new_r = dict(r)
        new_r["필터순위"] = str(i)

        # 직업 -> 파벌
        job = new_r.get("직업", "").strip()
        faction = JOB_TO_FACTION.get(job, "")
        new_r["파벌"] = faction

        # 파벌별 외호(라벨)
        new_r["라벨"] = rank_to_label(i, faction)
        out.append(new_r)
    return out


def _sort_key_for_rank(r: Dict[str, str]):
    """원본 표의 숫자형 순위 컬럼(서열/순위/랭킹/Rank/순번) 기준 정렬 키"""
    for k in ("서열", "순위", "랭킹", "Rank", "순번"):
        if k in r:
            v = parse_int_any(r.get(k, ""))
            if v is not None:
                return (0, v)
    return (1, id(r))


def save_excel_by_faction(rows: List[Dict[str, str]], path: str = OUTPUT_XLSX) -> None:
    """
    1) 파벌별로 분할
    2) 각 파벌 그룹 내부에서 다시 정렬(서열/순위 등 숫자 컬럼) 후
       필터순위=1..N 재부여, 라벨도 파벌/로컬랭크 기준으로 재계산
    3) 정파/사파/마교 3시트로 저장
    """
    if not rows:
        print("❌ 저장할 데이터가 없습니다.")
        return

    factions = ["정파", "사파", "마교"]
    sheets: Dict[str, pd.DataFrame] = {}

    for f in factions:
        group = [r for r in rows if r.get("파벌") == f]
        # 파벌 그룹 내 정렬
        group_sorted = sorted(group, key=_sort_key_for_rank)

        # 로컬 재순위 & 라벨 재계산
        new_group = []
        for i, r in enumerate(group_sorted, start=1):
            rr = dict(r)
            rr["필터순위"] = str(i)  # ← 파벌 시트 내 1..N
            rr["라벨"] = rank_to_label(i, f)  # ← 파벌·로컬랭크 기반 외호
            new_group.append(rr)

        df = pd.DataFrame(new_group)

        # 보기 좋은 컬럼 순서
        if not df.empty:
            cols = list(df.columns)
            ordered = []
            for k in ("서열", "순위", "랭킹", "Rank", "순번"):
                if k in cols:
                    ordered.append(k)
            for k in ("필터순위", "라벨", "파벌"):
                if k in cols and k not in ordered:
                    ordered.append(k)
            for k in cols:
                if k not in ordered and k != "_page":
                    ordered.append(k)
            if "_page" in cols:
                ordered.append("_page")
            df = df.reindex(columns=ordered)

        sheets[f] = df

    # 엑셀 저장
    with pd.ExcelWriter(path, engine="openpyxl") as writer:
        for f in factions:
            sheets[f].to_excel(writer, sheet_name=f, index=False)

    print(f"✅ 엑셀 저장 완료: {path} (파벌별 필터순위 1..N 재계산)")


def collect_filtered_with_quota(
    min_per_faction: Dict[str, int],
    start_page: int = 1,
    first_pass_end: int = 40,
    delay_sec: float = 0.6,
    max_extra_pages: int = 500,
) -> List[Dict[str, str]]:
    """
    1) start_page ~ first_pass_end까지 1차 수집
    2) 이후에는 파벌별 최소 수(min_per_faction)를 채울 때까지 추가로 수집
       - 페이지는 1씩 증가
       - 테이블이 비면 조기 종료
       - 안전장치: 최대 추가 페이지 수 제한
    """
    collected: List[Dict[str, str]] = []
    faction_counts: Dict[str, int] = {"정파": 0, "사파": 0, "마교": 0}

    def add_chunk(rows: List[Dict[str, str]], page: int):
        nonlocal collected, faction_counts
        filtered = filter_rows_by_job(rows)
        for r in filtered:
            # 파벌 붙여서 카운트 (수집 단계에서 미리 넣어둠)
            job = r.get("직업", "").strip()
            faction = JOB_TO_FACTION.get(job, "")
            r["파벌"] = faction
            r["_page"] = str(page)
            collected.append(r)
            if faction in faction_counts:
                faction_counts[faction] += 1

    # 1차 수집
    page = start_page
    while page <= first_pass_end:
        html = fetch_page_html(page)
        if html is None:
            page += 1
            continue
        chunk, _ = parse_fragment(html)
        if not chunk:
            page += 1
            continue
        add_chunk(chunk, page)
        print(
            f"[p{page}] 누적: 정파 {faction_counts['정파']}, 사파 {faction_counts['사파']}, 마교 {faction_counts['마교']}"
        )
        time.sleep(delay_sec)
        page += 1

    # 각 파벌이 목표를 채웠는지 확인
    def quota_met() -> bool:
        return all(
            faction_counts.get(f, 0) >= min_per_faction.get(f, 0)
            for f in min_per_faction.keys()
        )

    # 2차: 쿼터 채울 때까지 추가 수집
    extra_checked = 0
    while not quota_met() and extra_checked < max_extra_pages:
        html = fetch_page_html(page)
        if html is None:
            page += 1
            extra_checked += 1
            continue
        chunk, _ = parse_fragment(html)
        if not chunk:
            print(f"[p{page}] 더 이상 데이터가 없습니다. (조기 종료)")
            break
        add_chunk(chunk, page)
        print(
            f"[p{page}] 추가 누적: 정파 {faction_counts['정파']}, 사파 {faction_counts['사파']}, 마교 {faction_counts['마교']} "
            f"| 목표: {min_per_faction}"
        )
        time.sleep(delay_sec)
        page += 1
        extra_checked += 1

    # 미달 경고
    for f in min_per_faction:
        if faction_counts.get(f, 0) < min_per_faction[f]:
            print(
                f"⚠️ {f} 목표 {min_per_faction[f]}명 미달 (누적 {faction_counts.get(f,0)}명)"
            )

    return collected


# ----------------------------------------------------
# 실행부
# ----------------------------------------------------
if __name__ == "__main__":
    # 파벌별 최소 인원 목표
    quota = {"정파": 120, "사파": 120, "마교": 120}

    # 1) 파벌별 쿼터 달성까지 수집
    result = collect_filtered_with_quota(
        min_per_faction=quota,
        start_page=1,
        first_pass_end=40,
        delay_sec=0.6,
        max_extra_pages=500,
    )

    # 2) 재순위/라벨/파벌 부착 (시트별로 1..N 재계산은 기존 save_excel_by_faction에서 처리)
    result = attach_labels_and_faction(result)

    # 3) 파벌별 시트로 저장 (시트 내부에서 1..N 재부여 + 라벨 재계산)
    save_excel_by_faction(result, OUTPUT_XLSX)
