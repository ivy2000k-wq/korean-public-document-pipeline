# [공개판] 보안 마스킹: 가리거나 대체한 항목은 API 인증키(환경변수 FISIS_API_KEY로 대체).
# API 키와 비밀번호는 코드에 두지 않고, 수집한 자료와 분석 결과도 이 저장소에 넣지 않았다.
"""
국내은행 BIS 비율 수집 및 연도별 분산 계산 (FISIS Open API)
박사논문 종속변수 보조변수2: 은행권 BIS 비율 연도별 분산

실행:
    python collect_bis.py          # 전체 수집
    python collect_bis.py --probe  # 응답 구조 확인 (국민은행 1건)
"""

import argparse
import json
import logging
import os
import sys
import time

import pandas as pd
import requests

# ── 상수 ──────────────────────────────────────────────────────────────────────

AUTH = os.environ.get("FISIS_API_KEY", "")
BASE_URL = "http://fisis.fss.or.kr/openapi/statisticsInfoSearch.json"

PARAMS_BASE = {
    "lang": "kr",
    "auth": AUTH,
    "listNo": "SA014",
    "accountCd": "A",       # BIS기준 자기자본비율
    "term": "Y",
    "startBaseMm": "199801",
    "endBaseMm": "202512",
}

# 34개 은행 (폐쇄은행 포함 — 1998~2000년대 초 생존편향 방지)
BANKS = {
    "0010927": "국민은행",
    "0010014": "국민은행(구)[폐]",
    "0010004": "서울은행[폐]",
    "0011625": "신한은행",
    "0010005": "신한은행(구)[폐]",
    "0010016": "아이엠뱅크",
    "0010001": "우리은행",
    "0010003": "조흥은행[폐]",
    "0013909": "주식회사 하나은행",
    "0010012": "평화은행[폐]",
    "0010010": "하나은행(구)[폐]",
    "0011228": "하나은행[폐]",
    "0010002": "한국스탠다드차타드은행",
    "0010006": "한국씨티은행",
    "0010013": "한국외환은행[폐]",
    "0010015": "한국주택은행[폐]",
    "0015130": "주식회사 카카오뱅크",
    "0014674": "주식회사 케이뱅크",
    "0017801": "토스뱅크 주식회사",
    "0010023": "강원은행[폐]",
    "0010024": "경남은행",
    "0010019": "광주은행",
    "0010017": "부산은행",
    "0010022": "전북은행",
    "0010020": "제주은행",
    "0010025": "충북은행[폐]",
    "0010027": "농업협동조합중앙회[폐]",
    "0013175": "농협은행주식회사",
    "0010028": "수산업협동조합중앙회[폐]",
    "0014807": "수협은행",
    "0010026": "중소기업은행",
    "0010029": "축산업협동조합[폐]",
    "0010030": "한국산업은행",
    "0010031": "한국수출입은행",
}

LOG_DIR = os.path.join(os.path.expanduser("~"), "Downloads", "logs")
OUTPUT_FILE = os.path.join(os.path.expanduser("~"), "Downloads", "은행권_BIS_분산.xlsx")

# ── 로깅 설정 ─────────────────────────────────────────────────────────────────

os.makedirs(LOG_DIR, exist_ok=True)

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    handlers=[
        logging.FileHandler(os.path.join(LOG_DIR, "bis_log.txt"), encoding="utf-8"),
        logging.StreamHandler(sys.stdout),
    ],
)
log = logging.getLogger(__name__)

# ── API 호출 ──────────────────────────────────────────────────────────────────

def fetch_bank(finance_cd: str) -> dict | None:
    params = {**PARAMS_BASE, "financeCd": finance_cd}
    try:
        resp = requests.get(BASE_URL, params=params, timeout=10)
        resp.raise_for_status()
        raw = resp.json()
    except Exception as e:
        log.error(f"[{finance_cd}] 호출 실패: {e}")
        return None

    raw_path = os.path.join(LOG_DIR, f"bis_raw_{finance_cd}.json")
    with open(raw_path, "w", encoding="utf-8") as f:
        json.dump(raw, f, ensure_ascii=False, indent=2)

    return raw


def parse_rows(raw: dict, finance_cd: str, finance_nm: str) -> list[dict]:
    rows = []
    try:
        items = raw["result"]["list"]
    except (KeyError, TypeError):
        log.warning(f"[{finance_cd}] result.list 없음")
        return rows

    for item in items:
        base_month = str(item.get("base_month", ""))
        year_str = base_month[:4]
        if not year_str.isdigit():
            continue

        # BIS 비율은 'a' 컬럼 (accountCd=A → 컬럼 a)
        val_raw = item.get("a", "")
        if val_raw == "" or val_raw is None:
            # [폐] 은행 폐쇄 이후 결측은 정상 — 0 채움 금지
            continue
        try:
            bis_ratio = float(str(val_raw).replace(",", ""))
        except ValueError:
            continue

        rows.append({
            "finance_cd": finance_cd,
            "finance_nm": finance_nm,
            "year": int(year_str),
            "bis_ratio": bis_ratio,
        })

    return rows


# ── 메인 ──────────────────────────────────────────────────────────────────────

def probe():
    """국민은행 1건 호출 → JSON 구조 출력 (컬럼 확인용)"""
    cd = "0010927"
    log.info(f"[probe] 국민은행({cd}) 호출")
    raw = fetch_bank(cd)
    if raw is None:
        log.error("probe 실패")
        return

    print("\n=== 응답 최상위 키 ===")
    print(list(raw.keys()))

    result = raw.get("result", {})
    print("\n=== result 키 ===")
    print(list(result.keys()))

    items = result.get("list", [])
    if items:
        print(f"\n=== list 첫 번째 행 (총 {len(items)}행) ===")
        print(json.dumps(items[0], ensure_ascii=False, indent=2))
        print(f"\n=== list 마지막 행 ===")
        print(json.dumps(items[-1], ensure_ascii=False, indent=2))
    else:
        print("list 비어 있음")


def main():
    all_rows: list[dict] = []
    success, fail = 0, 0

    log.info(f"수집 시작: {len(BANKS)}개 은행")

    for i, (cd, nm) in enumerate(BANKS.items(), 1):
        raw = fetch_bank(cd)
        if raw is None:
            fail += 1
            log.warning(f"[{i:02d}/{len(BANKS)}] {nm}({cd}) 실패")
            time.sleep(0.5)
            continue

        rows = parse_rows(raw, cd, nm)
        all_rows.extend(rows)
        success += 1
        log.info(f"[{i:02d}/{len(BANKS)}] {nm}({cd}) 완료 — {len(rows)}개 연도")
        time.sleep(0.5)

    log.info(f"수집 완료: 성공 {success}개, 실패 {fail}개, 전체 행 {len(all_rows)}개")

    if not all_rows:
        log.error("수집된 데이터 없음. 종료.")
        sys.exit(1)

    # ── bis_long 구성 ──────────────────────────────────────────────────────────
    bis_long = pd.DataFrame(all_rows, columns=["finance_cd", "finance_nm", "year", "bis_ratio"])
    bis_long = bis_long.sort_values(["year", "finance_cd"]).reset_index(drop=True)

    # ── bis_variance 계산 ──────────────────────────────────────────────────────
    # 표본표준편차(ddof=1): 연도별 현존 은행들을 모집단이 아닌 표본으로 취급
    # 2008년 이후 바젤II 산출기준 변경으로 시계열 불연속 가능 — 별도 가공 없이 해석 시 유의
    agg = (
        bis_long.groupby("year")["bis_ratio"]
        .agg(
            n_banks="count",
            bis_mean="mean",
            bis_std=lambda x: x.std(ddof=1),
            bis_var=lambda x: x.var(ddof=1),
        )
        .reindex(range(1998, 2026))  # 1998~2025 전 연도 행 보장
        .reset_index()
    )
    agg["year"] = agg["year"].astype(int)

    # 소표본 경고
    small = agg[agg["n_banks"].notna() & (agg["n_banks"] < 5)]
    if not small.empty:
        log.warning(f"소표본 연도(n_banks < 5): {small['year'].tolist()}")

    # ── 엑셀 저장 ─────────────────────────────────────────────────────────────
    with pd.ExcelWriter(OUTPUT_FILE, engine="openpyxl") as writer:
        bis_long.to_excel(writer, sheet_name="bis_long", index=False)
        agg.to_excel(writer, sheet_name="bis_variance", index=False)

    log.info(f"저장 완료: {OUTPUT_FILE}")
    log.info(f"  bis_long    : {len(bis_long)}행")
    log.info(f"  bis_variance: {len(agg)}행 (1998~2025)")


# ── 진입점 ────────────────────────────────────────────────────────────────────

if __name__ == "__main__":
    parser = argparse.ArgumentParser()
    parser.add_argument("--probe", action="store_true", help="국민은행 1건 호출, 구조 확인 후 종료")
    args = parser.parse_args()

    if args.probe:
        probe()
    else:
        main()
