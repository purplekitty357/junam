"""
저수지 조류(녹조) 상태 판정 프로그램 - 고등학생 탐구용 모형
※ 실시간 자료나 공식 경보가 아니며, 같은 시점의 측정값으로 상태를 "판별"합니다.

준비: pip install openpyxl
실행: python algae_monitor.py   (엑셀 파일 2개를 이 파일과 같은 폴더에 둡니다)
"""
from math import log10
from pathlib import Path

# ── 1. 판정에 쓰는 기준값 ─────────────────────────────
CHL_ALERT = 70      # 클로로필-a(mg/m³), 이상이면 경계 : 농식품부 현행 기준
CHL_CAUTION = 35    # 클로로필-a(mg/m³), 초과하면 주의 : 농식품부 현행 기준
TP_WATCH = 0.03     # 총인(mg/L), 초과하면 관심        : 오렌지3로 도출한 후보 기준
TP_FARM = 0.1       # 총인(mg/L), 비교용               : 농업용수 수질 기준에서 참고한 농도

# 단계별 (측정 횟수, 대응) : 측정 횟수는 우리의 제안
ACTIONS = {
    "경계": ("주 2회", "독소 조사, 탐방객 안내"),
    "주의": ("주 1회", "피코시아닌 추가 측정"),
    "관심": ("연중 월 2회", "측정 횟수 늘리기"),
    "평상시": ("월 1회", "정기 측정 유지 (총질소, 총인, 클로로필-a)"),
}


# ── 2. 판정 함수 : 위에서부터 차례로 묻고, 처음 해당하는 단계로 정한다 ──
def judge(chl, tp):
    if chl < 0 or tp < 0:
        raise ValueError("측정값은 음수가 될 수 없습니다.")
    if chl >= CHL_ALERT:
        return "경계"
    if chl > CHL_CAUTION:
        return "주의"
    if tp > TP_WATCH:
        return "관심"
    return "평상시"


# ── 2-1. 추가 조치 함수 : 현장 상황에 맞는 조치를 모두 모은다 (우리의 제안) ──
# ※ 추가 조치는 단계 판정을 바꾸지 않는다. 단계는 judge()의 결과 그대로이다.
# 입력은 모두 True(그렇다) 또는 False(아니다)
# 연속주의 : 지난 측정과 이번 측정이 2회 연속 "주의" 이상이면 True
def 추가조치(집중강우, 수온상승, 조류징후, 연속주의):
    조치 = []
    if 집중강우:
        조치.append("오염물질 유입 확인을 위한 추가 채수")
    if 수온상승:
        조치.append("수온과 조류 지표 집중 관찰")
    if 조류징후:
        조치.append("채수 및 정밀 분석 빈도 강화")
    if 연속주의:
        조치.append("원인 파악을 위한 현장 조사")
    return 조치 or ["추가 조치 없음"]    # 목록이 비어 있으면 "추가 조치 없음"


# ── 3. TSIko(한국형 부영양화 지수) 계산 함수 ──────────
# 출처: 호소의 부영양화정도 평가방법 [별표], 국가법령정보센터
def tsi_ko(toc, tp, chl):
    if min(toc, tp, chl) <= 0:
        raise ValueError("로그를 계산하려면 세 값이 모두 0보다 커야 합니다.")
    tsi_toc = 17.9 + 64.4 * log10(toc)
    tsi_tp = 114.6 + 43.3 * log10(tp)
    tsi_chl = 12.2 + 38.6 * log10(chl)
    return 0.5 * tsi_toc + 0.25 * tsi_chl + 0.25 * tsi_tp


def tsi_grade(tsi):
    if tsi < 30:
        return "빈영양"
    if tsi < 50:
        return "중영양"
    if tsi < 70:
        return "부영양"
    return "과영양"


# ── 4. 엑셀 읽기 : 열 이름 앞의 오렌지3 표시(C#, mC# 등)를 떼어 낸다 ──
def read_excel(filename):
    from openpyxl import load_workbook
    path = Path(__file__).parent / filename
    rows = list(load_workbook(path).active.values)
    names = [name.split("#")[-1] for name in rows[0]]   # "C#총인" → "총인"
    return [dict(zip(names, row)) for row in rows[1:]]


# ── 5. 총인 규칙의 성능 : 네 가지 경우를 세어 본다 ─────
def test_rule(rows, limit):
    normal = false_alarm = missed = hit = 0
    for row in rows:
        alarm = row["총인"] > limit                  # 규칙의 판정
        bloom = row["클로로필에이"] > CHL_CAUTION    # 클로로필-a 기준 초과 여부
        if alarm and bloom:
            hit += 1            # 맞힌 기준 초과
        elif alarm:
            false_alarm += 1    # 기준 초과로 잘못 분류
        elif bloom:
            missed += 1         # 놓친 기준 초과
        else:
            normal += 1         # 정상 판정
    return normal, false_alarm, missed, hit


def mean(values):
    return sum(values) / len(values)


# ── 6. 실행 : 주남 12개월 판정 → 전국 시험 비교 ────────
def main():
    print("[주남저수지 2025년 월별 판정]")
    print("※ 월별 TSIko는 참고값입니다. 공식 평가는 연평균 농도로 계산합니다.")
    print("  월   Chl-a    총인    TOC  TSIko  영양상태  단계 (측정 횟수 / 대응)")
    stages, scores = [], []
    junam = read_excel("3_시험용_주남.xlsx")
    for row in junam:
        chl, tp, toc = row["클로로필에이"], row["총인"], row["총유기탄소"]
        stage, score = judge(chl, tp), tsi_ko(toc, tp, chl)
        often, action = ACTIONS[stage]
        stages.append(stage)
        scores.append(score)
        print(f"{row['월']:>4} {chl:>7.1f} {tp:>7.3f} {toc:>6.1f} {score:>6.1f}"
              f"  {tsi_grade(score)}    {stage} ({often} / {action})")

    print("\n단계별 횟수:", ", ".join(f"{s} {stages.count(s)}회" for s in ACTIONS))
    hyper = sum(tsi_grade(s) == "과영양" for s in scores)
    print(f"월별 TSIko(참고값): 과영양 {hyper}회")

    # 연간 지수: 먼저 12개월 농도를 평균 내고, 그 평균 농도를 식에 넣는다
    year = tsi_ko(mean([row["총유기탄소"] for row in junam]),
                  mean([row["총인"] for row in junam]),
                  mean([row["클로로필에이"] for row in junam]))
    print(f"2025년 연간 TSIko: {year:.1f} ({tsi_grade(year)})")

    # 추가 조치 예시: 8월 측정값에 집중강우가 있었다고 가정한다. 단계는 그대로이다.
    print("\n[추가 조치 예시] 클로로필-a 6.6, 총인 0.043, 집중강우 있음")
    print("단계:", judge(6.6, 0.043), "/ 추가 조치:", ", ".join(추가조치(True, False, False, False)))

    rows = read_excel("2_시험용_전국.xlsx")
    print(f"\n[전국 시험 자료 {len(rows)}행: 총인 규칙 비교]")
    for limit in (TP_WATCH, TP_FARM):
        normal, false_alarm, missed, hit = test_rule(rows, limit)
        sensitivity = hit / (hit + missed) * 100               # 클로로필-a 기준 초과 중 찾아낸 비율
        specificity = normal / (normal + false_alarm) * 100    # 클로로필-a 기준 이하 중 바르게 판정한 비율
        print(f"총인 {limit} 초과: 정상 판정 {normal}, 기준 초과로 잘못 분류 {false_alarm}, "
              f"놓친 기준 초과 {missed}, 맞힌 기준 초과 {hit}"
              f" → 민감도 {sensitivity:.1f}%, 특이도 {specificity:.1f}%")


if __name__ == "__main__":
    main()
