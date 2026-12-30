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
TP_FARM = 0.1       # 총인(mg/L), 비교용               : 농업용수 기준

# 단계별 (측정 횟수, 대응) : 측정 횟수는 우리의 제안
ACTIONS = {
    "경계": ("주 2회", "독소 조사, 탐방객 안내"),
    "주의": ("주 1회", "피코시아닌 추가 측정"),
    "관심": ("연중 월 2회", "추가 조치 없이 측정 횟수 늘리기"),
    "평상시": ("월 1회", "추가 조치 없이 정기 측정 유지"),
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


# ── 3. TSIko(한국형 부영양화 지수) 계산 함수 ──────────
def tsi_ko(cod, tp, chl):
    if min(cod, tp, chl) <= 0:
        raise ValueError("로그를 계산하려면 세 값이 모두 0보다 커야 합니다.")
    tsi_cod = 5.8 + 64.4 * log10(cod)
    tsi_tp = 114.6 + 43.3 * log10(tp)
    tsi_chl = 12.2 + 38.6 * log10(chl)
    return 0.5 * tsi_cod + 0.25 * tsi_tp + 0.25 * tsi_chl


def tsi_grade(tsi):
    if tsi <= 30:
        return "빈영양"
    if tsi <= 50:
        return "중영양"
    if tsi <= 70:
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
        bloom = row["클로로필에이"] > CHL_CAUTION    # 실제 녹조 발생 여부
        if alarm and bloom:
            hit += 1            # 맞힌 녹조
        elif alarm:
            false_alarm += 1    # 헛경보
        elif bloom:
            missed += 1         # 놓친 녹조
        else:
            normal += 1         # 정상 판정
    return normal, false_alarm, missed, hit


# ── 6. 실행 : 주남 12개월 판정 → 전국 시험 비교 ────────
def main():
    print("[주남저수지 2025년 월별 판정]")
    print("  월   Chl-a    총인    COD  TSIko  영양상태  단계 (측정 횟수 / 대응)")
    stages, scores = [], []
    for row in read_excel("3_시험용_주남.xlsx"):
        chl, tp, cod = row["클로로필에이"], row["총인"], row["화학적산소요구량"]
        stage, score = judge(chl, tp), tsi_ko(cod, tp, chl)
        often, action = ACTIONS[stage]
        stages.append(stage)
        scores.append(score)
        print(f"{row['월']:>4} {chl:>7.1f} {tp:>7.3f} {cod:>6.1f} {score:>6.1f}"
              f"  {tsi_grade(score)}    {stage} ({often} / {action})")

    print("\n단계별 횟수:", ", ".join(f"{s} {stages.count(s)}회" for s in ACTIONS))
    hyper = sum(tsi_grade(s) == "과영양" for s in scores)
    print(f"종합 TSIko 평균 {sum(scores) / len(scores):.1f}, 과영양 {hyper}회")

    rows = read_excel("2_시험용_전국.xlsx")
    print(f"\n[전국 시험 자료 {len(rows)}행: 총인 규칙 비교]")
    for limit in (TP_WATCH, TP_FARM):
        normal, false_alarm, missed, hit = test_rule(rows, limit)
        sensitivity = hit / (hit + missed) * 100               # 실제 녹조 중 찾아낸 비율
        specificity = normal / (normal + false_alarm) * 100    # 녹조 아님 중 바르게 판정한 비율
        print(f"총인 {limit} 초과: 정상 판정 {normal}, 헛경보 {false_alarm}, "
              f"놓친 녹조 {missed}, 맞힌 녹조 {hit}"
              f" → 민감도 {sensitivity:.1f}%, 특이도 {specificity:.1f}%")


if __name__ == "__main__":
    main()
