"""예시 가계부 데이터(sample/가계부_예시.csv)를 만드는 스크립트.

실제 데이터가 아니라 연습용으로 무작위로 만든 값입니다.
같은 결과가 나오도록 난수 시드를 고정해 두었습니다.
"""
import csv
import random
from datetime import date, timedelta
from pathlib import Path

random.seed(2026)

# (분류, 내용 후보, 1회 금액 범위, 한 달 평균 횟수)
ITEMS = [
    ("식비", ["점심", "저녁 외식", "마트 장보기", "배달 음식"], (7000, 45000), 18),
    ("카페·간식", ["커피", "빵집", "편의점 간식"], (2500, 9000), 12),
    ("교통", ["버스·지하철", "택시", "주유"], (1500, 60000), 10),
    ("생활용품", ["세제·휴지", "주방용품", "온라인 쇼핑"], (5000, 50000), 3),
    ("문화·여가", ["영화", "도서 구입", "공연"], (12000, 70000), 2),
    ("통신", ["휴대전화 요금"], (55000, 55000), 1),
    ("의료", ["병원", "약국"], (5000, 30000), 1),
]

out = Path(__file__).parent / "sample" / "가계부_예시.csv"
rows = []
for month in range(6):  # 2026년 6월 ~ 11월
    first = date(2026, 6 + month, 1)
    days = (date(2026, 7 + month, 1) - first).days
    for cat, names, (lo, hi), times in ITEMS:
        for _ in range(max(1, round(random.gauss(times, times * 0.2)))):
            d = first + timedelta(days=random.randrange(days))
            amount = round(random.randint(lo, hi), -2)
            rows.append([d.isoformat(), "지출", cat, random.choice(names), amount])
    rows.append([first.isoformat(), "수입", "급여", "월급", 2_800_000])

rows.sort()
with out.open("w", newline="", encoding="utf-8-sig") as f:
    w = csv.writer(f)
    w.writerow(["날짜", "구분", "분류", "내용", "금액"])
    w.writerows(rows)
print(f"{out} 에 {len(rows)}건을 저장했습니다.")
