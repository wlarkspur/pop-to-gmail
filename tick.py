"""시계. 텔레그램 봇(Cloudflare Worker)이 정시와 30분에 pop2gmail.yml을 부르면, 그 실행이 메일을 가져오면서 이 파일도 돌린다.

칼리닌그라드 시각을 보고 지금 할 작업과, 처리할 승인 요청이 있을 때만 발송 작업을 부른다 (실행 1번 = 1분으로 계산되므로 한 실행에 모음).
GitHub 자체 예약(schedule)은 몇 시간씩 밀려서 예비로만 남겨 둔다.
각 작업은 이미 했으면 그냥 끝나게 되어 있어서 두 번 불려도 문제없다.
"""
from __future__ import annotations

import datetime as dt
import os
import sys

import requests

import ru_calendar

KLD = dt.timezone(dt.timedelta(hours=2))


def due(now: dt.datetime) -> list[str]:
    h, first, d = now.hour, now.minute < 30, now.day  # first: 정시 회차 (조금 늦게 시작해도 걸리게 30분 폭)
    jobs = []
    if (8 <= h < 12 or (h == 12 and first)) and salary_due(now.date()):
        jobs.append("salary_fx.yml")  # 급여환율: 기준일에만 08:00~12:00 30분마다
    if d <= 3 and h == 6 and first:
        jobs.append("fx_cbr.yml")  # CBR 일별 환율: 매월 1~3일 06:00
    if d <= 3 and h == 8 and first:
        jobs.append("meal.yml")  # 식대 시트: 매월 1~3일 08:00
    if d <= 5 and h == 7 and first:
        jobs.append("daily.yml")  # 가마감용 Daily Report: 매월 1~5일 07:00 (YSKD가 늦게 오는 편, 이미 있으면 건너뜀)
    return jobs


def salary_due(today: dt.date) -> bool:
    """오늘이 급여환율 기준일인가. 저장소 달력(ru_holidays.json)만 보고 판단, 그 해 달력이 없으면 작업 쪽에서 판단하게 True."""
    nxt = today + dt.timedelta(days=31)
    if not (ru_calendar.has_year(today.year) and ru_calendar.has_year(nxt.year)):
        return True
    return any(rate == today for y, m in {(today.year, today.month), (nxt.year, nxt.month)}
               for _, _, rate in ru_calendar.schedule(y, m))


def dispatch(w: str):
    repo, token = os.environ["GITHUB_REPOSITORY"], os.environ["GITHUB_TOKEN"]
    r = requests.post(f"https://api.github.com/repos/{repo}/actions/workflows/{w}/dispatches",
                      headers={"Authorization": f"Bearer {token}", "Accept": "application/vnd.github+json"},
                      json={"ref": "main"}, timeout=30)
    print(w, r.status_code)
    r.raise_for_status()


def main() -> int:
    now = dt.datetime.now(KLD)
    jobs = due(now)
    for w in jobs:
        dispatch(w)
    if 7 <= now.hour < 21:  # 제어판 승인 확인: 읽기만 하고, 처리할 것이 있을 때만 발송 작업을 부름
        import notice_queue
        if notice_queue.waiting():
            dispatch("notice_send.yml")
            jobs.append("notice_send.yml")
    print(f"{now:%m/%d %H:%M} 칼리닌그라드: {', '.join(jobs) or '할 작업 없음'}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
