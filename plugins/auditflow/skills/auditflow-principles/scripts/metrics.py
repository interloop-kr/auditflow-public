"""검증 지표 5종을 작업 폴더의 auditflow/ 기록으로 계산한다. 아무 데도 보내지 않는다.

사용:
  python3 metrics.py [auditflow 폴더]            (기본: ./auditflow)
  python3 metrics.py feedback [auditflow 폴더]   커넥터 없이 쓸 때 피드백 파일을 만든다

feedback은 리뷰 지적의 구조값(카드, 플러그인 버전, 산출요소 ID, 지적 유형, 심각도, 별점, 날짜)만
auditflow/feedback.csv에 쓴다. 서버 send_feedback과 같은 값과 형식 검사를 쓴다. 지적 내용, 불편했던 곳,
회사·금액·파일명은 넣지 않는다.

읽는 파일:
  engagement.json   {"industry": ["일반"|"수주산업"|"유통"], "industry_basis": "판정 근거 자료",
                     "threads": [{"account": "매출·매출채권", "card": "revenue-receivables",
                     "items": [{"item_code": "SR-01", "status": "수행|해당없음|범위 제외|미수행|진행중", "reason": "...",
                                "wp": "4300", "location": "시트!셀", "title": "절차 한 줄"},
                               {"item_code": "ANA-3", "module": true, "wp": "4300", "status": "수행"}]}]}
                    수행기록이다. 모듈 단계는 쓰는 조서마다 wp를 붙여 따로 적는다.
                    범위 제외는 맡지 않은 범위라 완전성 분모에서 빼고 따로 센다. 사유가 없으면 남은 항목이다.
  decisions.jsonl   한 줄에 결정 하나. decision_id, kind(분기결정|판단|숫자수정|리뷰지적),
                    supersedes, is_branch_point, report_amount, threshold_amount, qualitative_reason,
                    finding_type, review_rating, worst_spot 등.
"""

import csv
import json
import os
import re
import sys

for _s in (sys.stdout, sys.stderr):  # Windows 콘솔에서 한글이 깨지지 않게
    if hasattr(_s, "reconfigure"):
        _s.reconfigure(encoding="utf-8", errors="replace")

SLUG = re.compile(r"^[a-z][a-z0-9-]{2,60}$")
ITEM = re.compile(r"^[A-Z]{2,5}-\d{1,3}[a-z]?$")
VER = re.compile(r"^\d+\.\d+\.\d+$")
FINDING = {"절차누락", "숫자오류", "근거부족", "판단오류", "형식", "불필요질문"}
SEVERITY = {"수정필수", "권고"}
FEEDBACK_COLS = ["card", "plugin_version", "item_code", "finding_type", "severity", "review_rating", "date"]


def load(folder: str):
    eng_path = os.path.join(folder, "engagement.json")
    dec_path = os.path.join(folder, "decisions.jsonl")
    eng = json.load(open(eng_path, encoding="utf-8")) if os.path.exists(eng_path) else {"threads": []}
    decs = []
    if os.path.exists(dec_path):
        for line in open(dec_path, encoding="utf-8"):
            line = line.strip()
            if line:
                decs.append(json.loads(line))
    replaced = {d["supersedes"] for d in decs if d.get("supersedes")}
    return eng, [d for d in decs if d.get("decision_id") not in replaced]


def ratio(a: int, b: int):
    return round(a / b, 4) if b else None


def metrics(eng: dict, decs: list[dict]) -> dict:
    per, closed_all, total_all = {}, 0, 0
    excluded_all = 0
    for t in eng.get("threads", []):
        items = t.get("items", [])
        excluded = [i for i in items if i.get("status") == "범위 제외" and (i.get("reason") or "").strip()]
        items = [i for i in items if i not in excluded]
        closed = [i for i in items if i.get("status") == "수행" or (i.get("status") == "해당없음" and (i.get("reason") or "").strip())]
        per[t.get("account", t.get("card", "?"))] = {"닫힘": len(closed), "전체": len(items),
                                                    "남은 항목": [i["item_code"] for i in items if i not in closed],
                                                    "범위 제외": [i["item_code"] for i in excluded]}
        excluded_all += len(excluded)
        closed_all += len(closed)
        total_all += len(items)
    reviews = [d for d in decs if d.get("kind") == "리뷰지적"]
    ratings = [d["review_rating"] for d in reviews if d.get("review_rating")]
    asked = [d for d in decs if d.get("kind") in ("분기결정", "판단")]
    marked = [d for d in asked if d.get("is_branch_point") is not None]
    unneeded = [d for d in marked if d.get("is_branch_point") is False]
    with_amt = [d for d in decs if d.get("report_amount") is not None and d.get("threshold_amount") is not None]
    trivial = [d for d in with_amt if d["report_amount"] < d["threshold_amount"] and d.get("qualitative_reason", "없음") == "없음"]
    return {
        "완전성 비율": {"목표": "100%", "값": ratio(closed_all, total_all), "닫힘": closed_all, "전체": total_all,
                  "범위 제외": excluded_all, "계정별": per},
        "숫자 오류 수": {"목표": 0, "값": sum(1 for d in reviews if d.get("finding_type") == "숫자오류")},
        "검토 용이성": {"목표": "조서별 ★4 이상", "평균": round(sum(ratings) / len(ratings), 2) if ratings else None,
                    "4점 미만 조서 수": sum(1 for r in ratings if r < 4), "평가 수": len(ratings),
                    "불편했던 곳": [d["worst_spot"] for d in reviews if d.get("worst_spot")]},
        "불필요 질문 비율": {"목표": "10% 미만", "값": ratio(len(unneeded), len(marked)),
                      "질문 수": len(asked), "리뷰어 미표시": len(asked) - len(marked)},
        "미미 사항 보고 비율": {"목표": "질적 사유 없는 건 0%", "값": ratio(len(trivial), len(with_amt)),
                         "해당 건수": len(trivial), "금액 있는 보고·질문": len(with_amt)},
    }


def plugin_version() -> str:
    here = os.path.dirname(os.path.abspath(__file__))
    path = os.path.join(here, "..", "..", "..", ".claude-plugin", "plugin.json")
    try:
        return json.load(open(path, encoding="utf-8"))["version"]
    except (OSError, KeyError, ValueError):
        return ""


def feedback_rows(decs: list[dict], default_version: str) -> tuple[list[dict], int]:
    """리뷰 지적에서 구조값만 꺼낸다. 형식이 맞지 않는 값은 비우고, 지적 유형도 별점도 없는 줄은 뺀다."""
    rows, skipped = [], 0
    for d in decs:
        if d.get("kind") != "리뷰지적":
            continue
        card = d.get("card") or ""
        ver = d.get("plugin_version") or default_version
        item = d.get("item_code")
        ftype = d.get("finding_type")
        sev = d.get("severity")
        rating = d.get("review_rating")
        rating = rating if isinstance(rating, int) and 1 <= rating <= 5 else None
        ftype = ftype if ftype in FINDING else None
        if not SLUG.match(card) or not VER.match(ver or "") or not (ftype or rating):
            skipped += 1
            continue
        date = str(d.get("날짜") or d.get("date") or "")[:10]
        rows.append({"card": card, "plugin_version": ver,
                     "item_code": item if isinstance(item, str) and ITEM.match(item) else "",
                     "finding_type": ftype or "", "severity": sev if sev in SEVERITY else "",
                     "review_rating": rating or "",
                     "date": date if re.match(r"^\d{4}-\d{2}-\d{2}$", date) else ""})
    return rows, skipped


def export_feedback(folder: str) -> dict:
    _, decs = load(folder)
    rows, skipped = feedback_rows(decs, plugin_version())
    out = os.path.join(folder, "feedback.csv")
    with open(out, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=FEEDBACK_COLS)
        w.writeheader()
        w.writerows(rows)
    return {"파일": out, "줄 수": len(rows), "뺀 줄": skipped, "열": FEEDBACK_COLS}


def main(argv):
    if argv and argv[0] == "feedback":
        folder = argv[1] if len(argv) > 1 else "auditflow"
        print(json.dumps(export_feedback(folder), ensure_ascii=False, indent=2))
        return 0
    folder = argv[0] if argv else "auditflow"
    eng, decs = load(folder)
    print(json.dumps(metrics(eng, decs), ensure_ascii=False, indent=2))
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
