"""공통 검산기. 입출력 없이 규칙만 둔다.

규칙(MCP 스키마 초안 '허용 규칙'):
1. 모든 검산은 원 단위 원천값으로 한다.
2. 양쪽이 모두 원 단위 정수면 차이 0원만 통과다.
3. 원 미만을 반올림한 항목이 있으면 |차이| <= 반올림 항목 수 x 1원일 때 단수차통과다.
4. 그 밖의 차이는 실패다.
5. 표시 단위 검산: 각 표시값 = 원 단위 원천을 표시 단위로 반올림한 값,
   합계 = 표시 항목의 합. 회사가 끝수조정을 했다고 밝힌 합계는
   조정폭 <= 합산 항목 수 x 1 표시단위일 때만 통과다.

금액은 Decimal로 계산한다. float 입력도 문자열로 바꿔 받는다.
"""

from __future__ import annotations

from dataclasses import dataclass, field
from decimal import ROUND_HALF_UP, Decimal
from typing import Any

PASS = "통과"
ROUNDING_PASS = "단수차통과"
FAIL = "실패"

UNIT_DIVISOR = {"원": Decimal(1), "천원": Decimal(1_000), "백만원": Decimal(1_000_000)}


def to_dec(v: Any) -> Decimal:
    if isinstance(v, Decimal):
        return v
    if isinstance(v, bool) or v is None:
        raise ValueError(f"금액이 아닙니다: {v!r}")
    if isinstance(v, (int, float)):
        return Decimal(str(v))
    s = str(v).replace(",", "").strip()
    if not s:
        raise ValueError("빈 금액입니다")
    return Decimal(s)


def _is_int(d: Decimal) -> bool:
    return d == d.to_integral_value()


def _num(d: Decimal) -> int | float:
    return int(d) if _is_int(d) else float(d)


@dataclass
class CheckResult:
    result: str
    expected: Decimal
    actual: Decimal
    rounded_items: int = 0
    mismatches: list[dict] = field(default_factory=list)
    note: str = ""

    @property
    def diff(self) -> Decimal:
        return self.actual - self.expected

    def as_dict(self) -> dict:
        return {
            "result": self.result,
            "expected": _num(self.expected),
            "actual": _num(self.actual),
            "diff": _num(self.diff),
            "rounded_items": self.rounded_items,
            "mismatches": self.mismatches,
            "note": self.note,
        }


def judge(expected: Decimal, actual: Decimal, rounded_items: int) -> tuple[str, str]:
    diff = actual - expected
    if diff == 0:
        return PASS, ""
    if rounded_items > 0 and abs(diff) <= Decimal(rounded_items):
        return ROUNDING_PASS, f"원 미만 반올림 {rounded_items}건, 단수차 {_num(diff)}원. 조서에 적는다."
    if rounded_items == 0 and not (_is_int(expected) and _is_int(actual)):
        return FAIL, "원 미만 값이 있는데 반올림 항목 수가 0입니다. rounded_items를 확인하세요."
    return FAIL, "차이 원인을 찾아 보고한다. 길어지면 계속 찾을지 묻는 분기결정을 올린다."


def sum_to_ledger(lines: list[Any], ledger_balance: Any, rounded_items: int = 0) -> CheckResult:
    """조서 합계(lines를 다시 더한 값) = 정산표·원장 잔액."""
    if not lines:
        raise ValueError("lines가 비어 있습니다")
    actual = sum((to_dec(x) for x in lines), Decimal(0))
    expected = to_dec(ledger_balance)
    r, note = judge(expected, actual, rounded_items)
    return CheckResult(r, expected, actual, rounded_items, note=note)


def rollforward(prior_closing: Any, current_opening: Any) -> CheckResult:
    """전기말 잔액 = 당기초 잔액. 반올림 허용 없음."""
    expected = to_dec(prior_closing)
    actual = to_dec(current_opening)
    r, note = judge(expected, actual, 0)
    return CheckResult(r, expected, actual, 0, note=note)


def tieout(workpaper_items: list[dict], source_items: list[dict], rounded_items: int = 0) -> CheckResult:
    """항목별 조서 금액 = 원천 금액. 항목은 {"key", "amount"}. 같은 key는 더한다."""
    def agg(items: list[dict], side: str) -> dict[str, Decimal]:
        out: dict[str, Decimal] = {}
        for i, it in enumerate(items):
            if "key" not in it or "amount" not in it:
                raise ValueError(f"{side}[{i}]에 key와 amount가 필요합니다")
            k = str(it["key"])
            out[k] = out.get(k, Decimal(0)) + to_dec(it["amount"])
        return out

    wp = agg(workpaper_items, "workpaper_items")
    src = agg(source_items, "source_items")
    mismatches = []
    for k in sorted(set(wp) | set(src)):
        a, e = wp.get(k), src.get(k)
        if a is None or e is None or a != e:
            mismatches.append({
                "key": k,
                "workpaper": None if a is None else _num(a),
                "source": None if e is None else _num(e),
                "diff": None if (a is None or e is None) else _num(a - e),
            })
    actual = sum(wp.values(), Decimal(0))
    expected = sum(src.values(), Decimal(0))
    missing = [m for m in mismatches if m["workpaper"] is None or m["source"] is None]
    if missing:
        return CheckResult(FAIL, expected, actual, rounded_items, mismatches,
                           f"한쪽에만 있는 항목 {len(missing)}건. 매칭 키를 확인하세요.")
    item_diff_total = sum((abs(to_dec(m["diff"])) for m in mismatches), Decimal(0))
    if not mismatches:
        return CheckResult(PASS, expected, actual, rounded_items, [], "")
    if rounded_items > 0 and item_diff_total <= Decimal(rounded_items):
        return CheckResult(ROUNDING_PASS, expected, actual, rounded_items, mismatches,
                           f"항목별 단수차 합 {_num(item_diff_total)}원, 반올림 {rounded_items}건 이내.")
    return CheckResult(FAIL, expected, actual, rounded_items, mismatches,
                       f"불일치 {len(mismatches)}건. 원인을 찾아 보고한다.")


def _round_unit(amount_won: Decimal, unit: str) -> Decimal:
    return (amount_won / UNIT_DIVISOR[unit]).quantize(Decimal(1), rounding=ROUND_HALF_UP)


def presentation(items: list[dict], totals: list[dict], display_unit: str) -> CheckResult:
    """공시용 재무제표 표시 단위 검산.

    items: [{"name", "source_amount"(원), "displayed"(표시값)}]
    totals: [{"name", "components": [항목 이름], "displayed", "adjustment_declared": bool}]
    components에는 items나 앞선 totals의 이름을 쓴다.
    """
    if display_unit not in UNIT_DIVISOR:
        raise ValueError("display_unit은 원 / 천원 / 백만원 중 하나입니다")
    shown: dict[str, Decimal] = {}
    mismatches = []
    exp_total = Decimal(0)
    act_total = Decimal(0)
    for i, it in enumerate(items):
        name = str(it["name"])
        should = _round_unit(to_dec(it["source_amount"]), display_unit)
        disp = to_dec(it["displayed"])
        shown[name] = disp
        exp_total += should
        act_total += disp
        if disp != should:
            mismatches.append({"name": name, "kind": "항목", "expected": _num(should), "displayed": _num(disp)})
    adjusted = []
    for t in totals:
        name = str(t["name"])
        comps = [str(c) for c in t.get("components", [])]
        unknown = [c for c in comps if c not in shown]
        if unknown:
            raise ValueError(f"합계 '{name}'의 구성 항목을 찾을 수 없습니다: {unknown}")
        should = sum((shown[c] for c in comps), Decimal(0))
        disp = to_dec(t["displayed"])
        shown[name] = disp
        if disp == should:
            continue
        gap = abs(disp - should)
        if t.get("adjustment_declared") and gap <= Decimal(len(comps)):
            adjusted.append({"name": name, "adjustment": _num(disp - should)})
            continue
        mismatches.append({"name": name, "kind": "합계", "expected": _num(should), "displayed": _num(disp)})
    if mismatches:
        return CheckResult(FAIL, exp_total, act_total, 0, mismatches, f"표시 불일치 {len(mismatches)}건 ({display_unit}).")
    if adjusted:
        return CheckResult(ROUNDING_PASS, exp_total, act_total, 0, adjusted,
                           "회사 끝수조정 항목과 금액을 조서에 적는다.")
    return CheckResult(PASS, exp_total, act_total, 0, [], "")


# ---------------------------------------------------------------------------
# 조서 형식 규칙(결정 220). 파일을 읽지 않고 문자열만 받는다.
# check.py workpaper 모드가 엑셀을 읽어 이 함수들에 전달한다.

import re as _re

ERROR_VALUES = {"#REF!", "#VALUE!", "#NAME?", "#DIV/0!", "#N/A", "#NUM!", "#NULL!"}

# 조서에 두지 않는 시트 이름
BANNED_SHEETS = ("표지", "목차", "요약", "체크리스트", "검산로그", "발견사항")

# 조서에 쓰지 않는 표현. (이름, 정규식)
BANNED_PATTERNS = [
    ("카드 ID", r"(?<![A-Za-z0-9])[A-Z]{2,4}-\d{2}(?![0-9])"),
    ("모듈 단계 ID", r"(?<![A-Za-z])(?:ANA|EST|CONF|CUT|CNT|UNR|FIN|FSP|CTR|RTL)-\d"),
    ("결정 번호", r"결정\s?\d+"),
    ("추천", r"추천"),
    ("확인 필요", r"확인\s?필요"),
    ("Claude 초안", r"Claude\s?초안"),
    ("예정 표현", r"받으면|다시 대조|예정이다|확인할 예정|미결(?![산제])|끝나면|함께 고친다|회신 후"),
    ("무변동 설명", r"수정 없음|변동 없음"),
    ("내부 용어", r"닫는다|닫았다|넘긴다|넘겼다|판단 표본으로|확인사항으로 올"),
    ("근거 없는 추정", r"로 보이며|로 보인다|로 보임"),
]

_MARK = _re.compile(r"\(\*(\d+)\)")
_MM = _re.compile(r"(?<![\d.])(-?\d{1,3}(?:,\d{3})*|-?\d+)\s*백만원")
_PCT = _re.compile(r"(?<![\d.])([+\-−]?\d+(?:\.\d+)?)\s*%")


def note_marks(texts: list[tuple[str, str]]) -> tuple[set, set]:
    """시트 문장 칸에서 주석 표시와 주석 문장을 나눈다. texts는 (셀, 문자열).
    문장이 "(*n)"으로 시작하면 주석 문장, 그 밖에 "(*n)"이 들어 있으면 표시다."""
    marks, notes = set(), set()
    for _, t in texts:
        t = t.strip()
        m = _MARK.match(t)
        if m:
            notes.add(m.group(1))
            t = t[m.end():]
        marks.update(_MARK.findall(t))
    return marks, notes


def sentence_numbers(text: str) -> tuple[list[int], list[float]]:
    """문장 속 백만원 금액과 백분율을 뽑는다."""
    mm = [int(x.replace(",", "")) for x in _MM.findall(text or "")]
    pct = [float(x.replace("−", "-")) for x in _PCT.findall(text or "")]
    return mm, pct


def number_index(values) -> tuple[set, set]:
    """셀 숫자 값에서 백만원 정수와 백분율(소수 첫째 자리) 후보를 만든다."""
    mm, pct = set(), set()
    for v in values:
        if isinstance(v, bool) or not isinstance(v, (int, float)):
            continue
        if abs(v) >= 100_000:
            mm.add(round(abs(v) / 1_000_000))
        if abs(v) < 100:
            pct.add(round(abs(v) * 100, 1))
            pct.add(round(abs(v), 1))
    return mm, pct


def number_mismatches(text: str, mm_set: set, pct_set: set) -> list[str]:
    """문장 속 숫자 가운데 조서 셀 값에 없는 것. 백만원은 ±1, 백분율은 ±0.1까지 같다고 본다."""
    out = []
    mm, pct = sentence_numbers(text)
    for n in mm:
        if not any(abs(abs(n) - x) <= 1 for x in mm_set):
            out.append(f"{n:,}백만원")
    for p in pct:
        if not any(abs(abs(p) - x) <= 0.1 for x in pct_set):
            out.append(f"{p:g}%")
    return out

MODULE_PREFIX = {
    "분석적검토": "ANA", "회계추정치": "EST", "외부조회": "CONF", "기간귀속": "CUT",
    "실사·입회": "CNT", "부외부채": "UNR", "금융상품": "FIN", "재무제표 표시": "FSP",
}

TRIVIAL_WORDS = ("명백히 사소", "clearly trivial")


def banned_expressions(text: str) -> list[str]:
    """조서 셀 문자열에서 쓰지 않는 표현의 이름 목록."""
    if not isinstance(text, str) or not text.strip():
        return []
    return [name for name, pat in BANNED_PATTERNS if _re.search(pat, text)]


def source_sheet(name: str) -> bool:
    """원천 시트(이름 끝 "(원천)"). 원문 그대로라 표현 점검에서 뺀다."""
    return name.strip().endswith("(원천)")


def misnamed_source_sheet(name: str) -> bool:
    """"원천"이 들어 있지만 이름 끝이 "(원천)"이 아닌 시트(예: "(원천) 시산표")."""
    return "원천" in name and not source_sheet(name)


def banned_sheet(name: str) -> bool:
    n = name.strip()
    return any(n == b or n.endswith(" " + b) or n.startswith(b + " ") for b in BANNED_SHEETS)


def card_spec(card_md: str) -> tuple[list[str], set[str]]:
    """카드 "## 필수 산출요소" 절의 산출요소 표에서 필수 ID와 모듈 접두어를 뽑는다."""
    ids: list[str] = []
    mods: set[str] = set()
    # "## 필수 산출요소" 절 안에서 머리글이 "| ID | 산출요소 |"인 표만 읽는다.
    # 같은 절의 받는 항목 표·모듈 표는 필수 ID가 아니다(결정 233).
    section = table = False
    prev_table_line = False
    for line in card_md.splitlines():
        if line.startswith("#"):
            if line.startswith("## "):
                section = line.startswith("## 필수 산출요소")
            prev_table_line = table = False
            continue
        is_table_line = line.startswith("|")
        if is_table_line and not prev_table_line:
            table = bool(_re.match(r"\|\s*ID\s*\|\s*산출요소\s*\|", line))
        prev_table_line = is_table_line
        if not (section and table):
            continue
        m = _re.match(r"\| ([A-Z]{2,4}-\d{2}) \|(.*)", line)
        if not m:
            continue
        if m.group(1) not in ids:
            ids.append(m.group(1))
        for name, pre in MODULE_PREFIX.items():
            if _re.search(r"모듈: ?\*{0,2}" + _re.escape(name), m.group(2)):
                mods.add(pre)
    return ids, mods


def missing_ids(ids: list[str], record_text: str) -> list[str]:
    """작업노트 수행기록 문자열에 없는 카드 ID."""
    return [x for x in ids if not _re.search(rf"(?<![A-Z]){_re.escape(x)}(?![0-9])", record_text)]


def missing_modules(mods: set[str], record_text: str) -> list[str]:
    return sorted(m for m in mods if not _re.search(rf"(?<![A-Z]){m}(-\d| 해당없음)", record_text))


def parse_cell_range(ref: str) -> tuple[str, str] | None:
    """parse_cell_ref에 범위를 더한다. '조서!J18:J167' → ('조서', 'J18:J167')."""
    if not isinstance(ref, str) or not ref.strip():
        return None
    s = ref.strip()
    cell = r"\$?([A-Z]{1,3})\$?(\d+)\s*:\s*\$?([A-Z]{1,3})\$?(\d+)$"
    m = _re.match(r"^'?(.+?)'?\s*!\s*" + cell, s) or _re.match(r"^(.+?)\s+" + cell, s)
    if m:
        return m.group(1).strip().strip("'"), f"{m.group(2)}{m.group(3)}:{m.group(4)}{m.group(5)}"
    return parse_cell_ref(s)


def parse_cell_ref(ref: str) -> tuple[str, str] | None:
    """'4300-3!E12', "'매출 모집단 대사'!E12", '매출 모집단 대사 E12' 를 (시트, 셀)로."""
    if not isinstance(ref, str) or not ref.strip():
        return None
    s = ref.strip()
    m = _re.match(r"^'?(.+?)'?\s*!\s*\$?([A-Z]{1,3})\$?(\d+)$", s) or _re.match(r"^(.+?)\s+\$?([A-Z]{1,3})\$?(\d+)$", s)
    if not m:
        return None
    return m.group(1).strip().strip("'"), f"{m.group(2)}{m.group(3)}"


def is_trivial_row(text: str) -> bool:
    return isinstance(text, str) and any(w in text for w in TRIVIAL_WORDS)
