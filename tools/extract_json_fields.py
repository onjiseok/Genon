"""
엑셀의 JSON 셀(예: M열)에서 원하는 값만 뽑아 새 열로 붙여주는 스크립트.

사용 예:
    python extract_json_fields.py 워크플로우평가목록_20261201.xlsx --col M --keys skills_declared
    python extract_json_fields.py 입력.xlsx --col M --keys skills_declared,manual_skills,case_id,status,elapsed_ms
    python extract_json_fields.py 입력.xlsx --col M --keys signals.skills_declared,turns.0.answer

키 지정 방법:
    - 키 이름만 (skills_declared)       : JSON 안 어디에 있든 전부 찾음 (중첩돼 있어도 OK)
    - 점 경로 (turns.0.signals.skills_declared) : 정확히 그 위치만 가져옴 (리스트는 숫자 인덱스)
      경로 시작은 꼭 최상위일 필요 없음. 'signals.skills_declared' 처럼 쓰면
      어디든 있는 signals 아래의 skills_declared 를 찾음.

결과:
    원본은 건드리지 않고 '<원본이름>_extracted.xlsx' 로 저장.
    지정한 키마다 시트 오른쪽 끝에 열이 하나씩 추가됨.
      - 키가 없으면 빈칸
      - 빈 리스트면 []
      - 문자열 리스트면 "a, b, c"
      - 한 셀에서 여러 번 나오면(턴이 여러 개 등) 줄바꿈으로 구분
"""

import argparse
import json
import re
import sys
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import column_index_from_string, get_column_letter

EXCEL_CELL_LIMIT = 32767
_decoder = json.JSONDecoder()


# ---------- JSON 파싱 ----------

def parse_cell(text):
    """셀 문자열을 JSON으로 파싱. 실패하면 None (그때는 raw 검색으로 대체)."""
    if not isinstance(text, str):
        return None
    s = text.strip()
    if not s:
        return None
    try:
        return json.loads(s)
    except json.JSONDecodeError:
        pass
    # 앞뒤에 쓸데없는 글자가 붙은 경우: 첫 '{' 또는 '[' 부터 다시 시도
    m = re.search(r"[\{\[]", s)
    if m:
        try:
            obj, _ = _decoder.raw_decode(s, m.start())
            return obj
        except json.JSONDecodeError:
            pass
    return None


def find_all(obj, key):
    """중첩된 dict/list 전체에서 key 의 값을 모두 찾음."""
    found = []
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k == key:
                found.append(v)
            found.extend(find_all(v, key))
    elif isinstance(obj, list):
        for item in obj:
            found.extend(find_all(item, key))
    return found


def follow_path(obj, parts):
    """점 경로를 정확히 따라감. 없으면 _MISSING."""
    cur = obj
    for p in parts:
        if isinstance(cur, dict) and p in cur:
            cur = cur[p]
        elif isinstance(cur, list) and p.lstrip("-").isdigit() and -len(cur) <= int(p) < len(cur):
            cur = cur[int(p)]
        else:
            return _MISSING
    return cur


_MISSING = object()


def extract(obj, spec):
    """spec 이 'a' 면 어디서든 a 를 찾고, 'a.b.c' 면 어디서든 a 를 찾은 뒤 b.c 를 따라감."""
    parts = spec.split(".")
    first, rest = parts[0], parts[1:]
    results = []
    if isinstance(obj, dict) and first in obj:
        # 최상위에 바로 있으면 최상위 우선
        v = follow_path(obj[first], rest)
        if v is not _MISSING:
            return [v]
    for base in find_all(obj, first):
        v = follow_path(base, rest)
        if v is not _MISSING:
            results.append(v)
    return results


def extract_raw(text, key):
    """JSON 전체 파싱이 안 될 때(셀이 잘린 경우 등): "key": 뒤의 값만 직접 읽음."""
    results = []
    for m in re.finditer(r'"%s"\s*:\s*' % re.escape(key), text):
        try:
            v, _ = _decoder.raw_decode(text, m.end())
            results.append(v)
        except json.JSONDecodeError:
            # 값 자체가 잘렸으면 남은 텍스트를 그대로
            results.append(text[m.end():m.end() + 200] + "…(잘림)")
    return results


# ---------- 출력 포맷 ----------

def fmt(v):
    if v is None:
        return "null"
    if isinstance(v, str):
        return v
    if isinstance(v, (int, float, bool)):
        return json.dumps(v)
    if isinstance(v, list):
        if not v:
            return "[]"
        if all(isinstance(x, (str, int, float)) for x in v):
            return ", ".join(str(x) for x in v)
    return json.dumps(v, ensure_ascii=False)


def to_cell(values):
    if not values:
        return None  # 키 없음 → 빈칸
    out = "\n".join(fmt(v) for v in values)
    if len(out) > EXCEL_CELL_LIMIT:
        out = out[: EXCEL_CELL_LIMIT - 10] + "…(잘림)"
    return out


# ---------- 메인 ----------

def resolve_col(ws, col, header_row):
    """'M' 같은 열 문자 또는 헤더 이름 둘 다 허용."""
    if re.fullmatch(r"[A-Za-z]{1,3}", col):
        return column_index_from_string(col.upper())
    if header_row:
        for cell in ws[header_row]:
            if str(cell.value).strip() == col:
                return cell.column
    sys.exit(f"열을 찾을 수 없음: {col}")


def main():
    ap = argparse.ArgumentParser(description="엑셀 JSON 셀에서 원하는 값만 추출")
    ap.add_argument("xlsx", help="입력 엑셀 파일")
    ap.add_argument("--col", default="M", help="JSON 이 들어 있는 열 (문자 또는 헤더명, 기본 M)")
    ap.add_argument("--keys", required=True, help="뽑을 키, 쉼표 구분 (예: skills_declared,case_id)")
    ap.add_argument("--sheet", help="시트 이름 (기본: 첫 시트)")
    ap.add_argument("--header-row", type=int, default=1, help="헤더 행 번호 (헤더 없으면 0, 기본 1)")
    ap.add_argument("--out", help="출력 파일 (기본: <입력>_extracted.xlsx)")
    args = ap.parse_args()

    src = Path(args.xlsx)
    out = Path(args.out) if args.out else src.with_name(src.stem + "_extracted.xlsx")
    keys = [k.strip() for k in args.keys.split(",") if k.strip()]

    wb = load_workbook(src)
    ws = wb[args.sheet] if args.sheet else wb.worksheets[0]
    col_idx = resolve_col(ws, args.col, args.header_row)

    start_col = ws.max_column + 1
    if args.header_row:
        for i, k in enumerate(keys):
            ws.cell(row=args.header_row, column=start_col + i, value=k)

    first_data_row = args.header_row + 1 if args.header_row else 1
    rows = parsed = raw_used = 0
    for r in range(first_data_row, ws.max_row + 1):
        text = ws.cell(row=r, column=col_idx).value
        if text is None or str(text).strip() == "":
            continue
        text = str(text)
        rows += 1
        obj = parse_cell(text)
        if obj is not None:
            parsed += 1
        else:
            raw_used += 1
        for i, k in enumerate(keys):
            if obj is not None:
                values = extract(obj, k)
            else:
                values = extract_raw(text, k.split(".")[-1])
            ws.cell(row=r, column=start_col + i, value=to_cell(values))

    wb.save(out)
    print(f"완료: {rows}행 처리 (JSON 파싱 {parsed}, 텍스트 검색 대체 {raw_used})")
    print(f"추가된 열: {get_column_letter(start_col)}~{get_column_letter(start_col + len(keys) - 1)} = {', '.join(keys)}")
    print(f"저장: {out}")


if __name__ == "__main__":
    main()
