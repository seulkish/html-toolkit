"""
generate_homepage_url.py 실행 결과 분석기 (모델을 부르지 않음, 토큰 0)

[사용]
  python analyze_results.py                  # log 폴더에서 가장 최근 실행을 분석
  python analyze_results.py log/20261209_101500
  python analyze_results.py --grader 경로/html_grader_functions.py

[하는 일]
  1. 실행 폴더의 result.csv, usage.jsonl, run.log 를 읽음
  2. 결과 HTML 을 채점기로 다시 채점 (등급, 페이지 수, Depth, 기능 수, 세부 흐름)
  3. 자주 걸린 점검 항목, 한 번도 안 잡힌 기능 분류, 수리 성공률, 단계별 토큰을 모음
  4. 무엇을 고치면 좋을지 제안을 붙여 실행 폴더에 분석.md 로 저장

  생성기 폴더에서 실행하는 것이 가장 간단합니다. 다른 폴더에서 실행할 때는 실행 폴더 경로와 --grader 를 주세요.
    python analyze_results.py D:/생성기/log/20261209_101500 --grader D:/qa/html_grader_functions.py
"""

from __future__ import annotations

import argparse
import csv
import importlib.util
import json
import os
import re
import sys
from collections import Counter
from pathlib import Path

# 점검 칸에서 항목을 나누는 기준 (generate_homepage_url.py 의 점검 문구 앞부분)
LABELS = ("JS 오류", "첫 화면", "빈 화면", "레이아웃", "남은 특수문자", "이스케이프", "금지 문구", "alert",
          "등급", "description", "HTML", "외부 리소스", "화면 링크", "메뉴 depth", "data-page", "기능")

# 자주 걸린 항목별 손볼 곳
ADVICE = {
    "등급": "등급 부족이 잦음. 구성안 단계의 보완할 점(자료 폴더의 번호_plan.txt)이 실제 HTML 에 반영됐는지 보고, "
            "부족한 항목이 화면 수면 RULES [6. 구조]의 '10개 안팎'을 '12개'로, 기능이면 [2. 기능]의 '12개 이상'을 '14개 이상'으로 올리세요.",
    "빈 화면": "메뉴 링크가 가리키는 화면에 내용이 없음. 라우터가 없는 경로를 홈으로 보내는지, data-page 이름과 #/경로가 같은지 RULES [6]에 한 줄 더 적으세요.",
    "첫 화면": "첫 화면이 비어 있음. 대부분 JS 오류로 렌더가 멈춘 경우입니다. JS 오류 항목을 같이 보세요.",
    "JS 오류": "스크립트 오류. --reasoning medium 으로 몇 건 비교해 보세요. 같은 오류 문구가 반복되면 그 문구를 RULES 에 금지 사항으로 적으세요.",
    "레이아웃: 버튼 또는 입력칸 높이": "모델이 버튼 높이를 직접 정하고 있음. RULES [5]의 '기본 클래스 크기를 다시 정의하지 마'가 지켜지는지 결과 CSS 를 보세요.",
    "레이아웃: 글자 크기": "28px 넘는 글자가 있음. 홈 배너 제목일 가능성이 큽니다. 홈 큰 제목 상한(예: 32px)을 RULES [5]에 명시하세요.",
    "레이아웃: 본문 글자": "본문 글자가 16px 초과. 모델이 body 나 p 글자 크기를 덮어쓰는지 확인하세요.",
    "레이아웃: 화면(data-page)": "여러 화면이 동시에 보임. 라우터가 class active 대신 hidden 이나 style.display 를 쓰는지 확인하세요.",
    "레이아웃: 가로 스크롤": "가로 스크롤 발생. 표 폭이나 고정 폭 요소가 원인입니다. .tbl-wrap 에 overflow-x:auto 를 추가할지 검토하세요.",
    "레이아웃: 상단 메뉴": "하위 메뉴가 펼쳐진 채 보임. 모델이 nav 하위 ul 을 따로 보이게 만든 경우입니다.",
    "레이아웃: 검색창 폭": "검색창이 좁음. 헤더 안 요소가 많아 줄어든 경우가 많습니다. BASE_CSS 의 .hdr .searchbar 폭을 확인하세요.",
    "금지 문구": "화면에 금지 문구가 나옴. 어떤 낱말인지 보고 RULES [3]의 금지 목록 맨 앞으로 옮기세요.",
    "남은 특수문자": "가운뎃점이나 화살표가 남음. 대부분 JS 문자열 안입니다. clean_symbols 가 못 바꾼 위치를 결과 HTML 에서 찾아보세요.",
    "description": "description 형식이 틀림. 3문장, '모의 데이터로', '웹 브라우징' 조건 중 무엇이 빠졌는지 descriptions CSV 를 보세요.",
    "HTML": "HTML 이 상한을 넘음. --max-html-chars 를 올리거나, 출력이 잘리지 않았는지 확인하세요.",
}


GRADER_FOLDERS = ("html_file_editer", "html_file_editor", "html_qa")   # 채점기를 찾아볼 폴더 이름


def load_grader(path: str):
    name, here = Path(path).name, Path(__file__).resolve().parent
    # 지정한 경로, .env 의 GRADER_PATH, 스크립트 폴더, 그리고 옆 폴더(html_file_editer 등)를 차례로 찾음
    #   homepage-gen/ 과 html_file_editer/ 가 나란히 있는 구조를 기본으로 봄
    candidates = [Path(path)] + ([Path(os.environ["GRADER_PATH"])] if os.getenv("GRADER_PATH") else []) + [here / name]
    for folder in GRADER_FOLDERS:
        candidates += [here.parent / folder / name, here / folder / name, Path("..") / folder / name]
    found = next((p for p in candidates if p.is_file()), None)
    if found is None:
        print(f"[주의] 채점기 {path} 를 찾지 못해 다시 채점하지 않습니다. result.csv 의 등급만 씁니다.")
        return None
    try:
        spec = importlib.util.spec_from_file_location("html_grader_functions", found)
        module = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(module)
        print(f"채점기: {found.resolve()}")
        return module
    except Exception as e:
        print(f"[주의] 채점기를 불러오지 못했습니다 ({e}). pip install beautifulsoup4 를 확인하세요.")
        return None


def grade(G, path: Path) -> dict | None:
    from bs4 import BeautifulSoup
    html = path.read_text(encoding="utf-8", errors="ignore")
    soup = BeautifulSoup(html, "html.parser")
    script_soup = BeautifulSoup(" ".join(s.get_text() for s in soup.find_all("script") if not s.get("src")), "html.parser")
    css = " ".join(s.get_text() for s in soup.find_all("style"))
    found, flows, _ = G.detect_functions(soup, script_soup, css)
    pages, depth = G.count_pages(soup), G.count_max_depth(soup)
    total = G.score_pages(pages) + G.score_depth(depth) + G.score_features(len(found))
    return {"grade": G.total_to_grade(total), "pages": pages, "depth": depth, "features": len(found),
            "found": list(found), "flows": sum(len(v) for v in flows.values())}


def split_notes(text: str) -> list[str]:
    """점검 칸 'A: x / B: y / z' 를 항목별로 나눈다. 아는 항목 이름으로 시작하지 않는 조각은 앞 항목에 붙인다."""
    items = []
    for piece in (text or "").split(" / "):
        piece = piece.strip()
        if not piece or piece == "통과":
            continue
        if items and not piece.startswith(LABELS):
            items[-1] += " / " + piece
        else:
            items.append(piece)
    return items


def note_key(note: str) -> str:
    """'레이아웃: 버튼 또는 입력칸 높이 56px (50px 초과 3개) (#/list)' -> '레이아웃: 버튼 또는 입력칸 높이'"""
    if note.startswith("레이아웃:"):
        body = re.sub(r"[\d,]+px.*|\(.*", "", note[len("레이아웃:"):]).strip()
        return "레이아웃: " + " ".join(body.split()[:3])
    return note.split(":")[0].split("(")[0].strip()


def latest_run(log_dir: Path) -> Path | None:
    runs = sorted((p for p in log_dir.iterdir() if p.is_dir() and (p / "result.csv").exists()), key=lambda p: p.name)
    return runs[-1] if runs else None


def main():
    parser = argparse.ArgumentParser(description="생성 결과 분석기")
    parser.add_argument("run", nargs="?", help="분석할 실행 폴더 (기본: log 아래 가장 최근)")
    parser.add_argument("--grader", default="html_grader_functions.py")
    args = parser.parse_args()

    run = Path(args.run) if args.run else latest_run(Path("log")) if Path("log").is_dir() else None
    if run is None or not (run / "result.csv").exists():
        sys.exit("result.csv 가 있는 실행 폴더를 찾지 못했습니다. 일괄 모드(--input)로 실행한 폴더를 지정하세요.")
    with open(run / "result.csv", newline="", encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    G = load_grader(args.grader)

    status, grades, notes, found_count = Counter(), Counter(), Counter(), Counter()
    types, per_item, examples = Counter(), [], {}
    for row in rows:
        status[row.get("상태", "")] += 1
        if row.get("사이트 유형"):
            types[row["사이트 유형"]] += 1
        info = None
        html_path = Path(row.get("HTML") or "")
        if row.get("HTML") and not html_path.is_file():          # 다른 폴더에서 실행해도 생성기 폴더 기준으로 찾음
            html_path = run.resolve().parent.parent / html_path
        if G is not None and row.get("HTML") and html_path.is_file():
            info = grade(G, html_path)
            for name in info["found"]:
                found_count[name] += 1
        g = info["grade"] if info else (row.get("등급") or "-")
        grades[g] += 1
        if row.get("상태") in ("성공", "확인 필요"):
            for n in split_notes(row.get("점검 또는 오류", "")):
                key = note_key(n)
                notes[key] += 1
                examples.setdefault(key, f"#{row.get('#') or '-'} {n[:140]}")
        per_item.append((row.get("#") or row.get("입력행"), row.get("상태"), g, info, row.get("사이트 유형", ""), row.get("제목", "")))

    usage = Counter()
    usd = Counter()
    if (run / "usage.jsonl").exists():
        for line in (run / "usage.jsonl").read_text(encoding="utf-8").splitlines():
            try:
                u = json.loads(line)
            except ValueError:
                continue
            label = u.get("label") or ""
            stage = "구성안" if "구성안" in label else "수리" if "수리" in label else "본 생성"
            usage[stage + " 입력"] += u.get("input_tokens") or 0
            usage[stage + " 출력"] += u.get("output_tokens") or 0
            usd[stage] += u.get("estimated_usd") or 0

    log_text = (run / "run.log").read_text(encoding="utf-8", errors="ignore") if (run / "run.log").exists() else ""
    repair_try = log_text.count("부분 수리 요청")
    repair_ok = len(re.findall(r"부분 수리 \d+곳 적용", log_text))
    plan_gaps = [int(x) for x in re.findall(r"보완할 점 (\d+)건", log_text)]

    done = [x for x in per_item if x[3]]
    out = [f"# 실행 분석: {run.name}", "",
           f"- 전체 {len(rows)}건: " + ", ".join(f"{k} {v}" for k, v in status.items()),
           "- 등급: " + ", ".join(f"{k} {v}" for k, v in sorted(grades.items())),
           ]
    if done:
        avg = lambda key: sum(x[3][key] for x in done) / len(done)
        mn = lambda key: min(x[3][key] for x in done)
        out.append(f"- 평균(최소): 페이지 {avg('pages'):.1f}({mn('pages')}) / Depth {avg('depth'):.1f}({mn('depth')}) / "
                   f"기능 {avg('features'):.1f}({mn('features')}) / 세부 흐름 {avg('flows'):.1f}({mn('flows')})")
    if types:
        out.append("- 사이트 유형: " + ", ".join(f"{k} {v}" for k, v in types.most_common()))
    out.append(f"- 부분 수리: 시도 {repair_try}건, 적용 {repair_ok}건")
    if plan_gaps:
        out.append(f"- 구성안 보완할 점: 평균 {sum(plan_gaps) / len(plan_gaps):.1f}건 (0건인 구성안 {plan_gaps.count(0)}개)")
    if usage:
        out.append("- 토큰: " + ", ".join(f"{k} {v:,}" for k, v in usage.items()))
    if any(usd.values()):
        out.append("- 예상 비용: " + ", ".join(f"{k} ${v:.3f}" for k, v in usd.items() if v)
                   + f" (건당 ${sum(usd.values()) / max(1, len(done) or len(rows)):.3f})")

    out += ["", "## 자주 걸린 점검 항목", ""]
    if notes:
        out += [f"- {k}: {v}건 (보기: {examples[k]})" for k, v in notes.most_common()]
    else:
        out.append("- 없음")

    if G is not None and done:
        never = [k for k in G.FUNCTION_KEYWORDS if found_count[k] == 0]
        out += ["", "## 기능 분류별로 잡힌 건수", "",
                "; ".join(f"{k} {found_count[k]}" for k in G.FUNCTION_KEYWORDS),
                "", "한 번도 안 잡힌 분류: " + ("; ".join(never) or "없음")]

    out += ["", "## 건별", "", "| # | 상태 | 등급 | 페이지 | Depth | 기능 | 흐름 | 유형 | 제목 |", "|---|---|---|---|---|---|---|---|---|"]
    for no, st, g, info, t, title in per_item:
        nums = [info[k] for k in ("pages", "depth", "features", "flows")] if info else ["-"] * 4
        out.append(f"| {no} | {st} | {g} | " + " | ".join(map(str, nums)) + f" | {t} | {title} |")

    tips = [f"- {k}: {ADVICE[k]}" for k, _ in notes.most_common() if k in ADVICE]
    if types and len(rows) >= 4 and types.most_common(1)[0][1] > len(rows) / 2:
        tips.append(f"- 사이트 유형이 {types.most_common(1)[0][0]} 에 몰림. AVOID_OVERUSED 를 2로 낮추세요.")
    if done and sum(x[3]["flows"] for x in done) / len(done) < 3:
        tips.append("- 세부 흐름이 적음. 구성안의 세부 흐름 줄 버튼 글자가 HTML 에 그대로 들어갔는지 확인하고, MIN_FLOWS 를 올리세요.")
    out += ["", "## 손볼 곳 제안", ""] + (tips or ["- 크게 반복되는 문제는 없습니다. 자료 폴더의 번호_결과.jpg 로 디자인을 직접 비교해 보세요."])
    out += ["", "이 파일과 run.log, 마음에 안 드는 결과의 번호_결과.jpg 를 함께 주면 프롬프트를 구체적으로 고칠 수 있습니다."]

    report = "\n".join(out)
    (run / "분석.md").write_text(report, encoding="utf-8")
    print(report)
    print(f"\n저장: {run / '분석.md'}")


if __name__ == "__main__":
    main()
