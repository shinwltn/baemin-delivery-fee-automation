"""배달의민족 외식배달비 자동조사 Streamlit UI (3차 개선판).

새 조사: 고유 작업 ID와 결과 Excel을 자동 생성해 이전 결과를 덮어쓰지 않는다.
이어하기: 저장된 조사 파일을 재사용한다. 전체/조합은 완료 주소지 건너뛰기를 지원한다.
핵심 자동화 함수 baemin_survey.py는 수정하지 않는다.
"""
from __future__ import annotations

import hashlib
import io
import json
import os
import re
import shutil
import subprocess
import sys
import time
import uuid
from contextlib import redirect_stdout
from datetime import datetime, timedelta
from pathlib import Path
import base64
from html import escape

import streamlit as st
from streamlit.components.v1 import html as component_html
from openpyxl import load_workbook
from baemin_survey import run_survey

BASE = Path(__file__).resolve().parent

ASSET_DIRS = (BASE.parent / "배민_ui_png", BASE / "배민_ui_png", BASE / "assets")
ASSETS = next((p for p in ASSET_DIRS if p.is_dir()), BASE / "assets")

IMAGE_FILES = {
    "hero_mascot.webp": "썸네일 배민.png",
    "idle_pout.webp": "후드뒤집어쓴 배민.png",
    "start_glasses.webp": "안경척 배민.png",
    "finish_happy.webp": "기쁨.png",
    "angry.png": "고민 배민.png",
    "sad.png": "고민 배민.png",
    "download.png": "확성기 배민.png",
    "log_analysis.webp": "분석중 배민.png",
    "log_worry.webp": "고민 배민.png",
    "sidebar_logo.png":"배민로고.png",

    "scooter_start_right.webp": "정면 라이더.png",
    "scooter_side_right.webp": "측면 라이더.png",
    "scooter_left_right.webp": "좌측 라이더.png",
    "scooter_basic_right.webp": "기본 라이더.png",
    "scooter_cat_right.webp": "고양이 라이더.png",
    "scooter_sprint_right.webp": "빨간 두건 라이더.png",
}

RIGHT_FACING = {
    "scooter_side_right.webp",
    "scooter_left_right.webp",
    "scooter_basic_right.webp",
    "scooter_cat_right.webp",
    "scooter_sprint_right.webp",
}

DATA_DIR = BASE / "data" / "streamlit_inputs"
RUNS_DIR = BASE / "data" / "streamlit_runs"
OUTPUT_DIR = BASE / "output" / "streamlit_runs"
JOBS_DIR = BASE / "logs" / "streamlit_jobs"
ACTIVE_FILE = JOBS_DIR / "active.json"
REGIONS = [
    "경기", "서울", "강원", "인천", "경남", "전남", "제주",
    "경북", "충북", "세종", "부산", "광주", "대구",
    "울산", "전북", "충남", "대전",
]
GROUPS = {
    1: "경기", 2: "서울·강원·인천", 3: "경남·전남·제주",
    4: "경북·충북·세종", 5: "부산·광주·대구·울산", 6: "전북·충남·대전",
}
for folder in (DATA_DIR, RUNS_DIR, OUTPUT_DIR, JOBS_DIR):
    folder.mkdir(parents=True, exist_ok=True)

st.set_page_config(page_title="배민 외식배달비 자동조사", page_icon="📋", layout="wide",initial_sidebar_state="expanded")


def read_json(path: Path) -> dict:
    try:
        return json.loads(path.read_text(encoding="utf-8"))
    except (FileNotFoundError, OSError, ValueError):
        return {}


def save_json(path: Path, data: dict) -> None:
    """Atomic write with short retry for transient Windows file locks."""
    temporary = path.with_name(f"{path.stem}.{uuid.uuid4().hex}.writing")
    try:
        temporary.write_text(json.dumps(data, ensure_ascii=False, indent=2), encoding="utf-8")
        for attempt in range(8):
            try:
                os.replace(temporary, path)
                return
            except PermissionError:
                if attempt == 7:
                    raise
                time.sleep(.12 * (attempt + 1))
    finally:
        temporary.unlink(missing_ok=True)


def process_alive(pid: int) -> bool:
    """Windows에서 자식 프로세스 생존 확인."""
    if pid <= 0 or os.name != "nt":
        return False
    try:
        import ctypes
        kernel = ctypes.windll.kernel32
        kernel.OpenProcess.argtypes = [ctypes.c_ulong, ctypes.c_int, ctypes.c_ulong]
        kernel.OpenProcess.restype = ctypes.c_void_p
        kernel.GetExitCodeProcess.argtypes = [ctypes.c_void_p, ctypes.POINTER(ctypes.c_ulong)]
        kernel.GetExitCodeProcess.restype = ctypes.c_int
        kernel.CloseHandle.argtypes = [ctypes.c_void_p]
        kernel.CloseHandle.restype = ctypes.c_int
        handle = kernel.OpenProcess(0x1000, False, pid)
        if not handle:
            return False
        try:
            code = ctypes.c_ulong()
            return bool(kernel.GetExitCodeProcess(handle, ctypes.byref(code))) and code.value == 259
        finally:
            kernel.CloseHandle(handle)
    except Exception:
        return False


def active_job() -> tuple[Path | None, dict]:
    """전역 중복 실행 방지. 종료된 작업의 잠금은 안전하게 해제."""
    meta = read_json(ACTIVE_FILE)
    job_id = meta.get("job_id", "")
    if not re.fullmatch(r"job-[a-f0-9]{12}", job_id):
        # 예전 버전에서 남은 비정상 마커는 지우지 않는다.
        return None, {}
    job_dir = JOBS_DIR / job_id
    status = read_json(job_dir / "status.json")
    pid = int(status.get("pid") or meta.get("pid") or 0)
    if process_alive(pid):
        return job_dir, status
    # 프로세스가 시작될 시간을 잠깐 보장한다.
    age = datetime.now().timestamp() - ACTIVE_FILE.stat().st_mtime if ACTIVE_FILE.exists() else 0
    if age < 30 and status.get("state") not in ("completed", "failed", "interrupted"):
        return job_dir, status
    if status.get("state") not in ("completed", "failed", "interrupted"):
        status = status or {}
        status.update(state="interrupted", last_message="실행 프로세스가 종료되었습니다.",
                      error="정상 종료 확인 불가. 마지막 Excel 저장 상태를 확인한 후 이어하기를 사용하세요.")
        save_json(job_dir / "status.json", status)
    ACTIVE_FILE.unlink(missing_ok=True)
    return None, {}


def validated_target(mode: str, raw):
    if mode == "행":
        parts = [s.strip() for s in str(raw).split(",") if s.strip()]
        if not parts or any(not re.fullmatch(r"\d+", s) for s in parts):
            raise ValueError("Excel 행 번호를 입력해 주세요. 예: 8, 9, 10")
        return [int(s) for s in parts]
    if mode in ("여러지역", "조합") and not raw:
        raise ValueError("지역 또는 조합을 1개 이상 선택해 주세요.")
    if mode in ("대상처", "주소") and not str(raw).strip():
        raise ValueError("대상처명 또는 조사 주소를 입력해 주세요.")
    return raw


def preview_signature(*fields) -> str:
    return hashlib.sha256(json.dumps(fields, ensure_ascii=False, default=str).encode("utf-8")).hexdigest()


def display_rows(input_path: Path, selected: list[int]) -> list[dict]:
    """Excel을 한 번만 순차 스캔 (읽기전용 random cell 조회 성능 문제 방지)."""
    if not selected:
        return []
    book = load_workbook(input_path, read_only=True, data_only=True)
    try:
        sheet = book["조사자료(rawdata)"]
        wanted = set(selected)
        rows = {}
        first = min(selected)
        for index, data in enumerate(
            sheet.iter_rows(min_row=first, max_row=max(selected), min_col=6, max_col=9, values_only=True),
            start=first,
        ):
            if index not in wanted:
                continue
            rows[index] = {"Excel 행": index, "지역": data[0], "조사 주소": data[2], "대상처": data[3]}
            if len(rows) == len(wanted):
                break
        return [rows[row] for row in selected]
    finally:
        book.close()


def expected_result_file(output_file: Path, mode: str) -> Path:
    if mode in ("전체", "조합"):
        return output_file.with_name(output_file.stem + "_자동전체조사.xlsx")
    # 새 작업마다 고유 폴더이므로 다른 모드가 남긴 결과와 충돌하지 않는다.
    return output_file


def all_surveys() -> list[dict]:
    results = []
    for path in RUNS_DIR.glob("survey-*.json"):
        item = read_json(path)
        if re.fullmatch(r"survey-[a-f0-9]{12}", item.get("survey_id", "")):
            results.append(item)
    return sorted(results, key=lambda x: x.get("created_at", ""), reverse=True)


def survey_label(record: dict) -> str:
    when = record.get("created_at", "").replace("T", " ")[:16]
    return f"{when} · {record.get('year', 2026)}.{record['month']}월 {record['mode']} · {record['selected_total']}개 · {record['survey_id'][-6:]}"


def latest_attempt(survey_id: str) -> Path | None:
    attempts = []
    for job_dir in JOBS_DIR.glob("job-*"):
        config = read_json(job_dir / "config.json")
        if config.get("survey_id") == survey_id:
            attempts.append(job_dir)
    return max(attempts, key=lambda p: p.stat().st_mtime) if attempts else None


def tail_log(path: Path, max_bytes: int = 60000, max_lines: int = 140) -> str:
    if not path.is_file():
        return "(로그 대기 중)"
    with path.open("rb") as f:
        f.seek(0, 2)
        f.seek(max(0, f.tell() - max_bytes))
        content = f.read()
    return "\n".join(content.decode("utf-8", errors="replace").splitlines()[-max_lines:]) or "(로그 대기 중)"


def current_store_from_log(path: Path) -> str | None:
    """UI-only: read the most recent actual store announced by survey_one().

    The engine writes `===== 조사 시작 =====` followed by `대상처: NAME`.
    Another engine log says `대상처: 3` for the number of stores at an address;
    accepting the latter would cause the ticker to display a fake store name.
    """
    if not path.is_file():
        return None
    lines = tail_log(path, max_bytes=64000, max_lines=450).splitlines()
    for pos in range(len(lines)-1, -1, -1):
        if lines[pos].strip() != '===== 조사 시작 =====':
            continue
        for line in lines[pos+1:pos+9]:
            name_match = re.match(r'^\s*대상처:\s*(.*?)\s*$', line)
            if name_match:
                name = name_match.group(1)
                if name and not re.fullmatch(r'\d+\s*(?:개)?', name):
                    return name[:70]
                return None
        return None
    return None


def review_rows(file: Path) -> list[dict]:
    book = load_workbook(file, read_only=True, data_only=True)
    try:
        if "조사로그" not in book.sheetnames:
            return []
        iterator = book["조사로그"].iter_rows(values_only=True)
        headers = next(iterator, ())
        rows = []
        latest = {}
        for values in iterator:
            r = dict(zip(headers, values))
            latest[(r.get("조사월"), r.get("엑셀행"))] = r
        for r in latest.values():
            judgement = str(r.get("조사판정") or "")
            status = str(r.get("상태 코드") or "")
            if (any(t in judgement for t in ("확인", "실패", "미조사")) or "REVIEW" in status
                    or status in ("TECHNICAL_FAIL", "REPLACEMENT_NEEDED", "NO_REPLACEMENT_CANDIDATE", "REPLACEMENT_SEARCH_FAIL")):
                rows.append({
                    "엑셀 행": r.get("엑셀행"), "지역": r.get("지역"), "대상처": r.get("대상처"),
                    "조사판정": judgement, "상태": status, "확인사유": r.get("확인사유"),
                    "신규 대상처 추천": r.get("신규 대상처 추천"),
                })
        return rows
    finally:
        book.close()


def launch_job(survey: dict) -> Path:
    if active_job()[0] is not None or ACTIVE_FILE.exists():
        raise RuntimeError("이미 조사 중입니다. 현재 작업이 끝난 후 시작해 주세요.")
    job_id = "job-" + uuid.uuid4().hex[:12]
    job_dir = JOBS_DIR / job_id
    job_dir.mkdir(parents=True, exist_ok=False)
    config = {
        **survey,
        "selected_total": survey["selected_total"],
        "expected_result_file": survey["result_file"],
        "bluestacks_dir": survey["bluestacks_dir"],
    }
    save_json(job_dir / "config.json", config)
    marker = {"job_id": job_id, "created_at": datetime.now().isoformat()}
    try:
        with ACTIVE_FILE.open("x", encoding="utf-8") as file:
            json.dump(marker, file, ensure_ascii=False)
    except FileExistsError as exc:
        raise RuntimeError("동시에 다른 조사가 시작되었습니다.") from exc
    try:
        with (job_dir / "launcher.log").open("ab") as launcher:
            process = subprocess.Popen(
                [sys.executable, "-u", str(BASE / "streamlit_worker.py"), str(job_dir / "config.json")],
                cwd=BASE,
                stdin=subprocess.DEVNULL,
                stdout=launcher,
                stderr=subprocess.STDOUT,
                creationflags=subprocess.CREATE_NEW_PROCESS_GROUP if os.name == "nt" else 0,
            )
        marker["pid"] = process.pid
        save_json(ACTIVE_FILE, marker)
        return job_dir
    except Exception:
        ACTIVE_FILE.unlink(missing_ok=True)
        raise


def art_path(name: str) -> Path | None:
    filename = IMAGE_FILES.get(name, name)
    return next((p / filename for p in ASSET_DIRS if (p / filename).is_file()), None)

@st.cache_data(show_spinner=False)
def image_uri(name: str, path_string: str, modified_ns: int) -> str:
    """Use supplied local PNGs; bundled fallbacks only when the external image is absent."""
    from PIL import Image, ImageOps
    with Image.open(path_string) as source:
        pic = source.convert('RGBA'); pic.thumbnail((850, 850), Image.Resampling.LANCZOS)
        if name in RIGHT_FACING: pic = ImageOps.mirror(pic)
        if name.startswith("scooter_"):
            bounds = pic.getchannel("A").getbbox()
            if bounds:
                pic = pic.crop(bounds)
        if name == 'sidebar_logo.png':
            from PIL import ImageDraw
            for point in ((0, 0), (pic.width-1, 0), (0, pic.height-1), (pic.width-1, pic.height-1)):
                r, g, b, a = pic.getpixel(point)
                if a and min(r, g, b) >= 235: ImageDraw.floodfill(pic, point, (255, 255, 255, 0), thresh=28)
            bounds = pic.getchannel('A').getbbox()
            if bounds: pic = pic.crop(bounds)
        buffer = io.BytesIO(); pic.save(buffer, format='PNG', optimize=True)
    return 'data:image/png;base64,' + base64.b64encode(buffer.getvalue()).decode('ascii')


def art(name: str) -> str:
    path = art_path(name)
    return image_uri(name, str(path), path.stat().st_mtime_ns) if path else ''


def art_img(name: str, css: str = "", alt: str = "배민 캐릭터") -> str:
    uri = art(name)
    if not uri:
        return ""
    return f'<img src="{uri}" alt="{escape(alt, quote=True)}" style="{css}">'


def render_header(home: bool = True) -> None:
    """Large Home banner, compact brand strip elsewhere; valid HTML keeps cutout PNGs visible."""
    mascot = art_img('hero_mascot.webp','height:142px;max-width:42%;width:auto;object-fit:contain;object-position:right bottom;align-self:end;','배민과 고양이') if home else ''
    inner = (f'<div><div class="bm-kicker">BAEMIN DELIVERY FEE SURVEY</div><h1>배민 외식배달비 자동조사</h1><p>귀엽게, 정확하게! 배달비 조사 업무 도우미</p></div>{mascot}' if home else '<span class="bm-kicker">BAEMIN DELIVERY FEE SURVEY</span>')
    mode = 'bm-home' if home else 'bm-compact'
    header_html=f'<section class="bm-hero {mode}">{inner}</section>' if home else ''
    st.html(f"""<style>
      @import url('https://fonts.googleapis.com/css2?family=Jua&family=Noto+Sans+KR:wght@400;500;600;700;800&display=swap');
      html,body,[data-testid="stAppViewContainer"],[data-testid="stSidebar"]{{font-family:'Noto Sans KR','Malgun Gothic',sans-serif}}
      [data-testid="stAppViewContainer"]{{background:linear-gradient(180deg,#e3f8f6,#f6fcfb 310px,#fff 690px)}}
      [data-testid="stHeader"]{{background:transparent}}
      .block-container{{max-width:1480px!important;padding-top:1.05rem!important;padding-bottom:1.4rem!important}}
      .bm-font,.bm-hero h1{{font-family:'BM JUA','Jua','Malgun Gothic',sans-serif;font-weight:400}}
      .bm-hero{{box-sizing:border-box;display:flex;align-items:center;justify-content:space-between;overflow:hidden;border-radius:18px;background:linear-gradient(110deg,#068e8b,#20b9b0 66%,#80ddd6);box-shadow:0 10px 23px rgba(12,117,115,.12);margin:0 0 15px;color:#fff}}
      .bm-hero.bm-home{{height:159px;padding:14px 25px 0;gap:12px}}
      .bm-hero.bm-compact{{height:48px;padding:0 18px;border-radius:13px;margin-bottom:12px}}
      .bm-hero h1{{font-size:clamp(28px,3.1vw,40px);line-height:1.25;margin:10px 0 5px;color:#fff}}
      .bm-hero p{{font-size:12px;color:#e6fffd;margin:0 0 15px}}
      .bm-kicker{{font-size:11px;font-weight:750;letter-spacing:.12em;color:#e5fffc}}
      .bm-caption{{font-size:12px;color:#718988}}
      .bm-panel{{border:0;background:#fff;border-radius:17px;box-shadow:0 5px 17px rgba(13,108,110,.075);padding:16px 20px}}
      .bm-mini-container{{background:#fff;border:0;border-radius:15px;box-shadow:0 4px 15px rgba(13,108,110,.07);padding:12px 20px 18px;margin:2px 0 12px}}
      .bm-mini-head{{display:flex;align-items:center;justify-content:space-between;gap:12px;font-size:12px;color:#335f5c}}
      .bm-mini-track{{position:relative;height:12px;background:#e2edec;border-radius:20px;margin:51px 17px 28px}}
      .bm-mini-fill{{height:100%;border-radius:20px;background:linear-gradient(90deg,#91e5df,#2ac1bc)}}
      .bm-mini-pin{{position:absolute;top:50%;left:var(--pin-x);transform:translate(-50%,-50%);width:24px;height:24px;background:#fff;border:3px solid #10b5ab;border-radius:50%;box-shadow:0 2px 7px #298f8840;z-index:2}}
      .bm-mini-img{{position:absolute;left:var(--pin-x);bottom:20px;transform:translateX(-50%);width:36px;height:36px;z-index:2}}
      .bm-mini-pct{{position:absolute;left:var(--pin-x);top:18px;transform:translateX(-50%);padding:3px 7px;background:#128f85;border-radius:6px;color:white;font-size:11px;font-weight:750;white-space:nowrap;z-index:2}}
      @media(max-width:900px){{
    .st-key-bm_home_grid > div > [data-testid="stHorizontalBlock"]{{flex-direction:column!important}}
    .st-key-bm_home_grid > div > [data-testid="stHorizontalBlock"] > [data-testid="stColumn"]{{min-width:0!important;width:100%!important;max-width:100%!important;flex:none!important}}
}}
@media(max-width:1050px){{
    .st-key-bm_settings_layout [data-testid="stHorizontalBlock"]{{flex-direction:column!important}}
    .st-key-bm_settings_layout [data-testid="stColumn"]{{min-width:0!important;width:100%!important;max-width:100%!important;flex:none!important}}
}}
.st-key-start_actual_survey button{{
    background:linear-gradient(110deg,#009a91,#10c8b8)!important;
    color:white!important;font-weight:800!important;min-height:55px!important;
    box-shadow:0 6px 17px #10a79b3d!important
}}
      .bm-big-number{{font-size:clamp(42px,5vw,65px);color:#098e88;font-weight:800}}
      .st-key-excel_home button{{min-height:46px!important}}
      @media(max-width:720px){{.bm-hero.bm-home{{height:124px;padding:10px 15px 0}}.bm-hero img{{height:115px!important}}.bm-hero h1{{font-size:26px}}.bm-panel{{padding:13px}}}}
    </style>{header_html}""")


def format_elapsed(status: dict) -> str:
    """00m 00s until one hour, then 1h 00m 00s; stop at end time."""
    started = status.get('started_at')
    if not started:
        return '00m 00s 00'
    try:
        start = datetime.fromisoformat(started)
        if status.get('state') in ('completed', 'interrupted', 'failed'):
            end_str = status.get('ended_at') or status.get('updated_at')
            end = datetime.fromisoformat(end_str) if end_str else datetime.now()
        else:
            end = datetime.now()
        seconds = max(0, int((end-start).total_seconds()))
    except (ValueError, TypeError):
        return '00m 00s 00'
    hours, rem = divmod(seconds, 3600)
    minutes, seconds = divmod(rem, 60)
    return f'{hours}h {minutes:02d}m {seconds:02d}s 00' if hours else f'{minutes:02d}m {seconds:02d}s 00'


def job_progress(status: dict, config: dict) -> tuple[int,int,float]:
    """Prefer the selected scope; never present nationwide counts for partial group runs."""
    total = int(config.get('selected_total') or status.get('selected_total') or 0)
    processed = max(0, int(status.get('processed') or 0))
    if status.get('state') == 'completed':
        processed = total
    processed = min(processed, total) if total else processed
    pct = processed/total * 100 if total else 0.0
    # 100% means the worker has actually returned after the final Excel save.
    if status.get('state') in ('starting','running'):
        pct = min(pct, 99.9)
    return total, processed, max(0.0, min(100.0, pct))


def progress_stage(pct: float, state: str) -> tuple[str,str,str]:
    """User-defined art sequence. The head-on scooter is stationary at 0%."""
    if state == 'completed':
        return '조사 완료', '모든 대상처 조사 종료!', 'finish_happy.webp'
    if state in ('failed','interrupted'):
        return '조사 중단', '저장된 파일과 로그를 확인해 주세요.', 'log_worry.webp'
    if pct < 15:
        return '출발 준비', '정면 라이더 · 0~14%', 'scooter_start_right.webp'
    if pct < 30:
        return '조사 진행 중', '측면 라이더 · 15~29%', 'scooter_side_right.webp'
    if pct < 45:
        return '차근차근 조사 중', '좌측 라이더 · 30~44%', 'scooter_left_right.webp'
    if pct < 60:
        return '배달비 수집 중', '기본 라이더 · 45~59%', 'scooter_basic_right.webp'
    if pct < 75:
        return '고양이와 조사 중', '고양이 라이더 · 60~74%', 'scooter_cat_right.webp'
    return '마지막 질주!', '빨간 두건 라이더 · 75~99%', 'scooter_sprint_right.webp'


def render_mini_progress(status: dict,config: dict) -> None:
    _,_,pct=job_progress(status,config)
    key=f"{config.get('survey_id','')}/{status.get('started_at','')}"
    previous=st.session_state.get('bm_mini_progress_pct',pct) if st.session_state.get('bm_mini_progress_key')==key else pct
    st.session_state['bm_mini_progress_key']=key
    st.session_state['bm_mini_progress_pct']=pct
    previous=max(0.,min(100.,previous))
    happy=art_img('finish_happy.webp','width:36px;height:36px;object-fit:contain;','기쁨 캐릭터')
    st.html(f"""<style>
      @keyframes bmMiniFill{{from{{width:{previous:.2f}%}}to{{width:{pct:.2f}%}}}}
      @keyframes bmMiniPin{{from{{left:{previous:.2f}%}}to{{left:{pct:.2f}%}}}}
      @media(prefers-reduced-motion:reduce){{.bm-mini-animated{{animation:none!important}}}}
      </style><div style="padding:34px 28px 29px">
      <div style="position:relative;height:11px;background:#203e4b;border-radius:20px">
        <div class="bm-mini-animated" style="width:{pct:.2f}%;height:100%;background:#2ac1bc;border-radius:20px;animation:bmMiniFill 1.1s ease-out both"></div>
        <div class="bm-mini-animated" style="position:absolute;left:{pct:.2f}%;top:-27px;transform:translateX(-50%);width:36px;height:36px;animation:bmMiniPin 1.1s ease-out both">{happy}</div>
        <div class="bm-mini-animated" style="position:absolute;left:{pct:.2f}%;top:18px;transform:translateX(-50%);font-size:12px;font-weight:800;color:#087d79;animation:bmMiniPin 1.1s ease-out both">{pct:.1f}%</div>
      </div>
    </div>""")



def render_progress(total: int, processed: int, saved: int, progress: float, state: str, elapsed: str='00m 00s', started_at: str='', ended_at: str='', previous_pct: float | None=None, store_name: str | None=None) -> None:
    pct = max(0., min(100., progress * 100))
    title, _, name = progress_stage(pct, state)
    rider = art_img(name, 'max-width:100%;max-height:100%;width:auto;height:auto;object-fit:contain;', '진행률 배민 라이더')
    badge = '완료' if state == 'completed' else ('중단' if state in ('failed', 'interrupted') else ('대기' if state == 'idle' else '조사 중'))
    started = json.dumps(str(started_at).replace(' ', 'T'))
    ended = json.dumps(str(ended_at).replace(' ', 'T'))
    active = 'true' if state in ('starting', 'running') else 'false'
    previous = pct if previous_pct is None else max(0., min(100., float(previous_pct)))

    if state == 'completed':
        ticker_text = '🎉 이번 조사를 완료했어요! 수고 많았어요!'
    elif state in ('failed', 'interrupted'):
        ticker_text = '📋 저장된 조사 결과와 실행 로그를 확인해 주세요.'
    elif store_name and state in ('starting', 'running'):
        ticker_text = f'🍜 {store_name} 배달비를 확인하고 있어요! 🛵'
    elif state in ('starting', 'running'):
        ticker_text = '🛵 다음 대상처를 차근차근 조사하고 있어요!'
    else:
        ticker_text = '🩵 조사 조건을 선택하고 시작해 주세요!'
    ticker_html = escape(ticker_text)

    page = f"""<!doctype html><html lang="ko"><meta charset="UTF-8"><style>
      *{{box-sizing:border-box}}
      body{{margin:0;background:transparent;color:#193b38;font-family:'Noto Sans KR','Malgun Gothic',sans-serif}}

      .card{{height:500px;display:flex;flex-direction:column;overflow:hidden;padding:24px 27px;
        border:1px solid #e6f0ee;border-radius:20px;background:#ffffff;
        box-shadow:0 5px 17px rgba(13,108,110,.075)}}

      .top,.labels,.foot{{display:flex;align-items:center;justify-content:space-between;gap:12px}}
      .top{{font-size:19px;font-weight:750;letter-spacing:-.03em;color:#193b38}}

      .badge{{font-size:12px;color:#0c8f88;background:#e5f7f4;
        border:1px solid #d3f0ec;padding:6px 13px;border-radius:30px}}

      .percent{{font-size:75px;font-weight:850;color:#098e88;text-align:center;
        letter-spacing:-3px;line-height:1.1;margin-top:22px;
        font-variant-numeric:tabular-nums}}

      .time{{font-size:13px;color:#819a98;text-align:center;margin-top:7px;
        font-variant-numeric:tabular-nums}}

      .labels{{margin-top:22px;font-size:13px;color:#285c58}}
      .stage{{font-weight:700}}

      .progress-zone{{position:relative;height:111px;margin-top:13px;flex-shrink:0}}

      .track{{position:absolute;left:38px;right:38px;bottom:0;height:12px;
        background:#e1efed;border-radius:20px;overflow:hidden}}

      .fill{{height:100%;width:{previous:.2f}%;
        background:linear-gradient(90deg,#6ce1d9,#24bdb4);border-radius:20px}}

      .rider{{position:absolute;bottom:10px;left:0;width:76px;height:100px;
        display:flex;align-items:flex-end;justify-content:center;will-change:left}}

      .rider img{{display:block;max-width:100%;max-height:100%;width:auto;height:auto}}

      .foot{{font-size:12px;color:#718c88;margin-top:14px;
        font-variant-numeric:tabular-nums}}

      .ticker{{height:75px;flex-shrink:0;margin-top:auto;padding:11px 14px;
        border-radius:13px;background:#eff9f7;border:1px solid #dcefeb;
        overflow:hidden}}

      .ticker-title{{display:flex;align-items:center;gap:8px;color:#148f87;
        font-size:10px;font-weight:800;letter-spacing:.14em}}

      .ticker-dot{{width:6px;height:6px;border-radius:50%;
        background:#2ac1bc}}

      .ticker-window{{overflow:hidden;margin-top:8px;white-space:nowrap;
        color:#315f5b;font-size:12px}}

      .ticker-line{{display:flex;width:max-content;animation:marquee 15s linear infinite}}
      .ticker-item{{flex-shrink:0;padding-right:65px}}

      @keyframes marquee{{to{{transform:translateX(-50%)}}}}

      @media(prefers-reduced-motion:reduce){{
        .ticker-line{{animation:none!important}}
        .ticker-item + .ticker-item{{display:none}}
      }}
    </style>

    <section class="card">
      <div class="top">
        <span>실시간 조사 현황</span>
        <span class="badge">{escape(badge)}</span>
      </div>

      <div class="percent">
        <span id="bm-current-pct">{previous:.1f}</span>
        <span style="font-size:.43em">%</span>
      </div>

      <div class="time" id="bm-timer">{escape(elapsed)}</div>

      <div class="labels">
        <span class="stage">{escape(title)}</span>
      </div>

      <div class="progress-zone" id="bm-progress-zone">
        <div class="rider" id="bm-rider">{rider}</div>
        <div class="track">
          <div class="fill" id="bm-fill"></div>
        </div>
      </div>

      <div class="foot">
        <span>완료 {processed:,}</span>
        <span>남은 대상 {max(0,total-processed):,}</span>
        <span>전체 {total:,}</span>
      </div>

      <div class="ticker" aria-label="실시간 조사 상태">
        <div class="ticker-title">
          <span class="ticker-dot"></span>LIVE SURVEY
        </div>
        <div class="ticker-window">
          <div class="ticker-line" id="bm-ticker">
            <span class="ticker-item">{ticker_html}</span>
            <span class="ticker-item" aria-hidden="true">{ticker_html}</span>
          </div>
        </div>
      </div>
    </section>

    <script>
      const t0={started},t1={ended},isRun={active};

      function tick(){{
        if(!t0)return;
        const s=Date.parse(t0),e=isRun?Date.now():Date.parse(t1||t0);
        if(!Number.isFinite(s)||!Number.isFinite(e))return;

        let ms=Math.max(0,e-s),
            n=Math.floor(ms/1000),
            h=Math.floor(n/3600),
            m=Math.floor(n%3600/60),
            sec=n%60,
            cs=Math.floor(ms%1000/10);

        const p=x=>String(x).padStart(2,'0');

        document.getElementById('bm-timer').textContent=h
          ? `${{h}}h ${{p(m)}}m ${{p(sec)}}s ${{p(cs)}}`
          : `${{p(m)}}m ${{p(sec)}}s ${{p(cs)}}`;
      }}

      tick();
      setInterval(tick,50);

      const startPct={previous:.4f},targetPct={pct:.4f};
      const zone=document.getElementById('bm-progress-zone');
      const rider=document.getElementById('bm-rider');
      const fill=document.getElementById('bm-fill');
      const counter=document.getElementById('bm-current-pct');

      function show(v){{
        const p=Math.max(0,Math.min(100,v));
        fill.style.width=p+'%';
        rider.style.left=(Math.max(0,zone.clientWidth-rider.clientWidth)*p/100)+'px';
        counter.textContent=p.toFixed(1);
      }}

      const ease=t=>1-Math.pow(1-t,3);
      show(startPct);

      if(!window.matchMedia('(prefers-reduced-motion: reduce)').matches
         && Math.abs(targetPct-startPct)>.001){{
        const began=performance.now(),duration=1100;

        function animate(now){{
          const t=Math.min(1,(now-began)/duration);
          show(startPct+(targetPct-startPct)*ease(t));
          if(t<1)requestAnimationFrame(animate);
        }}

        requestAnimationFrame(animate);
      }}else{{
        show(targetPct);
      }}

      window.addEventListener('resize',()=>show(targetPct));
      document.getElementById('bm-ticker').style.animationDelay=
        '-'+(Date.now()%15000)+'ms';
    </script></html>"""

    component_html(page,height=506,scrolling=False)




def render_log_box(log_text: str, height: int=420, scroll_key: str='latest') -> None:
    """Fixed watermark + full scrollable log with saved scroll position."""
    picture = art('log_worry.webp'); key=json.dumps('bm_log_scroll_'+scroll_key)
    page=f"""<!doctype html><html lang="ko"><meta charset="UTF-8"><style>
      *{{box-sizing:border-box}}body{{margin:0;background:transparent;font-family:Consolas,'Malgun Gothic',monospace}}
      #frame{{height:{height-5}px;position:relative;background:#142333;border-radius:13px;overflow:hidden}}
      #watermark{{position:absolute;right:15px;bottom:10px;width:290px;max-width:52%;opacity:.16;pointer-events:none;z-index:0}}
      #scroll{{position:absolute;inset:0;overflow-y:auto;z-index:1;padding:14px 16px;color:#e0ebed}}
      pre{{white-space:pre-wrap;overflow-wrap:anywhere;font-size:12px;line-height:1.58;margin:0;text-shadow:0 0 2px #142333}}
      #latest{{position:absolute;right:18px;top:10px;z-index:3;border:0;border-radius:8px;padding:5px 9px;cursor:pointer;color:#fff;background:#147f79;font-size:11px}}
    </style><div id="frame"><img id="watermark" src="{picture}" alt=""><div id="scroll"><pre>{escape(log_text)}</pre></div><button id="latest">최신으로 ↓</button></div>
    <script>const s=document.getElementById('scroll'),k={key};let v=null;try{{v=JSON.parse(sessionStorage.getItem(k)||'null')}}catch(e){{}}if(v)s.scrollTop=v.follow?s.scrollHeight:v.top;function remember(){{const follow=s.scrollHeight-s.clientHeight-s.scrollTop<35;try{{sessionStorage.setItem(k,JSON.stringify({{top:s.scrollTop,follow}}))}}catch(e){{}}}}s.addEventListener('scroll',remember);document.getElementById('latest').onclick=()=>{{s.scrollTop=s.scrollHeight;remember()}}</script></html>"""
    component_html(page,height=height,scrolling=False)


def render_review_heading(count: int | None):
    count_html = f'{count:,}<span style="font-size:15px">건</span>' if count is not None else "—"
    caption = "자동으로 확정하지 않은 항목을 검토해 주세요." if count is not None else "조사 결과가 저장되면 표시됩니다."
    pic = art_img('log_analysis.webp', 'height:166px;width:auto;max-width:38%;object-fit:contain;object-position:right;', '분석중 배민')
    st.html(f"""
      <div class="bm-panel" style="display:flex;justify-content:space-between;align-items:center;gap:8px;padding-top:7px;padding-bottom:7px;">
        <div><div class="bm-font" style="font-size:25px;color:#154c49">👀 사람 확인 대상</div>
          <div style="font-size:29px;font-weight:800;color:#e17d53;margin-top:4px;">{count_html}</div>
          <div class="bm-caption">{caption}</div></div>
        {pic}
      </div>
    """)


def render_download_heading(ready: bool = True):
    """Always render the same-height Excel card to avoid a shifting download button."""
    image = art_img('download.png',f'height:136px;max-width:185px;object-fit:contain;opacity:{1 if ready else .35};','확성기 배민')
    heading = 'Excel 결과가 준비됐어요!' if ready else '조사가 끝나면 Excel 결과를 받을 수 있어요.'
    caption = '아래에서 Excel 파일을 내려받을 수 있어요.' if ready else '조사 완료 후 다운로드 버튼이 활성화됩니다.'
    st.html(f"""<div class="bm-panel" style="box-sizing:border-box;height:160px;min-height:160px;max-height:160px;display:flex;justify-content:space-between;align-items:center;padding:8px 20px;gap:12px;overflow:hidden">
        <div style="min-width:0;flex:1"><div class="bm-font" style="font-size:21px;line-height:1.35;color:#185c57">{heading}</div>
        <div class="bm-caption" style="margin-top:7px">{caption}</div></div>{image}
      </div>""")


def survey_result_path(job_dir: Path | None, survey: dict | None=None) -> Path | None:
    """Resolve existing Excel from status/config or selected survey; do not invent fallback path."""
    if survey is not None:
        path_str = survey.get('result_file')
    elif job_dir is not None:
        status = read_json(job_dir / 'status.json')
        config = read_json(job_dir / 'config.json')
        path_str = status.get('output_file') or config.get('result_file')
    else:
        path_str = None
    if not path_str:
        return None
    path = Path(path_str)
    if path.is_file(): return path
    record = survey if survey is not None else config if job_dir is not None else {}
    base = Path(record.get("output_file") or "")
    return base if base.is_file() else None


@st.cache_data(show_spinner=False)
def cached_review_rows(file_name: str, modified_ns: int) -> list[dict]:
    return review_rows(Path(file_name))


@st.cache_data(show_spinner=False)
def cached_all_result_rows(file_name: str, modified_ns: int) -> list[dict]:
    result = []
    book = load_workbook(file_name, read_only=True, data_only=True)
    try:
        if '조사로그' not in book.sheetnames:
            return []
        iterator = book['조사로그'].iter_rows(values_only=True)
        columns = list(next(iterator, ()))
        for values in iterator:
            if not any(value is not None for value in values):
                continue
            result.append({str(col or f'열{i+1}'): value for i,(col,value) in enumerate(zip(columns,values))})
        return list({(r.get("조사월"),r.get("엑셀행")):r for r in result}.values())
    finally:
        book.close()


def review_category(item: dict) -> str:
    code = str(item.get('상태') or '').upper()
    reason = str(item.get('확인사유') or '')
    if 'TECHNICAL' in code or 'TECHNICAL' in reason.upper(): return '기술 실패'
    if 'MULTIPLE_MATCH' in code: return '유사·다중 대상처'
    if 'SAME_STORE' in code: return '중복 대상처'
    if 'REPLACEMENT' in code or '대체' in reason: return '신규·대체 대상처'
    if 'MENU' in code or '메뉴' in reason: return '메뉴 확인'
    if 'ADDRESS' in code or '주소' in reason: return '주소 확인'
    return '기타 확인'


def choose_result_source(job_dir: Path | None, suffix: str) -> tuple[Path | None,str]:
    """Choose latest in-progress run or an archived survey from the sidebar/page."""
    runs = all_surveys()
    choices = ['현재 작업'] if job_dir and job_dir.is_dir() else []
    choices += [r['survey_id'] for r in runs]
    if not choices:
        return None, ''
    lookup = {r['survey_id']: r for r in runs}
    selected = st.selectbox('조회할 조사 선택', choices,
        format_func=lambda x: '현재 작업 (진행 중 포함)' if x=='현재 작업' else survey_label(lookup[x]),
        key=f'result_source_{suffix}', label_visibility='collapsed')
    if selected == '현재 작업':
        return survey_result_path(job_dir), job_dir.name
    return survey_result_path(None, lookup[selected]), selected


def render_stop_control(job_dir: Path | None,state: str):
    if not job_dir or state not in ('running','starting'):
        st.button('전체 조사 안전 중단',icon=':material/stop_circle:',disabled=True,width='stretch',key='stop_disabled')
        return
    stop_file=job_dir/'stop.request'
    if stop_file.exists():
        st.button('중단 요청됨',icon=':material/stop_circle:',disabled=True,width='stretch',key=f'stop_sent_{job_dir.name}')
        st.caption('다음 Excel 저장 완료 후 중단됩니다.')
        return
    if st.button('전체 조사 안전 중단',icon=':material/stop_circle:',width='stretch',key=f'stop_{job_dir.name}'):
        stop_file.write_text('stop',encoding='utf-8')
        st.rerun()




def render_home(job_dir: Path | None, section: str):
    status=read_json(job_dir/'status.json') if job_dir else {}
    config=read_json(job_dir/'config.json') if job_dir else {}
    total,processed,pct=job_progress(status,config)
    state=status.get('state','idle')
    result_file=survey_result_path(job_dir) if job_dir else None

    job_key=job_dir.name if job_dir else 'idle'
    if section == 'left':
        if st.session_state.get('bm_progress_sample_job') != job_key:
            previous_pct=pct
        else:
            previous_pct=st.session_state.get('bm_progress_sample_pct',pct)
        st.session_state['bm_progress_sample_job']=job_key
        st.session_state['bm_progress_sample_pct']=pct
        store_name=(current_store_from_log(job_dir/'survey.log') if job_dir and state in ('running','starting') else None)

    if section == 'left':
        render_progress(total,processed,int(status.get('saved') or 0),pct/100,state,format_elapsed(status),status.get('started_at',''),status.get('ended_at',''),previous_pct=previous_pct,store_name=store_name)
        render_stop_control(job_dir,state)
        if not job_dir: st.caption('Settings에서 공통 설정을 저장한 뒤 Home에서 조사 범위를 선택하세요.')
        if state=='failed': st.error('조사 오류가 발생했어요. 상세 로그를 확인해 주세요.')
        if state=='interrupted': st.warning('조사가 중단됐어요. Home에서 기존 작업을 선택해 이어할 수 있어요.')
        st.markdown('**실시간 조사 로그**')
        log=tail_log(job_dir/'survey.log',max_lines=250,max_bytes=80000) if job_dir else '조사를 시작하면 실행 기록이 표시됩니다.'
        render_log_box(log,height=440,scroll_key='home_'+job_key)
    else:
        excel_ready=bool(result_file and state in ('completed','failed','interrupted'))
        render_download_heading(ready=excel_ready)
        st.download_button('Excel 결과 다운로드',data=result_file.read_bytes() if excel_ready else b'',file_name=result_file.name if excel_ready else 'result.xlsx',mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',type='primary',disabled=not excel_ready,icon=':material/download:',width='stretch',key='excel_home')
        review_count=None
        if result_file:
            try: review_count=len(cached_review_rows(str(result_file),result_file.stat().st_mtime_ns))
            except Exception: pass
        render_review_heading(review_count)
        if st.button('사람 확인 상세',icon=':material/fact_check:',width='stretch',key='open_review_home',disabled=result_file is None):
            st.session_state['bm_nav_pending']='사람 확인'
            st.rerun()


def render_review_page(job_dir: Path | None):
    file, source_id = choose_result_source(job_dir,'review')
    if file is None:
        render_review_heading(None)
        st.info('아직 저장된 결과 Excel이 없어요. 조사 중이라면 다음 Excel 저장 이후 확인할 수 있어요.')
        return
    try:
        rows = cached_review_rows(str(file),file.stat().st_mtime_ns)
    except Exception as e:
        st.warning(f'Excel 저장 중일 수 있어요. 잠시 후 다시 확인해 주세요: {e}')
        return
    render_review_heading(len(rows))
    if not rows:
        st.success('현재 조사로그에 사람 확인 대상이 없어요.')
        return
    options = ['전체'] + sorted({review_category(r) for r in rows})
    left,right = st.columns([1,2])
    with left: category = st.selectbox('유형별 보기',options)
    with right: search = st.text_input('대상처 검색',placeholder='업체명·지역·확인사유 검색')
    filtered = []
    for row in rows:
        if category != '전체' and review_category(row) != category: continue
        if search and search.casefold() not in ' '.join(str(x) for x in row.values()).casefold(): continue
        filtered.append({'유형':review_category(row),**row})
    st.caption(f'{len(filtered)} / {len(rows)}건 표시')
    st.dataframe(filtered,hide_index=True,height=365,width='stretch')
    active,_ = active_job()
    selected_rows = st.multiselect("재조사할 행", sorted({int(r['엑셀 행']) for r in filtered if r.get('엑셀 행') is not None}), key="bm_review_rows_"+source_id, disabled=active is not None)
    if st.button("선택 행 재조사",disabled=not selected_rows or active is not None):
        sid = read_json(job_dir/"config.json").get("survey_id") if job_dir and source_id==job_dir.name else source_id
        st.session_state["bm_recheck"]=(sid, ", ".join(map(str,selected_rows)))
        st.session_state["bm_nav_pending"]="Home"; st.rerun()


def render_result_page(job_dir: Path | None):
    st.subheader('📊 조사 결과')
    file, _ = choose_result_source(job_dir,'all')
    if not file:
        st.info('조사 결과 Excel이 저장되면 여기서 바로 조회할 수 있어요.')
        return
    try:
        data = cached_all_result_rows(str(file),file.stat().st_mtime_ns)
    except Exception as exc:
        st.warning(f'현재 저장 중인 파일은 잠시 뒤 다시 열어 주세요: {exc}')
        return
    q = st.text_input('결과 검색',placeholder='대상처명·상태코드·지역 등 검색')
    if q: data = [r for r in data if q.casefold() in ' '.join(str(v) for v in r.values()).casefold()]
    st.caption(f'조사로그 {len(data):,}건 · {file.name}')
    if data: st.dataframe(data,hide_index=True,height=350,width='stretch')
    else: st.info('조회할 조사로그가 아직 없어요.')
    render_download_heading()
    st.html("""
    <style>
      div.st-key-excel_result button {
          background:linear-gradient(115deg,#079E94,#20C7B6)!important;
          color:white!important;
          border:0!important;
          border-radius:12px!important;
          min-height:57px!important;
          font-weight:800!important;
          box-shadow:0 6px 15px rgba(12,147,136,.25)!important;
      }
      div.st-key-excel_result button:hover {
          filter:brightness(1.06);
          box-shadow:0 9px 19px rgba(12,147,136,.32)!important;
      }
    </style>
    """)

    st.download_button(
        'Excel 결과 다운로드',
        data=file.read_bytes(),
        file_name=file.name,
        mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
        type='primary',
        icon=':material/download:',
        width='stretch',
        key='excel_result'
    )


def render_logs_page(job_dir: Path | None):

    st.subheader('상세 실행 기록')

    choices = sorted(
        JOBS_DIR.glob('job-*'),
        key=lambda p: p.stat().st_mtime,
        reverse=True
    )

    if not choices:
        st.info('아직 실행 기록이 없어요.')
        return

    ids = [p.name for p in choices]

    default = (
        ids.index(job_dir.name)
        if job_dir and job_dir.name in ids
        else 0
    )

    selected = st.selectbox(
        '실행 기록 선택',
        ids,
        index=default
    )

    folder = JOBS_DIR / selected
    log_file = folder / 'survey.log'

    if st.button(
        '로그 새로고침',
        icon=':material/refresh:'
    ):
        st.rerun()

    full_log = (
        log_file.read_text(
            encoding='utf-8',
            errors='replace'
        )
        if log_file.is_file()
        else '(로그 없음)'
    )

    st.caption(
        f'전체 {len(full_log.splitlines()):,}줄 · '
        '로그창 안에서 스크롤'
    )

    render_log_box(
        full_log,
        height=435,
        scroll_key=selected
    )

    state = read_json(folder / 'status.json')

    if state.get('error'):
        with st.expander('오류 상세 (Traceback)'):
            st.code(
                str(state['error'])[-6500:],
                language='text'
            )


def render_idle():
    img = art_img('idle_pout.webp','height:145px;width:auto;max-width:40%;object-fit:contain;','대기 캐릭터')
    st.html(f"""<section class="bm-panel" style="display:flex;align-items:center;justify-content:space-between;min-height:175px;">
      <div><div class="bm-font" style="font-size:25px;color:#18514e">조사 준비 중이에요!</div>
      <div class="bm-caption">왼쪽 메뉴에서 새 조사나 이어하기를 시작해 주세요.</div></div>{img}</section>""")


COMMON_FILE = DATA_DIR / "common_settings.json"

def render_settings(running: bool) -> None:
    common = read_json(COMMON_FILE)
    st.subheader("공통 조사 설정")
    uploaded = st.file_uploader("원본 Excel 업로드 (.xlsx)", type=["xlsx"], disabled=running)
    if common.get("input_file"):
        st.caption("현재 조사표: " + common.get("name", Path(common["input_file"]).name))
    c1,c2 = st.columns(2)
    with c1: year = st.number_input("조사 연도", 2020, 2100, int(common.get("year", datetime.now().year)), disabled=running)
    with c2: month = st.selectbox("조사 월", list(range(1,13)), index=int(common.get("month", datetime.now().month))-1, disabled=running)
    blue = st.text_input("BlueStacks 설치 폴더", value=common.get("bluestacks_dir", r"C:\Program Files\BlueStacks_nxt"), disabled=running)
    if st.button("공통 설정 저장", type="primary", disabled=running):
        try:
            if uploaded is not None:
                data = uploaded.getvalue()
                if len(data)>40*1024*1024: raise ValueError("Excel 최대 40MB")
                source = DATA_DIR / (hashlib.sha256(data).hexdigest()+".xlsx")
                if not source.exists(): source.write_bytes(data)
                name = uploaded.name
            else:
                source = Path(common.get("input_file", "")); name = common.get("name", source.name)
            if not source.is_file(): raise ValueError("원본 Excel을 먼저 업로드하세요.")
            save_json(COMMON_FILE, dict(input_file=str(source), name=name, year=int(year), month=month, bluestacks_dir=blue))
            st.session_state.pop("preview", None)
            st.session_state["bm_nav_pending"]="Home"; st.rerun()
        except Exception as exc: st.error(str(exc))
    st.caption("조사 범위와 실행은 Home에서 변경합니다. 저장된 작업은 원본 설정과 별도로 유지됩니다.")

def render_survey_controls(running):
    common = read_json(COMMON_FILE)
    surveys = all_surveys()
    lookup = {r["survey_id"]:r for r in surveys}
    pending = st.session_state.pop("bm_recheck", None)
    next_work = st.session_state.pop("bm_work_next", None)
    active_dir, _ = active_job()
    active_sid = read_json(active_dir / "config.json").get("survey_id") if active_dir else None
    requested = active_sid or (pending[0] if pending else next_work)
    if requested in lookup:
        st.session_state["bm_work"] = requested
        st.session_state["bm_work_mode"] = "기존 조사 이어하기"
    if pending:
        st.session_state["bm_change_scope"] = True
        st.session_state["bm_scope"] = "행"
        st.session_state["bm_rows"] = pending[1]
        st.session_state.pop("preview", None)
    st.html('''<style>
    .st-key-bm_survey_conditions {background:#0B2030;border:1px solid #294354;border-radius:20px;padding:20px;box-shadow:0 4px 16px #0b203022;margin-bottom:0;}
    .st-key-bm_survey_conditions [data-testid="stVerticalBlock"] {gap:.85rem;}
    @media(min-width:901px){
      .st-key-bm_home_grid [data-testid="stHorizontalBlock"]:has(> [data-testid="stColumn"] .st-key-bm_survey_conditions){align-items:stretch;}
      .st-key-bm_home_grid [data-testid="stColumn"]:has(.st-key-bm_survey_conditions){display:flex;flex-direction:column;}
      .st-key-bm_home_grid [data-testid="stColumn"]:has(.st-key-bm_survey_conditions) > [data-testid="stVerticalBlock"]{flex:1;}
      .st-key-bm_survey_conditions{flex:1 0 auto;min-height:390px;}
    }
    .st-key-bm_survey_conditions h2,.st-key-bm_survey_conditions h3,.st-key-bm_survey_conditions [data-testid="stWidgetLabel"] p,.st-key-bm_survey_conditions [role="radiogroup"] p,.st-key-bm_survey_conditions [data-testid="stCheckbox"] p,.st-key-bm_survey_conditions [data-testid="stMetricLabel"] p,.st-key-bm_survey_conditions [data-testid="stMetricValue"] {color:#f2f7fa!important;}
    .st-key-bm_survey_conditions [data-testid="stCaptionContainer"] p {color:#b7cbd8!important;}
    .st-key-bm_survey_conditions [data-testid="stWidgetLabel"] p {font-weight:600;}
    .st-key-bm_survey_conditions button[kind="primary"] {background:#29485c!important;border-color:#54768b!important;color:white!important;}
    .st-key-bm_survey_conditions button[kind="primary"]:disabled {opacity:.45;}
    .st-key-bm_survey_conditions button[kind="secondary"] {background:#f4f8fa!important;color:#0B2030!important;border-color:#b7cbd8!important;}
    </style>''')
    st.subheader("조사 조건")
    if "bm_work_mode" not in st.session_state:
        st.session_state["bm_work_mode"] = "기존 조사 이어하기" if st.session_state.get("bm_current_survey", "new") in lookup else "새 조사"
    if "bm_work" not in st.session_state and st.session_state.get("bm_current_survey") in lookup:
        st.session_state["bm_work"] = st.session_state["bm_current_survey"]
    modes_work = ["새 조사", "기존 조사 이어하기"] if surveys else ["새 조사"]
    if st.session_state.get("bm_work_mode") not in modes_work:
        st.session_state["bm_work_mode"] = "새 조사"
    work_mode = st.radio("조사 작업", modes_work, key="bm_work_mode", horizontal=True, disabled=running)
    selected = "new"
    if work_mode == "기존 조사 이어하기":
        if st.session_state.get("bm_work") not in lookup:
            st.session_state["bm_work"] = surveys[0]["survey_id"]
        selected = st.selectbox("기존 조사 선택", list(lookup), format_func=lambda x: survey_label(lookup[x]), key="bm_work", disabled=running)
    st.session_state["bm_current_survey"] = selected
    saved = lookup.get(selected)
    settings = saved or common
    selection_changed = st.session_state.get("bm_scope_owner") != selected
    if selection_changed or next_work or pending:
        st.session_state["bm_scope_owner"] = selected
        st.session_state["bm_change_scope"] = bool(pending)
        if saved:
            st.session_state["bm_scope"] = "행" if pending else saved["mode"]
            target_value = saved.get("target")
            if saved["mode"] == "행" and not pending:
                st.session_state["bm_rows"] = ", ".join(map(str, target_value)) if isinstance(target_value, list) else str(target_value or "")
        st.session_state.pop("preview", None)
    has_file = bool(settings.get("input_file") and Path(settings["input_file"]).is_file())
    if has_file:
        file_label = escape(str(settings.get("name", Path(settings["input_file"]).name)))
        period_label = f"{settings['year']}년 {settings['month']}월"
    else:
        file_label = "등록된 조사 파일이 없습니다."
        period_label = "조사 설정 필요"
    st.html(f'<div style="background:#172f40;border:1px solid #29495b;border-radius:12px;padding:14px;overflow-wrap:anywhere"><div style="font-size:12px;color:#a9c1ce;margin-bottom:8px">{"기존 조사 정보" if saved else "현재 조사 설정"}</div><div style="font-size:17px;font-weight:700;color:#f2f7fa">{period_label}</div><div style="font-size:12px;color:#b5c6d0;margin-top:7px">{file_label}</div></div>')
    if not saved and st.button("조사 파일 및 연월 설정" if has_file else "조사 파일 등록하기", icon=":material/settings:", key="home_open_settings", width="stretch", disabled=running):
        st.session_state["bm_nav_pending"] = "Settings"
        st.rerun()
    if not has_file:
        st.info("기존 조사 파일을 찾을 수 없습니다. 원래 위치에 파일을 복원해 주세요." if saved else "Settings에서 원본 조사표와 공통 설정을 먼저 저장하세요."); return
    modes = ["지역","행","대상처","주소","여러지역","조합","전체"]
    if saved:
        original_target = saved.get("target")
        target_label = ", ".join(map(str, original_target)) if isinstance(original_target, list) else str(original_target or "")
        st.caption(f"기존 조사 범위: {saved['mode']}" + (f" · {target_label}" if target_label else ""))
        st.caption("기존 결과 유지 · 전체/조합은 완료 주소지 건너뛰기 · 나머지 범위는 선택 대상 재조사")
        change_scope = st.checkbox("조사 범위 변경", key="bm_change_scope", disabled=running)
    else:
        change_scope = True
    if saved and not change_scope:
        mode, raw = saved["mode"], saved.get("target")
        if mode == "행" and isinstance(raw, list):
            raw = ", ".join(map(str, raw))
    else:
        if "bm_rows" not in st.session_state:
            st.session_state["bm_rows"] = "8"
        scope_col, target_col = st.columns(2)
        with scope_col:
            mode = st.selectbox("조사 범위",modes,key="bm_scope",disabled=running)
        with target_col:
            if mode=="지역": raw=st.selectbox("조사 지역",REGIONS,index=REGIONS.index(saved.get("target")) if saved and saved.get("mode")=="지역" and saved.get("target") in REGIONS else 9,disabled=running)
            elif mode=="행": raw=st.text_input("Excel 행 번호 (쉼표 구분)",key="bm_rows",disabled=running)
            elif mode=="대상처": raw=st.text_input("대상처명 (정확하게)",value=str(saved.get("target") or "") if saved and saved.get("mode")=="대상처" else "",disabled=running)
            elif mode=="주소": raw=st.text_input("조사표 H열 주소",value=str(saved.get("target") or "") if saved and saved.get("mode")=="주소" else "",disabled=running)
            elif mode=="여러지역": raw=st.multiselect("지역 여러 개",REGIONS,default=saved.get("target") if saved and saved.get("mode")=="여러지역" else ["대전","세종"],disabled=running)
            elif mode=="조합": raw=st.multiselect("조사 조합",list(GROUPS),default=saved.get("target") if saved and saved.get("mode")=="조합" else [1],format_func=lambda n:f"{n}조합 ({GROUPS[n]})",disabled=running)
            else: raw=None
    signature=preview_signature(selected,settings,mode,raw)
    if st.button("조사 대상 미리보기",icon=":material/preview:",disabled=running,width="stretch"):
        st.session_state.pop("preview",None)
        try:
            target=validated_target(mode,raw)
            base=Path(saved["output_file"]) if saved else OUTPUT_DIR / f"preview_{uuid.uuid4().hex}.xlsx"
            with st.spinner("조사 대상 확인 중..."):
                with redirect_stdout(io.StringIO()):
                    result=run_survey(month=settings["month"],year=settings["year"],input_file=settings["input_file"],output_file=str(base),mode=mode,target=target,preview_only=True,shared_result=True)
                display=Path(result["output_file"])
                if not display.exists(): display=base if base.exists() else Path(settings["input_file"])
                rows=display_rows(display,result["selected_rows"])
            st.session_state["preview"]={"signature":signature,"rows":rows,"target":target}
        except Exception as exc: st.error(f"미리보기 실패: {exc}")
    preview=st.session_state.get("preview")
    if not preview or preview["signature"]!=signature or running: return
    st.divider()
    st.subheader("미리보기 결과")
    p1, p2 = st.columns(2)
    p1.metric("선택한 대상처", f"{len(preview['rows']):,}개")
    p2.metric("조사 월", f"{settings['year']}.{settings['month']}월")
    st.dataframe(preview["rows"],hide_index=True,height=230,width="stretch")
    start_info, start_art = st.columns([5, 1], vertical_alignment="center")
    with start_info:
        agreed=st.checkbox("조사 대상과 실행 방식을 확인했습니다. 실제 BlueStacks 조사를 시작합니다.",key="confirm_"+signature[:16])
        run_clicked=st.button("실제 조사 시작",icon=":material/play_arrow:",type="primary",disabled=not agreed,width="stretch")
    with start_art:
        start_img=art_path("start_glasses.webp")
        if start_img and start_img.exists():
            st.image(str(start_img),width="stretch")
    if run_clicked:
        try:
            if not (Path(settings["bluestacks_dir"])/"HD-Adb.exe").is_file(): raise FileNotFoundError("BlueStacks HD-Adb.exe를 찾지 못했습니다.")
            if saved: survey=dict(saved); base=Path(saved["output_file"])
            else:
                sid="survey-"+uuid.uuid4().hex[:12]; folder=OUTPUT_DIR/sid; folder.mkdir()
                base=folder/f"{datetime.now():%Y.%m.%d}. 외식배달비조사(조사표).xlsx"
                survey=dict(settings,survey_id=sid,created_at=datetime.now().isoformat(timespec="seconds"),output_file=str(base))
            survey.update(mode=mode,target=preview["target"],selected_total=len(preview["rows"]),result_file=str(expected_result_file(base,"전체")),shared_result=True)
            job=launch_job(survey)
            save_json(RUNS_DIR/f"{survey['survey_id']}.json",survey)
            st.session_state["job_dir"]=str(job)
            st.session_state["bm_work_next"]=survey["survey_id"]
            st.session_state.pop("preview",None); st.rerun()
        except Exception as exc: st.error(f"조사 시작 실패: {exc}")


def render_faq():
    img = art_img('log_worry.webp','height:110px;max-width:30%;object-fit:contain;','고민 배민')
    st.html(f'<section class="bm-panel" style="display:flex;align-items:center;justify-content:space-between"><div><div class="bm-font" style="font-size:28px;color:#087f7b">자주 묻는 질문</div><div class="bm-caption">조사 중 궁금한 사항을 확인해 보세요!</div></div>{img}</section>')
    groups = [
        ("조사 실행 및 오류 해결", [
            ("조사 중 오류가 발생했어요. 어떻게 해야 하나요?", "Home의 실시간 조사 로그 또는 Results → 상세 로그에서 오류를 확인하세요. BlueStacks와 배달의민족 앱의 실행 상태를 확인하고 오류 원인을 해결한 후 기존 조사 이어하기로 다시 실행하세요."),
            ("기존 조사 이어하기는 어떤 기능인가요?", "기존 파일, 연월 및 마지막 조사 범위를 불러와 기존 결과 Excel을 유지하면서 조사를 진행합니다. 다른 범위를 조사하려면 조사 범위 변경을 체크하세요. 전체·조합 조사는 저장 완료된 주소지를 건너뛰며, 지역·행·대상처·주소·여러지역 조사는 선택한 범위를 다시 조사합니다. 강제 종료 시 마지막 저장 이후의 결과는 유실될 수 있습니다."),
            ("오류가 어디서, 왜 발생했는지 모르겠어요.", "Home의 실시간 조사 로그 또는 Results → 상세 로그에서 `[UI 진단 저장]` 메시지의 오류 ID와 경로를 확인하세요. 프로그램 폴더 내 `debug_captures/`의 해당 오류 폴더에서 동일한 ID의 LOG와 XML 파일을 확인할 수 있습니다. 동일 대상처에서 여러 오류가 발생한 경우 최초 오류부터 발생 순서대로 확인하세요. 진단 파일이 없는 경우 실행 로그를 확인하세요."),
            ("LOG 파일과 XML 파일은 어디에 사용되나요?", "**LOG — 조사 과정 누적 기록**\n\n대상처 검색, 주소 설정, 배달비 수집, 사업자정보 및 메뉴 확인 등 조사 과정에서 출력된 내용을 오류 발생 시점까지 기록합니다. 어느 단계까지 정상적으로 진행되었고 어디서 오류가 발생했는지 확인하는 데 사용됩니다. Python 예외 발생 시 오류 함수와 코드 위치도 확인할 수 있습니다. 조사 종료 및 저장 단계의 오류는 해당 단계의 로그가 기록될 수 있습니다.\n\n**XML — 오류 발생 당시 화면 구조 기록**\n\n자동화 도구가 읽을 수 있는 화면 요소의 명칭, 위치 좌표, 계층 구조, 클릭 가능 여부 등을 저장합니다. 배달의민족 앱 업데이트로 화면 구성이나 버튼 위치, 요소명이 변경된 경우 기존 코드의 탐색 조건과 실제 화면 구조를 비교하여 수정하는 데 활용됩니다. 예상하지 못한 팝업이나 다른 화면으로 이동한 경우에도 화면 상태를 파악할 수 있습니다.\n\n오류 원인 분석이나 코드 수정이 필요한 경우 동일한 오류 ID의 LOG와 XML을 함께 확인하세요. 진단 자료에는 조사 정보가 포함될 수 있으므로 내부자료로 관리하세요."),
            ("조사 도중 프로그램을 종료해도 되나요?", "Home의 전체 조사 안전 중단 버튼을 이용하세요. 다음 Excel 저장 지점에서 중단되므로 즉시 멈추지 않을 수 있습니다. 중단 완료를 확인한 후 프로그램을 종료하세요.")]),
        ("조사 결과 및 재조사", [
            ("사람 확인 대상은 무엇인가요?", "자동확정되지 않은 메뉴·주소·복수 및 유사 대상처·신규 대상처 등을 의미합니다. 사람 확인 상세에서 검토 사유를 확인하세요. 신규 대상처 추천은 최종 선정이 아닙니다."),
            ("특정 대상처만 다시 조사하고 싶어요.", "Home에서 기존 조사 이어하기를 선택하고 해당 작업을 선택한 후 조사 범위 변경을 체크하고 행 또는 대상처를 지정하세요. 기존 결과를 유지하면서 선택한 대상을 다시 조사합니다. 미리보기에서 대상처를 확인한 후 실행하세요."),
            ("조사 결과는 어디에 저장되나요?", "Home 또는 Results에서 Excel 결과를 다운로드할 수 있습니다. 로컬 결과 파일은 프로젝트의 `output/` 폴더에 저장됩니다.")]),
        ("실행 환경 및 유지보수", [
            ("BlueStacks 연결이 되지 않아요.", "BlueStacks와 배달의민족 앱 실행 여부, ADB 활성화 여부를 확인하세요. Settings에서 BlueStacks 설치 폴더를 확인하고 필요하면 변경하세요."),
            ("연도가 바뀌어도 사용할 수 있나요?", "Settings에서 조사 연도와 월을 변경하세요. 조사표의 필수 열 구조와 연월 제목 형식을 유지하고 해당 조사월의 전월 자료를 포함해야 합니다."),
            ("배달의민족 앱 업데이트 이후 조사가 되지 않아요.", "앱 화면 구성이나 검색 방식이 변경되었을 수 있습니다. 상세 로그와 오류 진단 자료를 확인하고 필요한 경우 관련 코드를 수정하세요. 수정 후 소수 대상처로 먼저 테스트하세요.")])]
    for heading, questions in groups:
        st.markdown(f"### {heading}")
        for question, answer in questions:
            with st.expander("Q. " + question, expanded=False):
                st.markdown(answer)


def recent_job_dir(active_dir: Path | None) -> Path | None:
    if active_dir is not None:
        return active_dir
    selected = st.session_state.get("bm_current_survey", "new")
    if selected == "new":
        return None
    return latest_attempt(selected)


# UI navigation. Stored survey/job states and engine calls above remain unchanged.
NAV_MAP={'🛵 조사 현황':'Home','⚙️ 조사 설정':'Settings','📊 조사 결과':'Results','🔎 사람 확인':'사람 확인','📝 상세 로그':'상세 로그'}
if 'bm_nav_pending' in st.session_state:
    pending=st.session_state.pop('bm_nav_pending'); st.session_state['bm_nav']=NAV_MAP.get(pending,pending)
if st.session_state.get('bm_nav') not in ('Home','Settings','Results','사람 확인','상세 로그','FAQ'): st.session_state['bm_nav']='Home'
page=st.session_state['bm_nav']; CONTACT_EMAIL=os.environ.get('BAEMIN_CONTACT_EMAIL','').strip()

if 'bm_side_compact' not in st.session_state: st.session_state['bm_side_compact']=False
if 'bm_results_open' not in st.session_state: st.session_state['bm_results_open']=True
small=st.session_state['bm_side_compact']
results_open=st.session_state['bm_results_open']
side_width=72 if small else 244

# The same aligned icon/label grid is used for every top-level menu item.
# The compact rail is styled separately, so selected backgrounds never shrink over icons.
st.html(f"""<style>
section[data-testid="stSidebar"]{{width:{side_width}px!important;min-width:{side_width}px!important;max-width:{side_width}px!important}}
section[data-testid="stSidebar"],section[data-testid="stSidebar"]>div{{background:#0b2030!important;color:#dce8ee!important}}
section[data-testid="stSidebar"] [data-testid="stSidebarUserContent"]{{padding:0 {'0px' if small else '15px'}!important}}
section[data-testid="stSidebar"] [data-testid="stSidebarCollapseButton"]{{display:none!important}}
/* Reset Streamlit's button spacing, then align icon and text to explicit columns. */
section[data-testid="stSidebar"] .st-key-nav_home button,
section[data-testid="stSidebar"] .st-key-nav_settings button,
section[data-testid="stSidebar"] .st-key-nav_faq button,
section[data-testid="stSidebar"] .st-key-nav_results button,
section[data-testid="stSidebar"] .st-key-nav_logs button,
section[data-testid="stSidebar"] .st-key-nav_review button{{
  display:grid!important;grid-template-columns:20px minmax(0,1fr)!important;
  place-items:center start!important;column-gap:12px!important;
  justify-content:start!important;align-items:center!important;
  width:100%!important;height:43px!important;min-height:43px!important;
  padding:0 12px!important;box-sizing:border-box!important;
  border:0!important;border-radius:9px!important;box-shadow:none!important;
  background:transparent!important;color:#c7d8e0!important;font-size:13px!important;
  font-family:'Noto Sans KR','Malgun Gothic',sans-serif!important;
  font-weight:500!important;position:relative!important;
}}
section[data-testid="stSidebar"] .st-key-nav_home button > :first-child,
section[data-testid="stSidebar"] .st-key-nav_settings button > :first-child,
section[data-testid="stSidebar"] .st-key-nav_faq button > :first-child,
section[data-testid="stSidebar"] .st-key-nav_results button > :first-child,
section[data-testid="stSidebar"] .st-key-nav_logs button > :first-child,
section[data-testid="stSidebar"] .st-key-nav_review button > :first-child{{
  grid-column:1!important;justify-self:center!important;
  min-width:20px!important;max-width:20px!important;margin:0!important;
}}
section[data-testid="stSidebar"] .st-key-nav_home button [data-testid="stMarkdownContainer"],
section[data-testid="stSidebar"] .st-key-nav_settings button [data-testid="stMarkdownContainer"],
section[data-testid="stSidebar"] .st-key-nav_faq button [data-testid="stMarkdownContainer"],
section[data-testid="stSidebar"] .st-key-nav_results button [data-testid="stMarkdownContainer"],
section[data-testid="stSidebar"] .st-key-nav_logs button [data-testid="stMarkdownContainer"],
section[data-testid="stSidebar"] .st-key-nav_review button [data-testid="stMarkdownContainer"]{{
  grid-column:2!important;justify-self:stretch!important;min-width:0!important;
  width:100%!important;text-align:left!important;margin:0!important;
}}
section[data-testid="stSidebar"] .st-key-nav_home button p,
section[data-testid="stSidebar"] .st-key-nav_settings button p,
section[data-testid="stSidebar"] .st-key-nav_faq button p,
section[data-testid="stSidebar"] .st-key-nav_results button p,
section[data-testid="stSidebar"] .st-key-nav_logs button p,
section[data-testid="stSidebar"] .st-key-nav_review button p{{margin:0!important;text-align:left!important;white-space:nowrap!important}}
section[data-testid="stSidebar"] .st-key-nav_home button:hover,
section[data-testid="stSidebar"] .st-key-nav_settings button:hover,
section[data-testid="stSidebar"] .st-key-nav_faq button:hover,
section[data-testid="stSidebar"] .st-key-nav_results button:hover,
section[data-testid="stSidebar"] .st-key-nav_logs button:hover,
section[data-testid="stSidebar"] .st-key-nav_review button:hover{{background:#193b4c!important;color:#fff!important}}
/* Expanded selection: one consistent left accent, not a different centered icon. */
section[data-testid="stSidebar"] .st-key-nav_home button[kind="primary"],
section[data-testid="stSidebar"] .st-key-nav_settings button[kind="primary"],
section[data-testid="stSidebar"] .st-key-nav_faq button[kind="primary"],
section[data-testid="stSidebar"] .st-key-nav_results button[kind="primary"]{{
  background:#24495e!important;color:#fff!important;
  box-shadow:inset 3px 0 #2ac1bc!important;font-weight:700!important;
}}
/* The parent stays recognizable when one of its subpages is selected. */
section[data-testid="stSidebar"] .st-key-nav_logs button,
section[data-testid="stSidebar"] .st-key-nav_review button{{height:37px!important;min-height:37px!important;font-size:12px!important;color:#aabec7!important}}
section[data-testid="stSidebar"] .st-key-nav_logs button[kind="primary"],
section[data-testid="stSidebar"] .st-key-nav_review button[kind="primary"]{{
  background:#204153!important;color:#c7fff8!important;box-shadow:none!important;
}}
/* A real visual hierarchy: Results row, followed by an indented guide and branch joints. */
.bm-side-rule{{height:1px;background:#294455;margin:12px 5px 9px}}
.st-key-bm_results_sub{{position:relative!important;margin:2px 0 3px 30px!important;
  padding:1px 0 1px 12px!important;border-left:1px solid #587080!important}}
.st-key-bm_results_sub .st-key-nav_logs,
.st-key-bm_results_sub .st-key-nav_review{{position:relative!important}}
.st-key-bm_results_sub .st-key-nav_logs:before,
.st-key-bm_results_sub .st-key-nav_review:before{{content:"";position:absolute;
  left:-13px;top:18px;width:11px;border-top:1px solid #587080;pointer-events:none}}
.st-key-bm_results_sub .st-key-nav_review:after{{content:"";position:absolute;left:-13px;
  top:19px;bottom:0;background:#0b2030;width:2px;pointer-events:none}}
/* Parent chevron is completely separate from the icon and text columns. */
{'section[data-testid="stSidebar"] .st-key-nav_results button::after{content:"▴";position:absolute;right:11px;top:9px;font-size:15px;color:#8bb0b7}' if results_open and not small else 'section[data-testid="stSidebar"] .st-key-nav_results button::after{content:"▾";position:absolute;right:11px;top:9px;font-size:15px;color:#8bb0b7}' if not small else ''}
.bm-side-logo{{box-sizing:border-box;width:100%;padding:1px 0 13px;display:flex;align-items:center;gap:10px;
  justify-content:{'center' if small else 'flex-start'};min-height:{'39px' if small else '58px'}}}
.bm-side-logo img{{display:block;flex:none;width:{'24px' if small else '40px'};height:{'28px' if small else '44px'};object-fit:contain;object-position:center}}
.bm-side-brand{{font-size:23px;font-weight:850;letter-spacing:.05em;color:#f3fffe}}
.bm-side-footer{{position:fixed;bottom:22px;left:{'0' if small else '25px'};width:{f'{side_width}px' if small else 'auto'};display:flex;justify-content:{'center' if small else 'flex-start'};gap:19px}}
.bm-side-footer a{{color:#aebfcc;text-decoration:none;font-size:12px;display:flex;align-items:center;gap:6px}}
.bm-side-footer svg{{width:16px;height:16px}}
{'section[data-testid="stSidebar"] .bm-side-footer span{display:none!important}section[data-testid="stSidebar"] .bm-side-footer a{display:flex!important;align-items:center!important;justify-content:center!important;width:32px;height:32px}' if small else ''}
/* Compact mode: each actual Streamlit widget root occupies the SAME full rail width.
   Center the wrapper first; margin:auto on the button alone is not reliable. */
{'section[data-testid="stSidebar"] .st-key-nav_home,section[data-testid="stSidebar"] .st-key-nav_settings,section[data-testid="stSidebar"] .st-key-nav_faq,section[data-testid="stSidebar"] .st-key-nav_results{display:flex!important;align-items:center!important;justify-content:center!important;width:100%!important;margin:0!important;padding:0!important;min-width:0!important}section[data-testid="stSidebar"] .st-key-nav_home [data-testid="stButton"],section[data-testid="stSidebar"] .st-key-nav_settings [data-testid="stButton"],section[data-testid="stSidebar"] .st-key-nav_faq [data-testid="stButton"],section[data-testid="stSidebar"] .st-key-nav_results [data-testid="stButton"]{display:flex!important;align-items:center!important;justify-content:center!important;width:100%!important;padding:0!important;margin:0!important}section[data-testid="stSidebar"] .bm-side-logo{margin-inline:auto!important}section[data-testid="stSidebar"] .st-key-sidebar_toggle{padding-right:10px!important}' if small else ''}
/* Compact rail: fixed 42×42 hit area; highlight is a short underline UNDER the icon. */
{'section[data-testid="stSidebar"] .st-key-nav_home button,section[data-testid="stSidebar"] .st-key-nav_settings button,section[data-testid="stSidebar"] .st-key-nav_faq button,section[data-testid="stSidebar"] .st-key-nav_results button{width:42px!important;flex:0 0 42px!important;height:42px!important;min-height:42px!important;grid-template-columns:1fr!important;justify-items:center!important;place-items:center!important;column-gap:0!important;padding:0!important;margin:0!important;border-radius:11px!important;background:transparent!important;box-shadow:none!important}' if small else ''}
{'section[data-testid="stSidebar"] .st-key-nav_home button[kind="primary"],section[data-testid="stSidebar"] .st-key-nav_settings button[kind="primary"],section[data-testid="stSidebar"] .st-key-nav_faq button[kind="primary"],section[data-testid="stSidebar"] .st-key-nav_results button[kind="primary"]{background:#173a4c!important;box-shadow:none!important;color:#35d6c9!important}' if small else ''}
{'section[data-testid="stSidebar"] .st-key-nav_home button[kind="primary"]::after,section[data-testid="stSidebar"] .st-key-nav_settings button[kind="primary"]::after,section[data-testid="stSidebar"] .st-key-nav_faq button[kind="primary"]::after,section[data-testid="stSidebar"] .st-key-nav_results button[kind="primary"]::after{content:"";position:absolute;left:13px;bottom:3px;top:auto;right:auto;width:16px;height:2px;border:0;border-radius:2px;background:#2ac1bc}' if small else ''}
{'section[data-testid="stSidebar"] .st-key-nav_home button [data-testid="stMarkdownContainer"],section[data-testid="stSidebar"] .st-key-nav_settings button [data-testid="stMarkdownContainer"],section[data-testid="stSidebar"] .st-key-nav_faq button [data-testid="stMarkdownContainer"],section[data-testid="stSidebar"] .st-key-nav_results button [data-testid="stMarkdownContainer"]{display:none!important}' if small else ''}
{'section[data-testid="stSidebar"] .st-key-nav_home button > :first-child,section[data-testid="stSidebar"] .st-key-nav_settings button > :first-child,section[data-testid="stSidebar"] .st-key-nav_faq button > :first-child,section[data-testid="stSidebar"] .st-key-nav_results button > :first-child{grid-column:1!important;justify-self:center!important}' if small else ''}
/* The toggle belongs to the top right, never adds a full-width navigation row. */
.st-key-sidebar_toggle{{display:flex!important;justify-content:flex-end!important;
  margin:0 0 2px!important;padding:0!important}}
section[data-testid="stSidebar"] .st-key-sidebar_toggle button{{width:29px!important;
  min-height:28px!important;height:28px!important;padding:0!important;
  display:flex!important;justify-content:center!important;align-items:center!important;
  border:0!important;box-shadow:none!important;border-radius:7px!important;
  color:#d1e9e6!important;background:transparent!important}}
section[data-testid="stSidebar"] .st-key-sidebar_toggle button p{{display:none!important}}
</style>""")

with st.sidebar:
    if st.button('펼치기' if small else '접기',icon=':material/keyboard_double_arrow_right:' if small else ':material/keyboard_double_arrow_left:',key='sidebar_toggle',type='tertiary',width='stretch'):
        st.session_state['bm_side_compact']=not small
        st.rerun()

    logo=art('sidebar_logo.png')
    if logo:
        brand_text='' if small else '<span class="bm-side-brand">BAEMIN</span>'
        st.html(f'<div class="bm-side-logo"><img src="{logo}" alt="배민 로고">{brand_text}</div>')
    else:
        st.html(f'<div class="bm-side-logo" style="font-size:{16 if small else 23}px;font-weight:850;color:#2ac1bc">{"BM" if small else "BAEMIN"}</div>')

    def nav(label, icon, key, target, child=False):
        # Results is the parent of both detailed pages. Expanded submenu items
        # remain separate navigation targets and retain their active state.
        selected = page==target or (target=='Results' and page in ('상세 로그','사람 확인'))
        if st.button(label,icon=icon,key=key,type='primary' if selected else 'tertiary',width='stretch'):
            if target=='Results':
                if small:
                    st.session_state['bm_side_compact']=False
                    st.session_state['bm_results_open']=True
                else:
                    st.session_state['bm_results_open']=not st.session_state['bm_results_open']
            st.session_state['bm_nav']=target
            st.rerun()

    nav('Home',':material/home:','nav_home','Home')
    nav('Settings',':material/settings:','nav_settings','Settings')
    if not small: st.html('<div class="bm-side-rule" aria-hidden="true"></div>')
    nav('Results',':material/assessment:','nav_results','Results')

    if not small and results_open:
        with st.container(key='bm_results_sub'):
            nav('상세 로그',':material/description:','nav_logs','상세 로그',child=True)
            nav('사람 확인',':material/fact_check:','nav_review','사람 확인',child=True)

    nav('FAQ',':material/help_outline:','nav_faq','FAQ')

    github='https://github.com/shinwltn/baemin-delivery-fee-automation'
    email=f'<a href="mailto:{escape(CONTACT_EMAIL,quote=True)}" title="Email"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><rect x="2" y="4" width="20" height="16" rx="2"/><path d="m2 7 10 6 10-6"/></svg><span>Email</span></a>' if CONTACT_EMAIL else ''
    st.html(f'<div class="bm-side-footer"><a href="{github}" target="_blank" aria-label="GitHub"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2"><path d="m8 8-4 4 4 4m8-8 4 4-4 4M14 4l-4 16"/></svg><span>GitHub</span></a>{email}</div>')

render_header(home=page=='Home')
active_dir,_=active_job(); job_dir=recent_job_dir(active_dir); running=active_dir is not None
if page not in ('Home','FAQ'):
    @st.fragment(run_every='2s')
    def mini_live_progress():
        active,_=active_job(); current=recent_job_dir(active)
        if not current or not current.is_dir(): return
        status=read_json(current/'status.json'); config=read_json(current/'config.json')
        render_mini_progress(status,config)
        if active is None and status.get('state') in ('completed','failed','interrupted') and st.session_state.get('finished_job_rerun')!=current.name:
            st.session_state['finished_job_rerun']=current.name; st.rerun()
    mini_live_progress()
if page=='Home':
    with st.container(key="bm_home_grid"):
        left, right = st.columns([1.85, 1], gap="medium")
        # Process selection before rendering either live panel, so both use the same job.
        with right:
            with st.container(key="bm_survey_conditions"):
                render_survey_controls(running)
            @st.fragment(run_every='2s')
            def home_results_live():
                active,_=active_job()
                render_home(recent_job_dir(active), 'right')
            home_results_live()
        with left:
            @st.fragment(run_every='2s')
            def home_live():
                active,_=active_job(); current=recent_job_dir(active)
                if current and current.is_dir():
                    status=read_json(current/'status.json')
                    if active is None and status.get('state') in ('completed','failed','interrupted') and st.session_state.get('finished_job_rerun')!=current.name:
                        st.session_state['finished_job_rerun']=current.name; st.rerun()
                render_home(current, 'left')
            home_live()
elif page=='Settings': render_settings(running)
elif page=='FAQ': render_faq()
else:
    if page=='상세 로그': st.toggle('로그 실시간 자동 갱신',value=False,key='bm_log_live',help='끄면 로그를 읽는 동안 화면이 자동 갱신되지 않습니다.')
    refresh='2s' if page!='상세 로그' or st.session_state.get('bm_log_live',False) else None
    @st.fragment(run_every=refresh)
    def detail_live():
        active,_=active_job(); current=recent_job_dir(active)
        if page=='Results': render_result_page(current)
        elif page=='사람 확인': render_review_page(current)
        elif page=='상세 로그': render_logs_page(current)
    detail_live()

def render_site_footer(home: bool) -> None:
    """Minimal site-wide links; email appears only when configured locally."""
    email_link = (f'<a href="mailto:{escape(CONTACT_EMAIL,quote=True)}">이메일</a>' if CONTACT_EMAIL else '<span title="이메일 주소를 설정하면 활성화됩니다" style="opacity:.48">이메일 (준비 중)</span>')
    brand = '' if home else '<div class="bm-footer-brand">BAEMIN DELIVERY FEE SURVEY</div>'
    st.html(f"""<footer class="bm-site-footer">
      {brand}
      <div class="bm-footer-links">
        <a href="https://mods.go.kr/" target="_blank" rel="noopener noreferrer">국가데이터처</a>
        <span class="bm-footer-dot">·</span>
        <a href="https://github.com/shinwltn/baemin-delivery-fee-automation" target="_blank" rel="noopener noreferrer">GitHub</a>
        <span class="bm-footer-dot">·</span>{email_link}
      </div>
      <div class="bm-footer-note">개인 제작 도구 · 외부 사이트 링크는 공식 제휴를 의미하지 않습니다.</div>
    </footer>
    <style>
      .bm-site-footer{{box-sizing:border-box;border-top:1px solid #dfeeea;padding:20px 12px 13px;margin:32px 0 0;text-align:center;font-family:'Noto Sans KR','Malgun Gothic',sans-serif}}
      .bm-footer-brand{{font-size:10px;letter-spacing:.17em;color:#87a49f;margin:0 0 14px}}
      .bm-footer-links{{display:flex;gap:15px;align-items:center;justify-content:center;flex-wrap:wrap;color:#587774;font-size:12px}}
      .bm-footer-links a{{color:#426d69;text-decoration:none;font-weight:600}}
      .bm-footer-links a:hover{{color:#059f96;text-decoration:underline}}
      .bm-footer-dot{{color:#c1d6d2}}
      .bm-footer-note{{font-size:10px;color:#9ab0ab;margin-top:12px}}
    </style>""")

render_site_footer(home=page=='Home')
