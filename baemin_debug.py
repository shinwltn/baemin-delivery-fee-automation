"""배민 조사 실패 진단: 오류당 화면 PNG, 필터 XML, 요약 JSON 3개만 저장.

기존 capture_failure(d, stage, reason, context, output_dir=..., error=...)와 호환.
화면 조작/조사 상태/엑셀 저장 로직을 변경하지 않음.
"""
from contextlib import contextmanager
from datetime import datetime
from itertools import product
import json
from pathlib import Path
import re
import traceback
import xml.etree.ElementTree as ET


def _safe_json(value):
    try:
        return json.loads(json.dumps(value, ensure_ascii=False, default=str))
    except Exception:
        return str(value)


def _new_folder(root, now):
    """짧은 날짜+시간+문자 ID를 사용하고, 같은 초의 중복도 피함."""
    base = now.strftime("%y%m%d_%H%M%S")
    root.mkdir(parents=True, exist_ok=True)
    for size in (1, 2, 3):
        for letters in product("ABCDEFGHIJKLMNOPQRSTUVWXYZ", repeat=size):
            event_id = base + "_" + "".join(letters)
            folder = root / event_id
            try:
                folder.mkdir(exist_ok=False)
                return event_id, folder
            except FileExistsError:
                continue
    raise RuntimeError("동일한 시각의 진단 폴더를 더 만들 수 없습니다")


def _error_details(error):
    """전체 Python/Android traceback 대신 실제 에러·발생 지점만 남김."""
    if error is None:
        return None
    error_type = type(error).__name__
    raw = str(error)
    # RPCUnknownError는 첫 번째 인수에 오류 코드, 마지막 인수에 긴 Android stacktrace가 담김.
    if getattr(error, "args", None):
        first = str(error.args[0])
        if first:
            raw = first
    first_line = raw.splitlines()[0].strip() if raw else error_type
    details = {"type": error_type, "message": first_line[:300]}
    all_text = str(error)
    for arg in getattr(error, "args", ()):
        if isinstance(arg, str) and "java.lang." in arg:
            all_text += "\n" + arg
    m = re.search(r"(java\.lang\.\w+):\s*([^\n\\]{1,240})", all_text)
    if m:
        core = m.group(1) + ": " + m.group(2).strip().rstrip("', )")
        if core not in details["message"]:
            details["android_cause"] = core
    if "INJECT_EVENTS" in all_text:
        details["key_point"] = "Android가 터치/스크롤 입력을 거부함 (INJECT_EVENTS 권한 관련)"
    frames = traceback.extract_tb(error.__traceback__) if error.__traceback__ else []
    if frames:
        # 라이브러리 호출 스택은 제외하고, 프로젝트 소스의 가장 직접적인 발생 지점을 표시.
        preferred = [f for f in frames if Path(f.filename).name == "baemin_survey.py" and f.name != "wrapped"]
        frame = preferred[-1] if preferred else frames[-1]
        details["location"] = f"{Path(frame.filename).name}:{frame.lineno} ({frame.name})"
        if frame.line:
            details["code"] = frame.line.strip()
    return details


def _relevant_xml(xml):
    """텍스트/설명, 클릭·입력·스크롤 요소와 해당 부모만 남겨 XML을 축소."""
    source = ET.fromstring(xml)
    keep_attributes = ("index", "text", "content-desc", "bounds", "class", "resource-id",
                       "clickable", "enabled", "scrollable", "focused", "selected")

    def prune(node):
        a = node.attrib
        if a.get("package") == "com.android.systemui" or "systemui:id/" in a.get("resource-id", ""):
            return None
        children = [item for child in node for item in [prune(child)] if item is not None]
        own = (a.get("text", "").strip() or a.get("content-desc", "").strip()
               or a.get("clickable") == "true" or a.get("scrollable") == "true"
               or "EditText" in a.get("class", ""))
        if not own and not children:
            return None
        tags = {key: a[key] for key in keep_attributes if key in a and
                (a[key] or key in ("text", "content-desc"))}
        mini = ET.Element(node.tag, tags)
        mini.extend(children)
        return mini

    filtered = prune(source)
    if filtered is None:
        filtered = ET.Element("hierarchy")
    ET.indent(filtered, space="  ")
    return ET.tostring(filtered, encoding="unicode", xml_declaration=False)


def _survey_context(error):
    """예외 스택의 survey_one(store, ...)에서 대상 행과 가게명만 가져옴."""
    found = {}
    tb = error.__traceback__ if error is not None else None
    while tb is not None:
        if tb.tb_frame.f_code.co_name == "survey_one":
            store = tb.tb_frame.f_locals.get("store")
            if isinstance(store, dict):
                found = {"row": store.get("row"), "store_name": store.get("store")}
        tb = tb.tb_next
    return {k: v for k, v in found.items() if v is not None}


def _ui_summary(xml, stage=None):
    """기존 inspect_current_screen처럼 내용이 있는 UI 요소만 모두 요약한다.

    임의 개수 제한이나 점수순 선택은 하지 않는다. 원래 화면 순서를 유지한다.
    """
    root = ET.fromstring(xml)
    parent_map = {child: parent for parent in root.iter() for child in parent}
    ui = []
    for node in root.iter():
        a = node.attrib
        t = a.get("text", "").strip()
        desc = a.get("content-desc", "").strip()
        if not t and not desc:
            continue
        if a.get("package") == "com.android.systemui" or "systemui:id/" in a.get("resource-id", ""):
            continue
        parent = parent_map.get(node)
        parent_a = parent.attrib if parent is not None else {}
        ui.append({
            "text": t[:300],
            "desc": desc[:300],
            "bounds": a.get("bounds", ""),
            "clickable": a.get("clickable", "false") == "true",
            "parent_clickable": parent_a.get("clickable", "false") == "true",
            "parent_bounds": parent_a.get("bounds", ""),
            "class": a.get("class", ""),
        })
    return {"total": len(ui), "shown": len(ui), "elements": ui}


def _existing_xml_before_error(error):
    """baemin_survey.py가 이미 읽어둔 xml 변수를 재사용한다. 새 화면 조회 없음.

    오류 직전 화면을 보장하지는 않으므로 '마지막 조회 화면'으로만 기록한다.
    """
    tb = error.__traceback__ if error is not None else None
    found_xml, found_function = None, None
    while tb is not None:
        frame = tb.tb_frame
        if Path(frame.f_code.co_filename).name == "baemin_survey.py":
            previous = frame.f_locals.get("xml")
            if isinstance(previous, str) and previous.lstrip().startswith("<"):
                found_xml, found_function = previous, frame.f_code.co_name
        tb = tb.tb_next
    return found_xml, found_function


def _ui_difference(before, after):
    """이전 XML과 오류 이후 XML에서 달라진 UI 텍스트/위치만 추린다."""
    def key(item):
        return (item["text"], item["desc"], item["bounds"])

    earlier = {key(item): item for item in before["elements"]}
    later = {key(item): item for item in after["elements"]}
    added = [item for item in after["elements"] if key(item) not in earlier]
    removed = [item for item in before["elements"] if key(item) not in later]
    return {
        "changed": bool(added or removed),
        "before_count": before["total"],
        "after_count": after["total"],
        "appeared": added,
        "disappeared": removed,
    }


def capture_failure(d, stage, reason, context=None, *, output_dir="debug_captures", error=None):
    """오류당 {ID}.png, {ID}.xml, {ID}.json만 생성."""
    now = datetime.now()
    event_id, folder = _new_folder(Path(output_dir), now)
    files = {"screenshot": f"{event_id}.png", "xml": f"{event_id}.xml", "summary": f"{event_id}.json"}
    merged_context = {**_survey_context(error), **(context or {})}
    info = {
        "error_id": event_id,
        "time": now.isoformat(timespec="milliseconds"),
        "stage": str(stage),
        "reason": str(reason),
        "context": _safe_json(merged_context),
        "error": _error_details(error),
        "ui": {"total": 0, "shown": 0, "elements": []},
        "files": files,
        "folder": str(folder.resolve()),
        "guide": f"debug_captures/{event_id}/ 폴더에서 {event_id}.png(화면), {event_id}.xml(필터된 UI), {event_id}.json(요약)을 확인하세요.",
    }
    capture_errors = {}
    try:
        xml = d.dump_hierarchy()
        (folder / files["xml"]).write_text(_relevant_xml(xml), encoding="utf-8")
        info["ui"] = _ui_summary(xml, stage)
        # 새 화면을 미리 캡처하지 않고, 기존 조사 코드가 이미 읽은 xml만 비교한다.
        previous_xml, previous_function = _existing_xml_before_error(error)
        if previous_xml is not None:
            try:
                previous_ui = _ui_summary(previous_xml, stage)
                info["ui_comparison"] = {
                    "source": f"{previous_function}()의 기존 xml 변수 (마지막 조회 화면)",
                    "note": "두 XML 조회 사이의 순간적인 화면 변화는 확인할 수 없음",
                    **_ui_difference(previous_ui, info["ui"]),
                }
            except ET.ParseError:
                pass
    except Exception as exc:
        capture_errors["xml"] = f"{type(exc).__name__}: {str(exc)[:180]}"

    try:
        path = folder / files["screenshot"]
        result = d.screenshot(str(path))
        if not path.is_file() and hasattr(result, "save"):
            result.save(str(path))
        if not path.is_file():
            capture_errors["screenshot"] = "화면 캡처 저장 실패"
    except Exception as exc:
        capture_errors["screenshot"] = f"{type(exc).__name__}: {str(exc)[:180]}"

    if capture_errors:
        info["capture_errors"] = capture_errors
    (folder / files["summary"]).write_text(
        json.dumps(info, ensure_ascii=False, indent=2, default=str), encoding="utf-8"
    )
    print(f"[UI 진단 저장] {event_id} | {stage}: {reason} | {Path(output_dir).name}/{event_id}")
    return str(folder)


def check_xpath(d, xpath, stage, timeout=5, context=None, *, output_dir="debug_captures"):
    try:
        selector = d.xpath(xpath)
        if selector.wait(timeout=timeout):
            return selector
        capture_failure(d, stage, "필수 UI 요소 없음", {**(context or {}), "xpath": xpath}, output_dir=output_dir)
        return None
    except Exception as exc:
        capture_failure(d, stage, "XPath 검사 예외", {**(context or {}), "xpath": xpath}, output_dir=output_dir, error=exc)
        raise


@contextmanager
def trace_step(d, stage, context=None, *, output_dir="debug_captures"):
    print(f"[단계 시작] {stage}")
    try:
        yield
    except Exception as exc:
        capture_failure(d, stage, "실행 중 예외", context=context, output_dir=output_dir, error=exc)
        raise
    else:
        print(f"[단계 종료] {stage}")
