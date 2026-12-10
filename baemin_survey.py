"""배달의민족 외식배달비 자동조사 엔진 (2026-12-09 통합)."""

# ============================================================================
# 1. 라이브러리 및 오류 진단
# 외부 모듈 로딩, UI 오류 캡처 및 예외 전달.
# ============================================================================

import ast
import hashlib
import io
import json
import os
import re
import subprocess
import sys
import time
import unicodedata
import xml.etree.ElementTree as ET
from collections import defaultdict
from contextlib import redirect_stdout
from copy import copy
from datetime import datetime
from difflib import SequenceMatcher
from pathlib import Path
from pprint import pprint
from shutil import copy2
import uiautomator2 as u2
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter, column_index_from_string
from functools import wraps
import uuid
from openpyxl import load_workbook
from contextlib import contextmanager
from itertools import product
import traceback
from io import StringIO


# 대상처별 진단 로그: 기존 stdout 및 redirect_stdout 동작은 변경하지 않는다.
import builtins as _debug_builtins
from functools import wraps as _debug_wraps
from contextlib import contextmanager as _debug_contextmanager
_debug_lines = None
_debug_meta = {}

def print(*args, **kwargs):
    if _debug_lines is not None:
        try:
            sep = kwargs.get('sep') if kwargs.get('sep') is not None else ' '
            end = kwargs.get('end') if kwargs.get('end') is not None else '\n'
            _debug_lines.append(sep.join(map(str, args)) + end)
        except Exception:
            pass
    return _debug_builtins.print(*args, **kwargs)

def _debug_begin(**meta):
    global _debug_lines, _debug_meta
    _debug_lines, _debug_meta = [], meta

def _debug_target(func):
    @_debug_wraps(func)
    def wrapped(store, ws, address, *args, **kwargs):
        global _debug_lines, _debug_meta
        previous = (_debug_lines, _debug_meta)
        _debug_begin(region=store.get('region', _debug_meta.get('region')), address=address, row=store.get('row'), store_name=store.get('store'))
        if previous[1].get("row") == store.get("row"):
            _debug_lines.extend(previous[0] or [])
        try:
            return func(store, ws, address, *args, **kwargs)
        except Exception as exc:
            if not getattr(exc, '_baemin_debug_saved', False):
                capture_failure(globals().get('d'), '대상처조사_예외', str(exc), error=exc)
            raise
        finally:
            _debug_lines, _debug_meta = previous
    return wrapped

def _capture_failure_impl(d, stage, reason, context=None, *, output_dir='debug_captures', error=None):
    now = datetime.now()
    event_id, folder = _new_folder(Path(output_dir), now)
    log = ''.join(_debug_lines or [])
    meta = {**_debug_meta, **(context or {})}
    details = [f'오류 ID: {event_id}', f'발생 시각: {now.isoformat(timespec="milliseconds")}', f'오류 단계: {stage}', f'오류 사유: {reason}', '조사 정보: ' + repr(meta)]
    if error is not None:
        details.append(''.join(traceback.format_exception(type(error), error, error.__traceback__)))
    try:
        xml = d.dump_hierarchy()
        (folder / f'{event_id}.xml').write_text(xml, encoding='utf-8')
    except Exception as exc:
        details.append(f'XML 저장 실패: {type(exc).__name__}: {exc}')
    (folder / f'{event_id}.log').write_text(log + '\n===== 오류 발생 =====\n' + '\n'.join(details) + '\n', encoding='utf-8')
    print(f'[UI 진단 저장] {event_id} | {stage}: {reason} | {Path(output_dir).name}/{event_id}')
    return str(folder)


def capture_failure(device, stage, reason, context=None, *, error=None):
    """UI diagnostic must never interrupt the original survey or Excel writes."""
    try:
        output_dir = Path(__file__).resolve().parent / "debug_captures"
        return _capture_failure_impl(device, stage, reason, context,
                                output_dir=output_dir, error=error)
    except Exception as exc:
        print(f"[UI 진단 저장 실패] {stage}: {exc}")
        return None


def _debug_exception(stage):
    """Capture unexpected UI exceptions once, then preserve the original exception."""
    def decorate(func):
        @wraps(func)
        def wrapped(*args, **kwargs):
            try:
                return func(*args, **kwargs)
            except Exception as exc:
                # 조사 완료 기록이 없어서 저장을 막는 예외는 앞선 UI 오류의 후속 결과다.
                # 기존 오류 기록(A)을 다시 캡처(B)하지 않으며, 원래 예외는 그대로 전달한다.
                if isinstance(exc, RuntimeError) and str(exc).startswith("완료되지 않은 주소지는 저장하지 않습니다:"):
                    raise
                if not getattr(exc, "_baemin_debug_saved", False):
                    device = globals().get("d")
                    if device is not None:
                        context = {"function": func.__name__}
                        if func.__name__ in ("set_address",):
                            context["address"] = args[0] if args else kwargs.get("address")
                        elif func.__name__ in ("open_store", "open_menu_search"):
                            context["store_name"] = args[0] if args else kwargs.get("store_name")
                        elif func.__name__ in ("survey_one", "find_replacement_candidates"):
                            store = args[0] if args else kwargs.get("store")
                            if isinstance(store, dict):
                                context.update(row=store.get("row"), store_name=store.get("store"))
                        elif func.__name__ == "survey_region":
                            context["region"] = args[0] if args else kwargs.get("SURVEY_REGION")
                        elif func.__name__ == "run_survey":
                            context["mode"] = args[3] if len(args) > 3 else kwargs.get("mode")
                        saved = capture_failure(device, stage, "예상하지 못한 Python 오류", context, error=exc)
                        if saved:
                            try:
                                exc._baemin_debug_saved = True
                            except Exception:
                                pass
                raise
        return wrapped
    return decorate


# --- 1. 라이브러리 및 오류 진단 종료 ---


# ============================================================================
# 2. 공통 유틸리티 및 조사 열
# 좌표·문자열·금액 변환과 월별 열 계산.
# ============================================================================

def get_bounds(node):
    nums = re.findall(r"\d+", node.attrib.get("bounds", ""))
    if len(nums) == 4:
        return list(map(int, nums))
    return None


def to_number(value):
    if not value:
        return None
    nums = re.findall(r"[\d,]+", str(value))
    if nums:
        return int(nums[-1].replace(",", ""))
    return None


def get_texts():
    xml = d.dump_hierarchy()
    root = ET.fromstring(xml)
    texts = []
    for node in root.iter():
        text = node.attrib.get("text","").strip()
        if text:
            texts.append(text)
    return texts


def clean_menu_text(menu):
    text = unicodedata.normalize("NFKC", str(menu or "")).lower()
    return re.sub(r"[^가-힣a-z0-9]", "", text)


def money(value):
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return int(value)
    value = str(value).replace(",", "").replace("원", "").strip()
    if value.isdigit():
        return int(value)
    return value


def get_month_cols(month):
    start = (column_index_from_string("BC") + (month - 8) * 6)
    return {
        "store_min": get_column_letter(start),
        "store_fee": get_column_letter(start + 1),
        "saver_min": get_column_letter(start + 2),
        "saver_fee": get_column_letter(start + 3),
        "one_min": get_column_letter(start + 4),
        "one_fee": get_column_letter(start + 5)
    }


def get_result_cols(month):
    start = (column_index_from_string("BC") + (month - 8) * 6 + 6)
    return {
        "change": get_column_letter(start),
        "store_status": get_column_letter(start + 1),
        "saver_status": get_column_letter(start + 2),
        "one_status": get_column_letter(start + 3),
        "notes": get_column_letter(start + 4)
    }


# --- 2. 공통 유틸리티 및 조사 열 종료 ---


# ============================================================================
# 3. 화면 이동 및 주소 설정
# 팝업 제거, 홈 복귀, 앱 재시작 여부 기록, 주소 설정.
# ============================================================================

def dismiss_baemin_promo_popup():
    """배민 홍보 팝업의 '닫기' 버튼만 찾아 닫는다."""
    dismissed = False
    for _ in range(3):
        try:
            root = ET.fromstring(d.dump_hierarchy())
            popup = next((node for node in root.iter() if node.attrib.get("resource-id", "").endswith("com_braze_inappmessage_html")), None)
            if popup is None:
                return dismissed

            close = next((node for node in popup.iter() if node.attrib.get("text") == "닫기" and node.attrib.get("clickable") == "true"), None)
            if close is None:
                print("홍보 팝업 닫기 버튼을 찾지 못함")
                return False

            bounds = get_bounds(close)
            if bounds is None:
                print("홍보 팝업 닫기 버튼 좌표 확인 실패")
                return False

            x1, y1, x2, y2 = bounds
            d.click((x1 + x2) // 2, (y1 + y2) // 2)
            print("홍보 팝업 X 클릭")
            dismissed = True
            time.sleep(0.5)
        except Exception as exc:
            print("홍보 팝업 닫기 오류:", exc)
            return False

    remaining = ET.fromstring(d.dump_hierarchy())
    if any(node.attrib.get("resource-id", "").endswith("com_braze_inappmessage_html") for node in remaining.iter()):
        print("홍보 팝업이 닫히지 않음")
        return False
    return dismissed


@_debug_exception("홈복귀_예외")
def go_home():
    globals()["_home_app_restarted"] = False
    package = d.app_current()["package"]
    home_text = "현재 위치를 변경할 수 있습니다"
    def is_home():
        dismiss_baemin_promo_popup()
        xml = d.dump_hierarchy()
        return home_text in xml and "com_braze_inappmessage_html" not in xml
    # 1. 이미 홈 화면인지 확인
    if is_home():
        return True
    # 2. 뒤로 가기로 복구
    for attempt in range(4):
        print(f"홈 복귀 시도: {attempt + 1}/4")
        try:
            d.press("back")
            time.sleep(1)
            if is_home():
                print("홈 복귀 성공")
                return True
            if d.app_current()["package"] != package:
                globals()["_home_app_restarted"] = True
                d.app_start(package)
                time.sleep(3)
                if is_home():
                    print("앱 재진입 후 홈 복귀 성공")
                    return True
        except Exception as e:
            print("뒤로 가기 복구 오류:", e)
            break
    # 3. 뒤로 가기 실패 시 배민 앱 재시작
    print("홈 복귀 실패 → 배민 앱 강제 재시작")
    try:
        globals()["_home_app_restarted"] = True
        d.app_stop(package)
        time.sleep(2)
        d.app_start(package)
        # 앱 로딩 대기 및 홈 화면 확인
        for _ in range(20):
            time.sleep(1)
            if is_home():
                print("배민 앱 재시작 및 홈 복귀 성공")
                return True
    except Exception as e:
        print("배민 앱 재시작 오류:", e)
    print("최종 홈 복귀 실패")
    capture_failure(d, '홈복귀', "화면 탐색 또는 조사 실패")
    return False


@_debug_exception("주소설정_예외")
def set_address(address):

    # 1. 현재 주소 선택
    dismiss_baemin_promo_popup()
    current_address = d.xpath('//*[contains(@content-desc,"현재 위치를 변경할 수 있습니다")]')
    if not current_address.wait(timeout=5):
        print("현재 주소 버튼 못 찾음")
        capture_failure(d,"주소설정","현재 주소 버튼 못 찾음",{"address":address})
        return False
    current_address.click()
    address_page = d.xpath('//*[contains(@text,"도로명") or contains(@content-desc,"도로명")]')
    if not address_page.wait(timeout=5):
        if dismiss_baemin_promo_popup():
            print("홍보 팝업으로 주소 이동 차단 → 주소 버튼 재클릭")
            if current_address.wait(timeout=3):
                current_address.click()
        if not address_page.wait(timeout=5):
            print("주소 설정 화면 진입 실패")
            capture_failure(d,"주소설정","주소 설정 화면 진입 실패",{"address":address})
            return False

    # 2. 주소 검색창 클릭
    root = ET.fromstring(d.dump_hierarchy())
    for node in root.iter():
        text = node.attrib.get("text", "")
        desc = node.attrib.get("content-desc", "")
        if "도로명" in text or "도로명" in desc:
            x1, y1, x2, y2 = map(int, re.findall(r"\d+", node.attrib["bounds"]))
            d.click((x1+x2)//2, (y1+y2)//2)
            search_bottom = y2
            break

    # 3. 주소 입력
    box = d(focused=True)
    if not box.wait(timeout=5):
        print("주소 입력창 못 찾음")
        capture_failure(d,"주소설정","주소 입력창 못 찾음",{"address":address})
        return False
    box.set_text(address)
    d.press("enter")

    # 4. 검색 결과 확인
    parts = [re.sub(r"[,]", "", part).strip() for part in address.split()]
    road = next((part for part in parts if part.endswith(("대로", "로", "길"))), None)
    if not road:
        print("도로명 추출 실패:", address)
        capture_failure(d, "주소설정", "입력 주소에서 도로명을 추출하지 못함", {"address": address})
        return False
    for _ in range(30):
        root = ET.fromstring(d.dump_hierarchy())
        results = []
        for node in root.iter():
            text = node.attrib.get("text", "")
            desc = node.attrib.get("content-desc", "")
            if road in text or road in desc:
                x1, y1, x2, y2 = map(int, re.findall(r"\d+", node.attrib["bounds"]))
                if y1 > search_bottom + 100:
                    results.append((y1, x1, x2, y2))
        if results:
            y1, x1, x2, y2 = min(results)
            d.click((x1+x2)//2, (y1+y2)//2)
            break
        time.sleep(0.3)
    else:
        print("주소 검색결과 못 찾음")
        capture_failure(d,"주소설정","주소 검색결과 못 찾음",{"address":address})
        return False

    # 5. 상세주소 입력
    box = d(focused=True)
    if not box.wait(timeout=5):
        print("상세주소 입력창 못 찾음")
        capture_failure(d,"주소설정","상세주소 입력창 못 찾음",{"address":address})
        return False
    box.set_text("정문")

    # 6. 주소 등록
    root = ET.fromstring(d.dump_hierarchy())
    register_found = False
    for node in root.iter():
        if node.attrib.get("text", "") == "주소 등록":
            x1, y1, x2, y2 = map(int, re.findall(r"\d+", node.attrib["bounds"]))
            d.click((x1+x2)//2, (y1+y2)//2)
            register_found = True
            break
    if not register_found:
        capture_failure(d, "주소설정", "주소 등록 버튼 못 찾음", {"address": address})

    # 7. 주소 10개 안내 팝업은 있을 때만 처리한다.
    # 팝업이 없어도 다음 홈 화면 확인(8단계)으로 반드시 검증한다.
    for _ in range(20):
        xml = d.dump_hierarchy()
        if "주소는 10개까지" in xml:
            d.click(575,923)
            print("주소 10개 팝업 저장 클릭")
            break
        if "현재 위치를 변경할 수 있습니다." in xml and "검색 버튼" in xml:
            print("주소 10개 팝업 없음 - 홈 화면 복귀 확인")
            break
        time.sleep(0.3)
    else:
        print("주소 10개 팝업 미표시 - 홈 화면 확인 진행")

    # 8. 홈 화면 확인
    home = d.xpath('//*[@clickable="true" and' '(contains(@text,"검색")or contains(@content-desc,"검색"))]')
    if not home.wait(timeout=20):
        print("배민 첫 화면 로딩 실패")
        capture_failure(d, "주소설정", "배민 첫 화면 로딩 실패", {"address": address})
        return False
    print("주소 설정 완료:", address)
    return True


# --- 3. 화면 이동 및 주소 설정 종료 ---


# ============================================================================
# 4. 메뉴 사전 및 분류
# 메뉴 계열·대표명·검색어 확장 및 규격 비교.
# ============================================================================

MENU_DICTIONARY = {
    "국수": {
        "칼국수": ["칼국수"],
        "물냉면": ["물냉면"],
        "비빔냉면": ["비빔냉면"],
        "냉면": ["냉면"],
        "물밀면": ["물밀면"],
        "비빔밀면": ["비빔밀면"],
        "밀면": ["밀면"],
        "냉국수": ["냉국수"],
        "잔치국수": ["잔치국수", "멸치국수", "촌국수"],
        "국수": ["국수"]
    },
    "치킨": {
        "후라이드치킨": ["후라이드", "프라이드", "황금올리브", "크크크치킨", "오늘통닭", "순살깨통닭"],
        "숯불치킨": ["숯불치킨", "숯불", "양념구이", "지코바"],
        "양념치킨": ["양념치킨", "순살양념", "슈프림양념"],
        "간장치킨": ["간장치킨", "허니콤보"],
        "반반치킨": ["반반치킨"],
        "닭강정": ["닭강정"],
        "치킨": ["치킨", "통닭", "고추바사삭", "뿌링클", "허브순살"]
    },
    "피자": {
        "반반피자": ["반반피자", "반반한피자", "두가지맛피자", "반반", "일타쌍피", "내맘대로pick피자"],
        "페퍼로니피자": ["페퍼로니", "페파로니"],
        "콤비네이션피자": ["콤비네이션", "슈퍼디럭스"],
        "불고기피자": ["불고기피자"],
        "감자피자": ["감자피자", "포테이토피자"],
        "피자": ["피자"]
    },
    "파스타": {
        "크림파스타": ["크림파스타", "크림파슷타", "까르보나라"],
        "오일파스타": ["알리오올리오", "알리오파스타", "오일파스타"],
        "로제파스타": ["로제파스타"],
        "토마토파스타": ["토마토파스타", "토마토해장파스타"],
        "투움바파스타": ["투움바"],
        "해장파스타": ["해장파스타"],
        "파스타": ["파스타", "파슷타"]
    },
    "쌀국수": {
        "소고기쌀국수": ["소고기쌀국수", "쇠고기쌀국수", "양지쌀국수", "차돌쌀국수", "차돌양지쌀국수", "양지차돌쌀국수", "소고기직화쌀국수"],
        "곱창쌀국수": ["곱창쌀국수"],
        "쌀국수": ["쌀국수"]
    },
    "중식": {
        "간짜장": ["간짜장"],
        "쟁반짜장": ["쟁반짜장"],
        "유니짜장": ["유니짜장"],
        "짜장면": ["짜장", "자장"],
        "짬뽕": ["짬뽕"]
    },
    "찌개·탕": {
        "김치찜": ["김치찜"],
        "김치찌개": ["김치찌개"],
        "된장찌개": ["된장찌개"],
        "부대찌개": ["부대찌개"],
        "설렁탕": ["설렁탕"],
        "해장국": ["해장국"],
        "순대국": ["순대국"],
        "국밥": ["국밥"],
        "곰탕": ["곰탕"],
        "동태탕": ["동태탕"],
        "찌개": ["찌개"]
    },
    "백반": {
        "뚝불고기": ["뚝불고기"],
        "제육백반": ["제육백반"],
        "갈비백반": ["갈비백반"],
        "두루치기": ["두루치기"],
        "백반": ["백반"]
    },
    "족발·보쌈": {
        "족발보쌈": ["족발보쌈", "족보쌈"],
        "족발": ["족발", "혼족발", "마왕통구이", "매일삶는앞다리", "메일삶는앞다리"],
        "보쌈": ["보쌈"]
    },
    "죽": {
        "야채죽": ["야채죽"],
        "소고기죽": ["소고기죽", "쇠고기죽"],
        "죽": ["죽"]
    },
    "회": {
        "모둠회": ["모둠회", "모듬회", "모듬막회", "활어모둠", "광우세트", "광어우럭"],
        "광어회": ["광어", "대광어사시미"],
        "우럭회": ["우럭"],
        "참치회": ["참치회"],
        "숙성회": ["숙성회"],
        "물회": ["물회"]
    },
    "초밥": {
        "광어초밥": ["광어초밥"],
        "연어초밥": ["연어초밥"],
        "모둠초밥": ["모둠초밥", "모듬초밥", "모듬스시"],
        "초밥": ["초밥", "스시"]
    },
    "덮밥": {
        "회덮밥": ["회덮밥"],
        "덮밥": ["덮밥"]
    },
    "김밥": {
        "충무김밥": ["충무김밥"],
        "꼬마김밥": ["꼬마김밥"],
        "야채김밥": ["야채김밥"],
        "김밥": ["김밥"]
    },
    "햄버거": {
        "불고기버거": ["불고기버거"],
        "새우버거": ["새우버거", "통새우와퍼"],
        "치킨버거": ["치킨버거", "싸이버거"],
        "햄버거": ["햄버거", "버거", "와퍼"]
    },
    "커피": {
        "아메리카노": ["아메리카노"]
    },
    "온면": {
        "온면": ["온면"]
    }
}


def classify_menu(menu_name):
    text = clean_menu_text(menu_name)
    matches = []
    for family, groups in MENU_DICTIONARY.items():
        for representative, keywords in groups.items():
            for keyword in keywords:
                keyword = clean_menu_text(keyword)
                if keyword and keyword in text:
                    matches.append((len(keyword), family, representative))
    if not matches:
        return None, None
    matches.sort(key=lambda x: x[0], reverse=True)
    return matches[0][1], matches[0][2]

def same_menu_representative(old_menu, new_menu):
    old_family, old_rep = classify_menu(old_menu)
    new_family, new_rep = classify_menu(new_menu)
    return old_rep is not None and old_family == new_family and old_rep == new_rep

def review_menu_auto_match(old_menu, new_menu, similarity):
    if not new_menu or not review_menu_spec_match(old_menu, new_menu):
        return False
    return same_menu_representative(old_menu, new_menu) or (similarity or 0) >= 0.50

def get_menu_family(menu_name):
    family, representative = classify_menu(menu_name)
    return family


def same_menu_family(old_menu, new_menu):
    old_family = get_menu_family(old_menu)
    new_family = get_menu_family(new_menu)
    return bool(old_family and new_family and old_family == new_family)


def get_menu_search_terms(menu_name):
    menu_name = str(menu_name or "").strip()
    if not menu_name:
        return []
    family, representative = classify_menu(menu_name)
    search_terms = [menu_name]
    if representative:
        search_terms.append(representative)
    if family == "국수":
        if representative in ("물냉면", "비빔냉면"):
            search_terms.append("냉면")
        elif representative in ("물밀면", "비빔밀면"):
            search_terms.append("밀면")
        else:
            search_terms.append("국수")
        search_terms.append("면")
    elif family == "중식":
        if representative in ("간짜장", "쟁반짜장", "유니짜장"):
            search_terms.append("짜장면")
    elif family == "찌개·탕":
        if representative and representative.endswith("찌개"):
            search_terms.append("찌개")
    elif family == "족발·보쌈":
        pass
    elif family:
        search_terms.append(family)
    result = []
    seen = set()
    for term in search_terms:
        key = clean_menu_text(term)
        if key and key not in seen:
            result.append(term)
            seen.add(key)
    return result[:4] if family == "국수" else result[:3]


def review_menu_spec_match(old_menu, new_menu):
    old = str(old_menu or '').lower()
    new = str(new_menu or '').lower()
    single_pattern = r'1인|싱글|single|1인용'
    if '피자' in old and not re.search(single_pattern, old) and re.search(single_pattern, new):
        return False
    pattern = r'(\d+)\s*(인분|인용|pcs|pc|조각|개입|g|kg|ml|l)(?![a-z])'
    old_specs = set(re.findall(pattern, old))
    new_specs = set(re.findall(pattern, new))
    if old_specs and new_specs and old_specs != new_specs:
        return False
    return True


# --- 4. 메뉴 사전 및 분류 종료 ---


# ============================================================================
# 5. 기존 대상처 탐색
# 상호명 정리, 동일 후보 판단, 현재 검색 화면 재사용 및 상세 진입.
# ============================================================================

def clean_result_name(name):
    name = str(name).strip()
    name = re.sub(r"^민트스타\s*가게,\s*", "", name)
    name = re.sub(r",\s*준비중\s*$", "", name)
    name = re.sub(r",\s*배달팁\s*(?:[\d,]+\s*원|할인)\s*$", "", name)
    name = name.replace("＆", "&")
    return name.strip()


def split_store_name(name):
    generic_tails = {"본점", "직영점", "가맹점", "직영"}
    name = clean_result_name(name)
    tokens = name.split()
    while (tokens and tokens[-1] in generic_tails):
        tokens.pop()
    branch = None
    if tokens:
        last = tokens[-1]
        if (last.endswith("점") and len(last) >= 2):
            branch = (last .replace("직영점", "점") .replace("본점", "점"))
            tokens = tokens[:-1]
    core = "".join(tokens).lower()
    core = re.sub(r"[^가-힣a-z0-9]", "", core)
    return core, branch


def name_match(target_name, candidate_name):
    if "검색결과 더보기" in candidate_name:
        return False
    candidate_name = clean_result_name(candidate_name)
    candidate_clean = (candidate_name .replace(" ", "") .replace("직영", "") .lower())
    target_clean = (target_name .replace(" ", "") .replace("직영", "") .lower())
    if (target_clean in candidate_clean or candidate_clean in target_clean):
        return True
    words = target_name.split()
    for word in words:
        word = (word .replace(" ", "") .replace("직영", "") .lower())
        if not word:
            continue
        if word not in candidate_clean:
            return False
    return True


def same_store_candidate(target_name, candidate_name, menu_name):
    def clean_brand_token(token):
        token = str(token or "").replace("직영", "").lower()
        return re.sub(r"[^가-힣a-z0-9]", "", token)
    target_name = clean_result_name(target_name)
    candidate_name = clean_result_name(candidate_name)
    target_tokens = target_name.split()
    candidate_tokens = candidate_name.split()
    if not target_tokens or not candidate_tokens:
        return False
    target_brand = clean_brand_token(target_tokens[0])
    candidate_brand = clean_brand_token(candidate_tokens[0])
    if not target_brand or not candidate_brand:
        return False
    if target_brand == candidate_brand:
        return True
    if min(len(target_brand), len(candidate_brand)) < 3:
        return False
    if target_brand in candidate_brand or candidate_brand in target_brand:
        return True
    common_prefix_len = 0
    for target_char, candidate_char in zip(target_brand, candidate_brand):
        if target_char != candidate_char:
            break
        common_prefix_len += 1
    if common_prefix_len >= 3:
        prefix_ratio = common_prefix_len / min(len(target_brand), len(candidate_brand))
        if prefix_ratio >= 0.4:
            return True
    similarity = SequenceMatcher(None, target_brand, candidate_brand).ratio()
    if similarity >= 0.80:
        return True
    return False


@_debug_exception("대상처검색_예외")
def open_store(store_name, item_name=None, expand_more=False, preferred_bounds=None):
    def wait_store_detail():
        for _ in range(30):
            detail_xml = d.dump_hierarchy()
            if "함께주문" in detail_xml or ("가게정보" in detail_xml and "최소주문" in detail_xml):
                return True
            time.sleep(0.3)
        return False

    # 추천 대상처가 현재 검색결과에 있으면 직접 진입
    if preferred_bounds:
        root = ET.fromstring(d.dump_hierarchy())
        target_key = clean_menu_text(clean_result_name(store_name))
        matched_cards = []
        for node in root.iter():
            if node.attrib.get("clickable") != "true":
                continue
            bounds = get_bounds(node)
            if not bounds or tuple(bounds) != tuple(preferred_bounds):
                continue
            descs = [child.attrib.get("content-desc", "").strip() for child in node.iter() if child.attrib.get("content-desc", "").strip()]
            if not descs:
                continue
            candidate = clean_result_name(descs[0])
            if clean_menu_text(candidate) == target_key:
                matched_cards.append(bounds)
        if len(matched_cards) == 1:
            x1, y1, x2, y2 = matched_cards[0]
            d.click((x1+x2)//2, (y1+y2)//2)
            print("현재 검색결과에서 추천 대상처 직접 클릭:", store_name)
            if wait_store_detail():
                return {"status": "FOUND", "reason": "", "selected": store_name, "name_typo": False, "searched_name": store_name, "candidates": []}
            print("직접 진입 실패 → 홈 복귀 후 재검색")
            if not go_home():
                capture_failure(d, '대상처검색', "화면 탐색 또는 조사 실패")
                return {"status": "TECHNICAL_FAIL", "reason": "직접 진입 실패 후 홈 복귀 실패", "candidates": []}
        else:
            print("추천 대상처 직접 클릭 불가 → 현재 화면에서 상호명 검색")

    def get_search_box(previous_name=None):
        box = d(className="android.widget.EditText")
        if box.exists:
            return box
        if previous_name:
            root = ET.fromstring(d.dump_hierarchy())
            _, screen_height = d.window_size()
            for node in root.iter():
                bounds = get_bounds(node)
                values = (node.attrib.get("text", ""), node.attrib.get("content-desc", ""))
                if bounds and bounds[1] < screen_height*0.22 and any(clean_menu_text(value) == clean_menu_text(previous_name) for value in values):
                    x1, y1, x2, y2 = bounds
                    d.click((x1+x2)//2, (y1+y2)//2)
                    if box.wait(timeout=1):
                        return box
                    break
        search = d.xpath('//*[@clickable="true" and (contains(@text,"검색") or contains(@content-desc,"검색"))]')
        if search.wait(timeout=3):
            search.click()
            if box.wait(timeout=3):
                return box
        return None

    search_names = [store_name]
    alt_name = store_name.replace("직영", "").strip()
    if alt_name != store_name:
        search_names.append(alt_name)
    parts = clean_result_name(store_name).split()
    if len(parts) >= 2:
        match = re.fullmatch(r"(.+?)(?:\d+호)?점", parts[-1])
        if match:
            branch_base = match.group(1)
            search_names.append(f"{parts[0]} {branch_base}점")
            search_names.append(f"{parts[0]} {branch_base}")
    search_names = list(dict.fromkeys(search_names))
    same_store_candidates = []
    saw_store_card = False
    saw_no_result_message = False
    incomplete_search = False
    previous_name = None
    max_scroll = 3
    for search_name in search_names:
        print("검색 시도:", search_name)
        current_no_result = False
        current_saw_card = False
        box = get_search_box(previous_name)
        if box is None:
            print("검색창 접근 실패 → 홈 복귀 후 재시도")
            if not go_home():
                capture_failure(d, '대상처검색', "화면 탐색 또는 조사 실패")
                return {"status": "TECHNICAL_FAIL", "reason": "검색 전 홈 복귀 실패", "candidates": []}
            box = get_search_box()
        if box is None:
            capture_failure(d, '대상처검색', "화면 탐색 또는 조사 실패")
            return {"status": "TECHNICAL_FAIL", "reason": "검색 입력창 못 찾음", "candidates": []}
        box.set_text(search_name)
        time.sleep(0.4)
        d.press("enter")
        time.sleep(0.4)
        previous_name = search_name
        # 1. 더보기 또는 배달 탭 진입
        # 1. 더보기 또는 배달 탭 진입
        root = ET.fromstring(d.dump_hierarchy())
        delivery_selected = any(node.attrib.get("content-desc", "").strip() == "배달 탭" and node.attrib.get("selected") == "true" for node in root.iter())
        if expand_more and not delivery_selected:
            more_count, more_ok = review_stage1_expand_more(search_name, limit=1)
            if more_count:
                print("검색결과 더보기 클릭 완료")
            else:
                root = ET.fromstring(d.dump_hierarchy())
                for node in root.iter():
                    value = (node.attrib.get("text") or node.attrib.get("content-desc") or "").strip()
                    bounds = get_bounds(node)
                    if bounds and re.fullmatch(r"배달\s*\d*", value) and bounds[1] < 250:
                        d.click((bounds[0]+bounds[2])//2, (bounds[1]+bounds[3])//2)
                        time.sleep(0.5)
                        print("배달 탭 선택 완료")
                        break
                else:
                    more_count, more_ok = review_stage1_expand_more(search_name)
                    if not more_count:
                        capture_failure(d, '대상처검색', "화면 탐색 또는 조사 실패")
                        return {"status": "TECHNICAL_FAIL", "reason": "배달 검색결과 화면 진입 실패", "candidates": []}
        # 2. 검색결과 확인 및 스크롤
        previous_store_names = None
        for page in range(max_scroll+1 if expand_more else 5):
            xml = d.dump_hierarchy()
            root = ET.fromstring(xml)
            if any(phrase in xml for phrase in ["검색 결과가 없어요", "검색결과가 없어요", "검색 결과가 없습니다", "검색결과가 없습니다", "검색 결과 없음"]) or ("검색어와 비슷한 결과를 찾아봤어요." in xml and "이런 메뉴나 가게는 어때요?" in xml):
                current_no_result = True
                saw_no_result_message = True
                print("검색결과 없음:", search_name)
                break
            results = []
            current_store_names = []
            screen_width, screen_height = d.window_size()
            delivery_end_y = screen_height+1
            for node in root.iter():
                value = (node.attrib.get("text") or node.attrib.get("content-desc") or "").strip()
                bounds = get_bounds(node)
                if not value or not bounds:
                    continue
                x1, y1, x2, y2 = bounds
                if y1 > 250 and x1 == 0 and x2 >= screen_width*0.9 and (value == "픽업" or "픽업 이런 가게는 어때요?" in value):
                    delivery_end_y = min(delivery_end_y, y1)
            # 3. 가게 후보 수집
            for node in root.iter():
                value = (node.attrib.get("text") or node.attrib.get("content-desc") or "").strip()
                bounds = get_bounds(node)
                if not value or not bounds:
                    continue
                x1, y1, x2, y2 = bounds
                min_y = 70 if expand_more else 250
                if not (min_y < y1 < delivery_end_y and 0 < x1 < 100 and x2 <= screen_width*0.55 and x2-x1 >= 80 and y2-y1 > 100):
                    continue
                if "검색결과 더보기" in value:
                    continue
                candidate = clean_result_name(value)
                if not candidate:
                    continue
                saw_store_card = True
                current_saw_card = True
                if candidate not in current_store_names:
                    current_store_names.append(candidate)
                search_key = re.sub(r"[^가-힣a-z0-9]", "", search_name.lower())
                candidate_key = re.sub(r"[^가-힣a-z0-9]", "", candidate.lower())
                exact_match = name_match(search_name, value)
                punctuation_match = bool(search_key and candidate_key and search_key == candidate_key)
                if exact_match or punctuation_match:
                    results.append({"name": value, "clean_name": candidate, "bounds": tuple(bounds), "name_typo": punctuation_match and not exact_match, "searched_name": search_name})
                elif same_store_candidate(store_name, candidate, item_name):
                    if candidate not in same_store_candidates:
                        same_store_candidates.append(candidate)
            # 4. 일치 대상처 진입
            if results:
                unique_results = list({(r["clean_name"], r["bounds"]): r for r in results}.values())
                if len(unique_results) >= 2:
                    return {"status": "MULTIPLE_MATCH_REVIEW", "reason": "대상처 매칭 후보 여러 개", "candidates": [r["clean_name"] for r in unique_results]}
                selected = unique_results[0]
                x1, y1, x2, y2 = selected["bounds"]
                d.click((x1+x2)//2, (y1+y2)//2)
                print("대상처 클릭:", selected["clean_name"])
                if wait_store_detail():
                    return {"status": "FOUND", "reason": "", "selected": selected["clean_name"], "name_typo": selected["name_typo"], "searched_name": search_name, "candidates": []}
                capture_failure(d, '대상처검색', "화면 탐색 또는 조사 실패")
                return {"status": "TECHNICAL_FAIL", "reason": "가게 상세화면 진입 실패", "candidates": [selected["clean_name"]]}
            # 5. 일치 대상처 없으면 다음 화면 탐색
            if expand_more:
                if current_no_result or "설정하신 주소 근처 가게만 보여요" in xml:
                    break
                if current_store_names and current_store_names == previous_store_names:
                    print("스크롤 전후 대상처 목록 동일 → 탐색 종료")
                    break
                if page >= max_scroll:
                    print("최대 스크롤 횟수 도달:", max_scroll)
                    incomplete_search = True
                    break
                if current_store_names:
                    previous_store_names = current_store_names.copy()
                print(f"일치 대상처 탐색: 스크롤 {page+1}/{max_scroll}")
                d.swipe(int(screen_width*0.6), int(screen_height*0.79), int(screen_width*0.6), int(screen_height*0.36), duration=0.3)
            elif current_saw_card:
                break
            time.sleep(0.3)
    # 6. 최종 판정
    if incomplete_search:
        capture_failure(d, '대상처검색', "화면 탐색 또는 조사 실패")
        return {"status": "TECHNICAL_FAIL", "reason": "검색결과 전체 탐색 미완료", "candidates": same_store_candidates}
    if same_store_candidates:
        return {"status": "SAME_STORE_REVIEW", "reason": "동일 대상처 가능 후보", "candidates": same_store_candidates}
    if saw_store_card or saw_no_result_message:
        return {"status": "REPLACEMENT_NEEDED", "reason": "신규 대상처 탐색 필요", "candidates": []}
    capture_failure(d, '대상처검색', "화면 탐색 또는 조사 실패")
    return {"status": "TECHNICAL_FAIL", "reason": "검색결과 화면 확인 실패", "candidates": []}


# --- 5. 기존 대상처 탐색 종료 ---


# ============================================================================
# 6. 배달정보 및 사업자정보
# 배달유형별 요금과 대표자·주소 수집.
# ============================================================================

@_debug_exception("배달정보_예외")
def get_delivery():
    root = ET.fromstring(d.dump_hierarchy())

        # 픽업 탭으로 진입한 경우에만 배달 탭 전환
    if any(node.attrib.get('text', '').strip() == '픽업시간' for node in root.iter()):
        for node in root.iter():
            if node.attrib.get('text', '').strip() == '배달':
                bounds = get_bounds(node)
                if bounds:
                    x1, y1, x2, y2 = bounds
                    d.click((x1+x2)//2, (y1+y2)//2)
                    time.sleep(0.5)
                    root = ET.fromstring(d.dump_hierarchy())
                    print('픽업 → 배달 탭 전환')
                    break

    # 1. 배달정보 펼치기
    for node in root.iter():
        desc = node.attrib.get("content-desc", "")
        if "배달유형별 배달팁" in desc:
            if "펼치기" in desc:
                x1, y1, x2, y2 = map(int, re.findall(r"\d+", node.attrib["bounds"]))
                d.click((x1 + x2) // 2, (y1 + y2) // 2)
                time.sleep(0.5)
                root = ET.fromstring(d.dump_hierarchy())
            break

    # 2. 가게 배달정보 수집
    items = []
    reading = False
    for node in root.iter():
        text = node.attrib.get("text", "").strip()
        desc = node.attrib.get("content-desc", "").strip()
        if text == "최소주문":
            reading = True
        if text == "지금 배달되는 비슷한 가게":
            break
        if reading and (text or desc):
            items.append((text, desc))

    # 3. 최소주문금액
    min_order = None
    for i, (text, desc) in enumerate(items):
        if text == "최소주문":
            for text2, desc2 in items[i+1:i+5]:
                if text2.endswith("원"):
                    min_order = to_number(text2)
                    break
            break

    # 4. 배달종류별 배달비
    def find_fee(delivery_type):
        for i, (text, desc) in enumerate(items):
            if text == delivery_type or desc == delivery_type:
                for text2, desc2 in items[i+1:i+6]:
                    if (
                        text2 in ["가게배달", "알뜰배달", "한집배달"]
                        or desc2 in ["가게배달", "알뜰배달", "한집배달"]
                    ):
                        break
                    if text2.startswith("배달팁"):
                        return to_number(text2)
                    if text2.endswith("원") and "정가" not in desc2:
                        return to_number(text2)
                return None
        return None
    result = {
        "min_order": min_order,
        "store_fee": find_fee("가게배달"),
        "saver_fee": find_fee("알뜰배달"),
        "one_fee": find_fee("한집배달")
    }
    print(result)
    return result


@_debug_exception("사업자정보_예외")
def get_information():
    print("가게정보 클릭")
    d.click(771, 480)
    time.sleep(2)

    # 1. 가게 주소 수집
    root = ET.fromstring(d.dump_hierarchy())
    top_texts = []
    for node in root.iter():
        text = node.attrib.get("text", "").strip()
        if text:
            top_texts.append(text)
    store_address = None
    for i, text in enumerate(top_texts):
        if text == "주소" and i + 1 < len(top_texts):
            store_address = top_texts[i + 1]
            break
    print("가게 주소:", store_address)

    # 2. 사업자정보 수집
    for i in range(5):
        xml = d.dump_hierarchy()
        if "상호명" in xml and "사업자주소" in xml:
            print("사업자정보 찾음")
            break
        print("스크롤:", i + 1)
        d.swipe(450, 1200, 450, 450, duration=0.4)
        time.sleep(0.4)
    else:
        print("사업자정보 못 찾음")
        capture_failure(d, "사업자정보", "스크롤 후 사업자정보 항목 못 찾음")
        return None
    root = ET.fromstring(d.dump_hierarchy())
    texts = []
    for node in root.iter():
        text = node.attrib.get("text", "").strip()
        if text:
            texts.append(text)
    def get_value(label):
        for i, text in enumerate(texts):
            if text == label and i + 1 < len(texts):
                return texts[i + 1]
        return None
    owner = get_value("대표자명")
    business_name = get_value("상호명")
    business_address = get_value("사업자주소")
    if business_address:
        business_address = business_address.replace(
            "위 주소는 사업자등록증에 표기된 정보입니다.",
            ""
        ).strip()
    result = {"owner": owner, "business_name": business_name, "address": business_address, "store_address": store_address}
    if not owner and not business_name and not business_address:
        capture_failure(d, "사업자정보", "사업자정보 주요 항목이 모두 비어 있음")
    print(result)
    return result


# --- 6. 배달정보 및 사업자정보 종료 ---


# ============================================================================
# 7. 메뉴 확인 및 대체 메뉴
# 돋보기 탐색, 단계별 메뉴 검색, 검색 메뉴 및 인기 메뉴 후보.
# ============================================================================

@_debug_exception("메뉴검색진입_예외")
def open_menu_search(store_name):
    for attempt in range(2):
        xml = d.dump_hierarchy()
        root = ET.fromstring(xml)
        nodes = []
        for node in root.iter():
            text = node.attrib.get("text", "").strip() or node.attrib.get("content-desc", "").strip()
            bounds = node.attrib.get("bounds", "")
            nums = list(map(int, re.findall(r"\d+", bounds)))
            if len(nums) != 4:
                continue
            x1, y1, x2, y2 = nums
            nodes.append({"text": text, "bounds": (x1, y1, x2, y2)})
        target = None
        search_position = None

        # 1. 검색어로 검색한 메뉴 섹션 우선 탐색
        for item in nodes:
            text = item["text"]
            if re.search(r"(?:으로|로)\s*검색한\s*메뉴$", text):
                target = item
                print("검색 메뉴 기준 찾음:", text)
                break

        # 2. 검색한 메뉴 카테고리 버튼 탐색
        if target is None:
            for item in nodes:
                if item["text"] == "검색한 메뉴":
                    x1, y1, x2, y2 = item["bounds"]
                    search_position = (x1-30, (y1+y2)//2)
                    print("검색한 메뉴 카테고리 기준 찾음")
                    break

        # 3. 주요 메뉴 섹션
        if target is None and search_position is None:
            for title in ("배민Only 메뉴", "가장 인기 있는 메뉴", "메뉴소개"):
                for item in nodes:
                    if item["text"] == title:
                        target = item
                        print("메뉴 기준 찾음:", title)
                        break
                if target is not None:
                    break

        # 4. 가게별 메뉴 섹션 제목
        if target is None and search_position is None:
            for item in nodes:
                text = item["text"]
                if not text:
                    continue
                if text in ("최근 주문 많은 조합", "추천 조합", "인기 조합"):
                    continue
                x1, y1, x2, y2 = item["bounds"]
                if 28 <= x1 <= 35 and y1 >= 450 and 35 <= (y2-y1) <= 55 and not re.match(r"^(인기\s*\d+위|사장님 추천|리뷰\s*\d+|품절됐어요)$", text):
                    target = item
                    print("메뉴 섹션 기준 찾음:", text)
                    break

        # 5. [[...]] 메뉴 섹션
        if target is None and search_position is None:
            for item in nodes:
                text = item["text"]
                if text.startswith("[[") and text.endswith("]]"):
                    target = item
                    print("메뉴 섹션 기준 찾음:", text)
                    break

        # 6. 검색 돋보기 위치 계산
        if target is not None:
            x1, y1, x2, y2 = target["bounds"]
            search_position = (x1+26, y1-64)
            print("메뉴 기준 위치:", target["bounds"])

        # 7. 검색 돋보기 클릭 및 입력창 확인
        if search_position is not None:
            search_x, search_y = search_position
            screen_width, screen_height = d.window_size()
            if 0 <= search_x < screen_width and 0 <= search_y < screen_height:
                print("돋보기 클릭:", search_x, search_y)
                d.click(search_x, search_y)
                time.sleep(0.5)
                return True

        # 8. 한 번 스크롤 후 재탐색
        if attempt == 0:
            print("메뉴 영역 재탐색 → 한 번 스크롤")
            d.swipe(450, 1200, 450, 700, duration=0.4)
            time.sleep(0.5)
    print("메뉴 검색창 못 찾음")
    print("\n현재 화면 메뉴 관련 텍스트:")
    for item in nodes:
        text = item["text"]
        if not text:
            continue
        x1, y1, x2, y2 = item["bounds"]
        if y1 >= 400:
            print(text, item["bounds"])
    capture_failure(d, '메뉴검색진입', "화면 탐색 또는 조사 실패")
    return False


@_debug_exception("메뉴검색_예외")
def search_menu(menu_name, menu_category=None):
    search_terms = get_menu_search_terms(menu_name)
    target = clean_menu_text(menu_name)
    menu_candidates = []
    seen = set()
    if not target or not search_terms:
        return False, []
    for step, keyword in enumerate(search_terms):
        print("메뉴 검색:", keyword, f"({step+1}/{len(search_terms)})")
        # 1. 검색어 입력
        try:
            if step == 0:
                d.send_keys(keyword)
            else:
                width, height = d.window_size()
                d.click(int(width * 0.43), int(height * 0.101))
                time.sleep(0.3)
                d.send_keys(keyword, clear=True)
                print("현재 메뉴 검색창에서 검색어 교체:", keyword)
            time.sleep(0.5)
            d.send_action("search")
            time.sleep(1)
        except Exception as e:
            print("메뉴 검색 실패:", e)
            return None, menu_candidates
        # 2. 검색결과 수집
        root = ET.fromstring(d.dump_hierarchy())
        texts = []
        for node in root.iter():
            if node.attrib.get("class") == "android.widget.EditText":
                continue
            text = node.attrib.get("text", "").strip()
            if text and text not in texts:
                texts.append(text)
        # 3. 기존 메뉴 및 대체 메뉴 확인
        for text in texts:
            if "\n" in text:
                continue
            value = clean_menu_text(text)
            if not value:
                continue
            if text in ("검색", "검색한 메뉴", "인기 메뉴", "가장 인기 있는 메뉴", "메뉴소개"):
                continue
            if re.search(r"(?:으로|로)\s*검색한\s*메뉴$", text):
                continue
            if re.search(r"검색\s*결과|검색결과|검색어|찾을 수 없|메뉴가 없", text):
                continue
            if re.fullmatch(r"[\d,]+\s*원", text):
                continue
            # 메뉴 설명문 제외
            if re.search(r"(입니다|있습니다|드립니다|했습니다|합니다|하세요|보세요|됩니다)[.!~]?\s*$", text):
                print("메뉴 설명문 제외:", text)
                continue
            if target in value:
                print("기존 메뉴 있음:", text)
                return True, []
            if same_menu_family(menu_name, text) and value not in seen:
                similarity = SequenceMatcher(None, target, value).ratio()
                menu_candidates.append({"menu": text, "similarity": similarity, "same_family": True, "search_keyword": keyword, "search_step": step+1})
                seen.add(value)
        if menu_candidates:
            print("동일 계열 대체 메뉴 발견")
            break
        if step+1 < len(search_terms):
            print("다음 메뉴 검색어로 확대:", search_terms[step+1])
    # 4. 대체 메뉴 후보 정렬
    menu_candidates.sort(key=lambda x: x["similarity"], reverse=True)
    for rank, item in enumerate(menu_candidates, 1):
        item["rank"] = rank
    print("기존 메뉴 검색 안 됨")
    for item in menu_candidates:
        print(f'{item["rank"]}위 대체 메뉴:', item["menu"], "| 유사도:", f'{item["similarity"]*100:.1f}%', "| 동일 계열: O")
    return False, menu_candidates


def get_searched_menu_candidates(old_menu):
    root = ET.fromstring(d.dump_hierarchy())
    old_clean = clean_menu_text(old_menu)
    old_family, old_representative = classify_menu(old_menu)
    candidates = []
    seen = set()
    in_menu_area = False
    for node in root.iter():
        text = (node.attrib.get("text") or node.attrib.get("content-desc") or "").strip()
        bounds = get_bounds(node)
        if not text or not bounds:
            continue
        # 1. 검색한 메뉴 영역 진입
        if re.search(r"(?:으로|로)\s*검색한\s*메뉴$", text):
            in_menu_area = True
            print("검색한 메뉴 섹션 발견:", text)
            continue
        if not in_menu_area:
            continue
        # 2. 다음 메뉴 섹션에서 수집 종료
        x1, y1, x2, y2 = bounds
        if text in ("가장 인기 있는 메뉴", "배민Only 메뉴", "메뉴소개", "최근 주문 많은 조합", "추천 조합"):
            break
        if 28 <= x1 <= 35 and 40 <= y2-y1 <= 55:
            break
        # 3. 실제 메뉴명 필터링
        if not (20 <= x1 <= 28 and 35 <= y2-y1 <= 45):
            continue
        if re.search(r"\d[\d,]*\s*원", text):
            continue
        if re.match(r"^(리뷰|인기\s*\d+위|사장님 추천|품절)", text):
            continue
        if "장바구니" in text or "세부 옵션" in text:
            continue
        menu_clean = clean_menu_text(text)
        if not menu_clean or menu_clean in seen:
            continue
        seen.add(menu_clean)
        # 4. 기존 메뉴 일치 확인
        if old_clean and old_clean in menu_clean:
            print("검색한 메뉴에서 기존 메뉴 확인:", text)
            return True, []
        # 5. 메뉴 사전 기반 대체 후보 확인
        family, representative = classify_menu(text)
        same_family = bool(old_family and family == old_family)
        same_representative = bool(old_representative and representative == old_representative)
        if not same_family:
            continue
        similarity = SequenceMatcher(None, old_clean, menu_clean).ratio()
        candidates.append({"menu": text,
                           "similarity": similarity,
                           "same_family": same_family,
                           "same_representative": same_representative,
                           "source": "검색한 메뉴"})
    candidates.sort(key=lambda x: (x["same_representative"], x["similarity"]), reverse=True)
    candidates = candidates[:5]
    for rank, item in enumerate(candidates, 1):
        item["rank"] = rank
    if candidates:
        print("검색한 메뉴에서 대체 후보 발견:", len(candidates), "개")
        return False, candidates
    print("검색한 메뉴에서 적합한 후보 없음 → 기존 검색 방식 진행")
    return None, []


@_debug_exception("메뉴추천_예외")
def get_popular_menu_candidates(old_menu):
    texts = get_texts()
    candidates = []
    seen = set()
    old_clean = clean_menu_text(old_menu)
    menu_area = None
    expect_menu = False
    for text in texts:
        value = str(text or "").strip()
        value_check = re.sub(r"\s+", " ", value).strip()
        if not value_check:
            continue
        # 1. 검색한 메뉴 영역
        if re.search(r"(?:으로|로)\s*검색한\s*메뉴$", value_check):
            menu_area = "검색한 메뉴"
            expect_menu = True
            continue
        # 2. 인기메뉴 영역
        if value_check == "가장 인기 있는 메뉴":
            menu_area = "인기메뉴"
            expect_menu = False
            continue
        if menu_area is None:
            continue
        # 3. 불필요한 텍스트 제외
        if "한 달간 주문수가" in value_check:
            continue
        if value_check in ("검색한 메뉴", "인기 메뉴", "메뉴소개"):
            continue
        if re.fullmatch(r"\d{1,2}:\d{2}", value_check):
            continue
        if re.match(r"^리뷰\s*\d+", value_check):
            continue
        if re.search(r"\d[\d,]*\s*원", value_check):
            if menu_area == "검색한 메뉴":
                expect_menu = True
            continue
        if "품절" in value_check:
            continue
        if value_check.startswith("오늘 ") and "오픈" in value_check:
            continue
        if len(value_check) > 80:
            continue
        # 4. 인기메뉴 표시 확인
        if value_check == "사장님 추천" or re.fullmatch(r"인기\s*\d+\s*위", value_check):
            expect_menu = True
            continue
        if not expect_menu:
            continue
        # 5. 메뉴명 및 동일 계열 확인
        menu_name = value
        menu_clean = clean_menu_text(menu_name)
        if not menu_clean:
            continue
        same_family = same_menu_family(old_menu, menu_name)
        if menu_area == "검색한 메뉴" and not same_family:
            continue
        if menu_clean in seen:
            expect_menu = False
            continue
        seen.add(menu_clean)
        # 6. 메뉴 유사도 계산
        if min(len(old_clean), len(menu_clean)) >= 3 and old_clean in menu_clean:
            similarity = 1.0
        else:
            similarity = SequenceMatcher(None, old_clean, menu_clean).ratio()
        candidates.append({"rank": len(candidates)+1,
                           "menu": menu_name,
                           "similarity": similarity,
                           "same_family": same_family,
                           "source": menu_area})
        expect_menu = False
        if len(candidates) >= 5:
            break
    # 7. 대체 메뉴 추천
    recommendation = None
    same_family_candidates = [item for item in candidates if item["same_family"]]
    if same_family_candidates:
        recommendation = max(same_family_candidates, key=lambda x: (x["source"] == "검색한 메뉴", x["similarity"]))
    elif candidates:
        best = max(candidates, key=lambda x: x["similarity"])
        if best["similarity"] > 0:
            recommendation = best
    return candidates, recommendation


# --- 7. 메뉴 확인 및 대체 메뉴 종료 ---


# ============================================================================
# 8. 신규 대상처 탐색
# 메뉴 검색 확대, 상위 후보 점수 산정 및 추천.
# ============================================================================

def brand_name(name):
    name = str(name or "").strip().lower()
    name = name.replace("민트스타 가게,", "").strip()
    name = re.sub(r",?\s*준비중$", "", name).strip()
    parts = name.split()
    if len(parts) >= 2 and parts[-1].endswith("점"):
        parts = parts[:-1]
    return " ".join(parts)


@_debug_exception("대체대상처탐색_예외")
def find_replacement_candidates(store, ws, search_terms=None, search_step=0):
    old_store = str(store.get("store") or "").strip()
    old_menu = str(store.get("menu") or "").strip()
    if not old_menu:
        return {"status": "REPLACEMENT_REVIEW", "reason": "기존 메뉴 정보 없음", "candidates": [], "recommendation": None}
    if search_terms is None:
        search_terms = get_menu_search_terms(old_menu)
    if not search_terms or not 0 <= search_step < len(search_terms):
        return {"status": "REPLACEMENT_REVIEW", "reason": "검색어 정보 없음", "candidates": [], "recommendation": None}
    print("\n===== 신규 대상처 탐색 =====")
    print("기존 대상처:", old_store)
    print("기존 메뉴:", old_menu)

    # 1. 조사 기준월의 직전 월 배달비 자동 조회
    row = store["row"]
    target_year, target_month = previous_period(SURVEY_YEAR, SURVEY_MONTH)
    month_col = None
    for col in range(1, ws.max_column + 1):
        header = str(ws.cell(5, col).value or "").replace(" ", "")
        if re.fullmatch(rf"{target_year}\.0?{target_month}월", header):
            month_col = col
            break
    if month_col is None:
        raise ValueError(f"{target_year}년 {target_month}월 조사자료 열을 찾을 수 없습니다.")
    fee_labels = {"가게배달": 1, "알뜰배달": 3, "한집배달": 5}
    prev_fees = {}
    for label, offset in fee_labels.items():
        value = money(ws.cell(row, month_col + offset).value)
        if isinstance(value, (int, float)) and not isinstance(value, bool) and value >= 0:
            prev_fees[label] = int(value)
    prev_min_fee = min(prev_fees.values()) if prev_fees else None
    prev_orders = {}
    for label, offset in fee_labels.items():
        value = money(ws.cell(row, month_col + offset - 1).value)
        if isinstance(value, (int, float)) and not isinstance(value, bool) and value > 0:
            prev_orders[label] = int(value)
    prev_min_order = min(prev_orders.values()) if prev_orders else None
    print(f"{target_year}년 {target_month}월 배달비:", {label: prev_fees.get(label) for label in fee_labels})
    print("기존 최저 배달비:", prev_min_fee)
    print("기존 최소주문금액:", prev_min_order)

    # 2. 검색어 입력 및 현재 화면에서 재검색
    def submit_search(keyword, previous_keyword=None):
        box = d(className="android.widget.EditText")
        if not box.exists:
            if previous_keyword:
                root = ET.fromstring(d.dump_hierarchy())
                width, height = d.window_size()
                for node in root.iter():
                    values = (node.attrib.get("text", ""), node.attrib.get("content-desc", ""))
                    bounds = get_bounds(node)
                    if bounds and bounds[1] < height * 0.22 and any(clean_menu_text(v) == clean_menu_text(previous_keyword) for v in values):
                        x1, y1, x2, y2 = bounds
                        d.click((x1+x2)//2, (y1+y2)//2)
                        break
            if not box.wait(timeout=1):
                search = d.xpath('//*[@clickable="true" and (contains(@text,"검색") or contains(@content-desc,"검색"))]')
                if not search.wait(timeout=3):
                    return False
                search.click()
        if not box.wait(timeout=3):
            return False
        box.set_text(keyword)
        d.press("enter")
        time.sleep(1)
        return True

    # 3. 배달 탭 선택 상태 확인
    def ensure_delivery_tab():
        for attempt in range(3):
            root = ET.fromstring(d.dump_hierarchy())
            node = next((n for n in root.iter() if n.attrib.get("content-desc", "").strip() == "배달 탭"), None)
            if node is None:
                time.sleep(0.5)
                continue
            if node.attrib.get("selected") == "true":
                return True
            bounds = get_bounds(node)
            if bounds:
                x1, y1, x2, y2 = bounds
                print(f"배달 탭 클릭 시도 {attempt + 1}")
                d.click((x1+x2)//2, (y1+y2)//2)
                time.sleep(1)
        root = ET.fromstring(d.dump_hierarchy())
        return any(n.attrib.get("content-desc", "").strip() == "배달 탭" and n.attrib.get("selected") == "true" for n in root.iter())

    # 4. 단계별 메뉴 검색
    previous_keyword = None
    last_candidates = []
    for step in range(search_step, len(search_terms)):
        search_keyword = search_terms[step]
        print("검색 메뉴:", search_keyword)
        print(f"검색 단계: {step + 1}/{len(search_terms)}")
        if previous_keyword is not None:
            print("현재 배달 검색 화면에서 재검색")
        if not submit_search(search_keyword, previous_keyword) or not ensure_delivery_tab():
            print("검색 화면 접근 실패 → 홈 복귀 후 재시도")
            if not go_home() or not submit_search(search_keyword) or not ensure_delivery_tab():
                capture_failure(d, '대체대상처탐색', "화면 탐색 또는 조사 실패")
                return {"status": "TECHNICAL_FAIL", "reason": "검색창 또는 배달 탭 진입 실패", "candidates": last_candidates, "recommendation": None}
        previous_keyword = search_keyword
        print("배달 탭 진입 확인 완료")

        # 5. 기본순 검색결과 수집
        print("기본순 검색결과에서 상위 5개 수집")
        card_nodes = []
        no_result = False
        screen_width, screen_height = d.window_size()
        for attempt in range(10):
            root = ET.fromstring(d.dump_hierarchy())
            xml = ET.tostring(root, encoding="unicode")
            if "검색어와 비슷한 결과를 찾아봤어요." in xml and "이런 메뉴나 가게는 어때요?" in xml:
                no_result = True
                break
            if any(phrase in xml for phrase in ["검색 결과가 없어요", "검색결과가 없어요", "검색 결과가 없습니다", "검색결과가 없습니다"]):
                no_result = True
                break
            card_nodes = []
            for node in root.iter():
                if node.attrib.get("clickable") != "true":
                    continue
                bounds = get_bounds(node)
                if not bounds:
                    continue
                x1, y1, x2, y2 = bounds
                if not (x1 == 0 and x2 >= screen_width * 0.9 and 300 <= y1 < screen_height and y2-y1 >= 150):
                    continue
                values = [child.attrib.get("text", "").strip() or child.attrib.get("content-desc", "").strip() for child in node.iter()]
                if not any(value.startswith("최소주문") for value in values):
                    continue
                card_nodes.append((y1, node))
            if card_nodes:
                break
            time.sleep(0.3)
        if no_result:
            print("대체 대상처 검색결과 없음:", search_keyword)
            if step + 1 < len(search_terms):
                print("다음 검색어로 확대:", search_terms[step + 1])
            continue
        if not card_nodes:
            print("검색결과 가게 카드 인식 실패 → 사람확인")
            return {"status": "REPLACEMENT_REVIEW", "reason": "검색결과 가게 카드 확인 필요", "candidates": last_candidates, "recommendation": None, "order_sorted": False}
        card_nodes.sort(key=lambda x: x[0])
        card_nodes = card_nodes[:5]
        print("기본순 수집 대상:", len(card_nodes), "개")

        # 6. 업종 판단 키워드
        food_terms = ("밀면", "냉면", "칼국수", "쌀국수", "잔치국수", "국수", "라멘", "우동",
                      "족발", "보쌈", "파스타", "필라프", "리조또", "초밥", "스시",
                      "돈까스", "돈가스", "국밥", "순대", "짬뽕", "짜장", "마라탕",
                      "김밥", "떡볶이", "피자", "치킨", "햄버거", "버거",
                      "샐러드", "샌드위치", "토스트", "카레", "찜닭", "삼계탕",
                      "설렁탕", "갈비탕", "김치찌개", "된장찌개", "커피", "베이커리")
        expected_terms = [term for term in food_terms if term in old_menu]
        if not expected_terms:
            reference = " ".join([old_store, str(store.get("item") or "")])
            expected_terms = [term for term in food_terms if term in reference]
        print("업종 판단 키워드:", expected_terms)
        genre_groups = {
            "한식": ("한식", "백반", "김치찌개", "된장찌개", "불고기", "비빔밥"),
            "중식": ("짜장", "짬뽕", "중국요리", "중화요리", "중식", "탕수육", "마라탕"),
            "커피": ("커피", "카페", "아메리카노", "라떼", "에스프레소"),
            "족발보쌈": ("족발", "보쌈"),
            "일식": ("초밥", "스시", "사시미", "라멘", "돈까스", "돈가스"),
            "횟집": ("횟집", "모듬회", "회덮밥", "광어", "우럭"),
            "쌀국수": ("쌀국수", "베트남요리", "분짜"),
            "양식": ("파스타", "필라프", "리조또", "스파게티"),
            "피자": ("피자",),
            "치킨": ("치킨", "통닭"),
            "분식": ("김밥", "떡볶이", "분식"),
            "햄버거": ("햄버거", "버거"),
            "베이커리": ("베이커리", "제과점", "빵집", "파리바게뜨", "파리바게트", "뚜레쥬르"),
            "밀면냉면": ("밀면", "냉면"),
            "국수": ("칼국수", "잔치국수", "우동"),
            "국밥": ("국밥", "순대국", "설렁탕", "갈비탕")
        }
        def detect_genres(value):
            value = str(value or "").replace(" ", "").lower()
            return {genre for genre, terms in genre_groups.items() if any(term in value for term in terms)}
        reference = " ".join([old_store, old_menu, str(store.get("item") or "")])
        old_genres = detect_genres(old_menu) or detect_genres(reference)
        def replacement_brand_key(name):
            text = brand_name(name)
            generic_terms = food_terms + ("배달전문", "배달", "전문점", "직영", "본점", "카페")
            for term in sorted(generic_terms, key=len, reverse=True):
                text = text.replace(term, "")
            return re.sub(r"[^가-힣a-z0-9]", "", text.lower())
        old_brand_key = replacement_brand_key(old_store)

        # 7. 후보 정보 추출
        candidates = []
        old_clean = old_menu.replace(" ", "").lower()
        for _, node in card_nodes:
            texts = []
            descs = []
            values = []
            for child in node.iter():
                text = child.attrib.get("text", "").strip()
                desc = child.attrib.get("content-desc", "").strip()
                if text:
                    if text not in texts:
                        texts.append(text)
                    if text not in values:
                        values.append(text)
                if desc:
                    if desc not in descs:
                        descs.append(desc)
                    if desc not in values:
                        values.append(desc)
            raw_store_name = descs[0] if descs else ""
            if not raw_store_name:
                continue
            store_name = clean_result_name(raw_store_name)
            is_preparing = "준비중" in raw_store_name
            menu_name = ""
            for value in texts:
                if value in (raw_store_name, store_name):
                    continue
                if re.fullmatch(r"\d+\.\d", value) or re.fullmatch(r"\([\d,]+\)", value):
                    continue
                if value in ("광고", "가게배달", "알뜰배달", "한집배달", "픽업가능", "예약가능", ","):
                    continue
                if value.startswith(("최소주문", "배달팁")):
                    continue
                menu_name = value
                break
            min_order = None
            for i, value in enumerate(values):
                match = re.search(r"최소주문(?:금액)?\s*[:：]?\s*([\d,]+)\s*원", value)
                if match:
                    min_order = int(match.group(1).replace(",", ""))
                    break
                if value.replace(" ", "") in ("최소주문", "최소주문금액"):
                    for next_value in values[i+1:i+3]:
                        match = re.fullmatch(r"([\d,]+)\s*원", next_value)
                        if match:
                            min_order = int(match.group(1).replace(",", ""))
                            break
                    if min_order is not None:
                        break
            menu_clean = menu_name.replace(" ", "").lower()
            similarity = SequenceMatcher(None, old_clean, menu_clean).ratio()
            menu_match = bool(len(old_clean) >= 2 and old_clean in menu_clean)
            if menu_match:
                similarity = max(similarity, 0.80)
            review_count = 0
            for value in values:
                match = re.fullmatch(r"(?:\(([\d,]+)\)|([\d,]+)개)", value)
                if match:
                    review_count = int((match.group(1) or match.group(2)).replace(",", ""))
                    break

            # 8. 후보 배달비 및 유형 확인
            delivery_fee = None
            fee_match = re.search(r"배달팁\s*([\d,]+)\s*원", raw_store_name)
            has_discount = "할인" in " ".join(values)
            if fee_match and not has_discount:
                delivery_fee = int(fee_match.group(1).replace(",", ""))
            candidate_fees = {}
            visible_types = set()
            for i, value in enumerate(values):
                for label, key in fee_labels.items():
                    if value == label or label in value:
                        visible_types.add(key)
                    match = re.search(rf"{label}\s*[:：]?\s*(?:배달팁\s*)?([\d,]+)(?:~([\d,]+))?\s*원", value)
                    if match and not has_discount:
                        candidate_fees[key] = int((match.group(2) or match.group(1)).replace(",", ""))
                    if value == label and key not in candidate_fees and not has_discount:
                        for fee_text in values[i+1:i+6]:
                            if fee_text in fee_labels or fee_text.startswith("최소주문"):
                                break
                            match = re.fullmatch(r"([\d,]+)(?:~([\d,]+))?원", fee_text.replace(" ", ""))
                            if match:
                                candidate_fees[key] = int((match.group(2) or match.group(1)).replace(",", ""))
                                break
            if delivery_fee is not None and not candidate_fees and len(visible_types) == 1:
                candidate_fees[next(iter(visible_types))] = delivery_fee
            if delivery_fee is None and candidate_fees:
                delivery_fee = min(candidate_fees.values())

            # 9. 전월 대비 금액 차이 계산
            fee_difference = None
            min_difference = None
            fee_comparisons = []
            if prev_min_fee is not None and delivery_fee is not None:
                fee_difference = abs(prev_min_fee - delivery_fee)
                fee_comparisons.append({"type": "최저 배달비", "old_fee": prev_min_fee, "new_fee": delivery_fee, "difference": fee_difference, "score": 0})
            if prev_min_order is not None and min_order is not None:
                min_difference = abs(prev_min_order - min_order)

            # 10. 브랜드·메뉴·업종 점수
            new_brand_key = replacement_brand_key(store_name)
            brand_match = bool(len(old_brand_key) >= 2 and old_brand_key == new_brand_key)
            brand_score = 5 if brand_match else 0
            name_genres = detect_genres(store_name)
            menu_genres = detect_genres(menu_name)
            name_text = store_name.replace(" ", "")
            menu_text = menu_name.replace(" ", "")
            name_match_genre = bool(old_genres & name_genres or any(term in name_text for term in expected_terms))
            menu_match_genre = bool(old_genres & menu_genres or any(term in menu_text for term in expected_terms))
            genre_match = name_match_genre or menu_match_genre
            if name_match_genre:
                genre_score = 10
                genre_status = "상호명 업종 일치"
            elif menu_match_genre:
                genre_score = 7
                genre_status = "검색 메뉴 업종 일치"
            else:
                genre_score = 5
                genre_status = "검색결과 기본점수"
            menu_score = 5 if menu_match else round(similarity * 5, 1)

            # 11. 후보 정보 저장
            candidates.append({
                "store": store_name,
                "bounds": get_bounds(node),
                "menu": menu_name,
                "brand_score": brand_score,
                "genre_score": genre_score,
                "genre_status": genre_status,
                "menu_score": menu_score,
                "menu_similarity": similarity,
                "menu_match": menu_match,
                "genre_match": genre_match,
                "min_order": min_order,
                "min_difference": min_difference,
                "min_score": 0,
                "delivery_fee": delivery_fee,
                "delivery_fees": candidate_fees,
                "fee_difference": fee_difference,
                "fee_score": 0,
                "fee_comparisons": fee_comparisons,
                "review_count": review_count,
                "review_score": 0,
                "is_preparing": is_preparing,
                "score": 0
            })

        # 12. 전체 후보 내 상대 순위 점수 계산
        def assign_rank_score(value_key, score_key, max_score, reverse=False):
            valid_values = [item[value_key] for item in candidates if item.get(value_key) is not None]
            if value_key == "review_count":
                valid_values = [value for value in valid_values if value > 0]
            valid_values.sort(reverse=reverse)
            for item in candidates:
                value = item.get(value_key)
                if value not in valid_values:
                    item[score_key] = 0
                    continue
                rank = valid_values.index(value) + 1
                item[score_key] = round(max_score * max(0, 6-rank) / 5, 1)
        assign_rank_score("review_count", "review_score", 30, reverse=True)
        assign_rank_score("min_difference", "min_score", 25)
        assign_rank_score("fee_difference", "fee_score", 25)
        for item in candidates:
            item["score"] = round(item["brand_score"] + item["genre_score"] + item["menu_score"] + item["min_score"] + item["fee_score"] + item["review_score"], 1)
            for comparison in item["fee_comparisons"]:
                comparison["score"] = item["fee_score"]

        # 13. 점수순 출력
        candidates.sort(key=lambda x: x["score"], reverse=True)
        print("\n===== 신규 대상처 후보 (기본순 상위 5개 평가) =====")
        for i, item in enumerate(candidates, 1):
            print(f'{i}위: {item["store"]}')
            print("메뉴:", item["menu"])
            print("브랜드점수:", item["brand_score"], "/ 5")
            print("업종 판정:", item["genre_status"])
            print("업종점수:", item["genre_score"], "/ 10")
            print("메뉴점수:", item["menu_score"], "/ 5")
            print("메뉴 유사도:", f'{item["menu_similarity"] * 100:.1f}%')
            print("최소주문금액:", item["min_order"])
            print("최소주문금액 유사점수:", item["min_score"], "/ 25")
            print("최소주문금액 차이:", item["min_difference"])
            print("배달비:", item["delivery_fee"])
            print("배달비 유사점수:", item["fee_score"], "/ 25")
            for comparison in item["fee_comparisons"]:
                print(f'  {comparison["type"]}: 전월 {comparison["old_fee"]}원 / 후보 {comparison["new_fee"]}원 / 차이 {comparison["difference"]}원')
            if not item["fee_comparisons"]:
                print("최저 배달비 비교 불가")
            print("리뷰수:", item["review_count"])
            print("리뷰점수:", item["review_score"], "/ 30")
            print("준비중:", item["is_preparing"])
            print("총점:", item["score"], "/ 100")

        # 14. 자동추천 가능 후보 선별
        bakery_terms = ("파리바게뜨", "파리바게트", "뚜레쥬르", "베이커리", "제과점", "빵집")
        reference = " ".join([old_store, str(store.get("category") or ""), str(store.get("item") or ""), old_menu])
        recommendable = []
        for item in candidates:
            if "양식" in reference and any(word in item["store"] for word in bakery_terms):
                continue
            if item["genre_status"] == "불일치 가능":
                if not item["menu_match"] and item["brand_score"] == 0:
                    continue
            recommendable.append(item)
        recommendation = recommendable[0] if recommendable else None
        if recommendation:
            print("\n★ 최종 추천:", recommendation["store"], "|", recommendation["score"], "점")
            return {"status": "REPLACEMENT_CANDIDATES", "candidates": candidates, "recommendation": recommendation, "order_sorted": False}
        last_candidates = candidates or last_candidates
        print("적합한 대상처 없음")
        if step + 1 < len(search_terms):
            print("다음 검색어로 확대:", search_terms[step + 1])
    print("\n★ 자동 추천 가능한 대상처 없음 → 사람확인")
    return {"status": "REPLACEMENT_REVIEW" if last_candidates else "NO_REPLACEMENT_CANDIDATE",
            "reason": "적합한 대상처 확인 필요" if last_candidates else "모든 단계에서 대체 대상처 검색결과 없음",
            "candidates": last_candidates, "recommendation": None, "order_sorted": False}


# --- 8. 신규 대상처 탐색 종료 ---


# ============================================================================
# 9. 주소 비교 및 Excel 입력
# 주소 표준화, 전월 비교, 검토 표시 및 추천 정보 기록.
# ============================================================================

def _review_original_normalize_region(value):
    """비교할 때만 광주·전남의 신구 행정명칭을 통일한다.

    조사표 원본 주소를 수정하지 않는다. 경기도 광주시와 혼동할 수 있는
    '광주', '광주시'는 구 이름이 분명한 경우에만 통합특별시로 해석한다.
    """
    if value is None:
        return None
    text = str(value).strip()

    # 옛 광주광역시의 구 이름이 명확한 축약 표기만 통합특별시로 바꾼다.
    district = re.match(r"^광주(?:시)?(?=\s+(?:동구|서구|남구|북구|광산구)(?:\s|$))", text)
    if district:
        text = "전남광주통합특별시" + text[district.end():]

    region_aliases = {
        "서울특별시": "서울특별시", "서울시": "서울특별시", "서울": "서울특별시",
        "부산광역시": "부산광역시", "부산시": "부산광역시", "부산": "부산광역시",
        "대구광역시": "대구광역시", "대구시": "대구광역시", "대구": "대구광역시",
        "인천광역시": "인천광역시", "인천시": "인천광역시", "인천": "인천광역시",
        "전남광주통합특별시": "전남광주통합특별시",
        "전남광주특별시": "전남광주통합특별시",
        "광주특별시": "전남광주통합특별시",
        "광주광역시": "전남광주통합특별시",
        "광주시": "광주시", "광주": "광주",
        "대전광역시": "대전광역시", "대전시": "대전광역시", "대전": "대전광역시",
        "울산광역시": "울산광역시", "울산시": "울산광역시", "울산": "울산광역시",
        "세종특별자치시": "세종특별자치시", "세종시": "세종특별자치시", "세종": "세종특별자치시",
        "경기도": "경기도", "경기": "경기도",
        "강원특별자치도": "강원특별자치도", "강원도": "강원특별자치도", "강원": "강원특별자치도",
        "충청북도": "충청북도", "충북": "충청북도",
        "충청남도": "충청남도", "충남": "충청남도",
        "전북특별자치도": "전북특별자치도", "전라북도": "전북특별자치도", "전북": "전북특별자치도",
        "전라남도": "전남광주통합특별시", "전남": "전남광주통합특별시",
        "경상북도": "경상북도", "경북": "경상북도",
        "경상남도": "경상남도", "경남": "경상남도",
        "제주특별자치도": "제주특별자치도", "제주도": "제주특별자치도", "제주": "제주특별자치도"
    }
    for alias in sorted(region_aliases, key=len, reverse=True):
        if text.startswith(alias):
            text = region_aliases[alias] + text[len(alias):]
            break
    return text


def clean_address(value):
    if value is None:
        return None
    value = normalize_region_name(value)
    value = re.sub(r"\s+", "", value)
    value = value.replace(",", "")
    return value


def _review_original_address_conflict(old_address, new_address):
    if not old_address or not new_address:
        return False
    old_text = normalize_region_name(old_address)
    new_text = normalize_region_name(new_address)
    for unit in ("동", "층", "호"):
        old_units = set(re.findall(rf"(\d+)\s*{unit}(?![가-힣])", old_text))
        new_units = set(re.findall(rf"(\d+)\s*{unit}(?![가-힣])", new_text))
        if old_units and new_units and old_units != new_units:
            return True
    return False


def _review_original_same_address(old_address, new_address):
    if old_address is None or new_address is None:
        return False
    if has_address_unit_conflict(old_address, new_address):
        return False
    old_text = normalize_region_name(old_address)
    new_text = normalize_region_name(new_address)
    old_text = re.sub(r"\s+", " ", str(old_text).replace(",", " ").strip())
    new_text = re.sub(r"\s+", " ", str(new_text).replace(",", " ").strip())
    if old_text == new_text:
        return True
    old_tokens = old_text.split()
    new_tokens = new_text.split()
    if len(new_tokens) >= len(old_tokens) and new_tokens[:len(old_tokens)] == old_tokens:
        return True
    if len(old_tokens) >= 5 and len(new_tokens) >= 5 and old_tokens[:5] == new_tokens[:5]:
        unit_conflict = False
        for unit in ["동", "층", "호"]:
            old_units = set(re.findall(rf"(\d+)\s*{unit}", old_text))
            new_units = set(re.findall(rf"(\d+)\s*{unit}", new_text))
            if old_units and new_units and old_units != new_units:
                unit_conflict = True
                break
        if not unit_conflict:
            return True
    old = clean_address(old_address)
    new = clean_address(new_address)
    if old is None or new is None:
        return False
    old_simple = re.sub(r"\([^,()]*?(?:동|읍|면|리|가)\)$", "", old)
    new_simple = re.sub(r"\([^,()]*?(?:동|읍|면|리|가)\)$", "", new)
    if old_simple == new_simple:
        return True
    old_base = re.sub(r"\([^()]*\)$", "", old)
    new_base = re.sub(r"\([^()]*\)$", "", new)
    if (old_base != old) != (new_base != new) and old_base == new_base:
        return True
    old_no_gu = re.sub(r"^((?:서울특별시|[가-힣]+광역시|세종특별자치시))[가-힣]+구", r"\1", old, count=1)
    new_no_gu = re.sub(r"^((?:서울특별시|[가-힣]+광역시|세종특별자치시))[가-힣]+구", r"\1", new, count=1)
    if old_no_gu != old and old_no_gu == new:
        return True
    if new_no_gu != new and new_no_gu == old:
        return True
    old_numbers = re.findall(r"\d+(?:-\d+)?", old)
    new_numbers = re.findall(r"\d+(?:-\d+)?", new)
    if old_numbers == new_numbers and (old in new or new in old):
        return True
    return False


def normalize_region_name(value):
    if value is None:
        return None
    text = str(value).strip()
    if text.startswith('전남광주통합특별시'):
        suffix = text[len('전남광주통합특별시'):].strip()
        if re.match(r'^(목포시|여수시|순천시|나주시|광양시|[가-힣]+군)\b', suffix):
            text = '전라남도 ' + suffix
        elif re.match(r'^(동구|서구|남구|북구|광산구)\b', suffix):
            text = '광주광역시 ' + suffix
    text = re.sub(r'([가-힣]+(?:동|로))\s+(\d+가)', r'\1\2', text)
    return _review_original_normalize_region(text)


def review_clean_address(value):
    text = normalize_region_name(value) or ''
    text = re.sub(r'\s+', '', text)
    text = re.sub(r'\(([^()]+)\)$', lambda m: '' if m.group(1) in text[:m.start()] else m.group(0), text)
    return text.replace(',', '')


def has_address_unit_conflict(old_address, new_address):
    if review_clean_address(old_address) == review_clean_address(new_address):
        return False
    if _review_original_address_conflict(old_address, new_address):
        return True
    def main_address(value):
        text = normalize_region_name(value) or ''
        match = re.search(r'([가-힣0-9]+(?:대로|로|길|동\d*가|동|리|읍|면))\s+(산\s*)?(\d+(?:-\d+)?)(?![\d가-힣-])', text)
        if not match:
            return None
        area, mountain, number = match.groups()
        kind = '도로명' if area.endswith(('로', '길')) else '지번'
        return kind, area, bool(mountain), number
    old = main_address(old_address)
    new = main_address(new_address)
    return bool(old and new and old[0] == new[0] and old[1:] != new[1:])


def same_address(old_address, new_address):
    old = review_clean_address(old_address)
    new = review_clean_address(new_address)
    if not old or not new:
        return False
    if old == new:
        return True
    if has_address_unit_conflict(old_address, new_address):
        return False
    return _review_original_same_address(old_address, new_address)


def address_similarity(old_address, new_address):
    old = clean_address(old_address)
    new = clean_address(new_address)
    if old is None or new is None:
        return 0.0
    return SequenceMatcher(None, old, new).ratio()


def is_jibun_address_change(old_address, new_address):
    old_text = str(old_address or "")
    new_text = str(new_address or "")
    pattern = r"([가-힣]+동\d*가|[가-힣]+(?:동|리|읍|면))\s+(\d+(?:-\d+)?)"
    old_match = re.search(pattern, old_text)
    new_match = re.search(pattern, new_text)
    if not old_match or not new_match:
        return False
    old_area, old_lot = old_match.groups()
    new_area, new_lot = new_match.groups()
    return old_area == new_area and old_lot != new_lot


def check_address(old_address, business_address, store_address, target_changed):
    if target_changed:
        new_address = store_address or business_address
        if new_address is None:
            return {"new_address": None, "review": True, "changed": False, "similarity": 0.0, "reason": "신규 대상처 주소 확인 불가"}
        return {"new_address": new_address,
                "review": False,
                "changed": not same_address(old_address, new_address),
                "similarity": address_similarity(old_address, new_address),
                "reason": ""}
    business_same = same_address(old_address, business_address)
    store_same = same_address(old_address, store_address)
    business_sim = address_similarity(old_address, business_address)
    store_sim = address_similarity(old_address, store_address)
    if not business_same and not store_same:
        if not has_address_unit_conflict(old_address, business_address) and is_jibun_address_change(old_address, business_address):
            return {"new_address": business_address,
                    "review": False,
                    "changed": True,
                    "similarity": business_sim,
                    "reason": ""}
        if not has_address_unit_conflict(old_address, store_address) and is_jibun_address_change(old_address, store_address):
            return {"new_address": store_address, "review": False, "changed": True, "similarity": store_sim, "reason": ""}
    if business_same:
        new_address = business_address
    elif store_same:
        new_address = store_address
    elif business_sim >= store_sim:
        new_address = business_address
    else:
        new_address = store_address
    similarity = max(business_sim, store_sim)
    unit_conflict = has_address_unit_conflict(old_address, new_address)
    review = unit_conflict or not (business_same or store_same or similarity >= 0.85)
    if unit_conflict:
        reason = "상세주소 동·층·호 불일치"
    elif not review:
        reason = ""
    elif similarity >= 0.80:
        reason = "동일주소 여부 확인"
    else:
        reason = "주소 불일치 확인"
    return {"new_address": new_address, "review": review, "changed": False, "similarity": similarity, "reason": reason}


def find_address_typo(old_address, new_address):
    old_text = str(old_address or "")
    new_text = str(new_address or "")
    old_tokens = re.findall(r"[가-힣]+(?:동|읍|면|리|가)", old_text)
    new_tokens = re.findall(r"[가-힣]+(?:동|읍|면|리|가)", new_text)
    old_numbers = re.findall(r"\d+(?:-\d+)?", old_text)
    new_numbers = re.findall(r"\d+(?:-\d+)?", new_text)
    if old_numbers != new_numbers:
        return None
    for old_token in old_tokens:
        for new_token in new_tokens:
            if old_token == new_token:
                continue
            if len(old_token) != len(new_token):
                continue
            if old_token[-1] != new_token[-1]:
                continue
            diff_count = sum(a != b for a, b in zip(old_token, new_token))
            if diff_count == 1:
                return {"old": old_token, "new": new_token}
    return None


def delivery_status(old_fee, new_fee, target_changed):
    if target_changed and old_fee != new_fee:
        return "대상처변동"
    if old_fee is None and new_fee is not None:
        return "신규"
    if old_fee is not None and new_fee is None:
        return "탈락"
    return ""


def mark_red(cell):
    font = copy(cell.font)
    font.color = "FFFF0000"
    cell.font = font


def write_replacement_summary(ws, row, result):
    if not result or not result.get('target_changed'):
        return
    replacement = result.get('replacement_result') or {}
    recommendation = replacement.get('recommendation') or {}
    information = result.get('information') or {}
    delivery = result.get('delivery') or {}
    menu_recommendation = result.get('menu_recommendation') or {}
    name = result.get('new_store') or recommendation.get('store')
    if not name:
        return

    # 추천정보 열 찾기, 없으면 새로 생성
    title = '추천 대상처 정보'
    col = next((cell.column for cell in ws[6] if cell.value == title), None)
    if col is None:
        col = ws.max_column + 1
        header = ws.cell(6, col, title)
        header.font = Font(name='맑은 고딕', size=10, bold=True)
        header.fill = PatternFill('solid', fgColor='D9E5F0')
        header.alignment = Alignment(horizontal='center', vertical='center')
        ws.column_dimensions[get_column_letter(col)].width = 65

    def price(value):
        return f'{value:,}원' if isinstance(value, (int, float)) else '미확인'

    def delivery_text(fee_key):
        fee = delivery.get(fee_key)
        if fee is None:
            return '미제공 또는 미확인'
        return f'{price(delivery.get("min_order"))} / {price(fee)}'

    menu = result.get('menu_auto_name') or menu_recommendation.get('menu')
    if not menu and result.get('menu_exists') is True:
        menu = ws[f'L{row}'].value
    reviews = recommendation.get('review_count')
    review_text = f'{reviews:,}개' if isinstance(reviews, (int, float)) else '미확인'

    lines = [
        f'추천 대상처: {name}',
        f'대표자: {information.get("owner") or "미확인"}',
        f'사업자주소: {information.get("address") or "미확인"}',
        f'메뉴: {menu or "미확인"}',
        f'가게배달: {delivery_text("store_fee")}',
        f'알뜰배달: {delivery_text("saver_fee")}',
        f'한집배달: {delivery_text("one_fee")}',
        f'리뷰 수: {review_text}'
    ]
    cell = ws.cell(row, col)
    cell.value = '\n'.join(lines)
    cell.font = Font(name='맑은 고딕', size=9)
    cell.alignment = Alignment(wrap_text=True, vertical='center')
    cell.fill = PatternFill('solid', fgColor='FFF2CC')
    ws.row_dimensions[row].height = max(ws.row_dimensions[row].height or 15, 140)
    print('신규 대상처 추천정보 입력 완료:', name)


def write_review_note(ws, row, result):
    review_types = []
    if result is None:
        review_types.append("기술 실패")
    else:
        status = result.get("status")
        reason = result.get("reason", "")
        if status == "SAME_STORE_REVIEW":
            review_types.append("유사 대상처 확인")
        elif status == "MULTIPLE_MATCH_REVIEW":
            review_types.append("복수 대상처 확인")
        elif (
            result.get("target_changed")
            or status in ["REPLACEMENT_NEEDED", "REPLACEMENT_REVIEW", "REPLACEMENT_SEARCH_FAIL", "NO_REPLACEMENT_CANDIDATE"]):
            review_types.append("신규 대상처 확인")
        if result.get("menu_exists") is False:
            review_types.append("메뉴 확인")
        if result.get("address_review"):
            review_types.append("주소 확인")
        if result.get("review") and not review_types:
            review_types.append("기술 실패")
    review_types = list(dict.fromkeys(review_types))
    review_col = get_column_letter(column_index_from_string(RESULT_COLS["notes"]) + 1)
    ws[f"{review_col}{row}"] = ", ".join(review_types)
    write_replacement_summary(ws, row, result)


def normalize_owner_name(value):
    if value is None:
        return ""
    text = unicodedata.normalize(
        "NFKC",
        str(value)
    ).casefold()
    return "".join(ch for ch in text if ch.isalnum())


def compare_and_write(ws, store, delivery=None, information=None, menu_exists=None, new_store=None, review_types=None):
    row = store["row"]
    review_types = list(review_types or [])

    # 1. 전월값
    old_store = store["store"]
    old_owner = store["owner"]
    old_address = ws[f"K{row}"].value
    prev_store_min = money(ws[f'{PREV_COLS["store_min"]}{row}'].value)
    prev_store_fee = money(ws[f'{PREV_COLS["store_fee"]}{row}'].value)
    prev_saver_min = money(ws[f'{PREV_COLS["saver_min"]}{row}'].value)
    prev_saver_fee = money(ws[f'{PREV_COLS["saver_fee"]}{row}'].value)
    prev_one_min = money(ws[f'{PREV_COLS["one_min"]}{row}'].value)
    prev_one_fee = money(ws[f'{PREV_COLS["one_fee"]}{row}'].value)
    if new_store is None:
        new_store = old_store
    target_changed = old_store != new_store

    # 2. 배달정보
    delivery_ok = delivery is not None
    curr_store_min = None
    curr_store_fee = None
    curr_saver_min = None
    curr_saver_fee = None
    curr_one_min = None
    curr_one_fee = None
    if delivery_ok:
        curr_min = money(delivery.get("min_order"))
        curr_store_fee = money(delivery["store_fee"])
        curr_saver_fee = money(delivery["saver_fee"])
        curr_one_fee = money(delivery["one_fee"])
        curr_store_min = money(delivery.get("store_min", curr_min)) if curr_store_fee is not None else None
        curr_saver_min = money(delivery.get("saver_min", curr_min)) if curr_saver_fee is not None else None
        curr_one_min = money(delivery.get("one_min", curr_min)) if curr_one_fee is not None else None

    # 3. 사업자정보
    information_ok = information is not None
    new_owner = None
    owner_changed = False
    new_address = None
    address_review = False
    address_changed = False
    address_similarity_value = 0.0
    address_review_reason = ""
    if information_ok:
        new_owner = information.get("owner")
        old_owner_clean = unicodedata.normalize("NFKC", str(old_owner or "")).casefold()
        new_owner_clean = unicodedata.normalize("NFKC", str(new_owner or "")).casefold()
        old_owner_clean = "".join(ch for ch in old_owner_clean if ch.isalnum())
        new_owner_clean = "".join(ch for ch in new_owner_clean if ch.isalnum())
        if not new_owner_clean:
            owner_changed = False
        elif not old_owner_clean:
            owner_changed = True
        elif old_owner_clean == new_owner_clean:
            owner_changed = False
        elif old_owner_clean in new_owner_clean or new_owner_clean in old_owner_clean:
            owner_changed = False
        else:
            owner_changed = True
        address_result = check_address(old_address,
                                       information.get("address"),
                                       information.get("store_address"),
                                       target_changed)
        new_address = address_result["new_address"]
        address_review = address_result["review"]
        address_changed = address_result["changed"]
        address_similarity_value = address_result["similarity"]
        address_review_reason = address_result["reason"]
        if address_review:
            review_types.append("주소 확인")

    # 4. 메뉴 확인
    if menu_exists is False:
        review_types.append("메뉴 확인")

    # 5. 대상처 변경
    if target_changed:
        review_types.append("신규 대상처 확인")
    review_types = list(dict.fromkeys(review_types))

    # 6. 배달정보 비교
    min_changed = False
    fee_changed = False
    if delivery_ok:
        min_changed = (
            (prev_store_fee is not None and curr_store_fee is not None and prev_store_min != curr_store_min)
            or (prev_saver_fee is not None and curr_saver_fee is not None and prev_saver_min != curr_saver_min)
            or (prev_one_fee is not None and curr_one_fee is not None and prev_one_min != curr_one_min)
        )
        fee_changed = (
            (prev_store_fee is not None and curr_store_fee is not None and prev_store_fee != curr_store_fee)
            or (prev_saver_fee is not None and curr_saver_fee is not None and prev_saver_fee != curr_saver_fee)
            or (prev_one_fee is not None and curr_one_fee is not None and prev_one_fee != curr_one_fee)
        )
    store_status = ""
    saver_status = ""
    one_status = ""
    if delivery_ok:
        store_status = delivery_status(prev_store_fee, curr_store_fee, target_changed)
        saver_status = delivery_status(prev_saver_fee, curr_saver_fee, target_changed)
        one_status = delivery_status(prev_one_fee, curr_one_fee, target_changed)

    # 7. 변동사항
    comparison_complete = delivery_ok and information_ok and not address_review
    change_type = ""
    if comparison_complete:
        delivery_statuses = (store_status, saver_status, one_status)
        has_new = "신규" in delivery_statuses
        has_removed = "탈락" in delivery_statuses
        if has_new and has_removed:
            change_type = "신규,탈락"
        elif has_new:
            change_type = "신규"
        elif has_removed:
            change_type = "탈락"
        elif fee_changed:
            if address_changed:
                change_type = "주소"
            elif min_changed:
                change_type = "품질규격"
            elif owner_changed:
                change_type = "기타"
            else:
                change_type = "가격"
    notes = []
    if not target_changed:
        if delivery_ok and min_changed:
            notes.append("배달최소주문금액 변경")
        if information_ok and owner_changed:
            notes.append(f"대표자 변경({old_owner or '-'} -> {new_owner or '-'})")
        if information_ok and not address_review and address_changed:
            notes.append("주소 변경")
    note_text = ", ".join(notes)

    # 8. Excel 부분입력
    written_parts = []
    if not target_changed:
        if delivery_ok:
            ws[f'{CURR_COLS["store_min"]}{row}'] = curr_store_min
            ws[f'{CURR_COLS["store_fee"]}{row}'] = curr_store_fee
            ws[f'{CURR_COLS["saver_min"]}{row}'] = curr_saver_min
            ws[f'{CURR_COLS["saver_fee"]}{row}'] = curr_saver_fee
            ws[f'{CURR_COLS["one_min"]}{row}'] = curr_one_min
            ws[f'{CURR_COLS["one_fee"]}{row}'] = curr_one_fee
            ws[f'{RESULT_COLS["store_status"]}{row}'] = store_status
            ws[f'{RESULT_COLS["saver_status"]}{row}'] = saver_status
            ws[f'{RESULT_COLS["one_status"]}{row}'] = one_status
            written_parts.append("배달정보")
            if prev_store_min != curr_store_min:
                mark_red(ws[f'{CURR_COLS["store_min"]}{row}'])
            if prev_store_fee != curr_store_fee:
                mark_red(ws[f'{CURR_COLS["store_fee"]}{row}'])
            if prev_saver_min != curr_saver_min:
                mark_red(ws[f'{CURR_COLS["saver_min"]}{row}'])
            if prev_saver_fee != curr_saver_fee:
                mark_red(ws[f'{CURR_COLS["saver_fee"]}{row}'])
            if prev_one_min != curr_one_min:
                mark_red(ws[f'{CURR_COLS["one_min"]}{row}'])
            if prev_one_fee != curr_one_fee:
                mark_red(ws[f'{CURR_COLS["one_fee"]}{row}'])
        if information_ok:
            if new_owner is not None:
                ws[f"J{row}"] = new_owner
                written_parts.append("대표자")
                if owner_changed:
                    mark_red(ws[f"J{row}"])
            if new_address is not None and not address_review:
                ws[f"K{row}"] = new_address
                written_parts.append("주소")
                if address_changed:
                    mark_red(ws[f"K{row}"])
        if comparison_complete:
            ws[f'{RESULT_COLS["change"]}{row}'] = change_type
            written_parts.append("변동사항")
        ws[f'{RESULT_COLS["notes"]}{row}'] = note_text
    if target_changed:
        print("엑셀 입력 보류: 신규 대상처 확인")
    elif review_types:
        print("엑셀 부분입력 완료:", ", ".join(written_parts) if written_parts else "입력값 없음")
        print("검토 필요:", ", ".join(review_types))
    else:
        print("엑셀 입력 완료")
    print("행:", row)
    if delivery_ok:
        print("가게배달:", curr_store_min, curr_store_fee, store_status)
        print("알뜰배달:", curr_saver_min, curr_saver_fee, saver_status)
        print("한집배달:", curr_one_min, curr_one_fee, one_status)
    print("최소주문금액 변동:", min_changed)
    print("배달비 가격변동:", fee_changed)
    print("변동사항:", change_type)
    print("비고:", note_text)
    if address_review:
        print("사람확인 필요:", address_review_reason)
        print("기존 주소:", old_address)
        print("현재 주소:", new_address)
        print("주소 유사도:", f"{address_similarity_value * 100:.1f}%")
    return {"notes": notes,
            "min_changed": min_changed,
            "fee_changed": fee_changed,
            "change_type": change_type,
            "address_review": address_review,
            "old_address": old_address,
            "new_address": new_address,
            "address_similarity": address_similarity_value,
            "address_review_reason": address_review_reason,
            "review_types": review_types,
            "excel_written_parts": written_parts,
            "comparison_complete": comparison_complete}


# --- 9. 주소 비교 및 Excel 입력 종료 ---


# ============================================================================
# 10. 개별 대상처 기본 조사
# 대상처 진입부터 배달·사업자·메뉴 조사와 결과 반환까지.
# ============================================================================

@_debug_exception("개별대상처조사_예외")
def survey_one(store, ws, allow_replacement=True):
    print("\n===== 조사 시작 =====")
    print("행:", store["row"])
    print("대상처:", store["store"])
    old_store = store["store"]
    new_store = old_store
    target_changed = False
    replacement_result = None
    searched_by_menu = False

    # 1. 기존 대상처 검색
    open_result = open_store(old_store, store["item"], expand_more=not allow_replacement)
    open_status = open_result["status"]
    store_name_typo = open_result.get("name_typo", False)
    store_name_excel = open_result.get("searched_name") or old_store
    store_name_baemin = open_result.get("selected")

    # 2. 기존 대상처 미발견 및 대체 탐색
    if open_status == "REPLACEMENT_NEEDED":
        if not allow_replacement:
            return {"status": "REPLACEMENT_NEEDED", "review": True, "row": store["row"], "store": old_store, "reason": "신규 대상처 확인", "candidates": []}
        print("기존 대상처 없음 → 현재 검색 화면에서 신규 대상처 탐색")
        replacement_result = find_replacement_candidates(store, ws)
        recommendation = replacement_result.get("recommendation")
        if recommendation is None:
            print("신규 대상처 추천 실패")
            return {"status": replacement_result.get("status", "REPLACEMENT_SEARCH_FAIL"), "review": True, "row": store["row"], "store": old_store, "reason": replacement_result.get("reason", "신규 대상처 추천 실패"), "candidates": replacement_result.get("candidates", [])}
        new_store = recommendation["store"]
        print("★ 신규 대상처 추천:", new_store, "| 점수:", recommendation["score"])
        new_open_result = open_store(new_store, store["item"], preferred_bounds=recommendation.get("bounds"))
        if new_open_result["status"] != "FOUND":
            return {"status": new_open_result["status"], "review": True, "row": store["row"], "store": old_store, "reason": "추천 신규 대상처 진입 실패: " + new_open_result["reason"], "candidates": new_open_result.get("candidates", [])}
        searched_by_menu = True
        new_store = new_open_result.get("selected") or new_store
        old_store_clean = re.sub(r"\s+", "", str(old_store)).lower()
        new_store_clean = re.sub(r"\s+", "", str(new_store)).lower()
        if old_store_clean == new_store_clean:
            target_changed = False
            replacement_result = None
            store_name_baemin = new_store
            print("메뉴 검색을 통해 기존 대상처 재발견:", new_store)
            print("기존 대상처 조사로 전환 → 사업자정보 및 주소 비교 진행")
        else:
            target_changed = True
            print("대상처 변경:", old_store, "→", new_store)

    # 3. 사람 확인 및 기술 오류 분기
    elif open_status != "FOUND":
        print("조사 보류:", open_result["reason"])
        return {"status": open_status, "review": True, "row": store["row"], "store": old_store, "reason": open_result["reason"], "candidates": open_result.get("candidates", [])}

    # 4. 배달정보
    delivery = get_delivery()
    if delivery is None:
        print("배달정보 수집 실패")
        capture_failure(d, "배달정보", "배달정보 수집 결과 없음", {"row": store["row"], "store_name": old_store})
        return {"status": "PARTIAL_REVIEW", "review": True, "row": store["row"], "store": old_store, "reason": "배달정보 확인", "review_types": ["배달정보 확인"], "store_name_typo": store_name_typo, "store_name_excel": store_name_excel, "store_name_baemin": store_name_baemin, "candidates": []}
    if delivery["store_fee"] is None and delivery["saver_fee"] is None and delivery["one_fee"] is None:
        print("조사 보류: 배달비 3종 모두 확인 불가")
        capture_failure(d, "배달정보", "배달비 3종 모두 확인 불가", {"row": store["row"], "store_name": old_store})
        return {"status": "PARTIAL_REVIEW", "review": True, "row": store["row"], "store": old_store, "reason": "배달정보 확인", "review_types": ["배달정보 확인"], "store_name_typo": store_name_typo, "store_name_excel": store_name_excel, "store_name_baemin": store_name_baemin, "candidates": []}

    # 5. 사업자정보
    information = get_information()
    if information is None:
        print("사업자정보 수집 실패")
        compare_result = compare_and_write(ws, store, delivery, None, None, new_store, ["사업자정보 확인"])
        return {"status": "PARTIAL_REVIEW", "review": True, "row": store["row"], "store": old_store, "target_changed": target_changed, "old_store": old_store, "new_store": new_store, "delivery": delivery, "information": None, "menu_exists": None, "reason": "사업자정보 확인", "review_types": compare_result["review_types"], "excel_written_parts": compare_result["excel_written_parts"], "store_name_typo": store_name_typo, "store_name_excel": store_name_excel, "store_name_baemin": store_name_baemin, "candidates": []}
    d.press("back")
    time.sleep(0.5)

    # 6. 기존 메뉴 확인
    menu_exists = None
    searched_menu_candidates = []
    if searched_by_menu:
        print("메뉴명으로 검색한 결과 → 검색한 메뉴 우선 확인")
        menu_exists, searched_menu_candidates = get_searched_menu_candidates(store["menu"])
    else:
        print("대상처명으로 검색한 결과 → 기존 메뉴 직접 검색 진행")
    if menu_exists is not None:
        print("검색한 메뉴 직접 확인 완료 → 돋보기 검색 생략")
    else:
        if open_menu_search(new_store):
            menu_exists, searched_menu_candidates = search_menu(store["menu"], store["item"])
            d.press("back")
            time.sleep(0.5)
        else:
            print("메뉴 검색창 진입 실패 → 메뉴 확인 필요")
            menu_exists = None
            searched_menu_candidates = []

    # 7. 기존 메뉴 없으면 후보 추천
    menu_auto_match = False
    menu_auto_name = None
    menu_auto_similarity = 0.0
    menu_candidates = []
    menu_recommendation = None
    if menu_exists is False:
        popular_candidates, _ = get_popular_menu_candidates(store["menu"])
        combined_candidates = {}
        # 사전 기반 검색 후보 수집
        for item in searched_menu_candidates:
            candidate = item.copy()
            candidate.setdefault("source", "사전 기반 검색")
            key = clean_menu_text(candidate["menu"])
            if key:
                combined_candidates[key] = candidate
        # 인기메뉴 후보 통합 및 중복 제거
        for item in popular_candidates:
            candidate = item.copy()
            candidate.setdefault("source", "인기메뉴")
            key = clean_menu_text(candidate["menu"])
            if not key:
                continue
            if key not in combined_candidates:
                combined_candidates[key] = candidate
            elif candidate["similarity"] > combined_candidates[key]["similarity"]:
                combined_candidates[key] = candidate
        # 동일 대표 메뉴 우선, 동일 계열 우선, 유사도 내림차순 정렬
        menu_candidates = sorted(combined_candidates.values(), key=lambda x: (same_menu_representative(store["menu"], x["menu"]), bool(x.get("same_family")), x["similarity"]), reverse=True)[:5]
        for rank, item in enumerate(menu_candidates, 1):
            item["rank"] = rank
        menu_recommendation = None
        if menu_candidates and (menu_candidates[0]["similarity"] > 0 or same_menu_representative(store["menu"], menu_candidates[0]["menu"])):
            menu_recommendation = menu_candidates[0]
        print("사전 기반 검색 후보:", len(searched_menu_candidates), "개")
        print("인기메뉴 후보:", len(popular_candidates), "개")
        print("통합 대체 메뉴 후보:")
        for item in menu_candidates:
            print(f'{item["rank"]}위:', item["menu"], "| 유사도:", f'{item["similarity"] * 100:.1f}%', "| 동일 계열:", "O" if item.get("same_family") else "미확인", "| 출처:", item.get("source", "미확인"))
        if menu_recommendation:
            print("★ 대체 추천:", menu_recommendation["menu"], "| 유사도:", f'{menu_recommendation["similarity"] * 100:.1f}%', "| 동일 계열:", "O" if menu_recommendation.get("same_family") else "미확인")
        else:
            print("★ 대체 추천 없음")
        if menu_recommendation and review_menu_auto_match(store["menu"], menu_recommendation["menu"], menu_recommendation["similarity"]):
            menu_auto_match = True
            menu_auto_name = menu_recommendation["menu"]
            menu_auto_similarity = menu_recommendation["similarity"]
            menu_exists = True
            print("※ 메뉴명 표기 차이 자동통과")
            print("기존:", store["menu"])
            print("현재:", menu_auto_name)
            print("유사도:", f"{menu_auto_similarity * 100:.1f}%")

    # 8. 엑셀 비교 / 입력
    if menu_exists is None:
        compare_result = compare_and_write(ws, store, delivery, information, menu_exists, new_store, ["메뉴 확인"])
    else:
        compare_result = compare_and_write(ws, store, delivery, information, menu_exists, new_store)

    # 9. 주소 표기 비교
    address_auto_match = False
    if not target_changed and not compare_result["address_review"]:
        old_address_text = str(compare_result.get("old_address") or "").strip()
        new_address_text = str(compare_result.get("new_address") or "").strip()
        if old_address_text and new_address_text and old_address_text != new_address_text:
            address_auto_match = True
            print("※ 주소 표기 차이 자동통과")
            print("기존:", old_address_text)
            print("현재:", new_address_text)
            print("유사도:", f'{compare_result.get("address_similarity", 0.0) * 100:.1f}%')

    # 10. 결과
    result = {"status": "PARTIAL_REVIEW" if menu_exists is None else "FOUND",
              "review": True if menu_exists is None else bool(compare_result["review_types"]),
              "row": store["row"],
              "store": old_store,
              "target_changed": target_changed,
              "old_store": old_store,
              "new_store": new_store,
              "replacement_result": replacement_result,
              "delivery": delivery,
              "menu_exists": menu_exists,
              "menu_candidates": menu_candidates,
              "menu_recommendation": menu_recommendation,
              "menu_auto_match": menu_auto_match,
              "menu_auto_name": menu_auto_name,
              "menu_auto_similarity": menu_auto_similarity,
              "store_name_typo": store_name_typo,
              "store_name_excel": store_name_excel,
              "store_name_baemin": store_name_baemin,
              "address_auto_match": address_auto_match,
              "information": information,
              "notes": compare_result["notes"],
              "address_review": compare_result["address_review"],
              "old_address": compare_result["old_address"],
              "new_address": compare_result["new_address"],
              "address_similarity": compare_result["address_similarity"],
              "address_review_reason": compare_result["address_review_reason"],
              "review_types": compare_result["review_types"],
              "excel_written_parts": compare_result["excel_written_parts"],
              "comparison_complete": compare_result["comparison_complete"]}
    print("===== 조사 완료 =====")
    return result


# --- 10. 개별 대상처 기본 조사 종료 ---


# ============================================================================
# 11. 추가 조사 공통 설정 및 후보 수집
# 검토 유형, 검색결과 전체 수집, 중복 제거 및 후보 위치 복구.
# ============================================================================

_BASIC_TYPES = ('기술 실패', '메뉴 확인', '주소 확인', '배달정보 확인', '사업자정보 확인')
_CANDIDATE_TYPES = ('복수 대상처 확인', '중복 대상처 확인', '유사 대상처 확인')
_CONFIRMED = ('AUTO_CONFIRMED', 'AUTO_CONFIRMED_COMPOSITE')
_REVIEW_STAGE1_TYPES = {'store': ('store_fee', 'store_min'), 'saver': ('saver_fee', 'saver_min'), 'one': ('one_fee', 'one_min')}


def _batch_review_parts(value):
    return list(dict.fromkeys(part.strip() for part in re.split(r'[,;|\n]+', str(value or '')) if part.strip()))


def review_stage1_store_key(value):
    return re.sub(r'[^가-힣a-z0-9]', '', clean_result_name(value or '').casefold())


def review_stage1_search_terms(store_name):
    name = str(store_name or '').strip()
    return [name] if name else []


def review_stage1_open_search(term):
    def get_search_box():
        box = d(className='android.widget.EditText')
        if box.exists:
            return box
        root = ET.fromstring(d.dump_hierarchy())
        _, height = d.window_size()
        for node in root.iter():
            bounds = get_bounds(node)
            values = (node.attrib.get('text', ''), node.attrib.get('content-desc', ''))
            if bounds and bounds[1] < height*0.22 and any(clean_menu_text(value) == clean_menu_text(term) for value in values):
                x1, y1, x2, y2 = bounds
                d.click((x1+x2)//2, (y1+y2)//2)
                if box.wait(timeout=2):
                    return box
                break
        search = d.xpath('//*[@clickable="true" and (contains(@text,"검색") or contains(@content-desc,"검색"))]')
        if search.wait(timeout=2):
            search.click()
            if box.wait(timeout=2):
                return box
        return None

    box = get_search_box()
    if box is not None:
        print('현재 검색 화면에서 대상처 재검색')
    else:
        print('현재 검색창 접근 실패 → 홈 복귀 후 재검색')
        if not go_home():
            raise RuntimeError('배민 홈 복귀 실패')
        box = get_search_box()
    if box is None:
        raise RuntimeError('대상처 검색 입력창 못 찾음')
    box.set_text(term)
    time.sleep(0.5)
    d.press('enter')
    time.sleep(0.8)


def review_stage1_cards(target_name):
    target = review_stage1_store_key(target_name)
    if not target:
        raise ValueError('대상처명 없음')
    root = ET.fromstring(d.dump_hierarchy())
    width, height = d.window_size()
    end = height + 1
    more = []
    for node in root.iter():
        value = (node.attrib.get('text') or node.attrib.get('content-desc') or '').strip()
        bounds = get_bounds(node)
        if not value or not bounds:
            continue
        if '검색결과더보기' in re.sub(r'\s+', '', value):
            more.append(bounds)
        if bounds[1] > 250 and bounds[0] == 0 and bounds[2] >= width * 0.9 and (value == '픽업' or '픽업 이런 가게는 어때요?' in value):
            end = min(end, bounds[1])
    cards, ignored, seen = [], [], set()
    for node in root.iter():
        value = (node.attrib.get('text') or node.attrib.get('content-desc') or '').strip()
        bounds = get_bounds(node)
        if not value or not bounds:
            continue
        x1, y1, x2, y2 = bounds
        if not (300 < y1 < end and 0 < x1 <= 100 and x2 <= width * 0.55 and 80 <= x2 - x1 and y2 - y1 > 100):
            continue
        name = clean_result_name(value)
        if not name or '검색결과더보기' in re.sub(r'\s+', '', name):
            continue
        if review_stage1_store_key(name) != target:
            ignored.append(name)
            continue
        key = (name, tuple(bounds))
        if key not in seen:
            seen.add(key)
            cards.append({'name': name, 'raw_name': value, 'bounds': list(bounds)})
    cards.sort(key=lambda c: (c['bounds'][1], c['bounds'][0]))
    return {'cards': cards, 'more_bounds': more, 'ignored_nonmatching': list(dict.fromkeys(ignored))}


def review_stage1_expand_more(target_name, limit=5):
    width, height = d.window_size()
    for attempt in range(limit):
        root = ET.fromstring(d.dump_hierarchy())
        for node in root.iter():
            value = node.attrib.get('text', '') + node.attrib.get('content-desc', '')
            bounds = get_bounds(node)
            if bounds and '검색결과더보기' in re.sub(r'\s+', '', value):
                d.click((bounds[0]+bounds[2])//2, (bounds[1]+bounds[3])//2)
                time.sleep(0.5)
                return 1, True
        if attempt < limit-1:
            d.swipe(width//2, int(height*0.75), width//2, int(height*0.35), duration=0.3)
            time.sleep(0.5)
    return 0, False


def review_stage1_scan(store, max_pages=6, max_cards=20):
    target = str(store.get('store') or '').strip()
    if not target:
        return {'candidates': [], 'complete': False, 'reasons': ['대상처명 없음']}
    review_stage1_open_search(target)
    # 배달 탭 선택
    root = ET.fromstring(d.dump_hierarchy())

    for node in root.iter():
        value = (node.attrib.get('text') or node.attrib.get('content-desc') or '').strip()
        bounds = get_bounds(node)

        if bounds and re.fullmatch(r'배달\s*\d*', value) and bounds[1] < 250:
            d.click(
                (bounds[0] + bounds[2]) // 2,
                (bounds[1] + bounds[3]) // 2
            )
            time.sleep(0.5)
            print('배달 탭 선택 완료')
            break
    else:
        raise RuntimeError('배달 탭 확인 실패')
    more_count, more_ok = review_stage1_expand_more(target)
    reasons, candidates = ([] if more_ok else ['검색결과 더보기 확인 실패']), []
    previous = None
    end_checked = False
    width, height = d.window_size()
    for page in range(max_pages):
        screen = review_stage1_cards(target)
        cards = screen['cards']
        signature = [(c['name'], list(c['bounds'])) for c in cards]
        if previous is not None and cards and previous and signature == previous:
            end_checked = True
            break
        if previous is not None and cards and previous:
            reasons.append('스크롤 후 동일 상호가 반복되어 후보 중복 여부 확인 필요')
            break
        for i, card in enumerate(cards):
            if len(candidates) >= max_cards:
                reasons.append('후보 상한 초과')
                break
            candidates.append({'query': target, 'page': page, 'position': i, 'name': card['name'], 'raw_name': card['raw_name'], 'bounds_snapshot': card['bounds'], 'target_store': target, 'matched_count': len(cards), 'matched_signature': signature})
        if len(candidates) >= max_cards:
            break
        if screen['more_bounds']:
            reasons.append('추가 더보기 미확인')
            break
        before = d.dump_hierarchy()
        d.swipe(int(width*0.60), int(height*0.76), int(width*0.60), int(height*0.34), 0.45)
        time.sleep(0.5)
        after = d.dump_hierarchy()
        if before == after:
            end_checked = True
            break
        previous = signature
    if not end_checked:
        reasons.append('검색결과 끝까지 확인하지 못함')
    if not candidates:
        reasons.append('동일 상호 후보 없음')
    print(f'동일 상호 후보: {len(candidates)}개 / 더보기 클릭: {more_count}회 / 전체 확인: {not reasons}')
    for i, card in enumerate(candidates, 1):
        print(f'  {i}. {card["name"]} / 화면 {card["page"]+1} / 위치 {card["bounds_snapshot"]}')
    return {'candidates': candidates, 'complete': not reasons, 'reasons': list(dict.fromkeys(reasons)), 'search_terms': [target], 'more_clicked': more_count}


def review_stage1_expanded_cards(target):
    root = ET.fromstring(d.dump_hierarchy())
    width, height = d.window_size()
    nodes = []
    for node in root.iter():
        raw = (node.attrib.get('text') or node.attrib.get('content-desc') or '').strip()
        bounds = get_bounds(node)
        if raw and bounds:
            nodes.append((raw, bounds))
    cards = []
    seen = set()
    for raw, bounds in nodes:
        x1, y1, x2, y2 = bounds
        if not (0 < x1 <= width * 0.13 and x2 <= width * 0.55 and y1 >= 70 and y2 <= height):
            continue
        if x2-x1 < width * 0.10 or y2-y1 <= 100 or y2-y1 > height * 0.45:
            continue
        name = clean_result_name(raw)
        if not name or any(word in name for word in ('검색결과 더보기', '페이지 중', '배너', '장바구니')):
            continue
        key = (name, tuple(bounds))
        if key in seen:
            continue
        seen.add(key)
        details = []
        for value, rect in nodes:
            ax1, ay1, ax2, ay2 = rect
            if ax1 >= x2-5 and y1 <= ay1 < y2:
                value = re.sub(r'약\s*\d+\s*분', '', value).strip()
                if value and value not in details and value != '광고':
                    details.append(value)
        identity = (review_stage1_store_key(name), tuple(details))
        cards.append({'name': name, 'raw_name': raw, 'bounds': list(bounds), 'identity': identity})
    return sorted(cards, key=lambda x: x['bounds'][1])


def review_stage1_result_signature(cards):
    return [card['identity'] for card in cards]


def review_stage1_collect(store, max_pages=15, max_cards=50):
    target = str(store.get('store') or '').strip()
    globals().pop('_review_stage1_screen', None)
    review_stage1_open_search(target)
    delivery_count = None
    tab_found = False
    for _ in range(5):
        root = ET.fromstring(d.dump_hierarchy())
        nodes = list(root.iter())
        for node in nodes:
            for value in (node.attrib.get('text', ''), node.attrib.get('content-desc', '')):
                match = re.fullmatch(r'배달\s*(\d+)', value.strip())
                if match:
                    delivery_count = int(match.group(1))
        for node in nodes:
            value = node.attrib.get('text', '').strip()
            desc = node.attrib.get('content-desc', '').strip()
            if desc == '배달 탭' or re.fullmatch(r'배달\s*\d+\+?', value):
                bounds = get_bounds(node)
                if bounds:
                    if node.attrib.get('selected') != 'true':
                        x1, y1, x2, y2 = bounds
                        d.click((x1+x2)//2, (y1+y2)//2)
                        time.sleep(0.5)
                    tab_found = True
                    break
        if tab_found:
            break
        time.sleep(0.3)
    if not tab_found:
        raise RuntimeError('배달 탭 확인 실패')
    if delivery_count == 0:
        raise RuntimeError('배달 검색결과 0건')
    print('배달 검색결과:', delivery_count, flush=True)
    width, height = d.window_size()
    candidates, snapshots, reasons = [], [], []
    complete = False
    previous = []
    seen_identities = set()

    # 카드 식별정보 정규화
    def normalize_identity(card):
        name, details = card['identity']
        normalized_details = []
        for value in details:
            value = re.sub(r'약\s*\d+\s*분', '', str(value))
            value = re.sub(r'\s+', '', value).strip()
            if value:
                normalized_details.append(value)
        return name, tuple(sorted(set(normalized_details)))

    # 검색결과 후보 수집
    for page in range(max_pages):
        cards = []
        for _ in range(3):
            cards = review_stage1_expanded_cards(target)
            if cards:
                break
            time.sleep(0.3)
        if not cards:
            reasons.append('가게 후보 인식 실패')
            break
        signature = review_stage1_result_signature(cards)
        normalized_signature = [normalize_identity(card) for card in cards]
        if page and normalized_signature == previous:
            complete = delivery_count is None or len(candidates) == delivery_count
            break
        overlap = 0
        if previous:
            for size in range(min(len(previous), len(normalized_signature)), 0, -1):
                if previous[-size:] == normalized_signature[:size]:
                    overlap = size
                    break
            if overlap == 0:
                reasons.append('스크롤 전후 후보 연결 확인 실패')
                break
        snapshot_index = len(snapshots)
        snapshots.append(signature)
        added_count = 0
        duplicate_count = 0
        for position in range(overlap, len(cards)):
            card = cards[position]
            identity = normalize_identity(card)
            # 상호명과 상세정보가 모두 동일한 반복 카드 확인
            if identity[1] and identity in seen_identities:
                same_screen_count = normalized_signature.count(identity)
                if same_screen_count == 1:
                    print(f'중복 수집 후보 발견: {card["name"]}', flush=True)
                    duplicate_count += 1
                    continue
            candidates.append({'query': target, 'page': snapshot_index, 'position': position, 'name': card['name'], 'raw_name': card['raw_name'], 'bounds_snapshot': card['bounds'], 'identity': card['identity'], 'target_store': target})
            seen_identities.add(identity)
            added_count += 1
        print(f'화면 {page+1}: 신규 후보 {added_count}개 / 중복 제외 {duplicate_count}개 / 누적 {len(candidates)}개', flush=True)
        if delivery_count is not None and len(candidates) == delivery_count:
            complete = True
            break
        if delivery_count is not None and len(candidates) > delivery_count:
            reasons.append('검색결과보다 많은 후보 인식')
            break
        if len(candidates) >= max_cards:
            reasons.append('후보 수집 상한 도달')
            break
        previous = normalized_signature
        d.swipe(width//2, int(height*0.76), width//2, int(height*0.49), duration=0.3)
        time.sleep(0.4)
    if not complete:
        reasons.append(f'전체 후보 확인 실패: 검색 {delivery_count}개 / 수집 {len(candidates)}개')
    globals()['_review_stage1_screen'] = {'target': target, 'snapshots': snapshots, 'pages': len(snapshots), 'candidates': candidates}
    print('최종 수집 후보:', len(candidates), '개', flush=True)
    for i, candidate in enumerate(candidates, 1):
        print(f'{i}. {candidate["name"]}', flush=True)
    return {'candidates': candidates, 'complete': complete and not reasons, 'reasons': reasons, 'search_terms': [target], 'more_clicked': 0}


def review_stage1_collect_current(store):
    target = str(store.get('store') or '').strip()
    width, height = d.window_size()
    root = ET.fromstring(d.dump_hierarchy())
    delivery_count = None
    delivery_node = None

    for node in root.iter():
        text = node.attrib.get('text', '').strip()
        desc = node.attrib.get('content-desc', '').strip()
        match = re.fullmatch(r'배달\s*(\d+)', text)
        if match:
            delivery_count = int(match.group(1))
        if desc == '배달 탭' or match:
            if get_bounds(node):
                delivery_node = node

    delivery_selected = any(
        node.attrib.get('content-desc', '').strip() == '배달 탭'
        and node.attrib.get('selected') == 'true'
        for node in root.iter()
    )
    cards = review_stage1_expanded_cards(target)
    if delivery_count is not None and len(cards) == delivery_count and cards:
        print('현재 검색결과 화면 그대로 사용')
    else:
        if delivery_node is not None and not delivery_selected:
            x1, y1, x2, y2 = get_bounds(delivery_node)
            d.click((x1+x2)//2, (y1+y2)//2)
            time.sleep(0.5)
            print('배달 목록에서 후보 확인')
        elif delivery_selected:
            print('현재 배달 탭 유지')

        for attempt in range(3):
            cards = review_stage1_expanded_cards(target)
            if cards:
                break
            time.sleep(0.3)

    candidates = []
    for position, card in enumerate(cards):
        candidates.append({
            'query': target,
            'page': 0,
            'position': position,
            'name': card['name'],
            'raw_name': card['raw_name'],
            'bounds_snapshot': card['bounds'],
            'identity': card.get('identity'),
            'target_store': target
        })

    complete = bool(candidates) and delivery_count is not None and len(candidates) == delivery_count
    globals()['_review_stage1_screen'] = {
        'target': target,
        'snapshots': [review_stage1_result_signature(cards)],
        'pages': 1,
        'candidates': candidates
    }
    print('현재 화면 후보:', len(candidates), '개')

    return {
        'candidates': candidates,
        'complete': complete,
        'reasons': [] if complete else ['현재 화면에서 전체 후보 확인 불가'],
        'search_terms': [target],
        'more_clicked': 0
    }


def review_stage1_on_results():
    state = globals().get('_review_stage1_screen')
    if not state:
        return False
    xml = d.dump_hierarchy()
    if '최소주문' in xml and '가게정보' in xml and '검색결과' not in xml:
        return False
    return bool(review_stage1_expanded_cards(state['target']))


def review_stage1_return_to_results():
    for _ in range(4):
        if review_stage1_on_results():
            print('더보기 검색결과 화면 복귀')
            return True
        d.press('back')
        time.sleep(0.5)
    raise RuntimeError('더보기 검색결과 복귀 실패: 홈 이동·재검색 없이 중단')


def review_stage1_open_candidate(candidate):
    state = globals().get('_review_stage1_screen')
    if not state:
        raise RuntimeError('검색결과 후보 상태 없음')
    if not review_stage1_on_results():
        raise RuntimeError('검색결과 화면 확인 실패')
    expected = state['snapshots'][candidate['page']]
    cards = review_stage1_expanded_cards(state['target'])
    width, height = d.window_size()

    # 후보 위치 확인
    def find_candidate(cards):
        i = candidate['position']
        if review_stage1_result_signature(cards) == expected and i < len(cards):
            if cards[i]['identity'] == candidate['identity']:
                return cards[i]
        matches = [card for card in cards if card['identity'] == candidate['identity']]
        total_matches = [item for item in state['candidates'] if item['identity'] == candidate['identity']]
        if len(matches) == 1 and len(total_matches) == 1:
            return matches[0]
        return None

    # 현재 화면에서 우선 탐색
    selected = find_candidate(cards)
    if selected is None:
        print('현재 화면에서 후보 위치 재탐색:', candidate['name'], flush=True)
        for _ in range(state['pages'] + 1):
            before = review_stage1_result_signature(cards)
            d.swipe(width//2, int(height*0.49), width//2, int(height*0.76), duration=0.3)
            time.sleep(0.4)
            cards = review_stage1_expanded_cards(state['target'])
            selected = find_candidate(cards)
            if selected is not None:
                break
            if review_stage1_result_signature(cards) == before:
                break

    # 상단부터 하단 방향으로 재탐색
    if selected is None:
        for _ in range(state['pages'] + 2):
            before = review_stage1_result_signature(cards)
            d.swipe(width//2, int(height*0.76), width//2, int(height*0.49), duration=0.3)
            time.sleep(0.4)
            cards = review_stage1_expanded_cards(state['target'])
            selected = find_candidate(cards)
            if selected is not None:
                break
            if review_stage1_result_signature(cards) == before:
                break

    if selected is None:
        raise RuntimeError('후보 위치 확인 실패: 조사 보류')
    x1, y1, x2, y2 = selected['bounds']
    print('후보 상세 진입:', selected['name'], flush=True)
    d.click((x1+x2)//2, (y1+y2)//2)
    for _ in range(10):
        xml = d.dump_hierarchy()
        if '함께주문' in xml or ('가게정보' in xml and '최소주문' in xml):
            return True
        time.sleep(0.2)
    raise RuntimeError('가게 상세 진입 실패')


# --- 11. 추가 조사 공통 설정 및 후보 수집 종료 ---


# ============================================================================
# 12. 후보 상세조사 및 자동 판정
# 후보별 사업자·메뉴·배달정보 확인 및 배달유형별 확정.
# ============================================================================

def _review_original_inspect_candidate(store, candidate):
    record = {'candidate': candidate.copy(), 'status': 'TECHNICAL_FAIL', 'delivery': None, 'information': None, 'menu_exists': None, 'menu_auto_name': None, 'menu_auto_similarity': None, 'menu_candidates': [], 'errors': []}
    opened = False
    try:
        review_stage1_open_candidate(candidate)
        opened = True
    except Exception as exc:
        record['errors'].append(f'상세 진입: {type(exc).__name__}: {exc}')
    if opened:
        try:
            delivery = get_delivery()
            record['delivery'] = delivery
            if not isinstance(delivery, dict) or not any(delivery.get(k) is not None for k in ('store_fee', 'saver_fee', 'one_fee')):
                record['errors'].append('배달비 3종 모두 확인 불가')
            if not isinstance(delivery, dict) or delivery.get('min_order') is None:
                record['errors'].append('최소주문금액 확인 불가')
        except Exception as exc:
            record['errors'].append(f'배달정보: {type(exc).__name__}: {exc}')
        try:
            information = get_information()
            record['information'] = information
            if not isinstance(information, dict) or not information.get('address'):
                record['errors'].append('사업자주소 확인 불가')
        except Exception as exc:
            record['errors'].append(f'사업자정보: {type(exc).__name__}: {exc}')
        finally:
            try:
                d.press('back')
                time.sleep(0.5)
            except Exception:
                record['errors'].append('가게정보 화면 복귀 실패')
        try:
            if not open_menu_search(candidate['name']):
                record['errors'].append('메뉴 검색창 진입 실패')
            else:
                found, searched_candidates = search_menu(store.get('menu') or '', store.get('item'))
                record['menu_exists'] = found
                d.press('back')
                time.sleep(0.5)
                if found is None:
                    record['errors'].append('메뉴 검색 실패')
                elif found is False:
                    if searched_candidates:
                        choices = searched_candidates
                        recommendation = max(choices, key=lambda x: x['similarity'])
                    else:
                        choices, recommendation = get_popular_menu_candidates(store.get('menu') or '')
                    record['menu_candidates'] = choices
                    if recommendation:
                        record['menu_auto_name'] = recommendation.get('menu')
                        record['menu_auto_similarity'] = recommendation.get('similarity')
        except Exception as exc:
            record['errors'].append(f'메뉴확인: {type(exc).__name__}: {exc}')
    try:
        review_stage1_return_to_results()
    except Exception as exc:
        record['errors'].append(f'검색 결과 복귀: {type(exc).__name__}: {exc}')
    record['status'] = 'INSPECTED' if opened and not record['errors'] and record['menu_exists'] is not None else ('PARTIAL_REVIEW' if opened else 'TECHNICAL_FAIL')
    return record


def review_stage1_inspect_candidate(store, candidate):
    buffer = StringIO()
    with redirect_stdout(buffer):
        record = _review_original_inspect_candidate(store, candidate)
    detail = buffer.getvalue()
    print(detail, end='', flush=True)
    matches = re.findall(r'^기존 메뉴 있음:\s*(.+)$', detail, re.M)
    matched_menu = matches[-1].strip() if matches else None
    record['matched_menu_name'] = matched_menu
    if matched_menu and not review_menu_spec_match(store['menu'], matched_menu):
        record['menu_exists'] = False
        record['menu_auto_similarity'] = 0
        record['menu_auto_name'] = None
        print('메뉴 규격 불일치:', store['menu'], '→', matched_menu, flush=True)
    if record.get('menu_exists') is False:
        valid = [item for item in record.get('menu_candidates', []) if review_menu_spec_match(store['menu'], item.get('menu'))]
        best = max(valid, key=lambda item: (same_menu_representative(store['menu'], item.get('menu')), item.get('similarity', 0)), default=None)
        if best:
            record['menu_auto_name'] = best['menu']
            record['menu_auto_similarity'] = best['similarity']
        elif not review_menu_spec_match(store['menu'], record.get('menu_auto_name')):
            record['menu_auto_name'] = None
            record['menu_auto_similarity'] = 0
        similarity = record.get('menu_auto_similarity') or 0
        print('유사 메뉴:', record.get('menu_auto_name'), '| 유사도:', f'{similarity:.1%}', flush=True)
    return record


def review_stage1_judge(store, collection, observations, previous_delivery=None):
    previous_delivery = previous_delivery or {}
    result = {'status': 'HUMAN_REVIEW', 'reason': '', 'selected': None, 'selected_by_type': {}, 'delivery_by_type': {}, 'candidates': observations, 'previous_delivery': previous_delivery}
    if not collection.get('complete') or not collection.get('candidates'):
        result.update(status='TECHNICAL_FAIL', reason='후보 수집 실패: ' + ', '.join(collection.get('reasons') or []))
        return result
    if len(observations) != len(collection['candidates']) or any(obs.get('status') != 'INSPECTED' for obs in observations):
        result.update(status='TECHNICAL_FAIL', reason='후보 상세조사 미완료')
        return result
    eligible = []
    target_key = review_stage1_store_key(store['store'])
    for obs in observations:
        info = obs.get('information') or {}
        name = obs['candidate']['name']
        old_owner = normalize_owner_name(store.get('owner'))
        new_owner = normalize_owner_name(info.get('owner'))
        owner_ok = bool(old_owner and new_owner and old_owner == new_owner)
        old_address = store.get('business_address')
        business_address = info.get('address')
        store_address = info.get('store_address')

        business_ok = bool(old_address and business_address and same_address(old_address, business_address))
        store_ok = bool(old_address and store_address and same_address(old_address, store_address))
        address_ok = business_ok or store_ok

        print(f'주소 판정 [{name}] 사업자주소={business_ok} / 가게주소={store_ok} → {address_ok}', flush=True)
        if not address_ok:
            print(f'  기존={old_address!r} / 사업자={business_address!r} / 가게={store_address!r}', flush=True)
        exact_name = review_stage1_store_key(name) == target_key
        name_ok = bool(exact_name or name_match(store['store'], name) or same_store_candidate(store['store'], name, store.get('item')) or (owner_ok and address_ok))
        menu_ok = obs.get('menu_exists') is True or review_menu_auto_match(store['menu'], obs.get('menu_auto_name'), obs.get('menu_auto_similarity'))
        menu_name = obs.get('matched_menu_name') if obs.get('menu_exists') else obs.get('menu_auto_name')
        if menu_name and not review_menu_spec_match(store['menu'], menu_name):
            menu_ok = False
        obs['exact_name'] = exact_name
        obs['checks'] = {'name': name_ok, 'business_address': bool(address_ok), 'owner': owner_ok, 'menu': menu_ok}
        print('후보 판정:', name, obs['checks'], flush=True)
        if all(obs['checks'].values()):
            eligible.append(obs)
    result['eligible_count'] = len(eligible)
    result['unique_candidate_count'] = len(observations)
    if not eligible:
        result['reason'] = '기존 대상처와 일치하는 후보 없음'
        return result
    selected_by_type = {}
    delivery_by_type = {}
    unresolved = []
    labels = {'store': '가게배달', 'saver': '알뜰배달', 'one': '한집배달'}
    for service, (fee_key, min_key) in _REVIEW_STAGE1_TYPES.items():
        providers = [obs for obs in eligible if money((obs.get('delivery') or {}).get(fee_key)) is not None]
        delivery_by_type[fee_key] = None
        delivery_by_type[min_key] = None
        if not providers:
            if len(eligible) > 1 and money(previous_delivery.get(fee_key)) is not None:
                all_inspected = collection.get('complete') and len(observations) == collection.get('total_candidate_count', len(collection['candidates']))
                delivery_checked = all(isinstance(obs.get('delivery'), dict) and fee_key in obs['delivery'] and obs['delivery'].get(fee_key) is None and money(obs['delivery'].get('min_order')) is not None and any(money(obs['delivery'].get(k)) is not None for k in ('store_fee', 'saver_fee', 'one_fee')) for obs in observations)
                if all_inspected and delivery_checked:
                    print(f'{labels[service]} 탈락 확정: 전체 후보 상세조사 완료 / 제공 후보 없음', flush=True)
                else:
                    unresolved.append(labels[service] + ': 전월 제공 유형 미확인')
            continue
        def values(items):
            return {(money(obs['delivery'].get(fee_key)), money(obs['delivery'].get('min_order'))) for obs in items}
        if len(values(providers)) > 1:
            exact_names = [obs for obs in providers if obs['exact_name']]
            if exact_names:
                providers = exact_names
        if len(values(providers)) > 1:
            prev_min = money(previous_delivery.get(min_key))
            matching_min = [obs for obs in providers if prev_min is not None and money(obs['delivery'].get('min_order')) == prev_min]
            if matching_min:
                providers = matching_min
        if len(values(providers)) > 1:
            prev_fee = money(previous_delivery.get(fee_key))
            matching_fee = [obs for obs in providers if prev_fee is not None and money(obs['delivery'].get(fee_key)) == prev_fee]
            if matching_fee:
                providers = matching_fee
        if len(values(providers)) != 1:
            unresolved.append(f'{labels[service]}: 후보값 상이 {values(providers)}')
            continue
        chosen = providers[0]
        fee, minimum = next(iter(values(providers)))
        if minimum is None:
            unresolved.append(labels[service] + ': 최소주문금액 미확인')
            continue
        selected_by_type[service] = chosen
        delivery_by_type[fee_key] = fee
        delivery_by_type[min_key] = minimum
        print(f'{labels[service]} 확정: {chosen["candidate"]["name"]} / 최소주문 {minimum}원 / 배달비 {fee}원', flush=True)
    if unresolved or not selected_by_type:
        result['reason'] = ', '.join(unresolved) or '확정 가능한 배달정보 없음'
        return result
    used = list({id(obs): obs for obs in selected_by_type.values()}.values())
    first = used[0]['information']
    if any(normalize_owner_name(obs['information'].get('owner')) != normalize_owner_name(first.get('owner')) or not same_address(obs['information'].get('address'), first.get('address')) for obs in used):
        result['reason'] = '배달유형별 사업자정보 불일치'
        return result
    result.update(status='AUTO_CONFIRMED' if len(used) == 1 else 'AUTO_CONFIRMED_COMPOSITE', reason='기존 대상처 및 배달유형별 조사값 확정', selected=used[0], selected_by_type=selected_by_type, delivery_by_type=delivery_by_type)
    return result


# --- 12. 후보 상세조사 및 자동 판정 종료 ---


# ============================================================================
# 13. 추가 조사 Excel 처리
# 검토 열 탐색, 배달유형별 최소주문액, 저장 및 롤백.
# ============================================================================

def review_stage1_find_review_col(sheet):
    matches = []
    for row in sheet.iter_rows(min_row=5, max_row=7):
        for cell in row:
            if re.sub(r'\s+', '', str(cell.value or '')) == '검토대상':
                matches.append(cell.column)
    matches = list(dict.fromkeys(matches))
    if len(matches) != 1:
        raise ValueError(f'검토대상 헤더를 하나로 특정할 수 없음: {matches}')
    return matches[0], get_column_letter(matches[0])


def review_stage1_latest_month(sheet):
    months = []
    for row in sheet.iter_rows(min_row=5, max_row=5, values_only=True):
        for value in row:
            match = re.fullmatch(r'\s*(\d{4})\.(\d{1,2})월\s*', str(value or ''))
            if match:
                months.append((int(match.group(1)), int(match.group(2))))
    return max(months) if months else None


def review_stage1_allowed_reason(reason):
    reason = str(reason or '').strip()
    if any(v in reason for v in ('신규 대상처 확인', '대상처 없음', '기술 실패')):
        return False
    return any(v in reason for v in ('복수 대상처 확인', '중복 대상처 확인', '유사 대상처 확인', '메뉴 확인', '주소 확인'))


def review_stage1_log_reason(book, row, survey_month):
    if '조사로그' not in book.sheetnames:
        return None
    sheet = book['조사로그']
    headings = {str(c.value).strip(): c.column for c in sheet[1] if c.value is not None}
    if not {'엑셀행', '상태 코드', '확인사유'}.issubset(headings):
        return None
    for i in range(sheet.max_row, 1, -1):
        if str(sheet.cell(i, headings['엑셀행']).value or '') != str(row):
            continue
        if survey_month and '조사월' in headings:
            month = sheet.cell(i, headings['조사월']).value
            if month is not None and str(month) != str(survey_month[1]):
                continue
        status = str(sheet.cell(i, headings['상태 코드']).value or '')
        reason = str(sheet.cell(i, headings['확인사유']).value or '')
        if status == 'MULTIPLE_MATCH_REVIEW':
            return '복수 대상처 확인'
        if status == 'SAME_STORE_REVIEW':
            return '유사 대상처 확인'
        if any(x in reason for x in ('메뉴 확인', '주소 확인')):
            return reason
    return None


def review_stage1_month_columns(review_index):
    curr = review_index - 11
    if curr - 6 < 1:
        raise ValueError('검토대상 열 위치가 조사월 구조와 맞지 않음')
    names = ('store_min', 'store_fee', 'saver_min', 'saver_fee', 'one_min', 'one_fee')
    previous = {name: get_column_letter(curr - 6 + i) for i, name in enumerate(names)}
    current = {name: get_column_letter(curr + i) for i, name in enumerate(names)}
    result = {'change': get_column_letter(review_index - 5), 'store_status': get_column_letter(review_index - 4), 'saver_status': get_column_letter(review_index - 3), 'one_status': get_column_letter(review_index - 2), 'notes': get_column_letter(review_index - 1)}
    return previous, current, result


def review_stage1_apply_type_minima(sheet, row, delivery_by_type, previous_cols, current_cols, details, original_styles):
    from copy import copy as _copy
    min_changed = False
    fee_changed = False
    for service, (fee_key, min_key) in _REVIEW_STAGE1_TYPES.items():
        prev_min = money(sheet[f'{previous_cols[min_key]}{row}'].value)
        prev_fee = money(sheet[f'{previous_cols[fee_key]}{row}'].value)
        curr_min = money(delivery_by_type.get(min_key))
        curr_fee = money(delivery_by_type.get(fee_key))
        min_cell = sheet[f'{current_cols[min_key]}{row}']
        min_cell.value = curr_min if curr_fee is not None else None
        min_cell._style = _copy(original_styles[current_cols[min_key]])
        if prev_fee is not None and curr_fee is not None and prev_min != curr_min:
            min_changed = True
            mark_red(min_cell)
        if prev_fee is not None and curr_fee is not None and prev_fee != curr_fee:
            fee_changed = True
    details['min_changed'] = min_changed
    details['fee_changed'] = fee_changed
    if details.get('comparison_complete') and fee_changed:
        if '주소 변경' in details.get('notes', []):
            change_type = '주소'
        elif min_changed:
            change_type = '품질규격'
        elif any(str(note).startswith('대표자 변경') for note in details.get('notes', [])):
            change_type = '기타'
        else:
            change_type = '가격'
    else:
        change_type = ''
    if details.get('change_type') in ('신규', '탈락', '신규,탈락'):
        change_type = details['change_type']
    details['change_type'] = change_type
    notes = [n for n in details.get('notes', []) if n != '배달최소주문금액 변경']
    if min_changed:
        notes.append('배달최소주문금액 변경')
    details['notes'] = notes
    return details


def _review_original_save_excel(report, book=None, save_file=True):
    from copy import copy as _copy
    from shutil import copy2 as _copy2
    import uuid
    path = Path(report['input_file'])
    owns_book = book is None
    if owns_book:
        book = load_workbook(path)
    sheet = book['조사자료(rawdata)']
    row = report['row']
    review_col, _ = review_stage1_find_review_col(sheet)
    decision = report['decision']
    selected = decision.get('selected') if decision.get('status') in ('AUTO_CONFIRMED', 'AUTO_CONFIRMED_COMPOSITE') else None
    selected_by_type = decision.get('selected_by_type') or {}
    selected_candidates = list({id(obs): obs for obs in selected_by_type.values()}.values())
    if selected is None and selected_candidates:
        selected = selected_candidates[0]
    if selected and any(obs.get('menu_exists') is not True and not review_menu_auto_match(report['store']['menu'], obs.get('menu_auto_name'), obs.get('menu_auto_similarity')) for obs in (selected_candidates or [selected])):
        decision.update(status='HUMAN_REVIEW', reason='기존 메뉴가 직접 확인되지 않아 자동반영 보류', selected=None, selected_by_type={})
        selected = None
    if selected:
        global PREV_COLS, CURR_COLS, RESULT_COLS
        old_cols = (PREV_COLS, CURR_COLS, RESULT_COLS)
        prev, curr, result_cols = review_stage1_month_columns(review_col)
        affected = ['J', 'K', *curr.values(), *result_cols.values(), get_column_letter(review_col)]
        original = {col: (sheet[f'{col}{row}'].value, _copy(sheet[f'{col}{row}']._style)) for col in affected}
        try:
            PREV_COLS, CURR_COLS, RESULT_COLS = prev, curr, result_cols
            aggregate = decision.get('delivery_by_type') or {}
            fallback_min = next((aggregate.get(k) for k in ('saver_min', 'one_min', 'store_min') if aggregate.get(k) is not None), None)
            delivery_for_compare = {'min_order': fallback_min, **aggregate}
            details = compare_and_write(sheet, report['store'], delivery=delivery_for_compare, information=selected['information'], menu_exists=True, new_store=report['store']['store'])
            if not details.get('review_types') and details.get('comparison_complete'):
                details = review_stage1_apply_type_minima(sheet, row, aggregate, prev, curr, details, {col: original[col][1] for col in curr.values() if col in original})
                sheet[f'{result_cols["change"]}{row}'] = details['change_type']
                sheet[f'{result_cols["notes"]}{row}'] = ', '.join(details['notes'])
            if details.get('review_types') or not details.get('comparison_complete'):
                decision.update(status='HUMAN_REVIEW', reason='기존 조사 비교에서 추가 확인이 발생하여 자동반영 보류', selected=None)
                selected = None
                selected_by_type = {}
                selected_candidates = []
                for col, (value, style) in original.items():
                    cell = sheet[f'{col}{row}']
                    cell.value, cell._style = value, style
            else:
                sheet.cell(row, review_col).value = None
        finally:
            PREV_COLS, CURR_COLS, RESULT_COLS = old_cols
    if '조사로그' not in book.sheetnames:
        log = book.create_sheet('조사로그')
    else:
        log = book['조사로그']
    columns = {str(c.value).strip(): c.column for c in log[1] if c.value is not None and str(c.value).strip()}
    if log.max_row > 1 and '엑셀행' not in columns:
        raise ValueError('기존 조사로그에 엑셀행 열이 없음: 저장 중단')
    extra = ['재조사ID', '재조사 검토사유', '재조사 최종판정', '후보번호', '전체후보수', '후보상호', '후보조사상태', '후보선정여부', '후보적합조건', '후보오류', '후보검색위치', '후보전체수집확인']
    base = ['기록일', '로그ID', '지역', '엑셀행', '대상처', '조사주소', '조사월', '조사판정', '확인사유', '상태 코드', '기존 메뉴', '메뉴 확인/대체', '메뉴 추천', '메뉴 후보 상세', '가게 최소주문금액', '가게배달비', '알뜰 최소주문금액', '알뜰배달비', '한집 최소주문금액', '한집배달비', '현재 대표자', '현재 사업자주소', '현재 가게주소', '비고']
    for title in base + extra:
        if title not in columns:
            col = log.max_column + 1 if columns else 1
            log.cell(1, col).value = title
            columns[title] = col
    stamp = datetime.now()
    run_id = f'resurvey_{row}_{stamp:%Y%m%d%H%M%S%f}_{uuid.uuid4().hex[:6]}'
    observations = report['observations']
    for index, observation in enumerate(observations or [None], 1):
        observation = observation or {}
        candidate = observation.get('candidate') or {}
        delivery = observation.get('delivery') or {}
        information = observation.get('information') or {}
        errs = '; '.join(observation.get('errors') or [])
        selected_here = observation is selected or observation in selected_candidates
        selected_types_here = [service for service, obs in selected_by_type.items() if obs is observation]
        checks = observation.get('checks') or {}
        status = 'RESURVEY_CONFIRMED' if selected_here else ('RESURVEY_ERROR' if observation.get('status') != 'INSPECTED' else 'RESURVEY_REVIEW')
        reason = decision.get('reason') or ''
        data = {
            '기록일': stamp, '로그ID': f'{run_id}_{index}', '지역': report['store'].get('region'),
            '엑셀행': row, '대상처': report['store']['store'], '조사주소': report['address'],
            '조사월': report['review_month'][1] if report['review_month'] else None,
            '조사판정': '성공' if selected_here else '확인 필요', '확인사유': reason,
            '상태 코드': status, '기존 메뉴': report['store'].get('menu'),
            '메뉴 확인/대체': report['store'].get('menu') if observation.get('menu_exists') else None,
            '메뉴 추천': observation.get('menu_auto_name'),
            '메뉴 후보 상세': format_candidates(observation.get('menu_candidates')),
            '가게 최소주문금액': delivery.get('min_order') if delivery.get('store_fee') is not None else None,
            '가게배달비': delivery.get('store_fee'),
            '알뜰 최소주문금액': delivery.get('min_order') if delivery.get('saver_fee') is not None else None,
            '알뜰배달비': delivery.get('saver_fee'),
            '한집 최소주문금액': delivery.get('min_order') if delivery.get('one_fee') is not None else None,
            '한집배달비': delivery.get('one_fee'),
            '현재 대표자': information.get('owner'), '현재 사업자주소': information.get('address'),
            '현재 가게주소': information.get('store_address'), '비고': errs,
            '재조사ID': run_id, '재조사 검토사유': report['review_reason'],
            '재조사 최종판정': decision['status'], '후보번호': index if candidate else None,
            '전체후보수': len(observations), '후보상호': candidate.get('name'),
            '후보조사상태': observation.get('status'),
            '후보선정여부': ('확정' if decision.get('status') == 'AUTO_CONFIRMED' and selected_here else ', '.join(selected_types_here) if selected_types_here else '미확정'),
            '후보적합조건': ', '.join(f'{k}={v}' for k, v in checks.items()),
            '후보오류': errs, '후보검색위치': str(candidate.get('bounds_snapshot') or ''),
            '후보전체수집확인': '완료' if report['collection'].get('complete') else '미완료'
        }
        target_row = log.max_row + 1
        for title, value in data.items():
            log.cell(target_row, columns[title]).value = value
        format_log_row(log, target_row, [log.cell(1, col).value for col in range(1, log.max_column+1)])
    log.auto_filter.ref = f'A1:{get_column_letter(log.max_column)}{log.max_row}'
    if save_file:
        temp = path.with_name(path.stem + f'_재조사저장중_{uuid.uuid4().hex[:8]}.xlsx')
        book.save(temp)
        if owns_book:
            book.close()
        try:
            os.replace(temp, path)
            saved_path = path
        except PermissionError:
            saved_path = path.with_name(f'{path.stem}_재조사결과_{stamp:%Y%m%d_%H%M%S_%f}.xlsx')
            os.replace(temp, saved_path)
            print('원본 파일 사용 중 → 결과 파일 하나로 저장:', saved_path)
        report['saved_excel'] = str(saved_path)
        print('엑셀 저장 완료:', saved_path)
        return saved_path
    return None


def review_stage1_save_excel(report, book=None, save_file=False):
    path = Path(report['input_file'])
    owns_book = book is None
    if owns_book:
        book = load_workbook(path)
    sheet = book['조사자료(rawdata)']
    row = report['row']
    review_col, _ = review_stage1_find_review_col(sheet)
    original_parts = _batch_review_parts(sheet.cell(row, review_col).value)
    original = [(cell.column, cell.value, copy(cell._style)) for cell in sheet[row]]
    decision = report['decision']
    if decision['status'] not in _CONFIRMED:
        decision['selected'] = None
        decision['selected_by_type'] = {}
    try:
        buffer = StringIO()
        with redirect_stdout(buffer):
            _review_original_save_excel(report, book=book, save_file=False)
        if decision['status'] in _CONFIRMED:
            remaining = [part for part in original_parts if part not in _CANDIDATE_TYPES]
            sheet.cell(row, review_col).value = ', '.join(remaining) or None
            prev, curr, result_cols = review_stage1_month_columns(review_col)
            print('===== 최종 엑셀 반영값 =====')
            for service, (fee_key, min_key) in _REVIEW_STAGE1_TYPES.items():
                label = {'store': '가게배달', 'saver': '알뜰배달', 'one': '한집배달'}[service]
                minimum = sheet[f'{curr[min_key]}{row}'].value
                fee = sheet[f'{curr[fee_key]}{row}'].value
                old_min = sheet[f'{prev[min_key]}{row}'].value
                old_fee = sheet[f'{prev[fee_key]}{row}'].value
                print(f'{label}: 최소주문 {old_min} → {minimum} / 배달비 {old_fee} → {fee}')
            print('변동사항:', sheet[f'{result_cols["change"]}{row}'].value)
            print('비고:', sheet[f'{result_cols["notes"]}{row}'].value)
        else:
            for col, value, style in original:
                cell = sheet.cell(row, col)
                cell.value, cell._style = value, style
    except BaseException:
        for col, value, style in original:
            cell = sheet.cell(row, col)
            cell.value, cell._style = value, style
        raise
    if save_file:
        saved_path = _review_save_batch(book, path)
        report['saved_excel'] = str(saved_path)
        return saved_path
    if owns_book:
        book.close()
    return None


def _review_save_batch(book, path):
    stamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
    temp = path.with_name(f'{path.stem}_저장중_{stamp}.xlsx')
    book.save(temp)
    book.close()
    try:
        os.replace(temp, path)
        return path
    except PermissionError:
        saved_path = path.with_name(f'{path.stem}_재조사결과_{stamp}.xlsx')
        os.replace(temp, saved_path)
        return saved_path


# --- 13. 추가 조사 Excel 처리 종료 ---


# ============================================================================
# 14. 추가 조사 실행 및 통합 조사
# 기술 실패 재시도, 복수·유사 후보 조사 및 기본 조사 통합.
# ============================================================================

def review_stage1_run(row, input_excel=None, save_excel=False, force=False, worksheet=None):
    row = int(row)
    path = Path(input_excel or OUTPUT_FILE)
    owns_book = worksheet is None
    if owns_book:
        book = load_workbook(path, read_only=True, data_only=True)
        sheet = book['조사자료(rawdata)']
    else:
        sheet = worksheet
        book = sheet.parent
    try:
        store = {'row': row, 'category': sheet[f'D{row}'].value, 'item': sheet[f'E{row}'].value, 'region': sheet[f'F{row}'].value, 'store': sheet[f'I{row}'].value, 'owner': sheet[f'J{row}'].value, 'business_address': sheet[f'K{row}'].value, 'menu': sheet[f'L{row}'].value}
        address = sheet[f'H{row}'].value
        if owns_book:
            review_idx, review_letter = review_stage1_find_review_col(sheet)
            previous_cols, _, _ = review_stage1_month_columns(review_idx)
        else:
            review_idx = column_index_from_string(RESULT_COLS['notes']) + 1
            review_letter = get_column_letter(review_idx)
            previous_cols = PREV_COLS
        month = review_stage1_latest_month(sheet)
        previous_delivery = {key: money(sheet[f'{col}{row}'].value) for key, col in previous_cols.items()}
        reason = str(sheet.cell(row, review_idx).value or '').strip()
        if not reason and owns_book:
            reason = review_stage1_log_reason(book, row, month) or ''
        if not reason and not owns_book:
            reason = '1차 조사 중 추가 확인'
    finally:
        if owns_book:
            book.close()
    if not force and not review_stage1_allowed_reason(reason):
        raise ValueError(f'{row}행 재조사 대상 아님: {reason}')
    report = {'date': datetime.now().isoformat(timespec='seconds'), 'input_file': str(path), 'row': row, 'address': address, 'review_reason': reason, 'review_source': f'조사자료 {review_letter}{row}', 'review_month': month, 'store': store, 'previous_delivery': previous_delivery, 'collection': {'candidates': [], 'complete': False, 'reasons': []}, 'observations': [], 'decision': None}

    if worksheet is not None:
        collection = review_stage1_collect_current(store)
        if not collection.get('complete'):
            print('현재 화면에서 전체 후보 확인 불가 → 기존 후보 탐색 실행')
            collection = review_stage1_collect(store)
    else:
        if not go_home() or not set_address(address):
            report['decision'] = {'status': 'TECHNICAL_FAIL', 'reason': '조사주소 설정 실패', 'selected': None}
            return report
        collection = review_stage1_collect(store)
    report['collection'] = collection
    all_candidates = collection['candidates']
    target_key = review_stage1_store_key(store['store'])

    exact_candidates = []
    similar_candidates = []
    for candidate in all_candidates:
        key = review_stage1_store_key(candidate['name'])
        candidate['name_similarity'] = SequenceMatcher(None, target_key, key).ratio()
        if key == target_key:
            exact_candidates.append(candidate)
        else:
            similar_candidates.append(candidate)

    similar_candidates.sort(key=lambda item: item['name_similarity'], reverse=True)
    candidates = (exact_candidates + similar_candidates)[:5]
    print('전체 검색 후보:', len(all_candidates))
    print('상호 완전 일치:', len(exact_candidates))
    print('최대 상세조사:', len(candidates))

    for i, candidate in enumerate(candidates, 1):
        print(f'{i}순위: {candidate["name"]} ({candidate["name_similarity"]:.1%})')

    required = [fee_key for fee_key, min_key in _REVIEW_STAGE1_TYPES.values() if previous_delivery.get(fee_key) is not None]

    def judge_inspected():
        checked_collection = dict(collection)
        checked_collection['total_candidate_count'] = len(all_candidates)
        checked_collection['candidates'] = [obs['candidate'] for obs in report['observations']]
        return review_stage1_judge(store, checked_collection, report['observations'], previous_delivery=previous_delivery)

    def delivery_complete(decision):
        values = decision.get('delivery_by_type') or {}
        return all(values.get(fee_key) is not None and values.get(min_key) is not None for fee_key, min_key in _REVIEW_STAGE1_TYPES.values() if fee_key in required)

    for i, candidate in enumerate(candidates, 1):
        print(f'후보 {i}/{len(candidates)} 조사: {candidate["name"]}', flush=True)
        observation = review_stage1_inspect_candidate(store, candidate)
        report['observations'].append(observation)
        print('조사 상태:', observation['status'])
        print('배달정보:', observation.get('delivery'))
        print('사업자정보:', observation.get('information'))
        print('기존 메뉴 확인:', observation.get('menu_exists'))
        print('실패 사유:', observation.get('errors') or '없음')
        if not collection.get('complete'):
            continue
        if len(all_candidates) <= 5 and i < len(all_candidates):
            continue
        if i < len(exact_candidates):
            continue
        decision = judge_inspected()
        if decision['status'] in _CONFIRMED and delivery_complete(decision):
            decision['reason'] += f' / 전체 {len(all_candidates)}개 중 {i}개 조사'
            report['decision'] = decision
            print('필요한 배달유형 모두 확인 → 추가 후보 조사 종료')
            break

    if report['decision'] is None:
        decision = judge_inspected()
        if decision['status'] in _CONFIRMED and len(report['observations']) < len(all_candidates):
            decision = {'status': 'HUMAN_REVIEW', 'reason': '최대 5개 조사 후 확정 근거 부족', 'selected': None, 'selected_by_type': {}}
        report['decision'] = decision

    collection['inspected_count'] = len(report['observations'])
    collection['uninspected_count'] = len(all_candidates) - len(report['observations'])
    print(f'상세조사 종료: {len(report["observations"])}/{len(all_candidates)}개')
    print('최종 판정:', report['decision']['status'], '|', report['decision']['reason'])

    if report['decision']['status'] in _CONFIRMED:
        print('[배달유형별 확정 대상처]')
        for service, label in (('store', '가게배달'), ('saver', '알뜰배달'), ('one', '한집배달')):
            selected = report['decision'].get('selected_by_type', {}).get(service)
            if selected:
                selected_candidate = selected['candidate']
                candidate_no = next((i for i, obs in enumerate(report['observations'], 1) if obs['candidate']['page'] == selected_candidate['page'] and obs['candidate']['position'] == selected_candidate['position']), None)
                print(f'{label}: {selected_candidate["name"]} (후보 {candidate_no if candidate_no is not None else "번호 확인 불가"})')
            else:
                print(f'{label}: 미제공')
    if save_excel:
        review_stage1_save_excel(report, save_file=True)
    return report


def review_stage1_run_basic(row, input_excel, review_type, book=None, save_file=True):
    global PREV_COLS, CURR_COLS, RESULT_COLS
    path = Path(input_excel)
    owns_book = book is None
    if owns_book:
        book = load_workbook(path)
    sheet = book['조사자료(rawdata)']
    review_col, _ = review_stage1_find_review_col(sheet)
    month = review_stage1_latest_month(sheet)
    old_cols = PREV_COLS, CURR_COLS, RESULT_COLS
    PREV_COLS, CURR_COLS, RESULT_COLS = review_stage1_month_columns(review_col)
    store = {
        'row': row, 'category': sheet[f'D{row}'].value, 'item': sheet[f'E{row}'].value,
        'region': sheet[f'F{row}'].value, 'store': sheet[f'I{row}'].value,
        'owner': sheet[f'J{row}'].value, 'business_address': sheet[f'K{row}'].value,
        'menu': sheet[f'L{row}'].value
    }
    address = sheet[f'H{row}'].value
    original_reasons = [v.strip() for v in re.split(r'[,;|\n]+', str(sheet.cell(row, review_col).value or '')) if v.strip()]
    affected = ['J', 'K', *CURR_COLS.values(), *RESULT_COLS.values()]
    original = {col: (sheet[f'{col}{row}'].value, copy(sheet[f'{col}{row}']._style)) for col in affected}
    remaining = original_reasons.copy()
    result = {}
    try:
        if review_type not in original_reasons:
            raise ValueError('선택한 검토 유형에 해당하지 않는 행')
        if not go_home() or not set_address(address):
            raise RuntimeError('조사주소 설정 실패')
        result = survey_one(store, sheet,allow_replacement=(review_type == '신규 대상처 확인'))
        status = result.get('status')
        discovered = list(result.get('review_types') or [])
        status_map = {
            'MULTIPLE_MATCH_REVIEW': '복수 대상처 확인',
            'SAME_STORE_REVIEW': '유사 대상처 확인',
            'REPLACEMENT_NEEDED': '신규 대상처 확인'
        }
        if status in status_map:
            discovered.append(status_map[status])
        if result.get('menu_exists') is False:
            discovered.append('메뉴 확인')
        if result.get('address_review'):
            discovered.append('주소 확인')
        resolved = False
        if review_type == '기술 실패':
            resolved = status in status_map or (
                status == 'FOUND' and result.get('delivery') is not None
                and result.get('information') is not None
                and result.get('menu_exists') is not None
            )
        elif review_type == '메뉴 확인':
            resolved, _ = review_stage1_check_menu(result)
        elif review_type == '주소 확인':
            resolved = bool(result.get('new_address')) and result.get('address_review') is False
        elif review_type == '신규 대상처 확인':
            resolved = status == 'FOUND' and bool(result.get('target_changed'))
        elif review_type == '배달정보 확인':
            delivery = result.get('delivery') or {}
            resolved = any(delivery.get(k) is not None for k in ('store_fee', 'saver_fee', 'one_fee'))
        elif review_type == '사업자정보 확인':
            information = result.get('information') or {}
            resolved = bool(information.get('address'))
        if resolved:
            remaining = [v for v in remaining if v != review_type]
        remaining = list(dict.fromkeys(remaining + discovered))
        if status != 'FOUND' or review_type in ('메뉴 확인', '주소 확인'):
            for col, (value, style) in original.items():
                sheet[f'{col}{row}'].value = value
                sheet[f'{col}{row}']._style = style
        reason = ', '.join(remaining) or '검토 해결'
        final_status = 'AUTO_CONFIRMED' if not remaining else 'HUMAN_REVIEW'
        if status == 'TECHNICAL_FAIL':
            final_status = 'TECHNICAL_FAIL'
    except Exception as e:
        for col, (value, style) in original.items():
            sheet[f'{col}{row}'].value = value
            sheet[f'{col}{row}']._style = style
        final_status = 'TECHNICAL_FAIL'
        reason = str(e)
    finally:
        PREV_COLS, CURR_COLS, RESULT_COLS = old_cols
    sheet.cell(row, review_col).value = ', '.join(remaining) or None
    log = book['조사로그'] if '조사로그' in book.sheetnames else book.create_sheet('조사로그')
    headers = {str(c.value): c.column for c in log[1] if c.value is not None}
    data = {
        '기록일': datetime.now(), '엑셀행': row, '대상처': store['store'],
        '조사월': month[1] if month else None, '재조사 검토사유': review_type,
        '재조사 최종판정': final_status, '확인사유': reason,
        '메뉴 추천': result.get('menu_auto_name'),
        '현재 사업자주소': (result.get('information') or {}).get('address')
    }
    log_row = log.max_row + 1
    for title, value in data.items():
        if title not in headers:
            headers[title] = log.max_column + 1
            log.cell(1, headers[title]).value = title
        log.cell(log_row, headers[title]).value = value
    if save_file:
        stamp = datetime.now().strftime('%Y%m%d_%H%M%S_%f')
        temp = path.with_name(f'{path.stem}_저장중_{stamp}.xlsx')
        book.save(temp)
        if owns_book:
            book.close()
        try:
            os.replace(temp, path)
            saved_path = path
        except PermissionError:
            saved_path = path.with_name(f'{path.stem}_재조사결과_{stamp}.xlsx')
            os.replace(temp, saved_path)
            print('원본 파일 사용 중 → 결과 파일 하나로 저장:', saved_path)
    else:
        saved_path = path
        if owns_book:
            book.close()

    return {
        'row': row,
        'store': store,
        'saved_excel': str(saved_path),
        'decision': {'status': final_status, 'reason': reason},
        'basic_result': result
    }


def review_stage1_check_menu(result):
    if result.get('menu_auto_match'):
        return True, f"유사 메뉴 확인: {result['menu_auto_name']} ({result['menu_auto_similarity']*100:.1f}%)"
    if result.get('menu_exists') is True:
        return True, '기존 메뉴 확인 완료'
    if result.get('menu_exists') is False:
        return False, '기존 메뉴 및 적합한 유사 메뉴 미발견'
    return False, '메뉴 조사 미완료'


@_debug_target
def survey_one_with_review(store, ws, address):
    row = store['row']
    review_col = get_column_letter(column_index_from_string(RESULT_COLS['notes']) + 1)
    affected = list(dict.fromkeys(['I', 'J', 'K', 'L', *CURR_COLS.values(), *RESULT_COLS.values(), review_col]))

    def snapshot():
        return {col: (ws[f'{col}{row}'].value, copy(ws[f'{col}{row}']._style)) for col in affected}

    def restore(values):
        for col, (value, style) in values.items():
            cell = ws[f'{col}{row}']
            cell.value, cell._style = value, style

    def run_basic(allow_replacement):
        try:
            result = survey_one(store, ws, allow_replacement=allow_replacement)
            if result is None:
                raise RuntimeError('조사 결과 없음')
            return result
        except Exception as exc:
            return {'status': 'TECHNICAL_FAIL', 'review': True, 'row': row, 'store': store['store'], 'reason': str(exc), 'candidates': []}

    def add_note(result, message):
        notes = result.get('notes') or []
        if isinstance(notes, str):
            notes = [notes]
        notes = list(dict.fromkeys(notes + [message]))
        result['notes'] = notes
        existing = str(ws[f'{RESULT_COLS["notes"]}{row}'].value or '').strip()
        ws[f'{RESULT_COLS["notes"]}{row}'] = ', '.join(filter(None, [existing, message]))

    original = snapshot()
    result = run_basic(True)
    status = result.get('status')

    # 1. 신규 대상처는 기존 추천 및 사람 확인 유지
    if result.get('target_changed') or status in ('REPLACEMENT_NEEDED', 'REPLACEMENT_SEARCH_FAIL', 'REPLACEMENT_REVIEW', 'NO_REPLACEMENT_CANDIDATE'):
        return result

    # 2. 기술 실패 또는 부분 조사 실패는 한 번만 재시도
    if status in ('TECHNICAL_FAIL', 'PARTIAL_REVIEW') and '신규 대상처' not in str(result.get('reason') or ''):
        print('추가 조사: 기본 조사 1회 재시도')
        first_result = result
        first_values = snapshot()
        restore(original)
        if go_home() and set_address(address):
            retry = run_basic(False)
            if retry.get('status') in ('FOUND', 'MULTIPLE_MATCH_REVIEW', 'SAME_STORE_REVIEW'):
                result = retry
                if retry.get('status') == 'FOUND':
                    add_note(result, '기본 조사 재시도 완료')
            else:
                restore(first_values)
                result = first_result
                result['requires_home'] = True
        else:
            restore(first_values)
            result = first_result
            result['requires_home'] = True

    # 3. 복수·유사 대상처인 경우에만 후보 조사
    status = result.get('status')
    if status in ('MULTIPLE_MATCH_REVIEW', 'SAME_STORE_REVIEW'):
        review_type = '복수 대상처 확인' if status == 'MULTIPLE_MATCH_REVIEW' else '유사 대상처 확인'
        print('추가 조사:', review_type)
        before_candidate = snapshot()
        try:
            report = review_stage1_run(row, input_excel=OUTPUT_FILE, save_excel=False, force=True, worksheet=ws)
            decision = report['decision']
            result['candidate_report'] = report
            result['requires_home'] = True
            if decision['status'] not in ('AUTO_CONFIRMED', 'AUTO_CONFIRMED_COMPOSITE'):
                result['reason'] = decision['reason']
                return result

            selected = decision['selected']
            values = decision['delivery_by_type']
            information = selected['information']
            minimum = next((values.get(key) for key in ('store_min', 'saver_min', 'one_min') if values.get(key) is not None), None)
            delivery = {'min_order': minimum,
                        'store_min': values.get('store_min'),
                        'store_fee': values.get('store_fee'),
                        'saver_min': values.get('saver_min'),
                        'saver_fee': values.get('saver_fee'),
                        'one_min': values.get('one_min'),
                        'one_fee': values.get('one_fee')}

            restore(original)
            details = compare_and_write(ws, store, delivery, information, True, store['store'])
            if details.get('review_types') or not details.get('comparison_complete'):
                restore(before_candidate)
                result['reason'] = '후보 확정 후 엑셀 비교 과정에서 추가 확인 발생'
                return result

            details = review_stage1_apply_type_minima(ws, row, values, PREV_COLS, CURR_COLS, details, {col: original[col][1] for col in CURR_COLS.values()})
            ws[f'{RESULT_COLS["change"]}{row}'] = details['change_type']
            ws[f'{RESULT_COLS["notes"]}{row}'] = ', '.join(details['notes'])

            result = {'status': 'FOUND', 'review': False, 'row': row, 'store': store['store'], 'old_store': store['store'], 'new_store': store['store'], 'target_changed': False, 'delivery': delivery, 'delivery_by_type': values, 'information': information, 'menu_exists': True, 'address_review': False, 'comparison_complete': True, 'review_types': [], 'notes': details['notes'], 'candidate_report': report, 'requires_home': False, 'on_search_results': True, 'candidates': [c['name'] for c in report['collection']['candidates']]}
            count = len(report['observations'])
            total = len(report['collection']['candidates'])
            add_note(result, f'{review_type} 자동확정({count}/{total}개 조사)')
            print('추가 조사 자동확정 완료')
        except Exception as exc:
            restore(before_candidate)
            result['reason'] = f'추가 조사 실패: {exc}'
            result['requires_home'] = True

    # 4. 자동통과 근거를 비고에 기록
    if result.get('menu_auto_match'):
        add_note(result, '메뉴명 표기 차이 자동통과')
    if result.get('address_auto_match'):
        add_note(result, '주소 표기 차이 자동통과')
    return result


# --- 14. 추가 조사 실행 및 통합 조사 종료 ---


# ============================================================================
# 15. 조사로그 및 저장 보조
# 로그 서식, BlueStacks 재시작, 안전 저장.
# ============================================================================

def format_candidates(candidates):
    lines = []
    for i, item in enumerate(candidates or [], 1):
        if isinstance(item, str):
            lines.append(f"{i}위: {item}")
            continue
        name = item.get("store") or item.get("menu") or item.get("name") or ""
        details = [f"{i}위: {name}"]
        for label, key in [
            ("메뉴", "menu"),
            ("점수", "score"),
            ("메뉴유사도", "menu_similarity"),
            ("배달비", "delivery_fee"),
            ("리뷰", "review_count"),
            ("유사도", "similarity")
        ]:
            value = item.get(key)
            if value is None or (key == "menu" and name == value):
                continue
            if key in ("similarity", "menu_similarity"):
                value = f"{value * 100:.1f}%"
            details.append(f"{label}: {value}")
        lines.append(" | ".join(details))
    return "\n".join(lines)[:32000]


LOG_COLUMN_ORDER = ['지역', '주소번호', '엑셀행', '대상처', '조사판정', '확인사유', '검토 처리', '검토 메모', '상태 코드', '기존 메뉴', '메뉴 확인/대체', '신규 대상처 추천', '메뉴 추천', '자동통과 항목', '가게 최소주문금액', '가게배달비', '알뜰 최소주문금액', '알뜰배달비', '한집 최소주문금액', '한집배달비', '현재 대표자', '현재 사업자주소', '현재 가게주소', '조사주소', '대상처 검색 후보', '신규 대상처 후보 상세', '메뉴 후보 상세', '비고', '조사월', '기록일', '전체진행률(%)', '로그ID']


LOG_COLUMN_WIDTHS = {
    "지역": 10, "주소번호": 9, "엑셀행": 9, "대상처": 30,
    "조사판정": 19, "확인사유": 38,
    "검토 처리": 13, "검토 메모": 38, "상태 코드": 25,
    "기존 메뉴": 28, "메뉴 확인/대체": 30,
    "신규 대상처 추천": 31, "메뉴 추천": 29,
    "자동통과 항목": 24,
    "가게 최소주문금액": 18, "가게배달비": 14,
    "알뜰 최소주문금액": 18, "알뜰배달비": 14,
    "한집 최소주문금액": 18, "한집배달비": 14,
    "현재 대표자": 16, "현재 사업자주소": 44,
    "현재 가게주소": 44, "조사주소": 44,
    "대상처 검색 후보": 48, "신규 대상처 후보 상세": 52,
    "메뉴 후보 상세": 52, "비고": 38,
    "조사월": 10, "기록일": 21,
    "전체진행률(%)": 17, "로그ID": 38,
}


LOG_FONT = Font(name="맑은 고딕", size=8)


LOG_HEADER_FONT = Font(name="맑은 고딕", size=8, bold=True, color="FFFFFF")


LOG_HEADER_FILL = PatternFill(fill_type="solid", fgColor="30445F")


def format_log_row(sheet, row, headers):
    """새로 추가된 조사로그 행의 표시 형식만 설정."""
    sheet.row_dimensions[row].height = 19
    for col, title in enumerate(headers, 1):
        cell = sheet.cell(row, col)
        cell.font = LOG_FONT
        cell.alignment = Alignment(vertical="center")
        if title == "기록일" and cell.value is not None:
            cell.number_format = "yyyy-mm-dd hh:mm:ss"


def prepare_log_sheet(log_ws):
    """기존 로그의 열 이름을 기준으로 보존·재배치하고, 8pt·필터를 적용."""
    if getattr(log_ws, "_log_layout_ready", False):
        return {
            str(log_ws.cell(1, col).value): col
            for col in range(1, log_ws.max_column + 1)
            if log_ws.cell(1, col).value is not None
        }
    old_columns = {}
    for col in range(1, log_ws.max_column + 1):
        name = log_ws.cell(1, col).value
        if name is None or not str(name).strip():
            continue
        name = str(name).strip()
        if name in old_columns:
            raise ValueError(f"조사로그 열 제목 중복: {name}")
        old_columns[name] = col
    target_headers = LOG_COLUMN_ORDER + [name for name in old_columns if name not in LOG_COLUMN_ORDER]
    existing_headers = [
        str(log_ws.cell(1, col).value).strip()
        for col in range(1, log_ws.max_column + 1)
        if log_ws.cell(1, col).value is not None
        and str(log_ws.cell(1, col).value).strip()
    ]
    has_blank_header = len(old_columns) != log_ws.max_column
    needs_reorder = has_blank_header or existing_headers != target_headers
    if needs_reorder:
        existing_rows = [
            [log_ws.cell(row, old_columns[name]).value if name in old_columns else None for name in target_headers]
            for row in range(2, log_ws.max_row + 1)
        ]
        log_ws.delete_cols(1, log_ws.max_column)
        for col, title in enumerate(target_headers, 1):
            log_ws.cell(1, col, title)
        for row_idx, values in enumerate(existing_rows, 2):
            for col_idx, value in enumerate(values, 1):
                if value is not None:
                    log_ws.cell(row_idx, col_idx, value)
    for col, title in enumerate(target_headers, 1):
        cell = log_ws.cell(1, col)
        cell.font = LOG_HEADER_FONT
        cell.fill = LOG_HEADER_FILL
        cell.alignment = Alignment(vertical="center", horizontal="center")
        log_ws.column_dimensions[get_column_letter(col)].width = LOG_COLUMN_WIDTHS.get(title, 24)
    log_ws.row_dimensions[1].height = 24
    for row in range(2, log_ws.max_row + 1):
        format_log_row(log_ws, row, target_headers)
    log_ws.freeze_panes = "E2"
    log_ws.auto_filter.ref = f"A1:{get_column_letter(len(target_headers))}{max(log_ws.max_row, 1)}"
    log_ws.sheet_view.showGridLines = False
    log_ws._log_layout_ready = True
    return {title: col for col, title in enumerate(target_headers, 1)}


def append_log_to_sheet(book=None,records=None):
    if book is None:
        book = wb
    if "조사로그" not in book.sheetnames:
        log_ws = book.create_sheet("조사로그")
    else:
        log_ws = book["조사로그"]
    if records is None :
        records = [record for region_result in all_results.values() for record in region_result.get("records", [])]
    if not records:
        prepare_log_sheet(log_ws)
        print("새 조사 기록 없음")
        return 0
    columns = prepare_log_sheet(log_ws)
    existing_ids = {log_ws.cell(row, columns["로그ID"]).value for row in range(2, log_ws.max_row + 1)}
    added = 0
    for record in records:
        log_id = record["log_id"]
        if log_id in existing_ids:
            continue
        store = record["store"]
        result = record.get("result") or {}
        replacement = result.get("replacement_result") or {}
        recommendation = replacement.get("recommendation") or {}
        delivery = result.get("delivery") or {}
        information = result.get("information") or {}
        menu_recommendation = result.get("menu_recommendation") or {}
        status = result.get("status", "NOT_PROCESSED")
        reasons = list(result.get("review_types") or [])
        if result.get("reason"):
            reasons.insert(0, result["reason"])
        if result.get("target_changed") or result.get("status") == "REPLACEMENT_REVIEW":
            reasons.append("신규 대상처 확인")
        if result.get("menu_exists") is False:
            reasons.append("기존 메뉴 확인")
        if result.get("address_review"):
            reasons.append("주소 확인")
        reasons = list(dict.fromkeys(reasons))
        if status in ("TECHNICAL_FAIL", "NOT_PROCESSED"):
            judgement = "기술 실패/미조사"
        elif result.get("target_changed"):
            judgement = "신규 대상처 확인"
        elif status in (
            "MULTIPLE_MATCH_REVIEW",
            "SAME_STORE_REVIEW",
            "REPLACEMENT_NEEDED",
            "REPLACEMENT_REVIEW",
            "NO_REPLACEMENT_CANDIDATE",
            "REPLACEMENT_SEARCH_FAIL"
        ):
            judgement = "대상처 확인"
        elif result.get("review") or reasons:
            judgement = "확인 필요"
        else:
            judgement = "성공"
        auto = []
        if result.get("store_name_typo"):
            auto.append("대상처명 표기")
        if result.get("menu_auto_match"):
            auto.append("메뉴명 표기")
        if result.get("address_auto_match"):
            auto.append("주소 표기")
        min_order = delivery.get("min_order")
        candidates = replacement.get("candidates") or result.get("candidates") or []
        notes = result.get("notes") or ""
        if isinstance(notes, list):
            notes = ", ".join(notes)
        data = {
            "기록일": record["time"],
            "로그ID": log_id,
            "지역": record["region"],
            "주소번호": record["address_index"],
            "조사주소": record["address"],
            "엑셀행": store["row"],
            "대상처": store["store"],
            "조사판정": judgement,
            "확인사유": ", ".join(reasons),
            "자동통과 항목": ", ".join(auto),
            "메뉴 확인/대체": (
                result.get("menu_auto_name")
                or menu_recommendation.get("menu")
                or store.get("menu")
            ),
            "가게 최소주문금액": (
                min_order if delivery.get("store_fee") is not None else None
            ),
            "가게배달비": delivery.get("store_fee"),
            "알뜰 최소주문금액": (
                min_order if delivery.get("saver_fee") is not None else None
            ),
            "알뜰배달비": delivery.get("saver_fee"),
            "한집 최소주문금액": (
                min_order if delivery.get("one_fee") is not None else None
            ),
            "한집배달비": delivery.get("one_fee"),
            "비고": notes,
            "현재 대표자": information.get("owner"),
            "현재 사업자주소": information.get("address"),
            "현재 가게주소": information.get("store_address"),
            "전체진행률(%)": record.get("progress"),
            "기존 메뉴": store.get("menu"),
            "대상처 검색 후보": format_candidates(result.get("candidates")),
            "신규 대상처 추천": (
                recommendation.get("store")
                or (result.get("new_store") if result.get("target_changed") else "")
            ),
            "신규 대상처 후보 상세": format_candidates(candidates),
            "메뉴 추천": (
                menu_recommendation.get("menu")
                or result.get("menu_auto_name")
            ),
            "메뉴 후보 상세": format_candidates(result.get("menu_candidates")),
            "상태 코드": status,
            "조사월": SURVEY_MONTH,
            "조사연도": SURVEY_YEAR
        }
        for title in data:
            if title not in columns:
                col = log_ws.max_column + 1
                log_ws.cell(1, col, title)
                columns[title] = col
        row_col = columns["엑셀행"]
        current_row = str(store["row"])
        for old_row in range(log_ws.max_row, 1, -1):
            if str(log_ws.cell(old_row, row_col).value) == current_row:
                existing_ids.discard(log_ws.cell(old_row, columns["로그ID"]).value)
                log_ws.delete_rows(old_row)
        target_row = log_ws.max_row + 1
        for title, value in data.items():
            log_ws.cell(target_row, columns[title], value)
        existing_ids.add(log_id)
        added += 1
        format_log_row(log_ws, target_row, [log_ws.cell(1, col).value for col in range(1, log_ws.max_column + 1)])
    log_ws.auto_filter.ref = (f"A1:{get_column_letter(log_ws.max_column)}{max(log_ws.max_row, 1)}")
    return added


BLUESTACKS_DIR = Path(r"C:\Program Files\BlueStacks_nxt")


def restart_bluestacks():
    global d
    player = BLUESTACKS_DIR / "HD-Player.exe"
    if os.name != "nt" or not player.exists():
        raise RuntimeError("Windows 또는 블루스택 실행 경로 확인 필요")
    command = (
        "$p = Get-CimInstance Win32_Process "
        "-Filter \"Name = 'HD-Player.exe'\"; "
        "$p | Select-Object ProcessId,CommandLine "
        "| ConvertTo-Json -Compress"
    )
    result = subprocess.run(["powershell", "-NoProfile", "-Command", command], capture_output=True, text=True, timeout=15)
    if result.returncode != 0:
        raise RuntimeError("블루스택 프로세스 확인 실패")
    processes = json.loads(result.stdout) if result.stdout.strip() else []
    if isinstance(processes, dict):
        processes = [processes]
    if len(processes) != 1:
        raise RuntimeError("블루스택 인스턴스를 정확히 1개 실행해야 합니다.")
    process = processes[0]
    instance = "Pie64"
    pid = process["ProcessId"]
    print("블루스택 인스턴스:", instance)
    print("프로세스 ID:", pid)
    serial = d.serial
    package = d.app_current()["package"]
    print("블루스택 종료:", instance)
    stopped = subprocess.run(["taskkill", "/F", "/PID", str(pid), "/T"], capture_output=True, text=True, timeout=20)
    if stopped.returncode != 0:
        raise RuntimeError("블루스택 종료 실패")
    time.sleep(3)
    print("블루스택 재실행")
    subprocess.Popen([str(player), "--instance", instance], stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    deadline = time.monotonic() + 150
    while time.monotonic() < deadline:
        try:
            new_d = u2.connect(serial)
            new_d.info
            new_d.app_start(package)
            if new_d.app_current().get("package") == package:
                new_d.dump_hierarchy()
                d = new_d
                if go_home():
                    print("블루스택 재연결 완료")
                    return True
        except Exception:
            pass
        time.sleep(3)
    raise RuntimeError("블루스택 재연결 실패 - 다음 조사 중단")


class LogTee:
    def __init__(self, screen, buffer):
        self.screen = screen
        self.buffer = buffer
    def write(self, text):
        self.screen.write(text)
        self.buffer.write(text)
    def flush(self):
        self.screen.flush()
        self.buffer.flush()


def remember_region(region):
    for stores in region_groups[region].values():
        for store in stores:
            r = store["row"]
            SURVEY_SNAPSHOT[r] = {col: (ws[f"{col}{r}"].value, copy(ws[f"{col}{r}"].font)) for col in snapshot_cols}


def save_survey_checkpoint(book, path):
    """완료된 주소지 내용을 먼저 별도 파일에 저장하고, 잠긴 결과파일은 안전하게 재시도한다."""
    path = Path(path)
    temp_file = path.with_name(path.stem + "_저장중.xlsx")
    book.save(temp_file)
    for attempt in range(12):
        try:
            os.replace(temp_file, path)
            return
        except PermissionError as exc:
            if attempt == 11:
                raise PermissionError(
                    f"결과 Excel이 사용 중이거나 잠겨 있어 저장하지 못했습니다: {path}\n"
                    f"조사 내용은 다음 복구용 임시 Excel에 보존되어 있습니다: {temp_file}\n"
                    "Excel에서 결과 파일을 닫고, 기존 작업 이어하기를 사용하세요. "
                    "저장중.xlsx를 삭제하거나 새 조사 초기화를 누르지 마세요."
                ) from exc
            time.sleep(0.4 + 0.2 * attempt)


# --- 15. 조사로그 및 저장 보조 종료 ---


# ============================================================================
# 16. 지역 단위 조사
# 주소별 순차 조사와 진행 결과 집계.
# ============================================================================

@_debug_exception("지역조사_예외")
def survey_region(SURVEY_REGION, show_header=True, overall_offset=0, overall_total=None):
    if SURVEY_REGION not in region_groups:
        raise ValueError(f"조사할 수 없는 지역입니다: {SURVEY_REGION}\n가능 지역: {sorted(region_groups.keys())}")
    region_addresses = region_groups[SURVEY_REGION]
    region_address_total = len(region_addresses)
    region_total = sum(len(stores) for stores in region_addresses.values())
    if overall_total is None:
        overall_total = region_total
    success = 0
    failed = 0
    processed = 0
    review_needed = []
    auto_passed = []
    replacement_queue = []
    survey_records = []
    incomplete_addresses = set()

    if show_header:
        print("\n==============================")
        print("조사 지역:", SURVEY_REGION)
        print("주소지:", region_address_total, "개")
        print("조사 대상:", region_total, "개")
        print("==============================")

    for address_index, (address, stores) in enumerate(region_addresses.items(), 1):
        _debug_begin(region=SURVEY_REGION, address=address)
        print("\n\n################################")
        print(f"[주소 {address_index}/{region_address_total}]", address)
        print("대상처:", len(stores), "개")
        print("################################")

        # 1. 홈 복귀 및 조사 주소 설정
        def restore_address(reset_address=True):
            for attempt in range(2):
                print(f"홈 복귀 및 주소 설정 시도: {attempt + 1}/2")
                try:
                    if not go_home():
                        print("홈 복귀 실패 → 재시도")
                        continue
                    if not reset_address and not globals().get('_home_app_restarted', False):
                        print("동일 조사주소 유지 → 주소 재설정 생략")
                        return True
                    if set_address(address):
                        return True
                    reset_address = True
                    print("주소 설정 실패 → 재시도")
                except Exception as e:
                    print("홈 복귀/주소 설정 오류:", type(e).__name__, str(e))
            return False

        if not restore_address():
            print("주소 복구 최종 실패 → 해당 주소 미완료, 다음 주소 진행")
            incomplete_addresses.add(address)
            for store in stores:
                review_needed.append({"row": store["row"], "store": store["store"], "reason": "주소 설정 실패 - 미조사"})
            continue

        # 2. 대상처 순차 조사
        previous_result = None
        for i, store in enumerate(stores):
            _debug_begin(region=SURVEY_REGION, address=address, row=store.get("row"), store_name=store.get("store"))
            if i > 0:
                need_address = previous_result is None or previous_result.get("status") != "FOUND"
                need_home = need_address or previous_result.get("requires_home", False)

                if not need_home:
                    try:
                        if previous_result.get("on_search_results", False):
                            print("추가 조사 종료 화면 유지 → 현재 검색결과 사용")
                        else:
                            d.press("back")
                        search = d.xpath('//*[@clickable="true" and (contains(@text,"검색") or contains(@content-desc,"검색"))]')
                        box = d(className="android.widget.EditText")
                        if not box.exists and not search.wait(timeout=2):
                            print("검색창 확인 실패 → 홈 복귀")
                            need_home = True
                    except Exception as e:
                        print("검색창 복귀 오류:", type(e).__name__, str(e))
                        need_home = True
                else:
                    print("직전 조사 미진입/보류 → 홈에서 재검색")

                if need_home and not restore_address(reset_address=need_address):
                    print("화면 복구 최종 실패 → 남은 대상처 미조사, 다음 주소 진행")
                    incomplete_addresses.add(address)
                    for pending_store in stores[i:]:
                        review_needed.append({"row": pending_store["row"], "store": pending_store["store"], "reason": "화면 복구 실패 - 미조사"})
                    break

            try:
                result = survey_one_with_review(store, ws, address)
                if result is None:
                    raise RuntimeError("조사 결과 없음")
            except Exception as e:
                print("개별 대상처 조사 오류:", type(e).__name__, str(e))
                result = {"status": "TECHNICAL_FAIL",
                          "review": True,
                          "row": store["row"],
                          "store": store["store"],
                          "reason": f"조사 오류: {type(e).__name__}: {e}",
                          "candidates": []}

            previous_result = result
            write_review_note(ws, store["row"], result)
            survey_records.append({
                "log_id": f"{SURVEY_YEAR}_{SURVEY_MONTH}_{SURVEY_REGION}_{store['row']}_{datetime.now():%Y%m%d%H%M%S%f}",
                "time": datetime.now(),
                "region": SURVEY_REGION,
                "address_index": address_index,
                "address": address,
                "store": store.copy(),
                "result": result,
                "progress": round((overall_offset + processed + 1) / overall_total * 100, 1)})
            processed += 1

            if result.get("store_name_typo"):
                auto_passed.append({"row": store["row"],
                                    "store": store["store"],
                                    "reason": "대상처명 표기 차이 자동통과",
                                    "old_store_name": result.get("store_name_excel"),
                                    "new_store_name": result.get("store_name_baemin")})
            if result.get("menu_auto_match"):
                auto_passed.append({"row": store["row"],
                                    "store": store["store"],
                                    "reason": "메뉴명 표기 차이 자동통과",
                                    "old_menu_name": store["menu"],
                                    "new_menu_name": result.get("menu_auto_name"),
                                    "menu_auto_similarity": result.get("menu_auto_similarity", 0.0)})
            if result.get("address_auto_match"):
                auto_passed.append({"row": store["row"],
                                    "store": store["store"],
                                    "reason": "주소 표기 차이 자동통과",
                                    "old_address_text": result.get("old_address"),
                                    "new_address_text": result.get("new_address"),
                                    "address_auto_similarity": result.get("address_similarity", 0.0)})

            # 3. 조사 결과 판정
            if result.get("status") == "TECHNICAL_FAIL":
                failed += 1
                incomplete_addresses.add(address)
                review_needed.append({"row": store["row"],
                                      "store": store["store"],
                                      "reason": result.get("reason", "기술적 조사 실패"),
                                      "candidates": result.get("candidates", [])})
                print("기술 오류 → 대상처 보류, 다음 대상처 진행:", store["store"])

            elif result.get("status") == "REPLACEMENT_NEEDED":
                failed += 1
                replacement_queue.append({"row": store["row"],
                                          "store": store["store"],
                                          "category": store["category"],
                                          "item": store["item"],
                                          "old_menu": store["menu"]})
                print("신규 대상처 탐색 필요:", store["store"])

            elif result.get("review"):
                failed += 1
                review_needed.append({"row": store["row"],
                                      "store": store["store"],
                                      "reason": result.get("reason", "사람 확인 필요"),
                                      "candidates": result.get("candidates", [])})

            else:
                needs_review = False
                if result.get("target_changed"):
                    needs_review = True
                    review_needed.append({"row": store["row"],
                                          "store": store["store"],
                                          "reason": "신규 대상처 확인",
                                          "change_reason": "기존 대상처 없음",
                                          "old_store": result["old_store"],
                                          "new_store": result["new_store"],
                                          "replacement_candidates": (result.get("replacement_result") or {}).get("candidates", []),
                                          "replacement_recommendation": (result.get("replacement_result") or {}).get("recommendation"),
                                          "menu_exists": result.get("menu_exists"),
                                          "old_menu": store["menu"],
                                          "menu_candidates": result.get("menu_candidates", []),
                                          "menu_recommendation": result.get("menu_recommendation"),
                                          "delivery": result.get("delivery", {}),
                                          "information": result.get("information", {}),
                                          "new_address": result.get("new_address")})
                if result.get("menu_exists") is False and not result.get("target_changed"):
                    needs_review = True
                    review_needed.append({"row": store["row"],
                                          "store": store["store"],
                                          "reason": "기존 메뉴 검색 안 됨",
                                          "category": ws[f'D{store["row"]}'].value,
                                          "menu_category": ws[f'E{store["row"]}'].value,
                                          "old_menu": store["menu"],
                                          "menu_candidates": result.get("menu_candidates", []),
                                          "menu_recommendation": result.get("menu_recommendation")})
                    print("조사 실패(메뉴 확인 필요):", store["store"])
                if result.get("address_review"):
                    needs_review = True
                    review_needed.append({"row": store["row"],
                                          "store": store["store"],
                                          "reason": "사업자주소 불일치 - " + result.get("address_review_reason", ""),
                                          "old_address": result["old_address"],
                                          "new_address": result["new_address"],
                                          "address_similarity": result.get("address_similarity", 0.0)})
                if needs_review:
                    failed += 1
                else:
                    success += 1

            overall_processed = overall_offset + processed
            progress_pct = overall_processed / overall_total * 100 if overall_total else 0
            print(f"[전체 {overall_processed}/{overall_total} | {progress_pct:.1f}%] 지역 {SURVEY_REGION} {processed}/{region_total} | 주소 {address_index}/{region_address_total} | 성공 {success} | 확인/실패 {failed}")

    # 4. 지역 조사 종료
    auto_passed_rows = len({item["row"] for item in auto_passed})
    incomplete_list = [address for address in region_addresses if address in incomplete_addresses]
    print("\n==============================")
    print("지역 조사 종료")
    print("==============================")
    print("조사 지역:", SURVEY_REGION)
    print("주소지:", region_address_total)
    print("전체 대상:", region_total)
    print("처리:", processed)
    print("성공:", success)
    print("사람 확인/실패:", failed)
    print("미완료 주소:", len(incomplete_list))
    print("------------------------------")
    print("자동통과:", auto_passed_rows)
    return {"region": SURVEY_REGION,
            "total": region_total,
            "processed": processed,
            "success": success,
            "failed": failed,
            "review_needed": review_needed,
            "auto_passed": auto_passed,
            "replacement_queue": replacement_queue,
            "incomplete_addresses": incomplete_list,
            "records": survey_records}


# --- 16. 지역 단위 조사 종료 ---


# ============================================================================
# 17. Streamlit 연동 및 실행
# 선택 조사, 환경 설정, 전체·조합 조사, 중단 및 이어하기.
# ============================================================================

SURVEY_GROUPS = [
    ["경기"], ["서울", "강원", "인천"], ["경남", "전남", "제주"],
    ["경북", "충북", "세종"], ["부산", "광주", "대구", "울산"],
    ["전북", "충남", "대전"]
]


PUBLIC_REGIONS = set().union(*map(set, SURVEY_GROUPS))


def _read_targets(mode, target, workbook):
    """Read requested survey targets without modifying Excel or connecting to Android."""
    sheet = workbook["조사자료(rawdata)"]
    available = {}
    for row, values in enumerate(sheet.iter_rows(min_row=8, min_col=6, max_col=9, values_only=True), 8):
        reg = str(values[0] or "").strip()
        addr = str(values[2] or "").strip()
        name = str(values[3] or "").strip()
        if reg in PUBLIC_REGIONS and addr and name:
            available[row] = (reg, addr, name)
    if mode in ("전체", "조합"):
        if mode == "전체":
            numbers = list(range(1, 7))
        else:
            raw = target if isinstance(target, (list, tuple)) else [target]
            if not raw or any(type(n) is not int or n not in range(1, 7) for n in raw):
                raise ValueError("조합 TARGET에는 1~6의 번호를 입력하세요. 예: [2, 4]")
            numbers = list(dict.fromkeys(raw))
        scope = {r for n in numbers for r in SURVEY_GROUPS[n-1]}
        chosen = {r: data for r, data in available.items() if data[0] in scope}
        if len(available) != 745:
            raise ValueError(f"원본 전체조사 조건은 745개입니다. 현재 {len(available)}개이므로 조합/전체조사를 중단합니다.")
        return chosen, numbers
    if mode == "행":
        raw = target if isinstance(target, (list, tuple)) else [target]
        if not raw or any(type(n) is not int or n < 8 for n in raw):
            raise ValueError("행 TARGET에는 8 이상의 Excel 행 번호를 입력하세요. 예: [486]")
        requested = list(dict.fromkeys(raw))
        missing = [r for r in requested if r not in available]
        if missing:
            raise ValueError(f"조사표에서 대상처가 확인되지 않는 행: {missing}")
        chosen = {r: available[r] for r in requested}
    elif mode == "대상처":
        name = str(target or "").strip()
        found = {r: data for r, data in available.items() if data[2] == name}
        if not found:
            raise ValueError(f"조사표에 대상처 이름이 없습니다: {name}")
        if len(found) != 1:
            raise ValueError(f"같은 이름이 {len(found)}개입니다. Excel 행을 지정하세요: {list(found)}")
        chosen = found
    elif mode == "주소":
        address = str(target or "").strip()
        chosen = {r: data for r, data in available.items() if data[1] == address}
    elif mode in ("지역", "여러지역"):
        names = [target] if mode == "지역" else target
        if not isinstance(names, (list, tuple)):
            raise ValueError("여러지역 TARGET은 ['대전', '세종'] 형태로 입력하세요.") if mode == "여러지역" else ValueError("지역명을 입력하세요.")
        names = [str(n).strip() for n in names]
        bad = [n for n in names if n not in PUBLIC_REGIONS]
        if bad:
            raise ValueError(f"조사 가능 지역이 아닙니다: {bad}")
        chosen = {r: data for r, data in available.items() if data[0] in names}
    else:
        raise ValueError("MODE는 행, 대상처, 주소, 지역, 여러지역, 조합, 전체 중 하나를 입력하세요.")
    if not chosen:
        raise ValueError(f"조건에 맞는 조사 대상처가 없습니다: MODE={mode}, TARGET={target}")
    return chosen, None


def _selection_groups(chosen):
    """Make region → address → store subset from the initialized original groups."""
    requested = set(chosen)
    chosen_groups = {}
    for region in SURVEY_GROUPS:
        for name in region:
            if name not in region_groups:
                continue
            for address, stores in region_groups[name].items():
                subset = [store for store in stores if store["row"] in requested]
                if subset:
                    chosen_groups.setdefault(name, {})[address] = subset
    actual = {store["row"] for addresses in chosen_groups.values() for stores in addresses.values() for store in stores}
    if actual != requested:
        raise ValueError(f"선택된 조사 행이 초기화한 Excel과 다릅니다: {sorted(requested - actual)}")
    return chosen_groups


def _run_selection(chosen, result_file):
    """Call unchanged survey_region and append_log_to_sheet per selected address."""
    global wb, ws
    subset_groups = _selection_groups(chosen)
    total = len(chosen)
    processed = success = failed = 0
    output = Path(result_file)
    for region, addresses in subset_groups.items():
        for address, stores in addresses.items():
            original = region_groups[region]
            region_groups[region] = {address: stores}
            try:
                result = survey_region(region, overall_offset=processed, overall_total=total)
            finally:
                region_groups[region] = original
            records = result["records"]
            if result["processed"] != len(stores) or len(records) != len(stores):
                raise RuntimeError(f"완료되지 않은 주소지는 저장하지 않습니다: {region} / {address} (대상 {len(stores)}, 로그 {len(records)})")
            if any(rec.get("result") is None or "TECHNICAL_FAIL" in str((rec.get("result") or {}).get("status", "")) for rec in records):
                raise RuntimeError(f"기술적 실패로 주소지 저장 보류: {region} / {address}")
            added = append_log_to_sheet(book=wb, records=records)
            if added != len(stores):
                raise RuntimeError(f"조사로그 개수 불일치: {region}/{address}: {added}/{len(stores)}")
            save_survey_checkpoint(wb, output)
            processed += result["processed"]
            success += result["success"]
            failed += result["failed"]
            print(f"주소지 저장 완료: {region} / {address} ({processed}/{total})")
    print(f"조사 종료: 총 {total}, 처리 {processed}, 자동처리 {success}, 사람 확인/실패 {failed}")
    print("결과 파일:", output)
    return {"output_file": str(output), "processed": processed, "success": success, "review_or_failed": failed}


def _setup_data(month, file, output_file, new_survey, year=2026):
    global SURVEY_MONTH, SURVEY_YEAR, FILE, OUTPUT_FILE, NEW_SURVEY
    global SHEET_NAME, PREV_COLS, CURR_COLS, RESULT_COLS, wb, ws, groups, region_groups, EXCLUDED_REGIONS
    SURVEY_MONTH = month
    SURVEY_YEAR = year
    FILE = str(file)
    OUTPUT_FILE = str(output_file)
    NEW_SURVEY = new_survey
    SHEET_NAME = "조사자료(rawdata)"
    # 다운로드/실제 조사는 전월 M:R, 당월 S:X, 결과 Y:AD인 2개월 조사표를 사용한다.
    PREV_COLS = CURR_COLS = RESULT_COLS = None
    if Path(FILE).resolve() == Path(OUTPUT_FILE).resolve():
        raise ValueError("FILE과 OUTPUT_FILE은 서로 다른 파일이어야 합니다.")
    output_exists = Path(OUTPUT_FILE).exists()
    if output_exists and not NEW_SURVEY:
        # 구버전 연간 결과도 기존 조사기록을 지키면서 2개월 조사표로 전환.
        recover_and_restore_output(FILE, OUTPUT_FILE, SURVEY_YEAR, SURVEY_MONTH)
    if NEW_SURVEY or not output_exists:
        if output_exists:
            answer = input("새 조사 시작: 기존 OUTPUT_FILE의 조사내용도 FILE 기준으로 바뀝니다. " "기존 결과는 자동 백업됩니다. 진행하려면 '초기화' 입력: ")
            if answer.strip() != "초기화":
                NEW_SURVEY = False
                raise RuntimeError("새 조사 초기화를 취소했습니다. 기존 파일은 유지됩니다.")
            backup_path = Path(OUTPUT_FILE).with_name(
                Path(OUTPUT_FILE).stem
                + "_초기화전백업_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f")
                + Path(OUTPUT_FILE).suffix
            )
            copy2(OUTPUT_FILE, backup_path)
            print("기존 결과 파일 백업:", backup_path)
        if output_exists:
            # 초기화를 명시한 경우만 별도 백업 후 전월/당월 양식으로 교체.
            temp_output = Path(OUTPUT_FILE).with_name(
                Path(OUTPUT_FILE).stem + "_new_" + datetime.now().strftime("%Y%m%d%H%M%S%f") + ".xlsx"
            )
            try:
                create_monthly_file(FILE, temp_output, SURVEY_YEAR, SURVEY_MONTH)
                os.replace(temp_output, OUTPUT_FILE)
            finally:
                temp_output.unlink(missing_ok=True)
        else:
            create_monthly_file(FILE, OUTPUT_FILE, SURVEY_YEAR, SURVEY_MONTH)
        wb = load_workbook(OUTPUT_FILE)
        NEW_SURVEY = False
        print("전월·당월 조사표 생성 (M:R / S:X / Y:AD):", OUTPUT_FILE)
    else:
        validate_output(OUTPUT_FILE, SURVEY_YEAR, SURVEY_MONTH)
        wb = load_workbook(OUTPUT_FILE)
        print("기존 전월·당월 조사 이어하기 - 조사로그 유지:", OUTPUT_FILE)
    ws = wb[SHEET_NAME]
    PREV_COLS, CURR_COLS, RESULT_COLS = survey_columns(ws, SURVEY_YEAR, SURVEY_MONTH)
    if (PREV_COLS['store_min'], CURR_COLS['store_min'], RESULT_COLS['change']) != ('M', 'S', 'Y') or _full_year_source(ws):
        raise ValueError('결과 파일은 전월 M:R, 당월 S:X, 변동사항 Y:AD인 2개월 양식이어야 합니다.')
    ws['B2'] = f'{SURVEY_YEAR}년 {SURVEY_MONTH}월 외식배달비 조사'
    ws['Y5'] = f'{SURVEY_YEAR}.{SURVEY_MONTH}월 배달비 변동사항'
    print("조사월:", SURVEY_MONTH)
    print("전월 열:", PREV_COLS)
    print("당월 열:", CURR_COLS)
    print("결과 열:", RESULT_COLS)
    print("파일 불러오기 완료:", OUTPUT_FILE)

    groups = defaultdict(list)
    region_groups = defaultdict(lambda: defaultdict(list))
    EXCLUDED_REGIONS = {"전국", "중앙"}
    for row in range(8, ws.max_row + 1):
        region = ws[f"F{row}"].value
        address = ws[f"H{row}"].value
        store_name = ws[f"I{row}"].value
        if not address or not store_name:
            continue
        store_data = {
            "row": row,
            "category": ws[f"D{row}"].value,
            "item": ws[f"E{row}"].value,
            "store": store_name,
            "owner": ws[f"J{row}"].value,
            "business_address": ws[f"K{row}"].value,
            "menu": ws[f"L{row}"].value
        }
        groups[address].append(store_data)
        if region:
            region = str(region).strip()
            if region not in EXCLUDED_REGIONS:
                region_groups[region][address].append(store_data)
    gyeonggi = list(region_groups["경기"].items())
    mid = (len(gyeonggi) + 1) // 2
    region_groups["경기1"] = dict(gyeonggi[:mid])
    region_groups["경기2"] = dict(gyeonggi[mid:])
    for region in ["경기1", "경기2"]:
        addresses = region_groups[region]
        count = sum(len(stores) for stores in addresses.values())
        print(f"{region}: 주소지 {len(addresses)}개 / 대상처 {count}개")


def _connect(bluestacks_dir):
    """Start BlueStacks' bundled ADB and connect automatically (no terminal needed).

    Do not guess an ADB port or silently choose among multiple devices.
    BlueStacks must already be running, with ADB enabled in its settings.
    """
    global d, BLUESTACKS_DIR
    BLUESTACKS_DIR = Path(bluestacks_dir).expanduser()
    print("BlueStacks 연결 준비:", BLUESTACKS_DIR)

    if os.name != "nt":
        raise RuntimeError("BlueStacks 자동 연결은 Windows 환경에서 실행해야 합니다.")

    adb_exe = BLUESTACKS_DIR / "HD-Adb.exe"
    if not adb_exe.is_file():
        raise FileNotFoundError(
            f"BlueStacks ADB 실행 파일을 찾지 못했습니다: {adb_exe}\n"
            "BLUESTACKS_DIR을 실제 BlueStacks 설치 폴더로 설정하세요."
        )

    def run_adb(command):
        try:
            completed = subprocess.run(
                [str(adb_exe), command],
                capture_output=True, text=True, timeout=25,
                errors="replace",
            )
        except (OSError, subprocess.TimeoutExpired) as exc:
            raise RuntimeError(f"BlueStacks ADB '{command}' 실행 실패: {exc}") from exc
        if completed.returncode != 0:
            detail = (completed.stderr or completed.stdout).strip()
            raise RuntimeError(
                f"BlueStacks ADB '{command}' 명령 실패 (종료 코드 {completed.returncode}): {detail}"
            )
        return completed.stdout

    print("BlueStacks ADB 서버 자동 시작 중...")
    run_adb("start-server")
    device_output = run_adb("devices")
    devices = []
    unavailable = []
    for line in device_output.splitlines():
        parts = line.split()
        if len(parts) < 2 or parts[0] == "List" or parts[0].startswith("*"):
            continue
        serial, state = parts[0], parts[1]
        if state == "device":
            devices.append(serial)
        elif state in ("offline", "unauthorized"):
            unavailable.append((serial, state))

    if not devices:
        details = ", ".join(f"{s}({state})" for s, state in unavailable)
        suffix = f"\n현재 표시된 기기 상태: {details}" if details else ""
        raise RuntimeError(
            "BlueStacks ADB에서 연결된 Android 기기를 찾지 못했습니다.\n"
            "BlueStacks 5 인스턴스가 실행 중인지, 설정에서 ADB(안드로이드 디버그 브리지)가 "
            "활성화되어 있는지 확인하세요.\n"
            "연결 준비는 코드가 자동으로 수행하므로 터미널 명령을 직접 입력할 필요는 없습니다."
            + suffix
        )
    if len(devices) > 1:
        raise RuntimeError(
            "ADB 기기가 여러 개 연결되어 있어 안전하게 대상을 결정할 수 없습니다: "
            + ", ".join(devices)
            + "\n조사할 BlueStacks 인스턴스 하나만 실행한 뒤 다시 시도하세요."
        )

    serial = devices[0]
    print("ADB 기기 발견:", serial)
    try:
        connection = u2.connect(serial)
        screen_size = connection.window_size()
    except Exception as exc:
        raise RuntimeError(
            f"ADB에서 {serial} 기기를 찾았지만 uiautomator2 연결에 실패했습니다: {exc}"
        ) from exc
    d = connection
    print("BlueStacks 연결 완료 / 화면 크기:", screen_size)


def _run_group_survey(group_numbers):
    """Original 5-3 flow; only group loop accepts a list, not a contiguous range."""
    global wb, ws, PREV_COLS, CURR_COLS, RESULT_COLS
    START_GROUP = min(group_numbers)
    END_GROUP = max(group_numbers)
    SURVEY_GROUPS = [
        ["경기"],
        ["서울", "강원", "인천"],
        ["경남", "전남", "제주"],
        ["경북", "충북", "세종"],
        ["부산", "광주", "대구", "울산"],
        ["전북", "충남", "대전"]
    ]
    PROGRESS_SHEET = "자동조사진행"
    TEMP_REGION_KEY = "__자동전체조사__"

    # 1. 실행 전 검사
    source = Path(OUTPUT_FILE)
    RUN_FILE = source.with_name(source.stem + "_자동전체조사.xlsx")
    if not source.exists():
        raise FileNotFoundError(f"원본 조사 파일이 없습니다: {source}")
    if not 1 <= START_GROUP <= END_GROUP <= len(SURVEY_GROUPS):
        raise ValueError("START_GROUP / END_GROUP 설정 오류")
    if TEMP_REGION_KEY in region_groups:
        raise RuntimeError("임시 조사 지역명이 이미 존재합니다. " "region_groups를 확인하세요.")
    for group in SURVEY_GROUPS:
        for region in group:
            if region not in region_groups:
                raise ValueError(f"조사 지역 정보가 없습니다: {region}")
    total = sum(len(stores) for group in SURVEY_GROUPS for region in group for stores in region_groups[region].values())
    print("전체 자동 조사 준비")
    print("전체 대상처:", total)
    print("조사 조합:", START_GROUP, "~", END_GROUP)
    print("결과 파일:", RUN_FILE)
    if total != 745:
        raise RuntimeError(f"예상 대상처 745개와 실제 {total}개가 다릅니다. " "region_groups를 확인하세요.")

    # 2. 결과 파일 준비
    if not RUN_FILE.exists():
        copy2(source, RUN_FILE)
        print("\n새 전체 조사 파일 생성")
    else:
        print("\n기존 전체 조사 파일에서 이어하기")
    run_wb = load_workbook(RUN_FILE)
    run_ws = run_wb[SHEET_NAME]
    PREV_COLS, CURR_COLS, RESULT_COLS = survey_columns(run_ws, SURVEY_YEAR, SURVEY_MONTH)
    if PROGRESS_SHEET not in run_wb.sheetnames:
        progress_ws = run_wb.create_sheet(PROGRESS_SHEET)
        progress_ws.append(["지역", "주소지", "대상처수", "상태", "완료시각"])
    else:
        progress_ws = run_wb[PROGRESS_SHEET]

    # 3. 기존 완료 주소지 확인
    done = {}
    for values in progress_ws.iter_rows(
        min_row=2,
        values_only=True
    ):
        if not values or not values[0]:
            continue
        region, address, count, status = values[:4]
        if status == "DONE":
            key = (region, address)
            if region not in region_groups:
                raise RuntimeError(f"완료 기록에 없는 지역이 있습니다: {region}")
            if address not in region_groups[region]:
                raise RuntimeError(f"완료 기록에 없는 주소지가 있습니다: " f"{region} / {address}")
            expected = len(region_groups[region][address])
            if count != expected:
                raise RuntimeError(f"완료 기록의 대상처 수 불일치: " f"{region} / {address} " f"(기록 {count}, 현재 {expected})")
            if key in done:
                raise RuntimeError(f"완료 기록 중복: {region} / {address}")
            done[key] = count
    completed = sum(done.values())
    print("이전 완료 대상처:", completed)
    print("남은 대상처:", total - completed)
    original_wb = wb
    original_ws = ws
    wb = run_wb
    ws = run_ws
    start_time = time.monotonic()
    newly_completed = 0
    restart_count = 0
    group_results = {}
    try:

        # 4. 지역 조합 순회
        for group_no in group_numbers:
            regions = SURVEY_GROUPS[group_no - 1]
            pending = []
            for region in regions:
                for address, stores in region_groups[region].items():
                    if (region, address) not in done:
                        pending.append((region, address, stores))
            if not pending:
                print(
                    f"\n[조합 {group_no}/6] "
                    "전체 완료된 조합 → 건너뜀"
                )
                continue
            group_total = sum(len(stores) for _, _, stores in pending)
            print(f"[조합 {group_no}/6] 조사 시작")
            print("지역:", ", ".join(regions))
            print("남은 주소지:", len(pending))
            print("남은 대상처:", group_total)
            print("전체 진행:", f"{completed}/{total}")

            # 5. 블루스택 재시작
            if group_no > 1:
                print("\n===== 블루스택 자동 재시작 =====")
                restart_start = time.monotonic()
                restart_bluestacks()
                restart_elapsed = (time.monotonic() - restart_start)
                restart_count += 1
                print(f"블루스택 재시작 완료: " f"{restart_elapsed:.1f}초")
            group_start = time.monotonic()
            group_processed = 0
            group_success = 0
            group_failed = 0

            # 6. 지역별 주소지 조사
            for region in regions:
                addresses = list(region_groups[region].items())
                for address_index, (address, stores) in enumerate(
                    addresses,
                    1
                ):
                    if (region, address) in done:
                        print(
                            f"\n완료 주소지 건너뜀: "
                            f"{region} / {address}"
                        )
                        continue
                    print("지역:", region)
                    print("주소지:", f"{address_index}/{len(addresses)}")
                    print("주소:", address)
                    print("대상처:", len(stores))
                    region_groups[TEMP_REGION_KEY] = {address: stores}
                    try:
                        result = survey_region(TEMP_REGION_KEY, overall_offset=completed, overall_total=total)
                    finally:
                        region_groups.pop(TEMP_REGION_KEY, None)

                    # 7. 조사 결과 검증
                    processed = result["processed"]
                    records = result["records"]
                    if (
                        processed != len(stores)
                        or len(records) != len(stores)
                    ):
                        raise RuntimeError(
                            f"조사 건수 불일치: "
                            f"{region} / {address} "
                            f"(대상 {len(stores)}, "
                            f"처리 {processed}, "
                            f"로그 {len(records)})"
                        )
                    technical_failures = [rec for rec in records if "TECHNICAL_FAIL" in str(rec)]
                    if technical_failures:
                        print("\n기술 오류 발견")
                        print("지역:", region)
                        print("주소지:", address)
                        print("기술 오류 건수:", len(technical_failures))
                        raise RuntimeError(f"기술 오류 발생 - " f"주소지 미완료: {region} / {address}")

                    # 8. 조사로그 기록
                    for rec in records:
                        rec["region"] = region
                        rec["address_index"] = address_index
                    added = append_log_to_sheet(book=run_wb, records=records)
                    if added != len(stores):
                        raise RuntimeError(f"조사로그 기록 건수 불일치: " f"{region} / {address} " f"(예상 {len(stores)}, 기록 {added})")
                    progress_ws.append([region, address, len(stores), "DONE", datetime.now().strftime("%Y-%m-%d %H:%M:%S")])

                    # 9. 주소지별 엑셀 저장
                    save_survey_checkpoint(run_wb, RUN_FILE)
                    done[(region, address)] = len(stores)
                    completed += len(stores)
                    newly_completed += len(stores)
                    group_processed += processed
                    group_success += result["success"]
                    group_failed += result["failed"]
                    elapsed = (time.monotonic() - start_time)
                    print("\n===== 주소지 저장 완료 =====")
                    print("지역:", region)
                    print("주소지:", address)
                    print("처리:", processed)
                    print("성공:", result["success"])
                    print("확인/실패:", result["failed"])
                    print("전체 진행:", f"{completed}/{total}")
                    print("진행률:", f"{completed / total * 100:.1f}%")
                    print(f"누적 소요: {elapsed / 60:.1f}분")
                    print("엑셀 저장 완료")
            group_elapsed = (time.monotonic() - group_start)
            group_results[group_no] = {
                "regions": regions,
                "processed": group_processed,
                "success": group_success,
                "failed": group_failed,
                "elapsed": group_elapsed
            }
            print(f"조합 {group_no}/6 완료")
            print("지역:", ", ".join(regions))
            print("처리:", group_processed)
            print("성공:", group_success)
            print("확인/실패:", group_failed)
            print(f"조합 소요: {group_elapsed / 60:.1f}분")
            print("전체 진행:", f"{completed}/{total}")

        # 10. 전체 조사 종료
        total_elapsed = (time.monotonic() - start_time)
        print("전체 자동 조사 종료")
        print("전체 대상처:", total)
        print("누적 완료:", completed)
        print("이번 실행 조사:", newly_completed)
        print("남은 대상처:", total - completed)
        print("블루스택 재시작:", restart_count)
        print(f"이번 실행 소요: " f"{total_elapsed / 60:.1f}분")
        print("최종 결과 파일:", RUN_FILE)
        if completed == total:
            print("\n★ 745개 전체 조사 완료")
        else:
            print("\n※ 아직 미완료 대상처가 있습니다.")
    finally:
        region_groups.pop(TEMP_REGION_KEY, None)
        wb = original_wb
        ws = original_ws
        run_wb.close()


@_debug_exception("조사실행_예외")
def run_survey(month, input_file, output_file, mode, target=None,
               new_survey=False, bluestacks_dir=r"C:\Program Files\BlueStacks_nxt",
               preview_only=True, year=2026, shared_result=False):
    """Run survey with a single configuration cell. Preview mode never writes or connects."""
    prev_year, prev_month = previous_period(year, month)
    if type(preview_only) is not bool or type(new_survey) is not bool:
        raise ValueError("PREVIEW_ONLY와 NEW_SURVEY는 True 또는 False로 지정하세요.")
    input_path = Path(input_file).expanduser().resolve()
    output_path = Path(output_file).expanduser().resolve()
    if input_path == output_path:
        raise ValueError("INPUT_FILE과 OUTPUT_FILE은 다른 파일이어야 합니다.")
    if not input_path.is_file():
        raise FileNotFoundError(f"원본 Excel 파일을 찾을 수 없습니다: {input_path}")
    if not output_path.parent.is_dir():
        raise FileNotFoundError(f"결과 저장 폴더가 존재하지 않습니다: {output_path.parent}")
    if input_path.suffix.lower() != '.xlsx' or output_path.suffix.lower() != '.xlsx':
        raise ValueError("원본·결과 파일은 .xlsx 형식이어야 합니다.")
    is_full = mode in ("전체", "조합")
    full_path = output_path.with_name(output_path.stem + "_자동전체조사.xlsx")
    resurvey_path = full_path if shared_result or (mode in ("행", "대상처") and full_path.exists() and not new_survey) else output_path
    result_path = full_path if is_full else resurvey_path
    if result_path.resolve() == input_path:
        raise ValueError("실제 결과 파일이 원본 Excel과 같습니다.")
    # 조사 월의 전월이 원본 5행에 없으면 시작 전에 중단한다.
    validate_source(input_path, year, month)
    # 두 달 양식의 출력만 생성한다. 연간 입력이면 2개월 템플릿으로 변환한다.
    if result_path.exists() and not new_survey:
        validate_output(result_path, year, month)
    review_path = input_path if new_survey or not result_path.exists() else result_path
    if shared_result and not new_survey and not result_path.exists() and output_path.exists():
        validate_output(output_path, year, month)
        review_path = output_path
    sample = load_workbook(review_path, read_only=True, data_only=False)
    try:
        if "조사자료(rawdata)" not in sample.sheetnames:
            raise ValueError("'조사자료(rawdata)' 시트를 찾을 수 없습니다.")
        chosen, numbers = _read_targets(mode, target, sample)
    finally:
        sample.close()
    print(f"조사 월: {year}.{month}월 | 전월: {prev_year}.{prev_month}월 | 모드: {mode} | 선택 대상처: {len(chosen)}개")
    print("원본 파일:", input_path)
    print("결과 파일:", result_path)
    if is_full:
        print("선택 조합:", numbers)
    elif len(chosen) <= 12:
        for row, (region, address, name) in chosen.items():
            print(f"  {row}행 | {region} | {address} | {name}")
    if not new_survey and result_path.exists():
        current_book = load_workbook(result_path, read_only=True, data_only=True)
        try:
            if "조사로그" in current_book.sheetnames:
                log = current_book["조사로그"]
                headers = next(log.iter_rows(min_row=1, max_row=1, values_only=True), ())
                if "조사월" in headers:
                    index = headers.index("조사월")
                    recorded = {str(row[index]).strip() for row in log.iter_rows(min_row=2, values_only=True) if len(row) > index and row[index] is not None}
                    if recorded and recorded != {str(month)}:
                        raise ValueError(f"기존 결과 파일의 조사월 {sorted(recorded)}과 이번 조사월 {month}이 다릅니다. 결과 파일명을 바꾸거나 NEW_SURVEY를 확인하세요.")
        finally:
            current_book.close()
    print("새 조사 시작:", new_survey, "| 미리보기:", preview_only)
    if preview_only:
        print("미리보기 완료. 실제 조사를 시작하려면 PREVIEW_ONLY=False로 변경하세요.")
        return {"output_file": str(result_path), "selected_rows": list(chosen), "preview": True}
    if is_full and not Path(bluestacks_dir).exists():
        raise FileNotFoundError(f"BlueStacks 설치 경로를 확인하세요: {bluestacks_dir}")
    reset_full_file = new_survey and is_full and full_path.exists()
    if reset_full_file:
        answer = input(f"기존 전체조사 결과를 백업하고 새로 시작합니다: {full_path}  계속하려면 '초기화' 입력: ")
        if answer.strip() != "초기화":
            raise RuntimeError("새 전체조사 초기화가 취소됐습니다.")
        backup = full_path.with_name(full_path.stem + "_초기화전백업_" + datetime.now().strftime("%Y%m%d_%H%M%S_%f") + ".xlsx")
        copy2(full_path, backup)
        print("이전 전체조사 결과 백업:", backup)
    # 연결에 실패한 경우, 결과 Excel을 새로 만들거나 갱신하기 전에 중단합니다.
    _connect(bluestacks_dir)
    if shared_result and not full_path.exists() and output_path.exists():
        copy2(output_path, full_path)
    if not new_survey and result_path.exists():
        recover_and_restore_output(input_path, result_path, year, month)
    if not is_full and resurvey_path == full_path and not new_survey:
        # Reuse the existing full result workbook for direct row re-survey.
        _setup_data(month, input_path, full_path, False, year=year)
    else:
        _setup_data(month, input_path, output_path, new_survey, year=year)
    actual = _selection_groups(chosen)
    print("실행 지역:", ", ".join(actual))
    if is_full:
        if reset_full_file:
            full_path.unlink()
        _run_group_survey(numbers)
        return {"output_file": str(full_path), "selected_rows": list(chosen), "preview": False}
    return _run_selection(chosen, result_path)


# --- 17. Streamlit 연동 및 실행 종료 ---


# ============================================================================
# 18. Excel 양식 및 복구
# 원격 양식, 월별 파일 생성, 검증 및 기존 결과 복구.
# ============================================================================

REMOTE_TEMPLATE_COMMIT = '8913fed5ccfcf4f4f2a0f9687e9031b73fd66a5e'


REMOTE_TEMPLATE_URL = (
    'https://raw.githubusercontent.com/shinwltn/'
    'baemin-delivery-fee-automation/' + REMOTE_TEMPLATE_COMMIT + '/survey_template.xlsx'
)


REMOTE_TEMPLATE_SHA256 = '55347147dd5bade6ea41459d3bb621c22e0870833780ef1f7788134adc0b389f'


def load_remote_survey_template():
    """검증된 GitHub 커밋의 빈 서식을 메모리에서 읽는다. 로컬 xlsx는 필요 없다."""
    from urllib.request import Request, urlopen

    # 같은 파일이어도 CDN 캐시가 다를 수 있어 별도 URL로 1회 재확인한다.
    urls = (
        REMOTE_TEMPLATE_URL,
        REMOTE_TEMPLATE_URL + '?verified=' + REMOTE_TEMPLATE_SHA256[:16],
    )
    failures = []
    for attempt, url in enumerate(urls, 1):
        request = Request(url, headers={
            'User-Agent': 'BaeminSurvey/1.0',
            'Cache-Control': 'no-cache',
        })
        try:
            with urlopen(request, timeout=20) as response:
                data = response.read(10 * 1024 * 1024 + 1)
        except (OSError, TimeoutError) as exc:
            failures.append(f'{attempt}차 접속 실패: {type(exc).__name__}: {exc}')
            continue
        if len(data) > 10 * 1024 * 1024:
            failures.append(f'{attempt}차 크기 초과: {len(data)}바이트')
            continue
        digest = hashlib.sha256(data).hexdigest()
        if digest != REMOTE_TEMPLATE_SHA256:
            failures.append(f'{attempt}차 파일 불일치: {len(data)}바이트, SHA-256={digest}')
            continue
        print(f'[서식 불러오기] 검증된 GitHub 커밋 사용 ({len(data):,}바이트)')
        return load_workbook(io.BytesIO(data))

    raise RuntimeError(
        '검증된 GitHub 템플릿을 불러오지 못했습니다. '        '기존 조사 결과는 변경하지 않았습니다.\n' + '\n'.join(failures)
    )


MONTH_FIELDS = ('store_min', 'store_fee', 'saver_min', 'saver_fee', 'one_min', 'one_fee')


def previous_period(year, month):
    if type(year) is not int or not 2020 <= year <= 2100:
        raise ValueError('조사 연도는 2020~2100 사이의 정수여야 합니다.')
    if type(month) is not int or not 1 <= month <= 12:
        raise ValueError('조사 월은 1~12월이어야 합니다.')
    return (year - 1, 12) if month == 1 else (year, month - 1)


def month_start(sheet, year, month):
    """5행의 정확한 월 제목만 인식. '배달비 변동사항' 머리글은 무시."""
    matches, available = [], []
    for cell in sheet[5]:
        label = str(cell.value or '').strip()
        matched = re.fullmatch(r'(\d{4})\s*[.]\s*(\d{1,2})\s*월', label)
        if matched:
            y, m = map(int, matched.groups())
            if 1 <= m <= 12:
                available.append(f'{y}.{m}월')
                if (y, m) == (year, month):
                    matches.append(cell.column)
    if len(matches) != 1:
        if matches:
            raise ValueError(f'{year}.{month}월 금액 제목이 중복되어 있습니다: {matches}')
        raise ValueError(f'전월 {year}.{month}월 금액 열이 5행에 없습니다. 확인된 월: {", ".join(available) or "없음"}')
    start = matches[0]
    for offset in range(0, 6, 2):
        if ((str(sheet.cell(7, start + offset).value or '').strip() != '최소주문액')
                or (str(sheet.cell(7, start + offset + 1).value or '').strip() != '배달비')):
            raise ValueError(f'{year}.{month}월의 7행에서 최소주문액/배달비 3쌍을 확인할 수 없습니다.')
    return start


def validate_source(source, year, month):
    prev_year, prev_month = previous_period(year, month)
    book = load_workbook(source, read_only=True, data_only=True)
    try:
        if '조사자료(rawdata)' not in book.sheetnames:
            raise ValueError("'조사자료(rawdata)' 시트를 찾지 못했습니다.")
        sheet = book['조사자료(rawdata)']
        start = month_start(sheet, prev_year, prev_month)
        has_values = any(
            any(v is not None and str(v).strip() != '' for v in values)
            for values in sheet.iter_rows(min_row=8, min_col=start,
                                          max_col=start + 5, values_only=True)
        )
        if not has_values:
            raise ValueError(f'전월 {prev_year}.{prev_month}월 값이 모두 비어 있습니다. 완료된 전월 조사표를 넣어 주세요.')
        return prev_year, prev_month, start
    finally:
        book.close()


def validate_output(path, year, month):
    prev_year, prev_month = previous_period(year, month)
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if '조사자료(rawdata)' not in book.sheetnames:
            raise ValueError('기존 결과에 조사자료(rawdata) 시트가 없습니다.')
        sheet = book['조사자료(rawdata)']
        try:
            month_start(sheet, prev_year, prev_month)
            month_start(sheet, year, month)
        except ValueError as exc:
            raise ValueError(f'기존 결과의 조사 연월이 {prev_year}.{prev_month}월 → {year}.{month}월과 다릅니다. 기존 파일은 변경하지 않았습니다: {exc}') from exc
    finally:
        book.close()


def create_monthly_file(source, output, year, month):
    """출력은 반드시 A:AG 전월·당월 조사표(M:R, S:X, Y:AD)로 만든다.

    입력이 이미 전월·당월 파일이면 그 파일 자체의 양식/서식을 복사한다.
    입력이 옛 연간 조사표이면 프로젝트의 2개월 템플릿을 사용한다.
    원본과 다른 기존 결과 파일은 절대 덮어쓰지 않는다.
    """
    source, output = Path(source), Path(output)
    prev_year, prev_month, prev_start = validate_source(source, year, month)
    if source.resolve() == output.resolve() or output.exists():
        raise FileExistsError('원본이나 기존 결과 파일은 덮어쓰지 않습니다.')
    if not output.parent.is_dir():
        raise FileNotFoundError(f'결과 저장 폴더가 없습니다: {output.parent}')

    original = load_workbook(source, read_only=True, data_only=True)
    result = None
    temporary = output.with_name(f'{output.stem}.{uuid.uuid4().hex}.writing.xlsx')
    try:
        src = original['조사자료(rawdata)']
        # 전월·당월 2개월 원본은 다른 연간 파일로 바꾸지 않는다.
        direct_monthly = not _full_year_source(src) and prev_start == 13
        if direct_monthly:
            direct_monthly = month_start(src, year, month) == 19
        if direct_monthly:
            result = load_workbook(source)
        else:
            result = load_remote_survey_template()
        dst = result['조사자료(rawdata)']
        dst['B2'] = f'{year}년 {month}월 외식배달비 조사'
        dst['M5'] = f'{prev_year}.{prev_month}월'
        dst['S5'] = f'{year}.{month}월'
        dst['Y5'] = f'{year}.{month}월 배달비 변동사항'
        if not direct_monthly:
            # 연간 자료에서는 A:L과 정확한 전월 6열만 2개월 템플릿에 옮긴다.
            src_rows = src.iter_rows(min_row=8, max_col=max(12, prev_start + 5), values_only=True)
            for row in range(8, max(src.max_row, dst.max_row) + 1):
                values = next(src_rows) if row <= src.max_row else ()
                for col in range(1, 13):
                    dst.cell(row, col).value = values[col - 1] if col <= len(values) else None
                for offset in range(6):
                    index = prev_start + offset - 1
                    dst.cell(row, 13 + offset).value = values[index] if index < len(values) else None
        # 새 조사 시작일 때에만 당월/변동사항을 초기화한다. 이어하기에는 호출하지 않는다.
        for row in range(8, dst.max_row + 1):
            for col in range(19, 31):
                cell = dst.cell(row, col)
                cell.value = None
                if cell.font.color and cell.font.color.type == 'rgb' and \
                        str(cell.font.color.rgb).upper().endswith('FF0000'):
                    fresh_font = copy(cell.font)
                    fresh_font.color = 'FF000000'
                    cell.font = fresh_font
        # 기존 입력에 들어 있는 지난달 로그는 덮어쓰지 않고 별도 시트에 보존.
        for sheet_name in ('조사로그', '자동조사진행'):
            if sheet_name in result.sheetnames:
                _rename_historical_sheet(result, sheet_name, prev_year, prev_month)
        result.save(temporary)
        if output.exists():
            raise FileExistsError(f'저장 중 다른 결과 파일이 만들어졌습니다: {output}')
        os.replace(temporary, output)
    finally:
        original.close()
        if result is not None:
            result.close()
        temporary.unlink(missing_ok=True)
    return output


def monthly_cols(start):
    from openpyxl.utils import get_column_letter
    return {key: get_column_letter(start + i) for i, key in enumerate(MONTH_FIELDS)}


def result_cols():
    return {'change': 'Y', 'store_status': 'Z', 'saver_status': 'AA',
            'one_status': 'AB', 'notes': 'AC'}


def survey_columns(sheet, year, month):
    """머리글에서 전월·당월을 찾아 열을 계산한다(구 연간 결과 읽기도 지원)."""
    py, pm = previous_period(year, month)
    prev_col = month_start(sheet, py, pm)
    curr_col = month_start(sheet, year, month)
    start = curr_col + 6
    return (monthly_cols(prev_col), monthly_cols(curr_col),
            {"change": get_column_letter(start),
             "store_status": get_column_letter(start + 1),
             "saver_status": get_column_letter(start + 2),
             "one_status": get_column_letter(start + 3),
             "notes": get_column_letter(start + 4)})


def _full_year_source(sheet):
    months = []
    for cell in sheet[5]:
        matched = re.fullmatch(r'(\d{4})\s*[.]\s*(\d{1,2})\s*월', str(cell.value or '').strip())
        if matched:
            months.append((int(matched.group(1)), int(matched.group(2))))
    return len(set(months)) >= 3


def _rename_historical_sheet(book, sheet_name, year, month):
    """전월 로그와 진행상태를 지우지 않고 별도 시트로 보존한다."""
    if sheet_name not in book.sheetnames:
        return
    src = book[sheet_name]
    base = f'{sheet_name}_{year}{month:02d}'
    name = base
    suffix = 2
    while name in book.sheetnames:
        name = f'{base}_{suffix}'
        suffix += 1
    src.title = name
    src.sheet_state = 'hidden'  # 지난달 기록은 보존하되 결과 화면에 노출하지 않는다.
    new = book.create_sheet(sheet_name)
    if src.max_row >= 1:
        for col in range(1, src.max_column + 1):
            a, b = src.cell(1, col), new.cell(1, col)
            b.value = a.value
            if a.has_style:
                b._style = copy(a._style)


def _completed_checkpoint_count(path):
    if not Path(path).is_file():
        return -1
    book = load_workbook(path, read_only=True, data_only=True)
    try:
        if '자동조사진행' not in book.sheetnames:
            return 0
        return sum(int(r[2] or 0) for r in book['자동조사진행'].iter_rows(min_row=2, max_col=4, values_only=True)
                   if len(r) >= 4 and r[3] == 'DONE')
    finally:
        book.close()


def _copy_saved_sheet(source_sheet, target_sheet):
    """현재월 조사 로그/진행 시트의 내용을 보존하여 옮긴다."""
    for row in source_sheet.iter_rows():
        for cell in row:
            target = target_sheet.cell(cell.row, cell.column)
            target.value = cell.value
            if cell.has_style:
                target.font = copy(cell.font)
                target.fill = copy(cell.fill)
                target.border = copy(cell.border)
                target.alignment = copy(cell.alignment)
                target.number_format = cell.number_format


def recover_and_restore_output(source, output, year, month):
    """기존 12월 결과(연간/축약형/저장중)를 2개월 양식으로 안전 이전한다.

    모든 조사값, 조사로그, 완료 주소지를 유지하고, 원래 결과는 백업한다.
    """
    source, output = Path(source), Path(output)
    checkpoint = output.with_name(output.stem + '_저장중.xlsx')
    if not output.is_file():
        return
    current_count = _completed_checkpoint_count(output)
    temp_count = _completed_checkpoint_count(checkpoint) if checkpoint.is_file() else -1
    use_checkpoint = (
        checkpoint.is_file()
        and (temp_count > current_count or
             (temp_count == current_count and checkpoint.stat().st_mtime_ns > output.stat().st_mtime_ns))
    )
    selected = checkpoint if use_checkpoint else output

    sample = load_workbook(selected, read_only=True, data_only=True)
    try:
        sheet = sample['조사자료(rawdata)']
        py, pm = previous_period(year, month)
        # 두 달이라도 Y5가 지난달이면, 제목은 항상 조사 당월로 교정한다.
        is_monthly = (
            not _full_year_source(sheet)
            and month_start(sheet, py, pm) == 13
            and month_start(sheet, year, month) == 19
        )
    finally:
        sample.close()

    if is_monthly and not use_checkpoint:
        # 이미 올바른 두 달 구성. Y5만 구버전인 경우에는 다음 저장 시 정정된다.
        return
    if is_monthly and use_checkpoint:
        backup = output.with_name(output.stem + '_저장실패전백업_' + datetime.now().strftime('%Y%m%d_%H%M%S_%f') + '.xlsx')
        copy2(output, backup)
        try:
            os.replace(checkpoint, output)
        except PermissionError as exc:
            raise PermissionError(f'결과 Excel을 닫은 후 이어하기를 실행하세요. 임시 복구 파일: {checkpoint}') from exc
        print(f'저장중 파일 복구: 완료 {temp_count}건 / 이전 {current_count}건; 백업: {backup}')
        return

    # 연간 출력은 과거 월을 덧붙이지 말고 사용자 지정 전월/당월 양식으로 축소한다.
    staged = output.with_name(output.stem + '_전월당월변환대기_' + datetime.now().strftime('%Y%m%d_%H%M%S_%f') + '.xlsx')
    create_monthly_file(source, staged, year, month)
    new_book = load_workbook(staged)
    saved_book = load_workbook(selected)
    try:
        dst = new_book['조사자료(rawdata)']
        old = saved_book['조사자료(rawdata)']
        old_prev, old_curr, old_result = survey_columns(old, year, month)
        old_prev_start = column_index_from_string(old_prev['store_min'])
        old_curr_start = column_index_from_string(old_curr['store_min'])
        old_result_start = column_index_from_string(old_result['change'])
        if dst.max_row != old.max_row:
            raise ValueError('변환 중 대상 행 수가 다릅니다. 원본 결과는 보존했습니다.')
        for row in range(8, dst.max_row + 1):
            for col in (6, 8, 9, 12):
                if str(dst.cell(row, col).value or '') != str(old.cell(row, col).value or ''):
                    raise ValueError(f'{row}행의 지역·조사주소·대상처·메뉴가 다릅니다. 자동 이전하지 않았습니다.')
            for offset in range(6):
                a = dst.cell(row, 13 + offset).value
                b = old.cell(row, old_prev_start + offset).value
                if a != b:
                    raise ValueError(f'{row}행 전월 금액이 입력과 기존 결과에서 다릅니다. 이전 중단.')
            # 기존 조사에서 갱신한 대표자명/사업자주소, 당월, 변동사항을 복원한다.
            for col in (10, 11):
                sc, dc = old.cell(row, col), dst.cell(row, col)
                dc.value = sc.value
                if sc.font.color and sc.font.color.type == 'rgb' and \
                        str(sc.font.color.rgb).upper().endswith('FF0000'):
                    dc.font = copy(sc.font)
            for offset in range(6):
                sc = old.cell(row, old_curr_start + offset)
                dc = dst.cell(row, 19 + offset)
                dc.value = sc.value
                if sc.font.color and sc.font.color.type == 'rgb' and \
                        str(sc.font.color.rgb).upper().endswith('FF0000'):
                    dc.font = copy(sc.font)
                dst.cell(row, 25 + offset).value = old.cell(row, old_result_start + offset).value
        # 현재월 조사/완료기록. 기존 전월 기록은 별도 역사 시트로 남긴다.
        for name in ('조사로그', '자동조사진행'):
            if name in saved_book.sheetnames:
                _copy_saved_sheet(saved_book[name], new_book[name])
        dst['B2'] = f'{year}년 {month}월 외식배달비 조사'
        dst['Y5'] = f'{year}.{month}월 배달비 변동사항'
        new_book.save(staged)
    except Exception:
        # 실패한 변환대기 파일은 손대지 않고 원래 파일/저장중 파일을 보존한다.
        raise
    finally:
        new_book.close()
        saved_book.close()
    backup = output.with_name(output.stem + '_연간양식보존백업_' + datetime.now().strftime('%Y%m%d_%H%M%S_%f') + '.xlsx')
    copy2(output, backup)
    try:
        os.replace(staged, output)
    except PermissionError as exc:
        raise PermissionError(f'결과 Excel을 닫고 재시도하세요. 변환대기: {staged}; 기존 백업: {backup}') from exc
    print(f'2개월 조사표로 전환 완료: 전월 M:R / 당월 S:X / 결과 Y:AD; 조사기록 {max(current_count, temp_count)}건; 백업: {backup}')


# --- 18. Excel 양식 및 복구 종료 ---


# ============================================================================
# 19. UI 진단 자료 저장
# XML·스크린샷 및 오류 맥락 기록.
# ============================================================================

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



def check_xpath(d, xpath, stage, timeout=5, context=None, *, output_dir="debug_captures"):
    try:
        selector = d.xpath(xpath)
        if selector.wait(timeout=timeout):
            return selector
        _capture_failure_impl(d, stage, "필수 UI 요소 없음", {**(context or {}), "xpath": xpath}, output_dir=output_dir)
        return None
    except Exception as exc:
        _capture_failure_impl(d, stage, "XPath 검사 예외", {**(context or {}), "xpath": xpath}, output_dir=output_dir, error=exc)
        raise


@contextmanager
def trace_step(d, stage, context=None, *, output_dir="debug_captures"):
    print(f"[단계 시작] {stage}")
    try:
        yield
    except Exception as exc:
        _capture_failure_impl(d, stage, "실행 중 예외", context=context, output_dir=output_dir, error=exc)
        raise
    else:
        print(f"[단계 종료] {stage}")


# --- 19. UI 진단 자료 저장 종료 ---

