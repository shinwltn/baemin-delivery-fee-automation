"""배달의민족 외식배달비 자동조사 엔진.
"""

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
    capture_failure(d, "홈복귀", "배민 홈 화면 복귀 실패")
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
def open_store(store_name, item_name=None):
    search = d.xpath('//*[@clickable="true" and (contains(@text,"검색") or contains(@content-desc,"검색"))]')
    if not search.wait(timeout=5):
        print("검색창 못 찾음")
        capture_failure(d, "대상처검색", "검색창 못 찾음", {"store_name": store_name})
        return {"status": "TECHNICAL_FAIL", "reason": "검색창 못 찾음", "candidates": []}
    search.click()
    search_names = [store_name]
    alt_name = store_name.replace("직영", "").strip()
    if alt_name != store_name:
        search_names.append(alt_name)
    parts = clean_result_name(store_name).split()
    if len(parts) >= 2:
        branch = parts[-1]
        match = re.fullmatch(r"(.+?)(?:\d+호)?점", branch)
        if match:
            branch_base = match.group(1)
            search_names.append(f"{parts[0]} {branch_base}점")
            search_names.append(f"{parts[0]} {branch_base}")
    search_names = list(dict.fromkeys(search_names))
    same_store_candidates = []
    saw_store_card = False
    saw_no_result_message = False

    # 1. 대상처 검색
    for search_name in search_names:
        print("검색 시도:", search_name)
        box = d(className="android.widget.EditText")
        if not box.wait(timeout=5):
            print("검색 입력창 못 찾음")
            capture_failure(d, "대상처검색", "검색 입력창 못 찾음", {"store_name": store_name, "search_name": search_name})
            return {"status": "TECHNICAL_FAIL", "reason": "검색 입력창 못 찾음", "candidates": []}
        box.set_text(search_name)
        time.sleep(0.5)
        d.press("enter")
        time.sleep(0.5)

        # 2. 검색결과 확인
        for _ in range(20):
            xml = d.dump_hierarchy()
            root = ET.fromstring(xml)
            if any(phrase in xml for phrase in [
                "검색 결과가 없어요",
                "검색결과가 없어요",
                "검색 결과가 없습니다",
                "검색결과가 없습니다",
                "검색 결과 없음"
            ]):
                saw_no_result_message = True
            results = []
            screen_width, screen_height = d.window_size()
            delivery_end_y = screen_height + 1

            # 3. 배달 영역 끝 위치 확인
            for node in root.iter():
                text = node.attrib.get("text", "").strip()
                desc = node.attrib.get("content-desc", "").strip()
                value = text or desc
                bounds = get_bounds(node)
                if not value or not bounds:
                    continue
                x1, y1, x2, y2 = bounds
                if y1 > 250 and x1 == 0 and x2 >= screen_width * 0.9 and (value == "픽업" or "픽업 이런 가게는 어때요?" in value):
                    delivery_end_y = min(delivery_end_y, y1)

            # 4. 배달 영역 가게 수집
            for node in root.iter():
                text = node.attrib.get("text", "").strip()
                desc = node.attrib.get("content-desc", "").strip()
                value = text or desc
                if not value:
                    continue
                bounds = get_bounds(node)
                if not bounds:
                    continue
                x1, y1, x2, y2 = bounds
                if not (y1 > 300
                        and y1 < delivery_end_y
                        and x1 < 100
                        and "검색결과 더보기" not in value
                        and (y2 - y1) > 100):
                    continue
                saw_store_card = True
                candidate = clean_result_name(value)
                search_key = re.sub(r"[^가-힣a-z0-9]", "", str(search_name).lower())
                candidate_key = re.sub(r"[^가-힣a-z0-9]", "", str(candidate).lower())
                exact_match = name_match(search_name, value)
                punctuation_match = bool(search_key and candidate_key and search_key == candidate_key)
                if exact_match or punctuation_match:
                    results.append({"name": value,
                                    "clean_name": candidate,
                                    "bounds": (x1, y1, x2, y2),
                                    "name_typo": punctuation_match and not exact_match,
                                    "searched_name": search_name})
                elif same_store_candidate(store_name, candidate, item_name):
                    if candidate not in same_store_candidates:
                        same_store_candidates.append(candidate)

            # 5. 자동매칭 결과 처리
            if results:
                unique_results = []
                seen = set()
                for r in results:
                    name_key = r["clean_name"].replace(" ", "").replace("직영", "").lower()
                    key = (name_key, r["bounds"])
                    if key not in seen:
                        seen.add(key)
                        unique_results.append(r)
                print("검색결과 개수:", len(unique_results))
                for r in unique_results:
                    print(r["clean_name"], r["bounds"])
                if len(unique_results) >= 2:
                    print("사람확인 필요: 대상처 매칭 후보 여러 개")
                    return {"status": "MULTIPLE_MATCH_REVIEW",
                            "reason": "대상처 매칭 후보 여러 개",
                            "candidates": [r["clean_name"] for r in unique_results]}
                selected = unique_results[0]
                x1, y1, x2, y2 = selected["bounds"]
                if selected.get("name_typo"):
                    print("※ 대상처명 표기 차이 자동통과")
                    print("엑셀:", selected["searched_name"])
                    print("배민:", selected["clean_name"])
                d.click((x1 + x2) // 2, (y1 + y2) // 2)
                print("대상처 클릭:", selected["clean_name"])

                # 6. 상세화면 진입 확인
                for _ in range(30):
                    detail_xml = d.dump_hierarchy()
                    if "함께주문" in detail_xml:
                        print("가게 상세화면 진입 완료")
                        return {"status": "FOUND",
                                "reason": "",
                                "selected": selected["clean_name"],
                                "name_typo": selected.get("name_typo", False),
                                "searched_name": selected.get("searched_name"),
                                "candidates": []}
                    time.sleep(0.3)
                print("가게 상세화면 진입 실패")
                capture_failure(d, "대상처검색", "가게 상세화면 진입 실패", {"store_name": store_name, "selected": selected["clean_name"]})
                return {"status": "TECHNICAL_FAIL", "reason": "가게 상세화면 진입 실패", "candidates": [selected["clean_name"]]}
            time.sleep(0.3)

    # 7. 자동매칭 없음
    if same_store_candidates:
        print("동일 대상처 가능 후보:")
        for name in same_store_candidates:
            print("-", name)
        return {"status": "SAME_STORE_REVIEW", "reason": "동일 대상처 가능 후보", "candidates": same_store_candidates}
    if saw_store_card or saw_no_result_message:
        print("기존 대상처 없음 -> 신규 대상처 탐색 필요")
        return {"status": "REPLACEMENT_NEEDED", "reason": "신규 대상처 탐색 필요", "candidates": []}
    print("검색결과 화면 확인 실패")
    capture_failure(d, "대상처검색", "검색결과 화면 확인 실패", {"store_name": store_name})
    return {"status": "TECHNICAL_FAIL", "reason": "검색결과 화면 확인 실패", "candidates": []}


def to_number(value):
    if not value:
        return None
    nums = re.findall(r"[\d,]+", str(value))
    if nums:
        return int(nums[-1].replace(",", ""))
    return None


@_debug_exception("배달정보_예외")
def get_delivery():
    root = ET.fromstring(d.dump_hierarchy())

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


def get_texts():
    xml = d.dump_hierarchy()
    root = ET.fromstring(xml)
    texts = []
    for node in root.iter():
        text = node.attrib.get("text","").strip()
        if text:
            texts.append(text)
    return texts


@_debug_exception("메뉴검색진입_예외")
def open_menu_search(store_name):
    for attempt in range(2):
        xml = d.dump_hierarchy()
        root = ET.fromstring(xml)
        nodes = []
        for node in root.iter():
            text = node.attrib.get("text", "").strip()
            bounds = node.attrib.get("bounds", "")
            nums = list(map(int, re.findall(r"\d+", bounds)))
            if len(nums) != 4:
                continue
            x1, y1, x2, y2 = nums
            nodes.append({"text": text, "bounds": (x1, y1, x2, y2)})
        target = None

        # 1. 대상처명 검색 메뉴
        search_titles = {f"{store_name}로 검색한 메뉴", f"{store_name}으로 검색한 메뉴"}
        for item in nodes:
            if item["text"] in search_titles:
                target = item
                print("대상처 검색 메뉴 기준 찾음:", item["text"])
                break

        # 2. 주요 메뉴 섹션
        if target is None:
            for item in nodes:
                if item["text"] == "배민Only 메뉴":
                    target = item
                    print("메뉴 기준 찾음:", item["text"])
                    break
        if target is None:
            for item in nodes:
                if item["text"] == "가장 인기 있는 메뉴":
                    target = item
                    print("메뉴 기준 찾음:", item["text"])
                    break
        if target is None:
            for item in nodes:
                if item["text"] == "메뉴소개":
                    target = item
                    print("메뉴 기준 찾음:", item["text"])
                    break

        # 3. 가게별 메뉴 섹션 제목
        if target is None:
            for item in nodes:
                text = item["text"]
                if not text:
                    continue
                if text in ("최근 주문 많은 조합", "추천 조합", "인기 조합"):
                    continue
                x1, y1, x2, y2 = item["bounds"]
                if 28 <= x1 <= 35 and y1 >= 450 and 35 <= (y2 - y1) <= 55 and not re.match(r"^(인기\s*\d+위|사장님 추천|리뷰\s*\d+|품절됐어요)$", text):
                    target = item
                    print("메뉴 섹션 기준 찾음:", text)
                    break

        # 4. [[...]] 메뉴 섹션
        if target is None:
            for item in nodes:
                text = item["text"]
                if text.startswith("[[") and text.endswith("]]"):
                    target = item
                    print("메뉴 섹션 기준 찾음:", text)
                    break

        # 5. 검색 돋보기 클릭
        if target is not None:
            x1, y1, x2, y2 = target["bounds"]
            search_x = x1 + 26
            search_y = y1 - 64
            print("메뉴 기준 위치:", target["bounds"])
            print("돋보기 클릭:", search_x, search_y)
            d.click(search_x, search_y)
            time.sleep(0.5)
            return True

        # 6. 한 번 스크롤 후 재탐색
        if attempt == 0:
            print("메뉴 영역 안 보임 → 한 번 스크롤")
            d.swipe(450, 1200, 450, 700, duration=0.4)
            time.sleep(0.5)
    print("메뉴 영역 못 찾음")
    capture_failure(d, "메뉴검색", "메뉴 영역 및 검색 버튼 진입 실패", {"store_name": store_name})
    print("\n현재 화면 메뉴 관련 텍스트:")
    for item in nodes:
        text = item["text"]
        if not text:
            continue
        x1, y1, x2, y2 = item["bounds"]
        if y1 >= 400:
            print(text, item["bounds"])
    return False


@_debug_exception("메뉴검색_예외")
def search_menu(menu_name, menu_category=None):
    d.send_keys(menu_name)
    time.sleep(0.5)
    d.send_action("search")
    time.sleep(1)
    texts = get_texts()
    target = (str(menu_name) .replace(" ", "") .lower())
    for text in texts:
        if "\n" in str(text):
            continue
        value = (str(text) .replace(" ", "") .lower())
        if target in value or value in target:
            print("기존 메뉴 있음:", text)
            return True, []
    print("기존 메뉴 검색 안 됨")
    return False, []


def clean_menu_text(menu):
    text = unicodedata.normalize("NFKC", str(menu or "")).lower()
    return re.sub(r"[^가-힣a-z0-9]", "", text)


@_debug_exception("메뉴추천_예외")
def get_popular_menu_candidates(old_menu):
    texts = get_texts()
    candidates = []
    seen = set()
    old_clean = clean_menu_text(old_menu)
    in_menu_area = False
    expect_menu = False
    for text in texts:
        value = str(text or "").strip()
        value_check = re.sub(r"\s+", " ", value).strip()
        if not value_check:
            continue
        if value_check == "가장 인기 있는 메뉴" or value_check.endswith("로 검색한 메뉴"):
            in_menu_area = True
            expect_menu = False
            continue
        if not in_menu_area:
            continue
        if "한 달간 주문수가" in value_check:
            continue
        if value_check == "사장님 추천" or re.fullmatch(r"인기\s*\d+\s*위", value_check):
            expect_menu = True
            continue
        if not expect_menu:
            continue
        if re.fullmatch(r"\d{1,2}:\d{2}", value_check):
            continue
        if value_check.startswith("리뷰 "):
            continue
        if "품절" in value_check:
            continue
        if value_check.startswith("오늘 ") and "오픈" in value_check:
            continue
        if len(value_check) > 80:
            continue
        menu_name = value
        menu_clean = clean_menu_text(menu_name)
        if not menu_clean:
            continue
        if menu_name in seen:
            expect_menu = False
            continue
        seen.add(menu_name)
        if min(len(old_clean), len(menu_clean)) >= 3 and (old_clean in menu_clean or menu_clean in old_clean):
            similarity = 1.0
        else:
            similarity = SequenceMatcher(None, old_clean, menu_clean).ratio()
        candidates.append({"rank": len(candidates) + 1, "menu": menu_name, "similarity": similarity})
        expect_menu = False
        if len(candidates) == 5:
            break
    recommendation = None
    if candidates:
        best = max(candidates, key=lambda x: x["similarity"])
        if best["similarity"] > 0:
            recommendation = best
    return candidates, recommendation


def get_bounds(node):
    nums = re.findall(r"\d+", node.attrib.get("bounds", ""))
    if len(nums) == 4:
        return list(map(int, nums))
    return None


def brand_name(name):
    name = str(name or "").strip().lower()
    name = name.replace("민트스타 가게,", "").strip()
    name = re.sub(r",?\s*준비중$", "", name).strip()
    parts = name.split()
    if len(parts) >= 2 and parts[-1].endswith("점"):
        parts = parts[:-1]
    return " ".join(parts)


@_debug_exception("대체대상처탐색_예외")
def find_replacement_candidates(store, ws):
    old_store = str(store.get("store") or "").strip()
    old_menu = str(store.get("menu") or "").strip()
    if not old_menu:
        return {"status": "REPLACEMENT_REVIEW", "reason": "기존 메뉴 정보 없음", "candidates": [], "recommendation": None}
    print("\n===== 신규 대상처 탐색 =====")
    print("기존 대상처:", old_store)
    print("검색 메뉴:", old_menu)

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

    # 2. 기존 메뉴 검색
    search = d.xpath('//*[@clickable="true" and (contains(@text,"검색") or contains(@content-desc,"검색"))]')
    if not search.wait(timeout=5):
        print("검색창 못 찾음")
        capture_failure(d, "대체대상처탐색", "검색창 못 찾음", {"store_name": old_store, "menu": old_menu})
        return {"status": "TECHNICAL_FAIL", "reason": "검색창 못 찾음", "candidates": [], "recommendation": None}
    search.click()
    time.sleep(0.5)
    box = d(className="android.widget.EditText")
    if not box.wait(timeout=5):
        print("검색 입력창 못 찾음")
        capture_failure(d, "대체대상처탐색", "검색 입력창 못 찾음", {"store_name": old_store, "menu": old_menu})
        return {"status": "TECHNICAL_FAIL", "reason": "검색 입력창 못 찾음", "candidates": [], "recommendation": None}
    box.set_text(old_menu)
    d.press("enter")
    time.sleep(1)

    # 3. 배달 탭 진입
    delivery_ok = False
    for attempt in range(3):
        root = ET.fromstring(d.dump_hierarchy())
        delivery_node = next((node for node in root.iter() if node.attrib.get("content-desc", "").strip() == "배달 탭"), None)
        if delivery_node is None:
            time.sleep(0.5)
            continue
        bounds = get_bounds(delivery_node)
        if not bounds:
            time.sleep(0.5)
            continue
        if delivery_node.attrib.get("selected", "false") == "true":
            delivery_ok = True
            break
        x1, y1, x2, y2 = bounds
        print(f"배달 탭 클릭 시도 {attempt + 1}")
        d.click((x1+x2)//2, (y1+y2)//2)
        time.sleep(1)
        root = ET.fromstring(d.dump_hierarchy())
        if any(node.attrib.get("content-desc", "").strip() == "배달 탭" and node.attrib.get("selected", "false") == "true" for node in root.iter()):
            delivery_ok = True
            break
    if not delivery_ok:
        print("배달 탭 진입 실패")
        capture_failure(d, "대체대상처탐색", "배달 탭 진입 실패", {"store_name": old_store, "menu": old_menu})
        return {"status": "TECHNICAL_FAIL", "reason": "배달 탭 진입 실패", "candidates": [], "recommendation": None}
    print("배달 탭 진입 확인 완료")

    # 4. 기본순 검색결과 수집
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
        print("대체 대상처 검색결과 없음")
        return {"status": "NO_REPLACEMENT_CANDIDATE", "reason": "대체 대상처 검색결과 없음", "candidates": [], "recommendation": None, "order_sorted": False}
    if not card_nodes:
        print("검색결과 가게 카드 인식 실패 → 사람확인")
        capture_failure(d, "대체대상처탐색", "검색결과 가게 카드 인식 실패", {"store_name": old_store, "menu": old_menu})
        return {"status": "REPLACEMENT_REVIEW", "reason": "검색결과 가게 카드 확인 필요", "candidates": [], "recommendation": None, "order_sorted": False}
    card_nodes.sort(key=lambda x: x[0])
    card_nodes = card_nodes[:5]
    print("기본순 수집 대상:", len(card_nodes), "개")

    # 5. 업종 판단 키워드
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

    # 6. 후보 정보 추출 및 점수 계산
    candidates = []
    old_clean = old_menu.replace(" ", "").lower()
    old_brand = brand_name(old_store)
    old_brand_tokens = [re.sub(r"[^가-힣a-z0-9]", "", token.lower()) for token in old_brand.split()]
    old_brand_tokens = [token for token in old_brand_tokens if len(token) >= 3]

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

        # 7. 후보 배달비 및 유형 확인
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

        # 배달팁만 표시된 경우 유형이 하나로 확인될 때만 연결
        if delivery_fee is not None and not candidate_fees and len(visible_types) == 1:
            candidate_fees[next(iter(visible_types))] = delivery_fee
        if delivery_fee is None and candidate_fees:
            delivery_fee = min(candidate_fees.values())

        # 8. 기존 최저 배달비 및 최소주문금액 비교
        fee_comparisons = []
        fee_score = 0
        if prev_min_fee is not None and delivery_fee is not None:
            difference = abs(prev_min_fee - delivery_fee)
            if difference == 0:
                fee_score = 15
            elif difference <= 500:
                fee_score = 13
            elif difference <= 1000:
                fee_score = 10
            elif difference <= 1500:
                fee_score = 7
            elif difference <= 2000:
                fee_score = 4
            fee_comparisons.append({"type":"최저 배달비","old_fee":prev_min_fee,"new_fee":delivery_fee,"difference":difference,"score":fee_score})
        min_score = 0
        min_difference = None
        if prev_min_order is not None and min_order is not None:
            min_difference = abs(prev_min_order - min_order)
            if min_difference == 0:
                min_score = 20
            elif min_difference <= 1000:
                min_score = 17
            elif min_difference <= 2000:
                min_score = 14
            elif min_difference <= 3000:
                min_score = 11
            elif min_difference <= 5000:
                min_score = 7
            elif min_difference <= 7000:
                min_score = 3
                
        # 9. 브랜드·메뉴·업종 점수
        new_brand = brand_name(store_name)
        new_brand_tokens = [re.sub(r"[^가-힣a-z0-9]", "", token.lower()) for token in new_brand.split()]
        new_brand_tokens = [token for token in new_brand_tokens if len(token) >= 3]
        brand_match = bool(old_brand and new_brand and (old_brand == new_brand or any(token in new_brand_tokens for token in old_brand_tokens)))
        brand_score = 12 if brand_match else 0
        genre_match = bool(expected_terms and any(term in store_name for term in expected_terms))
        genre_score = 25 if genre_match else 0
        menu_score = similarity * 35 + (15 if menu_match else 0)

        # 10. 리뷰 점수
        if review_count >= 1000:
            review_score = 6
        elif review_count >= 500:
            review_score = 5
        elif review_count >= 200:
            review_score = 4
        elif review_count >= 100:
            review_score = 3
        elif review_count >= 50:
            review_score = 2
        elif review_count > 0:
            review_score = 1
        else:
            review_score = 0

        total_score = round(brand_score + genre_score + menu_score + min_score + fee_score + review_score, 1)
        candidates.append({"store": store_name,
                           "menu": menu_name,
                           "brand_score": brand_score,
                           "genre_score": genre_score,
                           "menu_score": round(menu_score, 1),
                           "menu_similarity": similarity,
                           "menu_match": menu_match,
                           "genre_match": genre_match,
                           "min_order": min_order,
                           "min_score": min_score,
                           "min_difference": min_difference,
                           "delivery_fee": delivery_fee,
                           "delivery_fees": candidate_fees,
                           "fee_score": fee_score,
                           "fee_comparisons": fee_comparisons,
                           "review_count": review_count,
                           "is_preparing": is_preparing,
                           "score": total_score})

    # 11. 점수순 출력
    candidates.sort(key=lambda x: x["score"], reverse=True)
    print("\n===== 신규 대상처 후보 (기본순 상위 5개 평가) =====")
    for i, item in enumerate(candidates, 1):
        print(f'{i}위: {item["store"]}')
        print("메뉴:", item["menu"])
        print("브랜드점수:", item["brand_score"])
        print("업종점수:", item["genre_score"])
        print("메뉴점수:", item["menu_score"])
        print("메뉴 유사도:", f'{item["menu_similarity"] * 100:.1f}%')
        print("최소주문금액:", item["min_order"])
        print("최소주문금액 유사점수:", item["min_score"])
        print("최소주문금액 차이:", item["min_difference"])
        print("배달비:", item["delivery_fee"])
        print("배달비 유사점수:", item["fee_score"])
        for comparison in item["fee_comparisons"]:
            print(f'  {comparison["type"]}: 전월 {comparison["old_fee"]}원 / 후보 {comparison["new_fee"]}원 / 차이 {comparison["difference"]}원 / {comparison["score"]}점')
        if not item["fee_comparisons"]:
            print("  최저 배달비 비교 불가")
        print("리뷰수:", item["review_count"])
        print("준비중:", item["is_preparing"])
        print("총점:", item["score"])

    # 12. 자동추천 가능 후보 선별
    bakery_terms = ("파리바게뜨", "파리바게트", "뚜레쥬르", "베이커리", "제과점", "빵집")
    reference = " ".join([old_store, str(store.get("category") or ""), str(store.get("item") or ""), old_menu])
    recommendable = []
    for item in candidates:
        if "양식" in reference and any(word in item["store"] for word in bakery_terms):
            continue
        genre_ok = item["genre_match"] and (item["menu_match"] or item["menu_similarity"] >= 0.25)
        brand_ok = item["brand_score"] > 0 and (item["menu_match"] or item["menu_similarity"] >= 0.35)
        menu_only_ok = item["menu_match"] and item["menu_similarity"] >= 0.65
        if genre_ok or brand_ok or menu_only_ok:
            recommendable.append(item)

    recommendation = recommendable[0] if recommendable else None
    if recommendation:
        print("\n★ 최종 추천:", recommendation["store"], "|", recommendation["score"], "점")
        return {"status": "REPLACEMENT_CANDIDATES", "candidates": candidates, "recommendation": recommendation, "order_sorted": False}
    print("\n★ 자동 추천 가능한 대상처 없음 → 사람확인")
    return {"status": "REPLACEMENT_REVIEW" if candidates else "NO_REPLACEMENT_CANDIDATE",
            "reason": "적합한 대상처 확인 필요" if candidates else "대체 대상처 없음",
            "candidates": candidates, "recommendation": None, "order_sorted": False}


def money(value):
    if value is None or value == "":
        return None
    if isinstance(value, (int, float)):
        return int(value)
    value = str(value).replace(",", "").replace("원", "").strip()
    if value.isdigit():
        return int(value)
    return value


def normalize_region_name(value):
    if value is None:
        return None
    text = str(value).strip()
    region_aliases = {
        "서울특별시": "서울특별시", "서울시": "서울특별시", "서울": "서울특별시",
        "부산광역시": "부산광역시", "부산시": "부산광역시", "부산": "부산광역시",
        "대구광역시": "대구광역시", "대구시": "대구광역시", "대구": "대구광역시",
        "인천광역시": "인천광역시", "인천시": "인천광역시", "인천": "인천광역시",
        "광주광역시": "광주광역시", "광주시": "광주광역시", "광주": "광주광역시",
        "대전광역시": "대전광역시", "대전시": "대전광역시", "대전": "대전광역시",
        "울산광역시": "울산광역시", "울산시": "울산광역시", "울산": "울산광역시",
        "세종특별자치시": "세종특별자치시", "세종시": "세종특별자치시", "세종": "세종특별자치시",
        "경기도": "경기도", "경기": "경기도",
        "강원특별자치도": "강원특별자치도", "강원도": "강원특별자치도", "강원": "강원특별자치도",
        "충청북도": "충청북도", "충북": "충청북도",
        "충청남도": "충청남도", "충남": "충청남도",
        "전북특별자치도": "전북특별자치도", "전라북도": "전북특별자치도", "전북": "전북특별자치도",
        "전라남도": "전라남도", "전남": "전라남도",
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


def has_address_unit_conflict(old_address, new_address):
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

def same_address(old_address, new_address):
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
            or status in ["REPLACEMENT_REVIEW", "REPLACEMENT_SEARCH_FAIL", "NO_REPLACEMENT_CANDIDATE"]):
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
        curr_min = money(delivery["min_order"])
        curr_store_fee = money(delivery["store_fee"])
        curr_saver_fee = money(delivery["saver_fee"])
        curr_one_fee = money(delivery["one_fee"])
        curr_store_min = curr_min if curr_store_fee is not None else None
        curr_saver_min = curr_min if curr_saver_fee is not None else None
        curr_one_min = curr_min if curr_one_fee is not None else None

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


@_debug_exception("개별대상처조사_예외")
def survey_one(store, ws):
    print("\n===== 조사 시작 =====")
    print("행:", store["row"])
    print("대상처:", store["store"])
    old_store = store["store"]
    new_store = old_store
    target_changed = False
    replacement_result = None

    # 1. 기존 대상처 검색
    open_result = open_store(old_store, store["item"])
    open_status = open_result["status"]
    store_name_typo = open_result.get("name_typo", False)
    store_name_excel = open_result.get("searched_name") or old_store
    store_name_baemin = open_result.get("selected")

    # 2. 기존 대상처 미발견 및 대체 탐색
    if open_status == "REPLACEMENT_NEEDED":
        print("기존 대상처 없음 → 신규 대상처 탐색")
        if not go_home():
            return {"status": "TECHNICAL_FAIL",
                    "review": True,
                    "row": store["row"],
                    "store": old_store,
                    "reason": "신규 대상처 탐색 전 첫 화면 복귀 실패",
                    "candidates": []}
        replacement_result = find_replacement_candidates(store, ws)
        recommendation = replacement_result.get("recommendation")
        if recommendation is None:
            print("신규 대상처 추천 실패")
            return {"status": replacement_result.get("status", "REPLACEMENT_SEARCH_FAIL"),
                    "review": True,
                    "row": store["row"],
                    "store": old_store,
                    "reason": replacement_result.get("reason", "신규 대상처 추천 실패"),
                    "candidates": replacement_result.get("candidates", []),
                    "replacement_result": replacement_result}
        new_store = recommendation["store"]
        print("★ 신규 대상처 추천:", new_store, "| 점수:", recommendation["score"])
        if not go_home():
            return {"status": "TECHNICAL_FAIL",
                    "review": True,
                    "row": store["row"],
                    "store": old_store,
                    "reason": "신규 대상처 진입 전 첫 화면 복귀 실패",
                    "candidates": []}
        new_open_result = open_store(new_store, store["item"])
        if new_open_result["status"] != "FOUND":
            return {"status": new_open_result["status"],
                    "review": True,
                    "row": store["row"],
                    "store": old_store,
                    "reason": "추천 신규 대상처 진입 실패: " + new_open_result["reason"],
                    "candidates": new_open_result.get("candidates", [])}
        new_store = new_open_result.get("selected") or new_store
        target_changed = True
        print("대상처 변경:", old_store, "→", new_store)

    # 3. 사람 확인 및 기술 오류 분기
    elif open_status != "FOUND":
        print("조사 보류:", open_result["reason"])
        return {"status": open_status,
                "review": True,
                "row": store["row"],
                "store": old_store,
                "reason": open_result["reason"],
                "candidates": open_result.get("candidates", [])}

    # 4. 배달정보
    delivery = get_delivery()
    if delivery is None:
        print("배달정보 수집 실패")
        capture_failure(d, "배달정보", "배달정보 수집 결과 없음",
                        {"row": store["row"], "store_name": old_store})
        return {"status": "PARTIAL_REVIEW",
                "review": True,
                "row": store["row"],
                "store": old_store,
                "reason": "배달정보 확인",
                "review_types": ["배달정보 확인"],
                "store_name_typo": store_name_typo,
                "store_name_excel": store_name_excel,
                "store_name_baemin": store_name_baemin,
                "candidates": []}
    if delivery["store_fee"] is None and delivery["saver_fee"] is None and delivery["one_fee"] is None:
        print("조사 보류: 배달비 3종 모두 확인 불가")
        capture_failure(d, "배달정보", "배달비 3종 모두 확인 불가 - UI/판매 조건 점검",
                        {"row": store["row"], "store_name": old_store})
        return {"status": "PARTIAL_REVIEW",
                "review": True,
                "row": store["row"],
                "store": old_store,
                "reason": "배달정보 확인",
                "review_types": ["배달정보 확인"],
                "store_name_typo": store_name_typo,
                "store_name_excel": store_name_excel,
                "store_name_baemin": store_name_baemin,
                "candidates": []}

    # 5. 사업자정보
    information = get_information()
    if information is None:
        print("사업자정보 수집 실패")
        compare_result = compare_and_write(ws, store, delivery, None, None, new_store, ["사업자정보 확인"])
        return {"status": "PARTIAL_REVIEW",
                "review": True,
                "row": store["row"],
                "store": old_store,
                "target_changed": target_changed,
                "old_store": old_store,
                "new_store": new_store,
                "delivery": delivery,
                "information": None,
                "menu_exists": None,
                "reason": "사업자정보 확인",
                "review_types": compare_result["review_types"],
                "excel_written_parts": compare_result["excel_written_parts"],
                "store_name_typo": store_name_typo,
                "store_name_excel": store_name_excel,
                "store_name_baemin": store_name_baemin,
                "candidates": []}
    d.press("back")
    time.sleep(0.5)

    # 6. 기존 메뉴 확인
    if not open_menu_search(new_store):
        print("메뉴 검색창 진입 실패")
        compare_result = compare_and_write(ws, store, delivery, information, None, new_store, ["메뉴 확인"])
        return {"status": "PARTIAL_REVIEW",
                "review": True,
                "row": store["row"],
                "store": old_store,
                "target_changed": target_changed,
                "old_store": old_store,
                "new_store": new_store,
                "delivery": delivery,
                "information": information,
                "menu_exists": None,
                "reason": "메뉴 확인",
                "review_types": compare_result["review_types"],
                "excel_written_parts": compare_result["excel_written_parts"],
                "address_review": compare_result["address_review"],
                "old_address": compare_result["old_address"],
                "new_address": compare_result["new_address"],
                "address_similarity": compare_result["address_similarity"],
                "address_review_reason": compare_result["address_review_reason"],
                "store_name_typo": store_name_typo,
                "store_name_excel": store_name_excel,
                "store_name_baemin": store_name_baemin,
                "candidates": []}
    menu_exists, _ = search_menu(store["menu"], store["item"])
    d.press("back")
    time.sleep(0.5)

    # 7. 기존 메뉴 없으면 후보 추천
    menu_auto_match = False
    menu_auto_name = None
    menu_auto_similarity = 0.0
    menu_candidates = []
    menu_recommendation = None
    if menu_exists is False:
        menu_candidates, menu_recommendation = get_popular_menu_candidates(store["menu"])
        print("인기메뉴 후보:")
        for item in menu_candidates:
            print(f'{item["rank"]}위:', item["menu"], "| 유사도:", f'{item["similarity"] * 100:.1f}%')
        if menu_recommendation:
            print("★ 대체 추천:", menu_recommendation["menu"], "| 유사도:", f'{menu_recommendation["similarity"] * 100:.1f}%')
        else:
            print("★ 대체 추천 없음")
        if menu_recommendation and menu_recommendation["similarity"] >= 0.50:
            menu_auto_match = True
            menu_auto_name = menu_recommendation["menu"]
            menu_auto_similarity = menu_recommendation["similarity"]
            menu_exists = True
            print("※ 메뉴명 표기 차이 자동통과")
            print("기존:", store["menu"])
            print("현재:", menu_auto_name)
            print("유사도:", f"{menu_auto_similarity * 100:.1f}%")

    # 8. 엑셀 비교 / 입력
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
    result = {"status": "FOUND",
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
        print("\n\n################################")
        print(f"[주소 {address_index}/{region_address_total}]", address)
        print("대상처:", len(stores), "개")
        print("################################")

        # 1. 홈 복귀 및 조사 주소 설정
        def restore_address():
            for attempt in range(2):
                print(f"홈 복귀 및 주소 설정 시도: {attempt + 1}/2")
                try:
                    if not go_home():
                        print("홈 복귀 실패 → 재시도")
                        continue
                    if set_address(address):
                        return True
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
            if i > 0:
                need_home = previous_result is None or previous_result.get("status") != "FOUND"

                if not need_home:
                    try:
                        d.press("back")
                        search = d.xpath('//*[@clickable="true" and (contains(@text,"검색") or contains(@content-desc,"검색"))]')
                        if not search.wait(timeout=2):
                            print("검색창 확인 실패 → 홈 복귀")
                            need_home = True
                    except Exception as e:
                        print("검색창 복귀 오류:", type(e).__name__, str(e))
                        need_home = True
                else:
                    print("직전 조사 미진입/보류 → 홈에서 재검색")

                if need_home and not restore_address():
                    print("화면 복구 최종 실패 → 남은 대상처 미조사, 다음 주소 진행")
                    incomplete_addresses.add(address)
                    for pending_store in stores[i:]:
                        review_needed.append({"row": pending_store["row"], "store": pending_store["store"], "reason": "화면 복구 실패 - 미조사"})
                    break

            try:
                result = survey_one(store, ws)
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
    # 실제 조사는 전체 연간 원본 서식의 월 위치를 따라간다. 축약 미리보기 M:AD 고정 금지.
    PREV_COLS = CURR_COLS = RESULT_COLS = None
    if Path(FILE).resolve() == Path(OUTPUT_FILE).resolve():
        raise ValueError("FILE과 OUTPUT_FILE은 서로 다른 파일이어야 합니다.")
    output_exists = Path(OUTPUT_FILE).exists()
    if output_exists and not NEW_SURVEY:
        # 과거 버전의 축약 기본파일도 복구한다. 원본과 작업결과는 백업 후에만 교체.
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
            # 사용자가 초기화를 명시한 경우만 별도 백업 후 원본 연간 양식 완성본으로 교체한다.
            temp_output = Path(OUTPUT_FILE).with_name(
                Path(OUTPUT_FILE).stem + "_new_" + datetime.now().strftime("%Y%m%d%H%M%S%f") + ".xlsx"
            )
            try:
                create_yearly_file(FILE, temp_output, SURVEY_YEAR, SURVEY_MONTH)
                os.replace(temp_output, OUTPUT_FILE)
            finally:
                temp_output.unlink(missing_ok=True)
        else:
            create_yearly_file(FILE, OUTPUT_FILE, SURVEY_YEAR, SURVEY_MONTH)
        wb = load_workbook(OUTPUT_FILE)
        NEW_SURVEY = False
        print("원본 연간 조사표 보존 · 당월 조사 영역 생성:", OUTPUT_FILE)
    else:
        validate_output(OUTPUT_FILE, SURVEY_YEAR, SURVEY_MONTH)
        wb = load_workbook(OUTPUT_FILE)
        print("기존 전월·당월 조사 이어하기 - 조사로그 유지:", OUTPUT_FILE)
    ws = wb[SHEET_NAME]
    PREV_COLS, CURR_COLS, RESULT_COLS = survey_columns(ws, SURVEY_YEAR, SURVEY_MONTH)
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
               preview_only=True, year=2026):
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
    resurvey_path = full_path if mode in ("행", "대상처") and full_path.exists() and not new_survey else output_path
    result_path = full_path if is_full else resurvey_path
    if result_path.resolve() == input_path:
        raise ValueError("실제 결과 파일이 원본 Excel과 같습니다.")
    # 조사 월의 전월이 원본 5행에 없으면 시작 전에 중단한다.
    validate_source(input_path, year, month)
    # 실제 결과는 업로드한 전체 연간 원본에서 직접 생성한다. survey_template.xlsx는 사용하지 않는다.
    if result_path.exists() and not new_survey:
        validate_output(result_path, year, month)
    review_path = input_path if new_survey or not result_path.exists() else result_path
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
    if not new_survey and result_path.exists():
        recover_and_restore_output(input_path, result_path, year, month)
    if mode in ("행", "대상처") and resurvey_path == full_path and not new_survey:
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


# --- 기존 baemin_monthly.py 통합 (기존 내용 유지) ---
# -*- coding: utf-8 -*-
"""월별 누적/전월·당월 조사표를 사용자의 원본 양식으로 변환한다.

이 모듈은 BlueStacks, 조사 자동화 로직에 의존하지 않는다.
사용자 원본 파일은 읽기 전용이며 결과만 별도 파일로 만든다.
"""
import os
import re
import uuid
from copy import copy
from pathlib import Path

from openpyxl import load_workbook

TEMPLATE = Path(__file__).resolve().with_name('survey_template.xlsx')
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
    """사용자 템플릿의 A:L, M:R(전월), S:X(당월), Y:AD(결과)를 보존."""
    source, output = Path(source), Path(output)
    prev_year, prev_month, start = validate_source(source, year, month)
    if not TEMPLATE.is_file():
        raise FileNotFoundError(f'프로젝트 폴더에 survey_template.xlsx가 없습니다: {TEMPLATE}')
    if source.resolve() == output.resolve():
        raise ValueError('원본과 결과 파일은 서로 다른 경로여야 합니다.')
    if output.exists():
        raise FileExistsError(f'기존 결과 파일을 덮어쓰지 않았습니다: {output}')
    if not output.parent.is_dir():
        raise FileNotFoundError(f'결과 저장 폴더가 없습니다: {output.parent}')
    original = load_workbook(source, read_only=True, data_only=True)
    result = load_workbook(TEMPLATE)
    temporary = output.with_name(f'{output.stem}.{uuid.uuid4().hex}.writing.xlsx')
    try:
        src = original['조사자료(rawdata)']
        dst = result['조사자료(rawdata)']
        # 새 조사표 제목은 Streamlit에서 선택한 조사 연월로 설정한다.
        dst['B2'] = f'{year}년 {month}월 외식배달비 조사'
        dst['M5'] = f'{prev_year}.{prev_month}월'
        dst['S5'] = f'{year}.{month}월'
        dst['Y5'] = f'{year}.{month}월 배달비 변동사항'
        source_rows = src.iter_rows(min_row=8, max_col=max(12, start + 5), values_only=True)
        template_last = dst.max_row
        for row in range(8, max(src.max_row, template_last) + 1):
            # read_only Excel은 cell()을 여러 번 조회하면 파일을 반복 탐색하므로 한 행씩 읽는다.
            values = next(source_rows) if row <= src.max_row else ()
            for col in range(1, 13):
                dst.cell(row, col).value = values[col - 1] if col <= len(values) else None
            for offset in range(6):
                index = start + offset - 1
                dst.cell(row, 13 + offset).value = values[index] if index < len(values) else None
                target = dst.cell(row, 19 + offset)
                target.value = None
                font = copy(target.font)
                font.color = 'FF000000'
                target.font = font
            for col in range(25, 31):
                dst.cell(row, col).value = None
        # 전월 템플릿의 배짱할인 목록만 초기화한다. AE19 제목과 AF열/서식은 유지.
        # 이어하기에는 create_monthly_file을 재호출하지 않으므로 기존 결과가 지워지지 않는다.
        for row in range(20, dst.max_row + 1):
            for col in range(31,34):
                dst.cell(row, col).value = None  # AE열~AG열 초기화
        for name in ('조사로그', '자동조사진행'):
            if name in result.sheetnames:
                sheet = result[name]
                if sheet.max_row > 1:
                    sheet.delete_rows(2, sheet.max_row - 1)
        result.save(temporary)
        # 생성 결과는 기존 파일이 존재하지 않을 때만 원자적으로 교체.
        if output.exists():
            raise FileExistsError(f'저장 중 다른 작업이 만든 결과가 있습니다: {output}')
        os.replace(temporary, output)
    finally:
        original.close()
        result.close()
        temporary.unlink(missing_ok=True)
    return output


def monthly_cols(start):
    from openpyxl.utils import get_column_letter
    return {key: get_column_letter(start + i) for i, key in enumerate(MONTH_FIELDS)}


def result_cols():
    return {'change': 'Y', 'store_status': 'Z', 'saver_status': 'AA',
            'one_status': 'AB', 'notes': 'AC'}


# --- 연간 원본 양식 보존 / 축약형 결과 안전 복구 ---
def survey_columns(sheet, year, month):
    """머리글로 전월·당월을 찾아서, 연간 원본의 기존 월 위치에 맞춰 열을 계산한다."""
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
    new = book.create_sheet(sheet_name)
    if src.max_row >= 1:
        for col in range(1, src.max_column + 1):
            a, b = src.cell(1, col), new.cell(1, col)
            b.value = a.value
            if a.has_style:
                b._style = copy(a._style)


def create_yearly_file(source, output, year, month):
    """원본 A:기존 마지막 열을 보존하고 당월 조사와 변동사항만 오른쪽에 추가한다."""
    source, output = Path(source), Path(output)
    py, pm, _ = validate_source(source, year, month)
    if source.resolve() == output.resolve() or output.exists():
        raise FileExistsError('원본을 덮어쓰거나 기존 조사 결과를 초기화하지 않습니다.')
    book = load_workbook(source)
    try:
        sheet = book['조사자료(rawdata)']
        if not _full_year_source(sheet):
            raise ValueError(
                '현재 입력 원본은 전월·당월 2개월 축약형입니다. '
                '1~11월 등 과거 자료가 모두 들어 있는 연간 원본 Excel을 선택해야 합니다. '
                '축약 파일로 원래 연간 서식을 덮어쓰지 않았습니다.'
            )
        prev_start = month_start(sheet, py, pm)
        try:
            current_start = month_start(sheet, year, month)
        except ValueError:
            # 이전 월별 결과/보조표를 옮기거나 지우지 않고 오른쪽에 12월 영역을 추가한다.
            current_start = sheet.max_column + 1
            old_result = prev_start + 6
            for offset in range(6):
                a = sheet.column_dimensions[get_column_letter(prev_start + offset)]
                b = sheet.column_dimensions[get_column_letter(current_start + offset)]
                b.width = a.width
                a = sheet.column_dimensions[get_column_letter(old_result + offset)]
                b = sheet.column_dimensions[get_column_letter(current_start + 6 + offset)]
                b.width = a.width
            for row in range(5, sheet.max_row + 1):
                for offset in range(6):
                    for src_col, dst_col in ((prev_start + offset, current_start + offset),
                                             (old_result + offset, current_start + 6 + offset)):
                        sc, dc = sheet.cell(row, src_col), sheet.cell(row, dst_col)
                        if sc.has_style:
                            dc._style = copy(sc._style)
                        if row <= 7:
                            dc.value = sc.value
                        else:
                            dc.value = None
                            # 전월 빨간 숫자 서식이 새 빈 월에 잘못 남지 않게 초기화.
                            if dc.font.color and dc.font.color.type == 'rgb' and \
                                    str(dc.font.color.rgb).upper().endswith('FF0000'):
                                fresh_font = copy(dc.font)
                                fresh_font.color = 'FF000000'
                                dc.font = fresh_font
            sheet.cell(5, current_start, f'{year}.{month}월')
            sheet.cell(5, current_start + 6, f'{year}.{month}월 배달비 변동사항')
            sheet.merge_cells(start_row=5, start_column=current_start, end_row=5, end_column=current_start + 5)
            sheet.merge_cells(start_row=5, start_column=current_start + 6, end_row=5, end_column=current_start + 11)
        _rename_historical_sheet(book, '조사로그', py, pm)
        _rename_historical_sheet(book, '자동조사진행', py, pm)
        temporary = output.with_name(output.stem + '_생성중_' + datetime.now().strftime('%Y%m%d%H%M%S%f') + '.xlsx')
        try:
            book.save(temporary)
            os.replace(temporary, output)
        except Exception:
            # 실패한 파일은 복구를 위해 그대로 남기고, 성공하기 전 원본은 그대로 유지한다.
            raise
    finally:
        book.close()
    return output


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
    """현재 조사 로그/진행 시트의 내용을 기존 연간 기록과 섞지 않고 옮긴다."""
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
    """저장 실패한 413건 임시 파일을 우선 복구한 뒤 전체 연간 원본 형식으로 복원한다."""
    output = Path(output)
    checkpoint = output.with_name(output.stem + '_저장중.xlsx')
    if not output.exists():
        return
    current_count = _completed_checkpoint_count(output)
    temp_count = _completed_checkpoint_count(checkpoint) if checkpoint.exists() else -1
    selected = checkpoint if temp_count > current_count else output
    # Legacy file: M5=전월, S5=당월, A:AD의 축약 구조.
    sample = load_workbook(selected, read_only=True, data_only=True)
    try:
        sheet = sample['조사자료(rawdata)']
        previous_year, previous_month = previous_period(year, month)
        is_legacy = (sheet.max_column <= 35
                     and str(sheet['M5'].value or '').strip() == f'{previous_year}.{previous_month}월'
                     and str(sheet['S5'].value or '').strip() == f'{year}.{month}월')
    finally:
        sample.close()
    if not is_legacy:
        if selected == checkpoint:
            backup = output.with_name(output.stem + '_저장실패전백업_' + datetime.now().strftime('%Y%m%d_%H%M%S_%f') + '.xlsx')
            copy2(output, backup)
            try:
                os.replace(checkpoint, output)
            except PermissionError as exc:
                raise PermissionError(f'Excel에서 {output} 파일을 닫은 후 이어하기를 실행하세요. 복구용 파일은 {checkpoint}에 있습니다.') from exc
            print(f'저장 실패 복구: {temp_count}건 / 기존 {current_count}건 → {output}')
        return
    source_book = load_workbook(source, read_only=True, data_only=True)
    try:
        if not _full_year_source(source_book['조사자료(rawdata)']):
            raise ValueError('기존 조사 결과가 축약형이지만 저장된 입력 원본도 축약형입니다. 원래 연간 전체 조사표를 복구용으로 지정해야 합니다. 기존 결과는 그대로 보존했습니다.')
    finally:
        source_book.close()
    restore_file = output.with_name(output.stem + '_원본양식복구대기_' + datetime.now().strftime('%Y%m%d_%H%M%S_%f') + '.xlsx')
    create_yearly_file(source, restore_file, year, month)
    year_book = load_workbook(restore_file)
    saved_book = load_workbook(selected)
    try:
        current = year_book['조사자료(rawdata)']
        saved = saved_book['조사자료(rawdata)']
        _, current_cols, result_cols_map = survey_columns(current, year, month)
        curr_start = column_index_from_string(current_cols['store_min'])
        result_start = column_index_from_string(result_cols_map['change'])
        # 전체 745개 대상처가 같은 순서인지 전수 확인해 오염된 복사를 방지한다.
        if current.max_row != saved.max_row:
            raise ValueError('원본과 축약 조사표의 대상 행 수가 달라 자동 복구하지 않았습니다.')
        for row in range(8, current.max_row + 1):
            for col in (8, 9, 12):
                if str(current.cell(row, col).value or '') != str(saved.cell(row, col).value or ''):
                    raise ValueError(f'{row}행의 조사주소·대상처·메뉴가 원본과 다릅니다. 자동 복구를 중단했습니다.')
            # 조사 과정에서 갱신된 대표자명(J)·사업자주소(K)도 누락 없이 복원한다.
            for col in (10, 11):
                source_cell = saved.cell(row, col)
                target_cell = current.cell(row, col)
                target_cell.value = source_cell.value
                if source_cell.font.color and source_cell.font.color.type == 'rgb' and \
                        str(source_cell.font.color.rgb).upper().endswith('FF0000'):
                    target_cell.font = copy(source_cell.font)
            for off in range(6):
                src_cell = saved.cell(row, 19 + off)
                dst_cell = current.cell(row, curr_start + off)
                dst_cell.value = src_cell.value
                if src_cell.font.color and src_cell.font.color.type == 'rgb' and \
                        str(src_cell.font.color.rgb).upper().endswith('FF0000'):
                    dst_cell.font = copy(src_cell.font)
                current.cell(row, result_start + off).value = saved.cell(row, 25 + off).value
        for name in ('조사로그', '자동조사진행'):
            if name in saved_book.sheetnames:
                _copy_saved_sheet(saved_book[name], year_book[name])
        year_book.save(restore_file)
    finally:
        year_book.close()
        saved_book.close()
    # 원본 축약 파일은 반드시 별도 백업. 선택된 저장중 파일도 성공 전에는 삭제하지 않음.
    backup = output.with_name(output.stem + '_축약형보존백업_' + datetime.now().strftime('%Y%m%d_%H%M%S_%f') + '.xlsx')
    copy2(output, backup)
    try:
        os.replace(restore_file, output)
    except PermissionError as exc:
        raise PermissionError(
            f'기존 결과 Excel을 닫아야 원본 연간 양식으로 복구할 수 있습니다. '
            f'완성된 원본 양식 복구본: {restore_file}; 이전 결과 백업: {backup}'
        ) from exc
    print(f'원본 연간 양식 복구 완료: {temp_count if selected == checkpoint else current_count}건 / 기존 축약형 백업: {backup}')

# --- 기존 baemin_debug.py 통합 (capture_failure 이름 충돌만 회피) ---
"""배민 조사 실패 진단: 오류당 화면 PNG, 필터 XML, 요약 JSON 3개만 저장.

기존 _capture_failure_impl(d, stage, reason, context, output_dir=..., error=...)와 호환.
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


def _capture_failure_impl(d, stage, reason, context=None, *, output_dir="debug_captures", error=None):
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
