# -*- coding: utf-8 -*-
"""
[의도]
세트모델 Excel 파일의 D열(CHILD_PART_NO_DESC 등 영문 설명)을 해석하여
E열에 한글 설명을 자동 생성하기 위한 규칙 기반(Rule-based) 해석 및 캐시 엔진입니다.

작성 원칙:
1. 각 용어를 구성 요소별로 분리하여 (1) 약어/코드의 원문 의미 -> (2) 한글 번역 -> (3) 제품 구조 또는 특징 설명 순서로 표기합니다.
2. 동일한 영문 설명은 메모리 캐시(TranslationCache)를 통해 최초 1회만 해석하고 이후 O(1)로 재사용합니다.
3. D열이 빈칸이면 E열도 빈칸("")으로 유지하며, NULL/N/A/없음/번역 불가 등을 입력하지 않습니다.
4. 정확한 의미를 확인할 수 없는 약어나 코드는 임의 추측하지 않고 '확인 필요'로 표기합니다.
"""

import re
import threading
from typing import Dict, List, Optional, Tuple


# ─────────────────────────────────────────────────────────────
# 1. 대표 완전 일치(Exact Match) 표준 해석 사전
# [의도] 사용자 요구사항 예시 및 빈도가 매우 높은 핵심 모델 설명에 대해
#        토씨 하나 틀리지 않는 일관된 표준 해석을 보장합니다.
# ─────────────────────────────────────────────────────────────
EXACT_MATCH_DICT: Dict[str, str] = {
    "2d bottom freezer": "2D: 2 Door, 2도어, Bottom Freezer: 하단 냉동실형, 냉동실이 아래쪽에 위치",
    "1d bottom freezer": "1D: 1 Door, 1도어, Bottom Freezer: 하단 냉동실형, 냉동실이 아래쪽에 위치",
    "5d bottom freezer": "5D: 5 Door, 5도어, Bottom Freezer: 하단 냉동실형, 냉동실이 아래쪽에 위치",
    "4d french door": "4D: 4 Door, 4도어, French Door: 프렌치도어형, 상단 양문형 냉장실과 하단 냉동실로 구성",
    "4d french": "4D: 4 Door, 4도어, French(French Door): 프렌치도어형, 상단 양문형 냉장실과 하단 냉동실로 구성",
    "3d french": "3D: 3 Door, 3도어, French(French Door): 프렌치도어형, 상단 양문형 냉장실과 하단 냉동실로 구성",
    "3d f/d drawer": "3D: 3 Door, 3도어, F/D: French Door, 프렌치도어형(상단 양문형 냉장실 구조), Drawer: 서랍형 하단 냉동실 구조",
    "side by side": "Side by Side: 양문형, 냉장실과 냉동실이 좌우로 나란히 배치된 구조",
    "top freezer": "Top Freezer: 상단 냉동실형, 냉동실이 위쪽에 위치",
    "dishwasher": "Dishwasher: 식기세척기, 고온수와 세척 날개로 식기를 자동 세척·건조하는 주방 가전",
    "built-in dishwasher": "Built-In: 빌트인(매립형), 주방 가구장 내부에 매립 설치하는 구조, Dishwasher: 식기세척기",
    "soundbar": "Soundbar: 사운드바, TV 하단에 가로로 배치하는 바(Bar) 형태의 일체형 스피커 구조",
    "soundbar_os": "Soundbar: 사운드바, TV 하단 가로 배치형 일체형 스피커, OS: Outsourcing, 외주 생산 모델",
    "hi-power soundbar": "Hi-Power: High Power, 고출력 사양, Soundbar: 사운드바, TV 하단 배치형 일체형 스피커",
    "bluetooth speaker": "Bluetooth Speaker: 블루투스 스피커, 근거리 무선 통신으로 음원을 재생하는 스피커",
    "bluetooth speaker_os": "Bluetooth Speaker: 블루투스 무선 스피커, OS: Outsourcing, 외주 생산 모델",
    "hts speaker": "HTS: Home Theater System, 홈시어터 시스템, Speaker: 다채널 입체 음향 스피커",
    "speaker hts": "Speaker: 스피커, HTS: Home Theater System, 홈시어터 다채널 음향 시스템",
    "speaker hts_os": "Speaker: 스피커, HTS: Home Theater System, 홈시어터 시스템, OS: Outsourcing, 외주 생산 모델",
    "air cleaner": "Air Cleaner: 공기청정기, 실내 공기를 흡입하여 필터로 미세먼지·유해가스를 정화하는 기기",
    "wearable air cleaner": "Wearable: 착용형(웨어러블), 얼굴 등에 착용하는 형태, Air Cleaner: 휴대용 전자식 마스크형 공기청정기",
    "air conditioner": "Air Conditioner: 에어컨, 실내 온도 및 습도를 조절하는 냉방·공조 기기",
    "air circulator": "Air Circulator: 에어 써큘레이터, 직진성 바람을 일으켜 실내 공기를 순환시키는 기기",
    "air washer": "Air Washer: 에어워셔, 자연기화식 수분 입자로 가습과 공기 정화를 동시에 수행하는 기기",
    "dehumidifier": "Dehumidifier: 제습기, 실내 습기를 흡입·응축하여 제거하는 기기",
    "humidifier": "Humidifier: 가습기, 실내 공간에 수분을 공급하여 습도를 높이는 기기",
    "clothes dryer": "Clothes Dryer: 의류 건조기, 회전 드럼과 열풍·제습 방식으로 젖은 의류를 건조하는 기기",
    "clothes stacked washer dryer": "Clothes Stacked Washer Dryer: 상하 적층형 세탁·건조기(워시타워), 하단 세탁기와 상단 건조기가 수직 일체형으로 결합된 구조",
    "clothes_styler": "Clothes Styler: 의류관리기(스타일러), 무빙행어와 스팀·저온 건조로 의류의 구김과 냄새를 관리하는 기기",
    "clothes_styler_built in": "Clothes Styler: 의류관리기(스타일러), Built In: 빌트인(가구장 매립 설치형 구조)",
    "shoes_styler": "Shoes Styler: 슈즈스타일러(신발관리기), 스팀과 제습 물질로 신발을 살균·건조·탈취하는 기기",
    "shoes_case": "Shoes Case: 슈케이스(신발 보관·전시함), 적정 온습도 유지 및 조명 연출이 가능한 모듈형 신발 보관함",
    "water purifier": "Water Purifier: 정수기, 수도관을 통해 유입된 물을 필터로 여과하여 공급하는 기기",
    "water ionizer": "Water Ionizer: 이온수기, 정수를 전기분해하여 알칼리 이온수 등을 생성하는 기기",
    "water filter": "Water Filter: 정수 필터, 물속 불순물과 잔류 염소를 걸러내는 교체형 필터",
    "external water filter": "External Water Filter: 외장형 정수 필터, 기기 외부 배관에 연결하여 급수를 여과하는 필터",
    "freezer": "Freezer: 냉동고, 식재료를 영하 온도로 냉동 보관하는 전용 기기",
    "built-in freezer": "Built-In: 빌트인(가구장 매립형 구조), Freezer: 냉동고(냉동 전용 보관 기기)",
    "built-in lader": "Built-In: 빌트인(가구장 매립형 구조), Lader(Larder): 라더(냉장 전용고, 냉동실 없이 전체가 냉장실로 구성된 구조)",
    "built-in ref": "Built-In: 빌트인(가구장 매립형 구조), REF: Refrigerator, 냉장고",
    "built-in wine ref": "Built-In: 빌트인(가구장 매립형 구조), Wine REF: Wine Refrigerator, 와인셀러(와인 전용 정온 보관 냉장고)",
    "wine ref": "Wine REF: Wine Refrigerator, 와인셀러, 와인 보관에 적합한 온도와 습도를 유지하는 전용 냉장고",
    "gimchi ref": "Gimchi REF: Kimchi Refrigerator, 김치냉장고, 김치 숙성 및 정온 냉각 보관을 위한 전용 냉장고",
    "large ref": "Large: 대형 용량 사양, REF: Refrigerator, 일반 대형 냉장고",
    "medium ref": "Medium: 중형 용량 사양, REF: Refrigerator, 중형 냉장고",
    "medium refrigerator": "Medium Refrigerator: 중형 냉장고, 중형 용량 규격의 가정용 냉장고",
    "small ref": "Small: 소형 용량 사양, REF: Refrigerator, 소형 냉장고",
    "x large ref": "X Large: Extra Large(초대형 용량 사양), REF: Refrigerator, 특대형 냉장고",
    "ultra x large ref": "Ultra X Large: Ultra Extra Large(초특대형 용량 사양), REF: Refrigerator, 초특대형 냉장고",
    "refrigerator_freezer": "Refrigerator_Freezer: 냉장·냉동 겸용 냉장고, 냉장실과 냉동실이 함께 구성된 구조",
    "multi door 4door": "Multi Door: 멀티도어형(다문형 냉장고 구조), 4Door: 4도어(상하좌우 4개의 도어로 분리 개폐하는 구조)",
    "dios": "DIOS: 디오스(LG 주방가전·냉장고 브랜드 라인업)",
    "chest": "Chest: 체스트형(뚜껑형), 상단 도어를 위로 여닫는 수평형 냉동고·김치냉장고 구조",
    "chimney": "Chimney: 침니형(굴뚝형) 주방 후드, 조리 시 발생하는 연기와 냄새를 배출하는 환기 구조",
    "induction": "Induction: 인덕션 전기레인지, 자기장으로 전용 금속 용기를 직접 유도 가열하는 조리 기기",
    "induction(freestanding hob)": "Induction: 인덕션(유도 가열 전기레인지), Freestanding Hob: 프리스탠딩 쿡탑(독립 거치형 화구 구조)",
    "radiant": "Radiant: 하이라이트(라디언트) 전기레인지, 세라믹 상판 아래 발열체가 직접 가열되는 조리 기기",
    "single oven": "Single Oven: 싱글 오븐, 단일 조리실 구조의 오븐 기기",
    "solo(c/top)": "Solo: 일반형 전자레인지(단독 마이크로파 가열 방식), C/Top: Counter Top, 카운터탑(조리대 위 거치형 구조)",
    "convection(c/top)": "Convection: 컨벡션 오븐(열풍 순환 가열 방식), C/Top: Counter Top, 카운터탑(조리대 위 거치형 구조)",
    "solar combi(c/top)": "Solar Combi: 광파오븐(광파 히터와 마이크로파 복합 조리 방식), C/Top: Counter Top, 카운터탑(조리대 거치형 구조)",
    "adv solar combi(c/top)": "Adv: Advanced(고급형), Solar Combi: 광파오븐(복합 조리 방식), C/Top: Counter Top, 카운터탑(조리대 거치형 구조)",
    "neochdef pro solo(c/top)": "NeoChef PRO: 네오셰프 프로 라인업, Solo: 일반형 전자레인지, C/Top: Counter Top, 카운터탑(조리대 거치형 구조)",
    "brewing machine": "Brewing Machine: 수제맥주 제조기(홈브루), 캡슐 원료로 발효·숙성하여 맥주를 제조하는 기기",
    "coffeemaker": "Coffeemaker: 커피메이커, 원두나 캡슐로 커피를 추출하는 주방 기기",
    "electric cooker": "Electric Cooker: 전기쿠커(전기가열 조리기)",
    "electric kettle": "Electric Kettle: 전기주전자(전기포트), 물을 빠르게 가열하는 소형 가전",
    "IH pressure electric rice-cooker": "IH: Induction Heating(유도 가열 방식), Pressure Electric Rice-Cooker: 압력 전기밥솥, 내솥 전체를 가열해 고압으로 취사하는 구조",
    "ih pressure electric rice-cooker": "IH: Induction Heating(유도 가열 방식), Pressure Electric Rice-Cooker: 압력 전기밥솥, 내솥 전체를 가열해 고압으로 취사하는 구조",
    "ih mixed": "IH Mixed: Induction Heating(인덕션) + 하이라이트 복합형 전기레인지, 두 가지 화구 방식을 혼합 배치한 구조",
    "harvester": "Harvester: 식물생활가전(틔운), 실내에서 온도·조명·양액을 자동 제어해 식물을 재배하는 기기",
    "harvester pod": "Harvester: 식물생활가전(틔운), POD: 전용 씨앗키트 모듈(씨앗·배지 일체형 패키지)",
    "massage chair": "Massage Chair: 안마의자, 전신 마사지 모듈과 에어셀이 탑재된 헬스케어 체어",
    "pedestal": "Pedestal: 페데스탈(하단 받침대/수납대), 세탁기·건조기 아래에 결합하여 높이를 높여주는 받침 구조물",
    "stacking kit": "Stacking Kit: 스태킹 키트(직렬 설치 연결 브라켓), 세탁기 위에 건조기를 안전하게 적층 고정하는 부속품",
    "pac_slim inverter_lst": "고효율 인버터 슬림 스탠드형 패키지 에어컨(PAC) 설치 자재·배관 키트",
    "pac_slim inverter_ist": "고효율 인버터 슬림 스탠드형 패키지 에어컨(PAC) 설치 자재·배관 키트",
    "not define": "Not Define: 미정의 항목, 확인 필요",
}


class SetModelTranslator:
    """
    [의도]
    D열 영문 설명을 구문/패턴 및 토큰 단위로 정밀 파싱하여
    '약어 원문 의미 -> 한글 번역 -> 제품 구조 또는 특징 설명' 형식의 한국어 설명으로 변환합니다.
    """

    def __init__(self):
        self.cache: Dict[str, str] = {}
        self.brief_cache: Dict[str, str] = {}
        self.lock = threading.Lock()

    # [의도] 빈도가 높은 핵심 항목의 한 줄 간략 설명(E열) 표준 매핑
    BRIEF_EXACT_DICT: Dict[str, str] = {
        "2d bottom freezer": "냉장실 위쪽·냉동실 아래쪽 2도어 냉장고",
        "1d bottom freezer": "하단 냉동실형 1도어 냉장고",
        "5d bottom freezer": "하단 냉동실형 5도어 냉장고",
        "4d french door": "상단 양문·하단 냉동실 4도어 프렌치도어 냉장고",
        "4d french": "상단 양문·하단 냉동실 4도어 프렌치도어 냉장고",
        "3d french": "상단 양문·하단 냉동실 3도어 프렌치도어 냉장고",
        "3d f/d drawer": "서랍형 하단 냉동실 3도어 프렌치도어 냉장고",
        "side by side": "냉장실·냉동실 좌우 배치 양문형 냉장고",
        "top freezer": "상단 냉동실형 냉장고",
        "dishwasher": "고온 세척 및 건조 기능의 식기세척기",
        "built-in dishwasher": "주방 가구장 매립 설치형 빌트인 식기세척기",
        "soundbar": "TV 하단 배치형 일체형 사운드바 스피커",
        "soundbar_os": "외주 생산(ODM/OEM) TV 사운드바 스피커",
        "hi-power soundbar": "고출력 TV 하단 배치형 사운드바 스피커",
        "bluetooth speaker": "블루투스 무선 스피커",
        "bluetooth speaker_os": "외주 생산(ODM/OEM) 블루투스 무선 스피커",
        "hts speaker": "홈시어터(HTS) 다채널 입체 음향 스피커",
        "speaker hts": "홈시어터(HTS) 다채널 스피커 시스템",
        "speaker hts_os": "외주 생산 홈시어터(HTS) 스피커",
        "air cleaner": "실내 미세먼지·유해가스 정화 공기청정기",
        "wearable air cleaner": "착용형 전자식 마스크형 공기청정기",
        "air conditioner": "실내 냉방·온습도 조절 에어컨",
        "air circulator": "실내 공기 순환용 에어 써큘레이터",
        "air washer": "자연기화식 가습·공기정화 에어워셔",
        "dehumidifier": "실내 습기 제거용 제습기",
        "humidifier": "실내 가습기",
        "clothes dryer": "회전 드럼 열풍·제습 방식 의류 건조기",
        "clothes stacked washer dryer": "상하 일체형 원바디 세탁·건조기(워시타워)",
        "clothes_styler": "스팀·무빙행어 의류관리기(스타일러)",
        "clothes_styler_built in": "가구장 매립 설치형 빌트인 스타일러",
        "shoes_styler": "스팀·탈취 기능 신발관리기(슈즈스타일러)",
        "shoes_case": "모듈형 신발 보관·전시함(슈케이스)",
        "water purifier": "필터 여과 직수·저수형 정수기",
        "water ionizer": "전기분해 알칼리 이온수기",
        "water filter": "교체형 정수 필터",
        "external water filter": "외부 배관 연결형 외장 정수 필터",
        "freezer": "영하 온도 냉동 전용 보관고",
        "built-in freezer": "가구장 매립형 빌트인 냉동고",
        "built-in lader": "가구장 매립형 냉장 전용고(라더)",
        "built-in ref": "가구장 매립형 빌트인 냉장고",
        "built-in wine ref": "가구장 매립형 빌트인 와인셀러",
        "wine ref": "와인 정온·습도 보관 전용 와인셀러",
        "gimchi ref": "김치 숙성·정온 보관 전용 김치냉장고",
        "large ref": "대형 가정용 냉장고",
        "medium ref": "중형 가정용 냉장고",
        "medium refrigerator": "중형 가정용 냉장고",
        "small ref": "소형 냉장고",
        "x large ref": "특대형 대용량 냉장고",
        "ultra x large ref": "초특대형 대용량 냉장고",
        "refrigerator_freezer": "냉장·냉동 겸용 냉장고",
        "multi door 4door": "상하좌우 4도어 분리 개폐 멀티도어 냉장고",
        "dios": "디오스(DIOS) 프리미엄 냉장고 라인업",
        "chest": "상단 뚜껑형 수평 냉동고·김치냉장고",
        "chimney": "침니형(굴뚝형) 주방 환기 후드",
        "induction": "자기장 유도 가열 인덕션 전기레인지",
        "induction(freestanding hob)": "독립 거치형 프리스탠딩 인덕션 레인지",
        "radiant": "세라믹 상판 발열체 하이라이트 전기레인지",
        "single oven": "단일 조리실 구조 싱글 오븐",
        "solo(c/top)": "조리대 거치형 일반 전자레인지",
        "convection(c/top)": "조리대 거치형 열풍 순환 컨벡션 오븐",
        "solar combi(c/top)": "조리대 거치형 광파오븐(복합 조리)",
        "adv solar combi(c/top)": "조리대 거치형 고급형 광파오븐",
        "neochdef pro solo(c/top)": "네오셰프 프로 일반형 전자레인지",
        "brewing machine": "캡슐 발효·숙성 수제맥주 제조기(홈브루)",
        "coffeemaker": "원두·캡슐 추출 커피메이커",
        "electric cooker": "전기가열 방식 전기쿠커",
        "electric kettle": "고속 가열 전기주전자(전기포트)",
        "ih pressure electric rice-cooker": "IH 유도 가열 압력 전기밥솥",
        "ih mixed": "인덕션·하이라이트 복합형 전기레인지",
        "harvester": "실내 식물생활가전(틔운)",
        "harvester pod": "식물생활가전(틔운) 전용 씨앗키트 모듈",
        "massage chair": "전신 마사지·에어셀 탑재 안마의자",
        "pedestal": "세탁기·건조기 하단 받침대/수납대(페데스탈)",
        "stacking kit": "세탁기·건조기 직렬 적층 고정 브라켓",
        "pac_slim inverter_lst": "슬림 스탠드형 인버터 패키지 에어컨 설치 배관 자재",
        "pac_slim inverter_ist": "슬림 스탠드형 인버터 패키지 에어컨 설치 배관 자재",
        "not define": "미정의 항목 (확인 필요)",
    }

    def translate(self, raw_text: Optional[str]) -> str:
        """
        [의도]
        단일 셀 텍스트를 받아 상세 설명(F열)을 반환합니다.
        빈칸이나 결측치는 빈 문자열("")로 반환하며, 캐시에 존재하면 즉시 재사용합니다.
        """
        if raw_text is None:
            return ""
        text = str(raw_text).strip()
        if not text or text.lower() in ("nan", "none", "null", "<na>"):
            return ""

        with self.lock:
            if text in self.cache:
                return self.cache[text]

        result = self._interpret_text(text)

        with self.lock:
            self.cache[text] = result
        return result

    def _summarize_from_detail(self, raw_text: str, detail_text: str) -> str:
        """
        [의도]
        상세 설명(F열)에서 약어 원어와 부연 괄호를 걷어내고 핵심 한글 요약(E열)을 생성합니다.
        """
        lower_t = raw_text.lower().strip()
        if lower_t in self.BRIEF_EXACT_DICT:
            return self.BRIEF_EXACT_DICT[lower_t]

        if not detail_text:
            return ""
        if detail_text == f"{raw_text}: 확인 필요":
            return f"{raw_text} (확인 필요)"

        # '약어: 설명' 구조에서 각 절의 핵심 한글 부분만 추출
        segments = [seg.strip() for seg in re.split(r",\s*(?=[A-Za-z0-9가-힣/()_-]+\s*:)", detail_text) if seg.strip()]
        keywords: List[str] = []
        for seg in segments:
            # '키: 값' 분리
            if ":" in seg:
                _, val = seg.split(":", 1)
                val = val.strip()
            else:
                val = seg.strip()

            if "확인 필요" in val:
                continue

            # 괄호 안 부연 설명 제거 (단, (UHD), (OLED) 등 짧은 영문 약어 괄호는 유지 가능하나 가독성을 위해 긴 한글 부연만 제거)
            val_clean = re.sub(r"\([^)]{6,}\)", "", val).strip()
            # '영문 풀네임, 한글명' 구조일 때 한글이 포함된 조각 우선 선택
            sub_parts = [p.strip() for p in val_clean.split(",") if p.strip()]
            chosen = ""
            for p in sub_parts:
                if re.search(r"[가-힣]", p):
                    chosen = p
                    break
            if not chosen and sub_parts:
                chosen = sub_parts[0]

            chosen = re.sub(r"\s{2,}", " ", chosen).strip(" ,·")
            if chosen and chosen not in keywords:
                keywords.append(chosen)

        if not keywords:
            # 한글이 전혀 추출되지 않은 경우 상세 설명 앞부분 축약
            short = re.sub(r"\([^)]{6,}\)", "", detail_text).strip()
            return short[:60] + ("..." if len(short) > 60 else "")

        summary = " · ".join(keywords[:5])
        if len(summary) > 72:
            summary = " · ".join(keywords[:3])
        return summary

    def translate_brief(self, raw_text: Optional[str], detail_text: Optional[str] = None) -> str:
        """
        [의도]
        단일 셀 텍스트를 받아 간략 설명(E열)을 반환합니다.
        """
        if raw_text is None:
            return ""
        text = str(raw_text).strip()
        if not text or text.lower() in ("nan", "none", "null", "<na>"):
            return ""

        with self.lock:
            if text in self.brief_cache:
                return self.brief_cache[text]

        detail = detail_text if detail_text is not None else self.translate(text)
        brief = self._summarize_from_detail(text, detail)

        with self.lock:
            self.brief_cache[text] = brief
        return brief

    def translate_pair_batch(self, unique_texts: List[str]) -> Dict[str, Tuple[str, str]]:
        """
        [의도]
        중복 제거된 고유 문장 리스트를 일괄 해석하여 {원문: (간략 설명, 상세 설명)} 매핑을 반환합니다.
        """
        mapping: Dict[str, Tuple[str, str]] = {}
        for t in unique_texts:
            detail = self.translate(t)
            brief = self.translate_brief(t, detail)
            mapping[t] = (brief, detail)
        return mapping

    def translate_batch(self, unique_texts: List[str]) -> Dict[str, str]:
        """
        [의도]
        중복 제거된 고유 문장 리스트를 일괄 번역하여 캐시에 적재하고 매핑 사전을 반환합니다.
        """
        mapping: Dict[str, str] = {}
        for t in unique_texts:
            mapping[t] = self.translate(t)
        return mapping

    def _interpret_text(self, text: str) -> str:
        lower_t = text.lower().strip()

        # 1. 완전 일치 사전 조회
        if lower_t in EXACT_MATCH_DICT:
            return EXACT_MATCH_DICT[lower_t]

        # 2. 카테고리별 전용 패턴 파서 (TV/모니터/프로젝터/냉장고/세탁기/공조기/노트북/청소기/조명 등)
        parsed = (
            self._try_parse_refrigerator(text)
            or self._try_parse_tv_monitor_projector(text)
            or self._try_parse_washer_dryer_styler(text)
            or self._try_parse_hvac_aircon(text)
            or self._try_parse_vacuum_cleaner(text)
            or self._try_parse_pc_notebook_tablet(text)
            or self._try_parse_lighting_module(text)
            or self._try_parse_beauty_medical(text)
            or self._try_parse_iot_sensor(text)
            or self._try_parse_tiiun_harvester(text)
            or self._try_parse_audio_video(text)
            or self._try_parse_kitchen_cooking(text)
        )
        if parsed:
            return parsed

        # 3. 범용 토큰/구문 분리 해석기 (General Component Parser)
        return self._parse_general_components(text)

    # ─────────────────────────────────────────────────────────
    # 세부 도메인별 구조화 파서
    # ─────────────────────────────────────────────────────────

    def _try_parse_refrigerator(self, text: str) -> Optional[str]:
        t = text.strip()
        tl = t.lower()

        # 단독 CU 용량 표기 (예: 19CU, 20CU, 32CU)
        m_cu = re.match(r"^(\d+)\s*cu$", tl)
        if m_cu:
            cu = m_cu.group(1)
            return f"{cu}CU: {cu} Cubic Feet, {cu}큐빅피트(냉장고 내부 용량 규격 단위)"

        # SxS + CU / Plumbing / Water purifier 조합
        if "sxs" in tl or "side by side" in tl:
            parts = []
            if "built-in" in tl:
                parts.append("Built-in: 빌트인(가구장 매립 설치형 구조)")
            if "water purifier" in tl:
                parts.append("Water Purifier: 정수기 일체형(전면 얼음·정수 디스펜서 탑재)")
            if "refrigerator" in tl:
                parts.append("Refrigerator: 냉장고")
            parts.append("SxS: Side by Side, 양문형 냉장고, 냉장실과 냉동실이 좌우로 나란히 배치된 구조")
            m_c = re.search(r"(\d+)\s*cu\b", tl)
            if m_c:
                c_val = m_c.group(1)
                parts.append(f"{c_val}CU: {c_val} Cubic Feet({c_val}큐빅피트 용량)")
            elif re.search(r"sxs\s+(\d+)\b", tl):
                c_val = re.search(r"sxs\s+(\d+)\b", tl).group(1)
                parts.append(f"{c_val}(CU): {c_val} Cubic Feet({c_val}큐빅피트 용량)")
            m_in = re.search(r"(\d+)\s*inch", tl)
            if m_in:
                parts.append(f"{m_in.group(1)} inch: {m_in.group(1)}인치 규격")
            if "plumbing" in tl:
                parts.append("Plumbing: 직수관 연결형, 외부 수도 배관을 직접 연결하여 급수하는 방식")
            return ", ".join(parts)

        # 1D/2D/3D/4D/5D, Multi Door, BF, DIOS + M-PJT / F/D / WP / Swing / Plumbing
        if any(k in tl for k in ["m-pjt", "f/d", "f/door", "bottom freezer", "multi door", "large ref,", "medium ref,"]):
            parts = []
            if tl.startswith("1d ") or tl.startswith("1door"):
                parts.append("1D(1Door): 1 Door, 1도어(단문형 구조)")
            elif tl.startswith("2d "):
                parts.append("2D: 2 Door, 2도어")
            elif tl.startswith("3d "):
                parts.append("3D: 3 Door, 3도어")
            elif tl.startswith("4d "):
                parts.append("4D: 4 Door, 4도어")
            elif tl.startswith("5d "):
                parts.append("5D: 5 Door, 5도어")
            elif "multi door" in tl:
                parts.append("Multi Door: 멀티도어형, 다문형 분리 개폐 구조")
            elif tl.startswith("bf "):
                parts.append("BF: Bottom Freezer, 하단 냉동실형(냉동실이 아래쪽에 위치)")
            elif tl.startswith("dios"):
                parts.append("DIOS: 디오스(LG 프리미엄 주방가전·냉장고 브랜드)")

            if "wp" in re.split(r"[\s_\-]+", tl):
                parts.append("WP: Water Purifier, 정수기 일체형(전면 급수·얼음 디스펜서 탑재)")
            elif "water purifier" in tl:
                parts.append("Water Purifier: 정수기 일체형(전면 급수·얼음 디스펜서 탑재)")

            if "f/d" in tl or "f/door" in tl or "french" in tl:
                label = "F/D" if "f/d" in tl else ("F/Door" if "f/door" in tl else "French Door")
                parts.append(f"{label}: French Door, 프렌치도어형, 상단 양문형 냉장실과 하단 냉동실로 구성")
            elif "bottom freezer" in tl:
                parts.append("Bottom Freezer: 하단 냉동실형, 냉동실이 아래쪽에 위치")

            if "plumbing" in tl:
                parts.append("Plumbing: 직수관 연결형, 외부 수도 배관을 직접 연결하여 급수하는 방식")
            if "swing" in tl:
                parts.append("Swing: 스윙 도어형, 하단 칸도 좌우 여닫이 도어로 개폐하는 구조")
            if "drawer" in tl:
                parts.append("Drawer: 서랍형, 하단 칸을 앞뒤 서랍식으로 여닫는 구조")
            if "m-pjt" in tl:
                parts.append("M-PJT: M-Project(모듈러/오브제 패널 교체형 프로젝트 모델)")
            if "body" in re.split(r"[\s_\-]+", tl):
                parts.append("Body: 본체 유닛(전면 도어 패널 제외 기본 본체)")
            if "panel" in re.split(r"[\s_\-]+", tl):
                parts.append("Panel: 전면 교체형 도어 패널")

            # Large REF, Medium REF 세부 사양
            if tl.startswith("large ref,") or tl.startswith("medium ref,"):
                prefix = "Large REF: 대형 냉장고(Refrigerator)" if tl.startswith("large") else "Medium REF: 중형 냉장고(Refrigerator)"
                parts = [prefix]
                rest = t.split(",", 1)[1]
                for seg in [s.strip() for s in rest.split(",") if s.strip()]:
                    sl = seg.lower()
                    if "gidc" in sl:
                        parts.append("GIDC: Global Inverter Door Cooling, 글로벌 인버터 도어쿨링 적용")
                    elif "non door cooling" in sl:
                        parts.append("Non Door Cooling: 도어쿨링(전면 냉기 분사) 미적용 일반 냉각 구조")
                    elif "y handle" in sl:
                        parts.append("Y Handle: Y자형 외장 핸들 구조")
                    elif "vogue handle" in sl:
                        parts.append("Vogue Handle: 보그 스타일 핸들 구조")
                    elif "pcm finish" in sl:
                        parts.append("PCM Finish: Pre-Coated Metal, 컬러 강판 표면 마감")
                    elif "innox" in sl or "inox" in sl:
                        parts.append(f"{seg}: 이녹스(스테인리스 스틸 메탈 질감) 컬러")
                    elif "white" in sl:
                        parts.append(f"{seg}: 화이트 컬러")
                    elif "inverter" in sl:
                        parts.append("Inverter: 인버터 고효율 가변 압축기 적용")
                    else:
                        parts.append(f"{seg}: 모델 세부 규격/코드")
                return ", ".join(parts)

            if parts:
                return ", ".join(parts)

        if tl == "refrigerator,frost free,gidc,cs handle":
            return (
                "Refrigerator: 냉장고, Frost Free: 간냉식(성에 제거 자동 순환 냉각 구조), "
                "GIDC: Global Inverter Door Cooling(인버터 도어쿨링), CS Handle: CS형 핸들 구조"
            )

        if tl == "ref accessory":
            return "REF: Refrigerator(냉장고), Accessory: 냉장고 전용 부속품·액세서리"
        if tl == "ref sales parts":
            return "REF: Refrigerator(냉장고), Sales Parts: 판매용 교체 부품·부속"
        if tl == "kimchi container":
            return "Kimchi Container: 김치통(김치냉장고 전용 밀폐 보관 용기)"

        return None

    def _try_parse_tv_monitor_projector(self, text: str) -> Optional[str]:
        t = text.strip()
        tl = t.lower()

        # [의도] TV 액세서리(Except for PDP TV 등)가 본체 PDP TV 규칙에 먼저 걸리지 않도록 최우선 판별합니다.
        if "tv acc" in tl or "tv etc" in tl:
            parts = []
            if "commercial_" in tl:
                parts.append("Commercial: 상업용 디스플레이 부속")
            if "instrument" in tl:
                parts.append("TV Acc Instrument: TV Accessory Instrument, TV 설치 기구물·전용 액세서리")
            elif "lamp" in tl:
                parts.append("TV Acc Lamp: TV Accessory Lamp, TV 백라이트/램프 부품")
            elif "speaker" in tl:
                parts.append("TV Acc Speaker: TV Accessory Speaker, TV 전용 스피커 액세서리")
            else:
                parts.append("TV etc.: TV 기타 부속품·액세서리")
            if "except for pdp tv" in tl:
                parts.append("Except for PDP TV: PDP(플라즈마) TV를 제외한 일반 LCD/OLED TV용 규격")
            elif "(pdp tv)" in tl:
                parts.append("PDP TV: Plasma Display Panel TV(플라즈마 TV) 전용 규격")
            return ", ".join(parts)

        # Commercial / Hotel / Signage + LED LCD TV / OLED TV / Monitor / PDP TV
        if any(k in tl for k in ["led lcd tv", "oled tv", "lcd tv", "pdp tv", "pdp_pentouch tv", "led display", "oled display", "life style display", "super slim tv", "flat tv", "lcd monitor", "oled monitor", "tv monitor"]):
            parts = []
            if tl.startswith("commercial(hotel)_"):
                parts.append("Commercial(Hotel): 상업용(호텔 객실 및 비즈니스 전용 모델)")
            elif tl.startswith("commercial_"):
                parts.append("Commercial: 상업용(사이니지·비즈니스 디스플레이)")
            elif tl.startswith("signage_"):
                parts.append("Signage: 디지털 사이니지(상업용 정보·광고 디스플레이)")

            if "premium oled tv" in tl:
                parts.append("Premium OLED TV: 프리미엄 올레드(Organic Light Emitting Diode, 자체발광 유기발광다이오드) TV")
            elif "oled tv" in tl:
                parts.append("OLED TV: Organic Light Emitting Diode TV, 올레드(자체발광 디스플레이) TV")
            elif "oled display" in tl:
                parts.append("OLED Display: 올레드(Organic Light Emitting Diode) 상업용/대형 디스플레이")
            elif "oled monitor" in tl:
                parts.append("OLED Monitor: 올레드(Organic Light Emitting Diode) 자체발광 패널 모니터")
            elif "led lcd tv" in tl:
                parts.append("LED LCD TV: LED 백라이트 기반 LCD(Liquid Crystal Display, 액정 디스플레이) TV")
            elif "lcd tv" in tl:
                parts.append("LCD TV: Liquid Crystal Display TV, 액정 디스플레이 TV")
            elif "led display" in tl:
                parts.append("LED Display: LED(발광다이오드) 기반 대형 디스플레이")
            elif "life style display" in tl:
                parts.append("Life Style Display: 라이프스타일 스크린(스탠바이미 등 무빙·인테리어형 디스플레이)")
            elif "pdp_pentouch tv" in tl:
                parts.append("PDP Pentouch TV: Plasma Display Panel, 전용 펜 터치 판서 기능이 탑재된 플라즈마 TV")
            elif "pdp tv" in tl:
                parts.append("PDP TV: Plasma Display Panel TV, 플라즈마 디스플레이 패널 TV")
            elif "super slim tv" in tl:
                parts.append("Super Slim TV: 슈퍼 슬림 브라운관(CRT) TV, 두께를 줄인 슬림형 브라운관 구조")
            elif "flat tv" in tl:
                parts.append("Flat TV: 평면 브라운관(CRT) TV, 화면 유리가 평평한 구조")
            elif "tv monitor" in tl:
                parts.append("TV Monitor: TV 튜너가 내장되어 TV 시청과 PC 모니터를 겸용하는 디스플레이")
            elif "lcd monitor" in tl:
                parts.append("LCD Monitor: Liquid Crystal Display Monitor, 액정 디스플레이 PC/상업용 모니터")

            # 인치수 추출
            m_inch = re.search(r"(?:tv|display|monitor)\s+(\d{2,3})\b", tl)
            if m_inch:
                inch = m_inch.group(1)
                parts.append(f"{inch}: {inch}인치(화면 대각선 크기)")

            # 괄호/후미 해상도 및 옵션
            if "o/s" in tl or re.search(r"\bos\b", tl):
                parts.append("O/S(OS): Outsourcing, 외주 생산(ODM/OEM) 사양")
            if "b2b" in tl:
                parts.append("B2B: Business to Business, 기업·상업용 납품 사양")
            if "in-house" in tl or "inhouse" in tl:
                parts.append("In-house: 자체 생산(인하우스) 사양")
            if "mft wide" in tl:
                parts.append("MFT WIDE: Multi-Function/Monitor Wide, 와이드 화면비 모니터 패널 규격")
            elif "wide" in tl:
                parts.append("WIDE: 와이드 화면 비율(16:9 또는 21:9 등 가로 확장형 화면 구조)")
            if "one quick" in tl:
                parts.append("One Quick: 원퀵(카메라·마이크·전자칠판이 결합된 올인원 화상회의 디스플레이)")
            if "idb" in tl:
                parts.append("IDB: Interactive Digital Board, 터치 판서가 가능한 전자칠판 구조")

            # 해상도
            if "8k" in tl:
                parts.append("8K: 8K Ultra HD(7680x4320 초고해상도)")
            elif re.search(r"\b(?:ud|uhd)\b", tl) or "(ud)" in tl or "(uhd)" in tl or "ud)" in tl or "uhd)" in tl:
                label = "UD" if "ud" in tl and "uhd" not in tl else "UHD"
                parts.append(f"{label}: Ultra HD, 4K 초고화질(3840x2160 해상도)")
            elif "qhd" in tl:
                parts.append("QHD: Quad HD, 고화질(2560x1440 해상도)")
            elif "fhd" in tl:
                parts.append("FHD: Full HD, 풀HD(1920x1080 해상도)")
            elif "hd+" in tl:
                parts.append("HD+: High Definition Plus(1600x900 등 향상된 HD 해상도)")
            elif re.search(r"\bhd\b", tl) or "(hd)" in tl or "hd)" in tl:
                parts.append("HD: High Definition, 일반 HD(1366x768 해상도)")
            elif "xga" in tl:
                parts.append("XGA: Extended Graphics Array(1024x768 해상도 규격)")

            return ", ".join(parts)

        # Commercial LED Signage / Monitor Accessory
        if tl.startswith("commercial_led signage") or tl.startswith("commercial_monitor") or tl.startswith("commercial_tv"):
            if "indoor above fine pitch" in tl:
                return "Commercial: 상업용, LED Signage: LED 사이니지 전광판, Indoor Above Fine Pitch: 실내용 표준 픽셀 피치(픽셀 간격이 파인피치보다 넓은 구조)"
            if "indoor below fine pitch" in tl:
                return "Commercial: 상업용, LED Signage: LED 사이니지 전광판, Indoor Below Fine Pitch: 실내용 미세 픽셀 피치(초고밀도 파인피치 구조)"
            if "outdoor above fine pitch" in tl:
                return "Commercial: 상업용, LED Signage: LED 사이니지 전광판, Outdoor Above Fine Pitch: 실외용 표준 픽셀 피치 방수·고휘도 구조"
            if "system controller" in tl:
                return "Commercial: 상업용, LED Signage System Controller: LED 전광판 화면 송출 및 시스템 제어 컨트롤러"
            if "monitor board" in tl:
                return "Commercial: 상업용, Monitor Board: 모니터 회로 보드 부품"
            if "supersign elite" in tl:
                return "Commercial: 상업용, Monitor Solution SuperSign Elite: 슈퍼사인 엘리트(상업용 사이니지 콘텐츠 원격 관리 소프트웨어 솔루션)"
            if "monitor speaker" in tl:
                return "Commercial: 상업용, Monitor Speaker: 상업용 모니터 탈부착/외장 스피커"
            if "monitor stand (one quick)" in tl:
                return "Commercial: 상업용, Monitor Stand: 모니터 거치 스탠드, One Quick: 원퀵 화상회의 디스플레이 전용 이동식 스탠드"
            if "monitor stand" in tl:
                return "Commercial: 상업용, Monitor Stand: 상업용 디스플레이 거치 스탠드"

        # 프로젝터 (PJTR)
        if tl.startswith("pjtr"):
            parts = ["PJTR: Projector, 프로젝터(시네빔 등 화면 투사 영상 기기)"]
            if "laser" in tl:
                parts.append("Laser: 레이저 광원 투사 방식")
            if "mobile" in tl:
                parts.append("MOBILE: 휴대용 소형 프로젝터")
            if "led" in tl:
                parts.append("LED: LED 광원 투사 방식")
            if "av" in re.split(r"\s+", tl):
                parts.append("AV: Audio Visual, 홈시네마·영상 감상용")
            if "data" in tl:
                parts.append("DATA: 데이터·프레젠테이션 투사용")
            if "b2b" in tl:
                parts.append("B2B: Business to Business, 기업·회의실용")
            if "dlp" in tl:
                parts.append("DLP: Digital Light Processing, 미세 거울(DMD 칩) 반사식 투사 구조")
            if "uhd" in tl:
                parts.append("UHD: Ultra HD(4K 3840x2160 초고해상도)")
            elif "fhd" in tl or "1080p" in tl:
                parts.append("FHD(1080P): Full HD(1920x1080 풀HD 해상도)")
            elif "wxga" in tl:
                parts.append("WXGA: Wide XGA(1280x800 와이드 해상도)")
            elif "720p" in tl:
                parts.append("720p: HD(1280x720 해상도)")
            return ", ".join(parts)

        if tl.startswith("projector accessory"):
            if "cinebeam q stand" in tl:
                return "Projector Accessory: 프로젝터 전용 액세서리, CineBeam Q Stand: 시네빔 큐(CineBeam Q) 프로젝터 거치용 스탠드"
            return "Projector Accessory: 프로젝터 전용 거치대 및 부속 액세서리"

        if tl == "monitor stand":
            return "Monitor Stand: 모니터를 책상이나 바닥에 거치하고 높이·각도를 조절하는 스탠드"
        if tl == "mnt/pjt acc":
            return "MNT: Monitor(모니터), PJT: Projector(프로젝터), ACC: Accessory(전용 부속품 및 액세서리)"
        if tl == "tv subwoofer":
            return "TV Subwoofer: TV 연결용 서브우퍼(저음역대 보강 전용 스피커)"
        if tl == "tvrack":
            return "TV Rack: TV 거치용 랙(선반/장식장 구조물)"

        return None

    def _try_parse_washer_dryer_styler(self, text: str) -> Optional[str]:
        t = text.strip()
        tl = t.lower()

        if any(tl.startswith(p) for p in ["clothes washer", "clothes dryer", "clothes stacked", "refur_clothes", "washtower", "6.5 kg, plastic body", "8kg, semi automatic", "twin tube wm"]):
            parts = []
            if tl.startswith("refur_"):
                parts.append("Refur: Refurbished, 리퍼비시(재정비) 모델")

            if "clothes stacked washer dryer" in tl or tl.startswith("washtower"):
                if "washtower" in tl:
                    parts.append("WashTower: 워시타워, 세탁기와 건조기가 상하 직렬 일체형으로 결합된 구조")
                else:
                    parts.append("Clothes Stacked Washer Dryer: 상하 일체형 세탁·건조기(워시타워), 세탁기와 건조기를 수직 결합한 구조")
                if "_dryer" in tl:
                    parts.append("Dryer: 상단 의류 건조기 유닛")
                elif "_washer" in tl or "washer 600" in tl:
                    parts.append("Washer: 하단 세탁기 유닛")
            elif "clothes washer" in tl:
                parts.append("Clothes Washer: 의류 세탁기")
            elif "clothes dryer" in tl:
                parts.append("Clothes Dryer: 의류 건조기")
            elif "semi-automatic washing machine" in tl or "semi automatic washing machine" in tl:
                cap = "6.5Kg" if "6.5" in tl else "8Kg"
                body_str = ", Plastic Body: 플라스틱 외관 바디 사양" if "plastic body" in tl else ""
                return f"{cap}: 세탁 용량 {cap}{body_str}, Semi-Automatic Washing Machine: 반자동 세탁기(세탁과 탈수 수조가 분리되거나 수동 급배수가 필요한 구조)"
            elif "twin tube wm-manual" in tl:
                return "Twin Tube: 2조식(세탁조와 탈수조가 나란히 분리된 구조), WM: Washing Machine(세탁기), Manual: 수동식 반자동 제어 방식"

            # 세부 기술/옵션 추출
            if "heatpump combo" in tl:
                parts.append("Heatpump Combo: 히트펌프 일체형 세탁건조기(워시콤보), 단일 드럼에서 세탁과 저온 제습 건조를 모두 수행하는 올인원 구조")
            if "drum(dd)" in tl:
                parts.append("Drum: 드럼세탁기(전면 투입식), DD: Direct Drive, 다이렉트 드라이브(벨트 없이 모터가 드럼에 직결된 인버터 구동 구조)")
            elif "_drum" in tl:
                parts.append("Drum: 드럼세탁기(전면 도어 투입 및 낙차 세탁 구조)")
            if "front loader" in tl:
                parts.append("Front Loader: 전면 투입식 드럼세탁기 구조")
            if "pulsator(auto)" in tl:
                parts.append("Pulsator(Auto): 전자동 통돌이 세탁기, 하단 회전판(펄세이터) 물살로 세탁하는 상부 투입식 구조")
            elif "twin tub_pulsator" in tl:
                parts.append("Twin Tub: 2조식(세탁조·탈수조 분리형), Pulsator: 회전판 물살 세탁 구조")
            if "turbo drum" in tl:
                parts.append("Turbo Drum: 터보드럼 통돌이 세탁기, 세탁통과 하단 회전판이 반대로 회전해 강력한 물살을 만드는 구조")
            if "mini wash" in tl:
                parts.append("Mini Wash: 미니워시, 본체 하단에 결합해 소량·분리 세탁을 수행하는 소형 통돌이 세탁기")
            if "comangs" in tl:
                parts.append("Comangs: 꼬망스, 소량 삶음·아기옷 세탁이 가능한 소형 드럼세탁기")
            if "steam" in tl:
                parts.append("Steam: 스팀 살균·구김 완화 기능 탑재")
            if "ai wt" in tl:
                parts.append("AI WT: AI WashTower, 인공지능 맞춤 세탁·건조 워시타워 사양")
            elif "led wt" in tl or "wt led" in tl:
                parts.append("LED WT: LED 디스플레이 조작부가 적용된 워시타워 사양")
            if "commercial" in tl:
                parts.append("Commercial: 상업용(코인세탁소·다중시설용 고내구 설계)")
            if "giant c" in tl:
                parts.append("Giant C: 자이언트 C(상업용 중대형 세탁·건조기 라인업)")
            if "titan c" in tl or "titant c" in tl or "titan l" in tl:
                parts.append("Titan: 타이탄(상업용 대용량 세탁·건조기 라인업)")
            if "victor2" in tl:
                parts.append("Victor2: 빅터2 플랫폼 샤시 모델")

            # 용량(kg) 및 인치 추출
            m_kg = re.search(r"(\d{2})\s*kg", tl)
            if m_kg:
                parts.append(f"{m_kg.group(1)}kg: 세탁/건조 용량 {m_kg.group(1)}kg")
            elif re.search(r"_(24|25)$", tl):
                yr_or_kg = re.search(r"_(24|25)$", tl).group(1)
                parts.append(f"{yr_or_kg}: {yr_or_kg}kg 용량(또는 {yr_or_kg}년형 규격)")

            if "7inch lcd" in tl or '7"lcd' in tl or '7\\"lcd' in tl:
                parts.append("7inch LCD: 7인치 풀터치 LCD 통합 조작부 디스플레이")
            if "auto dt" in tl:
                parts.append("Auto DT: Auto Detergent, 세제·섬유유연제 자동 투입 기능")
            if "energy 1grade" in tl:
                parts.append("Energy 1grade: 에너지 소비효율 1등급 사양")

            # 색상/외관
            if "stainless silver (vcm)" in tl:
                parts.append("Stainless Silver(VCM): Vinyl Coated Metal, 스테인리스 실버 필름 코팅 강판 외관")
            if "space black" in tl:
                parts.append("Space Black: 스페이스 블랙 컬러")
            if "beige" in tl:
                parts.append("Beige: 베이지 컬러")
            if "green" in tl:
                parts.append("Green: 그린 컬러")
            if "white" in tl:
                parts.append("White: 화이트 컬러")
            if "rose gold rim" in tl:
                parts.append("Rose Gold Rim: 로즈골드 도어 테두리(림) 마감")
            if "_os" in tl:
                parts.append("OS: Outsourcing, 외주 생산 사양")
            if ", th, vi" in tl:
                parts.append("TH: Thailand(태국향/생산), VI: Voice Interaction(음성 안내/인식 사양)")

            return ", ".join(parts)

        if tl == "dryer accessory / parts":
            return "Dryer Accessory / Parts: 의류 건조기 전용 부속 액세서리 및 교체 부품"
        if tl == "front loader accessory / parts":
            return "Front Loader Accessory / Parts: 전면 투입식 드럼세탁기 전용 부속 액세서리 및 부품"
        if tl == "styler accessory / parts":
            return "Styler Accessory / Parts: 의류관리기(스타일러) 전용 부속 액세서리 및 부품"
        if tl == "wm non-prod":
            return "WM: Washing Machine(세탁기), Non-Prod: Non-Production, 비양산(전시·테스트·부속용) 자재"
        if tl == "wmplate":
            return "WMPLATE: Washing Machine Plate, 세탁기 설치용 하단 보강 플레이트(상판/받침판)"

        return None

    def _try_parse_hvac_aircon(self, text: str) -> Optional[str]:
        t = text.strip()
        tl = t.lower()

        # GHP 상세 문장 (KOREA, R410A, GHP_... 또는 Changwon, R410a, GHP_...)
        if "ghp" in tl:
            if tl == "ghp accessory":
                return "GHP: Gas Heat Pump(가스 히트펌프 냉난방기), Accessory: 전용 부속 액세서리"
            if tl == "ghp odu_set":
                return "GHP: Gas Heat Pump(가스 히트펌프 냉난방기), ODU: Outdoor Unit(실외기), SET: 세트 구성"
            if tl == "ghp_cst_mechanical part":
                return "GHP: Gas Heat Pump(가스 히트펌프), CST: Cassette(천장형 카세트 실내기), Mechanical Part: 기구물 부품"

            parts = []
            if "korea" in tl:
                parts.append("KOREA: 국내향(한국 사양)")
            elif "changwon" in tl:
                parts.append("Changwon: 창원 공장 생산 사양")
            if "r410a" in tl:
                parts.append("R410A: 친환경 에어컨 냉매 규격")
            parts.append("GHP: Gas Heat Pump, 가스 히트펌프 시스템 냉난방기")
            if "front panel" in tl:
                parts.append("Front Panel: 천장형 실내기 전면 그릴 패널")
            if "idu" in tl or "i/d" in tl:
                parts.append("IDU(I/D): Indoor Unit, 실내기")
            if "cassette" in tl:
                parts.append("Cassette: 천장 매립 카세트형 구조")
            m_way = re.search(r"([124])\s*way", tl)
            if m_way:
                w = m_way.group(1)
                parts.append(f"{w}Way: {w}방향 바람 토출 구조")
            m_kw = re.search(r"(\d+\.\d+)\s*kw", tl)
            if m_kw:
                parts.append(f"{m_kw.group(1)}kW: 냉난방 용량 {m_kw.group(1)}킬로와트")
            m_ch = re.search(r"([a-z/]+)\s+chassis", tl)
            if m_ch:
                parts.append(f"{m_ch.group(1).upper()} Chassis: {m_ch.group(1).upper()} 규격 실내기 외함 샤시")
            if "grill type" in tl:
                parts.append("Grill Type: 흡입/토출 그릴형 전면 패널 구조")
            if "g-style" in tl:
                parts.append("G-Style: G스타일 디자인 패널")
            return ", ".join(parts)

        # 공조기/에어컨 주요 키워드 검사
        hvac_keywords = [
            "split", "solit", "slim type", "slim premium", "pac", "cac", "rac", "multi v", "multi-v",
            "multi fixed", "fixed multi", "flexible multi", "multi_lst", "air conditioner (",
            "ceiling", "cassette_", "duct_",
            "ducted", "convertible_", "console_", "cooling & heating", "air to water h/p",
            "universal o/d", "unitary", "wall mounted", "floor standing", "indoor model",
            "indoor unit", "outdoor model", "out door model", "outdoor unit", "single cac",
            "normal single wall", "inverter_gift_ist", "ce-cvt ac", "airside_dx", "cold_chain",
            "coldchain", "refrigerated transportation"
        ]
        if any(k in tl for k in hvac_keywords):
            parts = []

            if tl.startswith("air conditioner ("):
                parts.append("Air Conditioner: 에어컨(실내 냉방·공조 기기)")
            elif "air to water h/p" in tl:
                parts.append("Air to Water H/P: Air to Water Heat Pump(AWHP), 공기열원 히트펌프 냉온수·난방 시스템")
            elif "multi v" in tl or "multi-v" in tl or tl.startswith("mv_"):
                parts.append("Multi V(MV): 멀티V, 대용량 빌딩용 고효율 시스템 에어컨")
            elif "flexible multi" in tl:
                parts.append("Flexible Multi: 실외기 1대에 다양한 형태의 실내기를 자유롭게 조합 연결하는 다배관 멀티 에어컨")
            elif "fixed multi" in tl or "multi fixed" in tl or tl == "multi_lst":
                parts.append("Multi(Fixed Multi): 다실 연결형 멀티 에어컨 시스템")
            elif "pac" in re.split(r"[\s_\-()]+", tl):
                parts.append("PAC: Package Air Conditioner, 패키지 에어컨(스탠드형 대용량 냉난방기)")
            elif "rac" in re.split(r"[\s_\-()]+", tl):
                parts.append("RAC: Residential Air Conditioner, 가정용 에어컨")
            elif "cac" in re.split(r"[\s_\-()]+", tl):
                parts.append("CAC: Commercial Air Conditioner, 상업용 에어컨")

            if "1 ton" in tl:
                parts.append("1 TON: 1냉동톤(약 3.5kW급 냉방 용량 규격)")
            if "1.5 tr" in tl:
                parts.append("1.5 TR: 1.5 Ton of Refrigeration(1.5냉동톤 냉방 용량 규격)")

            if "inverter" in tl or "_inv_" in tl:
                parts.append("Inverter(Inv): 인버터 방식, 냉방 부하에 따라 압축기 회전수를 조절하는 고효율 구조")

            if "single split wall" in tl or "split wall" in tl or "normal single wall" in tl or "wall mounted" in tl:
                parts.append("Single Split Wall(Wall Mounted): 1:1 분리형 벽걸이 에어컨, 실내기(벽면 거치)와 실외기가 배관으로 분리된 구조")
            elif "solit" in tl or "1 ton split" in tl:
                parts.append("Split AC: 실내기와 실외기가 분리된 분리형 에어컨 구조")
            elif "single split frame" in tl:
                parts.append("Single Split Frame: 1:1 분리형 스탠드 프레임 에어컨, 바닥 거치형 실내기와 실외기 분리 구조")
            elif "slim" in tl or "floor standing" in tl:
                parts.append("Slim(Floor Standing): 슬림 스탠드형 에어컨, 바닥에 세워 설치하는 세로형 구조")
            elif "ceiling cassette" in tl or "cassette" in tl or "_cst_" in tl:
                parts.append("Ceiling Cassette(CST): 천장 매립 카세트형 에어컨, 천장에 매립되어 상부에서 바람을 토출하는 구조")
            elif "ceiling & floor" in tl or "convertible" in tl or "ce-cvt" in tl:
                parts.append("Ceiling & Floor(Convertible): 천장·바닥 겸용 에어컨, 환경에 따라 천장 부착 또는 바닥 설치가 가능한 구조")
            elif "ducted split" in tl or "ceiling concealed duct" in tl or "ceiling duct" in tl or "duct" in tl:
                parts.append("Duct: 천장 매립 덕트형 에어컨, 천장 내부 풍로(덕트)를 통해 다수의 공간으로 냉온풍을 공급하는 구조")
            elif "console" in tl:
                parts.append("Console: 콘솔형 에어컨, 바닥이나 벽면 하단에 밀착 설치하는 공조 구조")
            elif "unitary" in tl:
                parts.append("Unitary: 유니터리 공조기(북미형 중앙 덕트식 주택·상업용 냉난방 시스템)")

            if "dx ahu" in tl:
                parts.append("DX AHU: Direct Expansion Air Handling Unit, 직팽식 공조기(냉매를 열교환기에 직접 공급하는 대형 공기조화기)")
            if "doas" in tl:
                parts.append("DOAS: Dedicated Outdoor Air System, 외기 전담 공조 시스템(외부 신선 공기 도입 및 제습 공조기)")
            if "cold_chain" in tl or "coldchain" in tl or "refrigerated transportation" in tl:
                parts.append("Cold Chain: 콜드체인(저온 유통 냉동·냉장 설비 시스템)")
            if "cdu" in tl:
                parts.append("CDU: Condensing Unit, 콘덴싱 유닛(냉동·냉장용 실외 응축기 유닛)")

            # C/O, H/P, Cooling & Heating
            if "c/o" in tl:
                parts.append("C/O: Cooling Only, 냉방 전용 모델")
            elif "h/p" in tl or "heat pump" in tl:
                parts.append("H/P(Heat Pump): 히트펌프, 냉방과 난방이 모두 가능한 냉난방 겸용 구조")
            elif "cooling & heating" in tl:
                parts.append("Cooling & Heating: 냉난방 겸용 모델")
            elif "cooling" in tl:
                parts.append("Cooling: 냉방 전용 모델")

            if "deoderizer" in tl or "deodorizer" in tl:
                parts.append("With Deodorizer: 탈취 필터(냄새 제거 기능) 탑재")

            # 실내기 / 실외기 / 세트 / 부품 구분
            if any(x in tl for x in ["_i/d", "-i/d", " i/d", "_id", "indoor"]):
                parts.append("I/D(Indoor): Indoor Unit, 실내기(실내 열교환 및 바람 토출 유닛)")
            if any(x in tl for x in ["_o/d", "-o/d", " o/d", "outdoor", "out door"]):
                parts.append("O/D(Outdoor): Outdoor Unit, 실외기(압축기 및 실외 열교환 유닛)")
            if "_set" in tl or " set" in tl or "set contains" in tl:
                if "two units" in tl:
                    parts.append("SET CONTAINS TWO UNITS: 실내기·실외기 등 2개 유닛으로 구성된 세트")
                elif "three units" in tl:
                    parts.append("THE SET CONTAINS THREE UNITS: 다배관 등 3개 유닛으로 구성된 세트")
                else:
                    parts.append("Set: 실내기·실외기(또는 부속) 통합 세트 구성")
            if "_ist" in tl or "_lst" in tl:
                parts.append("Ist(Installation): 설치 자재·배관 키트 사양")
            if "gift" in tl:
                parts.append("Gift(Domestic): 국내 판촉/사은품(또는 패키지 부속) 구성")
            if "mechanical option part" in tl or "mechanical part" in tl or "_part" in tl:
                parts.append("Part(Mechanical Option Part): 에어컨 설치용 기구물 옵션 및 교체 부품")
            if "accessory" in tl or "acc_" in tl:
                parts.append("Accessory: 에어컨 전용 부속 액세서리")
            if "outsourcing" in tl or "odm" in tl:
                parts.append("Outsourcing(ODM): 외주 개발·생산 모델")

            # Multi V 세부 실외기 특성
            if "ground sourced" in tl:
                parts.append("Ground Sourced: 지열 열원 이용 방식")
            elif "water" in tl and "air to water" not in tl:
                parts.append("Water: 수열원(냉각수 순환) 열교환 방식")
            elif "sync" in tl:
                parts.append("SYNC: 냉난방 동시형(실내기별로 냉방과 난방을 동시에 운전하는 구조)")
            elif "super/plus" in tl:
                parts.append("SUPER/Plus: 고효율 슈퍼/플러스 시리즈 라인업")
            elif "modular" in tl:
                parts.append("MODULAR: 모듈형(여러 실외기를 연결해 용량을 확장하는 구조)")
            elif "rhp" in tl:
                parts.append("RHP: Recovery Heat Pump(열회수형 히트펌프 및 급탕 복합 사양)")

            if parts:
                return ", ".join(parts)

        return None

    def _try_parse_vacuum_cleaner(self, text: str) -> Optional[str]:
        t = text.strip()
        tl = t.lower()

        if any(k in tl for k in [
            "h/stick", "canister", "dumping station", "robotic", "bed cleaner",
            "vacuum cleaner", "a5,", "a7,", "a7 ", "a9 air", "a9x", "r9", "m9",
            "카밍베이지, new qss", "크림스카이, 물걸레", "filter(vacuum", "nozzle(vacuum",
            "equipment(vc)", "mini motorized tool"
        ]):
            if tl == "m9":
                return "M9: 코드제로 M9(오브제컬렉션 로봇 물걸레 전용 청소기 모델)"
            if tl == "r9":
                return "R9: 코드제로 R9(자율주행 프리미엄 로봇청소기 모델)"
            if tl.startswith("r9 "):
                rest = t[3:].strip()
                return f"R9: 코드제로 R9 로봇청소기, {rest}: 오브제/플러스 라인업 및 외관 컬러 사양"

            parts = []
            if "h/stick(cordless)" in tl:
                parts.append("H/Stick(Cordless): Handstick Cordless, 무선 핸디스틱 청소기(손잡이와 흡입관이 연결된 상중심 무선 청소기 구조)")
            elif "multi cyclone(canister)" in tl:
                parts.append("Multi Cyclone(Canister): 멀티 싸이클론(다중 원심력 먼지 분리 구조) 캐니스터형(본체 바퀴 이동식) 진공청소기")
            elif "single cyclone(canister)" in tl:
                parts.append("Single Cyclone(Canister): 싱글 싸이클론(단일 원심력 먼지 분리 구조) 캐니스터형(본체 이동식) 진공청소기")
            elif "cordless (canister)" in tl:
                parts.append("Cordless(Canister): 무선 배터리 방식의 캐니스터(본체 바퀴 이동식) 진공청소기")
            elif "bag(canister)" in tl:
                parts.append("Bag(Canister): 교체형 먼지봉투를 사용하는 캐니스터형(본체 이동식) 진공청소기")
            elif "dumping station" in tl:
                parts.append("Dumping Station(Vacuum Cleaner): 무선/로봇청소기 전용 자동 먼지비움·충전 거치 스테이션(올인원타워)")
            elif "robotic mop" in tl:
                parts.append("Robotic Mop: 자율주행 로봇 물걸레 청소기")
            elif tl.startswith("robotic"):
                parts.append("Robotic: 자율주행 로봇청소기")
            elif "bed cleaner" in tl:
                parts.append("Bed Cleaner(Hand Held): 핸디형 침구 청소기, 진동 펀치와 회전 브러시로 침구류 먼지를 흡입하는 전용 청소기")

            # 모델 시리즈 (A5, A7, A9, A9X)
            for series in ["A9X 3.0", "A9X Lite", "A9X", "A9 Air", "A9 Plus", "A941", "A951", "A7", "A5"]:
                if series.lower() in tl:
                    parts.append(f"{series}: 코드제로 {series} 무선 청소기 라인업")
                    break

            if "매칭 타워" in tl or "매칭 올인원타워" in tl or "matching tower" in tl or "aio tower" in tl or "compact tower" in tl:
                parts.append("Tower(All-in-One/Matching Tower): 청소기 거치·충전 및 먼지비움 일체형 타워 스테이션")
            if "nr-hive station" in tl:
                parts.append("NR-HIVE Station: 로봇청소기 자동 먼지비움·물걸레 스팀 세척·살균 올인원 스테이션")
            if "new qss" in tl:
                parts.append("New QSS: Quick Stand Station, 신형 자립형 간편 충전 거치대 사양")
            if "komp" in tl:
                if "non komp" in tl:
                    parts.append("Non Komp: 먼지 압축(Kompressor) 기능 미적용 일반 먼지통 구조")
                else:
                    parts.append("Komp: Kompressor, 먼지통 내부 회전 날개로 흡입된 먼지를 압축하는 구조")
            if "water mop" in tl or "wet mop" in tl or "물걸레" in tl or ", mop" in tl:
                if "not included" in tl or "미포함" in tl or "물걸레 없음" in tl or "물걸레x" in tl:
                    parts.append("Wet Mop Not Included: 물걸레 흡입구 미포함 구성")
                    if "pcb" in tl:
                        parts.append("PCB(Printed Circuit Board): 추후 물걸레 노즐 장착 시 호환 작동 가능한 메인 회로기판 적용")
                else:
                    parts.append("Water/Wet Mop: 회전 물걸레 청소 기능(노즐) 포함")
            if "steam" in tl or "스팀" in tl:
                parts.append("Steam: 고온 스팀 물걸레(또는 스팀 살균 세척) 기능 탑재")
            if "침구포함" in tl or "침구 포함" in tl or ", bed," in tl:
                parts.append("Bed Nozzle: 침구 전용 흡입구 포함")
            elif "침구없음" in tl or "침구 없음" in tl or "침구x" in tl:
                parts.append("침구 흡입구 미포함")
            if "듀얼배터리" in tl or "dual" in tl:
                parts.append("Dual Battery: 교체용 포함 듀얼 배터리(2개) 구성")
            elif "싱글배터리" in tl or "싱글베터리" in tl or "싱글 배터리" in tl:
                parts.append("Single Battery: 기본 싱글 배터리(1개) 구성")
            if "10000pa" in tl:
                parts.append("10000Pa: 최대 10,000파스칼(Pa) 초강력 흡입력 사양")

            # 청소기 부품/소모품 특수 문장
            if "before your visit" in tl or "방문 전 부족한 소모품" in tl:
                return "Vacuum Cleaner Parts: 청소기 케어 서비스용 소모품 세트(관리제 1개 및 교체용 먼지봉투 4개 구성)"
            if tl == "vacuum cleaner parts":
                return "Vacuum Cleaner Parts: 진공청소기 전용 교체 부품 및 소모품"
            if tl == "filter(vacuum cleaner)":
                return "Filter(Vacuum Cleaner): 진공청소기 내부 미세먼지 여과용 교체 필터"
            if tl == "nozzle(vacuum cleaner)":
                return "Nozzle(Vacuum Cleaner): 진공청소기 바닥/틈새 흡입구(노즐) 부속"
            if tl == "equipment(vc)":
                return "Equipment(VC): Vacuum Cleaner Equipment, 진공청소기 관련 부속 설비·액세서리"
            if tl == "mini motorized tool(pet, bed)":
                return "Mini Motorized Tool(Pet, Bed): 내부 회전 브러시 모터가 내장되어 반려동물 털과 침구 먼지를 흡입하는 소형 전동 노즐"
            if "detergent_washing mop for robotic vacuum" in tl:
                return "Detergent Washing Mop for Robotic Vacuum: 로봇청소기 물걸레 자동 세척 스테이션 전용 세정제(관리제)"

            if parts:
                return ", ".join(parts)

        return None

    def _try_parse_pc_notebook_tablet(self, text: str) -> Optional[str]:
        t = text.strip()
        tl = t.lower()

        # 노트북/올인원/데스크톱/태블릿/그램 패턴
        m_model = re.search(r"\((\d{2}[a-z]{1,2}\d{2,3}[a-z0-9]*)\)", tl)
        if m_model or any(tl.startswith(p) for p in ["nt ", "aio ", "dt ", "25 gram", "14z95u", "22_gram_mouse", "tablet ", "spark 15-l", "hybrid intel"]):
            if tl == "22_gram_mouse(msa2)":
                return "22 Gram Mouse(MSA2): 22년형 LG 그램(gram) 노트북 전용 무선 마우스 액세서리(모델코드 MSA2)"
            if tl.startswith("tablet "):
                parts = ["Tablet: 태블릿 PC(휴대용 터치스크린 컴퓨터)"]
                if "krmkt" in tl:
                    parts.append("KRMKT: Korea Market, 한국 내수 시장용")
                if "android" in tl:
                    parts.append("Android: 안드로이드 모바일 운영체제(OS)")
                if "lte" in tl:
                    parts.append("LTE: Long Term Evolution, 이동통신 데이터 네트워크 지원")
                if "wifi" in tl:
                    parts.append("WiFi: 무선랜 전용 연결 방식")
                return ", ".join(parts)

            parts = []
            if tl.startswith("aio "):
                parts.append("AIO: All-In-One PC, 모니터와 본체가 하나로 결합된 일체형 데스크톱 PC 구조")
            elif tl.startswith("dt "):
                parts.append("DT: Desktop PC, 본체 분리형 데스크톱 컴퓨터")
            elif tl.startswith("nt "):
                parts.append("NT: Notebook PC, 휴대용 노트북 컴퓨터")
            elif "gram" in tl:
                parts.append("gram: LG 그램 초경량 노트북 라인업")
                if "360" in tl:
                    parts.append("360: 360도 회전 터치스크린 힌지가 적용된 투인원(2-in-1) 컨버터블 노트북 구조")
            else:
                parts.append("PC/Notebook: LG 노트북(또는 PC) 라인업")

            if m_model:
                code = m_model.group(1).upper()
                inch = code[:2]
                parts.append(f"{code}: {inch}인치 화면 규격 모델 시리즈 코드")

            # CPU / GPU / RAM / Battery / Display / OS
            if "intel core" in tl:
                parts.append("Intel Core: 인텔 코어 프로세서(CPU) 탑재")
            elif "amd ryzen" in tl:
                parts.append("AMD Ryzen: AMD 라이젠 프로세서(CPU) 탑재")
            elif "qualcomm" in tl:
                parts.append("Qualcomm: 퀄컴 스냅드래곤 모바일 프로세서 탑재")
            elif "pentium" in tl:
                parts.append("Pentium: 인텔 펜티엄 보급형 프로세서 탑재")

            if "nvidia" in tl:
                parts.append("NVIDIA GeForce/RTX: 엔비디아 외장 그래픽카드(GPU) 탑재")
            elif "intel arc" in tl:
                parts.append("Intel Arc: 인텔 아크 그래픽 아키텍처 적용")
            elif "intel iris xe" in tl:
                parts.append("Intel Iris Xe: 인텔 아이리스 Xe 내장 그래픽 적용")
            elif "intel uhd graphics" in tl or "intel hd graphics" in tl or "hd graphics" in tl:
                parts.append("Intel HD/UHD Graphics: 인텔 내장 그래픽 칩셋 적용")

            if "lpddr5x" in tl:
                parts.append("LPDDR5x: Low Power DDR5x, 저전력 초고속 메모리 규격")
            elif "lpddr5" in tl:
                parts.append("LPDDR5: Low Power DDR5, 저전력 고속 메모리 규격")

            if "wqxga" in tl:
                parts.append("WQXGA: 2560x1600 고해상도 디스플레이")
            elif "wuxga" in tl:
                parts.append("WUXGA: 1920x1200 와이드 해상도 디스플레이")
            if "oled" in tl:
                parts.append("OLED: 유기발광다이오드 자체발광 디스플레이 패널")
            elif "lcd" in tl:
                parts.append("LCD: 액정 디스플레이 패널")

            m_wh = re.search(r"(\d{2})\s*wh", tl)
            if m_wh:
                parts.append(f"{m_wh.group(1)}Wh: {m_wh.group(1)}와트시(Watt-hour) 배터리 용량")

            if "tbt" in tl:
                parts.append("TBT: Thunderbolt, 썬더볼트 초고속 데이터·영상 입출력 포트 지원")

            if "non-os" in tl or "nonos" in tl:
                parts.append("Non-OS: Operating System 미포함(윈도우 미설치 프리도스 모델)")
            elif "windows" in tl or "win10" in tl or "win8" in tl:
                parts.append("Windows(Win): 마이크로소프트 윈도우 운영체제(OS) 기본 탑재")
            elif "android os" in tl:
                parts.append("Android OS: 안드로이드 운영체제 탑재")

            return ", ".join(parts)

        if tl in ("pc accessory", "pc accessaries etc", "notebook accessories"):
            return f"{t}: PC 및 노트북 전용 주변기기·부속 액세서리"

        return None

    def _try_parse_lighting_module(self, text: str) -> Optional[str]:
        t = text.strip()
        tl = t.lower()

        if tl.startswith("indoor module") or tl.startswith("bulb 10w") or tl.startswith("pls 700w") or tl == "smart bulb":
            if tl == "smart bulb":
                return "Smart Bulb: 스마트 전구, 무선 통신으로 밝기와 전원을 원격 제어하는 LED 조명"
            if tl.startswith("bulb 10w"):
                k_val = "3000K(전구색/웜화이트 색온도)" if "3000k" in tl else "5000K(주백색/주광색 색온도)"
                return f"Bulb 10W: 10와트(W) 소비전력 LED 전구, {k_val}, Non-Dimming: 밝기 조절(디밍) 미지원 일반형, 130D: 130도 빛 확산각 구조"
            if tl.startswith("pls 700w"):
                return "PLS 700W: Plasma Lighting System(700W급 고출력 플라즈마 조명 시스템), Indoor Module Assembly: 실내용 조명 모듈 조립체(2세대)"

            parts = ["Indoor Module: 실내용 LED 조명 기구 모듈(또는 세부 구성 부품)"]
            if "downlight" in tl or "downtlight" in tl:
                parts.append("Downlight: 다운라이트(천장 매립형 원형 조명 기구 구조)")
            elif "panel light" in tl or "gaya" in tl or "slim flat" in tl:
                parts.append("Panel Light(Gaya/Slim Flat): 천장 부착·매립형 평판 LED 면조명 구조")
            m_w = re.search(r"(\d+)\s*w\b", tl)
            if m_w:
                parts.append(f"{m_w.group(1)}W: {m_w.group(1)}와트 소비전력 규격")
            if "5700k" in tl:
                parts.append("5700K: 5700켈빈(주광색 색온도)")
            if "smps" in tl:
                parts.append("SMPS: Switched-Mode Power Supply, 교류(AC)를 직류(DC)로 변환하는 조명용 전원공급장치(안정기)")
            if "heat sink" in tl:
                parts.append("Heat Sink: 방열판(LED 발열을 외부로 방출하는 냉각 구조물)")
            if "diffuser plate" in tl or "cover optic" in tl or "cover, optic" in tl or "cover,optic" in tl:
                parts.append("Optic/Diffuser Cover: 빛을 균일하게 확산시키는 광학 확산 커버")
            if "led ass" in tl or "led lamp" in tl:
                parts.append("LED Assembly/Lamp: 발광다이오드(LED) 광원 모듈 조립체")
            if "m-bar" in tl:
                parts.append("M-bar: 천장 M바 프레임 시공 방식")
            elif "t-bar" in tl:
                parts.append("T-bar: 천장 T바 프레임 시공 방식")
            return ", ".join(parts)

        return None

    def _try_parse_beauty_medical(self, text: str) -> Optional[str]:
        t = text.strip()
        tl = t.lower()

        if any(k in tl for k in [
            "facial care", "body care", "body cleanser", "derma", "galvanic",
            "dual motion", "dualmotion", "total lift up", "total tight up",
            "skin tighting", "ultrasonic cleanser", "washmellow", "medihair",
            "medipain", "medical accessory", "eyecare", "hair care", "hair drier",
            "cosmetics absorption", "pink v totalcare", "white v totalcare"
        ]):
            if tl == "medihair":
                return "Medihair: 메디헤어(LG 프라엘 탈모 치료용 의료기기), 저출력 레이저(LLLT)와 LED 광원으로 두피 모낭을 자극하는 헬멧형 구조"
            if tl == "medipain":
                return "Medipain: 메디페인(LG 통증 완화 의료기기), 미세전류/저주파 패드로 신체 부위 통증을 완화하는 기기"
            if tl == "eyecare":
                return "Eyecare: 아이케어(눈가 피부 집중 관리 뷰티 디바이스)"
            if tl == "hair drier":
                return "Hair Drier: 헤어드라이어, 모발 건조 및 스타일링 기기"
            if "hair care device(hgn1)" in tl:
                return "Hair Care Device(HGN1): 두피·모발 케어 디바이스(메디헤어 HGN1), VI: Voice Interaction(음성 안내 지원), w/o Charging Cradle: 충전 거치대 미포함 단품"

            parts = []
            if "facial care" in tl or "totalcare package(facial)" in tl:
                parts.append("Facial Care Device: 얼굴 피부 관리용 뷰티 디바이스(LG 프라엘 라인업)")
            elif "body care" in tl or "body cleanser" in tl:
                parts.append("Body Care/Cleanser: 바디 피부 세정 및 관리용 전동 브러시 디바이스")
            elif "derma led mask" in tl or "dermarled mask" in tl:
                parts.append("Derma LED Mask: 더마 LED 마스크, 적색·근적외선 LED 광원으로 얼굴 피부 톤과 탄력을 관리하는 마스크형 기기")
            elif "galvanic ion booster" in tl:
                parts.append("Galvanic Ion Booster: 갈바닉 이온 부스터, 이온 전류와 온열 마사지로 화장품 유효 성분의 피부 흡수를 돕는 기기")
            elif "total lift up" in tl or "total tight up" in tl or "skin tighting" in tl:
                parts.append("Total Lift Up/Tight Up Care: 토탈 리프트업 케어, 고주파·미세전류(RED LED)로 피부 리프팅과 탄력을 관리하는 기기")
            elif "dual motion cleanser" in tl or "dualmotion cleanser" in tl:
                parts.append("Dual Motion Cleanser: 듀얼 모션 클렌저, 좌우 회전과 상하 미세 진동 브러시로 세안을 돕는 클렌징 기기")
            elif "ultrasonic cleanser" in tl or "washmellow" in tl:
                parts.append("Ultrasonic Cleanser(Washmellow): 초음파 클렌저, 초음파 미세 진동과 실리콘 브러시로 자극 없이 세안하는 기기")
            elif "cosmetics absorption" in tl:
                parts.append("Cosmetics Absorption/Facial Cleansing: 화장품 흡수 촉진 및 페이셜 클렌징 복합 뷰티 기기")
            elif "medical accessory" in tl:
                parts.append("Medical Accessory: 의료·헬스케어 기기 전용 소모품 및 부속 액세서리")

            if "hifu" in tl:
                parts.append("HIFU: High-Intensity Focused Ultrasound, 고강도 집속 초음파 피부 탄력 관리 방식")
            if "cartridge" in tl:
                parts.append("Replaceable Cartridge: 교체형 초음파 샷 카트리지 소모품")
            if "hydrogel patch" in tl:
                parts.append("Hydrogel Patch: 눈가·피부 부착용 하이드로겔 패치 소모품")
            if "ih" in re.split(r"[\s_,()]+", tl):
                parts.append("IH: In-House, 자체 개발·생산 모델")
            if "os" in re.split(r"[\s_,()]+", tl):
                parts.append("OS: Outsourcing, 외주 생산 모델")
            if "vi model" in tl:
                parts.append("VI Model: Voice Interaction(음성 가이드/베트남어 등 다국어 음성 안내 적용 모델)")

            # 바디클렌저 브러시 종류
            if "daily silicon brush" in tl:
                parts.append("Daily Silicon Brush: 데일리 실리콘 세정 브러시 헤드")
            elif "exfoliating brush" in tl:
                parts.append("Exfoliating Brush: 각질 케어용 브러시 헤드")
            elif "extension handle" in tl:
                parts.append("Extension Handle: 등·신체 후면 세정을 위한 연장 손잡이")
            elif "glass foot file" in tl:
                parts.append("Glass Foot File: 발뒤꿈치 각질 정리용 글라스 풋 파일 헤드")

            return ", ".join(parts)

        return None

    def _try_parse_iot_sensor(self, text: str) -> Optional[str]:
        t = text.strip()
        tl = t.lower()

        if any(k in tl for k in ["iot ", "hejhomeiot", "things device", "smart button", "air quality sensor", "multi function sensor", "lg smart lock", "gateway (standard)", "voice hub", "voice controller", "speaker hub"]):
            if tl == "hejhomeiot":
                return "Hejhome IoT: 헤이홈(Hejhome) 연동형 스마트홈 IoT(Internet of Things, 사물인터넷) 기기"
            if tl == "lg smart lock":
                return "LG Smart Lock: 스마트 도어락, 지문·비밀번호·스마트홈 연동 출입 제어 잠금장치"
            if tl == "air quality sensor" or "iot things - air quality sensor" in tl:
                return "IoT Air Quality Sensor: 사물인터넷(IoT) 실내 공기질 측정 센서, 미세먼지·온습도·유해가스를 감지하는 기기"
            if "door sensor" in tl:
                return "IoT Things - Door Sensor: 사물인터넷(IoT) 문열림 감지 센서, 창문이나 출입문의 개폐 상태를 감지하는 기기"
            if "motion/illuminance sensor" in tl:
                return "IoT Things - Motion/Illuminance Sensor: 사물인터넷(IoT) 동작 및 조도(밝기) 감지 센서"
            if "smart plug" in tl:
                return "IoT Things - Smart Plug: 사물인터넷(IoT) 스마트 플러그, 콘센트 전력 사용량 측정 및 원격 전원 차단 기기"
            if "smart switch" in tl:
                btn = re.search(r"\((\d+)\s*button", tl)
                b_str = f"({btn.group(1)}구 스위치)" if btn else ""
                return f"IoT Things - Smart Switch: 사물인터넷(IoT) 원격 조명 제어 스마트 스위치{b_str}"
            if "temperature/humidity sensor" in tl:
                return "IoT Things Temperature/Humidity Sensor: 사물인터넷(IoT) 실내 온도·습도 측정 센서"
            if "smart button" in tl:
                btn = "1버튼" if "1 button" in tl else "2버튼"
                return f"Smart Button: 스마트홈 기기 동작을 원터치로 실행하는 무선 스마트 버튼({btn}형)"
            if "multi function sensor" in tl:
                return "Multi Function Sensor: 다기능 복합 환경·동작 감지 센서"
            if "voice hub" in tl or "speaker hub" in tl or "gateway" in tl or "air station" in tl:
                return f"{t}: 스마트홈 IoT(사물인터넷) 기기들을 무선으로 연결·제어하는 중앙 게이트웨이 허브"
            if "voice controller" in tl:
                return "Voice Controller: 음성 인식 기반 스마트 가전 제어 컨트롤러"
            if "electric meter for b2c" in tl:
                return "IoT Small Device Sensor Hub Electric Meter for B2C: 가정용(B2C, 일반 소비자용) 전력 사용량 계측 스마트 미터 및 센서 허브"
            return f"{t}: IoT(Internet of Things, 사물인터넷) 스마트홈 연동 기기 및 액세서리"

        return None

    def _try_parse_tiiun_harvester(self, text: str) -> Optional[str]:
        t = text.strip()
        tl = t.lower()

        if "tiiun" in tl or "harvester" in tl or "module type seed kit" in tl or "sprout baby" in tl:
            if tl == "sprout baby":
                return "Sprout Baby: 식물생활가전(틔운) 새싹/식물 재배용 키트"
            parts = []
            if "tiiun mini" in tl or "mini" in tl:
                parts.append("tiiun mini: LG 틔운 미니, 책상이나 선반 위에 두고 식물을 키우는 개방형 소형 식물생활가전")
            elif "tiiun" in tl or "harvester" in tl:
                parts.append("tiiun(Harvester): LG 틔운(식물생활가전), 온도·조명·급수를 자동 제어하는 실내 식물 재배기")

            if "module type seed kit holder" in tl:
                ea = "1개입" if "1ea" in tl else "6개입"
                return f"Module Type Seed Kit Holder: 식물생활가전(틔운) 전용 모듈형 씨앗키트 거치 홀더({ea})"
            if "with module type seed kit" in tl:
                parts.append("With Module Type Seed Kit: 모듈형 씨앗키트 기본 포함 구성")
            elif "module kit" in tl or "mudule kit" in tl or "growing kit" in tl:
                parts.append("Module/Growing Kit: 식물 재배용 씨앗·배지·영양제 모듈 키트")
            if "vitamin for plants" in tl:
                parts.append("Vitamin for Plants A, B: 식물 생장용 전용 영양제(양액 A제·B제) 세트")
            if "accessory_pot" in tl:
                parts.append("Accessory Pot: 식물생활가전 전용 화분(포트) 액세서리")
            if "ipx collabo" in tl:
                parts.append("IPX Collabo: IPX(구 라인프렌즈) 캐릭터 콜라보레이션 에디션")
            m_col = re.search(r"\((beige|lemon|mint|peach)\)", tl)
            if m_col:
                parts.append(f"Color({m_col.group(1).capitalize()}): {m_col.group(1).capitalize()} 외관 색상 모델")
            return ", ".join(parts)

        return None

    def _try_parse_audio_video(self, text: str) -> Optional[str]:
        t = text.strip()
        tl = t.lower()

        if any(k in tl for k in [
            "bd player", "bd-p", "bd.p", "dvd-p", "mini cd", "mini dvd", "micro cd",
            "onebody_cd", "console audio", "av receiver", "av reciever", "sound suite",
            "soundbar", "portable speaker", "portable_speaker", "micro speaker",
            "mini speaker", "loud speaker", "multi media speakers", "wifi_audio",
            "wireless headset", "ear mic", "microphone"
        ]):
            parts = []
            if "bd.p + hdd recorder(hd)" in tl:
                return "BD.P: Blu-ray Disc Player(블루레이 플레이어), HDD Recorder(HD): 하드디스크(Hard Disk Drive) 내장형 HD 방송 녹화기 복합 모델"
            if tl.startswith("bd player"):
                parts.append("BD Player: Blu-ray Disc Player, 고화질 블루레이 광디스크 재생 플레이어")
            elif tl.startswith("bd-p hts"):
                parts.append("BD-P: Blu-ray Disc Player(블루레이 플레이어), HTS: Home Theater System(다채널 홈시어터 스피커 일체형 시스템)")
                if "850w" in tl:
                    parts.append("850W: 정격 출력 850와트, 4 HALF TALL: 4개의 하프 톨보이(중간 높이 스탠드형) 스피커 구성")
                elif "1100w" in tl:
                    parts.append("Normal 1100W: 정격 출력 1100와트 홈시어터 사양")
            elif tl.startswith("dvd-p hts"):
                parts.append("DVD-P: Digital Versatile Disc Player(DVD 플레이어), HTS: Home Theater System(홈시어터 음향 시스템)")
                if "300w, 5.1ch, sat" in tl:
                    parts.append("300W: 300와트 출력, 5.1CH: 5.1채널 입체 음향, SAT: Satellite(소형 위성 스피커 구성)")
                elif "ht855pf" in tl:
                    parts.append("HT855PF Main/Subwoofer + HT806PM SPK(Speaker): 본체·서브우퍼·스피커 조합 패키지")
            elif tl.startswith("dvd-p 1disc"):
                parts.append("DVD-P 1Disc: DVD(Digital Versatile Disc) 1매 투입식 재생 플레이어")
            elif tl.startswith("dvd-p portable"):
                parts.append("DVD-P Portable: 화면이 내장된 휴대용 DVD 플레이어")
            elif "onebody_cd" in tl:
                parts.append("Onebody CD: 앰프·스피커·CD 플레이어가 하나로 결합된 일체형 오디오 구조")
            elif "mini cd" in tl or "micro cd" in tl:
                parts.append(f"{t.replace('_OS', '')}: 소형 컴팩트 CD 오디오 시스템")
            elif "mini dvd" in tl:
                parts.append("Mini DVD: 소형 미니 컴포넌트 DVD 오디오 시스템")
            elif "console audio" in tl:
                parts.append("Console Audio: 거실 거치형 콘솔 오디오 시스템")
            elif "av receiver" in tl or "av reciever" in tl:
                if "speaker" in tl:
                    return "AV Receiver Speaker: Audio Video Receiver(다채널 홈시어터 앰프 리시버) 연결용 스피커"
                return "AV Receiver: Audio Video Receiver, 다채널 영상·음향 신호를 증폭하고 분배하는 홈시어터 리시버 앰프"
            elif "sound suite" in tl:
                parts.append("Sound Suite: 사운드 스위트 프리미엄 오디오 라인업")
                if "floor stand" in tl:
                    parts.append("Floor Stand 1EA: 스피커 바닥 거치용 플로어 스탠드(1개입)")
                elif "soundbar" in tl:
                    parts.append("Soundbar: 사운드바 본체")
                elif "subwoofer" in tl:
                    parts.append("Subwoofer: 저음 전용 서브우퍼 스피커")
                elif "speaker" in tl:
                    parts.append("Speaker: 서라운드/전용 스피커")
            elif "soundbar" in tl:
                parts.append("Soundbar: 사운드바(TV 하단 가로 배치형 일체형 스피커)")
                if "spd7y" in tl:
                    parts.append("SPD7Y Base: SPD7Y 모델 기반 사운드바")
                elif "tuner" in tl:
                    parts.append("Tuner: 방송 수신 튜너 모듈")
                elif "wireless hdmi dongle" in tl:
                    parts.append("Wireless HDMI Dongle: TV와 사운드바 간 고화질 영상·음향을 무선 전송하는 HDMI(High-Definition Multimedia Interface) 동글 수신기")
                elif "accessary" in tl or "accessory" in tl:
                    parts.append("Accessory: 사운드바 전용 거치 브라켓 및 부속품")
            elif "wireless headset" in tl:
                parts.append("Wireless Headset: 블루투스 무선 헤드셋(톤프리 등)")
                if "earbuds" in tl:
                    parts.append("Earbuds: 커널형/오픈형 완전 무선 이어버드(TWS) 구조")
                elif "neck band" in tl:
                    parts.append("Neck Band: 목에 거는 넥밴드형 블루투스 이어폰 구조")
                elif "bluetooth keyboard" in tl:
                    parts.append("Bluetooth Keyboard: 무선 블루투스 키보드 복합 액세서리")
            elif "portable speaker" in tl or "portable_speaker" in tl:
                parts.append("Portable Speaker: 배터리 내장형 휴대용 무선 스피커")
                if "accessory" in tl:
                    parts.append("Accessory: 휴대용 스피커 케이스/스트랩 등 전용 액세서리")
            elif "micro speaker" in tl or "mini speaker" in tl or "loud speaker" in tl or "multi media speakers" in tl:
                parts.append(f"{t}: 음향 출력용 외장 스피커 기기")
            elif "wifi_audio" in tl:
                parts.append("WiFi Audio: 무선 네트워크(Wi-Fi) 연결을 통해 고음질 음원을 스트리밍 재생하는 스마트 오디오")
            elif "ear mic" in tl:
                parts.append("Ear Mic: 이어폰과 마이크가 결합된 통화·음성 입력용 이어마이크")
            elif "microphone" in tl:
                parts.append("Microphone: 음성 수음용 마이크(무선/외장 마이크)")

            if tl.endswith("_os") or "(os)" in tl:
                parts.append("OS: Outsourcing, 외주 생산(ODM/OEM) 모델")

            if parts:
                return ", ".join(parts)

        return None

    def _try_parse_kitchen_cooking(self, text: str) -> Optional[str]:
        t = text.strip()
        tl = t.lower()

        if "neochef combo(c/top)" in tl:
            return "NeoChef Combo: 네오셰프 복합 오븐, C/Top: Counter Top(조리대 거치형), 39L: 39리터 조리실 용량, Charcoal/BK Smog: 차콜·블랙스모그 외관, Pull down: 위에서 아래로 당겨 여는 드롭다운 도어 구조"
        if "mwo neochef endcap" in tl:
            part_role = "하단 베이스 받침대" if "base" in tl else ("상단 헤드 보드" if "head" in tl else "수직 기둥(필러) 구조물")
            return f"MWO: Microwave Oven(전자레인지), NeoChef Endcap: 네오셰프 매장 진열용 엔드캡 쇼케이스 집기({part_role})"
        if "convection(c/top) 21l" in tl:
            return "Convection: 컨벡션 열풍 오븐, C/Top: Counter Top(조리대 거치형 구조), 21L: 21리터 용량, Membrane: 멤브레인 터치 버튼 조작부 방식"
        if tl == "grill(built-in)":
            return "Grill: 그릴 가열 조리기, Built-In: 빌트인(주방 가구장 매립 설치형 구조)"
        if tl == "grill(c/top)":
            return "Grill: 그릴 가열 조리기, C/Top: Counter Top, 카운터탑(조리대 위 거치형 구조)"
        if tl == "g/r cook top built-in":
            return "G/R: Gas Range(가스레인지), Cook Top: 상판 화구(쿡탑), Built-in: 빌트인(주방 싱크대 상판 매립 설치형 구조)"
        if tl == "gas(freestanding)":
            return "Gas: 가스 열원 오븐/레인지, Freestanding: 프리스탠딩(오븐과 상단 화구가 일체화된 독립 거치형 구조)"
        if tl == "electric(freestanding)":
            return "Electric: 전기 가열식 오븐/레인지, Freestanding: 프리스탠딩(독립 거치형 레인지 구조)"
        if tl == "hrb(gas)":
            return "HRB(Gas): 가스 하이라이트/버너 빌트인 쿡탑 레인지 구조"
        if tl == "cup washer f/s standard":
            return "Cup Washer: 컵세척기(마이컵), F/S: Freestanding(독립 거치형 스탠드 구조), Standard: 표준형 모델"
        if tl in ("cook-pot", "cooking appliance accessory", "cooking kits", "fry tool", "hand blend", "mixer", "toaster", "various juicer"):
            ko_map = {
                "cook-pot": "Cook-Pot: 조리용 전용 용기(쿡팟)",
                "cooking appliance accessory": "Cooking Appliance Accessory: 주방 조리가전 전용 부속 액세서리",
                "cooking kits": "Cooking Kits: 오븐/조리기 전용 조리 용기 키트",
                "fry tool": "Fry Tool: 에어프라이/튀김 조리용 전용 트레이 도구",
                "hand blend": "Hand Blend(Blender): 핸드블렌더, 손으로 잡고 식재료를 분쇄·혼합하는 소형 주방기구",
                "mixer": "Mixer: 믹서기(블렌더), 회전 칼날로 과일·식재료를 갈아주는 주방 기기",
                "toaster": "Toaster: 토스터, 식빵 등을 구워내는 가열 기기",
                "various juicer": "Various Juicer: 착즙기/주서기, 과일·채소 즙을 짜내는 소형 주방 가전",
            }
            return ko_map[tl]

        return None

    # ─────────────────────────────────────────────────────────
    # 3. 범용 구성 요소 분리 해석기 (나머지 모든 항목 및 신규 조합 대응)
    # ─────────────────────────────────────────────────────────
    def _parse_general_components(self, text: str) -> str:
        t = text.strip()
        tl = t.lower()

        # 기타 특정 항목 사전 매핑 (선풍기, 리모컨, 프린터, 게임기, 태양광, BECON, 판촉물 등)
        misc_exact: Dict[str, str] = {
            "12fan": "12Fan: 12인치 날개 규격 선풍기(Fan)",
            "14fan": "14Fan: 14인치 날개 규격 선풍기(Fan)",
            "14 fan_event": "14 Fan: 14인치 선풍기(Fan), Event: 판촉/이벤트용 패키지 모델",
            "14remote control fan": "14 Remote Control Fan: 14인치 무선 리모컨 조작 지원 선풍기",
            "boxfan": "BoxFAN: 박스팬, 사각 프레임 내부에 회전 날개가 내장된 선풍기 구조",
            "mini fan": "Mini Fan: 휴대용/탁상용 소형 선풍기",
            "tower fan": "Tower Fan: 타워팬, 날개 없이 세로 원통형 슬림 구조로 바람을 내보내는 선풍기",
            "fan etc.": "Fan Etc.: 기타 선풍기 및 송풍 기기류",
            "3m filter": "3M Filter: 3M사 여과 원단이 적용된 공기정화/정수 교체형 필터",
            "18 k kit": "18k Kit: 18,000 BTU(냉방 용량 규격) 에어컨 설치용 배관·부속 키트",
            "24 k kit": "24k Kit: 24,000 BTU(냉방 용량 규격) 에어컨 설치용 배관·부속 키트",
            "a/c mock-up_acc_rac": "A/C: Air Conditioner(에어컨), Mock-up: 매장 전시용 모형(목업), Acc: Accessory(부속), RAC: Residential Air Conditioner(가정용 에어컨)",
            "acc_others_rac(for planning gr)": "ACC: Accessory(액세서리), Others: 기타 부속, RAC: Residential Air Conditioner(가정용 에어컨), For Planning Gr: 상품기획그룹 관리용 품목",
            "acc_panels": "ACC: Accessory(부속 액세서리), Panels: 외관/천장형 교체 패널",
            "acp5": "ACP5: Advanced Control Platform 5, 빌딩 시스템 에어컨 중앙 제어기(5세대 컨트롤러)",
            "ac_ventilation_outsourcing": "AC: Air Conditioner(공조기), Ventilation: 환기 시스템(전열교환기), Outsourcing: 외주 생산 모델",
            "ventilation": "Ventilation: 환기 시스템(실내 오염 공기 배출 및 외부 신선 공기 정화 공급 장치)",
            "ventilation mechanical option part": "Ventilation Mechanical Option Part: 환기 시스템 설치용 기구물 옵션 및 부속 부품",
            "accessory kit (pet care kit)": "Accessory Kit(Pet Care Kit): 반려동물 털 관리 및 탈취 전용 액세서리 키트",
            "accessory kit (total care kit)": "Accessory Kit(Total Care Kit): 종합 관리용 교체 브러시·필터 토탈 케어 키트",
            "accssory kit (home care kit)": "Accessory Kit(Home Care Kit): 가정용 청소·홈케어 부속 액세서리 키트",
            "audio accessory": "Audio Accessory: 오디오·음향 기기 전용 부속 액세서리",
            "av accessaries etc": "AV: Audio Visual(영상·음향 기기), Accessories ETC: 기타 연결 케이블 및 부속 액세서리",
            "b2c": "B2C: Business to Consumer, 일반 소비자(가정용) 판매 모델",
            "bcp1a : bcp1 with charging cradle & simple cradle": "BCP1A(BCP1): 무선 디바이스 본체, With Charging Cradle & Simple Cradle: 충전 크래들(거치대) 및 심플 거치대 포함 패키지",
            "bcp2a : bcp2 with charging cradle & simple cradle": "BCP2A(BCP2): 무선 디바이스 본체, With Charging Cradle & Simple Cradle: 충전 크래들(거치대) 및 심플 거치대 포함 패키지",
            "mock-up cradle for bcp1": "Mock-up Cradle for BCP1: BCP1 모델 매장 진열 모형(목업)용 거치 크래들",
            "mock-up cradle for bcp2": "Mock-up Cradle for BCP2: BCP2 모델 매장 진열 모형(목업)용 거치 크래들",
            "becon field device_weintek_10inch_hmi_1024 x 600_271 x 213 x 43": "BECON: Building Energy Control(LG 빌딩 에너지·공조 자동제어 시스템), Field Device: 현장 제어 단말기, HMI: Human Machine Interface(10인치 1024x600 터치 제어 패널)",
            "becon hcp(hvac control package) (10inch hmi)": "BECON: Building Energy Control(빌딩 자동제어), HCP: HVAC Control Package(냉난방공조 통합 제어 패키지), 10inch HMI: 10인치 터치스크린 제어기",
            "becon software_becon manager lite": "BECON Software(BECON Manager Lite): 빌딩 공조·설비 통합 관제 소프트웨어(라이트 버전)",
            "becon software_bems 2.0": "BECON Software: 빌딩 제어 소프트웨어, BEMS 2.0: Building Energy Management System 2.0(건물 에너지 관리 시스템 소프트웨어)",
            "bedframe os sample": "BedFrame: 침대 프레임 가구, OS: Outsourcing(외주 제작), Sample: 샘플 자재",
            "mattress os sample": "Mattress: 침대 매트리스, OS: Outsourcing(외주 제작), Sample: 샘플 자재",
            "bedding nozzle - vacuum accessory (received on oct/2023 )": "Bedding Nozzle: 침구 청소 전용 흡입 노즐, Vacuum Accessory: 진공청소기 부속 액세서리(2023년 10월 입고 사양)",
            "built-in accessory": "Built-in Accessory: 빌트인(매립형) 가전 설치 및 마감용 전용 액세서리",
            "cac accessory": "CAC: Commercial Air Conditioner(상업용 에어컨), Accessory: 설치 및 연결용 전용 부속품",
            "capsules nespresso": "Capsules Nespresso: 네스프레소 커피머신 전용 원두 캡슐(판촉/세트 구성품)",
            "nespersso machine": "Nespresso Machine: 네스프레소 캡슐 커피 추출 머신",
            "nespresso starter": "Nespresso Starter: 네스프레소 커피머신 스타터 패키지",
            "defroisseur tefal": "Defroisseur Tefal: 테팔(Tefal) 스팀다리미(의류 주름 제거용 핸디 스팀기 제휴 구성품)",
            "delonghi cookery": "Delonghi Cookery: 드롱기(DeLonghi) 주방 조리기구 제휴 구성품",
            "cem_others_os": "CEM: 소형/기타 가전 분류 코드, Others: 기타 품목, OS: Outsourcing(외주 생산 모델)",
            "cover for outdoor unit": "Cover for Outdoor Unit: 에어컨 실외기 보호용 외장 커버",
            "dongle mode : llcw-005": "Dongle(LLCW-005): 가전 기기 무선 네트워크(Wi-Fi) 연결용 통신 동글 모듈",
            "low cost wlan module for duct": "Low Cost WLAN Module for Duct: 매립 덕트형 에어컨용 보급형 무선랜(WLAN, Wireless LAN) 통신 모듈",
            "water purifier (objet collection)": "Water Purifier: 정수기, Objet Collection: 오브제컬렉션(인테리어 디자인 가전 라인업)",
            "water purifier_4d objet green": "Water Purifier: 정수기(또는 4D: 4도어 오브제 냉장고 정수 모델), Objet Green: 오브제 그린 컬러",
            "water purifier_self": "Water Purifier_Self: 자가관리형(셀프 필터 교체 방식) 정수기",
            "air cleaner_accessory": "Air Cleaner Accessory: 공기청정기 전용 필터 및 부속 액세서리",
            "air cleaner_accessory, lg puricare mask uvcase": "Air Cleaner Accessory: 공기청정기 액세서리, LG PuriCare Mask UV Case: 전자식 마스크(퓨리케어 마스크) 전용 UV(자외선) 살균 충전 보관 케이스",
            "air cleaner_accessory-r": "Air Cleaner Accessory-R: 공기청정기 전용 교체 부속·액세서리",
            "air cleaner_odm": "Air Cleaner: 공기청정기, ODM: Original Development Manufacturing(외주 개발·생산 모델)",
            "lg puricare mask total care filter": "LG PuriCare Mask Total Care Filter: 퓨리케어 전자식 마스크 전용 교체용 토탈케어 필터",
            "dehumidifier_accessory": "Dehumidifier Accessory: 제습기 전용 연결 호스 및 부속 액세서리",
            "dehumidifier_part": "Dehumidifier Part: 제습기 교체용 부품",
            "galaxy grapite vcm": "Galaxy Graphite: 갤럭시 그라파이트 컬러, VCM: Vinyl Coated Metal(필름 코팅 금속 외장 패널)",
            "parts_sts deco panel": "Parts: 부품, STS: Stainless Steel(스테인리스 스틸), Deco Panel: 외관 장식용 데코 패널",
            "game-etc": "Game-Etc: 게임기 관련 기타 부속·주변기기",
            "ps4 1tb": "PS4: PlayStation 4(플레이스테이션 4 콘솔 게임기), 1TB: 1테라바이트 저장용량 모델",
            "ps4 500gb": "PS4: PlayStation 4(플레이스테이션 4 콘솔 게임기), 500GB: 500기가바이트 저장용량 모델",
            "hdd product": "HDD Product: Hard Disk Drive, 외장 하드디스크 저장장치 제품",
            "hard disc_os": "Hard Disc: 하드디스크 저장장치, OS: Outsourcing(외주 생산 모델)",
            "uhd_hdd": "UHD: Ultra HD(4K 초고화질 콘텐츠 저장/재생용), HDD: Hard Disk Drive(하드디스크 스토리지)",
            "xe350bc.hdd.4k": "XE350BC.HDD.4K: 4K(초고화질) 영상 재생 지원 HDD(하드디스크) 미디어 플레이어/스토리지",
            "health heart": "Health Heart: 심박·건강 상태 측정 헬스케어 기기",
            "hit network model (remote control + home monitoring)": "HIT Network Model: 무선 네트워크 연동 모델(원격 제어 및 홈 모니터링 카메라 기능 지원)",
            "hit quality improved model": "HIT Quality Improved Model: 품질 개선 적용 모델(로봇청소기 등 HIT 플랫폼 개선판)",
            "hit quality impvoed model": "HIT Quality Improved Model: 품질 개선 적용 모델(HIT 플랫폼 개선판)",
            "installation kit for rac": "Installation Kit for RAC: 가정용 에어컨(RAC, Residential Air Conditioner) 설치용 배관·부속 자재 키트",
            "instax mini 25": "Instax Mini 25: 인스탁스 미니 25 즉석카메라(제휴/패키지 구성품)",
            "instax25film.afp": "INSTAX25FILM: 인스탁스 즉석카메라 전용 인화 필름 소모품",
            "las350b modify model for usb music play": "LAS350B: 사운드바 모델(LAS350B), Modify Model for USB Music Play: USB 메모리 음원 재생 기능 지원 파생 모델",
            "living etc": "Living Etc: 리빙·생활가전 기타 부속 품목",
            "mono crystalline solar module with 6x10 cells 300w": "Mono Crystalline Solar Module: 단결정 실리콘 태양광 발전 모듈(6x10 총 60셀 구조, 300W 발전 출력)",
            "solar microinverter": "Solar Microinverter: 태양광 마이크로인버터, 태양광 패널의 직류(DC) 전기를 교류(AC)로 변환하는 소형 인버터",
            "non-prod av_wireless microphone": "Non-Prod: 비양산/판촉용 자재, AV: Audio Visual(음향기기), Wireless Microphone: 무선 마이크",
            "pad (hard type)": "Pad(Hard Type): 청소기/물걸레용 하드 타입 패드 소모품",
            "portable_installment": "Portable_Installment: 휴대용 기기 거치/설치용 부속",
            "portable_prod": "Portable_Prod: 휴대용 소형 디바이스 제품",
            "portable_set": "Portable_Set: 휴대용 기기 세트 구성",
            "pp_photo paper": "PP: Pocket Photo(포켓포토), Photo Paper: 휴대용 미니 프린터 전용 인화지",
            "pp_photo paper_os": "PP: Pocket Photo(포켓포토), Photo Paper: 전용 인화지, OS: Outsourcing(외주 생산)",
            "pp_photo printer": "PP: Pocket Photo(포켓포토), Photo Printer: 스마트폰 연동 휴대용 미니 포토 프린터",
            "pp_photo printer_os": "PP: Pocket Photo(포켓포토), Photo Printer: 휴대용 포토 프린터, OS: Outsourcing(외주 생산)",
            "promotion material": "Promotion Material: 매장 전시 및 판촉용 홍보물 자재",
            "quick_cover_white": "Quick Cover(White): 스마트폰/태블릿 전용 화이트 퀵커버 케이스",
            "realtek ble combo": "Realtek BLE Combo: 리얼텍(Realtek) 칩셋 기반 BLE(Bluetooth Low Energy, 저전력 블루투스) 및 무선랜 복합 통신 모듈",
            "recepteur vision clever i s": "Recepteur Vision Clever I S: 디지털 방송 수신용 셋톱박스 리시버(불문 표기 모델)",
            "shoescase cream roje": "ShoesCase: 슈케이스(신발 전시·보관함), Cream Rose: 크림 로즈 컬러",
            "shoescase cream yellow": "ShoesCase: 슈케이스(신발 전시·보관함), Cream Yellow: 크림 옐로우 컬러",
            "shoes_case graphite": "Shoes Case: 슈케이스(신발 전시·보관함), Graphite: 그라파이트 컬러",
            "sun shaee": "Sun Shade: 선쉐이드(디스플레이/외부 기기 햇빛 가리개 차광 후드), 확인 필요(원문 오타: Sun Shaee)",
            "system air care_outsourcing(odm)": "System Air Care: 시스템 에어컨·공조 공기질 관리 기기, Outsourcing(ODM): 외주 개발·생산 모델",
            "u-system": "U-System: 시스템 공조/설비 유닛 시스템, 확인 필요",
            "window": "Window: 창문형 에어컨, 실외기와 실내기가 하나로 결합되어 창틀에 거치하는 일체형 냉방기 구조",
            "window_mechanical option part": "Window Mechanical Option Part: 창문형 에어컨 창틀 설치용 마감 프레임 및 기구물 옵션 부품",
            "basic wireless remote controller 3 generation cooling only": "Basic Wireless Remote Controller(3rd Gen, Cooling Only): 3세대 기본형 무선 리모컨(냉방 전용 에어컨 제어기)",
            "deluxe wireless remote controller 3 generation cooling only": "Deluxe Wireless Remote Controller(3rd Gen, Cooling Only): 3세대 고급형(디럭스) 무선 리모컨(냉방 전용 에어컨 제어기)",
            "rs3 wire remote": "RS3 Wire Remote: RS3 규격 에어컨·공조기용 유선 벽면 리모컨(온도조절 제어기)",
            "wire remote_deluxe_vi_wifi_black": "Wire Remote(Deluxe): 고급형 유선 리모컨, VI: 음성/시각 인터페이스, WiFi: 무선랜 원격 제어 지원, Black: 블랙 컬러",
            "wireless remote": "Wireless Remote: 에어컨·가전 원격 조작을 위한 무선 리모컨",
            "wireless remote (cooling)": "Wireless Remote(Cooling): 냉방 전용 모델용 무선 리모컨",
            "wireless remote (heating)": "Wireless Remote(Heating): 난방/냉난방 모델용 무선 리모컨",
            "wireless remote best tool new micom, half duplex": "Wireless Remote(New Micom, Half Duplex): 신형 마이컴(마이크로컨트롤러) 및 반이중(Half Duplex) 양방향 통신이 적용된 무선 리모컨",
            "wireless remote c/o for very light wind function": "Wireless Remote C/O(Cooling Only): 냉방 전용 무선 리모컨(간접풍/미풍 기능 제어 버튼 지원)",
            "cv5a prime mea single sim": "CV5A Prime: 스마트폰 단말기 모델 코드, MEA: Middle East & Africa(중동·아프리카향), Single SIM: 단일 유심(SIM) 슬롯 사양",
            "sf3 mea single": "SF3: 스마트폰 단말기 모델 코드, MEA: Middle East & Africa(중동·아프리카향), Single: 싱글 유심(SIM) 사양",
        }
        if tl in misc_exact:
            return misc_exact[tl]

        # 단독 모델 품번/코드 (정확한 약어 풀네임을 확정할 수 없는 고유 코드 -> 확인 필요 포함)
        # 예: LGD802, LGH870, LGH930G, LGM250Y, LGM700Y, LGV525, LGV940, LGW270, LGX230Z, LMG710EM, AFD-1210, AN-MR500.AFB, MEB-300, PMC-1000, BEIN SPORT, BEIN.SPR, RAC-D
        code_map: Dict[str, str] = {
            "afd-1210": "AFD-1210: 모바일/가전 부속 모델 코드, 확인 필요",
            "an-mr500.afb": "AN-MR500.AFB: LG TV 매직리모컨(Magic Remote) 품번 코드, 확인 필요",
            "bein sport": "BEIN SPORT: 중동·해외 스포츠 방송(beIN SPORTS) 수신 셋톱박스/패키지, 확인 필요",
            "bein.spr": "BEIN.SPR: 중동·해외 스포츠 방송(beIN SPORTS) 프로모션 코드, 확인 필요",
            "lgd802": "LGD802: LG 스마트폰(G2 시리즈) 단말기 모델 코드, 확인 필요",
            "lgh870": "LGH870: LG 스마트폰(G6 시리즈) 단말기 모델 코드, 확인 필요",
            "lgh930g": "LGH930G: LG 스마트폰(V30 시리즈) 단말기 모델 코드, 확인 필요",
            "lgm250y": "LGM250Y: LG 스마트폰(K10 시리즈) 단말기 모델 코드, 확인 필요",
            "lgm700y": "LGM700Y: LG 스마트폰(Q6 시리즈) 단말기 모델 코드, 확인 필요",
            "lgv525": "LGV525: LG 태블릿(G Pad 시리즈) 단말기 모델 코드, 확인 필요",
            "lgv940": "LGV940: LG 태블릿(G Pad 시리즈) 단말기 모델 코드, 확인 필요",
            "lgw270": "LGW270: LG 스마트워치(Watch Urbane) 모델 코드, 확인 필요",
            "lgx230z": "LGX230Z: LG 스마트폰(K 시리즈) 단말기 모델 코드, 확인 필요",
            "lmg710em": "LMG710EM: LG 스마트폰(G7 ThinQ) 단말기 모델 코드, 확인 필요",
            "meb-300": "MEB-300: 부속/장비 모델 코드, 확인 필요",
            "pmc-1000": "PMC-1000: 부속/장비 모델 코드, 확인 필요",
            "rac-d": "RAC-D: Residential Air Conditioner(가정용 에어컨) 관련 분류 코드, 확인 필요",
        }
        if tl in code_map:
            return code_map[tl]

        # 일반 토큰 분해 해석 (신규 파일에서 처음 보는 조합이 들어왔을 때 대응)
        TOKEN_DICT: Dict[str, str] = {
            "1d": "1D: 1 Door, 1도어",
            "2d": "2D: 2 Door, 2도어",
            "3d": "3D: 3 Door, 3도어",
            "4d": "4D: 4 Door, 4도어",
            "5d": "5D: 5 Door, 5도어",
            "bottom freezer": "Bottom Freezer: 하단 냉동실형, 냉동실이 아래쪽에 위치",
            "top freezer": "Top Freezer: 상단 냉동실형, 냉동실이 위쪽에 위치",
            "french door": "French Door: 프렌치도어형, 상단 양문형 냉장실과 하단 냉동실로 구성",
            "side by side": "Side by Side: 양문형, 냉장실과 냉동실이 좌우로 나란히 배치된 구조",
            "sxs": "SxS: Side by Side, 양문형(좌우 배치 구조)",
            "f/d": "F/D: French Door, 프렌치도어형(상단 양문형 냉장실과 하단 냉동실 구조)",
            "ref": "REF: Refrigerator, 냉장고",
            "refrigerator": "Refrigerator: 냉장고",
            "freezer": "Freezer: 냉동고",
            "dishwasher": "Dishwasher: 식기세척기",
            "washer": "Washer: 세탁기",
            "dryer": "Dryer: 건조기",
            "drum": "Drum: 드럼식(전면 투입 회전 드럼 구조)",
            "dd": "DD: Direct Drive, 다이렉트 드라이브(모터 직결 구동 방식)",
            "steam": "Steam: 고온 스팀 기능",
            "inverter": "Inverter: 인버터 고효율 가변 제어 방식",
            "i/d": "I/D: Indoor Unit, 실내기",
            "o/d": "O/D: Outdoor Unit, 실외기",
            "idu": "IDU: Indoor Unit, 실내기",
            "odu": "ODU: Outdoor Unit, 실외기",
            "c/o": "C/O: Cooling Only, 냉방 전용",
            "h/p": "H/P: Heat Pump, 히트펌프(냉난방 겸용)",
            "ac": "AC: Air Conditioner, 에어컨",
            "rac": "RAC: Residential Air Conditioner, 가정용 에어컨",
            "pac": "PAC: Package Air Conditioner, 패키지(스탠드형) 에어컨",
            "cac": "CAC: Commercial Air Conditioner, 상업용 에어컨",
            "ghp": "GHP: Gas Heat Pump, 가스 히트펌프 냉난방기",
            "tv": "TV: Television, 텔레비전",
            "oled": "OLED: Organic Light Emitting Diode, 올레드(자체발광 디스플레이)",
            "led": "LED: Light Emitting Diode, 발광다이오드",
            "lcd": "LCD: Liquid Crystal Display, 액정 디스플레이",
            "ud": "UD: Ultra HD, 4K 초고화질",
            "uhd": "UHD: Ultra HD, 4K 초고화질",
            "fhd": "FHD: Full HD, 풀HD 화질",
            "qhd": "QHD: Quad HD, QHD 고화질",
            "hd": "HD: High Definition, 일반 HD 화질",
            "os": "OS: Outsourcing(외주 생산) 또는 Operating System(운영체제)",
            "o/s": "O/S: Outsourcing, 외주 생산 모델",
            "b2b": "B2B: Business to Business, 기업·상업용",
            "b2c": "B2C: Business to Consumer, 가정·일반소비자용",
        }

        # 구문 우선 매칭 후 잔여 토큰 처리
        matched_parts: List[str] = []
        remaining = tl
        for phrase in ["bottom freezer", "top freezer", "french door", "side by side"]:
            if phrase in remaining:
                matched_parts.append(TOKEN_DICT[phrase])
                remaining = remaining.replace(phrase, " ")

        raw_tokens = [tok.strip() for tok in re.split(r"[\s,_\-()]+", remaining) if tok.strip()]
        unknown_tokens: List[str] = []

        for tok in raw_tokens:
            if tok in TOKEN_DICT:
                desc = TOKEN_DICT[tok]
                if desc not in matched_parts:
                    matched_parts.append(desc)
            elif re.match(r"^\d+(?:kg|w|kw|l|inch|cu|gb|tb|wh)$", tok):
                matched_parts.append(f"{tok.upper()}: 규격/용량 사양({tok.upper()})")
            else:
                unknown_tokens.append(tok)

        if matched_parts and not unknown_tokens:
            return ", ".join(matched_parts)
        elif matched_parts and unknown_tokens:
            return ", ".join(matched_parts) + f", 기타({', '.join(unknown_tokens)}): 확인 필요"
        else:
            return f"{t}: 확인 필요"


# 전역 싱글톤 번역기 인스턴스 (앱 실행 중 캐시 유지)
GLOBAL_TRANSLATOR = SetModelTranslator()
