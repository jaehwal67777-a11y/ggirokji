# -*- coding: utf-8 -*-
"""
광진점 활동계획서·기록지 + 지출내역확인서 통합 엔진 (홈페이지용)
- 광진점 record_plan_maker_v7 규칙을 그대로 옮기고(판다스 없이), 점검에서 찾은 오류를 고쳤어요.
- 영수증(카드 이용내역 엑셀 / 지출 엑셀 / 영수증 사진)을 한 번에 읽어
  ① 기록지 활동명에 반영하고 ② 지출내역확인서(한글 hwpx)까지 같이 만들어요.
"""
import os, sys, datetime, calendar, math, io, zipfile, zlib, base64, re, json, ast
import xml.etree.ElementTree as ET
from copy import copy, deepcopy
import openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.cell.rich_text import TextBlock, CellRichText
from openpyxl.cell.text import InlineFont

HAS_WIN32 = False
try:
    import olefile
    HAS_OLEFILE = True
except ImportError:
    HAS_OLEFILE = False

연도 = None   # 홈페이지에서 넣어줘요 (비우면 자동)

# ==================== 설정 (홈페이지 '설정' 칸에서 바꿀 수 있어요) ====================
처리할_월 = 0                 # 0 = 결제내역에서 가장 마지막 달. 예: 11
외부강사는_내부 = True         # True = '(외부강사)' 수업은 센터 안 수업이라 내부 시간으로 세요
결제오류_인력바꾸기 = {}       # 예: {'2026-09-02': ['박진우', '박윤정']} → 그날 박진우 결제를 박윤정 그룹으로
결제오류_문구 = '결제오류 : {새} 그룹으로 진행됨'
추가_휴일 = []                 # 예: ['2026-06-03'] (공휴일 목록에 없는 휴일)
카드내역_뺄_글자 = ['급여', '월급', '상여', '퇴직', '보험', '연금', '공단', '국세', '지방세', '세금', '원천세', '부가세',
                 '이체', '송금', '수수료', '이자', '대출', '카드대금', '자동이체', '공과금', '관리비', '임대료', '월세',
                 '통신', '전기요금', '가스요금', '수도요금', '보증금', '환불', '취소']
재료비_글자 = ['쿠팡', 'coupang', '로켓배송']   # 이 글자가 가게 이름·영수증에 있으면 무조건 '프로그램 재료비', 나머지는 '프로그램비'
수입_금액 = 0                  # 확인서 1쪽 '수입' 칸
확인서_날짜 = '월'             # '월' = 그달 1일~말일, '영수증' = 첫 영수증~마지막 영수증 날짜
강사비_받는분 = []             # 계좌이체로 강사비를 받는 분 이름. 통장 내역에서 이 이름이 있는 출금은 사진이 없어도 지출로 넣어요. 예: ['홍길동']
외부강사_수업 = []             # 외부강사 수업·특별활동. 예: [{'이름': '동물친구교실', '종류': '특별활동', '요일': '화', '주차': '마지막', '시작': 16, '끝': 17}]
그룹_같은활동 = True           # 같은 날 같은 선생님(그룹)이 같은 시간에 함께 있으면 활동을 똑같이 맞춰요
시작_30분부터 = 30             # 결제 시작이 이 분(分) 이상이면 30분에 활동 시작 (예: 8:30~8:44 → 8:30)
시작_다음정시부터 = 45         # 결제 시작이 이 분 이상이면 다음 정시에 활동 시작 (예: 8:45~8:59 → 9:00)
차량비는_외부활동 = True        # 주차·주유·통행료 영수증은 그날 외부활동(볼링 포함) 비용으로 넣어요
시간표_특별활동_찾기 = True     # 시간표에서 매주 같은 수업 칸에 한 주만 다른 이름이 있으면 '특별활동'으로 따로 적어요
활동이름_바꾸기 = {}            # 기록지 활동 이름을 바꿔요. 예: {'자율활동-문제집': '자율활동-학습지'}

설정_이름들 = ['처리할_월', '외부강사는_내부', '결제오류_인력바꾸기', '결제오류_문구', '추가_휴일', '카드내역_뺄_글자',
            '재료비_글자', '수입_금액', '확인서_날짜', '강사비_받는분', '외부강사_수업',
            '그룹_같은활동', '시작_30분부터', '시작_다음정시부터', '차량비는_외부활동', '시간표_특별활동_찾기', '활동이름_바꾸기']
설정_설명 = {
    '처리할_월': "만들 달. 0이면 결제내역에서 가장 마지막 달을 만들어요. 예: 11",
    '외부강사는_내부': "True = '(외부강사)' 수업은 내부 시간으로 세요. False = 예전처럼 외부로 세요",
    '결제오류_인력바꾸기': "결제를 다른 선생님 이름으로 잘못 한 날. 예: {'2026-09-02': ['박진우', '박윤정']} (날짜에 연도까지 적어요)",
    '결제오류_문구': "결제오류 날 기록지 특이사항 문구. {새} 자리에 바뀐 선생님 이름이 들어가요",
    '추가_휴일': "공휴일 목록에 없는 쉬는 날. 예: ['2026-06-03']",
    '카드내역_뺄_글자': "카드/통장 내역에서 이 글자가 들어간 줄은 지출로 보지 않아요 (급여·4대보험 등). 예: ['급여', '보험']",
    '재료비_글자': "이 글자가 가게 이름이나 영수증에 있으면 지출청구서에 무조건 '프로그램 재료비'로 체크해요 (나머지는 '프로그램비'). 예: ['쿠팡']",
    '수입_금액': "지출내역확인서 1쪽 '수입' 칸 금액",
    '확인서_날짜': "'월' = 확인서 1쪽 날짜를 그달 1일~말일로, '영수증' = 첫 영수증~마지막 영수증 날짜로",
    '강사비_받는분': "강사비를 계좌이체로 받는 분 이름. 통장 내역에서 이 이름이 있는 출금은 영수증 사진이 없어도 지출로 넣어요. 예: ['홍길동']",
    '외부강사_수업': "외부강사 수업·특별활동 시간. 홈페이지의 [특별활동·외부강사 수업] 칸에서 넣으면 이 줄이 생겨요",
    '그룹_같은활동': "True = 같은 날 같은 선생님 그룹이 함께 있는 시간은 활동을 똑같이 맞춰요",
    '시작_30분부터': "결제 시작이 몇 분 이상이면 30분에 시작으로 볼지 (기본 30)",
    '시작_다음정시부터': "결제 시작이 몇 분 이상이면 다음 정시에 시작으로 볼지 (기본 45)",
    '차량비는_외부활동': "True = 주차·주유·통행료 영수증을 그날 외부활동 비용으로 넣어요",
    '시간표_특별활동_찾기': "True = 시간표에서 매주 같은 칸에 한 주만 다른 이름이 있으면 '특별활동-이름'으로 적어요",
    '활동이름_바꾸기': "기록지 활동 이름 바꾸기. 예: {'자율활동-문제집': '자율활동-학습지'}",
}


def 설정_불러오기():
    g = globals(); 바뀜, 문제 = [], []
    p = '지점설정.txt'
    if not os.path.exists(p):
        return 바뀜, 문제
    for 줄 in open(p, encoding='utf-8').read().splitlines():
        s = 줄.split('#', 1)[0].strip() if not 줄.strip().startswith(('{', '[')) else 줄.strip()
        if '=' not in s:
            continue
        이름, 값 = s.split('=', 1)
        이름 = 이름.strip()
        if 이름 not in 설정_이름들:
            continue
        try:
            g[이름] = ast.literal_eval(값.strip())
            바뀜.append(이름)
        except Exception:
            문제.append(f'{이름} 줄을 읽지 못했어요: {값.strip()[:40]}')
    return 바뀜, 문제


def _isna(v):
    if v is None:
        return True
    if isinstance(v, float) and v != v:
        return True
    return False


def _num(v):
    try:
        return float(str(v).replace(',', '').strip())
    except Exception:
        return 0.0

# ==================== 2026 구청 공식 활동계획서·기록지 양식 내장 (별도 첨부 불필요) ====================
EMBEDDED_TEMPLATE_ZLIB_B64 = """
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
"""

def get_embedded_template_bytes():
    compact = "".join(EMBEDDED_TEMPLATE_ZLIB_B64.split())
    return zlib.decompress(base64.b64decode(compact))

def resource_path(rel):
    return os.path.join(getattr(sys, '_MEIPASS', os.path.abspath(".")), rel)

# ==================== 공통 엑셀/날짜/시간 유틸 ====================
def safe_load_wb(path_or_bytes, **kw):
    """AlternateContent 스타일 버그 우회 워크북 로더 (파일 경로 및 메모리 바이트 모두 지원)"""
    if isinstance(path_or_bytes, (bytes, bytearray)):
        raw = bytes(path_or_bytes)
    elif isinstance(path_or_bytes, str) and os.path.exists(path_or_bytes):
        with open(path_or_bytes, 'rb') as f:
            raw = f.read()
    else:
        return openpyxl.load_workbook(path_or_bytes, **kw)

    try:
        ib, ob = io.BytesIO(raw), io.BytesIO()
        ns_main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        with zipfile.ZipFile(ib, 'r') as zi, zipfile.ZipFile(ob, 'w', compression=zipfile.ZIP_DEFLATED) as zo:
            for it in zi.infolist():
                ct = zi.read(it.filename)
                if it.filename == 'xl/styles.xml':
                    rt = ET.fromstring(ct)
                    for tag in ('cellXfs', 'cellStyleXfs'):
                        xfs = rt.find(f'{{{ns_main}}}{tag}')
                        if xfs is not None:
                            nc = []
                            for ch in list(xfs):
                                if ch.tag.endswith('AlternateContent'):
                                    found = ch.find(f'.//{{{ns_main}}}xf')
                                    nc.append(found if found is not None else ch)
                                else:
                                    nc.append(ch)
                            xfs.clear()
                            for c in nc:
                                xfs.append(c)
                            xfs.set('count', str(len(nc)))
                    ct = ET.tostring(rt, encoding='utf-8', xml_declaration=True)
                zo.writestr(it, ct)
        ob.seek(0)
        return openpyxl.load_workbook(ob, **kw)
    except Exception:
        return openpyxl.load_workbook(io.BytesIO(raw), **kw)

def is_red_font_cell(cell):
    try:
        if not cell or not cell.font or not cell.font.color:
            return False
        col = cell.font.color
        if col.type == 'rgb' and col.rgb:
            rgb = str(col.rgb).strip()
            if len(rgb) >= 6:
                hex6 = rgb[-6:]
                r, g, b = int(hex6[0:2], 16), int(hex6[2:4], 16), int(hex6[4:6], 16)
                if r >= 165 and g <= 95 and b <= 95:
                    return True
    except Exception:
        pass
    return False

def get_red_row_indices(wb, sheet_name):
    red_indices = set()
    if not wb or sheet_name not in wb.sheetnames:
        return red_indices
    ws = wb[sheet_name]
    for (r, c), cell in getattr(ws, '_cells', {}).items():
        if r < 2 or (r - 2) in red_indices:
            continue
        if cell.value is not None and str(cell.value).strip() != '':
            if is_red_font_cell(cell):
                red_indices.add(r - 2)
    return red_indices

def find_month_sheet(names, m, mode=None):
    pat_m = rf'(?<!\d)0?{m}월'
    if mode == 'after':
        for s in names:
            st = str(s).strip()
            if re.search(pat_m, st) and '방과후' in st:
                return s
        for s in names:
            st = str(s).strip()
            if st in (f"{m}월", f"{m:02d}월"):
                return s
    elif mode == 'day':
        for s in names:
            st = str(s).strip()
            if re.search(pat_m, st) and '주간' in st:
                return s
        return None
    for s in names:
        if str(s).strip() in (f"{m}월", f"{m:02d}월"):
            return s
    for s in names:
        if re.search(pat_m, str(s).strip()):
            return s
    return None

def parse_excel_date(val, exp_year=2026):
    if _isna(val):
        return ""
    if isinstance(val, (datetime.datetime, datetime.date)):
        return val.strftime('%Y-%m-%d')
    try:
        n = float(val)
        if 30000 < n < 60000:
            return (datetime.date(1899, 12, 30) + datetime.timedelta(days=int(n))).strftime('%Y-%m-%d')
    except Exception:
        pass
    s = str(val).strip()
    m = re.search(r'(202\d)\s*[-/.년]\s*(\d{1,2})\s*[-/.월]\s*(\d{1,2})', s)
    if m:
        return f"{m.group(1)}-{m.group(2).zfill(2)}-{m.group(3).zfill(2)}"
    m2 = re.match(r'^(\d{1,2})\s*[-/.월]\s*(\d{1,2})\s*일?$', s)
    if m2:
        return f"{exp_year}-{m2.group(1).zfill(2)}-{m2.group(2).zfill(2)}"
    return s

def parse_excel_time(val):
    if _isna(val):
        return ""
    if isinstance(val, (datetime.time, datetime.datetime)):
        return val.strftime('%H:%M')
    try:
        n = float(val)
        if 0 <= n < 1:
            tm = int(round(n * 1440))
            return f"{(tm // 60) % 24:02d}:{tm % 60:02d}"
    except Exception:
        pass
    s = str(val).strip()
    m_sec = re.match(r'^(\d{1,2}):(\d{2}):\d{2}$', s)
    if m_sec:
        return f"{int(m_sec.group(1)):02d}:{m_sec.group(2)}"
    m_hm = re.match(r'^(\d{1,2}):(\d{2})$', s)
    if m_hm:
        return f"{int(m_hm.group(1)):02d}:{m_hm.group(2)}"
    return s

def parse_dt(v):
    if _isna(v):
        return None
    if isinstance(v, (datetime.datetime, datetime.date)):
        return v.month, v.day, getattr(v, 'hour', 0), getattr(v, 'minute', 0)
    s = str(v).strip()
    sn = s.replace('.', '-').replace('/', '-')
    if '-' in sn and ':' in sn:
        try:
            ps = sn.split()
            dp = [int(x) for x in ps[0].split('-') if x]
            m, d = (dp[1], dp[2]) if len(dp) == 3 else (dp[0], dp[1])
            tp = [int(x) for x in ps[1].split(':') if x]
            return m, d, tp[0], (tp[1] if len(tp) > 1 else 0)
        except Exception:
            return None
    if len(s) >= 8 and s.isdigit():
        try:
            return int(s[2:4]), int(s[4:6]), int(s[6:8]), 0
        except Exception:
            return None
    return None

def parse_time_to_float(t_str):
    if not t_str:
        return None
    m = re.search(r'(\d{1,2}):(\d{2})', str(t_str))
    return (int(m.group(1)) + int(m.group(2)) / 60.0) if m else None

def parse_hhmm_to_min(t_str):
    if not t_str:
        return None
    m = re.search(r'(\d{1,2}):(\d{2})', str(t_str))
    return (int(m.group(1)) * 60 + int(m.group(2))) if m else None

def fmt_min(mins):
    mins = int(round(mins))
    return f"{mins // 60:02d}:{mins % 60:02d}"

def is_daytime_slot(hr_float):
    if hr_float is None:
        return False
    return hr_float < (14.0 + 40.0 / 60.0)

def get_safe_dow(y, m, d):
    try:
        return ["월", "화", "수", "목", "금", "토", "일"][
            datetime.date(y, m, max(1, min(d, calendar.monthrange(y, m)[1]))).weekday()
        ]
    except Exception:
        return "월"

def fmt_h(v):
    if v == "" or _isna(v):
        return 0
    try:
        f = float(v)
        return int(f) if f.is_integer() else f
    except Exception:
        return 0

def fmt_hr(hf):
    total_m = int(round(float(hf) * 60))
    return f"{total_m // 60:02d}:{total_m % 60:02d}"

def strip_session_number(t):
    if not t:
        return ""
    return re.sub(r'\s*\([1-9]\)\s*$', '', str(t)).strip()

def normalize_program_label(t):
    if not t or str(t).strip().lower() == 'nan':
        return ""
    s = str(t).strip()
    for b in ('현장구매', '현장 구매', '프로그램준비', '프로그램 준비', '사전구매', '사전 구매', '온라인 결제', '온라인결제'):
        s = s.replace(b, '')
    s = re.sub(r'\s{2,}', ' ', re.sub(r'^\s*-\s*|\s*-\s*$', '', re.sub(r'\(\s*\)', '', s))).strip()
    if not s:
        return ""

    s = strip_session_number(s)
    if s.startswith('체험활동-') and '(외부)' in s:
        s = '외부활동-' + s[len('체험활동-'):].replace('(외부)', '').strip()
    elif s.endswith('(외부)') and not s.startswith('외부'):
        s = s[:-len('(외부)')].strip()

    if '-' not in s:
        m = re.match(r'^([가-힣A-Za-z0-9]+)\(([^)]+)\)$', s)
        if m and '협' not in m.group(2) and '강사' not in m.group(2) and '수업료' not in m.group(2):
            s = f"{m.group(1).strip()}-{m.group(2).strip()}"

    compact = re.sub(r'\s+', '', s)
    if compact in ("신체활동", "신체활동(협)", "신체활동-볼링", "신체활동-볼링장", "신체활동-볼링(협)", "신체활동-볼링장(협)"):
        return "신체활동-볼링장(협)"
    if compact in ("스포츠활동", "스포츠활동(협)", "스포츠활동-볼링", "스포츠활동-볼링장", "스포츠활동-볼링(협)", "스포츠활동-볼링장(협)"):
        return "스포츠활동-볼링장(협)"
    if compact in ("볼링", "볼링장"):
        return "신체활동-볼링장(협)"
    if '동물매개' in compact:
        return "동물매개(강사비)"
    return s

def is_animal_mediated(prog):
    return bool(prog and '동물매개' in re.sub(r'\s+', '', str(prog)))

def is_instructor_fee(prog):
    if not prog:
        return False
    p = re.sub(r'\s+', '', str(prog))
    if '동물매개' in p:
        return False
    return ('강사료' in p) or ('강사비' in p)

def is_non_program_expense(prog):
    if not prog:
        return False
    p = re.sub(r'\s+', '', str(prog))
    if '동물매개' in p:
        return False
    non_prog_kws = (
        '주차비', '주차료', '주차요금', '주차권', '주유', '송영', '차량비', '차량점검', '내부세차', '외부세차', '세차',
        '강사비', '강사료', '비품구입', '주간비품', '비품비', '폐기물',
        '명절선물', '직원생일', '통행료', '하이패스', '종량제', '빨래방', '세탁', '차량비'
    )
    # ★ 고침: '추석'·'설날'은 선물일 때만 비프로그램 (추석 송편 만들기 같은 활동은 그대로)
    if any(k in p for k in ('추석', '설날', '명절')) and ('선물' in p or not re.search(r'만들기|요리|활동|체험|놀이|만들|나눔', p)):
        return True
    if p in ('주차',) or p.startswith('주차-') or p.endswith('주차'):
        return True
    if any(k in p for k in non_prog_kws):
        if p.startswith('일상생활활동-'):
            return False
        return True
    return False

def parse_row_directives(row_texts):
    full = " ".join(str(x).strip() for x in row_texts if x and str(x).strip().lower() != 'nan')
    compact = re.sub(r'\s+', '', full)
    skip_record = any(k in compact.lower() for k in ('기록지x', '기록지제외', '기록지미기입'))
    hwp_only = ('지출청구서에만' in compact) or ('지출청구서만' in compact)
    return skip_record, hwp_only

def classify_store_type(t):
    if not t:
        return ""
    s = str(t).lower().strip()
    if any(k in s for k in ('다이소', '아성다이소', 'daiso')):
        return "다이소"
    if any(k in s for k in ('gs25', '지에스25', '세븐일레븐', '7-eleven', '이마트24', 'emart24', '미니스톱', '씨유', 'bgf리테일', '코리아세븐', '편의점')) or re.search(r'(?<![a-z])cu(?![a-z])', s):
        return "편의점"
    if any(k in s for k in ('이마트', '홈플러스', '롯데마트', '하나로마트', '하나로클럽', '농협하나로', '농협마트', '노브랜드', '트레이더스', '코스트코', '식자재', 'gs더프레시', '롯데슈퍼', '슈퍼마켓')):
        return "마트"
    # ★ 고침: '스마트팜'·'스마트폰'·'슈퍼배드'처럼 단어 일부인 경우는 마트가 아님
    if re.search(r'(?<!스)마트(?!폰|팜|워치|패드|tv|기기|학습)', s) or re.search(r'슈퍼(?!배드|맨|히어로|스타|키드|노바|파워|문|윙스|플렉스|스타즈)', s):
        return "마트"
    return ""

def is_online_only_receipt(t):
    if not t:
        return False
    s = str(t).lower()
    if any(k in s for k in ('쿠팡', 'coupang', '온라인 결제', '온라인결제', '온라인이체', '온라인 이체', '거래명세', '로켓배송', '사전예약', '사전예매', '예매', '동물매개')):
        return True
    return any(k in s for k in ('네이버', 'naver', 'n페이')) and not classify_store_type(s)

def norm_sat_title(t):
    c = re.sub(r'^외부활동\s*[-:]?\s*', '', str(t or '').strip()).strip()
    c = strip_session_number(c)
    return c or "주말 체험활동"

def clean_sched_text(raw):
    if not raw:
        return ""
    lns = [x.strip() for x in str(raw).strip().splitlines() if x.strip()]
    heads = ('요리활동', '나눔요리', '외부활동', '외부체험', '미술활동', '공예활동', '체육활동', '신체활동', '스포츠활동', '과학활동', '예술활동', '일상생활활동', '음악활동', '계절활동', '자율활동', '지역사회탐방')
    if len(lns) >= 2 and lns[0] in heads and not lns[1].startswith('(협)'):
        tail = " ".join(lns[1:]).strip()
        tail = re.sub(r'^\(([^)]+)\)$', r'\1', tail).strip() if '협' not in tail else tail
        return normalize_program_label(f"{lns[0]}-{tail}")
    return normalize_program_label(" ".join(lns))

def norm_weekday_act(act, day, seed=0):
    if not act:
        return ""
    a = clean_sched_text(act)
    if a == "요리활동":
        return f"요리활동-{['스파게티', '야채볶음밥', '샌드위치', '김치볶음밥', '오므라이스', '유부초밥', '미니피자'][day % 7]}"
    if "자율활동" in a and "or" in a.lower():
        return f"자율활동-{['퍼즐', '보드게임', '문제집'][(day + seed) % 3]}"
    return a

def calc_prog_similarity(a, b):
    """엑셀 프로그램명과 한글파일 타이핑 프로그램명 간 유사도 점수 (0~10)"""
    if not a or not b:
        return 0.0
    sa = re.sub(r'[\s\-_()（）·/]+', '', str(a)).lower()
    sb = re.sub(r'[\s\-_()（）·/]+', '', str(b)).lower()
    if not sa or not sb:
        return 0.0
    if sa == sb:
        return 10.0
    if sa in sb or sb in sa:
        return 7.5
    ta = set(re.findall(r'[가-힣a-z0-9]{2,}', str(a).lower()))
    tb = set(re.findall(r'[가-힣a-z0-9]{2,}', str(b).lower()))
    stop = {'활동', '외부', '외부활동', '체험', '체험활동', '프로그램', '협'}
    ta_c, tb_c = ta - stop, tb - stop
    if ta_c and tb_c:
        ov = len(ta_c & tb_c)
        if ov > 0:
            return 3.0 + 4.0 * (ov / max(len(ta_c), len(tb_c)))
    if ('볼링' in sa or '스포츠' in sa or '신체' in sa) and ('볼링' in sb or '스포츠' in sb or '신체' in sb):
        return 6.0
    ga = {sa[i:i+2] for i in range(max(0, len(sa) - 1))}
    gb = {sb[i:i+2] for i in range(max(0, len(sb) - 1))}
    if ga and gb:
        jacc = len(ga & gb) / len(ga | gb)
        if jacc >= 0.25:
            return 5.0 * jacc
    return 0.0

# ==================== 지출청구서(한글파일 HWPX / HWP) 텍스트 전용 파서 ====================
def extract_fields_from_paras(paras, seq_idx):
    """
    이미지 파일명/메타데이터는 보지 않고, 사용자가 직접 타이핑한 텍스트만 추출:
    - amount: '2. 금 액' (없으면 상단 '금액 금 ...원')
    - program_name: '5. 프로그램명' (다음 번호 줄 전까지 줄바꿈 이어붙임)
    - participants: '6. 참여이용자' / '6. 참여자' (다음 번호 줄 전까지 이어붙임)
    - category: '1. 내 역' (참고용 — 재료비 체크만으로 온라인 강제 제외하지 않음)
    """
    amt_top = amt_body = None
    cat = prog = parts = ''
    is_mat = False
    cur_field = None

    for raw_ln in paras:
        ln = re.sub(r'\s+', ' ', str(raw_ln)).strip()
        if not ln:
            continue
        if ln.startswith('<영수증') or ln.startswith('※'):
            cur_field = None
            continue
        if re.match(r'^금액\s*금\s*', ln):
            mn = re.search(r'([\d,]+)\s*원', ln)
            if mn:
                amt_top = int(mn.group(1).replace(',', ''))
            cur_field = None
            continue
        m1 = re.match(r'^1\.\s*내\s*역\s*[:：]?\s*(.*)', ln)
        if m1:
            cat = m1.group(1).strip()
            is_mat = bool(re.search(r'■\s*프로그램\s*재료비', cat))
            cur_field = None
            continue
        m2 = re.match(r'^2\.\s*금\s*액\s*[:：]?\s*(.*)', ln)
        if m2:
            mn = re.search(r'([\d,]+)', m2.group(1))
            if mn:
                amt_body = int(mn.group(1).replace(',', ''))
            cur_field = None
            continue
        if re.match(r'^[34]\.\s*(세부내역|결제방법)', ln):
            cur_field = None
            continue
        m5 = re.match(r'^5\.\s*프로그램\s*명\s*[:：]?\s*(.*)', ln)
        if m5:
            prog = m5.group(1).strip()
            cur_field = 'prog'
            continue
        m6 = re.match(r'^6\.\s*참여\s*(?:이용)?자\s*[:：]?\s*(.*)', ln)
        if m6:
            parts = m6.group(1).strip()
            cur_field = 'parts'
            continue
        if re.match(r'^\d+\.', ln):
            cur_field = None
            continue

        if cur_field == 'prog':
            prog = f"{prog} {ln}".strip() if prog else ln
        elif cur_field == 'parts':
            parts = f"{parts}, {ln}".strip(' ,') if parts else ln

    amt = amt_body if amt_body is not None else (amt_top or 0)
    if amt == 0 and not prog and not parts:
        return None
    return {
        'seq': seq_idx,
        'amount': amt,
        'program_name': prog.strip(),
        'participants': parts.strip(),
        'category': cat,
        'is_material': is_mat,
    }

def parse_hwpx_expense_file(path, fallback_month=None):
    """HWPX에서 표지(날짜·총액)와 본문 타이핑 텍스트(금액·프로그램명·참여이용자)만 추출."""
    cover = {'date_range': '', 'month': fallback_month, 'total_amount': None, 'income': None}
    by_month = {}
    with zipfile.ZipFile(path, 'r') as zf:
        sec_names = sorted(n for n in zf.namelist() if re.match(r'Contents/section\d+\.xml$', n))
        seq = 0
        for sn in sec_names:
            root = ET.fromstring(zf.read(sn))
            for tbl in root.iter():
                if tbl.tag.split('}')[-1] != 'tbl':
                    continue
                paras, rows_cells = [], []
                for tr in tbl:
                    if tr.tag.split('}')[-1] == 'tr':
                        r_cells = []
                        for tc in tr:
                            if tc.tag.split('}')[-1] == 'tc':
                                tc_ps = []
                                for p in tc.iter():
                                    if p.tag.split('}')[-1] == 'p':
                                        t = "".join(n.text for n in p.iter() if n.tag.split('}')[-1] == 't' and n.text).strip()
                                        if t:
                                            tc_ps.append(t)
                                            paras.append(t)
                                r_cells.append("\n".join(tc_ps))
                        rows_cells.append(r_cells)

                flat = "\n".join(paras)

                if '총액' in flat and '수입' in flat and len(rows_cells) <= 6:
                    for rc in rows_cells:
                        if len(rc) >= 2:
                            k = re.sub(r'\s+', '', rc[0])
                            v = re.sub(r'\s+', ' ', rc[1]).strip()
                            if '날짜' in k:
                                cover['date_range'] = v
                                m_mo = re.search(r'(202\d)\s*[/.\-]\s*(1[0-2]|0?[1-9])\s*[/.\-]', v)
                                if m_mo:
                                    cover['month'] = int(m_mo.group(2))
                            elif '총액' in k:
                                mn = re.search(r'([\d,]+)', v)
                                if mn:
                                    cover['total_amount'] = int(mn.group(1).replace(',', ''))
                            elif '수입' in k:
                                mn = re.search(r'([\d,]+)', v)
                                if mn:
                                    cover['income'] = int(mn.group(1).replace(',', ''))
                    continue

                if ('프로그램명' in flat or '프로그램 명' in flat) or ('참여이용자' in flat or '참여자' in flat):
                    item = extract_fields_from_paras(paras, seq)
                    if not item:
                        continue
                    target_m = cover['month'] or fallback_month
                    if not target_m:
                        continue
                    item['month'] = target_m
                    by_month.setdefault(target_m, []).append(item)
                    seq += 1

    return cover, by_month

def extract_text_from_hwp_ole(path):
    if not HAS_OLEFILE:
        return ""
    try:
        if not olefile.isOleFile(path):
            return ""
        ole = olefile.OleFileIO(path)
        chunks = []
        for entry in ole.listdir():
            if len(entry) == 2 and entry[0] == 'BodyText' and entry[1].startswith('Section'):
                raw = ole.openstream(entry).read()
                try:
                    data = zlib.decompress(raw, -15)
                except Exception:
                    try:
                        data = zlib.decompress(raw)
                    except Exception:
                        continue
                pos, dlen = 0, len(data)
                while pos + 4 <= dlen:
                    hdr = int.from_bytes(data[pos:pos+4], 'little')
                    pos += 4
                    tag_id = hdr & 0x3FF
                    size = (hdr >> 20) & 0xFFF
                    if size == 0xFFF:
                        if pos + 4 > dlen:
                            break
                        size = int.from_bytes(data[pos:pos+4], 'little')
                        pos += 4
                    if pos + size > dlen:
                        break
                    if tag_id == 67:
                        rec = data[pos:pos+size]
                        u_txt, i = [], 0
                        while i + 2 <= len(rec):
                            ch = int.from_bytes(rec[i:i+2], 'little')
                            if ch in (10, 13):
                                u_txt.append('\n')
                                i += 2
                            elif ch in (1,2,3,4,5,6,7,8,9,11,12,14,15,16,17,18,21,22,23):
                                i += 16
                            elif ch >= 32:
                                u_txt.append(chr(ch))
                                i += 2
                            else:
                                i += 2
                        line = "".join(u_txt).strip()
                        if line:
                            chunks.append(line)
                    pos += size
        if not chunks and ole.exists('PrvText'):
            chunks.append(ole.openstream('PrvText').read().decode('utf-16-le', errors='ignore'))
        ole.close()
        return "\n".join(chunks)
    except Exception:
        return ""

def parse_hwp_expense_text(full_text, fallback_month=None):
    """구형 .hwp 텍스트 추출본에서 타이핑한 금액·프로그램명·참여이용자만 추출"""
    by_month = {}
    if not full_text:
        return by_month
    cur_m = fallback_month
    lines = [re.sub(r'\s+', ' ', ln).strip() for ln in full_text.splitlines() if ln.strip()]
    buf, seq = [], 0

    def flush():
        nonlocal buf, seq
        if not buf or not cur_m:
            buf = []
            return
        item = extract_fields_from_paras(buf, seq)
        if item and (item['amount'] > 0 or item['program_name']):
            item['month'] = cur_m
            by_month.setdefault(cur_m, []).append(item)
            seq += 1
        buf = []

    for ln in lines:
        m_cov = re.search(r'202\d\s*[/.\-]\s*(1[0-2]|0?[1-9])\s*[/.\-]\s*0?1\s*~', ln)
        if m_cov:
            flush()
            cur_m = int(m_cov.group(1))
            continue
        if re.match(r'^금액\s*금\s*', ln) and buf:
            flush()
        elif re.match(r'^1\.\s*내\s*역', ln) and any(re.match(r'^[56]\.', x) for x in buf):
            flush()
        buf.append(ln)
    flush()
    return by_month

def load_hwp_expense_folder_or_file(path, log_fn=None):
    merged = {}
    if not path or not os.path.exists(path):
        return merged

    if os.path.isdir(path):
        files = []
        for root_d, _, fnames in os.walk(path):
            for fn in sorted(fnames):
                if fn.startswith('~$'):
                    continue
                if fn.lower().endswith(('.hwpx', '.hwp')):
                    files.append(os.path.join(root_d, fn))
    else:
        files = [path] if path.lower().endswith(('.hwpx', '.hwp')) else []

    if not files:
        return merged

    def sort_key(fp):
        fn = os.path.basename(fp)
        m_fn = re.search(r'(?<!\d)(1[0-2]|0?[1-9])월', fn)
        return (int(m_fn.group(1)) if m_fn else 99, fn)

    files.sort(key=sort_key)
    hwp_com = None
    try:
        for fp in files:
            fn = os.path.basename(fp)
            m_fn = re.search(r'(?<!\d)(1[0-2]|0?[1-9])월', fn) or re.search(r'202\d[.\-_ ](1[0-2]|0?[1-9])(?!\d)', fn)
            fb_m = int(m_fn.group(1)) if m_fn else None

            if fp.lower().endswith('.hwpx'):
                try:
                    cover, parsed = parse_hwpx_expense_file(fp, fallback_month=fb_m)
                    for mm, lst in parsed.items():
                        merged.setdefault(mm, []).extend(lst)
                        s_amt = sum(x['amount'] for x in lst)
                        if log_fn:
                            cov_tot = cover.get('total_amount')
                            diff_msg = f" (참고: 표지 총액 {cov_tot:,}원과 차이 {cov_tot - s_amt:,}원)" if (cov_tot is not None and s_amt != cov_tot) else ""
                            log_fn(f"  📄 [{fn}] → {mm}월 본문 텍스트 {len(lst)}건 인식 (합계 {s_amt:,}원){diff_msg}")
                except Exception as e:
                    if log_fn:
                        log_fn(f"  ⚠️ HWPX 읽기 경고 [{fn}]: {e}")
            else:
                txt = extract_text_from_hwp_ole(fp)
                if (not txt or len(txt) < 30) and HAS_WIN32:
                    try:
                        if hwp_com is None:
                            pythoncom.CoInitialize()
                            try:
                                hwp_com = win32.gencache.EnsureDispatch("HWPFrame.HwpObject")
                            except Exception:
                                hwp_com = win32.Dispatch("HWPFrame.HwpObject")
                            hwp_com.RegisterModule("FilePathCheckDLL", "SecurityModule")
                            try:
                                hwp_com.SetMessageBoxMode(0x00011111)
                            except Exception:
                                pass
                            try:
                                hwp_com.XHwpWindows.Item(0).Visible = False
                            except Exception:
                                pass
                        try:
                            hwp_com.Open(os.path.abspath(fp))
                        except Exception:
                            hwp_com.Open(os.path.abspath(fp), "", "")
                        txt = hwp_com.GetTextFile("TEXT", "") or ""
                        try:
                            hwp_com.Clear(1)
                        except Exception:
                            pass
                    except Exception as e:
                        if log_fn:
                            log_fn(f"  ⚠️ HWP 읽기 경고 [{fn}]: {e}")
                if txt:
                    parsed = parse_hwp_expense_text(txt, fallback_month=fb_m)
                    for mm, lst in parsed.items():
                        merged.setdefault(mm, []).extend(lst)
                        if log_fn:
                            s_amt = sum(x['amount'] for x in lst)
                            log_fn(f"  📄 [{fn}] → {mm}월 본문 텍스트 {len(lst)}건 인식 (HWP, 합계 {s_amt:,}원)")
                elif log_fn:
                    log_fn(f"  ⚠️ [{fn}] HWP 텍스트 추출 실패 — .hwpx 저장 후 다시 시도 권장")
    finally:
        if hwp_com is not None:
            try:
                hwp_com.Quit()
            except Exception:
                pass
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass
    return merged

# ==================== 안전교육 엑셀 파서 & 기록지 시간 슬라이싱 ====================
safety_years = {}


def load_safety_education_excel(path, exp_year=2026):
    safety_map, summary_cnt = {}, 0
    if not path or not os.path.exists(path):
        return safety_map, summary_cnt

    wb = safe_load_wb(path, data_only=True)
    ws = None
    for s in wb.sheetnames:
        if '안전교육' in s and '일정' in s:
            ws = wb[s]
            break
    if ws is None:
        ws = wb.worksheets[0]

    hdr_r, col_map = None, {}
    for r in range(1, min(11, ws.max_row + 1)):
        row_txts = [re.sub(r'\s+', '', str(ws.cell(r, c).value or '')) for c in range(1, min(25, ws.max_column + 1))]
        if any('날짜' in t or '일자' in t for t in row_txts) and any('참여' in t or '이용자' in t or '대상자' in t for t in row_txts):
            hdr_r = r
            for c_idx, t in enumerate(row_txts, 1):
                if t in ('날짜', '일자', '교육일자', '실시일자'): col_map['date'] = c_idx
                elif '시작시간' in t or t == '시작': col_map['start'] = c_idx
                elif '종료시간' in t or t == '종료': col_map['end'] = c_idx
                elif '시간구간' in t or t == '시간': col_map['range'] = c_idx
                elif '교육명' in t or '프로그램명' in t: col_map['edu'] = c_idx
                elif '기입문구' in t: col_map['label'] = c_idx
                elif any(k in t for k in ('참여_이용자', '참여이용자', '참여자', '이용자', '대상자')): col_map['parts'] = c_idx
            break

    if hdr_r is None or 'date' not in col_map or 'parts' not in col_map:
        return safety_map, 0

    for r in range(hdr_r + 1, ws.max_row + 1):
        d_raw = ws.cell(r, col_map['date']).value
        if d_raw is None:
            continue
        d_str = parse_excel_date(d_raw, exp_year)
        m_dt = re.match(r'^(\d{4})-(\d{2})-(\d{2})$', d_str)
        if not m_dt:
            continue
        yy, mm, dd = int(m_dt.group(1)), int(m_dt.group(2)), int(m_dt.group(3))

        st_s = parse_excel_time(ws.cell(r, col_map['start']).value) if 'start' in col_map else ""
        ed_s = parse_excel_time(ws.cell(r, col_map['end']).value) if 'end' in col_map else ""
        if (not st_s or not ed_s) and 'range' in col_map:
            rng_s = str(ws.cell(r, col_map['range']).value or '').strip()
            m_rng = re.search(r'(\d{1,2}:\d{2})\s*[~\-]\s*(\d{1,2}:\d{2})', rng_s)
            if m_rng:
                st_s, ed_s = m_rng.group(1), m_rng.group(2)

        s_min, e_min = parse_hhmm_to_min(st_s), parse_hhmm_to_min(ed_s)
        if s_min is None or e_min is None or e_min <= s_min:
            continue

        edu_raw = str(ws.cell(r, col_map['edu']).value or '').strip() if 'edu' in col_map else ""
        lbl_raw = str(ws.cell(r, col_map['label']).value or '').strip() if 'label' in col_map else ""
        if edu_raw:
            safe_lbl = edu_raw if edu_raw.startswith('안전교육') else f"안전교육-{edu_raw}"
        elif lbl_raw:
            safe_lbl = re.sub(r'^\d{1,2}:\d{2}\s*[~\-]\s*\d{1,2}:\d{2}\s*', '', lbl_raw).strip()
            if not safe_lbl.startswith('안전교육'):
                safe_lbl = f"안전교육-{safe_lbl}"
        else:
            safe_lbl = "안전교육"

        p_raw = str(ws.cell(r, col_map['parts']).value or '').strip()
        if not p_raw or p_raw.lower() == 'nan':
            continue
        for nm in [x.strip() for x in re.split(r'[,/·;\n]+', p_raw) if x.strip()]:
            safety_map.setdefault((mm, dd, nm), []).append((s_min, e_min, safe_lbl))
            safety_years.setdefault((mm, dd, nm), set()).add(yy)
            summary_cnt += 1

    return safety_map, summary_cnt

def _calc_overlap_mins(segs, ws, we):
    """segs=[(s,e,lbl), ...] 와 [ws, we] 구간 사이의 총 겹침 분(minute) 계산"""
    return sum(max(0, min(pe, we) - max(ps, ws)) for ps, pe, _ in segs)

def _calc_range_overlap_mins(ranges, ws, we):
    """ranges=[(s,e), ...] 와 [ws, we] 구간 사이의 총 겹침 분 계산"""
    return sum(max(0, min(re_m, we) - max(rs_m, ws)) for rs_m, re_m in ranges)

def _overlay_safety_segment(prog_segs, safe_s, safe_e, safe_lbl):
    new_prog, ov_total = [], 0
    for ps, pe, lbl in prog_segs:
        if pe <= safe_s or ps >= safe_e:
            new_prog.append((ps, pe, lbl))
        else:
            ov_s, ov_e = max(ps, safe_s), min(pe, safe_e)
            if ps < safe_s:
                new_prog.append((ps, safe_s, lbl))
            new_prog.append((ov_s, ov_e, safe_lbl))
            ov_total += (ov_e - ov_s)
            if pe > safe_e:
                new_prog.append((safe_e, pe, lbl))
    return sorted(new_prog, key=lambda x: (x[0], x[1])), ov_total

def apply_safety_to_acts(acts, child_name, month_num, day_num, safety_map, log_fn=None, free_ranges=None):
    """
    ★ v6 안전교육 반영 규칙:
      - 같은 날 안전교육이 1건이면 해당 시간 그대로 반영 (예: 15:30~16:30 안전교육-자연재해 및 감염병).
      - 같은 날 안전교육이 2건 이상이고 총 시간이 60분을 초과하면(예: 15:00~16:00 / 16:00~17:00),
        그룹(활동시간, 송영 제외)과 겹치는 1시간 구간을 찾아 주제별로 균등 분할(2건 → 30분+30분)해 기입!
        · 예: 15:00~16:00 겹침 → 15:00~15:30 안전교육-감염병 / 15:30~16:00 안전교육-범죄
        · 60분 모두 겹치는 후보가 여러 개면 ① 원래 빈(자유/연장) 시간 → ② 비고정 프로그램 시간 → ③ 이른 시간 순 선택.
      - 이미 30분+30분 등 합계 60분 이하로 입력된 경우는 재축소하지 않고 그대로 반영.
    """
    evts = sorted(safety_map.get((month_num, day_num, child_name), []), key=lambda x: (x[0], x[1]))
    if not evts or not acts:
        return acts

    song_segs, prog_segs = [], []
    for a in acts:
        m = re.match(r'^(\d{1,2}:\d{2})~(\d{1,2}:\d{2})\s+(.*)$', str(a).strip())
        if not m:
            continue
        s_m, e_m, lbl = parse_hhmm_to_min(m.group(1)), parse_hhmm_to_min(m.group(2)), m.group(3).strip()
        (song_segs if '송영서비스' in lbl else prog_segs).append((s_m, e_m, lbl))

    if not prog_segs:
        if log_fn:
            log_fn(f"  ⚠️ [{month_num}월 {day_num}일] {child_name}: 활동시간(송영 제외)이 없어 안전교육 생략")
        return acts

    total_raw_mins = sum(max(0, e - s) for s, e, _ in evts)

    # 같은 날 2건 이상 & 합계 60분 초과 -> 겹치는 1시간(최대 60분) 안에 균등 분할(2건: 30분+30분)
    if len(evts) >= 2 and total_raw_mins > 60:
        # 후보 60분 구간 수집: 각 이벤트 시간대 + 전체 연속 범위 내 30분 간격 60분 창
        cand_wins = []
        seen_w = set()
        def _add_win(ws_m, we_m):
            if we_m - ws_m == 60 and (ws_m, we_m) not in seen_w:
                seen_w.add((ws_m, we_m))
                cand_wins.append((ws_m, we_m))

        for es, ee, _ in evts:
            if ee - es >= 60:
                _add_win(es, es + 60)
        u_min, u_max = min(s for s, _, _ in evts), max(e for _, e, _ in evts)
        if u_max - u_min >= 60:
            for ws_m in range(u_min, u_max - 60 + 1, 30):
                _add_win(ws_m, ws_m + 60)
        # 혹시 60분 미만 단일 이벤트만 중복 입력된 경우 등 방어
        if not cand_wins:
            _add_win(u_min, u_min + 60)

        non_fixed_ranges = [(ps, pe) for ps, pe, lbl in prog_segs if not is_fixed_prog(lbl)]
        scored = []
        for ws_m, we_m in cand_wins:
            ov = _calc_overlap_mins(prog_segs, ws_m, we_m)
            if ov <= 0:
                continue
            free_ov = _calc_range_overlap_mins(free_ranges or [], ws_m, we_m)
            nf_ov = _calc_range_overlap_mins(non_fixed_ranges, ws_m, we_m)
            # 이벤트 시작과 일치하는 정각 창 우선 (보조 타이브레이커)
            is_evt_start = 1 if any(ws_m == es for es, _, _ in evts) else 0
            # 우선순위: 1) 최대 겹침(60분) 2) 원래 자유/연장시간 겹침 3) 비고정 정규시간 겹침 4) 이벤트 시작 정렬 5) 이른 시간
            scored.append(((ov, free_ov, nf_ov, is_evt_start, -ws_m), ws_m, we_m, ov))

        if not scored:
            if log_fn:
                rng_txt = " / ".join(f"{fmt_min(s)}~{fmt_min(e)}" for s, e, _ in evts)
                log_fn(f"  ⚠️ [{month_num}월 {day_num}일] {child_name}: 안전교육({rng_txt})이 활동시간과 겹치지 않아 생략")
            return acts

        scored.sort(key=lambda x: x[0], reverse=True)
        _, win_s, win_e, win_ov = scored[0]

        # 선택된 [win_s, win_e] 내 실제 활동(송영 제외)과 겹치는 분 단위 구간 추출
        ov_blocks = []
        for ps, pe, _ in sorted(prog_segs, key=lambda x: (x[0], x[1])):
            os_m, oe_m = max(ps, win_s), min(pe, win_e)
            if oe_m > os_m:
                if ov_blocks and os_m <= ov_blocks[-1][1]:
                    ov_blocks[-1] = (ov_blocks[-1][0], max(ov_blocks[-1][1], oe_m))
                else:
                    ov_blocks.append((os_m, oe_m))

        n_ev = len(evts)
        # 각 이벤트에 균등 분배 (2건 & 60분 -> 정확히 30분 + 30분)
        base_q, rem_q = divmod(win_ov, n_ev)
        # 실제 ov_blocks 위에서 순서대로 소비
        blk_idx, blk_pos = 0, ov_blocks[0][0]
        split_evts = []
        for idx_e, (_, _, safe_lbl) in enumerate(evts):
            need = base_q + (rem_q if idx_e == n_ev - 1 else 0)
            while need > 0 and blk_idx < len(ov_blocks):
                avail = ov_blocks[blk_idx][1] - blk_pos
                if avail <= 0:
                    blk_idx += 1
                    if blk_idx < len(ov_blocks):
                        blk_pos = ov_blocks[blk_idx][0]
                    continue
                take = min(need, avail)
                split_evts.append((blk_pos, blk_pos + take, safe_lbl))
                blk_pos += take
                need -= take

        for ss, se, slbl in split_evts:
            prog_segs, _ = _overlay_safety_segment(prog_segs, ss, se, slbl)

        if log_fn:
            desc = " / ".join(f"{fmt_min(ss)}~{fmt_min(se)} {slbl}" for ss, se, slbl in split_evts)
            log_fn(f"  ℹ️ [{month_num}월 {day_num}일] {child_name}: 안전교육 {n_ev}종 {base_q}분 등분 반영 → {desc}")
    else:
        for safe_s, safe_e, safe_lbl in evts:
            new_prog, ov_total = _overlay_safety_segment(prog_segs, safe_s, safe_e, safe_lbl)
            if ov_total == 0:
                if log_fn:
                    log_fn(f"  ⚠️ [{month_num}월 {day_num}일] {child_name}: 안전교육({fmt_min(safe_s)}~{fmt_min(safe_e)})이 활동시간과 겹치지 않아 생략")
            else:
                if ov_total < (safe_e - safe_s) and log_fn:
                    log_fn(f"  ℹ️ [{month_num}월 {day_num}일] {child_name}: 안전교육({fmt_min(safe_s)}~{fmt_min(safe_e)}) 중 활동시간 내 {ov_total}분 반영")
                prog_segs = new_prog

    combined = sorted(song_segs + prog_segs, key=lambda x: (x[0], x[1]))
    return [f"{fmt_min(s)}~{fmt_min(e)} {lbl}" for s, e, lbl in combined]

# ==================== 시간표 매칭 & 바우처 출석 기반 영수증 배정 ====================
_음력휴일 = {
    2025: [(1, 28), (1, 29), (1, 30), (5, 5), (10, 5), (10, 6), (10, 7)],
    2026: [(2, 16), (2, 17), (2, 18), (5, 24), (9, 24), (9, 25), (9, 26)],
    2027: [(2, 6), (2, 7), (2, 8), (5, 13), (9, 14), (9, 15), (9, 16)],
    2028: [(1, 26), (1, 27), (1, 28), (5, 2), (10, 2), (10, 3), (10, 4)],
    2029: [(2, 12), (2, 13), (2, 14), (5, 20), (9, 21), (9, 22), (9, 23)],
    2030: [(2, 2), (2, 3), (2, 4), (5, 9), (9, 11), (9, 12), (9, 13)],
}
_선거일 = {2026: [(6, 3)], 2028: [(4, 12)], 2030: [(6, 12)]}


def _휴일_전체(y):
    """★ 고침: 그해 공휴일 전체(대체공휴일 포함). 2026년부터 노동절(5/1)·제헌절(7/17) 포함."""
    고정 = [(1, 1), (3, 1), (5, 5), (6, 6), (8, 15), (10, 3), (10, 9), (12, 25)]
    if y >= 2026:
        고정 += [(5, 1), (7, 17)]
    날 = {datetime.date(y, mm, dd) for mm, dd in 고정}
    음력 = [datetime.date(y, mm, dd) for mm, dd in _음력휴일.get(y, [])]
    날 |= set(음력)
    날 |= {datetime.date(y, mm, dd) for mm, dd in _선거일.get(y, [])}
    for t in 추가_휴일:
        try:
            p = [int(x) for x in re.findall(r'\d+', str(t))]
            dd_ = datetime.date(p[0], p[1], p[2]) if len(p) == 3 else datetime.date(y, p[0], p[1])
            if dd_.year == y:
                날.add(dd_)
        except Exception:
            pass
    # 대체공휴일: 국경일·어린이날·부처님오신날·성탄절·노동절·제헌절이 토/일, 설·추석은 일요일이거나 다른 휴일과 겹칠 때
    대상 = {datetime.date(y, mm, dd) for mm, dd in 고정 if (mm, dd) not in ((1, 1), (6, 6))}
    if _음력휴일.get(y):
        대상.add(datetime.date(y, *_음력휴일[y][3]))
    더 = set()
    for d0 in sorted(대상):
        if d0.weekday() >= 5:
            더.add(d0)
    설추 = 음력[:3] + 음력[4:7] if len(음력) >= 7 else []
    for 묶음 in (설추[:3], 설추[3:]):
        for d0 in 묶음:
            if d0.weekday() == 6 or any(d0 == x for x in (날 - set(묶음))):
                더.add(d0)
    for d0 in sorted(더):
        n = d0 + datetime.timedelta(days=1)
        while n.weekday() >= 5 or n in 날:
            n += datetime.timedelta(days=1)
        날.add(n)
    return 날


def get_korean_holidays(y, m):
    return {d.day for d in _휴일_전체(y) if d.month == m}

def get_week_idx_from_day(d, wr):
    if wr:
        # ★ 고침: '11/30~12/4' 처럼 달을 넘는 주는 이번 달 1일부터로 봐요 (예전엔 둘째 주 활동이 들어갔어요)
        wr = {w: ((1, ed) if sd > ed and d <= ed else ((sd, 31) if sd > ed else (sd, ed))) for w, (sd, ed) in wr.items()}
        sw = sorted(wr.items(), key=lambda x: x[1][0])
        for w, (sd, ed) in sw:
            if sd <= d <= ed:
                return w
        for w, (sd, ed) in sw:
            if sd <= d <= ed + 2:
                return w
        return sw[0][0] if d < sw[0][1][0] else sw[-1][0]
    return min(5, (d - 1) // 7 + 1)

def build_sched_entries(y, m, h_sched, sat_map, wk_rng):
    out, hols = [], get_korean_holidays(y, m)
    for d in range(1, calendar.monthrange(y, m)[1] + 1):
        if d in hols:
            continue
        dow = get_safe_dow(y, m, d)
        if dow == '일':
            continue
        wi = get_week_idx_from_day(d, wk_rng)
        if dow == '토':
            if sat_map.get(wi):
                out.append({'day': d, 'dow': dow, 'w_idx': wi, 'hr': 10, 'full': f"외부활동-{norm_sat_title(sat_map[wi])}", 'sat': True})
        else:
            seen_act = set()
            for (h, sd, sw), raw in sorted(h_sched.items()):
                if sd == dow and sw == wi and raw:
                    full_a = norm_weekday_act(raw, d)
                    if (h, full_a) not in seen_act:
                        seen_act.add((h, full_a))
                        out.append({'day': d, 'dow': dow, 'w_idx': wi, 'hr': h, 'full': full_a, 'sat': False})
    return out

def resolve_broad_prog(prog, e_date, e_time, y, m, entries_after, entries_day, wk_rng_after, wk_rng_day):
    if not prog:
        return prog, set()
    prog = normalize_program_label(prog)
    if is_non_program_expense(prog):
        return prog, set()
    if is_animal_mediated(prog):
        all_e = entries_after + entries_day
        return "동물매개(강사비)", {e['day'] for e in all_e if any(k in e['full'] for k in ('동물매개', '동물친구교실'))}

    t_flt = parse_time_to_float(e_time)
    use_day = is_daytime_slot(t_flt) and bool(entries_day)
    entries = entries_day if use_day else entries_after
    wk_rng = wk_rng_day if use_day else wk_rng_after

    core = re.sub(r'[-:\s]+$', '', re.sub(r'(재료비|프로그램비|재료|구매|구입|활동비|입장료|관람료|체험비|사전예약|사전예매|예매|결제)', '', prog)).strip()
    core = normalize_program_label(core)
    max_d = calendar.monthrange(y, m)[1]
    dm = re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})', str(e_date))
    ref_d = (max(1, min(int(dm.group(3)), max_d)) if int(dm.group(2)) == m else (1 if (int(dm.group(1)), int(dm.group(2))) < (y, m) else max_d)) if dm else 1
    ref_w = get_week_idx_from_day(ref_d, wk_rng)
    tm = re.search(r'(\d{1,2}):\d{2}', str(e_time))
    ref_hr = int(tm.group(1)) if tm else None

    if core in ('신체활동-볼링장(협)', '스포츠활동-볼링장(협)'):
        cb = [e for e in entries if any(k in e['full'] for k in ('신체활동', '스포츠활동', '스포츠', '볼링'))]
        if not cb:
            return core, ({ref_d} if dm and int(dm.group(2)) == m else set())
        sd = [e for e in cb if e['day'] == ref_d]
        if sd: return sd[0]['full'], {sd[0]['day']}
        wk = [e for e in cb if e['w_idx'] == ref_w]
        if wk: return wk[0]['full'], {e['day'] for e in wk}
        cb.sort(key=lambda e: abs(e['day'] - ref_d))
        return cb[0]['full'], {cb[0]['day']}

    if '-' in core and core.split('-', 1)[1].strip():
        det = core.split('-', 1)[1].strip()
        all_e = entries_after + entries_day
        return core, {e['day'] for e in all_e if det in e['full'] or core in e['full']}

    rules = [
        (('토요외부', '토요일외부', '토요체험', '토요일체험'), ('외부활동',), True),
        (('요리활동', '요리', '쿠킹', '베이킹'), ('요리활동', '요리', '쿠킹', '베이킹', '점심한끼', '핑거푸드', '썸머푸드'), False),
        (('나눔요리',), ('나눔요리', '요리'), False),
        (('외부활동', '외부', '외부체험', '체험활동', '현장체험'), ('외부', '체험', '관람', '견학', '나들이', '키자니아', '장보기'), False),
        (('과학활동', '과학'), ('과학',), False),
        (('예술활동', '예술'), ('예술',), False),
        (('일상생활활동', '일상생활'), ('일상생활', '자립생활', '환경정리'), False),
        (('음악활동', '음악'), ('음악', '코러스'), False),
        (('계절활동', '계절'), ('계절',), False),
        (('미술활동', '미술', '공예활동', '공예'), ('미술', '공예', '만들기', '종이접기', '창작'), False),
        (('체육활동', '체육', '특수체육'), ('신체', '스포츠', '체육', '운동', '볼링', '방송댄스', '체력단련'), False),
        (('지역사회탐방', '탐방', '맛집탐방'), ('지역사회탐방', '탐방', '맛집', '커뮤니티', '장보기'), False),
    ]
    kws, sat_only = None, False
    for trg, t_kws, s_only in rules:
        if core in trg:
            kws, sat_only = t_kws, s_only
            break
    if not kws:
        return prog, {e['day'] for e in entries if core and core in e['full']}

    cands = [e for e in entries if (not sat_only or e['sat']) and any(k in e['full'] for k in kws)]
    if not cands and use_day:
        cands = [e for e in entries_after if (not sat_only or e['sat']) and any(k in e['full'] for k in kws)]
    if not cands:
        return prog, set()
    sd = [e for e in cands if e['day'] == ref_d]
    if sd:
        if ref_hr is not None:
            sd.sort(key=lambda e: abs((e['hr'] or 15) - ref_hr))
        return sd[0]['full'], {sd[0]['day']}
    for grp in (
        sorted([e for e in cands if e['w_idx'] == ref_w and e['day'] >= ref_d], key=lambda e: e['day'] - ref_d),
        sorted([e for e in cands if 0 < e['day'] - ref_d <= 5], key=lambda e: e['day'] - ref_d),
        sorted([e for e in cands if e['w_idx'] == ref_w], key=lambda e: abs(e['day'] - ref_d)),
        sorted(cands, key=lambda e: abs(e['day'] - ref_d)),
    ):
        if grp:
            ch, tw = grp[0]['full'], grp[0]['w_idx']
            return ch, {e['day'] for e in cands if e['w_idx'] == tw and e['full'] == ch}
    return prog, set()

def compute_start_hr(ps, pe, hrs, song_h):
    """
    활동 시작시간 계산 (반환값: 송영 포함 시작시각 shr; 실제 활동 시작시각 = shr + song_h).
    ★ 14:45~15:00 사이 시작 결제는 활동 시작을 15:00으로 고정 취급 (송영은 활동 전 배치).
    """
    if ps:
        p_min = ps[2] * 60 + ps[3]
        if (14 * 60 + 45) <= p_min <= (15 * 60):
            return 15.0 - float(song_h)
    if ps:
        # 광진 기준: 결제 시작 분이 0~29분이면 정시, 30~44분이면 30분, 45분 이상이면 다음 정시에 활동 시작
        st = float(ps[2]) if ps[3] < 시작_30분부터 else (ps[2] + 0.5 if ps[3] < 시작_다음정시부터 else ps[2] + 1.0)
        return st - float(song_h)   # 송영은 활동 앞에 둔다
    if pe:
        eh = float(pe[2]) if pe[3] <= 15 else (pe[2] + 0.5 if pe[3] <= 45 else pe[2] + 1.0)
        return eh - (hrs + song_h)
    return 15.0

def build_voucher_activity_index(rows, kw, m):
    active_st, active_st_kids, active_hr_kids, active_day_kids = {}, {}, {}, {}
    by_kid = {}
    for r in rows:
        by_kid.setdefault(r['대상자명'], []).append(r)
    for ch_s, cdf in by_kid.items():
        song_d = {}
        for r in cdf:
            if '송영' in r['서비스유형']:
                p = parse_dt(r['시작시간(월/일/분)'])
                if p and p[0] == m:
                    song_d[p[1]] = _num(r['서비스 제공시간 합계'])
        rows_by_day = {}
        for row in cdf:
            if kw not in row['서비스유형']:
                continue
            ps = parse_dt(row['시작시간(월/일/분)'])
            if not ps or ps[0] != m:
                continue
            rows_by_day.setdefault(ps[1], []).append((ps, row))
        for d, d_items in sorted(rows_by_day.items()):
            d_items.sort(key=lambda x: (x[0][2], x[0][3]))
            prev_act_end = None
            sh_all = song_d.get(d, 0.0)
            for idx_ri, (ps, row) in enumerate(d_items):
                pe = parse_dt(row.get('종료시간(월/일/분)', ''))
                hrs = _num(row['서비스 제공시간 합계'])
                st = str(row['제공인력명']).strip()
                sh = sh_all if idx_ri == 0 else 0.0
                active_day_kids.setdefault(d, set()).add(ch_s)
                shr = compute_start_hr(ps, pe, hrs, sh)
                if prev_act_end is not None and (shr + sh) < prev_act_end:
                    shr = prev_act_end - sh
                curr, rem = float(shr + sh), float(hrs)
                prev_act_end = round(curr + rem, 2)
                _g1 = 0
                while rem > 0 and _g1 < 48:
                    _g1 += 1
                    hi = int(curr)
                    step = min(rem, (hi + 1.0) - curr)
                    if step <= 0:
                        break
                    active_st.setdefault((d, hi), [])
                    if st not in active_st[(d, hi)]:
                        active_st[(d, hi)].append(st)
                    active_st_kids.setdefault((d, hi, st), set()).add(ch_s)
                    active_hr_kids.setdefault((d, hi), set()).add(ch_s)
                    curr, rem = round(curr + step, 2), round(rem - step, 2)
    return active_st, active_st_kids, active_hr_kids, active_day_kids

def match_excel_rows_with_hwp_text(excel_candidates, hwp_month_items, known_names, active_hr_kids, active_day_kids):
    """
    지출청구서 엑셀(날짜·시간·금액) ↔ 한글파일 타이핑 텍스트(금액·프로그램명·참여이용자) 최적 1:1 매칭.
    이미지 정보 없이 금액·프로그램명 유사도·바우처 출석 인원 일치도로 판별.
    """
    matched_map = {}
    if not excel_candidates or not hwp_month_items:
        return matched_map

    pairs_by_excel = {}
    for ei, ex in enumerate(excel_candidates):
        amt = ex['amount']
        if amt <= 0:
            continue
        r_day, r_hr = ex['receipt_day'], ex['receipt_hr']
        ex_prog, ex_parts, ex_on = ex['raw_p'], ex['p_ex'], ex['is_online']
        ex_kids = {nm for nm in known_names if nm in ex_parts}
        v_hr_kids = set()
        if r_day is not None and r_hr is not None:
            v_hr_kids = set(active_hr_kids.get((r_day, r_hr), set()))
            if not v_hr_kids:
                v_hr_kids = set(active_hr_kids.get((r_day, r_hr - 1), set())) | set(active_hr_kids.get((r_day, r_hr + 1), set()))
        v_day_kids = set(active_day_kids.get(r_day, set())) if r_day is not None else set()

        cands = []
        for hj, it in enumerate(hwp_month_items):
            if it.get('amount', 0) != amt:
                continue
            hw_prog = it.get('program_name', '')
            hw_parts = it.get('participants', '')
            hw_kids = {nm for nm in known_names if nm in hw_parts}

            score = calc_prog_similarity(ex_prog, hw_prog) * 1.5
            if ex_kids and hw_kids:
                ov_ex = len(ex_kids & hw_kids)
                score += 15.0 * (ov_ex / max(len(ex_kids), len(hw_kids)))
            if not ex_on and r_day is not None and hw_kids:
                if v_hr_kids:
                    ov_hr = len(hw_kids & v_hr_kids)
                    score += 8.0 * (ov_hr / len(hw_kids)) + 0.5 * ov_hr
                if v_day_kids:
                    ov_dy = len(hw_kids & v_day_kids)
                    score += 4.0 * (ov_dy / len(hw_kids))
                if v_day_kids and len(hw_kids & v_day_kids) == 0:
                    score -= 6.0
            if ex_on and it.get('is_material'):
                score += 2.0
            score -= abs(ei - hj) * 0.001
            cands.append((hj, score))

        if cands:
            pairs_by_excel[ei] = sorted(cands, key=lambda x: -x[1])

    used_hwp = set()
    order = sorted(pairs_by_excel.keys(), key=lambda ei: (len(pairs_by_excel[ei]), -pairs_by_excel[ei][0][1], ei))
    for pass_num in (1, 2):
        for ei in order:
            if ei in matched_map:
                continue
            avail = [(hj, sc) for hj, sc in pairs_by_excel[ei] if hj not in used_hwp]
            if not avail:
                continue
            if pass_num == 1:
                if len(avail) == 1 or (avail[0][1] - avail[1][1] >= 1.5):
                    sel_hj = avail[0][0]
                    matched_map[ei] = hwp_month_items[sel_hj]
                    used_hwp.add(sel_hj)
            else:
                sel_hj = avail[0][0]
                matched_map[ei] = hwp_month_items[sel_hj]
                used_hwp.add(sel_hj)

    return matched_map

def assign_receipts_by_participants_and_staff(vdf, kw, y, m, rows, h_sched_after, h_sched_day, wk_rng_after, wk_rng_day):
    active_st, active_st_kids, _, _ = build_voucher_activity_index(vdf, kw, m)
    st_ov, sat_ov = {}, {}
    child_ov, sat_child_ov = {}, {}

    slots = {}
    for r in rows:
        if r.get('is_online') or r.get('is_non_prog') or r.get('skip_record') or not r.get('program_name'):
            continue
        if is_non_program_expense(r.get('program_name')) or is_animal_mediated(r.get('program_name')):
            continue
        rd, rh = r.get('receipt_day'), r.get('receipt_hr')
        if rd is None:
            continue
        if get_safe_dow(y, m, rd) == '토':
            if not r.get('is_store') and r['program_name'] not in ('외부활동', '토요일 외부활동'):
                title = norm_sat_title(r['program_name'])
                if r.get('pref_kids'):
                    for nm in r['pref_kids']:
                        sat_child_ov[(rd, nm)] = title
                else:
                    sat_ov[rd] = title
            continue
        if rh is not None:
            slots.setdefault((rd, rh), []).append(r)

    def pick_best_staffs(d, hr, staffs, pref_kids):
        if not pref_kids:
            return sorted(staffs)   # ★ 고침: 무작위 대신 항상 같은 순서
        return sorted(staffs, key=lambda st: -len(active_st_kids.get((d, hr, st), set()) & pref_kids))

    for (d, hr), recs in slots.items():
        staffs = list(active_st.get((d, hr), []))
        if not staffs:
            continue

        recs_with_kids = [r for r in recs if r.get('pref_kids')]
        recs_no_kids = [r for r in recs if not r.get('pref_kids')]

        if recs_with_kids:
            for rr in sorted(recs_with_kids, key=lambda r: (0 if '(협)' in r['program_name'] else 1, 0 if not r.get('is_store') else 1)):
                for nm in rr['pref_kids']:
                    child_ov.setdefault((d, hr, nm), rr['program_name'])

        if not recs_no_kids:
            continue

        dow = get_safe_dow(y, m, d)
        if hr < 15 and h_sched_day:
            wi = get_week_idx_from_day(d, wk_rng_day)
            s_act = norm_weekday_act(h_sched_day.get((hr, dow, wi), ''), d)
        else:
            wi = get_week_idx_from_day(d, wk_rng_after)
            s_act = norm_weekday_act(h_sched_after.get((hr, dow, wi), ''), d)
        is_sched_coop = '(협)' in s_act

        coop_recs = [r for r in recs_no_kids if '(협)' in r['program_name']]
        other_recs = [r for r in recs_no_kids if '(협)' not in r['program_name']]

        if (is_sched_coop or coop_recs) and other_recs:
            used_st = set()
            if len(staffs) == 1:
                st_ov[(d, hr, staffs[0])] = other_recs[0]['program_name']
            else:
                for rr in other_recs:
                    avail = [s for s in staffs if s not in used_st]
                    if len(avail) <= 1:
                        break
                    chosen = pick_best_staffs(d, hr, avail, set())[0]
                    st_ov[(d, hr, chosen)] = rr['program_name']
                    used_st.add(chosen)
                coop_prog = coop_recs[0]['program_name'] if coop_recs else s_act
                for st in staffs:
                    if st not in used_st:
                        st_ov[(d, hr, st)] = coop_prog
            continue

        if coop_recs and not other_recs:
            for st in staffs:
                st_ov[(d, hr, st)] = coop_recs[0]['program_name']
            continue

        ext_main = [r for r in other_recs if not r.get('is_store') and r['program_name'].startswith('외부활동-')]
        store_recs = [r for r in other_recs if r.get('is_store')]
        if s_act.startswith('외부활동-') and ext_main:
            if store_recs and len(staffs) >= 2:
                used_st = set()
                for sr in store_recs:
                    avail = [s for s in staffs if s not in used_st]
                    if len(avail) <= 1:
                        break
                    chosen = pick_best_staffs(d, hr, avail, set())[0]
                    st_ov[(d, hr, chosen)] = sr['program_name']
                    used_st.add(chosen)
                for st in staffs:
                    if st not in used_st:
                        st_ov[(d, hr, st)] = ext_main[0]['program_name']
            else:
                for st in staffs:
                    st_ov[(d, hr, st)] = ext_main[0]['program_name']
            continue

        if len(other_recs) == 1:
            for st in staffs:
                st_ov[(d, hr, st)] = other_recs[0]['program_name']
            continue

        main_recs = [r for r in other_recs if not r.get('is_store')]
        if main_recs and store_recs and len(staffs) >= 2:
            used_st = set()
            for sr in store_recs:
                avail = [s for s in staffs if s not in used_st]
                if len(avail) <= 1:
                    break
                chosen = pick_best_staffs(d, hr, avail, set())[0]
                st_ov[(d, hr, chosen)] = sr['program_name']
                used_st.add(chosen)
            rem_st = [s for s in staffs if s not in used_st]
            for idx_s, st in enumerate(rem_st):
                st_ov[(d, hr, st)] = main_recs[idx_s % len(main_recs)]['program_name']
        else:
            st_ordered = pick_best_staffs(d, hr, staffs, set())
            for idx_s, st in enumerate(st_ordered):
                st_ov[(d, hr, st)] = other_recs[idx_s % len(other_recs)]['program_name']

    return st_ov, sat_ov, child_ov, sat_child_ov

# ==================== 바우처 / 시간표 표준화 ====================
def last_wkday(y, m):
    for d in range(calendar.monthrange(y, m)[1], 0, -1):
        if datetime.date(y, m, d).weekday() < 5:
            return datetime.date(y, m, d)
    return datetime.date(y, m, 1)

def date_str_fmt(dt):
    return f"{dt.year}.{dt.month}.{dt.day}. ({['월', '화', '수', '목', '금'][dt.weekday()]})"

def cell_merged(ws, r, c):
    cl = ws.cell(r, c)
    if cl.value is not None and str(cl.value).strip() != '':
        return str(cl.value).strip()
    for rng in ws.merged_cells.ranges:
        if cl.coordinate in rng:
            v = ws.cell(rng.min_row, rng.min_col).value
            if v is not None:
                return str(v).strip()
    return ""

def parse_single_schedule_ws(ws, is_weekly=False):
    hs, sm, wr = {}, {}, {}
    if not ws:
        return hs, sm, wr

    ign_vals = {'nan', 'none', 'x', '-', '없음', '휴무', '휴관', '휴원', '신정(휴원)', '설날(휴무)', '휴무(대체공휴일)', '대체공휴일', '한글날', '휴무(추석)'}
    ign_sat = ign_vals | {'토', '토요일', '토요일 외부활동', '토요외부활동'}

    dcols, scol = {}, None
    for r in range(1, 5):
        for c in range(1, 10):
            v = str(ws.cell(r, c).value or '').strip()
            for d in ('월', '화', '수', '목', '금'):
                if v == d or v.startswith(f"{d}요일") or re.match(rf'^{d}\s*\(', v):
                    dcols[d] = c
            if v == '토' or v.startswith('토요일') or re.match(r'^토\s*\(', v):
                scol = c
    if not dcols:
        dcols = {'월': 2, '화': 3, '수': 4, '목': 5, '금': 6} if is_weekly else {'월': 3, '화': 4, '수': 5, '목': 6, '금': 7}

    raw_cells = {}
    if any(re.search(r'\d+/\d+~\d+/\d+', cell_merged(ws, r, 1)) for r in range(1, 10)):
        block_idx, inch, trow = 0, False, 1
        for r in range(1, ws.max_row + 1):
            md = re.findall(r'(\d+)/(\d+)', cell_merged(ws, r, 1))
            if len(md) >= 2:
                if not inch:
                    inch = True
                    block_idx += 1
                    trow = r - 1
                sd, ed = int(md[0][1]), int(md[1][1])
                wi = next((k for k, v in wr.items() if v[0] == sd), len(wr) + 1)
                wr[wi] = (sd, ed)
                if scol:
                    sv = cell_merged(ws, r, scol).replace('\n', ' ').strip()
                    if sv and sv.lower() not in ign_sat:
                        sm[wi] = norm_sat_title(sv)

                target_hrs = ([9, 10, 11, 12] if block_idx == 1 else [13, 14]) if is_weekly else [14 + block_idx]

                for dow, c in dcols.items():
                    det = cell_merged(ws, r, c)
                    if det and det.strip().lower() not in ign_vals and not any(k in det for k in ('휴무', '휴원', '대체공휴일', '한글날')):
                        th = cell_merged(ws, trow, c)
                        dc = det.replace('\n', ' ').strip()
                        if th and th.lower() not in ign_vals and th != det:
                            tc = th.replace('\n', ' ').strip()
                            act_txt = clean_sched_text(dc) if dc.startswith(tc) else normalize_program_label(f"{tc}-{dc}")
                        else:
                            act_txt = clean_sched_text(det)
                        raw_cells.setdefault((block_idx, dow), []).append((wi, dc, target_hrs))
                        for h_slot in target_hrs:
                            hs[(h_slot, dow, wi)] = act_txt
            else:
                inch = False
        # 가끔 오는 특별활동: 매주 같은 수업 칸(예: 화요일 음악 3주)에 한 주만 다른 이름이 있으면
        # 그 주는 그 칸의 분류(음악활동 등)를 붙이지 않고 '특별활동-이름'으로 둔다
        from collections import Counter
        for (bi, dow), lst in (raw_cells.items() if 시간표_특별활동_찾기 else []):
            cnt = Counter(re.sub(r'\s+', '', x[1]) for x in lst)
            if not cnt:
                continue
            top, n = cnt.most_common(1)[0]
            if n < 2:
                continue
            for wi, dc, hrs_ in lst:
                if re.sub(r'\s+', '', dc) != top:
                    lbl = normalize_program_label(f"특별활동-{clean_sched_text(dc)}")
                    for h_slot in hrs_:
                        hs[(h_slot, dow, wi)] = lbl
    return hs, sm, wr

def load_dual_schedules(path, m=None):
    hs_after, sm_after, wr_after, sn_after = {}, {}, {}, ""
    hs_day, sm_day, wr_day, sn_day = {}, {}, {}, ""
    rm = {}
    if not path or not os.path.exists(path):
        return hs_after, sm_after, wr_after, sn_after, hs_day, sm_day, wr_day, sn_day, rm

    try:
        wb = safe_load_wb(path, data_only=True)
        ws_a = wb[find_month_sheet(wb.sheetnames, m, 'after')] if (m and find_month_sheet(wb.sheetnames, m, 'after')) else None
        if not ws_a:
            for s in wb.sheetnames:
                if any(k in s for k in ('시간표', 'Sheet2', '일정', '프로그램')) and '주간' not in s:
                    ws_a = wb[s]
                    break
        if not ws_a and wb.sheetnames:
            ws_a = wb.worksheets[0]

        if ws_a:
            sn_after = ws_a.title
            hs_after, sm_after, wr_after = parse_single_schedule_ws(ws_a, is_weekly=False)

        ws_d_name = find_month_sheet(wb.sheetnames, m, 'day') if m else None
        if ws_d_name:
            ws_d = wb[ws_d_name]
            sn_day = ws_d.title
            hs_day, sm_day, wr_day = parse_single_schedule_ws(ws_d, is_weekly=True)

        rs = [wb[s] for s in wb.sheetnames if '요구사항' in s]
        if rs:
            for r in range(2, rs[0].max_row + 1):
                dv, rt = str(rs[0].cell(r, 1).value or '').strip(), str(rs[0].cell(r, 4).value or '').strip()
                if dv and rt and rt not in ('nan', 'None'):
                    rm.setdefault(dv, []).append(rt)
    except Exception as e:
        print(f"시간표 로드 경고: {e}")

    return hs_after, sm_after, wr_after, sn_after, hs_day, sm_day, wr_day, sn_day, rm

thin_s = Side(style='thin', color='000000')
grid_bd = Border(left=thin_s, right=thin_s, top=thin_s, bottom=thin_s)
FILLERS = ["지역사회탐방-어린이대공원", "자율활동-퍼즐", "자율활동-보드게임", "자율활동-문제집"]

def is_true_ext_outing(lbl):
    """진짜 평일 외부활동(나들이·박물관·눈썰매장 등) 판별. 외부강사/협/협력/볼링/체력단련(외부)/실내/지역사회탐방 제외."""
    if not lbl:
        return False
    if any(k in lbl for k in ('송영', '안전교육', '외부강사', '전문강사', '강사', '(협)', '(협력)', '협력', '볼링', '체력단련(외부)', '지역사회탐방', '자율활동', '(실내)')):
        return False
    return lbl.startswith(('외부활동', '외부체험', '체험활동(외부)')) or bool(re.search(r'\(외부\)', lbl))

def is_fixed_prog(lbl):
    """연장하지 않고 고정해야 하는 프로그램(송영·안전교육·외부/전문강사·협력·볼링·동물매개·특수음악·자율·단순매장)."""
    if not lbl:
        return True
    fixed_kws = ('특별활동', '송영', '안전교육', '(협)', '(협력)', '협력', '볼링', '외부강사', '전문강사', '강사', '동물매개', '개인맞춤', '피아노', '난타', '합창', '음악감각', '자율활동')
    if any(k in lbl for k in fixed_kws):
        return True
    if any(lbl == f"지역사회탐방-{s}" for s in ('마트', '다이소', '편의점', '어린이대공원')):
        return True
    return False

def is_ext_like_indoor_avoid(lbl):
    """연장 후보 중 실내 정규프로그램보다 후순위로 둘 장보기·지역사회탐방 계열."""
    return any(k in str(lbl) for k in ('장보기', '지역사회탐방', '알뜰쇼핑'))

def build_acts_meta(d, dow, s_hr, tot_h, hs_after, sm_after, wr_after, hs_day, wr_day, staff="", ch_name="", st_ov=None, sat_ov=None, child_ov=None, sat_child_ov=None):
    """시간표·영수증·기본필러 출처 메타데이터를 유지한 채 활동 구간 리스트 생성."""
    use_day = is_daytime_slot(s_hr) and bool(hs_day)
    hs = hs_day if use_day else hs_after
    wr = wr_day if use_day else wr_after
    wi = get_week_idx_from_day(d, wr)

    if dow == '토':
        et = (sat_child_ov or {}).get((d, ch_name)) or (sat_ov or {}).get(d) or norm_sat_title(sm_after.get(wi, '주말 체험활동'))
        return [{'s': float(s_hr), 'e': float(s_hr + tot_h), 'lbl': f"외부활동-{et}", 'is_filler': False, 'is_song': False, 'from_rcpt': False, 'use_day': use_day, 'wi': wi}]

    m15 = hs.get((15, dow, wi)) if (not use_day and s_hr >= 16.0) else None
    if m15 and is_fixed_prog(norm_weekday_act(m15, d)):
        m15 = None   # ★ 고침: 외부강사·협력 같은 고정 수업은 시간을 옮겨 쓰지 않음
    seed = sum(ord(c) for c in str(staff))
    out, curr, rem = [], float(s_hr), float(tot_h)
    _g2 = 0
    while rem > 0 and _g2 < 48:
        _g2 += 1
        hi = int(curr)
        step = min(rem, (hi + 1.0) - curr)
        if step <= 0:
            break
        lookup_hi = 15 if (not use_day and hi == 14) else hi
        is_filler, from_rcpt = False, False
        if child_ov and (d, hi, ch_name) in child_ov:
            an = norm_weekday_act(child_ov[(d, hi, ch_name)], d, seed)
            from_rcpt = True
        elif child_ov and (d, lookup_hi, ch_name) in child_ov:
            an = norm_weekday_act(child_ov[(d, lookup_hi, ch_name)], d, seed)
            from_rcpt = True
        elif st_ov and (d, hi, staff) in st_ov:
            an = norm_weekday_act(st_ov[(d, hi, staff)], d, seed)
            from_rcpt = True
        elif st_ov and (d, lookup_hi, staff) in st_ov:
            an = norm_weekday_act(st_ov[(d, lookup_hi, staff)], d, seed)
            from_rcpt = True
        elif hs.get((lookup_hi, dow, wi)):
            an = norm_weekday_act(hs.get((lookup_hi, dow, wi)), d, seed)
        elif lookup_hi == 17 and m15:
            an = norm_weekday_act(m15, d, seed)
        else:
            an = FILLERS[(d + seed + hi) % len(FILLERS)]
            is_filler = True
        out.append({'s': round(curr, 4), 'e': round(curr + step, 4), 'lbl': an, 'is_filler': is_filler, 'is_song': False, 'from_rcpt': from_rcpt, 'use_day': use_day, 'wi': wi})
        curr, rem = round(curr + step, 2), round(rem - step, 2)
    return out

def refine_weekday_segs(segs, dow, d, hs_after, wr_after, hs_day, wr_day, staff="", max_extra_per_prog=2.0):
    """
    ★ v5 평일 활동 병합 규칙 (안전교육 슬라이싱 전, 송영 제외 구간에 적용):
      1) 평일에 진짜 외부활동(외부활동/외부체험/체험활동(외부)/(외부))이 있으면
         그 날의 빈(필러) 시간을 모두 가장 가까운 외부활동으로 통째로 합침.
         (단, 볼링·외부강사·별도 정규 프로그램·영수증 지정 활동은 보호)
      2) 평일 외부활동이 없을 때 1시간씩 쪼개지는 자율활동/어린이대공원 필러 대신,
         그 날의 정규 프로그램(고정 강사·협·볼링 제외)을 종목당 최대 +2시간까지 먼저 연장하고
         연속 구간을 깔끔하게 묶어 자율활동 비중을 최소화.
         실내 정규프로그램을 장보기/지역사회탐방보다 우선 연장하며, 불가피한 잔여 자율활동도 1개 연속 블록으로 병합.
    """
    if dow == '토' or not segs:
        return segs

    songs = [dict(x) for x in segs if x['is_song']]
    progs = sorted([dict(x) for x in segs if not x['is_song']], key=lambda x: (x['s'], x['e']))
    if not progs:
        return segs

    # 규칙 1: 평일 외부활동 통짜 통합
    ext_segs = [x for x in progs if not x['is_filler'] and is_true_ext_outing(x['lbl'])]
    if ext_segs:
        for x in progs:
            if x['is_filler']:
                nearest = min(ext_segs, key=lambda es: min(abs(es['e'] - x['s']), abs(x['e'] - es['s'])))
                x['lbl'] = nearest['lbl']
                x['is_filler'] = False
        return sorted(songs + progs, key=lambda x: (x['s'], x['e']))

    # 규칙 2: 정규 프로그램 연장 & 자율활동 최소화
    if not any(x['is_filler'] for x in progs):
        return sorted(songs + progs, key=lambda x: (x['s'], x['e']))

    ext_pool = []
    for x in progs:
        if not x['is_filler'] and not x['from_rcpt'] and not is_fixed_prog(x['lbl']):
            if x['lbl'] not in ext_pool:
                ext_pool.append(x['lbl'])

    # 지각 등원(예: 17:00~19:00)으로 후보가 0~1개뿐이면 당일 시간표의 다른 연장가능 정규프로그램도 후보에 보강
    ref = progs[0]
    use_day = ref['use_day']
    hs = hs_day if use_day else hs_after
    wr = wr_day if use_day else wr_after
    wi = get_week_idx_from_day(d, wr)
    hrs_check = (9, 13) if use_day else (15, 16)
    seed = sum(ord(c) for c in str(staff))
    if len(ext_pool) < 2:
        for hh in hrs_check:
            raw = hs.get((hh, dow, wi))
            if raw:
                an = norm_weekday_act(raw, d, seed)
                if not is_fixed_prog(an) and an not in ext_pool:
                    # 당일 시간표에서 본인 체류 이전/직후 정규프로그램을 추가 (예: 금 17~19 등원 -> 과학+디지털 모두 배정)
                    if (not ext_pool) or (not use_day and ref['s'] >= 16.5):
                        ext_pool.append(an)

    extra_used = {lbl: 0.0 for lbl in ext_pool}

    def is_anchor(x):
        return (not x['is_filler']) and (x['from_rcpt'] or is_fixed_prog(x['lbl']))

    runs, cur_run = [], []
    for x in progs:
        if is_anchor(x):
            if cur_run:
                runs.append(('flex', cur_run))
                cur_run = []
            runs.append(('anchor', [x]))
        else:
            if cur_run and abs(x['s'] - cur_run[-1]['e']) > 1e-6:
                runs.append(('flex', cur_run))
                cur_run = []
            cur_run.append(x)
    if cur_run:
        runs.append(('flex', cur_run))

    fallback_lbl = ["자율활동-보드게임", "자율활동-퍼즐", "자율활동-문제집"][(d + seed) % 3]

    out_progs = []
    for rtype, ritems in runs:
        if rtype == 'anchor' or not any(x['is_filler'] for x in ritems):
            out_progs.extend(ritems)
            continue

        run_ext = []
        for x in ritems:
            if not x['is_filler'] and x['lbl'] in ext_pool and x['lbl'] not in run_ext:
                run_ext.append(x['lbl'])
        cand_order = list(run_ext)
        for lbl in ext_pool:
            if lbl not in cand_order:
                cand_order.append(lbl)

        run_prog_dur = {}
        for x in ritems:
            if not x['is_filler']:
                run_prog_dur[x['lbl']] = round(run_prog_dur.get(x['lbl'], 0.0) + (x['e'] - x['s']), 2)
        rem_filler = round(sum(x['e'] - x['s'] for x in ritems if x['is_filler']), 2)

        # 지각 등원(run에 1개만 있고 ext_pool에 다른 정규가 있는 경우): 먼저 신규 정규프로그램에 기본 1h씩 배정
        add_dur = {lbl: 0.0 for lbl in cand_order}
        for lbl in cand_order:
            if rem_filler <= 1e-6:
                break
            if lbl not in run_ext and run_prog_dur.get(lbl, 0.0) == 0.0:
                take = round(min(1.0, rem_filler), 2)
                add_dur[lbl] = round(add_dur[lbl] + take, 2)
                rem_filler = round(rem_filler - take, 2)

        # 잔여 필러를 실내 정규프로그램 우선으로 라운드 로빈 연장 (종목당 추가 최대 +2h)
        _guard = 0
        while rem_filler > 1e-6 and cand_order and _guard < 40:
            _guard += 1
            elig = [lbl for lbl in cand_order if (max_extra_per_prog is None or extra_used[lbl] < max_extra_per_prog - 1e-6)]
            if not elig:
                break
            indoor_elig = [lbl for lbl in elig if not is_ext_like_indoor_avoid(lbl)]
            # 실내 종목이 +1h 이내 여유가 있으면 실내 우선, 그 외 전체에서 가장 덜 늘린 종목 선택
            pool_pick = indoor_elig if (indoor_elig and any(extra_used[l] < 1.0 - 1e-6 for l in indoor_elig)) else (
                indoor_elig if (indoor_elig and min(extra_used[l] for l in indoor_elig) <= min(extra_used[l] for l in elig) + 1.0 - 1e-6) else elig
            )
            pick = min(pool_pick, key=lambda l: (round(extra_used[l], 2), cand_order.index(l)))
            cap_left = 99.0 if max_extra_per_prog is None else (max_extra_per_prog - extra_used[pick])
            take = round(min(1.0, rem_filler, cap_left), 2)
            add_dur[pick] = round(add_dur[pick] + take, 2)
            extra_used[pick] = round(extra_used[pick] + take, 2)
            rem_filler = round(rem_filler - take, 2)

        ordered_blocks, seen = [], set()
        for lbl in run_ext:
            d_tot = round(run_prog_dur.get(lbl, 0.0) + add_dur.get(lbl, 0.0), 2)
            if d_tot > 0:
                ordered_blocks.append((lbl, d_tot))
                seen.add(lbl)
        for lbl in cand_order:
            if lbl not in seen and add_dur.get(lbl, 0.0) > 0:
                ordered_blocks.append((lbl, round(add_dur[lbl], 2)))
                seen.add(lbl)
        if rem_filler > 1e-6:
            ordered_blocks.append((fallback_lbl, round(rem_filler, 2)))

        t_cur = ritems[0]['s']
        for lbl, d_tot in ordered_blocks:
            out_progs.append({
                's': round(t_cur, 4), 'e': round(t_cur + d_tot, 4), 'lbl': lbl,
                'is_filler': (lbl == fallback_lbl and rem_filler > 1e-6),
                'is_song': False, 'from_rcpt': False,
                'use_day': ritems[0]['use_day'], 'wi': ritems[0]['wi'],
            })
            t_cur = round(t_cur + d_tot, 2)

    return sorted(songs + out_progs, key=lambda x: (x['s'], x['e']))

def build_acts(d, dow, s_hr, tot_h, hs_after, sm_after, wr_after, hs_day, wr_day, staff="", ch_name="", st_ov=None, sat_ov=None, child_ov=None, sat_child_ov=None):
    segs = build_acts_meta(d, dow, s_hr, tot_h, hs_after, sm_after, wr_after, hs_day, wr_day, staff, ch_name, st_ov, sat_ov, child_ov, sat_child_ov)
    segs = refine_weekday_segs(segs, dow, d, hs_after, wr_after, hs_day, wr_day, staff=staff)
    return [f"{fmt_hr(x['s'])}~{fmt_hr(x['e'])} {x['lbl']}" for x in segs]

def merge_acts(acts):
    if not acts:
        return []
    def sort_key(a):
        mm = re.match(r'^(\d{1,2}):(\d{2})~', str(a).strip())
        return (int(mm.group(1)) * 60 + int(mm.group(2))) if mm else 9999
    acts = sorted(acts, key=sort_key)
    m0 = re.match(r'(\d{1,2}:\d{2})~(\d{1,2}:\d{2})\s+(.*)', acts[0])
    if not m0:
        return acts
    cs, ce, cd = m0.groups()
    cd = strip_session_number(cd)
    res = []
    for a in acts[1:]:
        m = re.match(r'(\d{1,2}:\d{2})~(\d{1,2}:\d{2})\s+(.*)', a)
        if not m:
            res.append(f"{cs}~{ce} {cd}")
            cs, ce, cd = "", "", strip_session_number(a)
            continue
        s, e, d = m.groups()
        d_clean = strip_session_number(d)
        if d_clean.strip() == cd.strip() and s == ce:
            ce = e
        else:
            res.append(f"{cs}~{ce} {cd}")
            cs, ce, cd = s, e, d_clean
    res.append(f"{cs}~{ce} {cd}" if cs and ce else cd)
    return res

def calc_wrapped_lines(text, max_visual_width=36):
    if not text:
        return 1
    total = 0
    for para in str(text).split('\n'):
        vw = sum(2 if ord(ch) > 127 else 1 for ch in para)
        total += max(1, math.ceil(vw / float(max_visual_width)))
    return total

def generate_month_record_plan_wb(wb_tpl, m, yr, base_svc, base_hrs, children):
    ws_t = wb_tpl.worksheets[1] if len(wb_tpl.worksheets) >= 2 else wb_tpl.active
    wb_o = openpyxl.Workbook()
    wb_o.remove(wb_o.active)

    h_cnt, sr0 = 9, 10
    cw = {'A': 6, 'B': 7, 'C': 12, 'D': 16, 'E': 16, 'F': 16, 'G': 16, 'H': 16, 'I': 16, 'J': 16, 'K': 16, 'L': 8, 'M': 8, 'N': 8, 'O': 8}
    s_rich = CellRichText(
        TextBlock(InlineFont(rFont="맑은 고딕", sz=13, b=True), "송영서비스 "),
        TextBlock(InlineFont(rFont="맑은 고딕", sz=11, b=False), "(월 급여시간의 최대 20%)"),
    )

    for cd in children:
        for is_plan in (True, False):
            ws = wb_o.create_sheet(title=f"{cd['name']}_{'계획서' if is_plan else '기록지'}")

            def sset(co, val):
                try:
                    ws[co] = val
                except AttributeError:
                    for rng in ws.merged_cells.ranges:
                        if co in rng:
                            ws.cell(rng.min_row, rng.min_col).value = val
                            break

            ws.page_setup.orientation = ws.ORIENTATION_PORTRAIT
            ws.page_setup.paperSize = ws.PAPERSIZE_A4
            ws.sheet_properties.pageSetUpPr.fitToPage = True
            ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
            ws.page_margins.left = 0.25
            ws.page_margins.right = 0.25
            ws.page_margins.top = 0.35
            ws.page_margins.bottom = 0.35
            ws.page_margins.header = 0.15
            ws.page_margins.footer = 0.15
            ws.print_options.horizontalCentered = True

            for col, w in cw.items():
                ws.column_dimensions[col].width = w

            for r in range(1, h_cnt + 1):
                ws.row_dimensions[r].height = ws_t.row_dimensions[r].height or 30.0
                for c in range(1, 16):
                    sc = ws_t.cell(r, c)
                    dc = ws.cell(r, c, value=sc.value)
                    if sc.has_style:
                        dc.font = copy(sc.font)
                        dc.border = copy(sc.border)
                        dc.fill = copy(sc.fill)
                        dc.number_format = sc.number_format
                        dc.alignment = copy(sc.alignment)

            for rng in ws_t.merged_cells.ranges:
                if rng.max_row <= h_cnt:
                    ws.merge_cells(str(rng))

            sum_r = sr0 + len(cd['records'])
            dv_dt = cd['plan_date_obj'] if is_plan else cd['rec_date_obj']
            dv = date_str_fmt(dv_dt)
            subs = ", ".join(sorted({s for r in cd['records'] for s in (r.get('all_staff') or [r['staff']]) if s and s != cd['primary_staff']}))

            sset("A1", f"{base_svc} ( {m} )월   {'■' if is_plan else '□'}활동계획서   {'□' if is_plan else '■'}활동기록지")
            sset("D2", cd['primary_staff'])
            sset("J2", dv)
            sset("D3", cd['name'])
            sset("L3", f"{base_hrs}시간")
            sset("D4", "(제공인력)")
            sset("E4", cd['primary_staff'])
            sset("F4", "(대체인력)")
            sset("G4", subs)
            sset("D5", f"■ 월 {base_hrs}시간")
            sset("D6", f"월 (  {cd['act_hours']:g}  )시간")
            sset("D7", "")
            sset("H7", s_rich)

            for rr_i, cl_l in ((4, 'L'), (5, 'M'), (6, 'N'), (7, 'O')):
                sset(f"J{rr_i}", f"=({cl_l}{sum_r})")
                sset(f"L{rr_i}", f"=$J${rr_i}/{base_hrs}")
                ws[f"L{rr_i}"].number_format = "0.0%"

            sset("J8", "=SUM(J4:K7)")
            sset("L8", "=SUM(L4:L7)")
            ws["J8"].font = Font(name="맑은 고딕", size=13, bold=True)
            ws["L8"].font = Font(name="맑은 고딕", size=13, bold=True)
            ws["L8"].number_format = "0.0%"

            li = len(cd['records']) - 1
            rq = (f"요구사항: {cd['req_txt']}" if cd['req_txt'] else "요구사항:") if not is_plan else ""

            for idx, rec in enumerate(cd['records']):
                rn = sr0 + idx
                act_s = "\n".join(rec['acts']) if rec['acts'] else ""
                # ★ 계획서에는 개별특이사항·소급사유·요구사항 미기재 (활동기록지에만 기재)
                if is_plan:
                    ns = ""
                else:
                    ns = rec['note'] or ""
                    if idx == li and rq:
                        ns = f"{ns}\n{rq}" if ns else rq

                lc_act = calc_wrapped_lines(act_s, max_visual_width=36) if act_s else 1
                lc_note = calc_wrapped_lines(ns, max_visual_width=24) if ns else 1
                ws.row_dimensions[rn].height = max(max(lc_act, lc_note) * 20.5 + 12.0, 44.0)

                for mr in (f"D{rn}:F{rn}", f"G{rn}:I{rn}", f"J{rn}:K{rn}"):
                    ws.merge_cells(mr)
                ws[f"A{rn}"], ws[f"B{rn}"], ws[f"C{rn}"] = rec['day'], rec['dow'], rec['staff']
                ws[f"D{rn}"], ws[f"G{rn}"], ws[f"J{rn}"] = act_s, ("" if is_plan else act_s), ("" if is_plan else ns)
                ws[f"L{rn}"], ws[f"M{rn}"], ws[f"N{rn}"], ws[f"O{rn}"] = fmt_h(rec['in_h']), fmt_h(rec['ext_h']), fmt_h(rec['coop_h']), fmt_h(rec['song_h'])

                for c in range(1, 16):
                    cl = ws.cell(rn, c)
                    cl.font = Font(name="맑은 고딕", size=12.5)
                    cl.border = grid_bd
                    cl.alignment = Alignment(horizontal="left" if 4 <= c <= 9 else "center", vertical="center", wrap_text=(4 <= c <= 11))

            ws.row_dimensions[sum_r].height = 28.0
            ws.merge_cells(f"A{sum_r}:K{sum_r}")
            sset(f"A{sum_r}", "합계")
            for cl_l in ('L', 'M', 'N', 'O'):
                sset(f"{cl_l}{sum_r}", f"=SUM({cl_l}{sr0}:{cl_l}{sum_r-1})")
            for c in range(1, 16):
                cl = ws.cell(sum_r, c)
                cl.font = Font(name="맑은 고딕", size=13, bold=True)
                cl.border = grid_bd
                cl.alignment = Alignment(horizontal="center", vertical="center")

            foots = [
                (26.0, "※  협력기관  이용  프로그램은  구분이  가능하도록  프로그램 옆에 (협) 표시를 해야 합니다.", "left", 11, False),
                (26.0, "※  활동계획 변경 시 특이사항 란에 기재해야 합니다. (이용자 불참, 제공인력 변경, 프로그램 변경 등)", "left", 11, False),
                (30.0, "제공기관으로부터 월별 활동계획을 안내받았으며, 그에 따라 활동이 진행되었음을 확인합니다.", "center", 12, True),
                (28.0, f"{dv_dt.year}년    {dv_dt.month}월    {dv_dt.day}일      ", "right", 11.5, False),
                (30.0, "제공기관 명      재활상담복지센터", "right", 11.5, False),
                (28.0, f"이용자(혹은 보호자)명    {cd['name']}", "right", 11.5, False),
                (18.0, "210㎜ × 297㎜[백상지 80g/㎡(재활용품)]", "right", 8.5, False),
            ]
            for fi, (hp, tx, al, fz, ib) in enumerate(foots, 1):
                fn = sum_r + fi
                if tx.startswith("제공기관 명"):
                    _직인_넣기(ws, fn)
                ws.row_dimensions[fn].height = hp
                도장칸 = tx.startswith(("제공기관 명", "이용자(혹은"))
                if 도장칸:
                    # '(인)'은 늘 N~O 칸 가운데에 따로 둬요 → 이름 길이와 상관없이 직인 자리가 항상 같아요
                    ws.merge_cells(f"A{fn}:M{fn}")
                    ws.merge_cells(f"N{fn}:O{fn}")
                    sset(f"A{fn}", tx + "  ")
                    sset(f"N{fn}", "(인)")
                else:
                    ws.merge_cells(f"A{fn}:O{fn}")
                    sset(f"A{fn}", tx)
                for c in range(1, 16):
                    ws.cell(fn, c).alignment = Alignment(horizontal=("center" if 도장칸 and c >= 14 else al), vertical="center")
                    ws.cell(fn, c).font = Font(name="맑은 고딕", size=fz, bold=ib)

    return wb_o


# ==================== 직인 (제공기관 명 (인) 자리에 늘 들어가는 도장 그림) ====================
_직인_B64 = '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'  # 센터 직인 그림(png/jpg)을 base64로. 비어 있으면 작업 폴더의 '직인.png'(또는 .jpg)를 써요
직인_크기_cm = 1.6       # 기록지에 찍히는 직인 크기 (가로·세로 중 긴 쪽)
직인_가로_cm = 0.0      # '(인)' 가운데에서 오른쪽(+)/왼쪽(-)으로 얼마나 옮길지
직인_세로_cm = 0.15      # '(인)' 가운데에서 아래(+)/위(-)로 얼마나 옮길지


def _그림크기(b):
    if b[:8] == b'\x89PNG\r\n\x1a\n':
        import struct
        w, h = struct.unpack('>II', b[16:24])
        return w, h, 'png'
    wh = _jpeg크기(b)
    return (wh[0], wh[1], 'jpeg') if wh else (100, 100, 'png')


def _직인_바이트():
    if _직인_B64:
        return base64.b64decode(_직인_B64)
    for n in ('직인.png', '직인.jpg', '직인.jpeg'):
        if os.path.exists(n):
            return open(n, 'rb').read()
    return None


def _직인_넣기(ws, row):
    b = _직인_바이트()
    if not b:
        return
    from openpyxl.drawing.image import Image as _XlImage
    from openpyxl.drawing.spreadsheet_drawing import OneCellAnchor, AnchorMarker
    from openpyxl.drawing.xdr import XDRPositiveSize2D
    from openpyxl.utils.units import cm_to_EMU

    class _그림(_XlImage):
        def __init__(self, data):
            self.ref = None
            self._b = data
            self.width, self.height, self.format = _그림크기(data)

        def _data(self):
            return self._b

    img = _그림(b)
    w, h = img.width, img.height
    big = cm_to_EMU(직인_크기_cm)
    ew, eh = (big, int(big * h / w)) if w >= h else (int(big * w / h), big)
    # '(인)' 글자 위: 오른쪽 정렬 글 끝에서 조금 안쪽 (M열 근처), 세로는 그 줄 가운데
    # 직인 가운데 = '(인)' 칸(N~O)의 가운데
    def 칸폭(col):
        w = ws.column_dimensions[col].width or 8.43
        return int((w * 7 + 5) * 9525)          # 엑셀 글자폭 → EMU
    nw, ow = 칸폭('N'), 칸폭('O')
    가로 = int((nw + ow) / 2 - ew / 2 + cm_to_EMU(직인_가로_cm))
    col0 = 13
    if 가로 < 0:
        col0, 가로 = 12, 가로 + 칸폭('M')
    위줄 = (ws.row_dimensions[row - 1].height or 15) * 12700
    이줄 = (ws.row_dimensions[row].height or 15) * 12700
    off = int(위줄 + 이줄 / 2 - eh / 2 + cm_to_EMU(직인_세로_cm))
    marker = AnchorMarker(col=col0, colOff=가로, row=row - 2, rowOff=max(0, off))
    img.anchor = OneCellAnchor(_from=marker, ext=XDRPositiveSize2D(ew, eh))
    ws.add_image(img)


# ==================== 파일 알아보기 ====================
def _머리줄(ws, n=10):
    out = []
    for r in range(1, min(n, ws.max_row or 1) + 1):
        out.append([re.sub(r'[\s_/\(\)]', '', str(ws.cell(r, c).value or '')) for c in range(1, min(80, (ws.max_column or 1)) + 1)])
    return out


def _줄에_있음(row, keys):
    return any(any(k == t or k in t for k in keys) for t in row if t)


def 파일_분류(폴더='.'):
    out = dict(바우처=None, 시간표=None, 안전교육=None, 지출엑셀=[], 카드내역=[], 한글=[], 사진=[], 모름=[])
    for fn in sorted(os.listdir(폴더)):
        p = os.path.join(폴더, fn)
        low = fn.lower()
        if fn.startswith(('~$', '_')) or fn == '지점설정.txt' or os.path.isdir(p):
            continue
        if low.endswith(('.jpg', '.jpeg', '.png')):
            if os.path.splitext(os.path.basename(p))[0] == '직인':
                continue                      # 직인 그림은 영수증이 아니에요
            out['사진'].append(p); continue
        if low.endswith(('.hwpx', '.hwp')):
            out['한글'].append(p); continue
        if not low.endswith(('.xlsx', '.xlsm')):
            out['모름'].append(fn); continue
        try:
            wb = safe_load_wb(p, read_only=False, data_only=True)
        except Exception:
            out['모름'].append(fn); continue
        names = wb.sheetnames
        종류 = None
        if any('안전교육' in s for s in names):
            종류 = '안전교육'
        elif any(re.search(r'\d+월\s*\((방과후|주간)\)', s) for s in names) or any('요구사항' in s for s in names):
            종류 = '시간표'
        else:
            for ws in wb.worksheets[:14]:
                for row in _머리줄(ws):
                    if _줄에_있음(row, ('대상자명', '대상자', '수급자명')) and _줄에_있음(row, ('제공인력', '제공인력명')) and _줄에_있음(row, ('서비스', '시작시간', '시작')):
                        종류 = '바우처'
                    elif _줄에_있음(row, ('금액', '결제금액', '지출금액', '청구금액')) and _줄에_있음(row, ('프로그램명', '프로그램', '활동명')):
                        종류 = 종류 or '지출엑셀'
                    elif _줄에_있음(row, ('가맹점', '가맹점명', '이용처', '사용처', '거래내용', '적요', '내용', '거래처')) and _줄에_있음(row, ('금액', '이용금액', '승인금액', '출금', '출금액', '찾으신금액', '결제금액')):
                        종류 = 종류 or '카드내역'
                    if 종류 == '바우처':
                        break
                if 종류 == '바우처':
                    break
            if not 종류:
                for ws in wb.worksheets[:3]:
                    if any(re.search(r'\d+/\d+~\d+/\d+', str(ws.cell(r, 1).value or '')) for r in range(1, 30)):
                        종류 = '시간표'; break
        if 종류 in ('바우처', '시간표', '안전교육'):
            if out[종류] is None:
                out[종류] = p
            else:
                out['모름'].append(fn)
        elif 종류:
            out[종류].append(p)
        else:
            out['모름'].append(fn)
    return out


# ==================== 바우처 읽기 (판다스 없이) ====================
def _컬럼_이름(c):
    if c in ('대상자명', '대상자', '이용자명', '이용자', '수급자명', '수급자', '아동명', '성명', '이름'): return '대상자명'
    if c in ('제공인력명', '제공인력', '담당인력', '제공자명', '제공자', '인력명', '교사명', '선생님'): return '제공인력명'
    if c in ('서비스유형', '서비스구분', '서비스명', '사업유형', '결제유형', '바우처유형', '서비스'): return '서비스유형'
    if any(k in c for k in ('시작시간', '시작일시', '결제시작', '서비스시작', '시작')): return '시작시간(월/일/분)'
    if any(k in c for k in ('종료시간', '종료일시', '결제종료', '서비스종료', '종료')): return '종료시간(월/일/분)'
    if any(k in c for k in ('제공시간합계', '제공시간', '시간합계', '서비스시간', '이용시간', '서비스제공시간', '총제공시간', '결제시간', '인정시간')): return '서비스 제공시간 합계'
    if any(k in c for k in ('소급사유', '소급결제사유', '소급내용', '일괄결제사유', '일괄결제', '결제사유', '예외사유', '사유', '비고', '특이사항')): return '#사유'
    if any(k in c for k in ('반납구분', '반납상태', '반납여부', '취소구분', '취소여부')): return '반납구분'
    if any(k in c for k in ('결제구분', '결제형태', '결제방식', '승인구분')): return '결제구분'
    if c in ('순번', '번호', 'No', 'NO', 'no', '일련번호'): return '순번'
    return None


def 바우처_읽기(path, m):
    """그달 시트를 읽어 v7의 standardize_billing_df 와 같은 모양(행 목록)으로 돌려줘요"""
    wb = safe_load_wb(path, data_only=True)
    sn = find_month_sheet(wb.sheetnames, m)
    if not sn:
        return None, False
    ws = wb[sn]
    hdr_r, cols = None, {}
    for r in range(1, min(12, ws.max_row) + 1):
        cm = {}
        for c in range(1, ws.max_column + 1):
            k = _컬럼_이름(re.sub(r'[\s_/\(\)]', '', str(ws.cell(r, c).value or '')))
            if k:
                if k == '#사유':
                    cm.setdefault(k, []).append(c)
                else:
                    cm[k] = c
        if '대상자명' in cm and ('시작시간(월/일/분)' in cm):
            hdr_r, cols = r, cm
            break
    if hdr_r is None:
        return None, False
    is_j = False
    rows = []
    for r in range(hdr_r + 1, ws.max_row + 1):
        vals = {k: ws.cell(r, c).value for k, c in cols.items() if k != '#사유'}
        if all(v in (None, '') for v in vals.values()):
            continue
        for c in range(1, ws.max_column + 1):
            if '주간활동' in str(ws.cell(r, c).value or ''):
                is_j = True
        why = []
        for c in cols.get('#사유', []):
            v = str(ws.cell(r, c).value or '').strip()
            if v and v.lower() not in ('nan', 'none', '-', '해당없음') and v not in why:
                why.append(v)
        row = {k: ('' if v is None else v) for k, v in vals.items()}
        row['일괄결제(사유)'] = '\n'.join(why)
        row.setdefault('종료시간(월/일/분)', row.get('시작시간(월/일/분)', ''))
        row.setdefault('결제구분', '정상결제')
        row.setdefault('반납구분', '')
        row['_서비스칸'] = '서비스유형' in cols
        rows.append(row)
    base_svc = '주간활동서비스' if is_j else '방과후활동서비스'
    has_rec = any(str(r.get('서비스유형', '')).strip() == '인정결제' for r in rows)
    for row in rows:
        same_t = str(row.get('시작시간(월/일/분)', '')).strip() == str(row.get('종료시간(월/일/분)', '')).strip()
        if not row['_서비스칸']:
            row['서비스유형'] = '인정결제' if (same_t or '인정' in str(row['일괄결제(사유)']) or '인정' in str(row['결제구분'])) else base_svc
        else:
            row['서비스유형'] = str(row.get('서비스유형', '')).strip()
            if not has_rec and same_t and '송영' not in row['서비스유형']:
                row['서비스유형'] = '인정결제'
        row['대상자명'] = str(row.get('대상자명', '') or '').strip()
        row['제공인력명'] = str(row.get('제공인력명', '') or '').strip()
        row['_오류새'] = ''
    return rows, is_j


def 연도_찾기(rows):
    from collections import Counter
    ys = Counter()
    for r in rows:
        v = r.get('시작시간(월/일/분)')
        if isinstance(v, (datetime.datetime, datetime.date)):
            ys[v.year] += 1
        else:
            mm = re.search(r'(202\d)[-/.]\d{1,2}[-/.]\d{1,2}', str(v))
            if mm:
                ys[int(mm.group(1))] += 1
    return ys.most_common(1)[0][0] if ys else None


def 인력_바로잡기(rows, yr, m):
    """★ 고침: 9월 2일 하드코딩 대신 설정(결제오류_인력바꾸기)으로, 연도까지 맞을 때만 바꿔요"""
    for 날, 쌍 in (결제오류_인력바꾸기 or {}).items():
        p = [int(x) for x in re.findall(r'\d+', str(날))]
        if len(p) != 3 or p[0] != yr or p[1] != m or not 쌍 or len(쌍) != 2:
            continue
        old, new = 쌍
        for r in rows:
            q = parse_dt(r['시작시간(월/일/분)'])
            if q and q[0] == m and q[1] == p[2] and old in r['제공인력명']:
                r['제공인력명'] = new
                r['_오류새'] = new
    return rows


# ==================== 지출(영수증) 모으기: 지출 엑셀 · 카드/통장 내역 · 사진 ====================
def _날짜글(v, yr):
    s = parse_excel_date(v, yr) if not _isna(v) else ''
    mm = re.match(r'^(\d{4})-(\d{2})-(\d{2})', str(s))
    return mm.group(0) if mm else ''


def _시각글(v):
    if isinstance(v, datetime.datetime):
        return v.strftime('%H:%M')
    s = parse_excel_time(v) if not _isna(v) else ''
    mm = re.search(r'(\d{1,2}):(\d{2})', str(s))
    return f"{int(mm.group(1)):02d}:{mm.group(2)}" if mm else ''


def _금액(v):
    try:
        return int(round(float(str(v).replace(',', '').replace('원', '').strip())))
    except Exception:
        return 0


def 지출엑셀_읽기(path, m, yr):
    """광진점 지출청구서 엑셀(수기) 또는 홈페이지가 만든 '지출 확인표'를 읽어요"""
    wb = safe_load_wb(path, data_only=True)
    sn = find_month_sheet(wb.sheetnames, m)
    if not sn:
        return []
    ws = wb[sn]
    hdr_r, cm = None, {}
    for r in range(1, min(10, ws.max_row) + 1):
        t = {}
        for c in range(1, ws.max_column + 1):
            cs = re.sub(r'\s+', '', str(ws.cell(r, c).value or ''))
            if cs in ('날짜', '일자', '결제일', '결제일자', '사용일', '사용일자'): t['날짜'] = c
            elif cs in ('시간', '결제시간', '사용시간'): t['시간'] = c
            elif cs in ('금액', '금액(원)', '결제금액', '출금금액', '지출금액', '청구금액'): t['금액'] = c
            elif cs in ('프로그램명', '프로그램', '내용', '항목', '활동명'): t['프로그램명'] = c
            elif cs in ('참여자', '참여이용자', '참여아동', '대상자', '참여자명'): t['참여자'] = c
            elif cs in ('가게', '가맹점', '사용처', '상호'): t['가게'] = c
            elif cs in ('빼기', '제외'): t['빼기'] = c
            elif cs in ('사진', '영수증사진', '사진파일'): t['사진'] = c
            elif cs in ('결제방법', '결제수단'): t['결제방법'] = c
        if '금액' in t and ('프로그램명' in t or '날짜' in t):
            hdr_r, cm = r, t
            break
    if hdr_r is None:
        return []
    out = []
    for r in range(hdr_r + 1, ws.max_row + 1):
        cells = [ws.cell(r, c) for c in range(1, ws.max_column + 1)]
        vals = [str(c.value).strip() for c in cells if c.value not in (None, '')]
        if not vals:
            continue
        g = lambda k: ws.cell(r, cm[k]).value if k in cm else None
        d = _날짜글(g('날짜'), yr)
        if str(g('날짜') or '').strip() in ('합계', '소계', '총계'):
            continue
        amt = _금액(g('금액'))
        raw_p = '' if _isna(g('프로그램명')) or g('프로그램명') is None else str(g('프로그램명')).strip()
        if amt == 0 and not is_animal_mediated(raw_p):
            continue
        joined = ''.join(vals).replace(' ', '')
        빼기 = bool(str(g('빼기') or '').strip()) or ('지출청구서제외' in joined)
        red = any(is_red_font_cell(c) for c in cells if c.value not in (None, ''))
        skip_rec, hwp_only = parse_row_directives(vals)
        out.append(dict(출처='지출엑셀', 날짜=d, 시간=_시각글(g('시간')), raw_t=str(g('시간') or ''), 금액=amt, 프로그램=raw_p,
                        참여자=str(g('참여자') or '').strip(), 가게=str(g('가게') or '').strip(), 사진=str(g('사진') or '').strip(),
                        결제방법=str(g('결제방법') or '').strip(),
                        빼기=빼기 or red, 기록지제외=skip_rec or hwp_only, 상태=''))
    return out


def 카드내역_읽기(path, m, yr, 점검):
    """★ 체크 법인카드/통장 내역: 가게 결제만 남기고 급여·4대보험·이체 같은 출금은 빼요"""
    wb = safe_load_wb(path, data_only=True)
    out = []
    for ws in wb.worksheets:
        hdr_r, cm = None, {}
        for r in range(1, min(15, ws.max_row) + 1):
            t = {}
            for c in range(1, ws.max_column + 1):
                cs = re.sub(r'[\s_/\(\)]', '', str(ws.cell(r, c).value or ''))
                if not cs:
                    continue
                if any(k in cs for k in ('이용일시', '거래일시', '승인일시', '결제일시')): t['일시'] = c
                elif any(k == cs or cs.startswith(k) for k in ('이용일', '거래일', '승인일', '결제일', '사용일', '일자', '날짜', '거래일자', '이용일자', '승인일자')): t.setdefault('날짜', c)
                elif cs in ('시간', '이용시간', '거래시간', '승인시간', '결제시간'): t['시간'] = c
                elif any(k in cs for k in ('가맹점', '이용처', '사용처', '거래처', '상호')): t['가게'] = c
                elif cs in ('적요', '내용', '거래내용', '기재내용', '메모', '받는분', '거래점'): t.setdefault('내용', c)
                elif any(k in cs for k in ('입금', '맡기신')): t['입금'] = c
                elif any(k in cs for k in ('출금', '찾으신', '이용금액', '승인금액', '결제금액', '금액')) and '잔액' not in cs and '취소' not in cs: t.setdefault('금액', c)
                elif '취소' in cs or '승인구분' in cs or '상태' in cs: t['상태'] = c
            if ('날짜' in t or '일시' in t) and '금액' in t and ('가게' in t or '내용' in t):
                hdr_r, cm = r, t
                break
        if hdr_r is None:
            continue
        뺀 = 0
        for r in range(hdr_r + 1, ws.max_row + 1):
            g = lambda k: ws.cell(r, cm[k]).value if k in cm else None
            v일 = g('일시') if '일시' in cm else g('날짜')
            d = _날짜글(v일, yr)
            if not d:
                continue
            p = [int(x) for x in d.split('-')]
            if p[1] != m:
                continue
            amt = _금액(g('금액'))
            if amt <= 0:
                continue
            if '입금' in cm and _금액(g('입금')) > 0 and amt <= 0:
                continue
            가게 = str(g('가게') or '').strip()
            내용 = str(g('내용') or '').strip()
            상태 = str(g('상태') or '').strip()
            글 = f'{가게} {내용} {상태}'
            if '취소' in 상태 or any(k in 글 for k in 카드내역_뺄_글자):
                뺀 += 1
                continue
            시 = _시각글(v일) if '일시' in cm else _시각글(g('시간'))
            out.append(dict(출처='카드', 날짜=d, 시간=시, raw_t=시, 금액=amt, 프로그램='', 참여자='', 가게=가게 or 내용, 사진='',
                            결제방법='계좌이체' if ('이체' in 글) else '카드결제', 빼기=False, 기록지제외=False, 상태=''))
        if 뺀:
            점검.append(('(지출)', None, f'카드/통장 내역 "{os.path.basename(path)}"에서 급여·보험·이체 같은 줄 {뺀}건은 지출로 보지 않았어요 (카드내역_뺄_글자 설정)'))
    return out


def _jpeg크기(b):
    try:
        if b[:8] == b'\x89PNG\r\n\x1a\n':
            import struct
            return struct.unpack('>II', b[16:24])
        i = 2
        while i < len(b):
            if b[i] != 0xFF:
                i += 1; continue
            mk = b[i + 1]
            if mk in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
                h = (b[i + 5] << 8) | b[i + 6]; w = (b[i + 7] << 8) | b[i + 8]
                return w, h
            if mk in (0xD8, 0x01) or 0xD0 <= mk <= 0xD7:
                i += 2; continue
            i += 2 + ((b[i + 2] << 8) | b[i + 3])
    except Exception:
        pass
    return 0, 0


def _숫자정리(s):
    s = re.sub(r'(\d[,.]?\s?)([Oo]{1,3})(?![A-Za-z])', lambda m_: m_.group(1) + '0' * len(m_.group(2)), s)
    s = re.sub(r'(?<=\d)[Oo]', '0', s)
    return s


def _금액들(줄):
    """'34, 5002]' 처럼 뒤에 글자가 붙어도 앞의 34,500 을 읽어요. 쉼표 없는 숫자는 3~6자리만"""
    out = []
    for mm in re.finditer(r'(?<![\d])(\d{1,3}(?:\s?[,.]\s?\d{3})+)|(?<![\d,.])(\d{3,6})(?![\d])', 줄):
        v = int(re.sub(r'[\s,.]', '', mm.group(1) or mm.group(2)))
        if 100 <= v <= 5000000:
            out.append(v)
    return out


_합계말 = r'총\s*합\s*계|판\s*매\s*합\s*계|결\s*제\s*금|승\s*인\s*금|정\s*산\s*금\s*액|총\s*결\s*제|받\s*을\s*금\s*액|청\s*구\s*금\s*액|주\s*차\s*요\s*금|합\s*계|총\s*액|간\s*편\s*결\s*제'
_번호말 = r'카\s*드\s*번|번\s*호|승\s*인\s*번|No|NO|사업자|전화|TEL|Tel|일련|가맹점\s*번|CAT|TID'


def _사진_정보(path, ocr, yr, m):
    """영수증 사진 글자에서 날짜·시간·금액·가게를 뽑아요. 금액은 '합계' 줄과 '공급가+부가세'로 맞춰 봐요"""
    fn = os.path.basename(path)
    st = os.path.splitext(fn)[0]
    글 = _숫자정리(ocr or '')
    줄들 = [re.sub(r'[ \t]+', ' ', x).strip() for x in 글.splitlines() if x.strip()]
    info = dict(경로=path, 이름=fn, 날짜='', 시간='', 금액=0, 금액확실=False, 가게='', 종류='', 글=글)
    # 날짜·시간
    후보 = []
    for i, 줄 in enumerate(줄들 + [st]):
        for mm in re.finditer(r'(?<!\d)(20\d{2}|\d{2})\s*[-/.년~]\s*(1[0-2]|0?[1-9])\s*[-/.월~]\s*(3[01]|[12]\d|0?[1-9])(?!\d)', 줄):
            y = int(mm.group(1)); y = y + 2000 if y < 100 else y
            if abs(y - yr) > 1:
                continue          # 2006 처럼 잘못 읽은 해는 버려요
            try:
                d = datetime.date(y, int(mm.group(2)), int(mm.group(3)))
            except Exception:
                continue
            tm = re.search(r'(?<!\d)([01]?\d|2[0-3])\s*[:：]\s*([0-5]\d)', 줄[mm.end():])
            가중 = -1 if re.search(r'입\s*차', 줄) else (3 if re.search(r'거\s*래|승\s*인|일\s*시|발\s*행|날\s*짜|출\s*차', 줄) else 1)
            후보.append((가중 + (2 if (d.year == yr and d.month == m) else 0), d, f'{int(tm.group(1)):02d}:{tm.group(2)}' if tm else ''))
        for mm in re.finditer(r'(?<!\d)(20\d{2})[\s|:\'’]+(1[0-2]|0?[1-9])[\s|:\'’ㅣ]+(3[01]|[12]\d|0?[1-9])(?![\d,.])', 줄):
            try:
                d = datetime.date(int(mm.group(1)), int(mm.group(2)), int(mm.group(3)))
                if abs(d.year - yr) <= 1:
                    후보.append((2 + (2 if (d.year == yr and d.month == m) else 0), d, ''))
            except Exception:
                pass
        for mm in re.finditer(r'(?<!\d)(20\d{2})(1[0-2]|0[1-9])(3[01]|[12]\d|0[1-9])[_\-\s]?(?:([01]\d|2[0-3])([0-5]\d))?', 줄):
            try:
                d = datetime.date(int(mm.group(1)), int(mm.group(2)), int(mm.group(3)))
                if abs(d.year - yr) <= 1:
                    후보.append((1, d, f'{mm.group(4)}:{mm.group(5)}' if mm.group(4) else ''))
            except Exception:
                pass
    if 후보:
        후보.sort(key=lambda x: (-x[0], 0 if x[2] else 1))
        info['날짜'] = 후보[0][1].isoformat()
        info['시간'] = next((c[2] for c in 후보 if c[1] == 후보[0][1] and c[2]), '')
    # 금액: 합계 줄 + 공급가/부가세 맞춤
    점수 = {}
    for 줄 in 줄들:
        if re.search(_번호말, 줄) and not re.search(_합계말, 줄):
            continue
        줄 = re.sub(r'20\d{2}[-/.]\s?\d{1,2}[-/.]\s?\d{1,2}|\d{1,2}:\d{2}(:\d{2})?|\d{3,4}-\d{2,4}-\d{4,5}|\d{4}-\d{4}', ' ', 줄)
        vs = _금액들(줄)
        if not vs:
            continue
        if re.search(r'실\s*제\s*[총종중]|[총종중]\s*결\s*제\s*금', 줄):
            for v in vs[-1:]:
                점수[v] = 점수.get(v, 0) + 8
        elif re.search(_합계말, 줄) and not re.search(r'과\s*세\s*합\s*계|면\s*세|공\s*급|부\s*가|할\s*인|포\s*인\s*트|잔\s*액|거\s*래\s*액', 줄):
            for v in vs[-1:]:
                점수[v] = 점수.get(v, 0) + 3
        elif re.search(r'원', 줄):
            for v in vs:
                점수[v] = 점수.get(v, 0) + 1
    for k_, 줄 in enumerate(줄들[:-1]):
        if re.search(r'실\s*제\s*[총종중]', 줄) and not _금액들(줄):
            for v in _금액들(줄들[k_ + 1])[:1]:
                점수[v] = 점수.get(v, 0) + 8
    공급, 부가 = [], []
    for 줄 in 줄들:
        mm = re.search(r'부\s*가|(?<![가-힣])가\s*세', 줄)
        앞, 뒤 = (줄[:mm.start()], 줄[mm.start():]) if mm else (줄, '')
        if re.search(r'공\s*급|거\s*래\s*금|과\s*세\s*(매\s*출|합\s*계)|금\s*[액맥]\s*[:：]', 앞):
            공급 += _금액들(앞)
        if 뒤:
            부가 += _금액들(뒤)
    for a in 공급:
        for b in 부가:
            if abs(a / 10 - b) <= 2 and a + b >= 100:
                점수[a + b] = 점수.get(a + b, 0) + 5
    if 점수:
        best = sorted(점수.items(), key=lambda x: (-x[1], -x[0]))[0]
        info['금액'] = best[0]
        info['금액확실'] = best[1] >= 5
    # 가게
    for 줄 in 줄들:
        mm = re.search(r'(?:상\s*호|가\s*맹\s*점\s*명?|사\s*업\s*장\s*명|주\s*차\s*장\s*명|매\s*장\s*명)\s*[:：]?\s*(.+)', 줄)
        if mm and re.search(r'[가-힣]{2,}', mm.group(1)):
            info['가게'] = re.split(r'\s{2,}|대표|TEL|Tel|전화', mm.group(1))[0].strip(' :()'); break
    if not info['가게']:
        for 줄 in 줄들[:8]:
            t_ = re.sub(r'["“”]|\(주\)', '', 줄).strip()
            한 = len(re.findall(r'[가-힣]', t_))
            if 한 >= 2 and 한 / max(1, len(t_.replace(' ', ''))) >= 0.5 and len(t_) <= 24 and \
                    not re.search(r'매출|전표|영수증|승인|카드|거래명세|맹점|주소|사업자|대표|전화|매장|본사', t_):
                info['가게'] = t_; break
    low = 글.lower()
    if 'coupang' in low or '쿠팡' in 글 or '거래명세' in 글:
        info['종류'] = '온라인'; info['가게'] = info['가게'] if '쿠팡' in info['가게'] else '쿠팡'
    elif re.search(r'주\s*차', 글):
        info['종류'] = '주차'
    return info


def _분차(a, b):
    if not a or not b:
        return None
    return abs((int(a[:2]) * 60 + int(a[3:5])) - (int(b[:2]) * 60 + int(b[3:5])))


def 지출_모으기(files, m, yr, ocr, 점검):
    """영수증 사진이 기본이에요. 카드 이용내역이 있으면 날짜+시간으로 맞춰 금액을 확인하고, 사진 없는 출금(급여 등)은 넣지 않아요"""
    items = []
    for p in files['지출엑셀']:
        items += 지출엑셀_읽기(p, m, yr)
    카드 = []
    for p in files['카드내역']:
        카드 += 카드내역_읽기(p, m, yr, 점검)
    사진 = [_사진_정보(p, ocr.get(os.path.basename(p), ''), yr, m) for p in files['사진']]
    for inf in 사진:
        inf['_쓴'] = False
    # 1) 지출 엑셀 줄에 사진 붙이기 (이미 사진 이름이 적혀 있으면 그대로)
    #    ★ 사진 이름만 믿지 않아요: 날짜·시간·금액·가게를 모두 맞춰 보고 가장 잘 맞는 사진을 붙여요
    _영수증_짝짓기(items, 사진)
    # 2) 카드 이용내역과 사진: 날짜가 같고 시간이 3분 안이면 같은 결제 (금액은 카드 내역을 믿어요)
    쓴카드 = set()
    for s in 사진:
        if s['_쓴']:
            continue
        cand = [(i, c) for i, c in enumerate(카드) if i not in 쓴카드 and c['날짜'] == s['날짜']]
        pick = [x for x in cand if _분차(x[1]['시간'], s['시간']) is not None and _분차(x[1]['시간'], s['시간']) <= 3]
        if not pick and s['금액']:
            pick = [x for x in cand if x[1]['금액'] == s['금액'] and (_분차(x[1]['시간'], s['시간']) is None or _분차(x[1]['시간'], s['시간']) <= 30)]
        if not pick and s['종류'] == '온라인':
            pick = [x for x in cand if re.search(r'쿠팡|coupang', x[1]['가게'], re.I)]
        if len(pick) == 1:
            i, c = pick[0]
            it = dict(c); it['사진'] = s['경로']; it['가게'] = c['가게'] or s['가게']; it['종류'] = s['종류']; it['글'] = s['글']
            if s['금액'] and s['금액'] != c['금액']:
                it['상태'] = ''      # 사진 금액을 잘못 읽어도 카드 내역 금액으로 써요
            items.append(it); 쓴카드.add(i); s['_쓴'] = True
    남온 = [s for s in 사진 if not s['_쓴'] and s['종류'] == '온라인']
    남쿠 = [(i, c) for i, c in enumerate(카드) if i not in 쓴카드 and re.search(r'쿠팡|coupang', c['가게'], re.I)]
    if 남온 and len(남온) == len(남쿠):
        for s_, (i, c) in zip(sorted(남온, key=lambda x: (x['날짜'] or '', x['이름'])), sorted(남쿠, key=lambda x: (x[1]['날짜'], x[1]['시간']))):
            it = dict(c); it.update(사진=s_['경로'], 종류='온라인', 글=s_['글'], 상태='확인필요(쿠팡 거래명세표를 순서대로 짝지었어요)')
            items.append(it); 쓴카드.add(i); s_['_쓴'] = True
    # 3) 카드 내역에 없는(또는 카드 내역을 안 올린) 사진은 사진만으로 지출을 만들어요
    #    지출 엑셀(지출 확인표)을 올렸으면 그 줄이 정답이라, 어느 줄인지 못 찾은 사진은 새 지출로 만들지 않고 점검표에 알려요
    for s in 사진:
        if s['_쓴']:
            continue
        if items and any(it['출처'] == '지출엑셀' for it in items):
            점검.append(('(지출)', s['날짜'] or None, f"사진 '{s['이름']}' 이(가) 지출 확인표의 어느 줄 영수증인지 못 찾았어요 (금액 {s['금액']:,}원으로 읽힘). 확인표의 [사진] 칸에 이 이름을 적어 주세요"))
            s['_쓴'] = True
            continue
        상태 = ''
        if not s['금액']:
            상태 = '확인필요(금액을 못 읽었어요)'
        elif not s['금액확실'] and not 카드:
            상태 = '확인필요(금액 한 번 확인)'
        if not s['날짜']:
            상태 = (상태 + ' · ' if 상태 else '확인필요(') + '날짜를 못 읽었어요' + ('' if 상태 else ')')
        if 카드 and s['날짜']:
            상태 = 상태 or '확인필요(카드 이용내역에 없는 영수증)'
        items.append(dict(출처='사진', 날짜=s['날짜'], 시간=s['시간'], raw_t=s['시간'], 금액=s['금액'], 프로그램='', 참여자='',
                          가게=s['가게'], 사진=s['경로'], 결제방법='카드결제', 빼기=False, 기록지제외=not (s['날짜'] and s['시간']),
                          상태=상태, 종류=s['종류'], 글=s['글']))
        s['_쓴'] = True
    # 4) 사진 없는 카드/통장 출금: 사진을 올렸다면 넣지 않아요 (급여·보험·개인 이름 이체 등). 강사비 받는 분은 넣어요
    for i, c in enumerate(카드):
        if i in 쓴카드:
            continue
        강사 = any(n and n in c['가게'] for n in 강사비_받는분)
        if 강사:
            c.update(프로그램=c['프로그램'] or '강사비', 결제방법='계좌이체', 기록지제외=True, 상태='강사비(계좌이체)')
        elif any(x['날짜'] for x in 사진) or (items and not 사진):
            c.update(빼기=True, 상태='사진 없는 출금이라 뺐어요 (지출이 맞으면 [빼기] 칸의 X를 지우세요)')
        elif 사진:
            c.update(상태='확인필요(영수증 사진 글자를 못 읽어서 카드 내역으로 넣었어요. 급여 같은 줄은 [빼기]에 X)')
        items.append(c)
    n빼 = sum(1 for it in items if it['빼기'] and it['출처'] == '카드')
    if n빼:
        점검.append(('(지출)', None, f'카드/통장 내역 중 영수증 사진이 없는 출금 {n빼}건은 지출내역확인서에 넣지 않았어요 (지출 확인표에 회색으로 남겨 뒀어요)'))
    for it in items:
        if it['출처'] == '지출엑셀' and not it.get('사진') and not it['빼기'] and 사진:
            it['상태'] = it['상태'] or '확인필요(이 줄의 영수증 사진을 못 찾았어요)'
    items.sort(key=lambda x: (x['날짜'] or '9999', x['시간'] or '99'))
    return items


def _날차(a, b):
    try:
        return abs((datetime.date.fromisoformat(a) - datetime.date.fromisoformat(b)).days)
    except Exception:
        return None


def _짝점수(it, s):
    """지출 줄과 영수증 사진이 같은 결제인지 점수 (None = 절대 아님)"""
    온라인 = s['종류'] == '온라인' or bool(re.search(r'쿠팡|coupang|온라인|네이버', f"{it['가게']} {it['프로그램']}", re.I))
    sc = 0
    dd = _날차(it['날짜'], s['날짜']) if it['날짜'] and s['날짜'] else None
    if dd is not None:
        if dd == 0:
            sc += 5
        elif 온라인 and dd <= 7:
            sc += 1
        elif s['금액'] and s['금액'] == it['금액'] and (dd % 30 in (0, 1, 29) or dd >= 25):
            sc -= 2          # 날짜 숫자 하나를 잘못 읽은 경우(11월→1월 등): 금액이 딱 같을 때만
        else:
            return None
    t = _분차(it['시간'], s['시간'])
    if t is not None:
        if t <= 5:
            sc += 4
        elif t <= 30:
            sc += 2
        elif t > 90:
            sc -= 1          # 사진 시간 글자는 잘못 읽히는 일이 많아서 빼지는 않아요
    if s['금액'] and it['금액']:
        if s['금액'] == it['금액']:
            sc += 5
        elif abs(s['금액'] * 1.1 - it['금액']) <= 2 or abs(s['금액'] + round(it['금액'] / 11) - it['금액']) <= 1:
            sc += 4          # 공급가(부가세 빼기 전)를 읽은 경우
        else:
            sc -= 2
    가게 = it['가게'] or it['프로그램']
    if 가게 and (s['가게'] or s['글']):
        if _같은말(가게, f"{s['가게']} {s['글'][:300]}") or (re.search(r'쿠팡|coupang', 가게, re.I) and s['종류'] == '온라인'):
            sc += 3
    if it.get('사진') and os.path.basename(str(it['사진'])) == s['이름']:
        sc += 3
    return sc


def _영수증_짝짓기(items, 사진):
    줄 = [it for it in items if not it.get('빼기')]
    for it in items:
        it['_원래사진'] = it.get('사진') or ''
        it['사진'] = ''
    for 문턱 in (8, 6):       # 먼저 확실한 짝(날짜+금액/시간), 다음에 덜 확실한 짝
        쌍 = []
        for i, it in enumerate(줄):
            if it['사진']:
                continue
            for j, s in enumerate(사진):
                if s['_쓴']:
                    continue
                sc = _짝점수(it, s)
                if sc is not None and sc >= 문턱:
                    쌍.append((sc, i, j))
        for sc, i, j in sorted(쌍, key=lambda x: -x[0]):
            it, s = 줄[i], 사진[j]
            if it['사진'] or s['_쓴']:
                continue
            # 같은 점수의 다른 후보가 있으면(금액·날짜가 똑같은 영수증 두 장) 가게까지 맞는 쪽만
            경쟁 = [x for x in 쌍 if x[0] == sc and (x[1] == i) != (x[2] == j) and not 줄[x[1]]['사진'] and not 사진[x[2]]['_쓴']]
            if 경쟁 and 문턱 == 6:
                continue
            it['사진'] = s['경로']; s['_쓴'] = True
            it['글'] = s['글']; it['종류'] = it.get('종류') or s['종류']
            if not it['가게']:
                it['가게'] = s['가게']
    # 날짜를 못 읽은 사진: 금액(또는 부가세 빼기 전 금액)이 같은 줄이 딱 하나면 그 줄
    def 금액같음(a, b):
        return a == b or abs(a * 1.1 - b) <= 2
    for s in 사진:
        if s['_쓴'] or s['날짜'] or not s['금액']:
            continue
        c = [it for it in 줄 if not it['사진'] and 금액같음(s['금액'], it['금액'])]
        if len(c) == 1:
            c[0]['사진'] = s['경로']; s['_쓴'] = True; c[0]['글'] = s['글']; c[0]['종류'] = c[0].get('종류') or s['종류']
    # 글자를 못 읽은 사진: PDF 앞뒤 쪽 영수증의 날짜·시간 사이에 있는 줄이 딱 하나면 그 줄
    def 쪽(s):
        mm = re.match(r'(.*?)[_ ](\d+)(쪽)?\.(jpe?g|png)$', s['이름'], re.I)
        return (mm.group(1), int(mm.group(2))) if mm else (None, None)
    짝 = {s['경로']: it for it in 줄 for s in 사진 if it['사진'] == s['경로']}
    for _ in range(2):
        for s in 사진:
            if s['_쓴']:
                continue
            묶음, n = 쪽(s)
            if 묶음 is None:
                continue
            같은 = sorted([(쪽(x)[1], x) for x in 사진 if 쪽(x)[0] == 묶음 and x['경로'] in 짝], key=lambda y: y[0])
            앞 = [짝[x['경로']] for k, x in 같은 if k < n][-1:]
            뒤 = [짝[x['경로']] for k, x in 같은 if k > n][:1]
            if not 앞 or not 뒤:
                continue
            lo = (앞[0]['날짜'] or '', 앞[0]['시간'] or '00:00'); hi = (뒤[0]['날짜'] or '9999', 뒤[0]['시간'] or '99:99')
            c = [it for it in 줄 if not it['사진'] and it['날짜'] and lo <= (it['날짜'], it['시간'] or '00:00') <= hi]
            if len(c) == 1:
                c[0]['사진'] = s['경로']; s['_쓴'] = True; c[0]['글'] = s['글']; c[0]['종류'] = c[0].get('종류') or s['종류']
                짝[s['경로']] = c[0]
    # 날짜만 읽힌 사진: 그날 사진을 못 찾은 줄이 딱 하나면 그 줄
    for s in 사진:
        if s['_쓴'] or not s['날짜']:
            continue
        c = [it for it in 줄 if not it['사진'] and it['날짜'] == s['날짜']]
        if len(c) == 1 and len([x for x in 사진 if not x['_쓴'] and x['날짜'] == s['날짜']]) == 1:
            c[0]['사진'] = s['경로']; s['_쓴'] = True; c[0]['글'] = s['글']; c[0]['종류'] = c[0].get('종류') or s['종류']
    # 원래 적힌 사진 이름이 있는데 아무것도 못 찾았으면 그 이름이라도 써요
    for it in 줄:
        if not it['사진'] and it['_원래사진']:
            hit = [s for s in 사진 if s['이름'] == os.path.basename(it['_원래사진']) and not s['_쓴']]
            if hit:
                it['사진'] = hit[0]['경로']; hit[0]['_쓴'] = True; it['글'] = hit[0]['글']


# ==================== 한 달 기록지 만들기 (v7 파이프라인을 옮김 + 고침) ====================
def _외부인가(lbl):
    if 외부강사는_내부 and any(k in lbl for k in ('외부강사', '전문강사')):
        return False      # ★ 고침: 센터 안 외부강사 수업은 내부
    return any(k in lbl for k in ("외부", "지역사회탐방", "장보기", "키자니아"))


def 기록지_만들기(vrows, is_j, yr, m, files, items, 점검):
    base_svc, base_hrs, kw = ('주간활동서비스', 132, '주간') if is_j else ('방과후활동서비스', 66, '방과')
    sched_path = files['시간표']
    known_names = sorted({r['대상자명'] for r in vrows})
    _, _, active_hr_kids, active_day_kids = build_voucher_activity_index(vrows, kw, m)
    h_sched_a, sat_map, wk_rng_a, s_used_a, h_sched_d, _, wk_rng_d, s_used_d, req_map = load_dual_schedules(sched_path, m)
    if not h_sched_a:
        점검.append(('(전체)', None, f'시간표에서 {m}월(방과후) 시트를 찾지 못했어요. 빈칸은 자율활동으로 채워져요'))
    entries_after = build_sched_entries(yr, m, h_sched_a, sat_map, wk_rng_a)
    entries_day = build_sched_entries(yr, m, h_sched_d, {}, wk_rng_d)
    print(f"[{m}월] 기준연도 {yr}년 | 시간표: 방과후[{s_used_a}] / 주간[{s_used_d or '없음'}]")

    hwp_month_items = []
    for hp in files['한글']:
        try:
            if hp.lower().endswith('.hwpx'):
                _, parsed = parse_hwpx_expense_file(hp, fallback_month=m)
                hwp_month_items += parsed.get(m, [])
        except Exception as e:
            점검.append(('(지출)', None, f'한글 파일 {os.path.basename(hp)} 를 읽지 못했어요: {e}'))

    # ---- 영수증 → 기록지 활동명
    excel_cands = []
    for it in items:
        if it['빼기'] or it['기록지제외'] or not it['날짜']:
            continue
        dm = re.search(r'(\d{4})-(\d{1,2})-(\d{1,2})', it['날짜'])
        tm = re.search(r'(\d{1,2}):\d{2}', it['시간'] or '')
        r_day = int(dm.group(3)) if (dm and int(dm.group(2)) == m) else None
        raw_p = it['프로그램'] or ''
        is_on = is_online_only_receipt(f"{raw_p} {it['raw_t']} {it['참여자']} {it['가게']}")
        excel_cands.append({'item': it, 'date': it['날짜'], 'time': it['시간'], 'raw_t': it['raw_t'], 'amount': it['금액'],
                            'raw_p': raw_p, 'p_ex': it['참여자'], 'receipt_day': r_day, 'receipt_hr': int(tm.group(1)) if tm else None,
                            'is_online': is_on, 'skip_record': False})
    matched_hwp = match_excel_rows_with_hwp_text(excel_cands, hwp_month_items, set(known_names), active_hr_kids, active_day_kids)
    rcpt_rows = []
    for ei, ex in enumerate(excel_cands):
        it = ex['item']
        hw = matched_hwp.get(ei)
        hw_prog = hw.get('program_name', '') if hw else ''
        hw_parts = hw.get('participants', '') if hw else ''
        if hw_prog and not it['프로그램']:
            it['프로그램'] = hw_prog
        if hw_parts and not it['참여자']:
            it['참여자'] = hw_parts
        prog_src = hw_prog or ex['raw_p']
        is_on = ex['is_online'] or is_online_only_receipt(f"{hw_prog} {ex['raw_t']}")
        it['온라인'] = is_on
        ex_st = classify_store_type(f"{prog_src} {it['가게']}")
        if not prog_src and not ex_st:
            continue          # 카드/사진만 있고 프로그램명을 모르면 기록지는 시간표대로 두고, 확인서 활동명은 기록지에서 가져와요
        prog = normalize_program_label(prog_src)
        if is_on or is_non_program_expense(prog) or is_instructor_fee(prog) or is_animal_mediated(prog):
            it['비프로그램'] = not is_on
            continue
        if ex_st:
            prog = f"지역사회탐방-{ex_st}"     # 원래 프로그램과 같게: 마트·다이소·편의점 영수증은 지역사회탐방-가게
        elif prog:
            prog, _ = resolve_broad_prog(prog, ex['date'], ex['time'], yr, m, entries_after, entries_day, wk_rng_a, wk_rng_d)
        prog = normalize_program_label(prog)
        it['기록지활동'] = prog
        pref_kids = {nm for nm in known_names if nm in (hw_parts or ex['p_ex'])}
        rcpt_rows.append({'date': ex['date'], 'time': ex['time'], 'amount': ex['amount'], 'program_name': prog,
                          'receipt_day': ex['receipt_day'], 'receipt_hr': ex['receipt_hr'], 'is_store': bool(ex_st),
                          'is_online': False, 'is_non_prog': False, 'skip_record': False, 'pref_kids': pref_kids})
    print(f"[{m}월] 영수증 {len(items)}건 중 기록지 활동명에 반영 {len(rcpt_rows)}건")
    st_ov, sat_ov, child_ov, sat_child_ov = assign_receipts_by_participants_and_staff(
        vrows, kw, yr, m, rcpt_rows, h_sched_a, h_sched_d, wk_rng_a, wk_rng_d)
    if 외부강사_수업:                     # ★ 홈페이지에서 정한 외부강사·특별활동 시간
        if any(str(c_.get('종류', '강사')) != '특별활동' for c_ in 외부강사_수업):
            for hs_ in (h_sched_a, h_sched_d):     # 강사 수업을 홈페이지에서 정했으면 시간표 엑셀의 외부강사 칸 대신 이 시간을 써요
                for k_ in [k_ for k_, v_ in hs_.items() if re.search(r'외부강사|전문강사', str(v_))]:
                    del hs_[k_]
        요일표 = ['월', '화', '수', '목', '금', '토', '일']
        n_수업 = 0
        for c_ in 외부강사_수업:
            이름 = str(c_.get('이름', '')).strip()
            if not 이름:
                continue
            if str(c_.get('종류', '강사')) == '특별활동':
                if not 이름.startswith('특별활동'):
                    이름 = f'특별활동-{이름}'
            elif '강사' not in 이름:
                이름 += '(외부강사)'
            주차_ = str(c_.get('주차', '') or '').strip()
            날들 = []
            for dd in range(1, calendar.monthrange(yr, m)[1] + 1):
                dt_ = datetime.date(yr, m, dd)
                if dd in get_korean_holidays(yr, m):
                    continue
                if c_.get('날짜'):
                    p_ = [int(x) for x in re.findall(r'\d+', str(c_['날짜']))]
                    if len(p_) >= 2 and (p_[-2], p_[-1]) == (m, dd) and (len(p_) < 3 or p_[0] == yr):
                        날들.append(dd)
                elif c_.get('요일') and 요일표[dt_.weekday()] in str(c_['요일']):
                    n번째 = (dd - 1) // 7 + 1
                    마지막 = dd + 7 > calendar.monthrange(yr, m)[1]
                    if not 주차_ or (주차_ == '마지막' and 마지막) or (주차_.isdigit() and int(주차_) == n번째):
                        날들.append(dd)
            a_, b_ = float(c_.get('시작', 0)), float(c_.get('끝', 0))
            사람만 = set(c_.get('이용자') or [])
            for dd in 날들:
                for hr in range(int(a_), int(math.ceil(b_))):
                    for kid in active_hr_kids.get((dd, hr), set()):
                        if 사람만 and kid not in 사람만:
                            continue
                        if str(c_.get('종류', '강사')) == '특별활동':
                            child_ov[(dd, hr, kid)] = 이름          # 특별활동은 그날 다른 활동보다 먼저
                        else:
                            child_ov.setdefault((dd, hr, kid), 이름)
                        n_수업 += 1
        print(f'특별활동·외부강사 수업 {len(외부강사_수업)}개를 홈페이지에서 정한 시간으로 넣었어요 ({n_수업}칸)')

    from collections import Counter
    pmap = {}
    for c in known_names:
        cnt = Counter(r['제공인력명'] for r in vrows if r['대상자명'] == c and kw in r['서비스유형'])
        pmap[c] = cnt.most_common(1)[0][0] if cnt else '제공인력'

    children = []
    safety_map = {}
    if files['안전교육']:
        safety_map, n_ = load_safety_education_excel(files['안전교육'], exp_year=yr)
        print(f"안전교육 엑셀: {n_}명·회차")
    for ci, ch_name in enumerate(known_names):
        cdf = [r for r in vrows if r['대상자명'] == ch_name]
        adf = [r for r in cdf if kw in r['서비스유형']]
        sdf = [r for r in cdf if '송영' in r['서비스유형']]
        p_st = pmap[ch_name]
        days_set, act_d, song_d = set(), {}, {}
        for row in adf:
            p = parse_dt(row['시작시간(월/일/분)'])
            if p and p[0] == m:
                days_set.add(p[1]); act_d.setdefault(p[1], []).append(row)
        for sr in sdf:
            p = parse_dt(sr['시작시간(월/일/분)'])
            if p and p[0] == m:
                days_set.add(p[1])
                sr_r = str(sr.get('일괄결제(사유)', '')).strip()
                song_d.setdefault(p[1], []).append({'h': p[2], 'mn': p[3], 'dur': _num(sr['서비스 제공시간 합계']),
                    'reason': '' if sr_r.lower() in ('nan', 'none') else sr_r, 'new': sr.get('_오류새', ''), 'staff': sr['제공인력명']})
        c_recs, dows = [], []
        for d in sorted(days_set):
            dow = get_safe_dow(yr, m, d)
            dows.append(dow)
            acts, fh, sh_total, act_hrs_total = [], 0.0, 0.0, 0.0
            orig_free_ranges = []
            st, notes = p_st, []
            all_staff = []
            day_act_rows = sorted(act_d.get(d, []), key=lambda r: (parse_dt(r.get('시작시간(월/일/분)', '')) or (99, 99, 99, 99))[2:4])
            day_song_rows = sorted(song_d.get(d, []), key=lambda x: (x['h'], x['mn']))
            if day_act_rows:
                rem_songs = list(day_song_rows)
                prev_act_end = None
                day_segs = []
                for row in day_act_rows:
                    ps, pe = parse_dt(row['시작시간(월/일/분)']), parse_dt(row.get('종료시간(월/일/분)', ''))
                    hrs = _num(row['서비스 제공시간 합계'])
                    st = str(row['제공인력명']).strip()
                    if st not in all_staff:
                        all_staff.append(st)          # ★ 고침: 하루 결제 2건의 인력이 달라도 모두 남겨요
                    if row.get('_오류새'):
                        notes.append(결제오류_문구.format(새=row['_오류새']))
                    elif st != p_st:
                        notes.append(f"제공인력 개인사정으로 인한 {st} 그룹으로 진행")
                    rr = str(row.get('일괄결제(사유)', '')).strip()
                    if rr and rr.lower() not in ('nan', 'none'):
                        notes.append(rr)
                    sh = 0.0
                    if rem_songs:
                        if len(day_act_rows) == 1:
                            sh = sum(x['dur'] for x in rem_songs)
                            for x in rem_songs:
                                if x['reason'] and x['reason'] not in notes:
                                    notes.append(x['reason'])
                            rem_songs.clear()
                        elif ps:
                            matched_s = [x for x in rem_songs if abs((x['h'] + x['mn'] / 60.0) - (ps[2] + ps[3] / 60.0)) <= 1.5]
                            if matched_s:
                                sh = sum(x['dur'] for x in matched_s)
                                for x in matched_s:
                                    if x['reason'] and x['reason'] not in notes:
                                        notes.append(x['reason'])
                                    rem_songs.remove(x)
                    shr = compute_start_hr(ps, pe, hrs, sh)
                    if prev_act_end is not None and (shr + sh) < prev_act_end:
                        shr = prev_act_end - sh
                    prev_act_end = round(shr + sh + hrs, 2)
                    fh += (hrs + sh); sh_total += sh; act_hrs_total += hrs
                    if sh > 0:
                        day_segs.append({'s': round(shr, 4), 'e': round(shr + sh, 4), 'lbl': '송영서비스', 'is_filler': False, 'is_song': True, 'from_rcpt': False, 'use_day': False, 'wi': 1})
                    day_segs.extend(build_acts_meta(d, dow, shr + sh, hrs, h_sched_a, sat_map, wk_rng_a, h_sched_d, wk_rng_d,
                                                    staff=st, ch_name=ch_name, st_ov=st_ov, sat_ov=sat_ov, child_ov=child_ov, sat_child_ov=sat_child_ov))
                for sr in rem_songs:
                    sh = sr['dur']
                    shr = float(sr['h']) if sr['mn'] <= 15 else (sr['h'] + 0.5 if sr['mn'] <= 50 else sr['h'] + 1.0)
                    fh += sh; sh_total += sh
                    if sr['reason'] and sr['reason'] not in notes:
                        notes.append(sr['reason'])
                    if any(not x['is_song'] and x['s'] < shr + sh - 1e-6 and x['e'] > shr + 1e-6 for x in day_segs):
                        점검.append((ch_name, f'{m}/{d}', f'송영 결제({fmt_hr(shr)}~{fmt_hr(shr + sh)})가 활동 시간과 겹쳐요. 결제 시각을 확인해 주세요'))
                    day_segs.append({'s': round(shr, 4), 'e': round(shr + sh, 4), 'lbl': '송영서비스', 'is_filler': False, 'is_song': True, 'from_rcpt': False, 'use_day': False, 'wi': 1})
                orig_free_ranges = [(int(round(x['s'] * 60)), int(round(x['e'] * 60))) for x in day_segs if x.get('is_filler')]
                day_segs = refine_weekday_segs(day_segs, dow, d, h_sched_a, wk_rng_a, h_sched_d, wk_rng_d, staff=st, max_extra_per_prog=2.0)
                acts = [f"{fmt_hr(x['s'])}~{fmt_hr(x['e'])} {x['lbl']}" for x in day_segs]
            elif day_song_rows:
                for sr in day_song_rows:
                    sh = sr['dur']; fh += sh; sh_total += sh
                    shr = float(sr['h']) if sr['mn'] <= 15 else (sr['h'] + 0.5 if sr['mn'] <= 50 else sr['h'] + 1.0)
                    if sr['new']:
                        st = sr['new']; notes.append(결제오류_문구.format(새=sr['new']))
                    if sr['reason']:
                        notes.append(sr['reason'])
                    acts.append(f"{fmt_hr(shr)}~{fmt_hr(shr + sh)} 송영서비스")
            if safety_map and (m, d, ch_name) in safety_map:
                if yr in safety_years.get((m, d, ch_name), {yr}):        # ★ 고침: 다른 해 안전교육 엑셀이면 넣지 않아요
                    def _안전기록(msg, _n=ch_name, _d=d):
                        print(msg)
                        if '생략' in msg:
                            점검.append((_n, f'{m}/{_d}', '안전교육이 그날 활동 시간과 겹치지 않아 기록지에 넣지 못했어요. 안전교육 엑셀 시간을 확인해 주세요'))
                    acts = apply_safety_to_acts(acts, ch_name, m, d, safety_map, log_fn=_안전기록, free_ranges=orig_free_ranges)
            note = "\n".join(dict.fromkeys(x for x in notes if x))
            acts = merge_acts(acts)
            ext_h = coop_h = 0.0
            for a in acts:
                ma = re.search(r'(\d{1,2}):(\d{2})~(\d{1,2}):(\d{2})\s+(.*)', a)
                if ma:
                    dur = round((int(ma.group(3)) * 60 + int(ma.group(4)) - int(ma.group(1)) * 60 - int(ma.group(2))) / 60.0, 2)
                    act_lbl = ma.group(5)
                    if "안전교육" in act_lbl or "송영서비스" in act_lbl:
                        continue
                    elif "(협)" in act_lbl or "(협력)" in act_lbl:
                        coop_h += dur
                    elif _외부인가(act_lbl):
                        ext_h += dur
            in_h = round(max(0.0, act_hrs_total - ext_h - coop_h), 2) if day_act_rows else 0.0
            c_recs.append({'day': d, 'dow': dow, 'staff': st, 'all_staff': all_staff, 'hours': fh, 'note': note, 'in_h': in_h,
                           'ext_h': ext_h, 'coop_h': coop_h, 'song_h': sh_total, 'acts': acts})
        done_d = {r['day'] for r in c_recs}
        hols = get_korean_holidays(yr, m)
        for d in range(1, calendar.monthrange(yr, m)[1] + 1):
            ds = get_safe_dow(yr, m, d)
            if ds != '일' and d not in hols and d not in done_d:
                c_recs.append({'day': d, 'dow': ds, 'staff': p_st, 'all_staff': [], 'hours': 0.0, 'note': '', 'in_h': 0, 'ext_h': 0, 'coop_h': 0, 'song_h': 0, 'acts': []})
        c_recs.sort(key=lambda x: x['day'])
        if not c_recs:
            continue
        pool = [x for ud in dict.fromkeys(dows) for x in req_map.get(f"{ud}요일", [])] or [x for v in req_map.values() for x in v]
        children.append({'name': ch_name, 'primary_staff': p_st, 'records': c_recs,
                         'plan_date_obj': last_wkday(yr - 1 if m == 1 else yr, 12 if m == 1 else m - 1), 'rec_date_obj': last_wkday(yr, m),
                         'act_hours': sum(r['hours'] for r in c_recs), 'req_txt': pool[ci % len(pool)] if pool else ""})
    if 그룹_같은활동:
        n_, 알림_ = 그룹_맞추기(children)
        if n_:
            print(f'같은 그룹·같은 시간인데 활동이 달랐던 {n_}칸을 같은 활동으로 맞췄어요')
        for nm_, d_ in dict.fromkeys((a, b) for a, b, _ in 알림_):
            점검.append((nm_, f'{m}/{d_}', '같은 선생님 그룹이라 안전교육을 같이 한 것으로 맞췄어요. 안전교육 엑셀(참여 이용자)에도 이 아이 이름을 넣어 주세요'))
    if 활동이름_바꾸기:
        for ch in children:
            for rec in ch['records']:
                rec['acts'] = merge_acts([_이름바꿈(a) for a in rec['acts']])
    return children, base_svc, base_hrs, kw, active_hr_kids


def _이름바꿈(a):
    mm = re.match(r'(\d{1,2}:\d{2}~\d{1,2}:\d{2})\s+(.*)', a)
    if not mm:
        return a
    lbl = mm.group(2)
    for k, v in 활동이름_바꾸기.items():
        if lbl == k or lbl.endswith(k):
            lbl = lbl[: len(lbl) - len(k)] + v
    return f"{mm.group(1)} {lbl}"


def _고정칸(lbl):
    return ('안전교육' in lbl) or is_fixed_prog(lbl)


def 그룹_맞추기(children):
    """같은 날 같은 선생님(그룹) 아이들이 같은 시간에 있으면 활동을 똑같이 맞춰요.
       - 겹치는 시간마다: 고정 수업(안전교육·강사·협력·특별활동)이 있으면 그것, 없으면 먼저 와서 하고 있던 아이의 활동
       - 송영 시간은 건드리지 않아요
       - 맞추고 나서 혼자 있는 시간에 같은 활동이 떨어져 두 번 나오면 바로 앞(없으면 뒤) 활동으로 이어 붙여요"""
    def 쪼개기(acts):
        out = []
        for a in acts:
            mm = re.match(r'(\d{1,2}):(\d{2})~(\d{1,2}):(\d{2})\s+(.*)', a)
            if mm:
                out.append([int(mm.group(1)) * 60 + int(mm.group(2)), int(mm.group(3)) * 60 + int(mm.group(4)), mm.group(5).strip()])
        return out

    def 글(segs):
        return [f"{fmt_hr(a / 60)}~{fmt_hr(b / 60)} {l}" for a, b, l in segs]

    groups = {}
    알림 = set()
    for ch in children:
        for rec in ch['records']:
            rec['_이름'] = ch['name']
            if rec['acts']:
                groups.setdefault((rec['day'], rec['staff']), []).append(rec)
    n바꿈 = 0
    for (d, st), recs in groups.items():
        if len(recs) < 2:
            continue
        segs = {id(r): 쪼개기(r['acts']) for r in recs}
        cuts = sorted({t for r in recs for a, b, _ in segs[id(r)] for t in (a, b)})
        # 작은 칸으로 나누기
        pieces = {id(r): [] for r in recs}
        for r in recs:
            for a, b, l in segs[id(r)]:
                for i in range(len(cuts) - 1):
                    x, y = cuts[i], cuts[i + 1]
                    if a <= x and y <= b:
                        pieces[id(r)].append([x, y, l, a, False])   # 시작, 끝, 활동, 원래 시작, 같이 있음
        for i in range(len(cuts) - 1):
            x, y = cuts[i], cuts[i + 1]
            here = [(r, pc) for r in recs for pc in pieces[id(r)] if pc[0] == x and '송영' not in pc[2]]
            if len(here) < 2:
                continue
            for _, pc in here:
                pc[4] = True
            # 같은 그룹은 무조건 같은 활동: 안전교육도 같이 한 것으로 맞추고, 엑셀에 없던 아이는 점검표에 알려요
            안전 = [(r_, pc) for r_, pc in here if '안전교육' in pc[2]]
            if 안전 and len(안전) < len(here):
                for r_, pc in here:
                    if '안전교육' not in pc[2]:
                        알림.add((r_['_이름'], d, f"{x // 60}:{x % 60:02d}"))
            labels = {pc[2] for _, pc in here}
            if len(labels) == 1:
                continue
            고정 = [pc[2] for _, pc in here if _고정칸(pc[2])]
            if 고정:
                pick = max(set(고정), key=고정.count)
            else:
                pick = min(here, key=lambda t: (t[1][3], t[0].get('staff', '')))[1][2]
            for _, pc in here:
                if pc[2] != pick:
                    pc[2] = pick
                    n바꿈 += 1
        for r in recs:
            ps = sorted(pieces[id(r)], key=lambda p: p[0])
            # 혼자 있는 칸에서 같은 활동이 떨어져 다시 나오면 앞/뒤 활동으로 이어 붙이기
            for _ in range(3):
                for j, pc in enumerate(ps):
                    if pc[4] or '송영' in pc[2] or _고정칸(pc[2]):
                        continue
                    other = [q for k, q in enumerate(ps) if k != j and q[2] == pc[2]]
                    if not other:
                        continue
                    nb = ps[j - 1] if j > 0 and ps[j - 1][1] == pc[0] and '송영' not in ps[j - 1][2] else (
                        ps[j + 1] if j + 1 < len(ps) and ps[j + 1][0] == pc[1] and '송영' not in ps[j + 1][2] else None)
                    if nb is not None and nb[2] != pc[2] and not any(q[1] == pc[0] or q[0] == pc[1] for q in other):
                        pc[2] = nb[2]
            new = []
            for a, b, l, _, _ in ps:
                if new and new[-1][2] == l and new[-1][1] == a:
                    new[-1][1] = b
                else:
                    new.append([a, b, l])
            r['acts'] = 글(new)
            ext_old, coop_old = r.get('ext_h', 0), r.get('coop_h', 0)
            ext_h = coop_h = 0.0
            for a, b, l in new:
                if '안전교육' in l or '송영서비스' in l:
                    continue
                if '(협)' in l or '(협력)' in l:
                    coop_h += (b - a) / 60
                elif _외부인가(l):
                    ext_h += (b - a) / 60
            r['in_h'] = round(max(0.0, r.get('in_h', 0) + ext_old + coop_old - ext_h - coop_h), 2)
            r['ext_h'], r['coop_h'] = round(ext_h, 2), round(coop_h, 2)
    return n바꿈, sorted(알림)

_HWPX_BUNDLE_B64 = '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'


# ==================== 지출내역확인서: 참여자·활동명 채우기 ====================
def _분(s):
    mm = re.match(r'(\d{1,2}):(\d{2})', s or '')
    return int(mm.group(1)) * 60 + int(mm.group(2)) if mm else None


_일반말 = {'활동', '외부', '외부활동', '체험', '외부체험', '체험활동', '프로그램', '센터', '내부', '박물관', '공원', '시장', '스포츠', '요리', '나눔'}


def _글토막(s):
    s = re.sub(r'\(주\)|주식회사', '', str(s or ''))
    return re.sub(r'[^가-힣A-Za-z0-9]', '', s)


def _같은말(a, b, n=3):
    """두 글에 같은 낱말 조각(3글자 이상, 흔한 말 제외)이 있으면 그 길이"""
    a, b = _글토막(a), _글토막(b)
    best = 0
    for i in range(len(a)):
        for k in range(len(a), i + n - 1, -1):
            t = a[i:k]
            if len(t) <= best:
                break
            if t in b and t not in _일반말 and not t.isdigit():
                best = len(t); break
    return best if best >= n else 0


def 확인서_채우기(items, children, active_hr_kids, m, 점검):
    """영수증마다 프로그램명·참여자 채우기:
       ① 적힌 프로그램명 ② 가게 이름과 그날 활동 이름(볼링장 ↔ 볼링장(협), 예술정원1999 …) ③ 온라인은 산 물건과 다음 활동(멸치 → 멸치볶음)
       ④ 그래도 없으면 영수증 시각의 기록지 활동"""
    by_day = {}
    for cd in children:
        for rec in cd['records']:
            for a in rec['acts']:
                mm = re.match(r'(\d{1,2}:\d{2})~(\d{1,2}:\d{2})\s+(.*)', a)
                if mm and '송영' not in mm.group(3):
                    by_day.setdefault(rec['day'], []).append((_분(mm.group(1)), _분(mm.group(2)), mm.group(3).strip(), cd['name']))

    def 사람들(dd, 이름):
        return sorted({s[3] for s in by_day.get(dd, []) if s[2] == 이름})

    def 같은활동(lbl, 활동):
        if not 활동:
            return False
        a, b = re.sub(r'\s+', '', lbl), re.sub(r'\s+', '', 활동)
        return a == b or a in b or b in a or (a.split('-')[-1] and a.split('-')[-1] == b.split('-')[-1])

    def 날찾기(days, t, 맞나):
        for dd in days:
            hit = [s for s in by_day.get(dd, []) if 맞나(s[2])]
            if hit:
                if t is not None:
                    hit.sort(key=lambda s: 0 if s[0] - 60 <= t <= s[1] + 60 else min(abs(t - s[0]), abs(t - s[1])))
                return dd, hit[0][2]
        return None, None

    for it in items:
        it.setdefault('확인서활동', it['프로그램'] or it['가게'])
        if it['빼기']:
            it['상태'] = it['상태'] or '뺌'
            continue
        if not it['날짜']:
            it['상태'] = it['상태'] or '확인필요(날짜 없음)'
            continue
        d = int(it['날짜'][8:10]) if it['날짜'][5:7] == f'{m:02d}' else None
        활동 = it.get('기록지활동') or (normalize_program_label(it['프로그램']) if it['프로그램'] else '')
        온라인 = it.get('온라인') or it.get('종류') == '온라인'
        if it.get('비프로그램') or (it['프로그램'] and is_non_program_expense(it['프로그램'])):
            # 주차·주유·통행료는 그날 외부활동 비용으로 넣는다
            글자 = f"{it['프로그램']} {it['가게']}"
            if 차량비는_외부활동 and d and re.search(r'주차|주유|통행료|고속도로|하이패스|톨게이트', 글자):
                외부 = sorted({s_[2] for s_ in by_day.get(d, []) if re.search(r'외부활동|외부체험|\(외부\)|탐방|시장|볼링', s_[2]) and '강사' not in s_[2]},
                            key=lambda l: -len({s_[3] for s_ in by_day.get(d, []) if s_[2] == l}))
                if 외부:
                    it['확인서활동'] = 외부[0]
                    if not it['참여자']:
                        it['참여자'] = ', '.join(사람들(d, 외부[0]))
                    it['상태'] = it['상태'] or f"정상매칭({it['프로그램'] or '차량비'} → 그날 외부활동)"
                    continue
            it['확인서활동'] = it['프로그램'] or 활동 or it['가게']
            it['상태'] = it['상태'] or '공통/비프로그램'
            continue
        t = _분(it['시간'])
        뒤날 = [dd for dd in range(d, d + 15)] if d else []
        찾은 = (None, None)
        if d:
            # ① 적힌 프로그램명 → 그날(온라인·예매는 뒤 2주 안)
            if 활동:
                찾은 = 날찾기([d] + (뒤날[1:] if (온라인 or it['출처'] == '지출엑셀') else []), t, lambda l: 같은활동(l, 활동))
            # ② 가게 이름 ↔ 활동 이름
            if not 찾은[0] and it['가게']:
                찾은 = 날찾기([d] + (뒤날[1:] if 온라인 else []), t, lambda l: _같은말(it['가게'], l) > 0)
            # ③ 온라인 구매: 산 물건 글자와 다음 요리·김장 활동
            if not 찾은[0] and 온라인:
                글 = str(it.get('글', ''))
                후보 = []
                for dd in 뒤날[:11]:
                    for lbl in dict.fromkeys(s[2] for s in by_day.get(dd, [])):
                        if not re.search(r'요리|나눔|핑거|쿠킹|베이킹|김장', lbl):
                            continue
                        sc = sum(1 for w in re.findall(r'[가-힣]{2,}', lbl.split('-')[-1]) if w in 글)
                        if '김장' in lbl and re.search(r'배추|김치|양념|무우|총각', 글):
                            sc += 3
                        후보.append((-sc, dd, lbl))
                if 후보:
                    후보.sort()
                    찾은 = (후보[0][1], 후보[0][2])
                    it['상태'] = it['상태'] or f'확인필요(온라인 구매 → {m}/{후보[0][1]} {후보[0][2]} 재료로 넣었어요)'
        if 찾은[0]:
            dd, 이름 = 찾은
            it['확인서활동'] = it['프로그램'] if (it['프로그램'] and it['출처'] == '지출엑셀' and not 온라인) else 이름
            if not it['참여자']:
                it['참여자'] = ', '.join(사람들(dd, 이름))
            it['상태'] = it['상태'] or ('정상매칭' if dd == d else f'정상매칭({m}/{dd} {이름})')
            if not it.get('사진'):
                it['상태'] += ' · 사진 없음'
            continue
        if 온라인:
            it['확인서활동'] = 활동 or it['가게']
            it['상태'] = it['상태'] or '확인필요(온라인 구매 — 어느 활동 재료인지 적어 주세요)'
            continue
        segs = by_day.get(d, []) if d else []
        def at(tt):
            return [s for s in segs if s[0] <= tt < s[1]]
        cand = []
        if t is not None:
            for off in (0, 30, -30, 60, -60):
                cand = at(t + off)
                if cand:
                    break
        else:
            cand = segs
        if cand and 활동:
            사람 = sorted({s[3] for s in cand}); 이름 = 활동
            상태 = '확인필요(그 시간 기록지 활동과 영수증 가게가 달라요)'
        elif cand:
            from collections import Counter
            cnt = Counter(s[2] for s in cand)
            이름 = cnt.most_common(1)[0][0]
            사람 = sorted({s[3] for s in cand if s[2] == 이름})
            상태 = '정상매칭(시간)' if len(cnt) == 1 else '확인필요(그 시간 활동이 여러 개)'
            if is_fixed_prog(이름) or '강사' in 이름:
                상태 = '확인필요(강사 수업 시간의 영수증이에요. 활동명 확인)'
        else:
            사람 = sorted(active_hr_kids.get((d, t // 60), set())) if (d and t is not None) else []
            이름 = 활동 or it['가게']
            상태 = '확인필요(그 시간 기록지 활동 없음)'
        it['확인서활동'] = it['프로그램'] if (it['프로그램'] and it['출처'] == '지출엑셀') else (이름 or 활동)
        if not it['참여자']:
            it['참여자'] = ', '.join(사람)
        if not it['상태']:
            it['상태'] = 상태
        if not it.get('사진'):
            it['상태'] += ' · 사진 없음'


def _재료비인가(it):
    """쿠팡(재료비_글자) 결제 = 무조건 프로그램 재료비 / 그 밖의 결제(가게·네이버 예매·입장권 등) = 프로그램비"""
    t = re.sub(r'\s+', '', f"{it.get('프로그램', '')} {it.get('가게', '')} {str(it.get('글', ''))[:400]}").lower()
    return any(re.sub(r'\s+', '', str(k)).lower() in t for k in (재료비_글자 or ['쿠팡', 'coupang', '로켓배송']) if str(k).strip())


def 숫자_한글(n):
    """12100 → 일만이천백, 117650 → 일십일만칠천육백오십, 8000 → 팔천 (만 단위부터는 '일'을 붙이고, 만 아래는 천·백·십)"""
    return _숫자_한글(n)


def _숫자_한글(n):
    n = int(round(n))
    if n == 0:
        return '영'
    su = ('', '일', '이', '삼', '사', '오', '육', '칠', '팔', '구'); 자 = ('', '십', '백', '천'); 큰 = ('', '만', '억', '조')
    out, gi = [], 0
    while n > 0:
        g = n % 10000; n //= 10000
        if g:
            s = ''
            for i in range(3, -1, -1):
                dg = (g // (10 ** i)) % 10
                if dg:
                    s += ('' if (dg == 1 and i > 0 and gi == 0) else su[dg]) + 자[i]
            out.append(s + 큰[gi])
        gi += 1
    return ''.join(reversed(out))


# ==================== 지출내역확인서 한글(hwpx) 만들기 ====================
_HP = '{http://www.hancom.co.kr/hwpml/2011/paragraph}'
_HC = '{http://www.hancom.co.kr/hwpml/2011/core}'


def _번들():
    raw = zlib.decompress(base64.b64decode(_HWPX_BUNDLE_B64))
    i = raw.find(b'\x00\x00HWPSTAMP\x00\x00')
    d = json.loads(raw[:i].decode('utf-8'))
    d['_stamp'] = raw[i + 12:]
    return d


def _ns_목록(xml):
    return dict(re.findall(r'xmlns:(\w+)="([^"]+)"', xml[:3000]))


def _직렬화(el, ns):
    for p, u in ns.items():
        ET.register_namespace(p, u)
    s = ET.tostring(el, encoding='unicode')
    m_ = re.match(r'^<([^\s>]+)(.*?)>', s, re.S)
    tag, attrs = m_.group(1), m_.group(2)
    attrs = re.sub(r'\s+xmlns:\w+="[^"]*"', '', attrs)
    decl = ''.join(f' xmlns:{p}="{u}"' for p, u in ns.items())
    return '<?xml version="1.0" encoding="UTF-8" standalone="yes" ?><' + tag + decl + attrs + '>' + s[m_.end():]


def _글바꾸기(el, rm):
    for t in el.iter(_HP + 't'):
        if t.text:
            s = t.text
            for a, b in rm.items():
                s = s.replace(a, b)
            t.text = s


def _사진넣기(page, pic_tpl, item_id, pw, ph, name):
    BOX_W, BOX_H = 39800, 32400
    ow, oh = pw * 75, ph * 75
    r = min(BOX_W / ow, BOX_H / oh, 1e9)
    dw, dh = int(ow * r), int(oh * r)
    for t in page.iter(_HP + 't'):
        if t.text and '{{영수증 사진}}' in t.text:
            break
    else:
        return False
    # t 가 들어 있는 run 과 문단 찾기
    parent_run = par = None
    for p in page.iter(_HP + 'p'):
        for run in p.findall(_HP + 'run'):
            if t in list(run):
                parent_run, par = run, p
    if parent_run is None:
        return False
    pic = deepcopy(pic_tpl)
    pic.set('zOrder', '4')
    pic.find(_HP + 'orgSz').attrib.update(width=str(ow), height=str(oh))
    pic.find(_HP + 'curSz').attrib.update(width=str(dw), height=str(dh))
    pic.find(_HP + 'rotationInfo').attrib.update(centerX=str(dw // 2), centerY=str(dh // 2))
    sc = pic.find(_HP + 'renderingInfo').find(_HC + 'scaMatrix')
    sc.attrib.update(e1=f'{dw / ow:.6f}', e5=f'{dh / oh:.6f}')
    pic.find(_HC + 'img').set('binaryItemIDRef', item_id)
    ir = pic.find(_HP + 'imgRect')
    for k, (x, y) in zip(('pt0', 'pt1', 'pt2', 'pt3'), ((0, 0), (ow, 0), (ow, oh), (0, oh))):
        ir.find(_HC + k).attrib.update(x=str(x), y=str(y))
    pic.find(_HP + 'imgClip').attrib.update(left='0', top='0', right=str(ow), bottom=str(oh))
    pic.find(_HP + 'imgDim').attrib.update(dimwidth=str(ow), dimheight=str(oh))
    pic.find(_HP + 'sz').attrib.update(width=str(dw), height=str(dh))
    pic.find(_HP + 'pos').attrib.update(treatAsChar='1', affectLSpacing='0', flowWithText='1', allowOverlap='0',
                                        vertAlign='TOP', horzAlign='LEFT', vertOffset='0', horzOffset='0')
    pic.find(_HP + 'shapeComment').text = f'그림입니다.\n원본 그림의 이름: {name}\n원본 그림의 크기: 가로 {pw}pixel, 세로 {ph}pixel'
    idx = list(parent_run).index(t)
    parent_run.insert(idx, pic)
    t.text = ''
    for ls in par.iter(_HP + 'lineseg'):
        ls.attrib.update(vertsize=str(dh), textheight=str(dh), baseline=str(int(dh * 0.85)), horzsize='42050')
    return True


def 확인서_만들기(out_path, yr, m, items):
    b = _번들()
    ns1, ns2 = _ns_목록(b['page1_xml']), _ns_목록(b['page2_xml'])
    ns = dict(ns1); ns.update(ns2)
    sec1 = ET.fromstring(b['page1_xml'].encode('utf-8'))
    sec2 = ET.fromstring(b['page2_xml'].encode('utf-8'))
    pic_tpl = next(sec2.iter(_HP + 'pic'))
    쓸 = sorted([it for it in items if not it['빼기']], key=lambda x: (x['날짜'] or '9999', x['시간'] or '99:99'))
    tot = sum(it['금액'] for it in 쓸)
    if 확인서_날짜 == '영수증' and any(it['날짜'] for it in 쓸):
        ds = sorted(it['날짜'] for it in 쓸 if it['날짜'])
        a, z = ds[0].split('-'), ds[-1].split('-')
        범위 = f'{int(a[0])}/{int(a[1])}/{int(a[2])}~{int(z[0])}/{int(z[1])}/{int(z[2])}'
    else:
        범위 = f'{yr}/{m}/1~{yr}/{m}/{calendar.monthrange(yr, m)[1]}'
    _글바꾸기(sec1, {'2026//~2026//': 범위, '{{총 금액 숫자만}}': f'{tot:,}'})
    if 수입_금액:
        for t in sec1.iter(_HP + 't'):
            if t.text == '원':
                t.text = f'{int(수입_금액):,}원'; break
    new = ET.Element(sec1.tag, sec1.attrib)
    for ch in list(sec1):
        new.append(ch)
    bins = [('BinData/image1.png', b['_stamp'], 'image1', 'image/png')]
    nid, iid = 1300000000, 200000000
    for k, it in enumerate(쓸):
        page = deepcopy(sec2)
        재료 = _재료비인가(it)
        _글바꾸기(page, {'{{영수증 속 금액 숫자}}': f"{it['금액']:,}", '{{영수증 속 금액 한글}}': 숫자_한글(it['금액']),
                      '{{프로그램명}}': it.get('확인서활동') or it['프로그램'] or it['가게'], '{{참여자}}': it['참여자'] or '',
                      '카드결제': it.get('결제방법') or '카드결제'})
        for t in page.iter(_HP + 't'):
            if t.text == '■' and 재료:
                t.text = '□'
            elif t.text and '프로그램비 □ 프로그램 재료비' in t.text and 재료:
                t.text = t.text.replace('□ 프로그램 재료비', '■ 프로그램 재료비')
        if it.get('사진') and os.path.exists(it['사진']):
            data = open(it['사진'], 'rb').read()
            pw, ph = _jpeg크기(data)
            ext = 'png' if data[:4] == b'\x89PNG' else 'jpg'
            if pw and ph:
                item_id = f'image{len(bins) + 1}'
                if _사진넣기(page, pic_tpl, item_id, pw, ph, os.path.basename(it['사진'])):
                    bins.append((f'BinData/{item_id}.{ext}', data, item_id, 'image/png' if ext == 'png' else 'image/jpeg'))
        else:
            _글바꾸기(page, {'{{영수증 사진}}': '(영수증 사진 없음)'})
        for el in page.iter():
            if el.tag in (_HP + 'tbl', _HP + 'pic', _HP + 'rect') and el.get('id'):
                nid += 1; el.set('id', str(nid))
                if el.get('instid'):
                    iid += 1; el.set('instid', str(iid))
        for ch in list(page):
            new.append(ch)
    sec_xml = _직렬화(new, ns)
    hpf = b['content_hpf']
    hpf = hpf.replace('<opf:title>방과후 지출 내역 확인서</opf:title>', f'<opf:title>광진방과후 {m}월 지출 내역 확인서</opf:title>')
    hpf = re.sub(r'<opf:meta name="ModifiedDate" content="text">[^<]*</opf:meta>',
                 '<opf:meta name="ModifiedDate" content="text">' + datetime.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%SZ') + '</opf:meta>', hpf)
    extra = ''.join(f'<opf:item id="{i}" href="{p}" media-type="{mt}" isEmbeded="1"/>' for p, _, i, mt in bins[1:])
    hpf = hpf.replace('</opf:manifest>', extra + '</opf:manifest>')
    prv = f'방과후 지출 내역 확인서<재활상담복지센터 사회적협동조합 광진구점>\r\n<날짜><{범위}>\r\n<총액><{tot:,}원>'
    with zipfile.ZipFile(out_path, 'w') as zf:
        zi = zipfile.ZipInfo('mimetype'); zi.compress_type = zipfile.ZIP_STORED
        zf.writestr(zi, b'application/hwp+zip')
        def w(nm, data):
            zi = zipfile.ZipInfo(nm); zi.compress_type = zipfile.ZIP_DEFLATED
            zf.writestr(zi, data if isinstance(data, bytes) else data.encode('utf-8'))
        w('version.xml', b['version_xml'])
        w('Contents/header.xml', b['header_xml'])
        for p, data, _, _ in bins:
            zi = zipfile.ZipInfo(p); zi.compress_type = zipfile.ZIP_STORED
            zf.writestr(zi, data)
        w('Contents/section0.xml', sec_xml)
        w('Preview/PrvText.txt', prv)
        w('settings.xml', b['settings_xml'])
        w('META-INF/container.rdf', b['container_rdf'])
        w('Contents/content.hpf', hpf)
        w('META-INF/container.xml', b['container_xml'])
        w('META-INF/manifest.xml', b['manifest_xml'])
    return len(쓸), tot, sum(1 for x in bins[1:])


# ==================== 실행 ====================
_얇은 = Side(style='thin', color='BBBBBB')
_칸선 = Border(left=_얇은, right=_얇은, top=_얇은, bottom=_얇은)


def _표_꾸미기(ws, widths, head_fill='DBEAFE'):
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[openpyxl.utils.get_column_letter(i)].width = w
    for c in ws[1]:
        c.font = Font(name='맑은 고딕', bold=True, size=11)
        c.fill = PatternFill('solid', start_color=head_fill, end_color=head_fill)
        c.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        c.border = _칸선
    for row in ws.iter_rows(min_row=2):
        for c in row:
            c.font = Font(name='맑은 고딕', size=10.5)
            c.alignment = Alignment(vertical='center', wrap_text=True)
            c.border = _칸선
    ws.freeze_panes = 'A2'


def main():
    global 연도
    바뀜, 문제 = 설정_불러오기()
    if 바뀜:
        print('설정 적용:', ', '.join(바뀜))
    for 글 in 문제:
        print('※', 글)
    files = 파일_분류('.')
    if not files['바우처']:
        raise SystemExit('바우처 결제 엑셀(대상자명·제공인력·시작시간이 있는 엑셀)을 찾지 못했어요.')
    if not files['시간표']:
        print('※ 시간표 엑셀이 없어요. 활동명은 자율활동 등으로 채워져요.')
    ocr = {}
    if os.path.exists('_ocr.json'):
        try:
            ocr = json.load(open('_ocr.json', encoding='utf-8'))
        except Exception:
            ocr = {}
    print('읽은 파일:', ', '.join(f"{k} {len(v) if isinstance(v, list) else 1}" for k, v in files.items() if v and k != '모름'))
    # 만들 달 정하기
    wb_v = safe_load_wb(files['바우처'], data_only=True)
    달들 = [mm for mm in range(1, 13) if find_month_sheet(wb_v.sheetnames, mm)]
    m = int(처리할_월 or 0)
    if not m:
        for mm in reversed(달들):
            rr, _ = 바우처_읽기(files['바우처'], mm)
            if rr and any(r['대상자명'] for r in rr):
                m = mm; break
    if not m or m not in 달들:
        raise SystemExit(f'바우처 엑셀에서 {m or ""}월 시트를 찾지 못했어요. (있는 달: {", ".join(map(str, 달들))})')
    vrows, is_j = 바우처_읽기(files['바우처'], m)
    yr = int(연도) if 연도 else (연도_찾기(vrows) or datetime.date.today().year)
    점검 = []
    for fn in files['모름']:
        점검.append(('(파일)', None, f'"{fn}" 이 어떤 파일인지 몰라서 쓰지 않았어요'))
    vrows = [r for r in vrows if r['대상자명'] and r['대상자명'] not in ('nan', 'None', '합계', '소계', '총계')]
    vrows = [r for r in vrows if str(r.get('반납구분', '')).strip() != '반납' and '반납' not in str(r.get('결제구분', ''))]
    n_rec = sum(1 for r in vrows if '인정' in r['서비스유형'] or '인정' in str(r.get('결제구분', '')))
    vrows = [r for r in vrows if '인정' not in r['서비스유형'] and '인정' not in str(r.get('결제구분', ''))]
    if n_rec:
        print(f'인정결제 {n_rec}건은 계획서·기록지에 넣지 않았어요')
    vrows = 인력_바로잡기(vrows, yr, m)
    print(f'{yr}년 {m}월 · 결제 {len(vrows)}줄')

    items = 지출_모으기(files, m, yr, ocr, 점검)
    children, base_svc, base_hrs, kw, active_hr_kids = 기록지_만들기(vrows, is_j, yr, m, files, items, 점검)
    if not children:
        raise SystemExit(f'{m}월에 만들 아동이 없어요.')
    확인서_채우기(items, children, active_hr_kids, m, 점검)

    out = '/out' if os.path.isdir('/') and os.name != 'nt' else os.path.abspath('출력')
    os.makedirs(out, exist_ok=True)
    wb_tpl = safe_load_wb(get_embedded_template_bytes())
    wb_o = generate_month_record_plan_wb(wb_tpl, m, yr, base_svc, base_hrs, children)
    prefix = '광진주간' if kw == '주간' else '광진방과후'
    전체 = os.path.join(out, f'{prefix}_{m}월_활동계획서_및_기록지.xlsx')
    wb_o.save(전체)

    # 지출 확인표 (다시 올리면 '지출 엑셀'로 읽혀요)
    wx = openpyxl.Workbook(); ws = wx.active; ws.title = f'{m}월'
    ws.append(['날짜', '시간', '가게', '금액', '프로그램명', '참여자', '결제방법', '빼기', '사진', '상태', '어디서'])
    for it in items:
        ws.append([it['날짜'], it['시간'], it['가게'], it['금액'], it.get('확인서활동') or it['프로그램'], it['참여자'],
                   it.get('결제방법') or '카드결제', 'X' if it['빼기'] else '', os.path.basename(it.get('사진') or ''), it['상태'],
                   {'지출엑셀': '지출 엑셀', '카드': '카드/통장 내역', '사진': '영수증 사진'}.get(it['출처'], it['출처'])])
    _표_꾸미기(ws, [12, 8, 22, 11, 30, 30, 10, 6, 22, 30, 14], 'FEF3C7')
    for row in ws.iter_rows(min_row=2):
        row[3].number_format = '#,##0'
        if '확인필요' in str(row[9].value or ''):
            for c in row:
                c.fill = PatternFill('solid', start_color='FEE2E2', end_color='FEE2E2')
    n_ = len(items) + 2
    ws.cell(n_, 3, '합계'); ws.cell(n_, 4, f'=SUMIF(H2:H{n_ - 1},"<>X",D2:D{n_ - 1})'); ws.cell(n_, 4).number_format = '#,##0'
    ws.cell(n_ + 2, 1, '※ 고칠 곳은 이 표에서 고치고, 이 파일을 다시 올려 [기록지 만들기]를 누르면 고친 내용으로 다시 만들어요. 빼고 싶은 줄은 [빼기] 칸에 X')
    표경로 = os.path.join(out, f'지출확인표_{m}월.xlsx')
    wx.save(표경로)

    확인서경로 = None
    쓸 = [it for it in items if not it['빼기']]
    if 쓸:
        확인서경로 = os.path.join(out, f'광진방과후_{m}월_지출내역확인서.hwpx')
        n_i, tot, n_p = 확인서_만들기(확인서경로, yr, m, items)
        print(f'지출내역확인서: {n_i}건 · 총 {tot:,}원 · 사진 {n_p}장')
    for it in items:
        if '확인필요' in it['상태']:
            점검.append(('(지출)', it['날짜'], f"{it['금액']:,}원 {it['가게'] or it.get('확인서활동') or ''}: {it['상태']}"))

    # 점검표
    wc = openpyxl.Workbook(); s1 = wc.active; s1.title = '확인할 점'
    s1.append(['누구', '날짜', '내용'])
    for a, b, c in 점검:
        s1.append([a, b or '', c])
    _표_꾸미기(s1, [14, 12, 90])
    s2 = wc.create_sheet('요약')
    s2.append(['아동', '담당', '서비스일수', '총 시간', '내부', '외부', '협력', '송영'])
    요약 = []
    for cd in children:
        rs = cd['records']
        일수 = len([r for r in rs if r['acts']])
        총, 내, 외, 협, 송 = (round(sum(r[k] for r in rs), 2) for k in ('hours', 'in_h', 'ext_h', 'coop_h', 'song_h'))
        s2.append([cd['name'], cd['primary_staff'], 일수, 총, 내, 외, 협, 송])
        요약.append(dict(아동=cd['name'], 담당=cd['primary_staff'], 서비스일수=일수, 인정일수=0, 총시간=총, 외부시간=외 + 협,
                       통과=True))
    _표_꾸미기(s2, [12, 12, 11, 10, 9, 9, 9, 9])
    점검경로 = os.path.join(out, '점검표.xlsx')
    wc.save(점검경로)
    print(f'\n끝! 아동 {len(children)}명 · 영수증 {len(items)}건 · 확인할 점 {len(점검)}건')
    추가 = [['지출 확인표 엑셀 받기', 표경로, f'지출확인표_{m}월.xlsx']]
    if 확인서경로:
        추가.insert(0, ['지출내역확인서(한글) 받기', 확인서경로, os.path.basename(확인서경로)])
    return dict(월=m, 아동수=len(children), 전체파일=전체, 점검표=점검경로, 요약=요약, 추가파일=추가,
                지출=[{k: (os.path.basename(v) if k == '사진' and v else v) for k, v in it.items() if k in ('날짜', '시간', '가게', '금액', '참여자', '상태', '사진', '확인서활동', '빼기')} for it in items])


if __name__ == '__main__':
    main()
