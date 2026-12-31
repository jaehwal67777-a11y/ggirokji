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
시작_30분부터 = 15             # 결제 시작이 이 분(分) 이상이면 30분에 활동 시작 (예: 15:15~15:44 → 15:30)
시작_다음정시부터 = 45         # 결제 시작이 이 분 이상이면 다음 정시에 활동 시작 (예: 8:45~8:59 → 9:00)
차량비는_외부활동 = True        # 주차·주유·통행료 영수증은 그날 외부활동(볼링 포함) 비용으로 넣어요
시간표_특별활동_찾기 = True     # 시간표에서 매주 같은 수업 칸에 한 주만 다른 이름이 있으면 '특별활동'으로 따로 적어요
활동이름_바꾸기 = {}            # 기록지 활동 이름을 바꿔요. 예: {'자율활동-문제집': '자율활동-학습지'}
자율활동_넣기 = False           # True = 시간표 프로그램은 1번(1시간)만, 남는 시간은 자율활동으로 / False = 같은 프로그램을 1시간 넘게 늘려도 돼요
그룹_겹침_배치 = True          # 방과후: 시간표 1부·2부를 고정 시각(15·16시)이 아니라 같은 그룹이 가장 많이 겹치는 시간에 넣고, 안 겹치는 시간은 자율활동
외부협력_30_채우기 = True       # 한 달 외부+협력이 30%가 안 되면 자율활동 칸을 외부활동(아래 글)으로 바꿔서 30%를 넘겨요 (같은 그룹은 같이)
외부_채울_활동 = '지역사회탐방-어린이대공원'
외부_최소비율 = 30              # %
축소사유_기본 = '이용자 개인 일정(학교·치료 등)에 따른 이용시간 조정'   # 계획서·기록지 '계획시간 축소 사유' 칸 (계획시간이 수급시간보다 적을 때만)
축소사유_아이별 = {}            # 아이마다 다른 사유. 예: {'홍길동': '치료 일정으로 화요일 이용 안 함'}
자율활동_종류 = ['퍼즐', '보드게임', '독서', '문제집']   # 자율활동에 돌아가며 들어갈 것
자율활동_이름 = '자세히'        # '자세히' = 자율활동-퍼즐 / '짧게' = 자율활동

송영_주유비_따로 = True        # 외부활동이 없는 날 주유·차량정비 영수증은 송영 지출로 (방과후 지출내역확인서에서는 빠져요)
# ---- 송영 서류 (홈페이지 '송영' 칸) ----
사업_고르기 = '자동'           # 바우처 엑셀에 방과후·주간이 섞여 있을 때 '방과후' / '주간' 만 골라 써요 ('자동' = 섞여 있으면 주간이 있는지로)
송영_서류 = False
출력_서류 = ['기록지', '지출']      # 만들 서류: '기록지'(계획서·기록지 엑셀), '지출'(지출청구서·지출확인표)              # True = 기록지 대신 송영서비스 제공현황·차량운행일지·송영 지출내역확인서를 만들어요
송영_주소 = {}                 # 아이마다 송영 장소(집) 주소. 예: {'홍길동': '서울 광진구 ○○로 00'}
송영_기관이름 = '재활상담사회적협동조합'
송영_차량번호 = '58두 0240'
송영_차종 = '카니발'
송영_운전원 = ''               # 늘 운전하는 선생님. 결제한 선생님은 동승자로 들어가요
송영_운전하는_선생님 = []       # 이 선생님이 결제한 날은 그 선생님이 운전원, 위의 송영_운전원이 동승자
송영_대신_동승자 = ''           # (예전 설정, 지금은 안 써요)
송영_동승자 = '박윤정'          # 차량운행일지 동승자 (센터장). 운전원은 그날 송영을 결제한 선생님
송영_동승자_예외 = []           # 휴가 등으로 그 기간만 동승자를 바꿔요. 예: [{'시작': '2026-12-14', '끝': '2026-12-15', '동승자': '황경진'}]
송영_아이그룹 = {}              # 아이마다 그룹 직접 정하기. 비우면 바우처 결제 금액(1시간 단가)으로 찾아요. 예: {'홍길동': '3인그룹'}
송영_방향 = {}                 # 아이마다 '등원' / '하원' 고정. 비우면 결제 시각으로 정해요(소급결제는 하원)
송영_탑승인원_뒤 = ' 외 2명'
송영_급여유형 = {'방과후': '월 66시간', '주간': '기본형'}
송영_그룹단가 = {'방과후': {'2인그룹': 17270, '3인그룹': 15540, '4인그룹': 13820},
              '주간': {'1인집중': 25910, '2인그룹': 17270, '3인그룹': 13820}}
송영_최대시간 = {'방과후': 13, '주간': 22}
송영_비용 = '시간x단가'         # '결제금액' = 바우처에 실제 결제된 금액 합 / '시간x단가' = 송영시간 × 그룹단가

설정_이름들 = ['처리할_월', '외부강사는_내부', '결제오류_인력바꾸기', '결제오류_문구', '추가_휴일', '카드내역_뺄_글자',
            '재료비_글자', '수입_금액', '확인서_날짜', '강사비_받는분', '외부강사_수업',
            '그룹_같은활동', '시작_30분부터', '시작_다음정시부터', '차량비는_외부활동', '시간표_특별활동_찾기', '활동이름_바꾸기',
            '자율활동_넣기', '자율활동_종류', '자율활동_이름', '송영_주유비_따로', '외부협력_30_채우기', '외부_채울_활동', '외부_최소비율', '그룹_겹침_배치',
            '사업_고르기', '송영_서류', '송영_주소', '송영_기관이름', '송영_차량번호', '송영_차종', '송영_운전원', '송영_운전하는_선생님',
            '송영_대신_동승자', '송영_방향', '송영_탑승인원_뒤', '송영_급여유형', '송영_그룹단가', '송영_최대시간', '송영_비용', '송영_동승자', '송영_아이그룹', '송영_동승자_예외', '축소사유_기본', '축소사유_아이별', '출력_서류']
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
    '자율활동_넣기': "True = 시간표 프로그램은 한 번만, 남는 시간은 자율활동으로 / False = 같은 프로그램을 1시간 넘게 늘려도 돼요",
    '그룹_겹침_배치': "True = 방과후 시간표 1부·2부를 같은 그룹(같은 날 같은 선생님)이 가장 많이 겹치는 시간에 넣고, 안 겹치는 시간은 자율활동",
    '외부협력_30_채우기': "True = 한 달 외부+협력이 30%가 안 되면 자율활동 칸을 외부활동으로 바꿔 30%를 넘겨요 (같은 그룹은 같이)",
    '외부_채울_활동': "30%를 채울 때 넣을 외부활동 이름. 예: '지역사회탐방-어린이대공원'",
    '외부_최소비율': "외부+협력 최소 비율(%). 예: 30",
    '축소사유_기본': "계획시간 축소 사유 칸에 적을 글 (계획시간이 수급시간보다 적을 때만). 비우면 방과후는 빈칸, 주간은 그달 휴일",
    '축소사유_아이별': "아이마다 다른 축소 사유. 예: {'홍길동': '치료 일정으로 화요일 이용 안 함'}",
    '자율활동_종류': "자율활동에 돌아가며 들어갈 것. 예: ['퍼즐', '보드게임', '독서', '문제집']",
    '자율활동_이름': "'자세히' = 자율활동-퍼즐 처럼 / '짧게' = 그냥 자율활동",
    '송영_주유비_따로': "True = 외부활동이 없는 날 주유·차량정비 영수증은 송영 지출로 보내요 (방과후 지출내역확인서에서 빠져요)",
    '사업_고르기': "바우처 엑셀의 사업유형으로 '방과후' 또는 '주간' 결제만 골라 써요 ('자동' = 그대로)",
    '송영_서류': "True = 송영서비스 제공현황·차량운행일지·송영 지출내역확인서를 만들어요 (홈페이지 '송영' 칸)",
    '송영_주소': "아이마다 송영 장소 주소. 예: {'홍길동': '서울 광진구 ○○로 00'}",
    '송영_기관이름': "장소 칸에 적을 기관 이름",
    '송영_차량번호': "차량운행일지 차량번호",
    '송영_차종': "차량운행일지 차종",
    '송영_운전원': "늘 운전하는 선생님. 결제한 선생님은 동승자로 들어가요",
    '송영_운전하는_선생님': "이 선생님이 결제한 날은 그 선생님이 운전원이 되고, 송영_운전원이 동승자가 돼요. 예: ['홍길동']",
    '송영_대신_동승자': "결제한 선생님이 송영_운전원과 같을 때 동승자 칸에 넣을 사람",
    '송영_방향': "아이마다 등원/하원 고정. 예: {'홍길동': '등원'}",
    '송영_탑승인원_뒤': "탑승인원 칸에 이름 뒤에 붙일 말. 예: ' 외 2명'",
    '송영_급여유형': "제공현황 '급여유형' 칸 글. 예: {'방과후': '월 66시간', '주간': '기본형'}",
    '송영_그룹단가': "송영 비용 계산에 쓰는 그룹단가",
    '송영_최대시간': "한 달 송영 최대 인정시간 (넘으면 점검표에 알려요)",
    '송영_동승자_예외': "그 기간만 동승자 바꾸기. 예: [{'시작': '2026-12-14', '끝': '2026-12-15', '동승자': '황경진'}]",
    '송영_동승자': "차량운행일지 동승자 (센터장). 운전원 칸에는 그날 송영을 결제한 선생님이 들어가요",
    '송영_아이그룹': "아이마다 그룹 직접 정하기. 예: {'홍길동': '3인그룹'}",
    '송영_비용': "'결제금액' = 비용 칸에 바우처로 실제 결제된 금액 합 / '시간x단가' = 송영시간 × 그룹단가",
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



def 시트_찾기(wb, m):
    """그달 시트 찾기: 이름(12월)으로 먼저, 없으면 시트 안 결제 날짜로 (시스템에서 받은 그대로 'Sheet' 이름인 엑셀)"""
    sn = find_month_sheet(wb.sheetnames, m)
    if sn:
        return sn
    if getattr(wb, '_달표', None) is None:
        달표 = {}
        for ws in wb.worksheets:
            cnt = {}
            hdr = None
            for i, r in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row or 0, 2000), values_only=True)):
                if hdr is None:
                    cs = [re.sub(r'\s+', '', str(c or '')) for c in r]
                    for j, c in enumerate(cs):
                        if c.startswith('시작시간'):
                            hdr = j; break
                    if i > 12 and hdr is None:
                        break
                    continue
                v = r[hdr] if hdr < len(r) else None
                if isinstance(v, (datetime.datetime, datetime.date)):
                    mm = v.month
                else:
                    g = re.match(r'\s*(?:\d{4}[-./])?(\d{1,2})[-./]\d{1,2}', str(v or ''))
                    mm = int(g.group(1)) if g else None
                if mm and 1 <= mm <= 12:
                    cnt[mm] = cnt.get(mm, 0) + 1
            if cnt:
                달표[ws.title] = max(cnt, key=cnt.get)
        wb._달표 = 달표
    for t, mm in wb._달표.items():
        if mm == m:
            return t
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
    if any(k in s for k in ('스타벅스', 'starbucks', '투썸', '이디야', '메가커피', '메가mgc', '컴포즈커피', '빽다방', '폴바셋', '할리스', '커피빈', '파스쿠찌', '공차', '카페', 'cafe', '커피')):
        return "카페"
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
        return 자율이름(day, seed)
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

        if store_recs and len(store_recs) == len(other_recs) and is_true_ext_outing(s_act):
            continue          # 나들이 중에 들른 가게(편의점·카페)는 그 나들이 활동 그대로 둬요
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

def _긴_시간표(ws):
    """한 줄에 '날짜 | 요일 | 시간(15:00-16:00) | 프로그램' 모양 시간표. 날짜마다 다른 시간표라 주차 대신 날짜로 저장해요."""
    머리 = None
    for r in range(1, min(ws.max_row, 10) + 1):
        cols = {}
        for c in range(1, min(ws.max_column, 15) + 1):
            v = re.sub(r'\s+', '', str(ws.cell(r, c).value or ''))
            if v in ('날짜', '일', '일자') and '날' not in cols:
                cols['날'] = c
            elif v in ('시간', '시각', '시간대') and '시' not in cols:
                cols['시'] = c
            elif ('시간표' in v or '프로그램' in v or '활동' in v or '내용' in v) and '글' not in cols:
                cols['글'] = c
        if {'날', '시', '글'} <= set(cols):
            머리 = (r, cols); break
    if not 머리:
        return None
    hr, cols = 머리
    hs, sm, wr = {}, {}, {}
    for r in range(hr + 1, ws.max_row + 1):
        dv, tv, lv = ws.cell(r, cols['날']).value, ws.cell(r, cols['시']).value, ws.cell(r, cols['글']).value
        if dv is None or tv is None or lv in (None, ''):
            continue
        if isinstance(dv, (datetime.datetime, datetime.date)):
            d = dv.day
        else:
            mm = re.search(r'(\d{1,2})\s*$', str(dv).split('/')[-1].replace('일', '').strip())
            if not mm:
                continue
            d = int(mm.group(1))
        tm = re.search(r'(\d{1,2})\s*[:시]\s*(\d{0,2})\s*분?\s*[-~∼]\s*(\d{1,2})\s*[:시]?\s*(\d{0,2})', str(tv))
        if not tm:
            continue
        h1 = int(tm.group(1)) + (int(tm.group(2) or 0) / 60)
        h2 = int(tm.group(3)) + (int(tm.group(4) or 0) / 60)
        글 = clean_sched_text(str(lv)).replace('\n', ' ').strip()
        if not 글 or 글.lower() in ('x', '-', '휴무', '휴관', '휴원'):
            continue
        if 글.startswith('(협)'):                       # (협)스포츠활동-볼링장 → 스포츠활동-볼링장(협)
            글 = 글[3:].strip() + '(협)'
        wr[d] = (d, d)
        요 = re.sub(r'\s+', '', str(ws.cell(r, cols.get('요', 0)).value or '')) if cols.get('요') else ''
        for c in range(1, min(ws.max_column, 15) + 1):
            v = re.sub(r'\s+', '', str(ws.cell(hr, c).value or ''))
            if v == '요일':
                요 = re.sub(r'\s+', '', str(ws.cell(r, c).value or ''))[:1]
        if 요 == '토' or (h2 - h1 >= 5 and h1 < 12):
            if 요 == '토' and h1 < 12:
                sm[d] = norm_sat_title(글)
            continue
        if not 요:
            continue
        h = int(h1)
        while h < h2 - 1e-9:
            hs[(h, 요, d)] = 글
            h += 1
    return (hs, sm, wr) if hs or sm else None


def parse_single_schedule_ws(ws, is_weekly=False):
    hs, sm, wr = {}, {}, {}
    if not ws:
        return hs, sm, wr
    _긴 = _긴_시간표(ws)
    if _긴:
        return _긴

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
    # 주차(날짜 범위 '12/1~12/4')가 적힌 열을 찾아요 (A열이든 B열이든)
    _범위 = re.compile(r'\d+\s*/\s*\d+\s*[~∼-]\s*\d+\s*/\s*\d+')
    wcol, _best = 1, 0
    for c in range(1, min(ws.max_column, 8) + 1):
        n_ = sum(1 for r in range(1, ws.max_row + 1) if _범위.search(str(ws.cell(r, c).value or '')))
        if n_ > _best:
            wcol, _best = c, n_
    # 고정 줄: '등원'·'점심'·'하원/귀가' 줄 (예전 모양: A열 이름 + B열 내용 / 새 모양: 한 줄에 합친 칸, '12:00~13:00 | 점심식사')
    고정줄 = {}
    for r in range(1, ws.max_row + 1):
        if _범위.search(' '.join(str(ws.cell(r, c).value or '') for c in range(1, min(ws.max_column, 8) + 1))):
            continue
        글들 = []
        for c in range(1, min(ws.max_column, 10) + 1):
            v_ = cell_merged(ws, r, c).replace('\n', ' ').strip()
            if v_ and v_ not in 글들:
                글들.append(v_)
        if not 글들 or len(글들) > 3 or any(w in 글들 for w in ('월', '화', '수', '목', '금')):
            continue
        k = re.sub(r'\s+', '', 글들[0])
        v = 글들[1] if len(글들) > 1 else 글들[0]
        전체 = ' '.join(글들)
        if '주차' in 전체 or '영역' in 전체 or '양해' in 전체 or '진행 됩니다' in 전체 or r <= 1:
            continue
        if '등원' in k or k.startswith('오전('):
            고정줄['등원'] = clean_sched_text(v)
        elif '점심' in 전체:
            고정줄['점심'] = re.sub(r'\s*\(.*?\)\s*$', '', clean_sched_text(v if '점심' in v else 글들[-1])) or '점심식사'
        elif '하원' in k or '귀가' in k:
            고정줄['하원'] = clean_sched_text(v)
    if any(_범위.search(cell_merged(ws, r, wcol)) for r in range(1, min(ws.max_row, 20) + 1)):
        block_idx, inch, trow = 0, False, 1
        for r in range(1, ws.max_row + 1):
            md = re.findall(r'(\d+)\s*/\s*(\d+)', cell_merged(ws, r, wcol)) if _범위.search(cell_merged(ws, r, wcol)) else []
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

                if not is_weekly and 고정줄:
                    for dow_ in dcols:
                        if '하원' in 고정줄:
                            for hh_ in (17, 18):
                                hs.setdefault((hh_, dow_, wi), 고정줄['하원'])
                if is_weekly and 고정줄:
                    target_hrs = [10, 11] if block_idx == 1 else [13, 14]
                    for dow_ in dcols:
                        if '등원' in 고정줄:
                            hs.setdefault((9, dow_, wi), 고정줄['등원'])
                        hs.setdefault((12, dow_, wi), 고정줄.get('점심', '점심식사'))
                        if '하원' in 고정줄:
                            for hh_ in (15, 16, 17):
                                hs.setdefault((hh_, dow_, wi), 고정줄['하원'])
                else:
                    target_hrs = ([9, 10, 11, 12] if block_idx == 1 else [13, 14]) if is_weekly else [14 + block_idx]

                for dow, c in dcols.items():
                    det = cell_merged(ws, r, c)
                    if det and det.strip().lower() not in ign_vals and not any(k in det for k in ('휴무', '휴원', '휴관', '대체공휴일', '한글날')):
                        th = cell_merged(ws, trow, c)
                        dc = det.replace('\n', ' ').strip()
                        if th and th.lower() not in ign_vals and th != det:
                            tc = th.replace('\n', ' ').strip()
                            tc = re.sub(r'\s*\(\s*\d+\s*\)', '', tc).strip()   # 외부체험(1) → 외부체험 (1부·2부 같은 외부활동이 하루 통째로 묶이게)
                            dc = re.sub(r'\s+', ' ', dc)
                            act_txt = clean_sched_text(dc) if dc.startswith(tc) else normalize_program_label(f"{tc}-{dc}")
                        else:
                            act_txt = clean_sched_text(det)
                        act_txt = re.sub(r'\s+-', '-', act_txt)
                        if '협력' in act_txt and '(협)' not in act_txt:     # 스포츠(협력-외부)-볼링장 → 스포츠-볼링장(협)
                            act_txt = re.sub(r'\s*\(협력[^)]*\)|\(협\)', '', act_txt).strip() + '(협)'
                        elif '협력' in act_txt:
                            act_txt = re.sub(r'\s*\(협력[^)]*\)', '', act_txt).strip()
                        raw_cells.setdefault((block_idx, dow), []).append((wi, dc, target_hrs))
                        for h_slot in target_hrs:
                            hs[(h_slot, dow, wi)] = act_txt
            else:
                inch = False
        # 주간: 1부·2부가 같은 외부활동이면(화담숲 등) 그날은 하루 종일 그 외부활동
        if is_weekly and 고정줄:
            for (h_, dow_, wi_), v_ in list(hs.items()):
                if h_ == 10:
                    v2 = hs.get((13, dow_, wi_))
                    if v2 and re.sub(r'\s+', '', v_) == re.sub(r'\s+', '', v2) and _외부인가(v_):
                        for hh in range(9, 15):
                            hs[(hh, dow_, wi_)] = v_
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

_영어달 = ['', 'JANUARY', 'FEBRUARY', 'MARCH', 'APRIL', 'MAY', 'JUNE', 'JULY', 'AUGUST', 'SEPTEMBER', 'OCTOBER', 'NOVEMBER', 'DECEMBER']


def _시간표_시트_찾기(wb, m, mode):
    """시트 이름에 달이 없어도: 맨 위 제목(예: '광진구 방과후 시간표 (DECEMBER 2026)')이나 주차 날짜(12/1~12/4)로 그달 시트를 찾아요."""
    후보 = []
    for ws in wb.worksheets:
        이름 = ws.title
        if mode == 'day' and '주간' not in 이름:
            if not any('주간' in str(c or '') for r in ws.iter_rows(min_row=1, max_row=2, values_only=True) for c in r):
                continue
        if mode == 'after' and '주간' in 이름:
            continue
        위 = ' '.join(str(c or '') for r in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 20), values_only=True) for c in r)
        점수 = 0
        if m and (re.search(rf'(?<!\d)0?{m}\s*월', 이름 + ' ' + 위) or _영어달[m] in 위.upper()):
            점수 += 2
        if m and re.search(rf'(?<!\d){m}\s*/\s*\d+\s*[~∼-]', 위):
            점수 += 2
        if '시간표' in 이름 + 위:
            점수 += 1
        if mode == 'after' and '방과후' in 이름 + 위:
            점수 += 1
        후보.append((점수, ws))
    후보 = [x for x in 후보 if x[0] >= 3]
    return max(후보, key=lambda x: x[0])[1] if 후보 else None


def load_dual_schedules(path, m=None):
    hs_after, sm_after, wr_after, sn_after = {}, {}, {}, ""
    hs_day, sm_day, wr_day, sn_day = {}, {}, {}, ""
    rm = {}
    if not path or not os.path.exists(path):
        return hs_after, sm_after, wr_after, sn_after, hs_day, sm_day, wr_day, sn_day, rm

    try:
        wb = safe_load_wb(path, data_only=True)
        _a = find_month_sheet(wb.sheetnames, m, 'after') if m else None
        ws_a = wb[_a] if (_a and '주간' not in _a) else None
        if not ws_a:
            ws_a = _시간표_시트_찾기(wb, m, 'after')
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
        if not ws_d_name and m:
            _w = _시간표_시트_찾기(wb, m, 'day')
            ws_d_name = _w.title if _w is not None else None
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
def 자율이름(d, seed=0):
    종류 = [str(x).strip() for x in (자율활동_종류 or []) if str(x).strip()] or ['퍼즐', '보드게임', '독서', '문제집']
    if str(자율활동_이름).strip() in ('짧게', '자율활동', '자율활동만'):
        return '자율활동'
    return f"자율활동-{종류[(d + seed) % len(종류)]}"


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
    if any(lbl == f"지역사회탐방-{s}" for s in ('마트', '다이소', '편의점', '카페', '어린이대공원')):
        return True
    return False

def is_ext_like_indoor_avoid(lbl):
    """연장 후보 중 실내 정규프로그램보다 후순위로 둘 장보기·지역사회탐방 계열."""
    return any(k in str(lbl) for k in ('장보기', '지역사회탐방', '알뜰쇼핑'))

_방과후_실행 = False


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
        if _방과후_실행 and hs_day and hs_after:
            # 방과후 아이가 오전에도 결제했으면: 15시 전은 주간 시간표, 15시부터는 방과후 시간표
            use_day = hi < 15
            hs = hs_day if use_day else hs_after
            wr = wr_day if use_day else wr_after
            wi = get_week_idx_from_day(d, wr)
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

    fallback_lbl = 자율이름(d, seed)
    if 자율활동_넣기:
        max_extra_per_prog = 0.0     # 시간표 프로그램을 늘리지 않고 남는 시간은 자율활동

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
            sset("D7", _축소사유(cd['name'], cd['act_hours'], base_hrs))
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
_직인_B64 = ''  # (비워 둬요) 직인은 홈페이지 ⚙️ 광진 설정에서 각 지점이 올린 '직인.png'를 써요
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


def _직인_넣기(ws, row, 첫열='N'):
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
        from openpyxl.utils import column_index_from_string
        ci_ = column_index_from_string(col)
        w = None
        for k_, dim in ws.column_dimensions.items():     # 'L' 하나에 L~O 묶음 폭이 들어 있는 양식도 있어요
            if dim.min and dim.max and dim.min <= ci_ <= dim.max and dim.width:
                w = dim.width; break
        w = w or 8.43
        return int((w * 7 + 5) * 9525)          # 엑셀 글자폭 → EMU
    from openpyxl.utils import column_index_from_string, get_column_letter
    ci = column_index_from_string(첫열)
    nw, ow = 칸폭(get_column_letter(ci)), 칸폭(get_column_letter(ci + 1))
    가로 = int((nw + ow) / 2 - ew / 2 + cm_to_EMU(직인_가로_cm))
    col0 = ci - 1
    if 가로 < 0:
        col0, 가로 = ci - 2, 가로 + 칸폭(get_column_letter(ci - 1))
    위줄 = (ws.row_dimensions[row - 1].height or 15) * 12700
    이줄 = (ws.row_dimensions[row].height or 15) * 12700
    off = int(위줄 + 이줄 / 2 - eh / 2 + cm_to_EMU(직인_세로_cm))
    marker = AnchorMarker(col=col0, colOff=가로, row=row - 2, rowOff=max(0, off))
    img.anchor = OneCellAnchor(_from=marker, ext=XDRPositiveSize2D(ew, eh))
    ws.add_image(img)


# ==================== 광진 주간: 한 시트에 계획서(왼쪽)·기록지(오른쪽) 양식 ====================
_주간양식_B64 = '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'
_요일 = '월화수목금토일'


_축소사유_처음 = 축소사유_기본


def _축소사유(이름, 계획, 수급, 휴일=''):
    """계획시간 축소 사유: 아이별 설정 > 전체 설정(+그달 휴일) > (주간은) 그달 휴일. 계획시간이 수급시간보다 적을 때만"""
    if (계획 or 0) >= (수급 or 0):
        return ''
    개별 = (축소사유_아이별 or {}).get(이름)
    if 개별:
        return str(개별)
    기본 = str(축소사유_기본 or '').strip()
    if 휴일 and 기본 == _축소사유_처음:
        return 휴일                                   # 주간: 따로 정하지 않았으면 예전처럼 그달 휴일
    if 기본:
        return f"{기본} ({휴일})" if 휴일 else 기본
    return 휴일 or ''


def _휴일이름(y, m):
    """그달 평일 휴일 → '5일 대체공휴일, 9일 한글날'"""
    이름 = {(1, 1): '신정', (3, 1): '삼일절', (5, 1): '노동절', (5, 5): '어린이날', (6, 6): '현충일', (7, 17): '제헌절',
          (8, 15): '광복절', (10, 3): '개천절', (10, 9): '한글날', (12, 25): '성탄절'}
    음력 = {(mm, dd) for mm, dd in _음력휴일.get(y, [])}
    선거 = {(mm, dd) for mm, dd in _선거일.get(y, [])}
    out = []
    for d in sorted(x for x in _휴일_전체(y) if x.month == m and x.weekday() < 5):
        k = (d.month, d.day)
        if k in 이름:
            n = 이름[k]
        elif k in 음력:
            n = '설날 연휴' if d.month <= 2 else ('추석 연휴' if d.month in (9, 10) else '부처님오신날')
        elif k in 선거:
            n = '선거일'
        else:
            n = '대체공휴일'
        out.append(f'{d.day}일 {n}')
    return ', '.join(out)


def _일하는날(d, y):
    return d.weekday() < 5 and d not in _휴일_전체(y)


def _주간_날짜들(yr, m):
    # 계획서: 전달 마지막 주 월요일(쉬는 날이면 다음 평일) / 기록지: 다음 달 첫 평일
    첫 = datetime.date(yr, m, 1)
    전 = 첫 - datetime.timedelta(days=1)
    while 전.weekday() >= 5:
        전 -= datetime.timedelta(days=1)
    계 = 전 - datetime.timedelta(days=전.weekday())
    while not _일하는날(계, 계.year):
        계 += datetime.timedelta(days=1)
    다 = datetime.date(yr + (m == 12), m % 12 + 1, 1)
    while not _일하는날(다, 다.year):
        다 += datetime.timedelta(days=1)
    return 계, 다


def 주간_양식_만들기(m, yr, base_hrs, children):
    from openpyxl.cell.cell import MergedCell
    wb = safe_load_wb(zlib.decompress(base64.b64decode(_주간양식_B64)))
    tpl = wb.worksheets[0]
    계날, 기날 = _주간_날짜들(yr, m)
    축소 = _휴일이름(yr, m)

    def 날글(d):
        return f" {d.year} . {d.month:02d} . {d.day:02d} . ({_요일[d.weekday()]})"

    def 아래날(d):
        return f"{d.year}  년  {d.month:02d}  월  {d.day:02d}  일       "

    for cd in children:
        ws = wb.copy_worksheet(tpl)
        ws.title = f"주간_활동 계획&기록지({m}월)-{cd['name']}"[:31]

        def put(co, v):
            c = ws[co]
            if isinstance(c, MergedCell):
                for rng in ws.merged_cells.ranges:
                    if co in rng:
                        c = ws.cell(rng.min_row, rng.min_col); break
            c.value = v

        recs = [r for r in cd['records'] if r['acts'] or r['dow'] not in ('토', '일')]
        recs = sorted(recs, key=lambda r: r['day'])
        if len(recs) > 23:
            print(f"⚠️ {cd['name']}: 날짜가 23줄보다 많아 앞 23줄만 넣었어요")
            recs = recs[:23]
        수급 = 176 if (cd.get('act_hours') or 0) > 132 or base_hrs == 176 else 132
        부 = cd['primary_staff']
        대 = ", ".join(sorted({x for r in recs for x in (r.get('all_staff') or [r['staff']]) if x and x != 부}))
        put('A1', f"주간활동서비스 ( {m} )월   ■활동계획서   □활동기록지")
        put('Q1', f"주간활동서비스 ( {m} )월   □활동계획서   ■활동기록지")
        put('D2', 부); put('J2', 날글(계날)); put('Z2', 날글(기날))
        put('D3', cd['name']); put('E4', 부); put('G4', 대)
        체크 = '■ 월 132시간    □ 월 176시간 ' if 수급 == 132 else '□ 월 132시간    ■ 월 176시간 '
        put('D5', 체크); put('T5', 체크)
        계획시간 = sum(r.get('hours', 0) or 0 for r in recs)
        put('D6', f"월 (  {계획시간:g}   )시간")
        put('D7', _축소사유(cd['name'], 계획시간, 수급, 축소))
        put('T7', '=D7')
        for rr, a in ((4, 'J'), (5, 'J'), (6, 'J'), (7, 'J')):
            put(f'L{rr}', f'=$J${rr}/{수급}')
            put(f'AB{rr}', f'=$Z${rr}/{수급}')
        for i in range(23):
            rn = 10 + i
            for c in ('A', 'B', 'C', 'D', 'G', 'J', 'L', 'M', 'N', 'O', 'Z'):
                put(f'{c}{rn}', None)
            for c, f in (('Q', 'A'), ('R', 'B'), ('S', 'C'), ('T', 'D'), ('W', 'T'), ('AB', 'L'), ('AC', 'M'), ('AD', 'N'), ('AE', 'O')):
                put(f'{c}{rn}', f'={f}{rn}' if c != 'W' else f'=T{rn}')
            if i >= len(recs):
                ws.row_dimensions[rn].height = 17.25
                for c in ('L', 'M', 'N', 'O'):
                    put(f'{c}{rn}', 0)
                continue
            r = recs[i]
            글 = "\n".join(a.replace('~', '-', 1) for a in r['acts'])
            put(f'A{rn}', r['day']); put(f'B{rn}', r['dow']); put(f'C{rn}', r['staff'])
            put(f'D{rn}', 글)
            put(f'L{rn}', round(r.get('in_h', 0) or 0, 2)); put(f'M{rn}', round(r.get('ext_h', 0) or 0, 2))
            put(f'N{rn}', round(r.get('coop_h', 0) or 0, 2)); put(f'O{rn}', round(r.get('song_h', 0) or 0, 2))
            put(f'Z{rn}', r.get('note') or None)
            줄 = max(1, sum(calc_wrapped_lines(a, max_visual_width=34) for a in r['acts'])) if r['acts'] else 1
            ws.row_dimensions[rn].height = max(17.25, 줄 * 17 + 10)
        put('A38', 아래날(계날)); put('Q38', 아래날(기날))
        # 제공기관 (인) 칸을 따로 두고 직인 고정
        for 왼, 오, 인1, 인2 in (('A', 'O', 'N', 'O'), ('Q', 'AE', 'AD', 'AE')):
            for 줄번, 글 in ((39, '제공기관 명      재활상담복지센터 사회적협동조합 광진구점  '), (40, f"이용자(혹은  보호자)명      {cd['name']}  ")):
                try:
                    ws.unmerge_cells(f'{왼}{줄번}:{오}{줄번}')
                except Exception:
                    pass
                from openpyxl.utils import column_index_from_string, get_column_letter
                끝 = get_column_letter(column_index_from_string(인1) - 1)
                from openpyxl.styles import Border
                첫b, 끝b = ws[f'{왼}{줄번}'].border, ws[f'{인2}{줄번}'].border
                for cc in range(column_index_from_string(왼), column_index_from_string(인2) + 1):
                    ws.cell(줄번, cc).border = Border(left=첫b.left if cc == column_index_from_string(왼) else None,
                                                     right=끝b.right if cc == column_index_from_string(인2) else None,
                                                     top=첫b.top, bottom=첫b.bottom)
                ws.merge_cells(f'{왼}{줄번}:{끝}{줄번}'); ws.merge_cells(f'{인1}{줄번}:{인2}{줄번}')
                a = ws[f'{왼}{줄번}']; a.value = 글
                a.alignment = Alignment(horizontal='right', vertical='center')
                b = ws[f'{인1}{줄번}']; b.value = '(인)'
                b.alignment = Alignment(horizontal='center', vertical='center'); b.font = copy(a.font)
            _직인_넣기(ws, 39, 인1)
    wb.remove(tpl)
    return wb


# ==================== 파일 알아보기 ====================
def _머리줄(ws, n=10):
    out = []
    for r in range(1, min(n, ws.max_row or 1) + 1):
        out.append([re.sub(r'[\s_/\(\)]', '', str(ws.cell(r, c).value or '')) for c in range(1, min(80, (ws.max_column or 1)) + 1)])
    return out


def _줄에_있음(row, keys):
    return any(any(k == t or k in t for k in keys) for t in row if t)


def 파일_분류(폴더='.'):
    out = dict(바우처=None, 시간표=None, 안전교육=None, 결제표=None, 지출엑셀=[], 카드내역=[], 한글=[], 사진=[], 모름=[])
    for fn in sorted(os.listdir(폴더)):
        p = os.path.join(폴더, fn)
        low = fn.lower()
        if fn.startswith(('~$', '_')) or fn == '지점설정.txt' or os.path.isdir(p):
            continue
        if low.endswith(('.jpg', '.jpeg', '.png')):
            if os.path.splitext(os.path.basename(p))[0] in ('직인', '담당자도장', '시설장도장'):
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
        머리글 = ' '.join(str(c or '') for ws_ in wb.worksheets[:4] for r_ in ws_.iter_rows(min_row=1, max_row=6, values_only=True) for c in r_)
        if '결제표' in 머리글 and ('이용자' in 머리글 or '결제코드' in 머리글) and '대상자명' not in 머리글:
            종류 = '결제표'
        elif any('안전교육' in s for s in names):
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
            if not 종류:            # 시간표: 아무 열에나 주차 날짜(12/1~12/4)가 있거나, 이름·제목에 '시간표'가 있고 월~금 칸이 있으면
                for ws in wb.worksheets[:6]:
                    셀 = [str(c or '') for r_ in ws.iter_rows(min_row=1, max_row=min(ws.max_row, 40), max_col=min(ws.max_column, 12), values_only=True) for c in r_]
                    주차 = sum(1 for c in 셀 if re.search(r'\d+\s*/\s*\d+\s*[~∼-]\s*\d+\s*/\s*\d+', c))
                    요일 = sum(1 for d_ in ('월', '화', '수', '목', '금') if any(re.sub(r'\s+', '', c) in (d_, d_ + '요일') for c in 셀))
                    if 주차 >= 2 or (요일 >= 4 and ('시간표' in ws.title or any('시간표' in c or '프로그램' in c for c in 셀[:30]))):
                        종류 = '시간표'; break
        if 종류 in ('바우처', '시간표', '안전교육', '결제표'):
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
    if any(k in c for k in ('제공시간합계', '제공시간', '시간합계', '서비스시간', '이용시간', '서비스제공시간', '총제공시간', '결제시간', '인정시간')) or c == '총시간': return '서비스 제공시간 합계'
    if any(k in c for k in ('소급사유', '소급결제사유', '소급내용', '일괄결제사유', '일괄결제', '결제사유', '예외사유', '사유', '비고', '특이사항')): return '#사유'
    if any(k in c for k in ('반납구분', '반납상태', '반납여부', '취소구분', '취소여부')): return '반납구분'
    if any(k in c for k in ('결제구분', '결제형태', '결제방식', '승인구분')): return '결제구분'
    if c in ('순번', '번호', 'No', 'NO', 'no', '일련번호'): return '순번'
    return None


def 바우처_읽기(path, m):
    """그달 시트를 읽어 v7의 standardize_billing_df 와 같은 모양(행 목록)으로 돌려줘요"""
    wb = safe_load_wb(path, data_only=True)
    sn = 시트_찾기(wb, m)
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
        row_j = False
        for c in range(1, ws.max_column + 1):
            if '주간활동' in str(ws.cell(r, c).value or ''):
                row_j = True
        if 사업_고르기 == '방과후' and row_j:
            continue
        if 사업_고르기 == '주간' and not row_j:
            continue
        is_j = is_j or row_j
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
        hv = str(row.get('서비스 제공시간 합계', '') or '').strip()
        if re.fullmatch(r'\d{4,5}', hv):        # 바우처결제표의 '00600' = 6시간 00분
            row['서비스 제공시간 합계'] = int(hv[:-2]) + int(hv[-2:]) / 60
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
_큰합계말 = r'결\s*제\s*금\s*액|결\s*제\s*액|총\s*합\s*계|총\s*계|합\s*계\s*금\s*액|총\s*금\s*액|총\s*액|받\s*을\s*금\s*액|받\s*은\s*금\s*액|청\s*구\s*금\s*액|이\s*체\s*금\s*액|출\s*금\s*금\s*액|출\s*금\s*액|보\s*낸\s*금\s*액|송\s*금\s*액|이\s*체\s*액'
_번호말 = r'카\s*드\s*번|번\s*호|승\s*인\s*번|No|NO|사업자|전화|TEL|Tel|일련|가맹점\s*번|CAT|TID'


def _쿠팡금액(줄들):
    """쿠팡 거래명세표: 맨 아래 '실제 총 결제 금액'. 못 읽으면 총 거래액 − 할인금액 + 배송비, 그래도 없으면 표 맨 아래 금액"""
    def 값(줄):
        줄 = re.sub(r'(?<=\d)\.(?=\d{3}(?!\d))', ',', 줄)          # 62.140 → 62,140
        vs = []
        for mm in re.finditer(r'(?<![\d])(\d{1,3}(?:\s?,\s?\d{3})+|\d{4,7})(?![\d])', 줄):
            v = int(re.sub(r'[\s,]', '', mm.group(1)))
            if len(re.sub(r'\D', '', mm.group(1))) == 7 and v > 1000000:
                v //= 10                                           # (1909900 → 190990: 뒤에 붙은 글자)
            if 100 <= v <= 3000000:
                vs.append(v)
        return vs
    실제 = 총 = 할인 = 배송 = None
    for 줄 in 줄들:
        vs = 값(줄)
        if re.search(r'실\s*제|결\s*제\s*금', 줄) and vs:
            실제 = vs[-1]
        elif re.search(r'총\s*거\s*[래레]', 줄) and vs:
            총 = vs[-1]
        elif re.search(r'[할학]\s*인', 줄):
            할인 = vs[-1] if vs else 0
        elif re.search(r'배\s*송', 줄):
            배송 = vs[-1] if vs else 0
    계산 = (총 - (할인 or 0) + (배송 or 0)) if 총 else None
    if 실제 and (계산 is None or 실제 == 계산 or 실제 <= (총 or 실제) + (배송 or 0)):
        return 실제
    if 실제:
        return 실제
    k = max((i for i, 줄 in enumerate(줄들) if re.search(r'[할학]\s*인', 줄)), default=None)
    if k is not None:                       # '실제 결제 금액' 글자를 못 읽었으면 할인금액 줄 아래의 금액
        아래 = [int(re.sub(r'\D', '', x)) for 줄 in 줄들[k + 1:k + 6]
              for x in re.findall(r'(?<![\d])\d{1,3}(?:\s?[,.]\s?\d{3})+(?![\d])', 줄)]
        아래 = [v for v in 아래 if v >= 1000]
        if 아래:
            return 아래[0]
    if 계산:
        return 계산
    아래 = [v for 줄 in 줄들[-15:] for v in 값(줄)]
    return 아래[-1] if 아래 else None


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
                if 2000 <= y <= 2099 and int(mm.group(2)) == m and abs(y - yr) <= 9:
                    y = yr        # 2028-11-07 처럼 해 숫자 하나만 잘못 읽고 달이 맞으면 올해로
                else:
                    continue      # 2006 처럼 잘못 읽은 해는 버려요
            try:
                d = datetime.date(y, int(mm.group(2)), int(mm.group(3)))
            except Exception:
                continue
            tm = re.search(r'(?<!\d)([01]?\d|2[0-3])\s*[:：]\s*([0-5]\d)', 줄[mm.end():])
            가중 = -1 if re.search(r'입\s*차', 줄) else (3 if re.search(r'거\s*래|승\s*인|일\s*시|발\s*행|날\s*짜|출\s*차', 줄) else 1)
            후보.append((가중 + (2 if (d.year == yr and d.month == m) else 0), d, f'{int(tm.group(1)):02d}:{tm.group(2)}' if tm else ''))
        for mm in re.finditer(r'(?<!\d)(20\d{2})[\s|:\'’!,(\[]+(1[0-2]|0?[1-9])[\s|:\'’ㅣ,.!]+(3[01]|[12]\d|0?[1-9])(?![\d,.])', re.sub(r'(?<=\d\s)[tlI|!](?=\d)|(?<=\d)[tlI](?=\d)', '1', 줄)):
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
    if 후보 and not any(c[1].month == m for c in 후보):
        # 11월을 '1 |' 로 읽은 것처럼 달 숫자 하나가 빠진 경우: 처리하는 달로 고쳐요
        고침 = []
        for c in 후보:
            if c[1].month != m and str(c[1].month) in str(m) and c[1].year == yr:
                try:
                    고침.append((c[0], c[1].replace(month=m), c[2]))
                except ValueError:
                    pass
        후보 = 고침 or 후보
    if 후보:
        후보.sort(key=lambda x: (-x[0], 0 if x[2] else 1))
        info['날짜'] = 후보[0][1].isoformat()
        시각들 = [c[2] for c in 후보 if c[1] == 후보[0][1] and c[2]]
        info['시간'] = next((t_ for t_ in 시각들 if 6 <= int(t_[:2]) <= 22), 시각들[0] if 시각들 else '')   # 새벽 시각은 잘못 읽은 것일 때가 많아요
    # 금액: 합계 줄 + 공급가/부가세 맞춤
    점수 = {}
    # '원' 글자를 '2!', '2]', '?', 'H' 로 잘못 읽은 것 → 원 (예: 84,0002! → 84,000원)
    줄들 = [re.sub(r'(\d{1,3}(?:\s?[,.]\s?\d{3})+)\s?(?:2[!\]\)|1l]?|[?H])(?=\s|$)', r'\1원', x) for x in 줄들]
    쉼표금액 = {}
    for 줄 in 줄들:
        if re.search(r'[상싱삼]\s*호|상\s*품\s*명|가\s*맹\s*점\s*명|매\s*장\s*명|주\s*소', 줄):
            continue
        for mm in re.finditer(r'(?<![\d])(\d{1,3}(?:\s?,\s?\d{3})+|\d{1,3}(?:\.\d{3})+(?=\s?원))', 줄):
            v = int(re.sub(r'[\s,.]', '', mm.group(1)))
            if 100 <= v <= 5000000:
                쉼표금액[v] = 쉼표금액.get(v, 0) + 1
    큰값 = max(쉼표금액) if 쉼표금액 else 0
    for v, n in 쉼표금액.items():
        if n >= 2 and v >= 큰값 * 0.5:
            점수[v] = 점수.get(v, 0) + min(3, n - 1)       # 같은 금액이 여러 번 (단가·합계·카드 결제) 나오면 그 금액
    for 줄 in 줄들:
        if re.search(_번호말, 줄) and not re.search(_합계말, 줄):
            continue
        if re.search(r'[상싱삼]\s*호\s*[:：]|상\s*품\s*명|가\s*맹\s*점\s*명|매\s*장\s*명|주\s*소\s*[:：]', 줄):
            continue          # 가게 이름·상품명 속 숫자(예술정원1999 의 1999)는 금액이 아니에요
        줄 = re.sub(r'20\d{2}[-/.]\s?\d{1,2}[-/.]\s?\d{1,2}|\d{1,2}:\d{2}(:\d{2})?|\d{3,4}-\d{2,4}-\d{4,5}|\d{4}-\d{4}', ' ', 줄)
        줄 = re.sub(r'(?<=[가-힣A-Za-z])\s?\d{3,4}(?![\d,.원])', ' ', 줄)    # 글자에 붙은 쉼표 없는 숫자(이름의 일부)
        if re.search(_합계말 + '|' + _큰합계말, 줄):
            줄 = re.sub(r'(?<=\d)\s?/\s?(?=\d)', '', 줄)          # 1/7,000 → 17,000 (1을 / 로 읽은 것)
        vs = _금액들(줄)
        if not vs:
            continue
        if re.match(r'\s*출\s*금\s', 줄) and not re.search(r'잔\s*액', 줄):
            for v in vs[:1]:
                점수[v] = 점수.get(v, 0) + 6            # 통장 거래 내역의 '출금 10,000'
        if re.search(r'카\s*드', 줄) and re.search(r'원', 줄) and not re.search(r'카\s*드\s*번', 줄):
            for v in vs[-1:]:
                점수[v] = 점수.get(v, 0) + 3            # '3,600원(카드)' 처럼 카드로 낸 금액
        부가줄 = re.search(r'부\s*가|(?<![가-힣])가\s*세|공\s*급\s*가|과\s*세\s*(물\s*품|매\s*출|합\s*계)|면\s*세|봉\s*사\s*료', 줄)
        if re.search(r'실\s*제\s*[총종중]|[총종중]\s*결\s*제\s*금', 줄):
            for v in vs[-1:]:
                점수[v] = 점수.get(v, 0) + 8
        elif not 부가줄 and re.search(_큰합계말, 줄):
            # 결제금액·총합계·총계·받을금액·이체금액·출금금액 → 부가세 포함 최종 금액
            for v in vs[-1:]:
                점수[v] = 점수.get(v, 0) + 6
        elif re.search(_합계말, 줄) and not re.search(r'과\s*세\s*합\s*계|면\s*세|공\s*급|부\s*가|할\s*인|포\s*인\s*트|잔\s*액|거\s*래\s*액', 줄):
            for v in vs[-1:]:
                점수[v] = 점수.get(v, 0) + 3
        elif re.search(r'원', 줄) and not 부가줄:
            for v in vs:
                점수[v] = 점수.get(v, 0) + 1
    for k_, 줄 in enumerate(줄들[:-1]):
        if re.search(r'실\s*제\s*[총종중]', 줄) and not _금액들(줄):
            for v in _금액들(줄들[k_ + 1])[:1]:
                점수[v] = 점수.get(v, 0) + 8
        elif re.search(_큰합계말, 줄) and not _금액들(줄) and not re.search(r'부\s*가|공\s*급|정\s*보|안\s*내', 줄):
            for v in _금액들(줄들[k_ + 1])[-1:]:          # '결제금액' 글자 다음 줄에 금액만 있는 영수증
                점수[v] = 점수.get(v, 0) + 5
    공급, 부가 = [], []
    for 줄 in 줄들:
        mm = re.search(r'부\s*가|(?<![가-힣])가\s*세', 줄)
        앞, 뒤 = (줄[:mm.start()], 줄[mm.start():]) if mm else (줄, '')
        if re.search(r'공\s*급|거\s*래\s*금|과\s*세\s*(매\s*출|합\s*계|금\s*액)|금\s*[액맥]\s*[:：]', 앞):
            공급 += _금액들(앞)
        if 뒤:
            부가 += _금액들(뒤)
    for a in 공급:
        for b in 부가:
            if abs(a / 10 - b) <= 2 and a + b >= 100:
                점수[a + b] = 점수.get(a + b, 0) + 5
    if re.search(r'coupang|쿠[팡랑장]|거[래레]\s*명[세새]', 글, re.I):
        쿠 = _쿠팡금액(줄들)
        if 쿠:
            점수[쿠] = 점수.get(쿠, 0) + 20
    if 점수:
        best = sorted(점수.items(), key=lambda x: (-x[1], -x[0]))[0]
        info['금액'] = best[0]
        info['금액확실'] = best[1] >= 5
    # 가게
    for 줄 in 줄들:
        mm = re.search(r'(?:[상싱삼]\s*호|가\s*맹\s*점\s*(?:명|[:：])|사\s*업\s*장\s*명|주\s*차\s*장\s*명|매\s*장\s*명)\s*[:：;]?\s*(.+)', 줄)
        if mm and re.search(r'[가-힣]{2,}', re.sub(r'번\s*호', '', mm.group(1))):
            info['가게'] = re.split(r'\s{2,}|대표|TEL|Tel|전화', mm.group(1))[0].strip(' :()'); break
    if not info['가게']:
        for 줄 in 줄들[:8]:
            t_ = re.sub(r'["“”]|\(주\)', '', 줄).strip()
            한 = len(re.findall(r'[가-힣]', t_))
            if 한 >= 2 and 한 / max(1, len(t_.replace(' ', ''))) >= 0.5 and len(t_) <= 24 and \
                    not re.search(r'매출|전표|영수증|승인|카드|거래명세|맹점|주소|사업자|대표|전화|매장|본사', t_):
                info['가게'] = t_; break
    low = 글.lower()
    if re.search(r'이\s*체|출\s*금|송\s*금', 글) and not re.search(r'카\s*드|승\s*인\s*번', 글):
        info['종류'] = '이체'          # 이체·출금 확인증: 받는 분 이름을 가게로
        mm = re.search(r'(?:받\s*는\s*(?:분|사람)|입\s*금\s*(?:자|받는\s*분)|예\s*금\s*주|수\s*취\s*인|받는\s*분\s*통장\s*표시|거\s*래\s*내\s*용)\s*[:：]?\s*([가-힣()㈜A-Za-z0-9 ]{2,20})', 글)
        if mm:
            info['가게'] = mm.group(1).strip()
    elif 'coupang' in low or '쿠팡' in 글 or '거래명세' in 글:
        info['종류'] = '온라인'; info['가게'] = info['가게'] if '쿠팡' in info['가게'] else '쿠팡'
    elif re.search(r'주\s*차', 글):
        info['종류'] = '주차'
    return info


def _분차(a, b):
    if not a or not b:
        return None
    return abs((int(a[:2]) * 60 + int(a[3:5])) - (int(b[:2]) * 60 + int(b[3:5])))


_가게종류말 = r'볼링장|주유소|다이소|마트|편의점|식당|밥상|정식|국밥|카페|커피|박물관|미술관|과학관|정원|공원|주차장|시장|어묵|빨래방|문구|서점|약국|병원|체험|키즈|센터'


def _가게이름_맞추기(사진):
    """글자가 깨진 가게 이름을 고쳐요: ① 같은 사업자번호·전화번호인 다른 영수증의 깨끗한 이름 ② 볼링장처럼 자주 깨지는 말"""
    def 번호들(글):
        out = set()
        for mm in re.finditer(r'(?<!\d)(\d{3})\s*[-~]\s*(\d{2})\s*[-~]\s*(\d{5})(?!\d)', 글):
            out.add('B' + ''.join(mm.groups()))
        for mm in re.finditer(r'(?<!\d)(0\d{1,2})\s*-\s*(\d{3,4})\s*-\s*(\d{4})(?!\d)', 글):
            out.add('T' + ''.join(mm.groups()))
        return out

    def 깨끗(이름):
        t = re.sub(r'\s|\(주\)|㈜', '', 이름 or '')
        한 = len(re.findall(r'[가-힣]', t))
        return 한 >= 3 and 한 / max(1, len(t)) >= 0.75 and not re.search(r'번호|주소|사업자|대표|구매자|상세|거래', t)
    표 = {}
    for s_ in 사진:
        s_['_번호'] = 번호들(s_['글'])
        if 깨끗(s_['가게']):
            for b in s_['_번호']:
                표.setdefault(b, []).append(s_['가게'])
    for s_ in 사진:
        if 깨끗(s_['가게']) and re.search(_가게종류말, s_['가게']):
            continue
        후보 = [n for b in s_['_번호'] for n in 표.get(b, []) if re.search(_가게종류말, n)]
        if 후보:
            s_['가게'] = max(set(후보), key=후보.count)
            continue
        앞글 = f"{s_['가게']} {s_['글'][:400]}"
        if '볼링' not in s_['가게'] and re.search(r'퍼\s*[펙팩]|[펙팩]\s*트\s*[볼불놀블]|[볼불놀블]\s*[링엄]\s*[장상싱]', 앞글):
            s_['가게'] = '볼링장'


def _활동핵심(lbl):
    """'외부활동-예술정원1999' → ['예술정원1999'], '스포츠활동-볼링장(협)' → ['볼링장'], '외부체험-시장투어(중곡제일시장)' → ['시장투어','중곡제일시장']"""
    body = normalize_program_label(lbl).split('-', 1)[-1]
    out = [re.sub(r'\s', '', re.sub(r'\(.*?\)', '', body))] + [re.sub(r'\s', '', x) for x in re.findall(r'\(([^)]*)\)', body)]
    return [c for c in out if len(c) >= 3 and c not in ('협', '외부', '센터내부', '외부강사') and not re.search(r'자율|식사|위생|정리|귀가|하원|등원|맞춤|자유', c)]


def _겹친길이(a, b):
    """a 와 b 에 똑같이 이어서 들어 있는 가장 긴 글자 수"""
    best = 0
    for i in range(len(a)):
        for j in range(i + best + 1, len(a) + 1):
            if a[i:j] in b:
                best = j - i
            else:
                break
    return best


def _영수증_활동찾기(items, entries, yr, m, 점검):
    """프로그램명이 비어 있는 영수증(사진·카드): 가게 이름·영수증 글자에 시간표 활동 이름(볼링장, 예술정원1999 …)이 있으면 그 활동으로.
       날짜를 못 읽은 영수증은 그 활동이 있는 날로, 다른 날 활동을 미리 산 것(예매)은 기록지는 그대로 두고 지출만 그 활동으로"""
    활동날 = {}
    for e in entries:
        활동날.setdefault(normalize_program_label(e['full']), set()).add(e['day'])
    for it in items:
        if it['빼기'] or it['프로그램'] or it.get('출처') == '지출엑셀':
            continue
        글 = re.sub(r'\s', '', f"{it['가게']} {str(it.get('글', ''))[:600]}")
        if '볼링' in it['가게']:
            글 += '볼링장'
        맞음 = []
        for lbl, days in 활동날.items():
            for c in _활동핵심(lbl):
                n = len(c) if c in 글 else _겹친길이(c, 글)
                if n >= max(4, (len(c) + 1) // 2):     # 이름이 통째로 없어도 4글자 이상 이어서 같으면 (예술정원1999 ↔ 포천예술정원1999)
                    맞음.append((n, lbl, days)); break
        예매글 = re.search(r'입장권|예매|티켓|NAVER|네이버|구매\s*영수증|예약', f"{it['가게']} {str(it.get('글', ''))[:600]}")
        if not 맞음:
            if 예매글:
                it['예매미정'] = True
                it['기록지제외'] = True
            continue
        d = int(it['날짜'][8:10]) if (it['날짜'] and it['날짜'][5:7] == f'{m:02d}') else None
        # 그날 있는 활동을 먼저, 없으면 영수증 날짜 뒤(2주 안) 가장 가까운 날 (예매), 날짜를 못 읽었으면 그 활동이 있는 날
        def 거리(x):
            ds = x[2]
            if d is None:
                return (0 if len(ds) == 1 else 1, -x[0])
            if d in ds:
                return (0, -x[0])
            뒤 = [dd - d for dd in ds if 0 < dd - d <= 14]
            return (1 + (min(뒤) if 뒤 else 99), -x[0])
        맞음.sort(key=거리)
        _, lbl, days = 맞음[0]
        if d is None:
            if len(days) == 1:
                dd = next(iter(days))
                it['날짜'] = f'{yr}-{m:02d}-{dd:02d}'
                남 = re.sub(r'날짜를 못 읽었어요|확인필요|[()]', '', it['상태'] or '').strip(' ·')
                it['상태'] = '확인필요(' + (남 + ' · ' if 남 else '') + f'날짜를 못 읽어서 시간표의 {lbl} 날({m}/{dd})로 넣었어요)'
                it['기록지제외'] = True
                it['프로그램'] = lbl
            continue
        if d in days:
            it['프로그램'] = lbl
        elif any(0 < dd - d <= 14 for dd in days):
            it['프로그램'] = lbl
            it['예매'] = True
            it['기록지제외'] = True          # 미리 산 입장권·예약: 산 날 기록지는 그대로
            dd = min(dd for dd in days if 0 < dd - d <= 14)
            it['상태'] = it['상태'] or f'정상매칭({m}/{dd} {lbl} 미리 결제)'


def 지출_모으기(files, m, yr, ocr, 점검):
    """영수증 사진이 기본이에요. 카드 이용내역이 있으면 날짜+시간으로 맞춰 금액을 확인하고, 사진 없는 출금(급여 등)은 넣지 않아요"""
    items = []
    for p in files['지출엑셀']:
        items += 지출엑셀_읽기(p, m, yr)
    카드 = []
    for p in files['카드내역']:
        카드 += 카드내역_읽기(p, m, yr, 점검)
    사진 = [_사진_정보(p, ocr.get(os.path.basename(p), ''), yr, m) for p in files['사진']]
    _가게이름_맞추기(사진)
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
                          가게=s['가게'], 사진=s['경로'], 결제방법='계좌이체' if s['종류'] == '이체' else '카드결제', 빼기=False, 기록지제외=not (s['날짜'] and s['시간']),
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
    global _방과후_실행
    _방과후_실행 = not is_j
    for r_ in vrows:                     # 송영 일괄결제(소급결제)는 시간이 실제와 다를 수 있어서 따로 알려요
        if '송영' in str(r_.get('서비스유형', '')) and '일괄' in str(r_.get('결제구분', '')):
            st_ = str(r_.get('시작시간(월/일/분)', ''))
            점검.append((r_['대상자명'], st_[:5].replace('-', '/').lstrip('0'), f"[추가 확인 필요] 송영 일괄결제(소급) — 바우처 시각 {st_[6:11]}은 실제 송영 시간과 다를 수 있어요 ({r_.get('제공인력명', '')})"))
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

    _영수증_활동찾기(items, entries_after + entries_day, yr, m, 점검)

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
                뒤송영 = []
                if len(day_act_rows) == 1:
                    pe0 = parse_dt(day_act_rows[0].get('종료시간(월/일/분)', ''))
                    if pe0:
                        끝0 = pe0[2] + pe0[3] / 60.0
                        뒤송영 = [x for x in rem_songs if (x['h'] + x['mn'] / 60.0) >= 끝0 - 10 / 60.0]   # 활동 끝난 뒤 결제한 송영 = 귀가 송영
                        rem_songs = [x for x in rem_songs if x not in 뒤송영]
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
                for sr in 뒤송영:                      # 귀가 송영은 활동 바로 뒤에
                    sh = sr['dur']; fh += sh; sh_total += sh
                    if sr['reason'] and sr['reason'] not in notes:
                        notes.append(sr['reason'])
                    day_segs.append({'s': round(prev_act_end, 4), 'e': round(prev_act_end + sh, 4), 'lbl': '송영서비스', 'is_filler': False, 'is_song': True, 'from_rcpt': False, 'use_day': False, 'wi': 1})
                    prev_act_end = round(prev_act_end + sh, 2)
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
    if 그룹_겹침_배치 and not is_j and h_sched_a:
        _그룹_겹침_배치(children, h_sched_a, wk_rng_a, 점검, 고정=(child_ov, st_ov))
    for ch in children:              # 송영 시간이 활동 시간과 겹치면 송영을 활동 앞이나 뒤로 옮겨요
        for rec in ch['records']:
            if rec['acts']:
                rec['acts'] = _송영_겹침_풀기(rec['acts'])
    if True:      # 같은 프로그램이 떨어져서 두 번 나오면 뒤쪽은 자율활동으로 (늘리는 건 괜찮아요)
        for ch in children:
            for rec in ch['records']:
                if rec['acts'] and rec.get('dow') != '토':
                    rec['acts'] = _두번_자율(rec['acts'], rec['day'], sum(ord(c) for c in str(rec.get('staff', ''))))
    if 그룹_같은활동:
        n_, 알림_ = 그룹_맞추기(children)
        if n_:
            print(f'같은 그룹·같은 시간인데 활동이 달랐던 {n_}칸을 같은 활동으로 맞췄어요')
        for nm_, d_ in dict.fromkeys((a, b) for a, b, _ in 알림_):
            점검.append((nm_, f'{m}/{d_}', '같은 선생님 그룹이라 안전교육을 같이 한 것으로 맞췄어요. 안전교육 엑셀(참여 이용자)에도 이 아이 이름을 넣어 주세요'))
    if 외부협력_30_채우기:
        _외부30_채우기(children, m, 점검)
    if 활동이름_바꾸기:
        for ch in children:
            for rec in ch['records']:
                rec['acts'] = merge_acts([_이름바꿈(a) for a in rec['acts']])
    return children, base_svc, base_hrs, kw, active_hr_kids


def _그룹_겹침_배치(children, hs, wr, 점검, 고정=None):
    """방과후 평일: 그날 시간표의 '메인 프로그램'(1부·2부 순서는 상관없이)을 같은 날 같은 선생님 그룹이
       가장 많이 같이 있는 시간에 먼저 넣고, 그 뒤 시간은 시간표의 일상생활·개인별 활동(없으면 자율활동),
       메인 앞 시간은 자율활동. 송영·안전교육·특별활동·영수증 활동 같은 정해진 칸은 그대로 둬요."""
    보조글 = re.compile(r'일상생활|개인별|맞춤활동|자율|하원|귀가|등원|자유학습|자유활동')
    고정글말 = re.compile(r'강사|난타|특별활동|동물')
    아이고정, 쌤고정 = 고정 or ({}, {})
    묶음 = {}
    이름표 = {}
    for ch in children:
        for rec in ch['records']:
            if rec['acts'] and rec.get('dow') != '토':
                묶음.setdefault((rec['day'], rec.get('staff')), []).append(rec)
                이름표[id(rec)] = ch['name']

    def 영수증칸(rec, t, l):
        # 영수증(또는 특별활동) 때문에 이 시간에 정해진 활동이면 그대로 둬요
        h = t // 60
        for key in ((rec['day'], h, 이름표.get(id(rec))), (rec['day'], h, rec.get('staff'))):
            v = 아이고정.get(key) if key[2] == 이름표.get(id(rec)) else 쌤고정.get(key)
            if v and norm_weekday_act(v, rec['day']).split('-')[-1][:4] in l:
                return True
        return False
    바꾼 = 0
    for (d, st), recs in 묶음.items():
        dow = recs[0].get('dow')
        wi = get_week_idx_from_day(d, wr)
        seed = sum(ord(c) for c in str(st or ''))
        줄 = []                                    # 시간표 순서대로 [글, 시간]
        for h in range(13, 22):
            raw = hs.get((h, dow, wi))
            if not raw:
                continue
            l = norm_weekday_act(raw, d, seed)
            if 줄 and 줄[-1][0] == l:
                줄[-1][1] += 1
            else:
                줄.append([l, 1])
        메인 = []
        for l, n in 줄:
            if 보조글.search(l) or 고정글말.search(l):
                continue          # 난타·외부강사·특별활동(동물 등)은 시간표 시간 그대로 (움직이지 않아요)
            hit = next((x for x in 메인 if x[0] == l), None)
            if hit:
                hit[1] += n
            else:
                메인.append([l, n])
        보조 = [[l, n] for l, n in 줄 if 보조글.search(l)]
        if not 메인:
            continue
        시간표글 = {l for l, _ in 줄}
        자율 = 자율이름(d, seed)

        def 움직여도(l):
            if 고정글말.search(l):
                return False
            return l in 시간표글 or l.startswith('자율활동') or l in FILLERS

        칸모음 = []
        고정글 = set()
        for rec in recs:
            segs = _칸들(rec['acts'])
            if segs is None:
                칸모음 = None
                break
            나눔 = []                                     # 30분씩 나눠서 영수증 칸은 '고정'으로 표시
            for a, b, l in segs:
                t = a
                while t < b:
                    t2 = min(b, (t // 30 + 1) * 30)
                    if 움직여도(l) and 영수증칸(rec, t, l):
                        나눔.append([t, t2, '\x00' + l]); 고정글.add(l)
                    else:
                        나눔.append([t, t2, l])
                    t = t2
            칸모음.append(나눔)
        if not 칸모음:
            continue
        메인 = [x for x in 메인 if x[0] not in 고정글]
        if not 메인:
            for rec, segs in zip(recs, 칸모음):
                for sg in segs:
                    sg[2] = sg[2].lstrip('\x00')
            continue
        cnt = {}
        for segs in 칸모음:
            for a, b, l in segs:
                if 움직여도(l):
                    for t in range(a - a % 30, b, 30):
                        if t >= a:
                            cnt[t] = cnt.get(t, 0) + 1
        if not cnt:
            continue
        U = sorted(cnt)
        # 아이들이 있는 시간이 메인 프로그램 시간보다 짧으면 메인 프로그램을 나눠서 줄여요 (두 프로그램 다 들어가게)
        길이들 = sorted(sum(1 for a, b, l in segs if 움직여도(l) for _ in range(a, b, 30)) for segs in 칸모음)
        보통 = 길이들[len(길이들) // 2] if 길이들 else 0
        전체 = sum(2 * n for _, n in 메인)
        if 보통 and 보통 < 전체 and len(메인) >= 2:
            k = max(1, min(len(메인), 2, 보통 // 2))          # 메인은 최대 2개까지, 하나에 1시간 이상
            몫 = max(2, 보통 // k)
            몫 -= 몫 % 2
            메인 = [[l, min(n, 몫 / 2)] for l, n in 메인[:k]] + [[l, n] for l, n in 메인[k:]]
        메인칸 = [l for l, n in 메인 for _ in range(int(round(2 * n)))]
        n칸 = len(메인칸)
        best_i = max(range(max(1, len(U) - n칸 + 1)), key=lambda i: (sum(cnt[t] for t in U[i:i + n칸]), -i))
        자리 = {t: 메인칸[k] for k, t in enumerate(U[best_i:best_i + n칸])}
        끝칸 = U[min(len(U), best_i + n칸) - 1] if U else 0
        보조칸 = [l for l, n in 보조 for _ in range(2 * n)]
        뒤 = [t for t in U if t > 끝칸]
        뒤자리 = {t: (보조칸[k] if k < len(보조칸) else (보조칸[-1] if 보조칸 else 자율)) for k, t in enumerate(뒤)}
        통째외부 = next((l for l, _ in 메인 if is_true_ext_outing(l)), None)
        for rec, segs in zip(recs, 칸모음):
            new = []
            for a, b, l in segs:
                if l.startswith('\x00'):
                    new.append([a, b, l[1:]]); continue
                if not 움직여도(l):
                    new.append([a, b, l]); continue
                t = a
                while t < b:
                    t2 = min(b, (t // 30 + 1) * 30)
                    k = t - t % 30
                    if k in 자리:
                        lab = 자리[k]
                    elif k in 뒤자리:
                        lab = 뒤자리[k] if not (통째외부 and not 보조) else 통째외부
                    else:
                        lab = 통째외부 or 자율
                    new.append([t, t2, lab])
                    t = t2
            글 = _칸글(new)
            if 글 != rec['acts']:
                바꾼 += 1
                rec['acts'] = 글
                _시간_다시(rec)
    if 바꾼:
        print(f'시간표 메인 프로그램을 그룹이 가장 많이 겹치는 시간에 먼저 넣었어요 ({바꾼}일·명)')


def _칸들(acts):
    out = []
    for a in acts:
        mm = re.match(r'(\d{1,2}):(\d{2})~(\d{1,2}):(\d{2})\s+(.*)', a)
        if not mm:
            return None
        out.append([int(mm.group(1)) * 60 + int(mm.group(2)), int(mm.group(3)) * 60 + int(mm.group(4)), mm.group(5).strip()])
    return out


def _칸글(segs):
    new = []
    for a, b, l in sorted(segs):
        if new and new[-1][2] == l and new[-1][1] == a:
            new[-1][1] = b
        else:
            new.append([a, b, l])
    return [f'{a // 60:02d}:{a % 60:02d}~{b // 60:02d}:{b % 60:02d} {l}' for a, b, l in new]


def _시간_다시(rec):
    segs = _칸들(rec['acts']) or []
    ext_old, coop_old = rec.get('ext_h', 0), rec.get('coop_h', 0)
    ext_h = coop_h = 0.0
    for a, b, l in segs:
        if '안전교육' in l or '송영서비스' in l:
            continue
        if '(협)' in l or '(협력)' in l:
            coop_h += (b - a) / 60
        elif _외부인가(l):
            ext_h += (b - a) / 60
    rec['in_h'] = round(max(0.0, rec.get('in_h', 0) + ext_old + coop_old - ext_h - coop_h), 2)
    rec['ext_h'], rec['coop_h'] = round(ext_h, 2), round(coop_h, 2)


def _채울칸(l):
    """30%를 채울 때 바꿔도 되는 칸: 자율활동, 개인별 맞춤·자유활동 (일상생활·식사·등원은 그대로)"""
    return l.startswith('자율활동') or bool(re.search(r'개인별|자유활동|자유학습|맞춤활동', l))


def _채울칸2(l):
    """자율활동 칸을 다 바꿔도 모자랄 때(주간 송영 이용자 등): 아침 기초체력단련 → 실내체육 순서로 바꿔요"""
    return bool(re.search(r'기초체력단련|아침\s*체조|실내체육', l)) and '(협)' not in l


def _외부30_채우기(children, m, 점검):
    """한 달 외부+협력이 최소 비율(30%)이 안 되는 아이: 평일 자율활동 칸을 외부활동으로 바꿔요. 같은 날 같은 선생님 그룹은 같은 시간을 같이 바꿔요."""
    목표 = float(외부_최소비율 or 30) / 100
    글 = str(외부_채울_활동 or '지역사회탐방-어린이대공원').strip()

    def 비율(ch):
        총 = sum(r['hours'] for r in ch['records'])
        return (sum(r['ext_h'] + r['coop_h'] for r in ch['records']) / 총) if 총 else 1.0

    def 그룹(rec):
        st = rec.get('staff')
        return [(c2, r2) for c2 in children for r2 in c2['records'] if r2['day'] == rec['day'] and r2.get('staff') == st and r2['acts']]
    바뀐 = {}
    for 회 in range(4):
        칸됨 = _채울칸 if 회 < 3 else (lambda l: _채울칸(l) or _채울칸2(l))
        for ch in sorted(children, key=비율):
            if 비율(ch) >= 목표 - 1e-9:
                continue
            후보 = []
            for rec in ch['records']:
                if not rec['acts'] or rec.get('dow') == '토':
                    continue
                for a, b, l in (_칸들(rec['acts']) or []):
                    if 칸됨(l):
                        후보.append((0 if _채울칸(l) else (1 if '기초체력' in l or '체조' in l else 2), -(b - a), rec['day'], a, b, rec))
            for _, _, d, a, b, rec in sorted(후보, key=lambda x: x[:4]):
                if 비율(ch) >= 목표 - 1e-9:
                    break
                for c2, r2 in 그룹(rec):
                    segs = _칸들(r2['acts'])
                    if segs is None:
                        continue
                    고침 = False
                    for sg in segs:
                        if 칸됨(sg[2]) and sg[0] < b and sg[1] > a:
                            lo, hi = max(sg[0], a), min(sg[1], b)
                            if lo == sg[0] and hi == sg[1]:
                                sg[2] = 글
                            else:
                                if sg[0] < lo:
                                    segs.append([sg[0], lo, sg[2]])
                                if hi < sg[1]:
                                    segs.append([hi, sg[1], sg[2]])
                                sg[0], sg[1], sg[2] = lo, hi, 글
                            고침 = True
                    if 고침:
                        r2['acts'] = _칸글(segs)
                        _시간_다시(r2)
                        바뀐[c2['name']] = 바뀐.get(c2['name'], 0) + 1
    for ch in children:
        if 비율(ch) < 목표 - 1e-9:
            점검.append((ch['name'], None, f'외부+협력이 {비율(ch) * 100:.0f}%예요. 자율활동 칸을 다 바꿔도 {목표 * 100:.0f}%가 안 돼요. 시간표·영수증을 봐 주세요'))
    if 바뀐:
        print(f"외부+협력 {목표 * 100:.0f}%를 채우려고 자율활동을 '{글}'(으)로 바꿨어요: " + ', '.join(f'{k} {v}칸' for k, v in 바뀐.items()))


def _송영_겹침_풀기(acts):
    segs = []
    for a in acts:
        mm = re.match(r'(\d{1,2}):(\d{2})~(\d{1,2}):(\d{2})\s+(.*)', a)
        if not mm:
            return acts
        segs.append([int(mm.group(1)) * 60 + int(mm.group(2)), int(mm.group(3)) * 60 + int(mm.group(4)), mm.group(5).strip()])
    송 = [x for x in segs if '송영' in x[2]]
    활 = [x for x in segs if '송영' not in x[2]]
    if not 송 or not 활:
        return acts
    겹 = any(max(a[0], b[0]) < min(a[1], b[1]) for a in 송 for b in 활)
    if not 겹:
        return acts
    lo, hi = min(x[0] for x in 활), max(x[1] for x in 활)
    새 = []
    앞, 뒤 = lo, hi
    for a, b, l in sorted(송):
        길이 = b - a
        if a - lo < hi - a:          # 활동 앞쪽에 가까우면 활동 앞으로
            새.append([앞 - 길이, 앞, l]); 앞 -= 길이
        else:                        # 뒤쪽이면 활동 끝난 뒤로
            새.append([뒤, 뒤 + 길이, l]); 뒤 += 길이
    return merge_acts([f"{fmt_hr(a / 60)}~{fmt_hr(b / 60)} {l}" for a, b, l in sorted(활 + 새)])


def _두번_자율(acts, d, seed):
    """같은 프로그램이 떨어져서 두 번 나오면(예: 세계문화유산 → 볼링 → 세계문화유산) 뒤쪽을 자율활동으로"""
    segs = []
    for a in acts:
        mm = re.match(r'(\d{1,2}:\d{2})~(\d{1,2}:\d{2})\s+(.*)', a)
        if not mm:
            return acts
        segs.append([mm.group(1), mm.group(2), mm.group(3).strip()])
    본 = set()
    바꿈 = False
    for i, (a, b, l) in enumerate(segs):
        if l in 본 and not ('송영' in l or '안전교육' in l or '자율활동' in l or is_fixed_prog(l) or _외부인가(l)):
            segs[i][2] = 자율이름(d, seed); 바꿈 = True
        본.add(l)
    if not 바꿈:
        return acts
    return merge_acts([f"{a}~{b} {l}" for a, b, l in segs])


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


_주유_글 = r'주유|주유소|칼텍스|오일뱅크|에쓰오일|S-?OIL|SK에너지|SK네트웍스|알뜰주유|셀프주유|휘발유|경유|LPG|충전소'
_정비_글 = r'정비|카센터|타이어|엔진오일|오일교환|차량점검|자동차검사|공업사|모터스|스피드메이트|블루핸즈|오토큐'


def _차량비글(s):
    """영수증 글에서 차량비 종류를 찾아요: '주유' / '정비' / '주차' / '통행료' / None"""
    s = str(s or '')
    if re.search(_주유_글, s, re.I):
        return '주유'
    if re.search(_정비_글, s):
        return '정비'
    if re.search(r'주차', s):
        return '주차'
    if re.search(r'통행료|하이패스|톨게이트|고속도로', s):
        return '통행료'
    return None


def _송영차량비(s):
    s = str(s or '')
    if re.search(r'주유', s) or re.search(_주유_글, s, re.I):
        return '송영차량 주유비'
    if re.search(r'정비', s) or re.search(_정비_글, s):
        return '송영차량 정비비'
    return None


def 확인서_채우기(items, children, active_hr_kids, m, 점검):
    """영수증마다 프로그램명·참여자 채우기:
       ① 적힌 프로그램명 ② 가게 이름과 그날 활동 이름(볼링장 ↔ 볼링장(협), 예술정원1999 …) ③ 온라인은 산 물건과 다음 활동(멸치 → 멸치볶음)
       ④ 그래도 없으면 영수증 시각의 기록지 활동"""
    by_day = {}
    토요일들 = set()
    for cd in children:
        for rec in cd['records']:
            if rec.get('dow') == '토' and rec['acts']:
                토요일들.add(rec['day'])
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
        차량 = _차량비글(f"{it['프로그램']} {it['가게']}") or ('주유' if not it['프로그램'] and re.search(r'주유소|셀프주유|주유량|유종', str(it.get('글', ''))) else None)
        if it.get('비프로그램') or (it['프로그램'] and is_non_program_expense(it['프로그램'])) or 차량:
            # 주차·주유·통행료는 그날 외부활동 비용으로 넣는다
            글자 = f"{it['프로그램']} {it['가게']} {차량 or ''}"
            if 차량비는_외부활동 and d and re.search(r'주차|주유|통행료|고속도로|하이패스|톨게이트', 글자):
                외부 = sorted({s_[2] for s_ in by_day.get(d, []) if re.search(r'외부활동|외부체험|\(외부\)|탐방|시장|볼링', s_[2]) and '강사' not in s_[2]},
                            key=lambda l: -len({s_[3] for s_ in by_day.get(d, []) if s_[2] == l}))
                if 외부:
                    it['확인서활동'] = 외부[0]
                    if not it['참여자']:
                        it['참여자'] = ', '.join(사람들(d, 외부[0]))
                    it['상태'] = it['상태'] or f"정상매칭({it['프로그램'] or '차량비'} → 그날 외부활동)"
                    continue
            if 송영_주유비_따로 and _송영차량비(글자):
                it['송영'] = _송영차량비(글자)
                it['확인서활동'] = it['송영']
                it['상태'] = it['상태'] or f"{it['송영']} (외부활동 없는 날 → 송영 서류로)"
                continue
            it['확인서활동'] = it['프로그램'] or 활동 or it['가게']
            it['상태'] = it['상태'] or '공통/비프로그램'
            continue
        t = _분(it['시간'])
        if d in 토요일들 and not 온라인:
            # 토요일은 하루 종일 한 활동이라, 그날 산 것(편의점·식당 등)도 기록지의 토요일 활동 이름으로 맞춰요
            from collections import Counter
            그날 = Counter(s_[2] for s_ in by_day.get(d, []))
            if 그날:
                이름 = 그날.most_common(1)[0][0]
                it['확인서활동'] = 이름
                if not it['참여자']:
                    it['참여자'] = ', '.join(사람들(d, 이름))
                it['상태'] = it['상태'] or '정상매칭(토요일 활동)'
                continue
        뒤날 = [dd for dd in range(d, d + 15)] if d else []
        찾은 = (None, None)
        if d:
            # ① 적힌 프로그램명 → 그날(온라인·예매는 뒤 2주 안)
            if 활동:
                찾은 = 날찾기([d] + (뒤날[1:] if (온라인 or it['출처'] == '지출엑셀' or it.get('예매')) else []), t, lambda l: 같은활동(l, 활동))
            # ② 가게 이름 ↔ 활동 이름
            if not 찾은[0] and it['가게']:
                찾은 = 날찾기([d] + (뒤날[1:] if 온라인 else []), t, lambda l: _같은말(it['가게'], l) > 0)
            # ③ 온라인 구매(쿠팡 등): 기록지엔 넣지 않고, 영수증 날짜 이후의 핑거푸드(또는 예술활동)로.
            #    참여자 = 영수증 날짜 이후 그 활동(핑거푸드/예술)이 기록지에 있는 아이 모두
            if not 찾은[0] and 온라인:
                글 = str(it.get('글', ''))
                예술말 = r'미술|그림|표현활동|예술|아트|공예|만들기|창의|그리기|꾸미기'
                음식말 = r'핑거푸드'
                n예 = len(re.findall(r'스크래치|도안|물감|색종이|크레파스|색연필|사인펜|스티커|점토|클레이|키트|도화지|캔버스|가위|반짝이|비즈|펠트|포스터|마스킹|테이프|스케치|디폼|공예|만들기|색칠|아크릴|글루', 글))
                n음 = len(re.findall(r'쌀|과자|초콜릿|치즈|계란|달걀|밀가루|부침가루|우유|소스|통조림|햄|빵|설탕|버터|떡|파스타|옥수수|감자|고기|소시지|음료|주스|케첩|마요|식용유|올리브|간장|참기름|소금|후추|라면|국수|김밥|과일|딸기|바나나|요거트|시럽|휘핑|kg', 글))
                if re.search(r'배추|김치|고춧가루|김장|무우|총각|젓갈|고무장갑', 글):
                    종류말 = r'김장'
                elif n예 > n음:
                    종류말 = 예술말
                else:
                    종류말 = 음식말
                뒤 = [dd for dd in range(d, 32) if by_day.get(dd)]
                후보 = []
                for dd in 뒤:
                    for lbl in dict.fromkeys(s[2] for s in by_day.get(dd, [])):
                        if re.search(종류말, lbl) and not (종류말 == 예술말 and re.search(r'요리|핑거|반찬|쿠킹|베이킹', lbl)):
                            sc = sum(1 for w in re.findall(r'[가-힣]{2,}', lbl.split('-')[-1]) if w in 글)
                            후보.append((-sc, dd, lbl))
                if not 후보 and 종류말 == 음식말:          # 핑거푸드가 없으면 요리 활동
                    for dd in 뒤:
                        for lbl in dict.fromkeys(s[2] for s in by_day.get(dd, [])):
                            if re.search(r'요리|나눔|쿠킹|베이킹', lbl):
                                후보.append((0, dd, lbl))
                if 후보:
                    후보.sort()
                    dd0, lbl0 = 후보[0][1], 후보[0][2]
                    # 참여자: 넣은 활동의 앞 이름(핑거푸드, 표현활동 …)이 기록지에 들어간 아이만
                    머리 = re.sub(r'\(.*?\)|\s', '', lbl0.split('-')[0]) or lbl0
                    if '김장' in lbl0 or re.search(r'외부|탐방|체험', 머리):
                        머리 = '김장' if '김장' in lbl0 else re.sub(r'\s', '', lbl0.split('-', 1)[-1])
                    아이들 = sorted({s_[3] for dd in 뒤 for s_ in by_day.get(dd, []) if 머리 in re.sub(r'\s', '', s_[2])})
                    it['확인서활동'] = lbl0
                    if not it['참여자']:
                        it['참여자'] = ', '.join(아이들)
                    it['상태'] = it['상태'] or f"정상매칭(온라인 구매 → {m}/{dd0} {lbl0} · 참여자는 {m}/{d} 이후 기록지에 '{머리}' 글자가 있는 아이)"
                    if not it.get('사진'):
                        it['상태'] += ' · 사진 없음'
                    continue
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
        if it.get('예매미정'):
            # 미리 산 입장권·예약은 결제 시각의 센터 활동으로 넣지 않아요
            it['확인서활동'] = 활동 or it['가게']
            it['상태'] = '확인필요(어느 나들이 입장권인지 적어 주세요)'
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
        나들이 = [s_ for s_ in cand if is_true_ext_outing(s_[2])]
        if cand and 활동 and 나들이 and classify_store_type(f"{it['프로그램']} {it['가게']}"):
            이름 = 나들이[0][2]                                   # 나들이 중에 들른 가게 → 그 나들이 활동
            사람 = sorted({s[3] for s in cand if s[2] == 이름})
            상태 = '정상매칭(나들이 중 가게)'
        elif cand and 활동:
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


def _도장맞추기(pic, data, 칸폭=4543):
    """결재칸 도장 그림 크기를 그림 비율에 맞게 (칸 안에 들어가게)"""
    pw, ph = _jpeg크기(data)
    if not pw or not ph:
        return
    ow, oh = pw * 75, ph * 75
    r = min((칸폭 - 449) / ow, 4800 / oh)
    dw, dh = int(ow * r), int(oh * r)
    pic.find(_HP + 'orgSz').attrib.update(width=str(ow), height=str(oh))
    pic.find(_HP + 'curSz').attrib.update(width=str(dw), height=str(dh))
    pic.find(_HP + 'rotationInfo').attrib.update(centerX=str(dw // 2), centerY=str(dh // 2))
    pic.find(_HP + 'renderingInfo').find(_HC + 'scaMatrix').attrib.update(e1=f'{dw / ow:.6f}', e5=f'{dh / oh:.6f}')
    ir = pic.find(_HP + 'imgRect')
    for k, (x, y) in zip(('pt0', 'pt1', 'pt2', 'pt3'), ((0, 0), (ow, 0), (ow, oh), (0, oh))):
        ir.find(_HC + k).attrib.update(x=str(x), y=str(y))
    pic.find(_HP + 'imgClip').attrib.update(left='0', top='0', right=str(ow), bottom=str(oh))
    pic.find(_HP + 'imgDim').attrib.update(dimwidth=str(ow), dimheight=str(oh))
    pic.find(_HP + 'sz').attrib.update(width=str(dw), height=str(dh))
    pic.find(_HP + 'pos').set('horzOffset', str(max(0, (칸폭 - 282 - dw) // 2)))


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


def 확인서_만들기(out_path, yr, m, items, 송영=None, 주간=False):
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
    서비스글 = ('방과후활동' if 송영 == '방과후' else '주간활동') if 송영 else ''
    if 송영:
        for t in sec1.iter(_HP + 't'):
            if t.text == '방과후 지출 내역 확인서':
                t.text = f'{서비스글} 송영서비스 지출 내역 확인서'
        # '수입' 줄은 송영 확인서에는 없어요
        for tbl in sec1.iter(_HP + 'tbl'):
            for tr in list(tbl.findall(_HP + 'tr')):
                if any((t.text or '') == '수입' for t in tr.iter(_HP + 't')):
                    tbl.remove(tr)
                    tbl.set('rowCnt', str(len(tbl.findall(_HP + 'tr'))))
    if 주간 and not 송영:
        for t in sec1.iter(_HP + 't'):
            if t.text == '방과후 지출 내역 확인서':
                t.text = '주간활동 지출 내역 확인서'
    if 수입_금액 and not 송영:
        for t in sec1.iter(_HP + 't'):
            if t.text == '원':
                t.text = f'{int(수입_금액):,}원'; break
    new = ET.Element(sec1.tag, sec1.attrib)
    for ch in list(sec1):
        new.append(ch)
    stamp = b['_stamp']
    pic_tpl = deepcopy(pic_tpl)                 # 영수증 사진용 틀 (도장 크기를 바꿔도 영향 없게)
    if os.path.exists('담당자도장.png'):          # 홈페이지에서 올린 담당 도장
        stamp = open('담당자도장.png', 'rb').read()
        _도장맞추기(next(sec2.iter(_HP + 'pic')), stamp)
    bins = [('BinData/image1.png', stamp, 'image1', 'image/png')]
    if os.path.exists('시설장도장.png'):          # 센터장 칸 도장
        도장2 = open('시설장도장.png', 'rb').read()
        담당pic = next(sec2.iter(_HP + 'pic'))
        for tc in sec2.iter(_HP + 'tc'):
            ad = tc.find(_HP + 'cellAddr')
            if ad is not None and ad.get('colAddr') == '2' and ad.get('rowAddr') == '1':
                run = next(tc.iter(_HP + 'run'), None)
                if run is not None:
                    pic2 = deepcopy(담당pic)
                    pic2.find(_HC + 'img').set('binaryItemIDRef', 'image2')
                    _도장맞추기(pic2, 도장2, 4711)
                    run.insert(0, pic2)
                    if run.find(_HP + 't') is None:
                        ET.SubElement(run, _HP + 't')
                    bins.append(('BinData/image2.png', 도장2, 'image2', 'image/png'))
                break
    nid, iid = 1300000000, 200000000
    for k, it in enumerate(쓸):
        page = deepcopy(sec2)
        재료 = _재료비인가(it) if not 송영 else False
        if 송영:
            내용 = it.get('송영') or '송영차량 주유비'
            for t in page.iter(_HP + 't'):
                if t.text == '■' or (t.text and '프로그램비 □ 프로그램 재료비' in t.text):
                    t.text = 내용 if t.text == '■' else ''
                elif t.text and '5. 프로그램명' in t.text:
                    t.text = f'     5. 내    용 : {내용}'
                elif t.text and '6. 참여이용자' in t.text:
                    t.text = '     6. 참여이용자 : '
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
    hpf = hpf.replace('<opf:title>방과후 지출 내역 확인서</opf:title>',
                      f'<opf:title>{"광진 " + 서비스글 + " 송영서비스" if 송영 else ("광진주간" if 주간 else "광진방과후")} {m}월 지출 내역 확인서</opf:title>')
    hpf = re.sub(r'<opf:meta name="ModifiedDate" content="text">[^<]*</opf:meta>',
                 '<opf:meta name="ModifiedDate" content="text">' + datetime.datetime.utcnow().strftime('%Y-%m-%dT%H:%M:%SZ') + '</opf:meta>', hpf)
    extra = ''.join(f'<opf:item id="{i}" href="{p}" media-type="{mt}" isEmbeded="1"/>' for p, _, i, mt in bins[1:])
    hpf = hpf.replace('</opf:manifest>', extra + '</opf:manifest>')
    prv = f'{서비스글 + " 송영서비스 " if 송영 else "방과후 "}지출 내역 확인서<재활상담복지센터 사회적협동조합 광진구점>\r\n<날짜><{범위}>\r\n<총액><{tot:,}원>'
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
    return len(쓸), tot, sum(1 for x in bins[1:] if not x[0].startswith('BinData/image2.png') or not os.path.exists('시설장도장.png'))


# ==================== 송영 서류 (제공현황 · 차량운행일지 · 송영 지출내역확인서) ====================
def _송영_원본읽기(path, m):
    """바우처 엑셀에서 송영 결제와 본 서비스 결제를 날짜별로 읽어요 (그룹 단가 계산용 금액·등급 포함)."""
    wb = safe_load_wb(path, data_only=True)
    sn = 시트_찾기(wb, m)
    ws = wb[sn]
    rows = list(ws.iter_rows(values_only=True))
    hi = None
    for i, r in enumerate(rows[:15]):
        cs = [re.sub(r'\s+', '', str(c or '')) for c in r]
        if '대상자명' in cs and any('서비스유형' == c for c in cs):
            hi = i; break
    if hi is None:
        return []
    H = [re.sub(r'\s+', '', str(c or '')) for c in rows[hi]]

    def col(*names):
        for n in names:
            for j, h in enumerate(H):
                if h == n:
                    return j
        for n in names:
            for j, h in enumerate(H):
                if n in h:
                    return j
        return None
    c_n, c_s, c_t = col('대상자명'), col('제공인력명', '제공인력'), col('서비스유형')
    c_st, c_en = col('시작시간(월/일/분)', '시작시간'), col('종료시간(월/일/분)', '종료시간')
    c_h = col('서비스제공시간합계', '총시간')
    c_a = col('승인금액(C=A+B)', '총금액', '승인금액')
    c_g = col('대상자등급', '대상자인원')
    c_k, c_why = col('결제구분'), col('일괄결제(사유)', '소급사유')
    c_ret = col('반납구분')
    c_dir = next((j for j, h in enumerate(H) if h in ('등하원', '등원/하원', '등원하원', '등·하원', '등원/하원구분', '송영방향', '방향', '등하원구분')), None)
    out = []
    for r in rows[hi + 1:]:
        nm = str(r[c_n] or '').strip() if c_n is not None else ''
        if not nm or nm in ('합계', '소계', '총계', 'None'):
            continue
        if c_ret is not None and '반납' in str(r[c_ret] or ''):
            continue
        st = str(r[c_st] or '') if c_st is not None else ''
        mm = re.search(r'(\d{1,2})[-/.](\d{1,2})\s+(\d{1,2}):(\d{2})', st)
        if not mm or int(mm.group(1)) != m:
            continue
        en = str(r[c_en] or '') if c_en is not None else ''
        me = re.search(r'(\d{1,2}):(\d{2})\s*$', en)
        hv = str(r[c_h] or '0').strip() if c_h is not None else '0'
        if re.fullmatch(r'0\d{3,4}', hv):
            h = int(hv[:-2]) + int(hv[-2:]) / 60
        else:
            h = _num(hv)
        row_j = any('주간활동' in str(x or '') for x in r)
        if (사업_고르기 == '방과후' and row_j) or (사업_고르기 == '주간' and not row_j):
            continue
        out.append(dict(이름=nm, 인력=str(r[c_s] or '').strip() if c_s is not None else '',
                        유형=str(r[c_t] or '').strip(), 날=int(mm.group(2)),
                        시작=int(mm.group(3)) * 60 + int(mm.group(4)),
                        끝=(int(me.group(1)) * 60 + int(me.group(2))) if me else None,
                        시간=round(h, 2), 금액=_num(r[c_a]) if c_a is not None else 0,
                        등급=str(r[c_g] or '') if c_g is not None else '',
                        소급=bool((c_k is not None and '일괄' in str(r[c_k] or '')) or (c_why is not None and str(r[c_why] or '').strip() not in ('', 'None'))),
                        방향칸=('등원' if '등' in str(r[c_dir] or '') else '하원' if '하' in str(r[c_dir] or '') else '') if c_dir is not None else ''))
    return out


def _송영_그룹(rows, 종류):
    """그룹유형: 1시간 단가로 찾고, 못 찾으면 등급 글자로."""
    단가표 = 송영_그룹단가.get(종류, {})
    표 = []
    for r in rows:
        if r['시간'] > 0 and r['금액'] > 0:
            u = r['금액'] / r['시간']
            best = min(단가표.items(), key=lambda kv: abs(kv[1] - u)) if 단가표 else None
            if best and abs(best[1] - u) < 120:
                표.append(best[0]); continue
        g = r['등급']
        if '집중' in g or '1인' in g:
            표.append('1인집중')
        else:
            mm = re.search(r'(\d)\s*인', g)
            if mm:
                표.append(f'{mm.group(1)}인그룹')
    if not 표:
        return None
    return max(set(표), key=표.count)


def _송영_줄들(raw, 종류, m, 점검):
    """아이·방향·1회 시간별로 송영 줄을 만들어요."""
    본 = {}
    for r in raw:
        if '송영' not in r['유형'] and '인정' not in r['유형']:
            본.setdefault((r['이름'], r['날']), []).append(r)
    trips = []
    for r in raw:
        if '송영' not in r['유형']:
            continue
        고정 = 송영_방향.get(f"{r['이름']} {m}/{r['날']}") or 송영_방향.get(r['이름'])
        if 고정 in ('등원', '하원'):
            방향 = 고정
        elif r.get('방향칸'):
            방향 = r['방향칸']           # 바우처 엑셀에 손으로 적은 등원/하원 칸
        else:
            day = 본.get((r['이름'], r['날']), [])
            if r['소급'] or not day:
                방향 = '하원'
            else:
                s0 = min(x['시작'] for x in day)
                방향 = '등원' if r['시작'] <= s0 + 10 else '하원'
        trips.append(dict(r, 방향=방향))
    trips.sort(key=lambda t: (t['이름'], t['날'], t['시작']))
    return trips


def _시간글(h):
    h = round(h, 2)
    return (f'{int(h)}' if abs(h - int(h)) < 1e-9 else f'{h:g}') + '시간'


_요일 = '월화수목금토일'


# ---- hwpx 조각 ----
_LS = '<hp:linesegarray><hp:lineseg textpos="0" vertpos="0" vertsize="1000" textheight="1000" baseline="850" spacing="600" horzpos="0" horzsize="0" flags="393216" /></hp:linesegarray>'


def _x(s):
    return str(s).replace('&', '&amp;').replace('<', '&lt;').replace('>', '&gt;')


class _모양:
    """header.xml 에 칸 테두리·글자 모양을 덧붙여요."""
    def __init__(self, header):
        self.h = header
        self.bf, self.cp, self.pp = {}, {}, {}
        self.nbf = max(int(x) for x in re.findall(r'<hh:borderFill id="(\d+)"', header)) + 1
        self.ncp = max(int(x) for x in re.findall(r'<hh:charPr id="(\d+)"', header)) + 1
        self.npp = max(int(x) for x in re.findall(r'<hh:paraPr id="(\d+)"', header)) + 1
        self.add_bf, self.add_cp, self.add_pp = [], [], []
        self.pp_tpl = re.search(r'<hh:paraPr id="20".*?</hh:paraPr>', header, re.S).group(0)
        self.cp_tpl = re.search(r'<hh:charPr id="14".*?</hh:charPr>', header, re.S).group(0)

    def 테두리(self, l=1, r=1, t=1, b=1, fill=None):
        k = (l, r, t, b, fill)
        if k not in self.bf:
            def side(n, w):
                return (f'<hh:{n}Border type="NONE" width="0.1 mm" color="#000000" />' if not w else
                        f'<hh:{n}Border type="SOLID" width="{"0.4 mm" if w == 2 else "0.12 mm"}" color="#000000" />')
                
            x = (f'<hh:borderFill id="{self.nbf}" threeD="0" shadow="0" centerLine="NONE" breakCellSeparateLine="0">'
                 '<hh:slash type="NONE" Crooked="0" isCounter="0" /><hh:backSlash type="NONE" Crooked="0" isCounter="0" />'
                 + side('left', l) + side('right', r) + side('top', t) + side('bottom', b) +
                 '<hh:diagonal type="SOLID" width="0.1 mm" color="#000000" />'
                 + (f'<hc:fillBrush><hc:winBrush faceColor="{fill}" hatchColor="#999999" alpha="0" /></hc:fillBrush>' if fill else '')
                 + '</hh:borderFill>')
            self.add_bf.append(x); self.bf[k] = self.nbf; self.nbf += 1
        return self.bf[k]

    def 글자(self, size=10, bold=False):
        k = (size, bold)
        if k not in self.cp:
            x = self.cp_tpl
            x = re.sub(r'<hh:charPr id="\d+" height="\d+"', f'<hh:charPr id="{self.ncp}" height="{int(size * 100)}"', x)
            x = re.sub(r'<hh:fontRef [^>]*/>', '<hh:fontRef hangul="0" latin="0" hanja="0" japanese="0" other="0" symbol="0" user="0" />', x)
            if not bold:
                x = x.replace('<hh:bold />', '')
            self.add_cp.append(x); self.cp[k] = self.ncp; self.ncp += 1
        return self.cp[k]

    def 문단(self, align='CENTER', sp=130):
        k = (align, sp)
        if k not in self.pp:
            x = self.pp_tpl
            x = re.sub(r'<hh:paraPr id="\d+"', f'<hh:paraPr id="{self.npp}"', x)
            x = x.replace('horizontal="CENTER"', f'horizontal="{align}"')
            x = x.replace('type="PERCENT" value="160"', f'type="PERCENT" value="{sp}"')
            self.add_pp.append(x); self.pp[k] = self.npp; self.npp += 1
        return self.pp[k]

    def 결과(self):
        h = self.h

        def put(h, tag, items):
            if not items:
                return h
            m_ = re.search(rf'<hh:{tag} itemCnt="(\d+)">', h)
            n = int(m_.group(1)) + len(items)
            h = h[:m_.start()] + f'<hh:{tag} itemCnt="{n}">' + h[m_.end():]
            end = h.index(f'</hh:{tag}>')
            return h[:end] + ''.join(items) + h[end:]
        h = put(h, 'borderFills', self.add_bf)
        h = put(h, 'charProperties', self.add_cp)
        h = put(h, 'paraProperties', self.add_pp)
        return h


class _표:
    _id = 1500000000

    def __init__(self, 모양, widths):
        self.s, self.w = 모양, widths
        self.cells, self.heights = [], []

    def 줄(self, h):
        self.heights.append(h); return len(self.heights) - 1

    def 칸(self, r, c, 글='', cs=1, rs=1, size=10, bold=False, fill=None, align='CENTER', bd=(1, 1, 1, 1), pic=None):
        self.cells.append(dict(r=r, c=c, 글=글, cs=cs, rs=rs, size=size, bold=bold, fill=fill, align=align, bd=bd, pic=pic))

    def xml(self, 그림=None):
        _표._id += 3
        s = self.s
        W = sum(self.w)
        H = sum(self.heights)
        out = [f'<hp:tbl id="{_표._id}" zOrder="{_표._id % 1000}" numberingType="TABLE" textWrap="TOP_AND_BOTTOM" textFlow="BOTH_SIDES" lock="0" '
               f'dropcapstyle="None" pageBreak="CELL" repeatHeader="0" rowCnt="{len(self.heights)}" colCnt="{len(self.w)}" cellSpacing="0" '
               f'borderFillIDRef="{s.테두리(0, 0, 0, 0)}" noAdjust="0"><hp:sz width="{W}" widthRelTo="ABSOLUTE" height="{H}" heightRelTo="ABSOLUTE" protect="0" />'
               '<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" vertRelTo="PARA" horzRelTo="COLUMN" '
               'vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0" /><hp:outMargin left="0" right="0" top="0" bottom="0" />'
               '<hp:inMargin left="140" right="140" top="140" bottom="140" />']
        for r in range(len(self.heights)):
            out.append('<hp:tr>')
            for c_ in sorted([c for c in self.cells if c['r'] == r], key=lambda c: c['c']):
                w = sum(self.w[c_['c']:c_['c'] + c_['cs']])
                h = sum(self.heights[c_['r']:c_['r'] + c_['rs']])
                bf = s.테두리(*c_['bd'], fill=c_['fill'])
                cp = s.글자(c_['size'], c_['bold'])
                pp = s.문단(c_['align'], 130)
                lines = str(c_['글']).split('\n') if c_['글'] != '' else ['']
                ps = []
                for i, ln in enumerate(lines):
                    inner = f'<hp:run charPrIDRef="{cp}"><hp:t>{_x(ln)}</hp:t></hp:run>' if ln else f'<hp:run charPrIDRef="{cp}" />'
                    if i == 0 and c_['pic'] and 그림:
                        gx = 그림(c_['pic'])
                        if gx:
                            inner = f'<hp:run charPrIDRef="{cp}">{gx}<hp:t /></hp:run>'
                    ps.append(f'<hp:p id="2147483648" paraPrIDRef="{pp}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">{inner}{_LS}</hp:p>')
                out.append(f'<hp:tc name="" header="0" hasMargin="1" protect="0" editable="0" dirty="0" borderFillIDRef="{bf}">'
                           '<hp:subList id="" textDirection="HORIZONTAL" lineWrap="BREAK" vertAlign="CENTER" linkListIDRef="0" linkListNextIDRef="0" '
                           'textWidth="0" textHeight="0" hasTextRef="0" hasNumRef="0">' + ''.join(ps) + '</hp:subList>'
                           f'<hp:cellAddr colAddr="{c_["c"]}" rowAddr="{c_["r"]}" /><hp:cellSpan colSpan="{c_["cs"]}" rowSpan="{c_["rs"]}" />'
                           f'<hp:cellSz width="{w}" height="{h}" /><hp:cellMargin left="141" right="141" top="60" bottom="60" /></hp:tc>')
            out.append('</hp:tr>')
        out.append('</hp:tbl><hp:t />')
        return ''.join(out)


def _문단(모양, 안, 쪽나눔=False, align='CENTER', size=10, bold=False):
    pp = 모양.문단(align, 130)
    cp = 모양.글자(size, bold)
    return (f'<hp:p id="0" paraPrIDRef="{pp}" styleIDRef="0" pageBreak="{1 if 쪽나눔 else 0}" columnBreak="0" merged="0">'
            f'<hp:run charPrIDRef="{cp}">{안}</hp:run>{_LS}</hp:p>')


def _글문단(모양, 글, size=10, bold=False, align='LEFT', 쪽나눔=False):
    return _문단(모양, f'<hp:t>{_x(글)}</hp:t>' if 글 else '', 쪽나눔, align, size, bold)


def _결재표(모양, 제목, 날짜글, 그림):
    t = _표(모양, [39400, 6300, 6300])
    t.줄(1900); t.줄(900); t.줄(3300)
    t.칸(0, 0, 제목, rs=2, size=15, bold=True, bd=(2, 2, 2, 0))
    t.칸(0, 1, '담당자', size=9, bd=(2, 1, 2, 1))
    t.칸(0, 2, '시설장', size=9, bd=(1, 2, 2, 1))
    t.칸(1, 1, '', rs=2, pic='담당', bd=(2, 1, 1, 2))
    t.칸(1, 2, '', rs=2, pic='시설장', bd=(1, 2, 1, 2))
    t.칸(2, 0, 날짜글, size=10, bold=True, bd=(2, 2, 0, 2))
    return t.xml(그림)


def 송영서류_만들기(out_path, yr, m, 종류, trips, 점검):
    """제공현황 1쪽 + 아이·방향마다 차량운행일지. 반환: (쪽수, 총시간, 총비용)"""
    b = _번들()
    모양 = _모양(b['header_xml'])
    stamp_tpl = re.search(r'<hp:pic .*?</hp:pic>', b['page2_xml'], re.S).group(0)
    n_pic = [0]

    도장들 = {}
    for 누구, 파일, iid in (('담당', '담당자도장.png', 'image1'), ('시설장', '시설장도장.png', 'image2')):
        if os.path.exists(파일):
            data = open(파일, 'rb').read()
            pw, ph = _jpeg크기(data)
            if pw and ph:
                도장들[누구] = (iid, data, pw, ph)

    def 도장(누구='담당'):
        if 누구 not in 도장들:
            return ''
        iid, _, pw, ph = 도장들[누구]
        n_pic[0] += 1
        ow, oh = pw * 75, ph * 75
        r = min(3300 / ow, 3300 / oh)
        cw, ch = max(1, int(ow * r)), max(1, int(oh * r))
        x = re.sub(r'<hp:pic id="\d+"', f'<hp:pic id="{1600000000 + n_pic[0]}"', stamp_tpl)
        x = re.sub(r'instid="\d+"', f'instid="{1700000000 + n_pic[0]}"', x)
        x = re.sub(r'<hp:orgSz width="\d+" height="\d+" />', f'<hp:orgSz width="{ow}" height="{oh}" />', x)
        x = re.sub(r'<hp:curSz width="\d+" height="\d+" />', f'<hp:curSz width="{cw}" height="{ch}" />', x)
        x = re.sub(r'<hp:sz width="\d+" widthRelTo="ABSOLUTE" height="\d+"', f'<hp:sz width="{cw}" widthRelTo="ABSOLUTE" height="{ch}"', x)
        x = re.sub(r'centerX="\d+" centerY="\d+"', f'centerX="{cw // 2}" centerY="{ch // 2}"', x)
        x = re.sub(r'<hc:scaMatrix e1="[^"]+"', f'<hc:scaMatrix e1="{cw / ow:.6f}"', x)
        x = re.sub(r'(<hc:scaMatrix [^>]*?e5=")[^"]+"', lambda mm: mm.group(1) + f'{ch / oh:.6f}"', x)
        x = re.sub(r'binaryItemIDRef="\w+"', f'binaryItemIDRef="{iid}"', x)
        for a, v in (('pt1', (ow, 0)), ('pt2', (ow, oh)), ('pt3', (0, oh))):
            x = re.sub(rf'<hc:{a} x="\d+" y="\d+" />', f'<hc:{a} x="{v[0]}" y="{v[1]}" />', x)
        x = re.sub(r'<hp:imgClip [^>]*/>', f'<hp:imgClip left="0" right="{ow}" top="0" bottom="{oh}" />', x)
        x = re.sub(r'<hp:imgDim [^>]*/>', f'<hp:imgDim dimwidth="{ow}" dimheight="{oh}" />', x)
        x = re.sub(r'<hp:pos [^>]*/>', '<hp:pos treatAsChar="1" affectLSpacing="0" flowWithText="1" allowOverlap="0" holdAnchorAndSO="0" '
                   'vertRelTo="PARA" horzRelTo="COLUMN" vertAlign="TOP" horzAlign="LEFT" vertOffset="0" horzOffset="0" />', x)
        return x

    서비스 = '방과후 활동서비스' if 종류 == '방과후' else '주간활동서비스'
    날짜글 = f'{yr}년 {m:02d}월'
    말일 = calendar.monthrange(yr, m)[1]
    # 아이·방향·1회시간 묶음
    묶음 = {}
    for t in trips:
        묶음.setdefault((t['이름'], t['방향'], t['시간']), []).append(t)
    이름들 = list(dict.fromkeys(t['이름'] for t in trips))
    그룹 = {nm: (송영_아이그룹.get(nm) or _송영_그룹([t for t in trips if t['이름'] == nm], 종류) or '') for nm in 이름들}
    단가표 = 송영_그룹단가.get(종류, {})
    줄들 = []
    for (nm, 방향, h1), ts in sorted(묶음.items(), key=lambda kv: (이름들.index(kv[0][0]), kv[0][1] != '등원', kv[0][2])):
        주소 = 송영_주소.get(nm, '')
        if not 주소 and (nm, None, '송영 주소가 없어요. 송영 설정의 [아이별 주소]에 넣어 주세요') not in 점검:
            점검.append((nm, None, '송영 주소가 없어요. 송영 설정의 [아이별 주소]에 넣어 주세요'))
        집 = 주소 or f'{nm} 거주지'
        장소 = f'{집}\n→{송영_기관이름}' if 방향 == '등원' else f'{송영_기관이름}\n→{집}'
        구분 = '거주지→\n제공기관' if 방향 == '등원' else '제공기관\n→거주지'
        합 = round(h1 * len(ts), 2)
        g = 그룹[nm]
        단가 = 단가표.get(g, 0)
        if not 단가:
            점검.append((nm, None, f'그룹유형({g or "모름"}) 단가를 몰라서 비용을 0원으로 적었어요'))
        실제 = int(round(sum(x['금액'] for x in ts)))
        비용 = 실제 if (송영_비용 == '결제금액' and 실제 > 0) else int(round(합 * 단가))
        줄들.append(dict(이름=nm, 방향=방향, 구분=구분, 장소=장소, 산출=f'{int(round(h1 * 60))}분x{len(ts)}회(편도)', 합=합, 단가=단가, 비용=비용))
    총시간 = round(sum(z['합'] for z in 줄들), 2)
    총비용 = sum(z['비용'] for z in 줄들)
    최대 = 송영_최대시간.get(종류)
    if 최대:
        for nm in 이름들:
            s_ = sum(z['합'] for z in 줄들 if z['이름'] == nm)
            if s_ > 최대:
                점검.append((nm, None, f'송영 {_시간글(s_)} — 한 달 최대 인정시간 {최대}시간을 넘어요'))

    body = []
    # ---------- ① 제공현황 ----------
    body.append(_문단(모양, _결재표(모양, f'{서비스} 송영서비스 제공현황', 날짜글, 도장)))
    body.append(_글문단(모양, '', size=4))
    W = [3400, 500, 5900, 8000, 200, 13800, 9400, 2700, 7900]
    t = _표(모양, W)
    회색, 진회색, 더진 = '#EFEFEF', '#D8D8D8', '#B8B8B8'
    r = t.줄(2300)
    t.칸(r, 0, '이용자명', cs=3, fill=회색, bold=True)
    t.칸(r, 3, ', '.join(이름들), cs=3, size=10)
    t.칸(r, 6, '그룹유형 / 급여유형', cs=2, fill=회색, bold=True)
    gs = '/'.join(dict.fromkeys(g for g in 그룹.values() if g))
    t.칸(r, 8, f'{gs}/\n{송영_급여유형.get(종류, "")}', size=9)
    r = t.줄(1900); t.칸(r, 0, '송영서비스 제공 내역', cs=9, fill=진회색, bold=True)
    r = t.줄(2000)
    for c, cs_, 글 in ((0, 1, '연번'), (1, 2, '구분'), (3, 1, '일시 및 시간'), (4, 2, '장소'), (6, 2, '산출내역'), (8, 1, '송영시간')):
        t.칸(r, c, 글, cs=cs_, fill=회색, bold=True)
    n_rows = max(5, len(줄들))
    for i in range(n_rows):
        z = 줄들[i] if i < len(줄들) else None
        r = t.줄(3000)
        t.칸(r, 0, str(i + 1) if z else '')
        t.칸(r, 1, z['구분'] if z else '', cs=2, size=9)
        t.칸(r, 3, f'{m}.1~{m}.{말일}' if z else '', size=9)
        t.칸(r, 4, z['장소'] if z else '', cs=2, size=9)
        t.칸(r, 6, z['산출'] if z else '', cs=2, size=9)
        t.칸(r, 8, _시간글(z['합']) if z else '', size=9)
    r = t.줄(2600)
    t.칸(r, 0, '총 송영서비스 이용시간', cs=8, fill=회색, bold=True)
    t.칸(r, 8, _시간글(총시간), bold=True, bd=(2, 2, 2, 2))
    r = t.줄(2200); t.칸(r, 0, '송영서비스 시간 및 비용', cs=9, fill=더진, bold=True)
    r = t.줄(2000)
    for c, cs_, 글 in ((0, 2, '연번'), (2, 1, '구분'), (3, 2, '제공시간'), (5, 2, '산출내역*'), (7, 2, '비용')):
        t.칸(r, c, 글, cs=cs_, fill=회색, bold=True)
    for i in range(max(4, len(줄들))):
        z = 줄들[i] if i < len(줄들) else None
        r = t.줄(1900)
        t.칸(r, 0, str(i + 1) if z else '', cs=2)
        t.칸(r, 2, '바우처' if z else '', size=9)
        t.칸(r, 3, _시간글(z['합']) if z else '', cs=2, size=9)
        t.칸(r, 5, f"{_시간글(z['합'])}*{z['단가']:,}원" if z else '', cs=2, size=9)
        t.칸(r, 7, f"{z['비용']:,}원" if z else '', cs=2, size=9)
    r = t.줄(2000)
    t.칸(r, 0, '', cs=7)
    t.칸(r, 7, f'{총비용:,}원', cs=2, bold=True, bd=(2, 2, 2, 2))
    body.append(_문단(모양, t.xml(도장)))
    단가글 = ', '.join(f'{k}({v:,}원)' for k, v in 단가표.items())
    for 글 in ('* 산출내역= 바우처 제공시간x그룹단가', '※ 분 단위는 절사 및 송영시간으로 인정하지 않음', f'※ 그룹단가 : {단가글}',
              (f'※ 방과후활동서비스 송영 최대 인정시간 : {최대}시간' if 종류 == '방과후'
               else f'※ 급여유형 관계없이 최대 월 {최대}시간까지 인정(농어촌 지역 제공기관의 경우 최대 월 33시간까지 인정)')):
        body.append(_글문단(모양, 글, size=9))

    # ---------- ②③ 차량운행일지 (아이·방향마다, 20줄씩) ----------
    쪽수 = 1
    아이방향 = {}
    for t_ in trips:
        아이방향.setdefault((t_['이름'], t_['방향']), []).append(t_)
    for (nm, 방향), ts in sorted(아이방향.items(), key=lambda kv: (이름들.index(kv[0][0]), kv[0][1] != '등원')):
        ts = sorted(ts, key=lambda x: (x['날'], x['시작']))
        주소 = 송영_주소.get(nm, '') or f'{nm} 거주지'
        장소 = f'{주소}\n→{송영_기관이름}' if 방향 == '등원' else f'{송영_기관이름}\n→{주소}'
        for p0 in range(0, len(ts), 20):
            part = ts[p0:p0 + 20]
            쪽수 += 1
            body.append(_문단(모양, _결재표(모양, f'{서비스} 차량운행 일지', 날짜글, 도장), 쪽나눔=True))
            body.append(_글문단(모양, '', size=4))
            W2 = [3100, 6550, 6900, 12700, 5500, 4400, 4700, 4500, 3750]
            t = _표(모양, W2)
            r = t.줄(2000)
            t.칸(r, 0, '차량번호', cs=2, fill=회색, bold=True)
            t.칸(r, 2, 송영_차량번호, cs=3)
            t.칸(r, 5, '차종', cs=1, fill=회색, bold=True)
            t.칸(r, 6, 송영_차종, cs=3)
            r = t.줄(1900); t.칸(r, 0, f'{서비스} 차량운행 일지', cs=9, fill=진회색, bold=True)
            r = t.줄(2300)
            for c, 글 in enumerate(('연번', '일시', '탑승인원', '장소', '운행목적', '운전원', '동승자', '관리자\n확인', '비고')):
                t.칸(r, c, 글, fill=회색, bold=True, size=9)
            for i in range(20):
                x = part[i] if i < len(part) else None
                r = t.줄(2350)
                t.칸(r, 0, str(p0 + i + 1), size=9)
                if not x:
                    for c in range(1, 9):
                        t.칸(r, c, '')
                    continue
                d = datetime.date(yr, m, x['날'])
                운전, 동승 = (x['운전원'], x['동승자']) if '운전원' in x else _송영_사람(x['인력'])
                일시 = f"{m}.{x['날']}({_요일[d.weekday()]})"
                if x.get('계획시작') is not None:
                    일시 += f"\n{x['계획시작'] // 60:02d}:{x['계획시작'] % 60:02d}~{x['계획끝'] // 60:02d}:{x['계획끝'] % 60:02d}"
                t.칸(r, 1, 일시, size=9)
                t.칸(r, 2, f"{nm}{송영_탑승인원_뒤}", size=9)
                t.칸(r, 3, 장소, size=8)
                t.칸(r, 4, 방향, size=9)
                t.칸(r, 5, 운전, size=9)
                t.칸(r, 6, 동승, size=9)
                t.칸(r, 7, '')
                t.칸(r, 8, x.get('비고', ''), size=8)
            r = t.줄(2300)
            t.칸(r, 0, f'※ 본 서식은 {"방과후활동" if 종류 == "방과후" else "주간활동"} 제공 상황에 따라 변경하여 사용 가능\n※ 유류 영수증 등 증빙 첨부 가능',
                 cs=9, size=9, align='LEFT', bd=(0, 0, 1, 0))
            body.append(_문단(모양, t.xml(도장)))

    # ---------- 파일로 ----------
    sec1 = b['page1_xml']
    secpr = re.search(r'<hp:secPr .*?</hp:secPr>', sec1, re.S).group(0)
    secpr = re.sub(r'<hp:margin [^>]*/>', '<hp:margin header="2800" footer="2800" gutter="0" left="3700" right="3700" top="3400" bottom="2800" />', secpr)
    colpr = re.search(r'<hp:ctrl><hp:colPr [^>]*/></hp:ctrl>', sec1)
    colpr = colpr.group(0) if colpr else ''
    ns_open = re.match(r'(<\?xml[^>]*\?>\s*<hs:sec[^>]*>)', sec1).group(1)
    첫 = (f'<hp:p id="0" paraPrIDRef="{모양.문단("LEFT", 100)}" styleIDRef="0" pageBreak="0" columnBreak="0" merged="0">'
         f'<hp:run charPrIDRef="{모양.글자(2)}">{secpr}{colpr}</hp:run>{_LS}</hp:p>')
    sec_xml = ns_open + 첫 + ''.join(body) + '</hs:sec>'
    header = 모양.결과()
    hpf = b['content_hpf'].replace('<opf:title>방과후 지출 내역 확인서</opf:title>', f'<opf:title>{서비스} 송영서비스 {m}월</opf:title>')
    hpf = hpf.replace('<opf:item id="image1" href="BinData/image1.png" media-type="image/png" isEmbeded="1"/>',
                      ''.join(f'<opf:item id="{iid}" href="BinData/{iid}.png" media-type="image/png" isEmbeded="1"/>' for iid, _, _, _ in 도장들.values()))
    prv = f'{서비스} 송영서비스 제공현황 {날짜글}\r\n이용자: {", ".join(이름들)}\r\n총 {_시간글(총시간)} · {총비용:,}원'
    with zipfile.ZipFile(out_path, 'w') as zf:
        zi = zipfile.ZipInfo('mimetype'); zi.compress_type = zipfile.ZIP_STORED
        zf.writestr(zi, b'application/hwp+zip')

        def w(nm, data):
            zi = zipfile.ZipInfo(nm); zi.compress_type = zipfile.ZIP_DEFLATED
            zf.writestr(zi, data if isinstance(data, bytes) else data.encode('utf-8'))
        w('version.xml', b['version_xml'])
        w('Contents/header.xml', header)
        for 누구, (iid, data, _, _) in 도장들.items():
            zi = zipfile.ZipInfo(f'BinData/{iid}.png'); zi.compress_type = zipfile.ZIP_STORED
            zf.writestr(zi, data)
        w('Contents/section0.xml', sec_xml)
        w('Preview/PrvText.txt', prv)
        w('settings.xml', b['settings_xml'])
        w('META-INF/container.rdf', b['container_rdf'])
        w('Contents/content.hpf', hpf)
        w('META-INF/container.xml', b['container_xml'])
        w('META-INF/manifest.xml', b['manifest_xml'])
    return 쪽수, 총시간, 총비용


def _송영_사람(결제인력):
    """(운전원, 동승자) — 운전원은 그날 송영을 결제한 선생님, 동승자는 센터장(설정)."""
    return (결제인력 or '').strip(), (송영_동승자 or '').strip()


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

# ---- 활동서비스 결제표 (송영 날짜·시간·등하원) ----
_요일글 = ['월', '화', '수', '목', '금', '토', '일']
_시간범위 = re.compile(r'(\d{1,2})\s*시\s*(?:(\d{1,2})\s*분)?\s*[-~∼]\s*(\d{1,2})\s*시\s*(?:(\d{1,2})\s*분)?')


def _결제표_시트(wb, m):
    for ws in wb.worksheets:
        글 = ' '.join(str(c or '') for r in ws.iter_rows(min_row=1, max_row=4, values_only=True) for c in r)
        if '결제표' in 글 and re.search(rf'(?<!\d){m}\s*월', 글):
            return ws
    for ws in wb.worksheets:
        if re.search(rf'(?<!\d)0?{m}\s*월', ws.title):
            return ws
    return wb.worksheets[0] if len(wb.worksheets) == 1 else None


def 결제표인가(path):
    try:
        wb = safe_load_wb(path, data_only=True)
        for ws in wb.worksheets[:6]:
            글 = ' '.join(str(c or '') for r in ws.iter_rows(min_row=1, max_row=6, values_only=True) for c in r)
            if '결제표' in 글 and ('이용자' in 글 or '제공인력' in 글):
                return True
    except Exception:
        pass
    return False


def 결제표_송영읽기(path, m, yr):
    """결제표의 송영 줄에서 아이마다 [날짜, 시작분, 끝분, 방향]을 읽어요."""
    wb = safe_load_wb(path, data_only=True)
    ws = _결제표_시트(wb, m)
    if ws is None:
        return [], '결제표에서 그달 시트를 찾지 못했어요'
    합침 = {}
    for rg in ws.merged_cells.ranges:
        for r in range(rg.min_row, rg.max_row + 1):
            for c in range(rg.min_col, rg.max_col + 1):
                합침[(r, c)] = (rg.min_row, rg.min_col, rg.max_row, rg.max_col)

    def 값(r, c):
        v = ws.cell(r, c).value
        return '' if v is None else str(v).strip()

    def 범위(r, c):
        return 합침.get((r, c), (r, c, r, c))
    # 요일 머리줄
    머리 = None
    for r in range(1, min(ws.max_row, 15) + 1):
        cols = {}
        for c in range(1, ws.max_column + 1):
            v = re.sub(r'\s+', '', 값(r, c))
            if v in _요일글[:6] and v not in cols:
                cols[v] = c
        if len(cols) >= 5:
            머리 = (r, cols); break
    if not 머리:
        return [], '결제표에서 월~토 칸을 찾지 못했어요'
    hr, cols = 머리
    이름열 = None
    for c in range(1, min(ws.max_column, 6) + 1):
        if '이용자' in 값(hr, c):
            이름열 = c; break
    이름열 = 이름열 or 1
    요일칸 = {}
    for 요, c in cols.items():
        a = 범위(hr, c)
        요일칸[_요일글.index(요)] = list(range(a[1], a[3] + 1))
    첫요일열 = min(min(v) for v in 요일칸.values())
    out, 메모 = [], []
    seen = set()
    for r in range(hr + 1, ws.max_row + 1):
        for c in range(이름열, 첫요일열):
            v = 값(r, c)
            if '송영' not in v or (r, c) in seen:
                continue
            a = 범위(r, c)
            seen.add((a[0], a[1]))
            if (a[0], a[1]) != (r, c):
                continue
            방향 = '등원' if '등원' in v else ('하원' if '하원' in v else '')
            # 아이 이름: 이름 칸(합친 칸)이 이 줄을 덮는 것, 없으면 위로 가장 가까운 이름
            nm = ''
            for rr in range(a[0], hr, -1):
                s0 = 범위(rr, 이름열)
                t = re.sub(r'\(.*?\)|\s+', '', 값(s0[0], s0[1]))
                t = re.sub(r'[^가-힣]', '', t)
                if 2 <= len(t) <= 4 and t not in ('일반', '송영', '이용자명'):
                    nm = t; break
            if not nm:
                continue
            r0, r1 = a[0], a[2]
            for 요, cl in 요일칸.items():
                날들 = []
                for rr in range(r0 - 1, r1 + 1):     # 날짜 줄은 송영 칸 바로 위 줄에 있을 때도 있어요
                    for cc in cl:
                        s0 = 범위(rr, cc)
                        if (s0[0], s0[1]) != (rr, cc):
                            continue
                        t = 값(rr, cc)
                        if not t:
                            continue
                        tm = _시간범위.search(t)
                        if tm:
                            if rr < r0:
                                continue
                            sh, sm, eh, em = (int(x or 0) for x in tm.groups())
                            for d in 날들:
                                try:
                                    dt = datetime.date(yr, m, d)
                                except ValueError:
                                    continue
                                if dt.weekday() != 요:
                                    메모.append(f'{nm} {m}/{d}: 결제표 {_요일글[요]}요일 칸인데 실제는 {_요일글[dt.weekday()]}요일이에요')
                                out.append(dict(이름=nm, 날=d, 시작=sh * 60 + sm, 끝=eh * 60 + em, 방향=방향))
                            continue
                        t2 = re.sub(r'\([^)]*\)', ' ', t)
                        if re.fullmatch(r'[\d\s,./·]+', t2.strip() or 'x'):
                            날들 = [int(x) for x in re.findall(r'\d{1,2}', t2) if 1 <= int(x) <= 31]
    # 같은 날 같은 아이 중복 제거
    uniq = {}
    for o in out:
        uniq[(o['이름'], o['날'], o['시작'])] = o
    return sorted(uniq.values(), key=lambda o: (o['이름'], o['날'], o['시작'])), '; '.join(dict.fromkeys(메모))


def _결제표_맞추기(trips, 계획, m, 점검):
    """바우처 송영 결제(실제로 결제된 날)에 결제표의 시간·등하원을 붙여요.
       결제표엔 있는데 결제가 없는 날, 결제는 있는데 결제표에 없는 날은 점검표에 알려요."""
    by = {}
    for p in 계획:
        by.setdefault((p['이름'], p['날']), []).append(p)
    쓴 = set()
    for t in trips:
        cands = [p for p in by.get((t['이름'], t['날']), []) if id(p) not in 쓴]
        if cands:
            p = cands[0]
            if len(cands) > 1:     # 같은 날 등원·하원 둘 다 있으면 결제 시각에 가까운 것
                p = min(cands, key=lambda q: abs(q['시작'] - t['시작']))
            쓴.add(id(p))
            t['계획시작'], t['계획끝'] = p['시작'], p['끝']
            if p['방향'] and not 송영_방향.get(t['이름']) and not t.get('방향칸') and not 송영_방향.get(f"{t['이름']} {m}/{t['날']}"):
                t['방향'] = p['방향']
            ph = round((p['끝'] - p['시작']) / 60, 2)
            if ph > 0 and abs(ph - t['시간']) > 0.01:
                점검.append((t['이름'], f"{m}/{t['날']}", f"결제표 송영 {_시간글(ph)}인데 바우처는 {_시간글(t['시간'])} 결제됐어요 (서류는 결제된 시간으로)"))
        else:
            same = [p for p in 계획 if p['이름'] == t['이름']]
            if same:
                p = min(same, key=lambda q: abs(q['시작'] - t['시작']))
                t['계획시작'], t['계획끝'] = p['시작'], p['시작'] + int(round(t['시간'] * 60))
                if p['방향'] and not 송영_방향.get(t['이름']) and not t.get('방향칸') and not 송영_방향.get(f"{t['이름']} {m}/{t['날']}"):
                    t['방향'] = p['방향']
            if same:
                점검.append((t['이름'], f"{m}/{t['날']}", '결제표에 없는 날인데 송영 결제가 있어요 (서류에 넣었어요. 시간은 결제표의 같은 아이 송영 시간으로)'))
            elif (t['이름'], None, '결제표에 이 아이 송영 줄이 없어요 (송영 시각·등하원은 바우처 결제 시각으로 정했어요)') not in 점검:
                점검.append((t['이름'], None, '결제표에 이 아이 송영 줄이 없어요 (송영 시각·등하원은 바우처 결제 시각으로 정했어요)'))
    결제날 = {(t['이름'], t['날']) for t in trips}
    for p in 계획:
        if (p['이름'], p['날']) not in 결제날:
            점검.append((p['이름'], f"{m}/{p['날']}", '결제표엔 송영이 있는데 바우처 송영 결제가 없어요 (서류에 안 넣었어요)'))
    return trips


def 송영_실행(files, vrows, yr, m, kw, items, children, 점검, out):
    종류 = 사업_고르기 if 사업_고르기 in ('방과후', '주간') else ('주간' if kw == '주간' else '방과후')
    점검[:] = [z for z in 점검 if '시간표' not in str(z[2]) and '안전교육' not in str(z[2])]   # 기록지용 알림은 송영 서류엔 필요 없어요
    raw = _송영_원본읽기(files['바우처'], m)
    trips = _송영_줄들(raw, 종류, m, 점검)
    if not trips:
        raise SystemExit(f'{m}월 바우처 엑셀에 {사업_고르기 + " " if 사업_고르기 in ("방과후", "주간") else ""}송영서비스 결제가 없어요.')
    for t in trips:
        if t['소급']:
            점검.append((t['이름'], f"{m}/{t['날']}", f"[추가 확인 필요] 송영 일괄결제(소급) — 결제 선생님 {t['인력']}"))
    if files.get('결제표'):
        계획, 메모 = 결제표_송영읽기(files['결제표'], m, yr)
        있는이름 = {r_['이름'] for r_ in raw}
        계획 = [p for p in 계획 if p['이름'] in 있는이름]      # 고른 사업(방과후/주간) 바우처에 있는 아이만
        if 메모:
            점검.append(('(결제표)', None, 메모))
        print(f'결제표 송영: {len(계획)}회 (아이 {len({p["이름"] for p in 계획})}명)')
        trips = _결제표_맞추기(trips, 계획, m, 점검)
    else:
        점검.append(('(결제표)', None, '활동서비스 결제표가 없어서 송영 시간·등하원은 바우처 결제 시각으로 정했어요. 결제표도 같이 올려 주세요'))
    # 송영을 동승자(센터장)가 결제한 날은 그날 결제내역이 있는 다른 선생님 중 한 명을 동승자로
    import random as _r
    그날사람 = {}
    for r_ in raw:
        if r_['인력']:
            그날사람.setdefault(r_['날'], set()).add(r_['인력'])
    바꾼 = []
    예외쓴 = {}

    def 그날동승(d):
        for e in (송영_동승자_예외 or []):
            try:
                a = datetime.date.fromisoformat(str(e.get('시작'))[:10])
                b = datetime.date.fromisoformat(str(e.get('끝') or e.get('시작'))[:10])
                if a <= datetime.date(yr, m, d) <= b and str(e.get('동승자') or '').strip():
                    예외쓴.setdefault(str(e['동승자']).strip(), set()).add(d)
                    return str(e['동승자']).strip()
            except Exception:
                continue
        return (송영_동승자 or '').strip()
    for t in trips:
        운 = (t['인력'] or '').strip()
        동 = 그날동승(t['날'])
        if 동 and 운 == 동:
            후보 = sorted(그날사람.get(t['날'], set()) - {운})
            if 후보:
                동 = _r.Random(f"{yr}-{m}-{t['날']}-{t['이름']}").choice(후보)
                바꾼.append(f"{m}/{t['날']} {t['이름']} → {동}")
            else:
                동 = ''
                점검.append((t['이름'], f"{m}/{t['날']}", f'송영을 {운} 선생님이 결제했는데 그날 결제한 다른 선생님이 없어서 동승자 칸을 비웠어요'))
        t['운전원'], t['동승자'] = 운, 동
    if 바꾼:
        점검.append(('(동승자)', None, "⚠ 운전원(송영 결제한 선생님)과 동승자가 같은 사람이라, 그날 결제내역이 있는 다른 선생님을 동승자로 넣었어요: " + ', '.join(바꾼)))
        print(f"⚠ 운전원과 동승자가 같은 날 {len(바꾼)}회 → 그날 결제한 다른 선생님으로 바꿨어요 (점검표 '동승자' 줄)")
    for 사람, 날들 in 예외쓴.items():
        점검.append(('(동승자)', None, f"휴가 예외: {', '.join(f'{m}/{d}' for d in sorted(날들))} 은 동승자를 {사람} 선생님으로 넣었어요"))
    차지출 = sorted([it for it in items if not it['빼기'] and it.get('송영')], key=lambda x: (x['날짜'] or '', x['시간'] or ''))
    for it in 차지출:
        try:
            d = int(it['날짜'][8:10]) if it['날짜'][5:7] == f'{m:02d}' else None
        except Exception:
            d = None
        글 = '주유비(증빙첨부)' if '주유' in it['송영'] else '차량정비비(증빙첨부)'
        same = [t for t in trips if t['날'] == d]
        if same:
            for t in same:
                if 글 not in t.get('비고', ''):
                    t['비고'] = (t.get('비고', '') + ' ' + 글).strip()
        else:
            점검.append(('(송영 지출)', it['날짜'], f"{it['금액']:,}원 {it['가게']}: 그날 송영이 없어요. 송영 지출에 넣었는데 맞는지 봐 주세요"))
    이름 = '광진방과후' if 종류 == '방과후' else '광진주간'
    서류 = os.path.join(out, f'{이름}_{m}월_송영서비스제공현황_차량운행일지.hwpx')
    쪽, 총시간, 총비용 = 송영서류_만들기(서류, yr, m, 종류, trips, 점검)
    print(f'송영서비스 제공현황 · 차량운행일지 {쪽}쪽 · 송영 {_시간글(총시간)} · {총비용:,}원')
    추가 = [['송영 제공현황·운행일지(한글) 받기', 서류, os.path.basename(서류)]]
    if 차지출:
        지출경로 = os.path.join(out, f'{이름}_{m}월_송영서비스_지출내역확인서.hwpx')
        n_i, tot, n_p = 확인서_만들기(지출경로, yr, m, 차지출, 송영=종류)
        print(f'송영 지출내역확인서: {n_i}건 · 총 {tot:,}원 · 사진 {n_p}장')
        추가.append(['송영 지출내역확인서(한글) 받기', 지출경로, os.path.basename(지출경로)])
    else:
        print('이번 달은 송영차량 주유·정비 지출이 없어서 송영 지출내역확인서는 만들지 않았어요')
    # 점검표 + 송영 목록
    wc = openpyxl.Workbook(); s1 = wc.active; s1.title = '확인할 점'
    s1.append(['누구', '날짜', '내용'])
    for a, b_, c in 점검:
        s1.append([a, b_ or '', c])
    _표_꾸미기(s1, [14, 12, 90])
    s2 = wc.create_sheet('송영 목록')
    s2.append(['이용자', '날짜', '방향', '시간', '결제표 시각', '결제 선생님', '운전원', '동승자', '비고', '소급결제'])
    for t in sorted(trips, key=lambda x: (x['이름'], x['날'])):
        운, 동 = (t['운전원'], t['동승자']) if '운전원' in t else _송영_사람(t['인력'])
        시각 = (f"{t['계획시작'] // 60:02d}:{t['계획시작'] % 60:02d}~{t['계획끝'] // 60:02d}:{t['계획끝'] % 60:02d}" if t.get('계획시작') is not None else '')
        s2.append([t['이름'], f"{m}/{t['날']}", t['방향'], t['시간'], 시각, t['인력'], 운, 동, t.get('비고', ''), 'O' if t['소급'] else ''])
    _표_꾸미기(s2, [10, 9, 7, 7, 13, 12, 10, 10, 18, 9])
    점검경로 = os.path.join(out, '점검표.xlsx')
    wc.save(점검경로)
    요약 = []
    for nm in dict.fromkeys(t['이름'] for t in trips):
        ts = [t for t in trips if t['이름'] == nm]
        요약.append(dict(아동=nm, 담당=ts[0]['인력'], 서비스일수=len({t['날'] for t in ts}), 인정일수=0,
                       총시간=round(sum(t['시간'] for t in ts), 2), 외부시간=0, 통과=True))
    print(f'\n끝! 송영 이용자 {len(요약)}명 · 송영 {len(trips)}회 · 확인할 점 {len(점검)}건')
    return dict(월=m, 아동수=len(요약), 전체파일=서류, 점검표=점검경로, 요약=요약, 추가파일=추가[1:],
                지출=[{k: (os.path.basename(v) if k == '사진' and v else v) for k, v in it.items() if k in ('날짜', '시간', '가게', '금액', '참여자', '상태', '사진', '확인서활동', '빼기')} for it in 차지출])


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
    달들 = [mm for mm in range(1, 13) if 시트_찾기(wb_v, mm)]
    m = int(처리할_월 or 0)
    if not m:
        for mm in reversed(달들):
            rr, _ = 바우처_읽기(files['바우처'], mm)
            if rr and any(r['대상자명'] for r in rr):
                m = mm; break
    if 사업_고르기 in ('방과후', '주간'):
        print(f'바우처 엑셀에서 {사업_고르기} 결제만 골라 써요')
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
    if 송영_서류:
        return 송영_실행(files, vrows, yr, m, kw, items, children, 점검, out)
    서류 = [str(x) for x in (출력_서류 or ['기록지', '지출'])]
    기록지_출력 = '기록지' in 서류 or not any(x in 서류 for x in ('기록지', '지출'))
    지출_출력 = '지출' in 서류 or not any(x in 서류 for x in ('기록지', '지출'))
    전체 = None
    if 기록지_출력:
        if kw == '주간':
            wb_o = 주간_양식_만들기(m, yr, base_hrs, children)
            전체 = os.path.join(out, f'광진주간_{m}월_활동계획및기록지종합.xlsx')
        else:
            wb_tpl = safe_load_wb(get_embedded_template_bytes())
            wb_o = generate_month_record_plan_wb(wb_tpl, m, yr, base_svc, base_hrs, children)
            전체 = os.path.join(out, f'광진방과후_{m}월_활동계획서_및_기록지.xlsx')
        wb_o.save(전체)
    else:
        print('계획서·기록지는 안 만들었어요 (지출청구서만 골랐어요)')
    if not 지출_출력:
        print('지출청구서는 안 만들었어요 (계획서·기록지만 골랐어요)')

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
    if 지출_출력:
        wx.save(표경로)

    확인서경로 = None
    쓸 = [it for it in items if not it['빼기'] and not it.get('송영')] if 지출_출력 else []
    if 지출_출력 and not 쓸:
        print('※ 지출청구서에 넣을 영수증이 없어요. 영수증 사진이나 지출 엑셀을 같이 올려 주세요')
    n_song = sum(1 for it in items if not it['빼기'] and it.get('송영'))
    if n_song:
        print(f"송영차량 주유·정비 {n_song}건은 외부활동이 없는 날이라 이 확인서에서 뺐어요 → '송영' 칸에서 송영 지출내역확인서로 나와요")
    if 쓸:
        확인서경로 = os.path.join(out, f"광진{'주간' if kw == '주간' else '방과후'}_{m}월_지출내역확인서.hwpx")
        n_i, tot, n_p = 확인서_만들기(확인서경로, yr, m, 쓸, 주간=(kw == '주간'))
        print(f'지출내역확인서: {n_i}건 · 총 {tot:,}원 · 사진 {n_p}장')
    for it in (items if 지출_출력 else []):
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
    추가 = [['지출 확인표 엑셀 받기', 표경로, f'지출확인표_{m}월.xlsx']] if 지출_출력 else []
    if 확인서경로:
        추가.insert(0, ['지출내역확인서(한글) 받기', 확인서경로, os.path.basename(확인서경로)])
    return dict(월=m, 아동수=len(children), 전체파일=전체, 점검표=점검경로, 요약=요약, 추가파일=추가,
                지출=[{k: (os.path.basename(v) if k == '사진' and v else v) for k, v in it.items() if k in ('날짜', '시간', '가게', '금액', '참여자', '상태', '사진', '확인서활동', '빼기')} for it in (items if 지출_출력 else [])])


if __name__ == '__main__':
    main()
