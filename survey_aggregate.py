# -*- coding: utf-8 -*-
"""
적극행정 활성화 설문조사 집계 스크립트
=====================================

입력 : 지역별 시트로 구분된 설문 원자료 xlsx
출력 : 문항별 집계 결과 xlsx
        - 문항설명           : 문항 정의 / 결측·무응답·비해당 판정 기준
        - 전체집계           : 지역 구분 없는 문항별 빈도·비율
        - 지역별_빈도        : (문항 x 보기) 행 / 지역 열, 빈도
        - 지역별_비율        : (문항 x 보기) 행 / 지역 열, 비율(%)

결측 처리 원칙(설문 문항 특성 기반)
  1) 분기(skip)문항 (A2-1, A2-2, B2-1)
        - 라우팅 조건에 해당하지 않는 응답자의 공란 -> '비해당' (결측 아님)
        - 조건에 해당하나 비운 경우            -> '무응답'
  2) 서술형 문항 (A4, B4, C5, D5자유의견)
        - 공란은 설문 특성상 자연스러운 '무응답' (결측 아님)
  3) 그 외 필수 문항
        - 공란은 '결측'
  4) '기타(주관식)' : 숫자코드 대신 자유기재 텍스트 / 정의 외 숫자 -> 해당 문항의 '기타'로 집계
"""

import os
import sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from collections import Counter, OrderedDict

# ---------------------------------------------------------------------------
# 0. 입출력 경로
#    ▶ 여기 두 값을 본인 파일 경로에 맞게 직접 수정하면 됩니다.
#    ▶ 명령행 인자로 넘기면(예: python analyze_survey.py 원자료.xlsx 결과.xlsx)
#      그 값이 우선 적용됩니다. (Jupyter/Colab 등에서 잘못된 argv가 들어오는 경우를
#      막기 위해, .xlsx 로 끝나는 실제 값일 때만 덮어씁니다.)
# ---------------------------------------------------------------------------
IN_PATH = "설문결과_원자료.xlsx"            # ← 원자료(입력) 파일 경로
OUT_PATH = "적극행정_설문_집계결과.xlsx"     # ← 집계결과(출력) 파일 경로


def _arg(idx):
    """명령행 인자가 .xlsx 로 끝나는 실제 값일 때만 반환."""
    if len(sys.argv) > idx:
        v = (sys.argv[idx] or "").strip()
        if v.lower().endswith(".xlsx"):
            return v
    return None


IN_PATH = _arg(1) or IN_PATH
OUT_PATH = _arg(2) or OUT_PATH

# 데이터 컬럼 순서 (원자료 헤더 기준)
DATA_COLS = ['구분', '자치단체', '설문참여자', '소속기관코드',
             'A1', 'A2', 'A2-1', 'A2-2', 'A3', 'A4',
             'B1', 'B2', 'B2-1', 'B3', 'B4',
             'C1', 'C2', 'C3', 'C4', 'C5',
             'D1-가', 'D1-나', 'D1-다', 'D1-라', 'D1-마', 'D1-바',
             'D2', 'D3', 'D4', 'EQ1', 'EQ2', 'EQ3']

# ---------------------------------------------------------------------------
# 1. 문항 메타데이터
#    type : single(단일선택) / multi(복수응답) / open(서술형)
#    options : 정의된 보기코드 -> 라벨
#    etc  : True 면 정의 외 값/텍스트를 '기타'로 흡수
#    base : None(전체) 또는 분기조건 함수 -> 해당 안되면 '비해당'
# ---------------------------------------------------------------------------
AWARE = OrderedDict([(1, '들어본 적 있으며 대부분 잘 앎'),
                     (2, '들어본 적 있으며 일부 내용 앎'),
                     (3, '들어본 적 있으며 대략적 내용만 앎'),
                     (4, '들어본 적 있으나 내용은 잘 모름'),
                     (5, '들어본 적 없음')])
SCALE5 = OrderedDict([(1, '매우 그렇다'), (2, '다소 그렇다'), (3, '보통이다'),
                      (4, '별로 그렇지 않다'), (5, '전혀 그렇지 않다')])


def q(code, title, qtype, options=None, etc=False, base=None, section=''):
    return dict(code=code, title=title, type=qtype,
                options=OrderedDict(options or {}), etc=etc, base=base, section=section)


QUESTIONS = [
    # ---- A. 면책제도 ----
    q('A1', 'A1. 사전·사후 면책제도 인지도', 'single', AWARE, section='A.면책제도'),
    q('A2', 'A2. 사전컨설팅/적극행정위원회 활용 여부', 'single',
      {1: '사전컨설팅 활용', 2: '적극행정위원회 활용', 3: '각각 활용', 4: '활용한 적 없음'}, section='A.면책제도'),
    q('A2-1', 'A2-1. 활용하게 된 계기 (복수응답)', 'multi',
      {1: '상급자 등 내부 지시', 2: '기관 내부 해결 곤란', 3: '감사·징계 등 사후 면책', 4: '전담부서 수요제출 요청'},
      etc=True, base=lambda r: r.get('A2') in (1, 2, 3), section='A.면책제도'),
    q('A2-2', 'A2-2. 활용하지 않은 이유 (복수응답)', 'multi',
      {1: '제도 모름/신청방법 모름', 2: '감사·수사 우선타깃 우려', 3: '상급자·담당부서 반대', 4: '비밀유지 어려움'},
      etc=True, base=lambda r: r.get('A2') == 4, section='A.면책제도'),
    q('A3', 'A3. 사전컨설팅·적극행정위 운영방식 의견', 'single',
      {1: '현행 복수수단 운영 바람직', 2: '통합 일원화 필요', 3: '활용분야 분리 운영'},
      etc=True, section='A.면책제도'),
    q('A4', 'A4. 활용 관련 자유의견 (서술형)', 'open', section='A.면책제도'),
    # ---- B. 보호·지원제도 ----
    q('B1', 'B1. 보호·지원제도 인지도', 'single', AWARE, section='B.보호지원'),
    q('B2', 'B2. 책임보험/소송지원 활용 여부', 'single',
      {1: '책임보험 활용', 2: '소송지원 활용', 3: '각각 활용', 4: '활용한 적 없음'}, section='B.보호지원'),
    q('B2-1', 'B2-1. 활용하지 않은 이유 (복수응답)', 'multi',
      {1: '대상/지원내용 잘 모름', 2: '절차 복잡/이용방법 모름', 3: '실제 도움 확신 없음', 4: '해당 상황 미발생'},
      etc=True, base=lambda r: r.get('B2') == 4, section='B.보호지원'),
    q('B3', 'B3. 가장 부담되는 책임', 'single',
      {1: '감사상 책임', 2: '징계 등 인사상 책임', 3: '민사상 책임', 4: '형사상 책임', 5: '언론·민원 등 대외부담'},
      etc=True, section='B.보호지원'),
    q('B4', 'B4. 보호·지원 관련 자유의견 (서술형)', 'open', section='B.보호지원'),
    # ---- C. 인센티브 ----
    q('C1', 'C1. 우수공무원 선발·인센티브 제도 인지도', 'single', AWARE, section='C.인센티브'),
    q('C2', 'C2. 우수공무원 선정·인센티브 수혜 경험', 'single',
      {1: '있음', 2: '없음', 3: '잘 모르겠다'}, section='C.인센티브'),
    q('C3', 'C3. 현행 선발·인센티브 제도의 문제점 (복수응답)', 'multi',
      {1: '일반 업무성과에 대한 포상', 2: '결과 중심 포상', 3: '인센티브 수준 부족', 4: '1회성 포상으로 동기부여 부족'},
      etc=True, section='C.인센티브'),
    q('C4', 'C4. 마일리지 제도 활성화 개선사항 (복수응답)', 'multi',
      {1: '부서장의 마일리지 부여 활성화', 2: '포상 종류 확대', 3: '승진 가점 부여', 4: '제도 홍보 확대', 5: '근무평정 반영'},
      etc=True, section='C.인센티브'),
    q('C5', 'C5. 인센티브 관련 자유의견 (서술형)', 'open', section='C.인센티브'),
    # ---- D. 종합평가 ----
    q('D1-가', 'D1-가. 정부는 적극행정 활성화 노력 중', 'single', SCALE5, section='D.종합평가'),
    q('D1-나', 'D1-나. 정부 추진방안이 적정함', 'single', SCALE5, section='D.종합평가'),
    q('D1-다', 'D1-다. 공무원이 적극적 업무처리로 변화 중', 'single', SCALE5, section='D.종합평가'),
    q('D1-라', 'D1-라. 소극적 업무처리 행태가 줄고 있음', 'single', SCALE5, section='D.종합평가'),
    q('D1-마', 'D1-마. 향후 공직사회 긍정적 변화 기대', 'single', SCALE5, section='D.종합평가'),
    q('D1-바', 'D1-바. 제도적 지원 확대 필요', 'single', SCALE5, section='D.종합평가'),
    q('D2', 'D2. 적극행정을 하지 않는 이유 (복수응답)', 'multi',
      {1: '면책제도 실효성 신뢰 어려움', 2: '민·형사상 면책제도 미비', 3: '성과내기 쉬운 업무가 유리', 4: '업무부담 가중'},
      etc=True, section='D.종합평가'),
    # 데이터 컬럼 'D3' = 설문 D4 (가장 효과적인 방안, 복수응답 1~10)
    q('D3', 'D4. 적극행정 활성화 가장 효과적 방안 (복수응답)', 'multi',
      {1: '의사결정 지원제도 마련', 2: '감사·징계 단계 면책 활성화', 3: '수사·민형사 단계 면책 활성화',
       4: '파격적 보상', 5: '소극행정 엄벌', 6: '인식개선 교육 강화', 7: '조직문화 확산',
       8: '홍보 강화', 9: '우수사례 공유·확산'},
      etc=True, section='D.종합평가'),
    # 데이터 컬럼 'D4' = 설문 D5 (자유의견, 서술형)
    q('D4', 'D5. 적극행정 활성화·문화정착 자유의견 (서술형)', 'open', section='D.종합평가'),
    # ---- 통계분류 ----
    q('EQ1', 'EQ1. 성별', 'single', {1: '남자', 2: '여자'}, section='E.응답자특성'),
    q('EQ2', 'EQ2. 연령', 'single', {1: '20대', 2: '30대', 3: '40대', 4: '50대', 5: '60세 이상'}, section='E.응답자특성'),
    q('EQ3', 'EQ3. 직급', 'single',
      {1: '고위공무원', 2: '과장급', 3: '서기관', 4: '사무관', 5: '주무관'}, section='E.응답자특성'),
]
QMAP = {q['code']: q for q in QUESTIONS}

ETC_KEY = '기타(주관식)'
NA_KEY = '비해당'        # 분기에서 해당 없음
NR_KEY = '무응답'        # 응답대상이나 비움
MISS_KEY = '결측'        # 필수문항 무응답
RESP_KEY = '응답(작성)'  # 서술형 작성


# ---------------------------------------------------------------------------
# 2. 원자료 로드
# ---------------------------------------------------------------------------
def load_records(path):
    wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    regions, records = [], []
    for name in wb.sheetnames:
        if name == '총괄표':
            continue
        regions.append(name)
        ws = wb[name]
        for row in ws.iter_rows(min_row=2, values_only=True):
            if row[2] is None:            # 설문참여자 없으면 빈 행
                continue
            rec = {'__region__': name}
            for j, col in enumerate(DATA_COLS):
                v = row[j] if j < len(row) else None
                rec[col] = v
            # 단일선택 A2/B2 는 분기조건 판정을 위해 정수화
            for c in ('A2', 'B2'):
                rec[c] = to_int(rec.get(c))
            records.append(rec)
    wb.close()
    return regions, records


def to_int(v):
    if v is None:
        return None
    s = str(v).strip()
    return int(s) if s.isdigit() else None


def is_blank(v):
    return v is None or (isinstance(v, str) and v.strip() == '')


# ---------------------------------------------------------------------------
# 3. 한 응답자의 한 문항 값을 분류
#    반환: (분류딕셔너리 갱신용 토큰리스트, 상태)
#    상태 = 'valid' / NR_KEY / MISS_KEY / NA_KEY / RESP_KEY
# ---------------------------------------------------------------------------
def classify(meta, rec):
    raw = rec.get(meta['code'])
    blank = is_blank(raw)

    # (A) 서술형
    if meta['type'] == 'open':
        return ([], RESP_KEY if not blank else NR_KEY)

    # (B) 분기문항 비해당 판정
    if meta['base'] is not None and not meta['base'](rec):
        return ([], NA_KEY) if blank else ([], 'valid_na')  # 비해당인데 값이 있으면 일단 valid 처리

    # (C) 공란
    if blank:
        # 분기 대상이거나 일반 필수
        if meta['base'] is not None:
            return ([], NR_KEY)        # 응답대상인데 비움
        return ([], MISS_KEY)

    # (D) 값 파싱
    s = str(raw).strip()
    tokens = [t.strip() for t in s.split(';')] if meta['type'] == 'multi' else [s]
    keys = []
    for t in tokens:
        if t == '':
            continue
        if t.isdigit() and int(t) in meta['options']:
            keys.append(int(t))
        elif meta['etc']:
            keys.append(ETC_KEY)          # 텍스트 또는 정의 외 숫자 -> 기타
        else:
            keys.append(ETC_KEY)          # 안전망(정의 외 값)
    if not keys:
        return ([], MISS_KEY if meta['base'] is None else NR_KEY)
    # 복수응답은 동일 보기 중복 제거(한 사람이 같은 보기 2번 표기 방지)
    if meta['type'] == 'multi':
        keys = list(dict.fromkeys(keys))
    return (keys, 'valid')


# ---------------------------------------------------------------------------
# 4. 집계
#    agg[code][region] = {'opt':Counter, NR:int, MISS:int, NA:int,
#                         'resp':int(응답자수), 'sel':int(총선택수)}
# ---------------------------------------------------------------------------
def aggregate(regions, records):
    def blank_stat():
        return {'opt': Counter(), NR_KEY: 0, MISS_KEY: 0, NA_KEY: 0, RESP_KEY: 0,
                'resp': 0, 'sel': 0}
    agg = {q['code']: {r: blank_stat() for r in regions + ['전체']} for q in QUESTIONS}

    for rec in records:
        reg = rec['__region__']
        for meta in QUESTIONS:
            keys, status = classify(meta, rec)
            for target in (reg, '전체'):
                st = agg[meta['code']][target]
                if status in (NR_KEY, MISS_KEY, NA_KEY, RESP_KEY):
                    st[status] += 1
                if keys:
                    for k in keys:
                        st['opt'][k] += 1
                    st['resp'] += 1
                    st['sel'] += len(keys)
    return agg


# ---------------------------------------------------------------------------
# 5. 보기 키 순서 (정의 보기 -> 기타)
# ---------------------------------------------------------------------------
def option_keys(meta):
    keys = list(meta['options'].keys())
    if meta['etc']:
        keys.append(ETC_KEY)
    return keys


def opt_label(meta, key):
    if key == ETC_KEY:
        return '기타(주관식)'
    return f"{key}. {meta['options'][key]}"


def pct(n, d):
    return round(n / d * 100, 1) if d else 0.0


# ---------------------------------------------------------------------------
# 6. 엑셀 출력
# ---------------------------------------------------------------------------
HEAD_FILL = PatternFill('solid', fgColor='1F4E78')
SUB_FILL = PatternFill('solid', fgColor='D9E1F2')
SEC_FILL = PatternFill('solid', fgColor='FCE4D6')
HEAD_FONT = Font(color='FFFFFF', bold=True)
BOLD = Font(bold=True)
THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)


def style_header(ws, row, ncol):
    for c in range(1, ncol + 1):
        cell = ws.cell(row=row, column=c)
        cell.fill = HEAD_FILL
        cell.font = HEAD_FONT
        cell.alignment = CENTER
        cell.border = BORDER


def write_desc_sheet(wb):
    ws = wb.create_sheet('문항설명')
    ws.append(['집계 기준 안내'])
    ws['A1'].font = Font(bold=True, size=13)
    notes = [
        '',
        '※ 결측/무응답/비해당 판정 원칙',
        '  - 비해당 : 분기(skip)문항에서 응답 대상이 아닌 경우의 공란 (결측으로 보지 않음)',
        '             · A2-1 = A2를 1·2·3(활용)으로 답한 사람만 대상',
        '             · A2-2 = A2를 4(미활용)로 답한 사람만 대상',
        '             · B2-1 = B2를 4(미활용)로 답한 사람만 대상',
        '  - 무응답 : 서술형(A4·B4·C5·D5) 미작성, 또는 응답 대상이나 비운 경우 (정상 무응답)',
        '  - 결측   : 그 외 필수 문항의 공란',
        '  - 기타(주관식) : 숫자 보기 대신 자유 기재한 텍스트 또는 정의 외 값',
        '',
        '※ 비율 계산 기준',
        '  - 단일선택 : 유효응답(보기 선택) 합계 대비 %',
        '  - 복수응답 : 응답자 수 대비 % (중복응답으로 합계가 100%를 초과할 수 있음)',
        '  - 서술형   : 전체 응답자 대비 작성/무응답 비율',
        '',
    ]
    for n in notes:
        ws.append([n])
    ws.append(['문항코드', '문항내용', '유형', '응답대상(분기)', '보기 구성'])
    hr = ws.max_row
    style_header(ws, hr, 5)
    type_kr = {'single': '단일선택', 'multi': '복수응답', 'open': '서술형'}
    base_kr = {'A2-1': 'A2=1·2·3 응답자', 'A2-2': 'A2=4 응답자', 'B2-1': 'B2=4 응답자'}
    for m in QUESTIONS:
        opts = ' / '.join(opt_label(m, k) for k in option_keys(m)) if m['type'] != 'open' else '(자유기재)'
        ws.append([m['code'], m['title'], type_kr[m['type']],
                   base_kr.get(m['code'], '전체'), opts])
    for col, w in zip('ABCDE', (10, 40, 10, 18, 70)):
        ws.column_dimensions[col].width = w
    for r in range(hr, ws.max_row + 1):
        for c in range(1, 6):
            ws.cell(row=r, column=c).alignment = LEFT
            ws.cell(row=r, column=c).border = BORDER


def write_overall_sheet(wb, agg):
    ws = wb.create_sheet('전체집계')
    ws.append(['적극행정 활성화 설문 — 전체(지역 통합) 집계'])
    ws['A1'].font = Font(bold=True, size=13)
    ws.append([])
    header = ['구분', '문항', '유형', '보기', '빈도', '비율(%)']
    ws.append(header)
    style_header(ws, ws.max_row, len(header))

    type_kr = {'single': '단일선택', 'multi': '복수응답', 'open': '서술형'}
    cur_sec = None
    for m in QUESTIONS:
        st = agg[m['code']]['전체']
        if m['section'] != cur_sec:
            cur_sec = m['section']
            ws.append([cur_sec])
            r = ws.max_row
            ws.cell(r, 1).font = BOLD
            for c in range(1, 7):
                ws.cell(r, c).fill = SEC_FILL

        if m['type'] == 'open':
            base = st[RESP_KEY] + st[NR_KEY]
            ws.append([m['code'], m['title'], type_kr[m['type']], RESP_KEY, st[RESP_KEY], pct(st[RESP_KEY], base)])
            ws.append(['', '', '', NR_KEY, st[NR_KEY], pct(st[NR_KEY], base)])
            ws.append(['', '', '', '응답자 수', base, ''])
            continue

        valid = st['resp']                       # 보기 선택한(유효) 응답자/응답수
        denom = valid if m['type'] == 'multi' else sum(st['opt'].values())
        first = True
        for k in option_keys(m):
            cnt = st['opt'].get(k, 0)
            ws.append([m['code'] if first else '', m['title'] if first else '',
                       type_kr[m['type']] if first else '', opt_label(m, k), cnt, pct(cnt, denom)])
            first = False
        # 요약 행
        if m['type'] == 'multi':
            ws.append(['', '', '', '응답자 수(기준)', valid, ''])
            ws.append(['', '', '', '총 선택 수', st['sel'], ''])
        else:
            ws.append(['', '', '', '유효응답 합계', denom, ''])
        if m['base'] is not None:
            ws.append(['', '', '', NA_KEY + '(분기 제외)', st[NA_KEY], ''])
            ws.append(['', '', '', NR_KEY, st[NR_KEY], ''])
        else:
            miss = st[MISS_KEY]
            if miss:
                ws.append(['', '', '', MISS_KEY, miss, ''])

    _finish(ws, [10, 38, 10, 34, 12, 12], header_row=3)


def write_region_sheets(wb, regions, agg):
    cols = ['구분', '문항', '보기'] + regions + ['전체']
    ws_f = wb.create_sheet('지역별_빈도')
    ws_p = wb.create_sheet('지역별_비율')
    for ws, title in ((ws_f, '지역별 빈도'), (ws_p, '지역별 비율(%)')):
        ws.append([f'적극행정 활성화 설문 — {title}'])
        ws['A1'].font = Font(bold=True, size=13)
        ws.append([])
        ws.append(cols)
        style_header(ws, ws.max_row, len(cols))

    targets = regions + ['전체']
    for m in QUESTIONS:
        if m['type'] == 'open':
            rowf = [m['code'], m['title'], RESP_KEY]
            rowp = [m['code'], m['title'], RESP_KEY + ' 비율']
            for t in targets:
                st = agg[m['code']][t]
                base = st[RESP_KEY] + st[NR_KEY]
                rowf.append(st[RESP_KEY])
                rowp.append(pct(st[RESP_KEY], base))
            ws_f.append(rowf)
            ws_p.append(rowp)
            continue

        first = True
        for k in option_keys(m):
            rf = [m['code'] if first else '', m['title'] if first else '', opt_label(m, k)]
            rp = list(rf)
            for t in targets:
                st = agg[m['code']][t]
                denom = st['resp'] if m['type'] == 'multi' else sum(st['opt'].values())
                cnt = st['opt'].get(k, 0)
                rf.append(cnt)
                rp.append(pct(cnt, denom))
            ws_f.append(rf)
            ws_p.append(rp)
            first = False
        # 기준 응답자 수 행 (빈도 시트에만)
        base_row = [m['code'] if False else '', '', '응답자 수(기준)']
        for t in targets:
            st = agg[m['code']][t]
            base_row.append(st['resp'] if m['type'] == 'multi' else sum(st['opt'].values()))
        ws_f.append(base_row)

    widths = [10, 34, 30] + [9] * (len(targets))
    for ws in (ws_f, ws_p):
        _finish(ws, widths, header_row=3, freeze='D4')


def _finish(ws, widths, header_row=3, freeze=None):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w
    for r in range(header_row + 1, ws.max_row + 1):
        for c in range(1, len(widths) + 1):
            cell = ws.cell(row=r, column=c)
            cell.border = BORDER
            cell.alignment = LEFT if c <= 4 else Alignment(horizontal='center', vertical='center')
    ws.freeze_panes = freeze or f'A{header_row + 1}'


# ---------------------------------------------------------------------------
def main():
    if not os.path.isfile(IN_PATH):
        print('[오류] 입력 파일을 찾을 수 없습니다: %r' % IN_PATH)
        print('       코드 상단의 IN_PATH 값을 실제 원자료 경로로 수정하거나,')
        print('       실행 시 인자로 넘기세요:  python analyze_survey.py "원자료.xlsx" "결과.xlsx"')
        sys.exit(1)
    print(f'· 원자료 로딩: {IN_PATH}')
    regions, records = load_records(IN_PATH)
    print(f'· 지역 {len(regions)}개 / 응답자 {len(records):,}명')
    agg = aggregate(regions, records)

    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    write_desc_sheet(wb)
    write_overall_sheet(wb, agg)
    write_region_sheets(wb, regions, agg)
    wb.save(OUT_PATH)
    print(f'· 저장 완료: {OUT_PATH}')


if __name__ == '__main__':
    main()
