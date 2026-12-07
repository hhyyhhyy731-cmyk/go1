"""2학년 현대사회와 윤리 수행평가 채점표(평가 1 페임랩 + 평가 2 평화 논술)를 한 시트로 만든다.
usage: python3 grading/build_hyeondae.py 출력.xlsx
  명렬표: grading/roster_2_hyeondae.py, 평가 2 채점: grading/grades_hyeondae2.py (둘 다 저장소 제외)
"""
import os
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import grades_hyeondae1 as G1  # noqa: E402
import grades_hyeondae2 as G  # noqa: E402
import roster_2_hyeondae as R  # noqa: E402

FONT = '맑은 고딕'
thin = Side(style='thin', color='A6A6A6')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)
FILL_1, FILL_2, FILL_T, FILL_IN, GRAY = 'DDEBF7', 'E2EFDA', 'FFF2CC', 'FFFFE0', 'F2F2F2'
CIRCLED = '①②③④⑤⑥'


def font(**kw):
    return Font(name=FONT, size=kw.pop('size', 10), **kw)


def fill(c):
    return PatternFill('solid', start_color=c, end_color=c)


# 열 배치
C_ROOM, C_CLS, C_NO, C_NAME = 1, 2, 3, 4
C_P = 5                                  # 평가1 기준 ①~⑥: 5~10
C_PCNT, C_PSP, C_PSCORE = 11, 12, 13     # 충족, 처리, 점수
C_SET, C_A, C_B, C_DSP, C_DSCORE = 14, 15, 16, 17, 18
C_TOTAL, C_REASON, C_NOTE = 19, 20, 21
LAST = C_NOTE


def main_sheet(wb):
    ws = wb.active
    ws.title = '채점표'
    groups = [(C_ROOM, C_ROOM, '강의실', None), (C_CLS, C_CLS, '반', None), (C_NO, C_NO, '번호', None),
              (C_NAME, C_NAME, '이름', None),
              (C_P, C_PSCORE, '평가 1. 철학적 사고력에 기반한 페임랩하기 (30점)', FILL_1),
              (C_SET, C_DSCORE, '평가 2. 비판적 사고력 함양 프로젝트하기 — 평화 논술 (20점)', FILL_2),
              (C_TOTAL, C_TOTAL, '총점\n(50점)', FILL_T),
              (C_REASON, C_REASON, '감점 사유', None), (C_NOTE, C_NOTE, '확인 사항', None)]
    for a, b, text, color in groups:
        if a != b:
            ws.merge_cells(start_row=1, start_column=a, end_row=1, end_column=b)
        else:
            ws.merge_cells(start_row=1, start_column=a, end_row=2, end_column=a)
        ws.cell(1, a, text)
        for col in range(a, b + 1):
            for r in (1, 2):
                c = ws.cell(r, col)
                c.fill, c.border, c.font, c.alignment = fill(color or GRAY), BORDER, font(bold=True), CENTER
    sub = {C_PCNT: '충족', C_PSP: '처리', C_PSCORE: '점수', C_SET: '세트',
           C_A: '①개요\n(논제1+3)', C_B: '②논술\n(논제2)', C_DSP: '처리', C_DSCORE: '점수'}
    sub.update({C_P + i: CIRCLED[i] for i in range(6)})
    for col, text in sub.items():
        ws.cell(2, col, text)

    rows = [(room, c, n, name) for room, lst in R.ROOMS.items() for c, n, name in sorted(lst)]
    first = 3
    for i, (room, cls, no, name) in enumerate(rows):
        r = first + i
        g = G.G.get(name)
        ws.cell(r, C_ROOM, room)
        ws.cell(r, C_CLS, cls)
        ws.cell(r, C_NO, no)
        ws.cell(r, C_NAME, name)
        for col in list(range(C_P, C_P + 6)) + [C_PSP, C_DSP]:
            ws.cell(r, col).fill = fill(FILL_IN)
        p12, p3 = G1.P12.get(name), G1.P3.get(name)
        miss = {}
        if p12 is not None or p3 is not None:
            miss = {**(p12 or {}), **(p3 or {})}
            for k in range(6):
                ws.cell(r, C_P + k, 'X' if k + 1 in miss else 'O')
        p = f'{L(C_P)}{r}:{L(C_P + 5)}{r}'
        ws.cell(r, C_PCNT, f'=IF(COUNTA({p})=0,"",COUNTIF({p},"O"))')
        # 6개 30 … 1개 15, 0개·미제출 12, 장기결석 11
        ws.cell(r, C_PSCORE, f'=IF({L(C_PSP)}{r}="장기결석",11,IF({L(C_PCNT)}{r}="","",{L(C_PCNT)}{r}*3+12))')
        reasons, note = [], []
        for k in sorted(miss):
            reasons.append(f'[평가1-{CIRCLED[k - 1]}] {miss[k]} (-3)')
        if p12 is None and p3 is not None:
            note.append('페임랩1·2 활동지 미제출(제출한 페임랩3으로만 판단)')
        if p3 is None and p12 is not None:
            note.append('페임랩3 논술 미제출(제출한 페임랩1·2로만 판단)')
        note += G1.SRC.get(name, [])
        if g:
            s, a, ar, b, br, page = g
            ws.cell(r, C_SET, s)
            ws.cell(r, C_A, a).fill = fill(FILL_IN)
            ws.cell(r, C_B, b).fill = fill(FILL_IN)
            if a == b == 4:
                reasons.append(f'[평가2] {ar} → 미제출(백지) 처리, 기본점수 8점')
                ar = br = ''
            if ar:
                reasons.append(f'[평가2-①] {ar} (-{10 - a})')
            if br:
                reasons.append(f'[평가2-②] {br} (-{10 - b})')
            note.append(f'평화 논술 {page}쪽')
        ws.cell(r, C_DSCORE, f'=IF({L(C_DSP)}{r}="장기결석",7,IF(COUNT({L(C_A)}{r}:{L(C_B)}{r})=0,"",'
                             f'{L(C_A)}{r}+{L(C_B)}{r}))')
        ws.cell(r, C_TOTAL, f'=IF(OR({L(C_PSCORE)}{r}="",{L(C_DSCORE)}{r}=""),"",{L(C_PSCORE)}{r}+{L(C_DSCORE)}{r})')
        ws.cell(r, C_REASON, '\n'.join(reasons))
        ws.cell(r, C_NOTE, '\n'.join(note))
        for col in range(1, LAST + 1):
            c = ws.cell(r, col)
            c.border = BORDER
            c.font = font(bold=col in (C_TOTAL, C_PSCORE, C_DSCORE))
            c.alignment = LEFT if col in (C_REASON, C_NOTE) else CENTER
        lines = max(len(reasons), len(note), 1)
        if lines > 1:
            ws.row_dimensions[r].height = 15 * lines + 4
    last = first + len(rows) - 1

    avg = last + 1
    ws.cell(avg, C_NAME, '평균')
    for col in (C_PSCORE, C_A, C_B, C_DSCORE, C_TOTAL):
        ws.cell(avg, col, f'=IFERROR(ROUND(AVERAGE({L(col)}{first}:{L(col)}{last}),2),"")')
    for col in range(1, LAST + 1):
        c = ws.cell(avg, col)
        c.border, c.fill, c.font, c.alignment = BORDER, fill(GRAY), font(bold=True), CENTER

    dv_ox = DataValidation(type='list', formula1='"O,X"', allow_blank=True)
    dv_sp = DataValidation(type='list', formula1='"장기결석"', allow_blank=True)
    dv_ab = DataValidation(type='list', formula1='"10,8,6,4"', allow_blank=True)
    for dv in (dv_ox, dv_sp, dv_ab):
        ws.add_data_validation(dv)
    dv_ox.add(f'{L(C_P)}{first}:{L(C_P + 5)}{last}')
    dv_sp.add(f'{L(C_PSP)}{first}:{L(C_PSP)}{last}')
    dv_sp.add(f'{L(C_DSP)}{first}:{L(C_DSP)}{last}')
    dv_ab.add(f'{L(C_A)}{first}:{L(C_B)}{last}')
    red = fill('F8CBAD')
    ws.conditional_formatting.add(f'{L(C_P)}{first}:{L(C_P + 5)}{last}',
                                  CellIsRule(operator='equal', formula=['"X"'], fill=red))
    ws.conditional_formatting.add(f'{L(C_A)}{first}:{L(C_B)}{last}',
                                  CellIsRule(operator='lessThan', formula=['10'], fill=red))

    widths = {C_ROOM: 8, C_CLS: 4, C_NO: 5, C_NAME: 8, C_PCNT: 5, C_PSP: 8, C_PSCORE: 6, C_SET: 5,
              C_A: 9, C_B: 9, C_DSP: 8, C_DSCORE: 6, C_TOTAL: 7, C_REASON: 80, C_NOTE: 40}
    for col in range(1, LAST + 1):
        ws.column_dimensions[L(col)].width = widths.get(col, 4)
    ws.row_dimensions[1].height = 22
    ws.row_dimensions[2].height = 30
    ws.freeze_panes = ws.cell(3, C_P)
    ws.auto_filter.ref = f'A2:{L(LAST)}{last}'
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.print_title_rows = '1:2'


def guide_sheet(wb):
    ws = wb.create_sheet('채점 기준')
    rows = [
        ('2학년 현대사회와 윤리 수행평가 채점표 — 평가 1 페임랩(30점) + 평가 2 평화 논술(20점)', True),
        ('', False),
        ('■ 입력 방법', True),
        ('· 연노랑 칸만 입력하면 충족 수·점수·총점이 자동 계산됩니다.', False),
        ('· 평가 1: 페임랩1·2 활동지와 페임랩3 논술을 보고 ①~⑥에 O/X를 넣어 두었습니다. 고치면 점수가 바로 바뀝니다.', False),
        ('· 평가 2: ①, ② 칸 점수(10/8/6/4)를 고치면 합계가 바뀝니다. 감점 사유 칸은 직접 고쳐 주세요.', False),
        ('· 장기 미인정 결석 미응시자는 각 평가의 ‘처리’ 칸에서 장기결석 선택 → 평가 1은 11점, 평가 2는 7점.', False),
        ('', False),
        ('■ 평가 1. 페임랩 (충족 개수 × 3 + 12점: 6개 30 … 1개 15, 0개·미제출 12)', True),
        ('① 분배 정의 사상가(롤스·노직·왈처 등)의 정의관을 진로 분야의 공정성 쟁점과 연계해 탐구', False),
        ('② 분배 기준(능력·노력·필요) 및 국내외 분배 갈등 사례의 윤리적 물음·분석을 구조화 서식에 맞게 작성', False),
        ('③ 정부 공정 분배 정책을 평가하고 분배 정의 이론으로 정당화·비판하는 수행 계획서를 단계별로 작성', False),
        ('④ 정의로운 사회 모델 모색을 위해 청중을 고려한 적절한 질문지 작성', False),
        ('⑤ 자신의 주장을 담은 대본을 숙지하여 시선을 맞추며 효과적으로 전달', False),
        ('⑥ 전문용어를 지양하고 비판적·합리적 발화로 설득력 있게 전달', False),
        ('  → 활동지 대응: ①페임랩1 롤스·노직·왈처 정리표  ②페임랩2 분배 상황 선택·이유  ③페임랩2 정의의 3원칙', False),
        ('     ④페임랩1 고민되는 질문  ⑤페임랩3 주장이 분명한 서론·본론·결론 구조  ⑥페임랩3 분배 정의 사상을 근거로 한 설득', False),
        ('  → 한 활동지만 낸 학생은 낸 활동지로만 판단(안 낸 활동지 기준은 감점하지 않음, 확인 사항 칸에 표시).', False),
        ('  → ⑤는 원고지 반 쪽 안팎으로 구조가 없을 때, ⑥은 분량이 1쪽 안팎이면서 사상가를 근거로 쓰지 않았을 때만 감점.', False),
        ('', False),
        ('■ 평가 2. 평화 논술 (요소 ① + 요소 ②, 각 10/8/6/4점)', True),
        ('① 진로 연계 개요서 = 논제 1(제시문 사상가 칸트·갈퉁·모겐소의 평화관 정리) + 논제 3(정책·윤리 전문가로서의 해결 방안)', False),
        ('② 구조화된 논술문 = 논제 2(사례·인물의 입장을 사상가 관점에 연결하여 논증)', False),
        ('· 10: 사상을 바르게 이해하고 단계(논제)에 맞게 사상을 활용해 적절히 제시', False),
        ('· 8: 일부 사상가 누락·설명 부정확, 해결 방안이 간략하거나 일반적 당위에 그침, 논거 제시가 부분적', False),
        ('· 6: 제시문 사상을 반영하지 못하거나 논제 일부 미완성 등 근거 없이 비합리적으로 제시', False),
        ('· 4: 미제출·백지 (한 요소만 냈으면 낸 요소 점수 + 4, 둘 다 백지면 8점 = 기본점수)', False),
        ('', False),
        ('■ 채점 원칙 (넉넉하게 채점, 근거가 분명할 때만 감점)', True),
        ('· 세트(A~D)에 따라 사례가 다르므로 선택한 세트 기준으로 판단, 사상가 연결이 다소 다르더라도 근거가 있으면 인정.', False),
        ('· 분량이 짧은 것만으로는 감점하지 않음. 맞춤법·글씨·줄 긋기 수정은 감점하지 않음.', False),
        ('· 논제 3에 이름이 없거나 순서가 바뀐 답안은 앞뒤 쪽 학번·글씨로 확인해 해당 학생 답안으로 처리(확인 사항 칸에 표시).', False),
    ]
    for i, (text, bold) in enumerate(rows, 1):
        ws.cell(i, 1, text).font = font(bold=bold, size=12 if i == 1 else 10)
    ws.column_dimensions['A'].width = 120


def main(out):
    wb = Workbook()
    main_sheet(wb)
    guide_sheet(wb)
    wb.save(out)
    print('saved', out)


if __name__ == '__main__':
    main(sys.argv[1])
