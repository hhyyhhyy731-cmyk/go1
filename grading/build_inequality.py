"""사회 불평등 논술 수행평가 — 반별 채점(grades_ineq_*.py)을 반마다 한 시트로 만든 엑셀 채점표.
usage: python3 grading/build_inequality.py 사회불평등_수행평가_채점표.xlsx

점수: 기준 만족 개수 + 3 (7개 10점 … 1개 4점, 0개 3점) / 처리 '미제출' 3점, '장기결석' 2점
"""
import glob
import importlib.util
import os
import sys

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

FONT = '맑은 고딕'
thin = Side(style='thin', color='A6A6A6')
BORDER = Border(left=thin, right=thin, top=thin, bottom=thin)
CENTER = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)
CRITS = ['사례·현황', '원인', '두 정의관 적용', '입장·이유', '해결 방안', '서론-본론-결론', '소감']
HEAD = ['반', '번호', '이름', '선택 사례', '지지 입장'] + [f'{i + 1}. {t}' for i, t in enumerate(CRITS)] + \
       ['만족 개수', '처리', '점수', '확인 사항']
WIDTH = [5, 5, 9, 7, 9] + [8] * 7 + [7, 8, 6, 60]
C_C1, C_CNT, C_SPECIAL, C_SCORE = 6, 13, 14, 15


def fill(c):
    return PatternFill('solid', start_color=c, end_color=c)


def load(path):
    spec = importlib.util.spec_from_file_location(os.path.basename(path)[:-3], path)
    mod = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(mod)
    return mod


def cell(ws, r, j, v, bold=False, align=CENTER, bg=None):
    c = ws.cell(r, j, v)
    c.font, c.alignment, c.border = Font(name=FONT, size=10, bold=bold), align, BORDER
    if bg:
        c.fill = fill(bg)
    return c


def class_sheet(wb, m):
    ws = wb.create_sheet(f'{m.CLASS}반')
    for j, (h, w) in enumerate(zip(HEAD, WIDTH), 1):
        cell(ws, 1, j, h, bold=True,
             bg='DDEBF7' if C_C1 <= j < C_C1 + 7 else 'FFF2CC' if j == C_SCORE else 'E7E6E6')
        ws.column_dimensions[ws.cell(1, j).column_letter].width = w
    ws.row_dimensions[1].height = 32
    r = 2
    for no, name, case, side, marks, special, note in m.ROWS:
        vals = [m.CLASS, no, name, case, side] + list(marks) + [None, special or None, None, note or None]
        for j, v in enumerate(vals, 1):
            cell(ws, r, j, v, align=LEFT if j == len(HEAD) else CENTER)
        a, b = ws.cell(r, C_C1).coordinate, ws.cell(r, C_C1 + 6).coordinate
        ws.cell(r, C_CNT).value = f'=COUNTIF({a}:{b},"O")'
        sp, cnt = ws.cell(r, C_SPECIAL).coordinate, ws.cell(r, C_CNT).coordinate
        ws.cell(r, C_SCORE).value = f'=IF({sp}="장기결석",2,IF({sp}="미제출",3,{cnt}+3))'
        ws.cell(r, C_SCORE).font = Font(name=FONT, size=10, bold=True)
        r += 1
    first, last = 2, r - 1
    col = lambda j: ws.cell(1, j).column_letter
    S = f'{col(C_SCORE)}{first}:{col(C_SCORE)}{last}'

    # ── 합계 ──
    r = last + 2
    cell(ws, r, 1, '합계', bold=True, bg='FFF2CC')
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=5)
    for k in range(7):
        j = C_C1 + k
        cell(ws, r, j, f'=COUNTIF({col(j)}{first}:{col(j)}{last},"O")', bold=True, bg='FFF2CC')
    cell(ws, r, C_CNT, None, bg='FFF2CC')
    cell(ws, r, C_SPECIAL, None, bg='FFF2CC')
    cell(ws, r, C_SCORE, f'=SUM({S})', bold=True, bg='FFF2CC')
    cell(ws, r, len(HEAD), '← 기준별 칸: 그 기준을 만족한 학생 수 / 점수 칸: 점수 합계', align=LEFT, bg='FFF2CC')
    r += 1
    for label, f in [('인원', f'=COUNT({S})'), ('평균', f'=ROUND(AVERAGE({S}),2)'),
                     ('최고', f'=MAX({S})'), ('최저', f'=MIN({S})')]:
        cell(ws, r, 1, label, bold=True, bg='F2F2F2')
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
        cell(ws, r, 3, f, bold=True)
        r += 1
    r += 1
    cell(ws, r, 1, '점수별 인원', bold=True, bg='F2F2F2')
    ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    for k, pt in enumerate(range(10, 1, -1)):
        cell(ws, r, 3 + k, f'{pt}점', bold=True, bg='F2F2F2')
        cell(ws, r + 1, 3 + k, f'=COUNTIF({S},{pt})')
    cell(ws, r + 1, 1, '인원', bold=True, bg='F2F2F2')
    ws.merge_cells(start_row=r + 1, start_column=1, end_row=r + 1, end_column=2)

    rng = f'{ws.cell(first, C_C1).coordinate}:{ws.cell(last, C_C1 + 6).coordinate}'
    ws.conditional_formatting.add(rng, CellIsRule(operator='equal', formula=['"X"'], fill=fill('F8CBAD')))
    nc = col(len(HEAD))
    ws.conditional_formatting.add(f'A{first}:{nc}{last}', FormulaRule(formula=[f'LEN(${nc}{first})>0'], fill=fill('FFFDE7')))
    dv = DataValidation(type='list', formula1='"미제출,장기결석"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f'{ws.cell(first, C_SPECIAL).coordinate}:{ws.cell(last, C_SPECIAL).coordinate}')
    dv2 = DataValidation(type='list', formula1='"O,X"', allow_blank=True)
    ws.add_data_validation(dv2)
    dv2.add(rng)
    ws.freeze_panes = 'D2'
    ws.auto_filter.ref = f'A1:{nc}{last}'
    return last - first + 1


def main(out):
    here = os.path.dirname(os.path.abspath(__file__))
    classes = sorted((load(p) for p in glob.glob(os.path.join(here, 'grades_ineq_*.py'))), key=lambda m: m.CLASS)
    wb = Workbook()
    wb.remove(wb.active)
    for m in classes:
        print(f'{m.CLASS}반 {class_sheet(wb, m)}명')
    wb.save(out)
    print(f'→ {out}')


if __name__ == '__main__':
    main(sys.argv[1])
