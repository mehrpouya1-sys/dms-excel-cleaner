from pathlib import Path
import sys, tempfile, shutil
from datetime import datetime, timedelta
import openpyxl

sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
from engine import clean_workbook

DATA = Path(__file__).resolve().parents[2]
CASES = [
    (DATA / '-beforeخرابی.xlsx', 'repair', 13, 22),
    (DATA / '-_beforeضرب.xlsx', 'stroke', 142, 3),
    (DATA / 'oee-before.xlsx', 'oee', 33, 17),
]

def test_supplied_before_files():
    with tempfile.TemporaryDirectory() as td:
        for src, kind, expected_rows, expected_cols in CASES:
            out = Path(td) / (src.stem + '_cleaned.xlsx')
            result = clean_workbook(src, out)
            assert result['kind'] == kind
            assert result['output_rows'] == expected_rows, (src, result)
            assert result['output_columns'] == expected_cols, (src, result)
            assert out.exists()

def test_date_window_does_not_change_row_selection():
    """Shifting source dates across different periods must not change row counts."""
    source = DATA / 'oee-before.xlsx'
    with tempfile.TemporaryDirectory() as td:
        td = Path(td)
        results = []
        for label, days in [('24h', 0), ('72h', 2), ('weekly', 6), ('monthly', 29)]:
            copy = td / f'{label}.xlsx'
            shutil.copy2(source, copy)
            wb = openpyxl.load_workbook(copy)
            ws = wb[wb.sheetnames[0]]
            header_row = 1
            headers = [str(c.value).strip() if c.value is not None else '' for c in ws[header_row]]
            date_col = next(i + 1 for i, h in enumerate(headers) if h.replace('ي','ی').replace('ك','ک') == 'تاریخ')
            # Replace dates with valid Excel dates spanning the requested nominal windows.
            base = datetime(2026, 12, 15)
            for row in range(header_row + 1, ws.max_row + 1):
                if ws.cell(row, date_col).value is not None:
                    ws.cell(row, date_col).value = base - timedelta(days=(row % (days + 1) if days else 0))
            wb.save(copy)
            out = td / f'{label}_out.xlsx'
            results.append(clean_workbook(copy, out)['output_rows'])
        assert results == [33, 33, 33, 33]
