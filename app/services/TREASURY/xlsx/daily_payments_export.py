import io

from openpyxl import Workbook
from openpyxl.utils import get_column_letter

from ...base import BaseExportService
from ....models.TreasuryModel import TreasuryDailyPaymentsExportRequest
from ._cells import AMOUNT_FORMAT, BOLD, DATE_TIME_FORMAT, NOTE_FONT, cell, header_row, iso_datetime, text, title_rows

# Workbook attached to the daily payments e-mail. "Resumen" carries the total
# paid per origin account and the total per currency; "Detalle" one row per
# transferred payment, in the order of the summary accounts. Same write-only
# cells as the other treasury workbooks: typed text never becomes a formula.

SUMMARY_COLUMNS = [
    ("Empresa que paga", 32),
    ("Banco", 24),
    ("Cuenta origen", 20),
    ("Moneda", 9),
    ("Pagos", 8),
    ("Total pagado", 20),
]

DETAIL_COLUMNS = [
    ("Referencia", 15),
    ("Transferido", 17),
    ("Empresa que paga", 30),
    ("Banco", 22),
    ("Cuenta origen", 18),
    ("NIT tercero", 16),
    ("Tercero", 34),
    ("Concepto", 48),
    ("Valor", 18),
    ("Moneda", 9),
]

HEADER_ROW = 4


def _widths(ws, columns) -> None:
    for index, (_, width) in enumerate(columns, start=1):
        ws.column_dimensions[get_column_letter(index)].width = width


class TreasuryDailyPaymentsExportService(BaseExportService):

    def generate_file(self, data: TreasuryDailyPaymentsExportRequest, options=None) -> io.BytesIO:
        wb = Workbook(write_only=True)
        self._summary_sheet(wb, data)
        self._detail_sheet(wb, data)
        buf = io.BytesIO()
        wb.save(buf)
        buf.seek(0)
        return buf

    def _generated(self, data: TreasuryDailyPaymentsExportRequest) -> str:
        return f"Generado el {data.generatedAt} · {len(data.rows)} pagos"

    def _summary_sheet(self, wb: Workbook, data: TreasuryDailyPaymentsExportRequest):
        ws = wb.create_sheet("Resumen")
        # Write-only sheets emit columns and panes with the first row: both go before any append.
        _widths(ws, SUMMARY_COLUMNS)
        ws.freeze_panes = f"A{HEADER_ROW + 1}"
        title_rows(ws, f"PAGOS DEL DÍA {data.reportDate}", data.windowSummary, self._generated(data), len(SUMMARY_COLUMNS))
        header_row(ws, [label for label, _ in SUMMARY_COLUMNS])

        for account in data.accounts:
            ws.append([
                text(ws, account.companyName),
                text(ws, account.bankName),
                text(ws, account.accountNumber),
                text(ws, account.currencyLabel),
                account.count,
                cell(ws, account.total, number_format=AMOUNT_FORMAT),
            ])

        ws.append([])
        for total in data.totals:
            ws.append([
                cell(ws, "TOTAL", font=BOLD),
                None,
                None,
                cell(ws, total.currencyLabel, font=BOLD),
                cell(ws, total.count, font=BOLD),
                cell(ws, total.total, number_format=AMOUNT_FORMAT, font=BOLD),
            ])
        ws.append([])
        ws.append([cell(ws, "Cada total suma en la moneda de sus cuentas; no se convierte con tasas de cambio.", font=NOTE_FONT)])
        ws.page_setup.orientation = "landscape"

    def _detail_sheet(self, wb: Workbook, data: TreasuryDailyPaymentsExportRequest):
        ws = wb.create_sheet("Detalle")
        _widths(ws, DETAIL_COLUMNS)
        ws.freeze_panes = f"A{HEADER_ROW + 1}"
        title_rows(ws, f"DETALLE DE PAGOS {data.reportDate}", data.windowSummary, self._generated(data), len(DETAIL_COLUMNS))
        header_row(ws, [label for label, _ in DETAIL_COLUMNS])

        for row in data.rows:
            ws.append([
                row.reference,
                cell(ws, iso_datetime(row.paidAt), number_format=DATE_TIME_FORMAT),
                text(ws, row.companyName),
                text(ws, row.bankName),
                text(ws, row.accountNumber),
                text(ws, row.payeeTaxId),
                text(ws, row.payeeName),
                text(ws, row.description),
                cell(ws, row.amount, number_format=AMOUNT_FORMAT),
                text(ws, row.currencyLabel),
            ])

        last_row = HEADER_ROW + len(data.rows)
        ws.auto_filter.ref = f"A{HEADER_ROW}:{get_column_letter(len(DETAIL_COLUMNS))}{last_row}"
        ws.print_title_rows = f"{HEADER_ROW}:{HEADER_ROW}"
        ws.page_setup.orientation = "landscape"

    def get_content_type(self) -> str:
        return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

    def get_file_extension(self) -> str:
        return ".xlsx"
