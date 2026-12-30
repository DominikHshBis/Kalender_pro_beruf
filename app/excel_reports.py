from datetime import datetime
from pathlib import Path

from openpyxl import load_workbook

from Excel_eintrag import excel_setter, excel_setter_homeoffice_p
from calendar_analysis import CalendarReport


class ExcelReportWriter:
    def __init__(
        self,
        invoice_template_path: str,
        homeoffice_template_path: str,
        output_dir: Path,
    ):
        self.output_dir = output_dir
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.invoice_workbook = load_workbook(invoice_template_path)
        self.homeoffice_workbook = load_workbook(homeoffice_template_path)
        self.invoice_sheet = self.invoice_workbook.active
        self.homeoffice_sheet = self.homeoffice_workbook.active

    def write_invoice_report(self, report: CalendarReport) -> None:
        for row_index, event in enumerate(report.events, start=32):
            excel_setter(
                row_index,
                self.invoice_sheet,
                datum=event.start_date,
                decimal_hours=event.decimal_hours,
                description=event.description,
                First_day=event.first_day,
                Last_day=event.last_day,
            )
            month = datetime.now().strftime("%B")
            self.invoice_workbook.save(
                self.output_dir
                / f"Muster_Honorarrechnung-Lehrkräfte_{month}.xlsx"
            )

    def write_homeoffice_report(self, report: CalendarReport) -> None:
        day_index = 0
        for day, tags in report.day_tags.items():
            if tags["vor"] and not tags["pro"]:
                day_index += 1
                excel_setter_homeoffice_p(
                    self.homeoffice_sheet, datum=day, d=day_index
                )

        self.homeoffice_workbook.save(self.output_dir / "Homeoffice_zaehler.xlsx")
