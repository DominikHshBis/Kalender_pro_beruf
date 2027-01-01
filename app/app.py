from calendar_analysis import CalendarAnalyzer
from configuration import AppConfig
from excel_reports import ExcelReportWriter
from google_calendar import GoogleCalendarClient
from Invoice_creater import FastBill_invoice_creator
from invoice_service import InvoiceService
from datetime import date



def _print_calendar_event_status(events: list[dict]) -> None:
    no_calendar_events_found = not events
    if no_calendar_events_found:
        print("Keine Termine in diesem Monat.")


def main() -> None:
    config = AppConfig.from_environment()
    calendar_client = GoogleCalendarClient(
        calendar_id=config.calendar_id,
        scopes=config.scopes,
        credentials_info=config.calendar_credentials,
    )
    excel_writer = ExcelReportWriter(
        invoice_template_path=config.invoice_template_path,
        homeoffice_template_path=config.homeoffice_template_path,
        output_dir=config.output_dir,
    )
    #events = calendar_client.fetch_current_month_events(report_month=date(2025,7,20))
    events = calendar_client.fetch_current_month_events()
    _print_calendar_event_status(events)

    report = CalendarAnalyzer(config.tags).analyze(events)
    print(report)
    excel_writer.write_invoice_report(report)
    excel_writer.write_homeoffice_report(report)


    report_has_invoice_date_range = bool(report.first_day and report.last_day)
    if report_has_invoice_date_range:
        fastbill_client = FastBill_invoice_creator(
            config_data=config.fastbill_credentials
        )
        invoice_service = InvoiceService(
            first_day=report.first_day,
            last_day=report.last_day,
            hours_prepared=report.hours_prepared,
            hours_teaching=report.hours_teaching,
            fastbill_client=fastbill_client,
            output_dir=config.output_dir,
        )
        invoice_service.delete_invoice_if_exists()
        invoice_service.create_new()

is_running_as_main_module = __name__ == "__main__"
if is_running_as_main_module:
        main()
