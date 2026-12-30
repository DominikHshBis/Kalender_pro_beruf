from calendar_analysis import CalendarAnalyzer
from configuration import AppConfig
from excel_reports import ExcelReportWriter
from google_calendar import GoogleCalendarClient
from Invoice_creater import FastBill_invoice_creator
from invoice_service import InvoiceService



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

    events = calendar_client.fetch_current_month_events()
    #print(events)
    if not events:
        print("Keine Termine in diesem Monat.")

    report = CalendarAnalyzer(config.tags).analyze(events)
    print(report)
    excel_writer.write_invoice_report(report)
    excel_writer.write_homeoffice_report(report)

    if report.first_day and report.last_day:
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


if __name__ == "__main__":
     main()
