from datetime import datetime
from pathlib import Path

from Invoice_creater import FastBill_invoice_creator


class InvoiceService:
    def __init__(
        self,
        first_day: str,
        last_day: str,
        hours_prepared: int,
        hours_teaching: int,
        fastbill_client: FastBill_invoice_creator,
        output_dir: Path,
    ):
        self.hours_prepared = hours_prepared
        self.hours_teaching = hours_teaching
        self.fastbill_client = fastbill_client
        self.output_dir = output_dir
        self.last_day = datetime.strptime(last_day, "%d.%m.%Y").strftime("%Y-%m-%d")
        self.first_day = datetime.strptime(first_day, "%d.%m.%Y").strftime("%Y-%m-%d")
        self.current_date = datetime.now().strftime("%Y-%m-%d")

    def delete_invoice_if_exists(self) -> None:
        invoice_id_path = self.output_dir / "last_invoice_ID.txt"
        invoice_id_file_exists = invoice_id_path.exists()
        if invoice_id_file_exists:
            invoice_id = self._read_invoice_id(invoice_id_path)
            self._delete_invoice(invoice_id)

    def _read_invoice_id(self, invoice_id_path: Path) -> str:
        with open(invoice_id_path, "r") as invoice_id_file:
            return invoice_id_file.read()

    def _delete_invoice(self, invoice_id: str) -> None:
        invoice_id_is_present = bool(invoice_id)
        if invoice_id_is_present:
            self.fastbill_client.delete_invoice(invoice_id)

    def create_new(self) -> None:
        invoice_id = self.fastbill_client.create_invoice(
            start_date=self.first_day,
            end_date=self.last_day,
            current_date=self.current_date,
            quantity_preparing=self.hours_prepared,
            quantity_teaching=self.hours_teaching,
        )
        with open(self.output_dir / "last_invoice_ID.txt", "w") as invoice_id_file:
            invoice_id_file.write(str(invoice_id))
