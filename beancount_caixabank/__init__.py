from datetime import datetime, timedelta
from typing import List, Optional, Tuple

from beancount.core import data, flags
from beancount.core.amount import Amount
from beancount.core.number import Decimal
from beangulp.importer import Importer

try:
    import xlrd
    HAS_XLRD = True
except ImportError:
    HAS_XLRD = False

try:
    from openpyxl import load_workbook
    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False


class InvalidFormatError(Exception):
    pass


EXPECTED_HEADERS = ["Fecha", "Fecha valor", "Movimiento", "Más datos", "Importe", "Saldo"]


class CaixaBankImporter(Importer):
    """Importer for CaixaBank statement Excel files (.xls/.xlsx).

    Expected columns:
    - Fecha (Transaction date, DD/MM/YYYY format)
    - Fecha valor (Value date, DD/MM/YYYY format)
    - Movimiento (Payee/Transaction description)
    - Más datos (Additional reference/concept)
    - Importe (Amount in EUR, European format: comma as decimal)
    - Saldo (Account balance - informational only)
    """

    def __init__(self, account_name: str):
        """Initialize the CaixaBank importer.

        Args:
            account_name: The Beancount account name for this CaixaBank account.
                         Example: "Assets:Bank:CaixaBank:Checking"
        """
        self.account_name = account_name
        self._filepath = None

    def account(self, _) -> data.Account:
        """Return the account name for transactions from this file."""
        return data.Account(self.account_name)

    def _parse_date(self, date_value) -> Optional[datetime.date]:
        """Parse date from string (DD/MM/YYYY) or Excel serial number.

        Excel stores dates as serial numbers where 1 = 1900-01-01.
        """
        try:
            # Handle Excel serial numbers (floats/ints)
            if isinstance(date_value, (int, float)):
                # Excel serial date calculation
                # Excel date serial 1 = 1900-01-01, but Excel has a leap year bug
                # Serial 60 is 1900-02-29 (which doesn't exist but Excel thinks it does)
                if date_value > 59:  # After the fictitious leap day
                    excel_epoch = datetime(1899, 12, 30)
                else:
                    excel_epoch = datetime(1899, 12, 31)
                return (excel_epoch + timedelta(days=date_value)).date()

            # Handle string dates
            if isinstance(date_value, str):
                date_str = date_value.strip()
                return datetime.strptime(date_str, "%d/%m/%Y").date()

            return None
        except (ValueError, AttributeError, TypeError):
            return None

    def _parse_amount(self, amount_value) -> Optional[Decimal]:
        """Parse amount from string (European format) or number.

        Example: "-50,00" -> Decimal("-50.00")
        Also handles thousands separator if present: "1.234,56" -> Decimal("1234.56")
        Can also handle float/int directly.
        """
        if amount_value is None or amount_value == "":
            return None

        try:
            # Handle numeric types directly
            if isinstance(amount_value, (int, float)):
                return Decimal(str(amount_value))

            # Handle string values
            if isinstance(amount_value, str):
                amount_str = amount_value.strip()
                # Replace dot (thousands separator) with empty string
                # Then replace comma (decimal separator) with dot
                amount_str = amount_str.replace(".", "").replace(",", ".")
                return Decimal(amount_str)

            return None
        except Exception:
            return None

    def _get_header_row(self, filepath: str) -> Optional[Tuple[int, List[str]]]:
        """Read the header row from the Excel file (.xls or .xlsx).

        Returns: Tuple of (row_index, headers) or None if not found.
        Searches for the row containing the expected headers.
        """
        try:
            if filepath.endswith(".xls"):
                if not HAS_XLRD:
                    return None
                workbook = xlrd.open_workbook(filepath)
                worksheet = workbook.sheet_by_index(0)

                # Search for the header row containing "Fecha"
                for row_idx in range(worksheet.nrows):
                    row = [str(worksheet.cell_value(row_idx, col_idx)) for col_idx in range(worksheet.ncols)]
                    if row and row[0] == "Fecha":
                        return (row_idx, row)
                return None

            elif filepath.endswith(".xlsx"):
                if not HAS_OPENPYXL:
                    return None
                workbook = load_workbook(filepath, read_only=True, data_only=True)
                worksheet = workbook.active

                # Search for the header row containing "Fecha"
                for row_idx, row in enumerate(worksheet.iter_rows(values_only=True), start=1):
                    if row and row[0] == "Fecha":
                        row_list = [str(cell) if cell else "" for cell in row]
                        workbook.close()
                        return (row_idx, row_list)
                workbook.close()
                return None
            else:
                return None
        except Exception:
            return None

    def identify(self, filepath: str) -> bool:
        """Identify if the file is a CaixaBank statement.

        Checks if the file is an Excel file with the expected CaixaBank headers.
        """
        try:
            if not (filepath.endswith(".xls") or filepath.endswith(".xlsx")):
                return False

            header_info = self._get_header_row(filepath)
            if not header_info:
                return False

            header_row_idx, header_row = header_info
            if not header_row or len(header_row) < len(EXPECTED_HEADERS):
                return False

            # Check if headers match (compare first 6 columns)
            for i, expected in enumerate(EXPECTED_HEADERS):
                if header_row[i] != expected:
                    return False

            return True
        except Exception:
            return False

    def _iter_rows(self, filepath: str):
        """Iterate over data rows (skip header) in the Excel file."""
        try:
            header_info = self._get_header_row(filepath)
            if not header_info:
                return

            header_row_idx, _ = header_info

            if filepath.endswith(".xls"):
                if not HAS_XLRD:
                    return
                workbook = xlrd.open_workbook(filepath)
                worksheet = workbook.sheet_by_index(0)

                # Skip header row, iterate from the row after header
                # header_row_idx is 0-based, so row after header is header_row_idx + 1
                for row_idx in range(header_row_idx + 1, worksheet.nrows):
                    row = [worksheet.cell_value(row_idx, col_idx) for col_idx in range(worksheet.ncols)]
                    # Return 1-based row number (row_idx is 0-based, so add 1)
                    yield row_idx + 1, row

            elif filepath.endswith(".xlsx"):
                if not HAS_OPENPYXL:
                    return
                workbook = load_workbook(filepath, read_only=True, data_only=True)
                worksheet = workbook.active

                # Skip header row, iterate from the row after header
                # header_row_idx is 1-based (from enumerate), so data starts at header_row_idx + 1
                for row_idx, row in enumerate(worksheet.iter_rows(min_row=header_row_idx + 1, values_only=True), start=header_row_idx + 1):
                    yield row_idx, row

                workbook.close()
        except Exception:
            return

    def date(self, filepath: str) -> Optional[datetime.date]:
        """Return the latest transaction date in the file."""
        if not self.identify(filepath):
            return None

        latest_date = None

        try:
            for row_idx, row in self._iter_rows(filepath):
                if not row or not row[0]:  # Skip empty rows
                    continue

                # Pass raw value to _parse_date for Excel date handling
                parsed_date = self._parse_date(row[0])

                if parsed_date:
                    if not latest_date or parsed_date > latest_date:
                        latest_date = parsed_date
        except Exception:
            return None

        return latest_date

    def extract(self, filepath: str, existing: data.Entries = None) -> data.Entries:
        """Extract transactions from the CaixaBank file."""
        entries = []

        if not self.identify(filepath):
            return []

        try:
            for row_idx, row in self._iter_rows(filepath):
                if not row or not row[0]:  # Skip empty rows
                    continue

                # Extract columns (pass raw values to parse functions)
                fecha_value = row[0]
                # fecha_valor = row[1]  # Not used currently
                movimiento = str(row[2]).strip() if row[2] else ""
                mas_datos = str(row[3]).strip() if row[3] else ""
                importe_value = row[4]
                # saldo = row[5]  # Not used currently

                # Parse date (keep raw value for Excel date handling)
                parsed_date = self._parse_date(fecha_value)
                if not parsed_date:
                    continue

                # Parse amount (keep raw value for numeric handling)
                amount = self._parse_amount(importe_value)
                if amount is None:
                    continue

                # Create metadata
                meta = data.new_metadata(filepath, row_idx)

                # Combine payee and narration
                payee = movimiento if movimiento else None
                narration = mas_datos if mas_datos else movimiento

                # Create posting
                postings = [
                    data.Posting(
                        self.account(filepath),
                        Amount(amount, "EUR"),
                        None,
                        None,
                        None,
                        None,
                    ),
                ]

                # Create transaction
                entries.append(
                    data.Transaction(
                        meta,
                        parsed_date,
                        flags.FLAG_OKAY,
                        payee,
                        narration,
                        data.EMPTY_SET,
                        data.EMPTY_SET,
                        postings,
                    )
                )
        except Exception:
            return []

        return entries
