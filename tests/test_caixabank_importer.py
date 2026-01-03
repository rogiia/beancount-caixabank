import datetime
from textwrap import dedent

import pytest
from beancount.parser.booking import convert_lot_specs_to_lots
from beancount.parser.cmptest import TestCase as BeancountTest
from openpyxl import Workbook

from beancount_caixabank import CaixaBankImporter


def assert_equal_entries(expected_entries, actual_entries, allow_incomplete=False):
    """Convert CostSpec to Cost to allow comparison."""
    actual_with_costs = convert_lot_specs_to_lots(actual_entries)[0]
    BeancountTest.assertEqualEntries(
        pytest, expected_entries, actual_with_costs, allow_incomplete
    )


@pytest.fixture
def excel_file(request, tmp_path):
    """Create an Excel file from the test docstring data.

    The docstring should contain a list of rows with pipe-separated values.
    The first row is treated as headers.

    Example:
        "Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
         01/01/2000|01/01/2000|Pepephone|Recibo de teléfono|-50,00|65,90"
    """
    lines = dedent(request.function.__doc__).strip().split("\n")

    workbook = Workbook()
    worksheet = workbook.active

    for row_idx, line in enumerate(lines, start=1):
        cells = [cell.strip() for cell in line.split("|")]
        for col_idx, cell_value in enumerate(cells, start=1):
            worksheet.cell(row=row_idx, column=col_idx, value=cell_value)

    file_path = tmp_path / "input.xlsx"
    workbook.save(file_path)
    return str(file_path)


@pytest.fixture
def importer():
    return CaixaBankImporter("Assets:CaixaBank:Checking")


def test_identify_valid_caixabank_file(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    01/01/2000|01/01/2000|Pepephone|Recibo de teléfono|-50,00|65,90
    """
    assert importer.identify(excel_file)


def test_identify_invalid_file_extension(importer, tmp_path):
    """Test that non-Excel files are rejected."""
    csv_file = tmp_path / "input.csv"
    csv_file.write_text("some,csv,data")
    assert not importer.identify(str(csv_file))


def test_identify_invalid_headers(importer, tmp_path):
    """Test that files with wrong headers are rejected."""
    workbook = Workbook()
    worksheet = workbook.active
    # Write wrong headers
    worksheet.cell(row=1, column=1, value="Wrong")
    worksheet.cell(row=1, column=2, value="Headers")

    file_path = tmp_path / "input.xlsx"
    workbook.save(file_path)
    assert not importer.identify(str(file_path))


def test_identify_with_exact_columns(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    01/01/2000|01/01/2000|Pepephone|Recibo de teléfono|-50,00|65,90
    """
    # Test identification with exactly the required columns
    assert importer.identify(excel_file)


def test_extract_no_transactions(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    """
    transactions = importer.extract(excel_file)
    assert len(transactions) == 0


def test_extract_single_transaction(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    01/01/2000|01/01/2000|Pepephone|Recibo de teléfono|-50,00|65,90
    """
    transactions = importer.extract(excel_file)
    date = importer.date(excel_file)

    assert date == datetime.date(2000, 1, 1)
    assert len(transactions) == 1

    assert_equal_entries(
        r"""
      2000-01-01 * "Pepephone" "Recibo de teléfono"
        Assets:CaixaBank:Checking  -50.00 EUR
    """,
        transactions,
    )


def test_extract_multiple_transactions(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    01/01/2000|01/01/2000|Pepephone|Recibo de teléfono|-50,00|65,90
    01/01/2000|01/01/2000|SUPERMERCADO|Compra diaria|-25,50|40,40
    01/01/2000|01/01/2000|TRANSFERENCIA|Pago factura|100,00|140,40
    """
    transactions = importer.extract(excel_file)
    date = importer.date(excel_file)

    assert date == datetime.date(2000, 1, 1)
    assert len(transactions) == 3

    assert_equal_entries(
        r"""
      2000-01-01 * "Pepephone" "Recibo de teléfono"
        Assets:CaixaBank:Checking  -50.00 EUR

      2000-01-01 * "SUPERMERCADO" "Compra diaria"
        Assets:CaixaBank:Checking  -25.50 EUR

      2000-01-01 * "TRANSFERENCIA" "Pago factura"
        Assets:CaixaBank:Checking  100.00 EUR
    """,
        transactions,
    )


def test_extract_large_amounts(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    01/01/2000|01/01/2000|EMPRESA|Pago mensual|-1234,56|50000,00
    01/01/2000|01/01/2000|INVERSIÓN|Depósito|5000,00|55000,00
    """
    transactions = importer.extract(excel_file)

    assert len(transactions) == 2
    assert_equal_entries(
        r"""
      2000-01-01 * "EMPRESA" "Pago mensual"
        Assets:CaixaBank:Checking  -1234.56 EUR

      2000-01-01 * "INVERSIÓN" "Depósito"
        Assets:CaixaBank:Checking  5000.00 EUR
    """,
        transactions,
    )


def test_extract_with_thousands_separator(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    01/01/2000|01/01/2000|EMPRESA|Pago large|-10.234,56|50000,00
    """
    transactions = importer.extract(excel_file)

    assert len(transactions) == 1
    assert_equal_entries(
        r"""
      2000-01-01 * "EMPRESA" "Pago large"
        Assets:CaixaBank:Checking  -10234.56 EUR
    """,
        transactions,
    )


def test_extract_positive_and_negative_amounts(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    01/01/2000|01/01/2000|NÓMINA|Salario mensual|2000,00|2000,00
    02/01/2000|02/01/2000|ALQUILER|Pago alquiler|-800,00|1200,00
    03/01/2000|03/01/2000|INTERESES|Intereses banco|0,50|1200,50
    """
    transactions = importer.extract(excel_file)

    assert len(transactions) == 3
    assert_equal_entries(
        r"""
      2000-01-01 * "NÓMINA" "Salario mensual"
        Assets:CaixaBank:Checking  2000.00 EUR

      2000-01-02 * "ALQUILER" "Pago alquiler"
        Assets:CaixaBank:Checking  -800.00 EUR

      2000-01-03 * "INTERESES" "Intereses banco"
        Assets:CaixaBank:Checking  0.50 EUR
    """,
        transactions,
    )


def test_date_returns_none_for_invalid_file(importer, tmp_path):
    """Test that date() returns None for invalid files."""
    csv_file = tmp_path / "input.csv"
    csv_file.write_text("some,csv,data")
    assert importer.date(str(csv_file)) is None


def test_date_returns_none_for_empty_file(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    """
    assert importer.date(excel_file) is None


def test_date_returns_latest_date(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    01/01/2000|01/01/2000|TRANS1|Concepto|-50,00|100,00
    01/01/2000|01/01/2000|TRANS2|Concepto|-25,50|100,00
    10/01/2000|10/01/2000|TRANS3|Concepto|1000,00|100,00
    """
    # Dates not in order, should return the latest
    assert importer.date(excel_file) == datetime.date(2000, 1, 10)


def test_extract_with_empty_mas_datos_uses_movimiento(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    01/01/2000|01/01/2000|PAGO SERVICIO||-50,00|65,90
    """
    transactions = importer.extract(excel_file)

    assert len(transactions) == 1
    # When Más datos is empty, narration should be Movimiento
    assert transactions[0].narration == "PAGO SERVICIO"


def test_extract_skip_rows_with_invalid_date(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    INVALID|01/01/2000|Pepephone|Recibo|-50,00|65,90
    02/01/2000|02/01/2000|SUPERMERCADO|Compra|-25,50|40,40
    """
    transactions = importer.extract(excel_file)

    # Should skip the first row with invalid date
    assert len(transactions) == 1
    assert transactions[0].date == datetime.date(2000, 1, 2)


def test_extract_skip_rows_with_invalid_amount(importer, excel_file):
    """
    Fecha|Fecha valor|Movimiento|Más datos|Importe|Saldo
    01/01/2000|01/01/2000|Pepephone|Recibo|INVALID|65,90
    05/01/2000|05/01/2000|SUPERMERCADO|Compra|-25,50|040,40
    """
    transactions = importer.extract(excel_file)

    # Should skip the first row with invalid amount
    assert len(transactions) == 1
    assert transactions[0].date == datetime.date(2000, 1, 5)


def test_account_method_returns_configured_account(importer):
    """Test that account() returns the configured account name."""
    account = importer.account(None)
    # account is a string in beancount
    assert str(account) == "Assets:CaixaBank:Checking"


def test_importer_with_different_account_name():
    """Test creating an importer with a different account name."""
    importer = CaixaBankImporter("Assets:MyBank:Main")
    account = importer.account(None)
    assert str(account) == "Assets:MyBank:Main"


def test_extract_returns_empty_for_unidentified_file(importer, tmp_path):
    """Test that extract() returns empty list for files it doesn't recognize."""
    csv_file = tmp_path / "input.csv"
    csv_file.write_text("some,csv,data")
    transactions = importer.extract(str(csv_file))
    assert transactions == []


def test_parse_amount_with_spaces(importer):
    """Test that amount parsing handles leading/trailing spaces."""
    result = importer._parse_amount("  -50,00  ")
    assert result == -50.00


def test_parse_date_formats(importer):
    """Test that date parsing works with various formats."""
    # Valid date
    result = importer._parse_date("03/01/2000")
    assert result == datetime.date(2000, 1, 3)

    # Invalid dates
    assert importer._parse_date("invalid") is None
    assert importer._parse_date("") is None
    assert importer._parse_date("32/13/2000") is None
