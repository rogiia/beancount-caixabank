# CHANGELOG

## v1.0.0 (2026-01-03)

### Initial Release

- Initial release of beancount-caixabank
- Support for CaixaBank Excel statement imports (.xls and .xlsx formats)
- Flexible header detection for statements with metadata rows
- Robust parsing of:
  - Excel date serial numbers and DD/MM/YYYY string dates
  - European number format (comma as decimal, dot as thousands separator)
  - Transaction amounts (both positive and negative)
- Full Beancount integration with proper transaction metadata
- Support for both Beancount 2.x and 3.x
- Comprehensive test suite with 21 tests
- Python 3.9+ support
