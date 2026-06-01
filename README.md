# Mass VIN Decoder

A simple Python utility to decode multiple VINs in bulk using the NHTSA vPIC API and export the results to a formatted Excel file.

## Features

- **Bulk Decoding**: Process up to 50 VINs in a single request.
- **Flexible Input**: Paste VINs separated by spaces, commas, or newlines.
- **Excel Export**: Generates a professional Excel report with:
  - VIN
  - Model Year
  - Make
  - Model
  - Body Class
  - Trim
- **Data Provenance**: Includes metadata about the data source and generation date.

## Installation

1. Clone the repository:
   ```bash
   git clone https://github.com/YOUR_USERNAME/mass-vin-decoder.git
   cd mass-vin-decoder
   ```

2. Install dependencies:
   ```bash
   pip install -r requirements.txt
   ```

## Usage

Run the script and follow the prompts to paste your VINs:

```bash
python vin_decoder.py
```

### Options

- `-o`, `--output`: Specify a custom output path for the Excel file.
  ```bash
  python vin_decoder.py -o my_vins.xlsx
  ```

## Development

### Testing

Run the tests using pytest or by executing the test script directly:

```bash
python tests/test_excel_export.py
```

## License

MIT
