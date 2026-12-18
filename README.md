# Envelope Printer

A client-side web application for printing recipient addresses on envelopes, with address import from CSV and Excel files.

## Features

- **File import**: upload a `.csv`, `.xlsx` or `.xls` file containing addresses (Excel files are read with SheetJS).
- **Automatic column detection**: common header names are mapped to name, address, city, state, ZIP and country fields.
- **Address validation and formatting**: rows without a name, or without both a street address and a city, are skipped; valid rows are formatted as name, street lines, "City, State, ZIP" and country (the country line is omitted for `USA`).
- **Envelope sizes**: Standard #10, A4, Legal, or a custom width and height in inches.
- **Font settings**: font size (12, 14, 16 or 18 pt) and font family (Arial, Times New Roman, Courier New, Georgia).
- **Live preview**: step through the addresses one by one with previous/next buttons.
- **Editable return address**: click the return address on the preview to edit it.
- **Printing**: open a print preview of all envelopes, print all envelopes at once, or print only the current one.
- Progress indicator while the file is processed, and error messages for unsupported or empty files.

## Tech Stack

- HTML5
- CSS3 (Grid, Flexbox, custom properties, print styles)
- Vanilla JavaScript (ES6+)
- SheetJS (`xlsx` 0.18.5, loaded from a CDN) for Excel files
- Font Awesome 6 icons (loaded from a CDN)

## Project Structure

| File | Description |
| --- | --- |
| `index.html` | Application interface |
| `styles.css` | Layout, envelope preview and print styles |
| `script.js` | File parsing, address mapping, preview and printing logic |
| `sample-addresses.csv` | Example address file for testing |

## Getting Started

No build step or server is required. Open `index.html` in a modern web browser. An internet connection is needed the first time to load the SheetJS library and icons from their CDNs.

## Usage

1. Upload a CSV or Excel file with your addresses (you can start with `sample-addresses.csv`).
2. Choose the envelope size, font size and font family.
3. Edit the return address and review each envelope in the preview.
4. Click **Print Preview**, **Print All Envelopes** or **Print Current**.

### File format

The first row must contain column headers. The following header names are recognized (case-insensitive):

| Field | Accepted headers |
| --- | --- |
| Name | Name, Full Name, Recipient, To |
| Address | Address, Address1, Street, Address Line 1 |
| Address 2 | Address2, Suite, Apt, Apartment, Address Line 2 |
| City | City, Town |
| State | State, Province, Region |
| ZIP | ZIP, ZipCode, Postal, Postal Code, PostCode |
| Country | Country |

Example:

```csv
Name,Address,City,State,ZIP
"John Doe","123 Main Street","New York","NY","10001"
"Jane Smith","456 Oak Avenue","Los Angeles","CA","90210"
```

### Envelope sizes

| Option | Dimensions |
| --- | --- |
| Standard (#10) | 4.125" x 9.5" |
| A4 | 8.27" x 11.69" |
| Legal | 8.5" x 14" |
| Custom | Width and height you enter, in inches |

### Tips

- Use your printer's high-quality settings for the best results.
- Check the paper size and orientation in the browser's print dialog so they match your envelopes.
