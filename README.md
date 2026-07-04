# parcxl <a href="https://CRAN.R-project.org/package=parcxl"><img src="https://www.r-pkg.org/badges/version/parcxl" align="right" alt="CRAN status badge" /></a>

[![CRAN status](https://www.r-pkg.org/badges/version/parcxl)](https://CRAN.R-project.org/package=parcxl)
[![CRAN Downloads](https://cranlogs.r-pkg.org/badges/last-month/parcxl)](https://CRAN.R-project.org/package=parcxl)

**parcxl** is a minimal-dependency R package designed to strip cell formulas and deconstruct multi-sheet workbooks from standard Excel (`.xlsx`) files. 

By operating directly on the underlying XML streams and ZIP archives without spreadsheet representation objects in memory, `parcxl` offers a fast, memory-safe solution for production data pipelines.

## Key Features

- **Formula Stripping:** Removes formulas from cell elements while keeping the latest evaluated calculated values and cell formatting (styles) intact.
- **Workbook Deconstruction:** Splits multi-sheet workbooks into standalone single-sheet Excel files instantly, enabling parallel chunk processing downstream.
- **Minimal-Dependencies:** Built on `xml2` and `zip`. No requirement for GUI-based office software.
- **Streamlined Architecture:** Discards embedded objects (such as images, charts) to guarantee maximum performance and data integrity.

## Installation

You can install the official released version of **parcxl** from CRAN:

```r
install.packages("parcxl")
```

## Quick Start

### 1. Stripping Formulas While Preserving Values & Styles

```r
library(parcxl)

# Replace "your_own_file.xlsx" with your actual file path
strip_formulas(
  input_file  = "your_own_file.xlsx",
  output_file = "output.xlsx"
)
```

### 2. Exporting Sheets into Standalone Files

```r
library(parcxl)

# Export all sheets as individual workbooks into the target directory
export_sheets(
  input_file = "your_own_multi_sheet_file.xlsx",
  out_dir    = "output_directory"
)

# The output directory will look like:
# ├── 001_DataSummary.xlsx
# ├── 002_RegionalMetrics.xlsx
# └── 003_Appendices.xlsx
```
