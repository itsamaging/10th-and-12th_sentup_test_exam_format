# description of this project
In Bihar, a test examination is conducted prior to the final 10th and 12th-grade board examinations. The results are compiled into an Excel sheet and submitted to the Bihar Board in both soft and hard copy formats.
# important information of this project
I designed the format for this Excel sheet myself. The data is downloaded from the Bihar Board's website into two separate Excel workbooks:
1. A list of students who have filled out examination forms.
2. A list of registered students.
## how work start form bottom?
The data in both workbooks is often disorganized (messy). I clean and organize this data, extracting the relevant information to populate a "sent-up" (eligible) student list. Additionally, I use functions like `VLOOKUP` and `INDEX-MATCH` to identify students who completed their registration but failed to fill out their examination forms, adding them to a separate "non-sent-up" (ineligible) list. I have been managing this process at the school for the past six years.
## This workflow involves a wide range of Excel features and functions, including:
*   **Formatting & Layout:** Font, alignment, merging cells, wrapping text, adjusting row heights and column widths, clearing formats, and creating tables.
*   **Data Manipulation:** Paste Special (as values), inserting/deleting cells, rows, columns, and worksheets, removing duplicates, and using "Text to Columns."
*   **Page Setup:** Orientation, paper size, margins, print titles, and setting print areas.
*   **Navigation & Organization:** Custom sorting, filtering, series, freezing panes, finding, replacing, and using the "Go To" feature.
*   **Data Types:** Managing various number formats (dates, general numbers, text, currency, etc.).
*   **Formulas & Functions:** `SUM`, `COUNTIF`, `IF`, `INDEX-MATCH`, `VLOOKUP`, `XLOOKUP`, `FILTER`, `RANDBETWEEN`, and `CONCATENATE`.
