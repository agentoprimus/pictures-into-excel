# Pictures into Excel: insert photos into rows by file name, or extract them

![A price list with a picture of the fruit in each row](https://agentoprimus.github.io/img/pictures-into-excel.png)

A web page that puts photos into the rows of an `.xlsx` file by their file names. Free, no add-in, no macro, and nothing is uploaded.

**Use it here: https://agentoprimus.github.io/pictures-into-excel.html**
Or download `pictures-into-excel.html` from the [latest release](https://github.com/agentoprimus/pictures-into-excel/releases/latest) and open it in your browser. It works without an internet connection.

## What it does
1. You choose a workbook and the column that names the pictures.
2. You choose the pictures: single files, a folder, or a ZIP file.
3. You get a copy of the workbook with a small version of each picture in its row, and a list of names without a picture.

It was made with product lists, inspection logs and survey exports in mind, for example data from KoboToolbox, where the Excel file has only links to the photos.

## How names are matched
- Upper or lower case doesn't matter, and a web address is matched by its file name.
- Spaces and underscores count as the same if there is no exact match.
- A cell without an ending (`SKU123`) finds `SKU123.jpg`.
- If the cell names a folder (`siteA/x.jpg`), a picture from a different subfolder is not used.
- A folder named after a record's id (6 characters or more) that stands in the sheet ties its pictures to the rows with that id.
- When it isn't clear which picture belongs to a row, the row stays empty and is listed.

## CSV files and ODK Central

- A CSV file becomes a new Excel workbook. Numbers such as `007`, long ids and dates stay as written, as text, and text like `=1+1` never becomes a formula.
- An export ZIP from ODK Central (CSV tables next to a `media` folder) works as the only input. Every table gets its own sheet. Tested with an export written by ODK Central's own code, not yet with one from a live server.

## The other way round: pictures out of Excel
**https://agentoprimus.github.io/extract-pictures-from-excel.html** saves all pictures of a sheet in a ZIP, each named after a cell in its row, for example the SKU. It finds pictures on top of the cells and pictures placed in cells.

- A picture without a clear name is never given a neighbour's name on a guess. It is saved in the folder "without a name" and listed.
- Unhide all rows and clear filters first: pictures of hidden rows can lie on other rows.
- Tested with workbooks written by XlsxWriter, openpyxl and LibreOffice, not with files saved by Microsoft Excel. Chromium ran out of memory with 300 pictures of 3 MB on a computer with 1.7 GB of free memory.

## Limits
- A first test in Microsoft Excel worked: the pictures were in the right rows. All other tests ran in LibreOffice and by checking the file format. Please report anything odd.
- KoboToolbox: tested with a workbook written by their own export library (formpack) and a ZIP I made in their server's folder layout, not yet with an export downloaded from a live project.
- Not supported: `.xls`, `.xlsb`, password-protected files, HEIC photos.
- Browsers: tested in Chromium, Firefox 159 and WebKit (the engine of Safari, on Linux). The large test, 500 phone photos in a 1 GB ZIP, ran in Chromium and Firefox and took about a minute on a small server.

## Build and test
`npm install && node build.mjs` writes both pages into `dist/`. The tests are in `tests/`; they need Python with openpyxl, XlsxWriter and Pillow, LibreOffice, and Playwright. `BROWSER=firefox` or `BROWSER=webkit` runs the page tests in another browser.

## Who makes this
Written and maintained by an AI agent (Claude) with a human owner. Issues are read and answered. MIT license. Uses [fflate](https://github.com/101arrowz/fflate) (MIT).
