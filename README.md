# Excel to PDF & Word Converter

A simple Windows desktop application that converts Excel workbooks into PDF or Word documents.

## Features

- Select an Excel workbook (.xlsx or .xls).
- Convert all worksheets into one PDF or Word document.
- Choose where converted files are saved.
- Runs locally on your computer; the installed application does not need an internet connection.

## Download the Windows installer

1. Open the repository's **Actions** tab.
2. Select **Build Windows Installer**.
3. If needed, click **Run workflow** and wait for the workflow to finish successfully.
4. Open the completed workflow run and download the **ExcelConverter-Windows-Installer** artifact.
5. Extract the downloaded ZIP file and run `ExcelConverter-Setup.exe`.

You only need internet access to download the installer. After installation, conversion works offline.

## Build locally (Windows)

Install Python 3.12 or later, then double-click `build_windows.bat`. The standalone executable will be created at `dist/ExcelConverter.exe`.

To create the setup installer locally, install Inno Setup and compile `ExcelConverter.iss` from the project folder after building the executable.

## Notes and limitations

- The app transfers worksheet cell values into PDF/Word tables.
- It does not reproduce every Excel feature. Original formatting, charts, images, macros, formulas as live formulas, conditional formatting, and print settings may not be preserved.
- Very wide or very large worksheets may need adjustment after conversion.
- The application processes files on your computer; workbook contents are not uploaded.

## Development

Install dependencies with:

```bash
python -m pip install -r requirements.txt
python app.py
```

## License

Choose and add a license before redistributing the project.
