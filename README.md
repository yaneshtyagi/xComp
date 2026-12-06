# xComp

> **Status: archived.** xComp was written around 2008 and is no longer maintained. It is kept here for reference only. See [Alternatives](#alternatives) if you need an Excel comparison tool today.

xComp is a small Windows desktop application that compares two Excel sheets and highlights the differences. Its distinguishing feature is a **configurable tolerance for numeric cells**: with a tolerance of `0.01`, the values `5.0032` and `5.0047` are treated as equal, so rounding noise doesn't show up as a difference.

## Features

- Compare two Excel sheets side by side
- Numeric tolerance, so values within the threshold count as similar
- Navigate between differences
- Edit and save the files from within the tool

## Technology

- C# / Windows desktop application, built with Visual Studio in the .NET Framework era (3.x)
- Windows only

## Known limitations

These are the open issues at the time of archiving. They will not be fixed.

- Supports the old `.xls` format only; `.xlsx` files are not supported (#2)
- Fails if the sheet names are not the defaults (`Sheet1`, ...) (#1)
- No CSV support (#6)
- Sheet name is a free-text field, not a dropdown (#3)
- The progress bar doesn't say what is in progress (#5)
- Status bar button icons are missing (#4)

## Building

Open `xComp.sln` in Visual Studio. The project was upgraded through several Visual Studio versions, so you may need to retarget the .NET Framework version. It has not been built or tested on current Windows or Office versions.

## Alternatives

- [Microsoft Spreadsheet Compare](https://support.microsoft.com/en-us/office/overview-of-spreadsheet-compare-13fafa61-62aa-451b-8674-242ce5f2c986) — ships with some Microsoft 365 / Office Professional Plus editions
- [ExcelCompare](https://github.com/na-ka-na/ExcelCompare) — open-source command-line diff for `.xlsx` and `.ods`
- [xlCompare](https://apps.microsoft.com/detail/xp9ccdkdcvs4wl) — commercial Windows tool with merge support

If you need numeric tolerance in particular, a few lines of Python with `openpyxl` or `pandas` and `numpy.isclose` will do the same job.

## License

[MIT](LICENSE)