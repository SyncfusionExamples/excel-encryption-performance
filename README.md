# excel-encryption-performance

## Overview

This benchmark sample shows the performance of encrypting a large Excel document with Syncfusion XlsIO. It opens the Excel file you provide, sets a password on it and saves an encrypted copy, reporting the time taken in milliseconds for:

- Opening the document
- Setting the password
- Saving the document
- Total processing

## Prerequisites

- [.NET 10 SDK](https://dotnet.microsoft.com/download/dotnet/10.0)
- An Excel file to encrypt (`.xlsx`, `.xlsm` or `.xls`) that is not already password-protected
- Optional: Visual Studio 2026 to open `excel-encryption-performance.slnx`

The Syncfusion assemblies are included in `excel-encryption-performance/excel-encryption-performance/Assemblies`, so no package installation is needed.

## How to Run

### Command line

From the repository root, run:

```powershell
dotnet run -c Release --project excel-encryption-performance/excel-encryption-performance
```

Enter the path of the Excel file when prompted. You can also pass it as an argument:

```powershell
dotnet run -c Release --project excel-encryption-performance/excel-encryption-performance -- "C:\path\to\input.xlsx"
```

### Visual Studio

1. Open `excel-encryption-performance/excel-encryption-performance.slnx`.
2. Select the **Release** configuration.
3. Press **Ctrl+F5** and enter the path of the Excel file when prompted.

## Output

The encrypted file is saved as `excel-encryption-performance/excel-encryption-performance/Output/<input name>_encrypted.<input extension>`. An existing file with the same name is replaced.

The password to open it is `syncfusion`.

Sample console output (timings depend on the file and the machine):

```text
Excel Open Document completed in 2730
Excel Set Password completed in 260
Excel Save Document completed in 4467
Excel Total processing time: 7458
Encrypted file saved to: C:\...\Output\input_encrypted.xlsx
```
