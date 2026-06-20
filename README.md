# Excel Automation — COM Interop Spreadsheet Automation

**A C# Console application that demonstrates Microsoft Excel automation via COM Interop — opening a workbook, reading cells, performing calculations, and writing formulas.**

![Language](https://img.shields.io/badge/language-C%23-blue)
![Platform](https://img.shields.io/badge/platform-.NET%20Console-blue)
![IDE](https://img.shields.io/badge/IDE-Visual%20Studio%202008-9cf)

---

## Overview

This university project from **March 2008** (Sakarya University, Computer Science) demonstrates **COM Interop with Microsoft Excel** through the `Microsoft.Office.Interop.Excel` namespace. It is a console application that:

1. Opens an existing Excel workbook (`calisma.xls`)
2. Reads values from cells **A1** and **A2**
3. Adds the two values together
4. Writes a formula (`=A1+A2`) into cell **A3**
5. Displays the result in the console
6. Saves the workbook with a **random filename** to prevent overwriting

---

## Features

- **📂 Excel Interop** — uses `Microsoft.Office.Interop.Excel` to control Excel programmatically
- **📖 Cell reading** — reads values from specific cells via `Range.Value2`
- **🔢 Arithmetic** — performs addition on cell values
- **📝 Formula writing** — writes an Excel formula (`=A1+A2`) to a cell using `Cells[row, col]`
- **💾 Safe saving** — saves with a random suffix to avoid overwriting original data
- **🔄 COM lifecycle** — proper cleanup with `Quit()` at the end

---

## How It Works

### COM Interop Flow

```
Create Excel Application → Open Workbook → Read Cells → Compute → Write Formula → Save → Quit
```

### Step-by-Step

#### 1. Create Excel Application Object
```csharp
Excel.Application uyg = new Excel.Application();
```

#### 2. Open the Workbook
```csharp
bk = (Excel.Workbook)uyg.Workbooks.Open(
    Environment.CurrentDirectory + @"\calisma.xls",
    Missing.Value, Missing.Value, ... // 15 parameters total
);
```
The `Missing.Value` constant (from `System.Reflection`) is used for all optional parameters that don't need a value — a common pattern in COM Interop.

#### 3. Read Cell Values
```csharp
rng = sht.get_Range("A1", "A1");
fedai = Convert.ToInt16(rng.Value2.ToString());
rng = sht.get_Range("A2", "A2");
fedai += Convert.ToInt16(rng.Value2.ToString());
```
`Range.Value2` returns the cell's underlying value. It's converted from `object` to `string` and parsed as `Int16`.

#### 4. Write a Formula
```csharp
sht.Cells[3, 1] = "=(A1+A2)";
```
Using Excel's `Cells[row, col]` property (1-indexed), a formula string is written to cell A3.

#### 5. Save with Random Filename
```csharp
Random R = new Random();
bk.SaveAs(
    Environment.CurrentDirectory + @"\calisma" + R.Next(1000) + ".xls",
    ...
);
```
A random number (0–999) is appended to the filename to prevent overwriting the original `calisma.xls`.

---

## Requirements

- **Windows** with **Microsoft Excel** installed
- Reference to `Microsoft.Office.Interop.Excel` (COM library)
- An Excel file named `calisma.xls` in the application directory with numeric values in cells A1 and A2

### Sample `calisma.xls`

|   | A   | B |
|---|-----|---|
| 1 | 10  |   |
| 2 | 20  |   |
| 3 |     |   |

Running the app will:
- Read `10` from A1 and `20` from A2
- Compute sum = `30`
- Write `=(A1+A2)` to A3
- Display `30` in the console
- Save as `calisma###.xls` (e.g., `calisma473.xls`)

---

## Project Structure

```
excelOlayi/
├── Program.cs           # Main entry point with all Excel automation logic (51 lines)
├── excelOlayi.csproj    # Project file (references Microsoft.Office.Interop.Excel)
├── Properties/          # Assembly info
└── calisma.xls          # Sample Excel workbook (must be in output directory)
excelOlayi.sln           # Visual Studio solution file
```

---

## Building & Running

1. **Prerequisites**:
   - .NET Framework 2.0+
   - Microsoft Excel installed
   - Visual Studio 2008+
2. Open `excelOlayi.sln` in Visual Studio
3. Add COM reference: `Microsoft.Office.Interop.Excel` (or use the existing one in `.csproj`)
4. Place `calisma.xls` in the output directory (same folder as the `.exe`)
5. Build and run (F5)

> **Note**: If running on a 64-bit system, you may need to target `x86` platform or adjust the Excel interop settings.

---

## Concepts Demonstrated

| Concept | Implementation |
|---------|---------------|
| **COM Interop** | Programmatic control of Excel via `Microsoft.Office.Interop.Excel` |
| **Range Objects** | `get_Range()` for cell selection, `Value2` for data access |
| **Formula Writing** | Writing Excel formulas via `Cells[row, col]` |
| **Optional Parameters** | `Missing.Value` pattern for COM method calls |
| **Random File Saving** | Preventing data loss with randomized filenames |
| **COM Lifecycle** | Proper cleanup with `Application.Quit()` |

---

## License

Academic project — provided as-is for educational purposes.
