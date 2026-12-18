# Big Excel Creator

Create styled Excel workbooks using Open XML SAX writing,
for writing worksheets with many rows.

BigExcelCreator wraps a subset of
[DocumentFormat.OpenXml](https://www.nuget.org/packages/DocumentFormat.OpenXml),
for incremental workbook generation.
It can detect common SAX writing-order errors
(for example, writing a cell outside the current sheet) and throw an exception;
this helps avoid some invalid workbooks.

## When to use BigExcelCreator

Use BigExcelCreator when a .NET application needs to create `.xlsx` files
by exporting large datasets, write rows incrementally,
or map a collection of objects to a worksheet.
It includes spreadsheet features such as styles, formulas, shared strings,
data validation, conditional formatting, and checks for common writing-order and range mistakes.

Unlike an approach that builds an entire worksheet as an in-memory object tree before saving,
SAX writing emits worksheet data incrementally and can reduce memory pressure.
This may help when investigating a minimal RAM footprint or avoiding an `OutOfMemoryException`,
but actual memory use depends on the data, options, and application.

BigExcelCreator is a workbook writer,
not a general-purpose library for reading or editing existing workbooks.
It is licensed under **BSD-3-Clause**.

| [More info](https://fenase.github.io/projects/BigExcelCreator) | [API](https://fenase.github.io/BigExcelCreator/api/BigExcelCreator.html) |
|---|---|

> ### NOTE
>  
> Version 2.x of this package is linked to 
> version [2.20.0 of DocumentFormat.OpenXml](https://www.nuget.org/packages/DocumentFormat.OpenXml/2.20.0),
> and starting on version 3, BigExcelCreator is linked to 
> version [3 of DocumentFormat.OpenXml](https://www.nuget.org/packages/DocumentFormat.OpenXml).
> 
> **Version 2.3.x is maintained as legacy.** New features might be included, but not guaranteed. Testing is limited. I recommend using version 3.x if possible.
> 
> If you're already using DocumentFormat.OpenXml v2, either directly or as transitive reference,
> and you can't upgrade for some reason (e.g. dependency on another package), 
> use [BigExcelCreator v2](https://www.nuget.org/packages/BigExcelCreator/2.2.2022.32620)
> 
> Otherwise, I recommend using the latest version available.


[![Nuget](https://img.shields.io/nuget/v/BigExcelCreator)](https://www.nuget.org/packages/BigExcelCreator)
[![Build Status](https://dev.azure.com/fenase/BigExcelCreator/_apis/build/status%2FBigExcelCreator-CI?branchName=main)](https://dev.azure.com/fenase/BigExcelCreator/_build/latest?definitionId=18&branchName=main)
[![Quality Gate Status](https://sonarcloud.io/api/project_badges/measure?project=fenase_BigExcelCreator&metric=alert_status)](https://sonarcloud.io/summary/overall?id=fenase_BigExcelCreator)
[![Lines of Code](https://sonarcloud.io/api/project_badges/measure?project=fenase_BigExcelCreator&metric=ncloc)](https://sonarcloud.io/summary/overall?id=fenase_BigExcelCreator)
[![Coverage](https://sonarcloud.io/api/project_badges/measure?project=fenase_BigExcelCreator&metric=coverage)](https://sonarcloud.io/summary/overall?id=fenase_BigExcelCreator)


# Table of Contents

- [Usage](#usage)
  - [Shared strings](#shared-strings)
  - [Creating sheets from objects](#creating-sheets-from-objects)
- [Data validation](#data-validation)
- [Styling and formatting](#styling-and-formatting)
  - [Column formatting](#column-formatting)
  - [Hide sheet](#hide-sheet)
  - [Merge cells](#merge-cells)
  - [Styling](#styling)
  - [Comments](#comments)
  - [Autofilter](#autofilter)
  - [Conditional formatting](#conditional-formatting)
    - [Formula](#formula)
    - [Cell Is](#cell-is)
    - [Duplicated values](#duplicated-values)
- [Page layout](#page-layout)
  - [Sheet options](#sheet-options)
    - [Gridlines](#gridlines)
    - [Headings](#headings)


# Usage

> To see a working example, see the [example code](https://github.com/fenase/BigExcelCreator/blob/main/Example/Program.cs) 
> from GitHub, part of the Visual Studio solution.

1. Instantiate class `BigExcelWriter` using either a file path or a stream (`MemoryStream` is recommended).
2. Open a new Sheet using `CreateAndOpenSheet`
3. For every row, use `BeginRow` and `EndRow`
    * If you want to hide a row, pass `true` when calling `BeginRow`
4. Between `BeginRow` and `EndRow`, use `WriteTextCell` to write a cell.
    > Alternatively, you can use `WriteTextRow` to write an entire row at once, using the same format.
    
    > Text cells can be written using the shared strings table, which can reduce the generated file size.
    > See [Shared strings](#shared-strings) below.

    > If you are exporting a collection of objects, use `CreateSheetFromObject`.
    > See [Creating sheets from objects](#creating-sheets-from-objects) for object-based export and configuration.
    >
    > See more in the [example code](https://github.com/fenase/BigExcelCreator/blob/main/Example/Program.cs)
	> and in the [API documentation](https://fenase.github.io/BigExcelCreator/api/BigExcelCreator.html)
5. Use `WriteFormulaCell` or `WriteFormulaRow` to insert formulas.
6. Use `WriteNumberCell` or `WriteNumberRow` to insert numbers. This is useful if you need to do any calculation later on.
7. Use `CloseSheet` to finish.
8. If needed, repeat steps 2 -> 5 to write to another sheet

## Shared strings

If the same text appears across different sheets, using the shared strings table may help reduce the generated file size.
Set the `useSharedStrings` parameter to `true` when calling `WriteTextCell` or `WriteTextRow`.

If you use object export with `CreateSheetFromObject`, enable `useSharedStringsOnTextData` for the same shared-string optimization. See [Creating sheets from objects](#creating-sheets-from-objects).


## Creating sheets from objects

Use `CreateSheetFromObject` to write an entire sheet from a collection of objects.
This method maps object properties to sheet columns and applies attribute-based configuration for headers, styles, conditional formatting, and data validation.

```c#
using BigExcelCreator;
using BigExcelCreator.ClassAttributes;
using BigExcelCreator.Enums;

[ExcelHeaderStyleFormat("HeaderStyle")]
public class Product
{
    [ExcelColumnOrder(0)]
    [ExcelColumnName("Product Id")]
    [ExcelColumnType(CellDataType.Number)]
    [ExcelColumnWidth(10)]
    [ExcelIntegerValidator(0, ValidatorOperator.GreaterThan)]
    public int Id { get; set; }

    [ExcelColumnOrder(1)]
    [ExcelColumnName("Product Name")]
    [ExcelColumnType(CellDataType.Text)]
    [ExcelColumnWidth(25)]
    public string Name { get; set; } = string.Empty;

    [ExcelColumnOrder(2)]
    [ExcelColumnName("Category")]
    [ExcelColumnType(CellDataType.Text)]
    [ExcelListValidator("Food", "Drink", "Other")]
    public string Category { get; set; } = string.Empty;
}

....

MemoryStream stream = new MemoryStream();
using (BigExcelWriter excel = new(stream))
{
    var data = new List<Product>
    {
        new() { Id = 1, Name = "Product A" },
        new() { Id = 2, Name = "Product B" }
    };
    
    excel.CreateSheetFromObject(data, "Products");
}
```

`CreateSheetFromObject` closes its sheet when it finishes by default. Set `keepSheetOpen: true` to make additional changes to the sheet, such as adding validators manually; call `CloseSheet()` yourself before opening another sheet or finishing the workbook.

Validator attributes are applied to all data cells in their property column:
- `ExcelListValidator`: Restricts values to a literal list. The writer creates a uniquely named, very-hidden helper sheet for the list.
- `ExcelListFormulaValidator`: Restricts values using an Excel formula, such as a range reference. Use this when the list is already stored in another sheet.
- `ExcelIntegerValidator`: Applies an integer rule. Its operand types match the manual integer validator overloads: `int`, `uint`, `long`, and `ulong`.
- `ExcelDecimalValidator`: Applies a decimal rule. Its operand types match the manual decimal validator overloads: `decimal`, `float`, and `double`.

Use `ValidatorOperator` from `BigExcelCreator.Enums` for comparison operations such as `GreaterThan`, `Between`, and `Equal`. For example, `[ExcelIntegerValidator(1, ValidatorOperator.Between, secondOperand: 10)]` limits a property to values from 1 through 10. Validator attributes support the same blank, input-message, and error-message options as the corresponding manual validator methods.

Apply at most one validator attribute to each property. The NuGet package includes compiler analyzers for model configuration, validators, formulas, styles, and constant ranges. Multiple validators are reported as `BIGEXCEL0001`, and runtime validation also throws an `InvalidOperationException` if multiple validators are found. Duplicate column-order values produce a warning (`BIGEXCEL0002`); columns tied at the same order are sorted alphabetically by property name, which may differ from the intended layout. Range and sheet-name diagnostics can validate only compile-time constant strings; computed values remain subject to runtime validation.

Available attributes for configuration:
- `ExcelIgnore`: Exclude property from output
- `ExcelColumnName`: Custom column header
- `ExcelColumnOrder`: Column position (0-based)
- `ExcelColumnType`: Cell data type mapping
- `ExcelColumnWidth`: Column width in characters
- `ExcelColumnHidden`: Hide column from view
- `ExcelStyleFormat`: Style for data cells
- `ExcelHeaderStyleFormat`: Style for header row
- `ExcelConditionalFormatFormula`: Formula-based conditional formatting
- `ExcelConditionalFormatCellIs`: Value-based conditional formatting
- `ExcelConditionalFormatDuplicatedValues`: Highlight duplicates
- `ExcelListValidator` and `ExcelListFormulaValidator`: Apply list data validation
- `ExcelIntegerValidator` and `ExcelDecimalValidator`: Apply numeric data validation

See the [API documentation](https://fenase.github.io/BigExcelCreator/api/BigExcelCreator.html) for more details.


## Example

```c#
using BigExcelCreator;

....

MemoryStream stream = new MemoryStream();
using (BigExcelWriter excel = new(stream))
{
    excel.CreateAndOpenSheet("Sheet Name");
    excel.BeginRow();
    excel.WriteTextCell("Cell content");
    excel.WriteTextCell(123); // write as number. This allows to use formulas.
    excel.WriteTextCell(456);
    excel.WriteFormulaCell("SUM(B1:C1)");
    excel.EndRow();
    excel.BeginRow(true);
    excel.WriteTextCell("This row is hidden");
    excel.EndRow();
    excel.CloseSheet();
}
```


# Data validation

Use `AddListValidator` to restrict, to a list defined in a formula,
possible values to be written to a cell by an user.

For object exports, use `ExcelListValidator`, `ExcelListFormulaValidator`, `ExcelIntegerValidator`, or `ExcelDecimalValidator` on the relevant properties. See [Creating sheets from objects](#creating-sheets-from-objects).

For manually created sheets, use `AddListValidator`, `AddIntegerValidator`, or `AddDecimalValidator` to add a rule to a cell range. Numeric validators accept operators such as equal, greater than, and between.

> Data validation is written as a spreadsheet rule; this library does not check or limit values it writes when creating the workbook. Excel applies the rule when users edit cells, so values already present or written by other tools may not satisfy it.

```c#
    excel.CreateAndOpenSheet("Sheet Name");
    
    ...    
    
    // Only allow values included in sheet named "vals" between cells A1 and A6
    // when writing to cells between B2 and B10 of the current sheet.
    string range = "B2:B10";
    string formula = "vals!$A$1:$A$6";
    excel.AddListValidator(range, formula);

    excel.CloseSheet();
```



# Styling and formatting

## Column formatting

When calling `CreateAndOpenSheet`, pass `IList<Column>` as second parameter.
Each element represents a single column.
Only the `CustomWidth`, `Width` and `Hidden` are used.

When using `CreateSheetFromObject`, styling and conditional formatting can be configured on object properties using attributes. See [Creating sheets from objects](#creating-sheets-from-objects).

`Width` represents the column width in characters (Same unit as when resizing in Excel).

`CustomWidth` allows the use of `Width`.

`Hidden` hides the column.

### Example

```c#
List<Column> cols = new List<Column> {
    new Column{CustomWidth = true, Width=10},   // A
    new Column{CustomWidth = true, Width=15},   // B
    new Column{CustomWidth = true, Width=18},   // c
};

excel.CreateAndOpenSheet("Sheet Name", cols);

```


## Hide sheet

`CreateAndOpenSheet` accepts as third parameter a `SheetStateValues` variable.
* `SheetStateValues.Visible` (default): Sheet is visible
* `SheetStateValues.Hidden`: Sheet is hidden
* `SheetStateValues.VeryHidden`: Sheet is hidden and cannot be unhidden from Excel's UI.

When exporting collections with `CreateSheetFromObject`, you can also control sheet visibility using the same `SheetStateValues` parameter. See [Creating sheets from objects](#creating-sheets-from-objects).


## Merge cells

Use `MergeCells` to merge a cell range while a sheet is open.
```c#
excel.MergeCells("A1:A5");
```


## Styling

First, the elements that define a style (font, fill, border and, optionally, numbering format) must be created.
```c#
font1 = new Font(new Bold(),
            new FontSize { Val = 11 },
            new Color { Rgb = new HexBinaryValue { Value = "000000" } },
            new FontName { Val = "Calibri" });

fill1 = new Fill(
            new PatternFill { PatternType = PatternValues.Gray125 });
fill2 = new Fill(
            new PatternFill (
                new ForegroundColor { Rgb = new HexBinaryValue { Value = "FFFF00" } }
            )
            { PatternType = PatternValues.Solid });

border1 = new Border(
            new LeftBorder(
                new Color { Rgb = new HexBinaryValue { Value = "FFD3D3D3" } }
            )
            { Style = BorderStyleValues.Thin },
            new RightBorder(
                new Color { Rgb = new HexBinaryValue { Value = "FFD3D3D3" } }
            )
            { Style = BorderStyleValues.Thin },
            new TopBorder(
                new Color { Rgb = new HexBinaryValue { Value = "FFD3D3D3" } }
            )
            { Style = BorderStyleValues.Thin },
            new BottomBorder(
                new Color { Rgb = new HexBinaryValue { Value = "FFD3D3D3" } }
            )
            { Style = BorderStyleValues.Thin },
            new DiagonalBorder());

numberingFormat1 = new NumberingFormat { NumberFormatId = 164, FormatCode = "0,.00;(0,.00)" };
```

After that, a new style list can be created and new styles inserted. Name your styles.
```c#
StyleList list = new StyleList();
string name1 = "name1";
string name2 = "name2";

list.NewStyle(font1, fill1, border1, numberingFormat1, name1);
list.NewStyle(font1, fill2, border1, numberingFormat1, name2);
```

When instantiating `BigExcelWriter`, use the result of calling `GetStylesheet` as the `stylesheet` parameter.
Then, when writing a cell, you can use the name given earlier to format it.

```c#
MemoryStream stream = new MemoryStream();
using (BigExcelWriter excel = new(stream,
                                    DocumentFormat.OpenXml.SpreadsheetDocumentType.Workbook,
                                    stylesheet: list.GetStylesheet()))
{
    int index_style_name1 = list.GetIndexByName(name1);
    int index_style_name2 = list.GetIndexByName(name2);
    excel.CreateAndOpenSheet("Sheet Name");
    excel.BeginRow();
    excel.WriteTextCell("This has a gray patterned background", index_style_name1);
    excel.WriteTextCell("This has a yellow background", index_style_name2);
    excel.EndRow();
    excel.CloseSheet();
}
```


> If you're planning to use [Conditional formatting](#conditional-formatting), you must also create differential styles here.
> To do so, follow the same instructions as above, replacing `NewStyle` with `NewDifferentialStyle`.
> 
> All parameters of `NewDifferentialStyle` are optional, except `name`. Of the optional parameters, at least one must be present.

```c#
// place this before calling list.GetStylesheet() and new BigExcelWriter()
list.NewDifferentialStyle("RED", font: new Font(new Color { Rgb = new HexBinaryValue { Value = "FF0000" } }));
```


## Comments

Call `Comment` to add a note (formerly known as a comment) to an open sheet.

```c#
excel.CreateAndOpenSheet("Sheet Name");
excel.BeginRow();

excel.WriteTextCell("This has a gray patterned background", index_style_name1);
excel.WriteTextCell("This has a yellow background", index_style_name2);

excel.Comment("test A1 another sheet", "A1");

excel.EndRow();

excel.Comment("test E2 another sheet", "B1", "Author");

excel.CloseSheet();
```

## Autofilter

Call `AddAutofilter` while a sheet is open to add an autofilter.
```c#
excel.BeginRow();
// ...
excel.AddAutofilter(range); // Range's height must be 1. Example: A1:J1
// ...
excel.EndRow();
```

## Conditional formatting

Define differential styles before using conditional formatting (see [Styling](#styling)).

> On every case below:
> - `reference` => A range of cells to apply the conditional formatting to
> - `format` => The id of the Differential style. Obtain it using `GetIndexDifferentialByName` after creating it with `NewDifferentialStyle`


### Formula

To define a conditional style by formula, use `AddConditionalFormattingFormula(string reference, string formula, int format)`.

- `formula` defines the expression to use.
    Use a fixed range using `$` to anchor the reference to a cell.
    Avoid using `$` to make the reference "walk" with the range.
    This is useful when referencing the current cell.

```c#
excel.AddConditionalFormattingFormula("A1:A10", "A1<5", styleList.GetIndexDifferentialByName("RED"));
```

### Cell Is

Format cells based on their contents using `AddConditionalFormattingCellIs`

- `Operator` defines how to compare values.
- `value` defines the value to compare the cell to.
- `value2` If the operator requires 2 numbers (eg: `Between` and `NotBetween`), the second value goes here.

```c#
excel.AddConditionalFormattingCellIs("A1:A20", ConditionalFormattingOperatorValues.LessThan, "5", styleList.GetIndexDifferentialByName("RED"));
excel.AddConditionalFormattingCellIs("A1:A20", ConditionalFormattingOperatorValues.Between, "3", styleList.GetIndexDifferentialByName("RED"), "7");
```

### Duplicated values

Format duplicated values using `AddConditionalFormattingDuplicatedValues`

```c#
excel.AddConditionalFormattingDuplicatedValues("A1:A10", styleList.GetIndexDifferentialByName("RED"));
```


# Page layout

## Sheet options

### Gridlines

While working on a sheet, the property `ShowGridLinesInCurrentSheet` controls whether the gridlines are shown.
Enabled by default.

While working on a sheet, the property `PrintGridLinesInCurrentSheet` controls whether the gridlines are printed.
Disabled by default.

### Headings

While working on a sheet, the property `ShowRowAndColumnHeadingsInCurrentSheet` controls whether the headings (Column letters and row numbers) are shown.
Enabled by default.

While working on a sheet, the property `PrintRowAndColumnHeadingsInCurrentSheet` controls whether the headings (Column letters and row numbers) are printed.
Disabled by default.
