---
name: xlsx
description: "Control Microsoft Excel on macOS via AppleScript. Create, read, edit, format spreadsheets directly in Excel. Use this instead of Python libraries — it opens the real Excel app so the user can see and interact with the result."
allowed-tools: Bash
---

# Excel AppleScript Automation

You can control Microsoft Excel on macOS using AppleScript via the `osascript` command in Bash.

## Key Patterns

### Create a new workbook
```bash
osascript -e '
tell application "Microsoft Excel"
    activate
    set wb to make new workbook
    return name of wb
end tell
'
```

### Write values to cells
```bash
osascript -e '
tell application "Microsoft Excel"
    set value of cell "A1" of active sheet to "Header"
    set value of cell "A2" of active sheet to 42
    set value of cell "B2" of active sheet to "=A2*2"
end tell
'
```

### Write to a specific cell range with multiple values
```bash
osascript -e '
tell application "Microsoft Excel"
    -- Set a row of headers
    set value of cell "A1" of active sheet to "Name"
    set value of cell "B1" of active sheet to "Score"
    set value of cell "C1" of active sheet to "Grade"

    -- Set data rows
    set value of cell "A2" of active sheet to "Alice"
    set value of cell "B2" of active sheet to 95
    set value of cell "C2" of active sheet to "A"
end tell
'
```

### Read cell values
```bash
osascript -e '
tell application "Microsoft Excel"
    get value of cell "A1" of active sheet
end tell
'
```

### Read a range of values
```bash
osascript -e '
tell application "Microsoft Excel"
    get value of range "A1:C3" of active sheet
end tell
'
```

### Get sheet info (name, used range size)
```bash
osascript -e '
tell application "Microsoft Excel"
    set sheetName to name of active sheet
    set rowCount to count of rows of used range of active sheet
    set colCount to count of columns of used range of active sheet
    return sheetName & ": " & rowCount & " rows x " & colCount & " columns"
end tell
'
```

### List all sheets in workbook
```bash
osascript -e '
tell application "Microsoft Excel"
    set sheetNames to {}
    repeat with s in sheets of active workbook
        set end of sheetNames to name of s
    end repeat
    return sheetNames
end tell
'
```

### Add a new sheet
```bash
osascript -e '
tell application "Microsoft Excel"
    make new worksheet at end of active workbook with properties {name:"Data"}
end tell
'
```

### Switch to a specific sheet
```bash
osascript -e '
tell application "Microsoft Excel"
    activate object sheet "Sheet2" of active workbook
end tell
'
```

### Format cells
```bash
osascript -e '
tell application "Microsoft Excel"
    -- Bold a range
    set bold of font object of range "A1:C1" of active sheet to true

    -- Set font size
    set font size of font object of range "A1:C1" of active sheet to 14

    -- Set number format
    set number format of range "B2:B10" of active sheet to "#,##0.00"

    -- Set column width
    set column width of column 1 of active sheet to 20
end tell
'
```

### Auto-fit columns
```bash
osascript -e '
tell application "Microsoft Excel"
    autofit column 1 of active sheet
    autofit column 2 of active sheet
end tell
'
```

### Save workbook
```bash
osascript -e '
tell application "Microsoft Excel"
    save as active sheet filename "/Users/kaifu/Desktop/output.xlsx"
end tell
'
```

Note: `save as` takes `active sheet` as the direct parameter, NOT the workbook. The file is saved in xlsx format by default.

### Save as CSV
```bash
osascript -e '
tell application "Microsoft Excel"
    save as active sheet filename "/Users/kaifu/Desktop/output.csv" file format CSV file format
end tell
'
```

### Open an existing workbook
```bash
osascript -e '
tell application "Microsoft Excel"
    open "/Users/kaifu/Desktop/data.xlsx"
end tell
'
```

### Close workbook
```bash
osascript -e '
tell application "Microsoft Excel"
    close active workbook saving no
end tell
'
```

### Delete a range / clear contents
```bash
osascript -e '
tell application "Microsoft Excel"
    clear contents range "A5:C5" of active sheet
end tell
'
```

### Insert/delete rows
```bash
osascript -e '
tell application "Microsoft Excel"
    -- Insert a row before row 3
    insert into range ("3:3" of active sheet) shift shift down

    -- Delete row 5
    delete range ("5:5" of active sheet) shift shift up
end tell
'
```

### Sort data
```bash
osascript -e '
tell application "Microsoft Excel"
    sort range "A1:C10" of active sheet key1 range "B1" of active sheet order1 sort ascending header header yes
end tell
'
```

### Add a formula with SUM
```bash
osascript -e '
tell application "Microsoft Excel"
    set value of cell "B11" of active sheet to "=SUM(B2:B10)"
end tell
'
```

## Important Notes

- Always use `osascript -e '...'` to execute AppleScript
- Excel must be installed at `/Applications/Microsoft Excel.app`
- Use single quotes for the outer shell, double quotes inside AppleScript
- Cell references use standard Excel notation: "A1", "B2:D5"
- `save as` takes `active sheet` as the direct parameter — NOT the workbook object
- When doing multiple operations, combine them in a single `tell` block for efficiency
- For large data, write cell-by-cell inside a single `tell` block rather than making separate `osascript` calls
- Reading `value of range` returns a flat comma-separated list — parse accordingly
- The `activate` command brings Excel to the foreground (use it when creating new workbooks)
