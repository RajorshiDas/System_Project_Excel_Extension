# Excel Student Mark Sheet Add-In

An Excel add-in for managing student mark sheets with helpful utilities to enter and manage marks efficiently.

## Features

### 1. **Hello World** Button
- Enters "Hello World" text into the currently selected cell
- Quick test button to verify add-in functionality

### 2. **Clear** Button  
- Clears the contents of the currently selected cell
- Uses Excel's ClearContents() method for proper cell clearing

### 3. **Pop** Button (Hover Mode)
- **Toggle On/Off**: Click to enable or disable hover mode
  - When enabled, the button label changes to "Pop (ON)"
  - When disabled, it returns to "Pop"
  
- **Universal Tooltip Display**: When hover mode is enabled:
  - Move to any cell in the spreadsheet
  - A tooltip automatically appears showing:
    - **Row:** The value from column A of the selected row
    - **Column:** The value from row 1 of the selected column
  
- **Auto-Resizing Tooltip**: The tooltip box automatically adjusts its size to fit the content
- Perfect for student mark sheets where:
  - Column A contains student names
  - Row 1 contains subject/test names
  - Helps you quickly verify you're entering marks in the correct cell

## Usage

### Setup Your Student Mark Sheet

1. **Row 1 (Headers)**: Add subject/test names in row 1 starting from column B
   - Example: B1="Mathematics", C1="English", D1="Science"

2. **Column A (Headers)**: Add student names in column A starting from row 2
   - Example: A2="John", A3="Sarah", A4="Mike"

3. **Data Area**: Enter marks in the grid formed by rows 2+ and columns B+

### Using the Add-In

1. **Enable Hover Mode**:
   - Click the "Pop" button in the ribbon
   - Button label changes to "Pop (ON)"
   - Tooltip box will now follow your cursor

2. **Navigate Cells**:
   - Select or move to any cell in your data area
   - The tooltip automatically displays the row name (student) and column name (subject)

3. **Disable Hover Mode**:
   - Click "Pop" again to turn off hover mode
   - Button returns to "Pop" label

## Technical Details

- **Built with**: Visual Studio Tools for Office (VSTO)
- **Target Framework**: .NET Framework 4.7.2
- **Excel Version**: Compatible with Excel 2013 and later
- **Language**: C# 7.3

## Error Fixes

### Fixed Issue: COMException when clearing cells
- **Previous Issue**: Setting Range.Value = "" caused COM exception (0x800A03EC)
- **Solution**: Implemented ClearContents() method which properly clears cells without triggering COM errors

## Installation

1. Build the project in Visual Studio
2. The add-in will automatically load when you open Excel
3. You'll see the "TabAddIns" ribbon tab with the buttons

## Files

- Ribbon1.cs - Main ribbon interface and event handlers
- CellInfoTooltip.cs - Tooltip display component
- ThisAddIn.cs - Add-in initialization

## License

Check the repository for license information.

## Repository

https://github.com/RajorshiDas/System_Project_Excel_Extension
