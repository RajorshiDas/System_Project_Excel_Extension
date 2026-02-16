using Microsoft.Office.Tools.Ribbon;
using Microsoft.Office.Interop.Excel;
using Excel = Microsoft.Office.Interop.Excel;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace ExcelAddIn1
{
    public partial class Ribbon1
    {
        private bool isHoverModeEnabled = false;
        private CellInfoTooltip tooltip;

        private void Ribbon1_Load(object sender, RibbonUIEventArgs e)
        {
            tooltip = new CellInfoTooltip();
        }

        private void btnHelloWorld_Click(object sender, RibbonControlEventArgs e)
        {
            Excel.Application app = Globals.ThisAddIn.Application;
            Excel.Worksheet activeSheet = (Excel.Worksheet)app.ActiveSheet;
            Excel.Range activeCell = (Excel.Range)app.ActiveCell;
            activeCell.Value = "Hello World";
        }

        private void btnclearHelloWorld_Click(object sender, RibbonControlEventArgs e)
        {
            Excel.Application app = Globals.ThisAddIn.Application;
            Excel.Worksheet activeSheet = (Excel.Worksheet)app.ActiveSheet;
            Excel.Range activeCell = (Excel.Range)app.ActiveCell;
            activeCell.ClearContents();
        }

        private void btnShowCellInfo_Click(object sender, RibbonControlEventArgs e)
        {
            Excel.Application app = Globals.ThisAddIn.Application;
            
            if (!isHoverModeEnabled)
            {
                isHoverModeEnabled = true;
                btnShowCellInfo.Label = "Pop (ON)";
                app.SheetSelectionChange += App_SheetSelectionChange;
            }
            else
            {
                isHoverModeEnabled = false;
                btnShowCellInfo.Label = "Pop";
                app.SheetSelectionChange -= App_SheetSelectionChange;
                tooltip.Hide();
            }
        }

        private void App_SheetSelectionChange(object Sh, Excel.Range Target)
        {
            if (!isHoverModeEnabled) return;

            try
            {
                Excel.Worksheet activeSheet = Sh as Excel.Worksheet;
                if (activeSheet == null)
                {
                    tooltip.Hide();
                    return;
                }

                int rowNumber = Target.Row;
                int columnNumber = Target.Column;

                Excel.Range rowHeaderCell = (Excel.Range)activeSheet.Cells[rowNumber, 1];
                Excel.Range columnHeaderCell = (Excel.Range)activeSheet.Cells[1, columnNumber];

                string rowName = rowHeaderCell.Value?.ToString() ?? "(empty)";
                string columnName = columnHeaderCell.Value?.ToString() ?? "(empty)";

                System.Drawing.Point cursorPos = System.Windows.Forms.Cursor.Position;
                tooltip.ShowTooltip(rowName, columnName, cursorPos);
            }
            catch
            {
                tooltip.Hide();
            }
        }

        private string GetColumnName(int columnNumber)
        {
            string columnName = "";
            
            while (columnNumber > 0)
            {
                int modulo = (columnNumber - 1) % 26;
                columnName = Convert.ToChar('A' + modulo) + columnName;
                columnNumber = (columnNumber - modulo) / 26;
            }
            
            return columnName;
        }
    }
}
