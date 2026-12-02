using Syncfusion.XlsIO;
using Syncfusion.Drawing;

class Program
{
    static void Main(string[] args)
    {

        using (ExcelEngine excelEngine = new ExcelEngine())
        {
            IApplication application = excelEngine.Excel;

            // Create a workbook with one worksheet.
            IWorkbook workbook = application.Workbooks.Create(1);
            IWorksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "Sales";

            // Add data.
            worksheet.Range["A1"].Text = "Product";
            worksheet.Range["B1"].Text = "Quantity";
            worksheet.Range["C1"].Text = "Price";
            worksheet.Range["D1"].Text = "Total";

            worksheet.Range["A2"].Text = "Laptop";
            worksheet.Range["B2"].Number = 2;
            worksheet.Range["C2"].Number = 750;

            worksheet.Range["A3"].Text = "Monitor";
            worksheet.Range["B3"].Number = 3;
            worksheet.Range["C3"].Number = 250;

            worksheet.Range["A4"].Text = "Keyboard";
            worksheet.Range["B4"].Number = 5;
            worksheet.Range["C4"].Number = 50;

            worksheet.Range["A5"].Text = "Mouse";
            worksheet.Range["B5"].Number = 4;
            worksheet.Range["C5"].Number = 25;

            // Add formulas.
            worksheet.Range["D2"].Formula = "=B2*C2";
            worksheet.Range["D3"].Formula = "=B3*C3";
            worksheet.Range["D4"].Formula = "=B4*C4";
            worksheet.Range["D5"].Formula = "=B5*C5";

            worksheet.Range["C2:D5"].NumberFormat = "$#,##0.00";

            // Apply header formatting.
            worksheet.Range["A1:D1"].CellStyle.Font.Bold = true;
            worksheet.Range["A1:D1"].CellStyle.Color = Color.LightBlue;

            // Create a table.
            IListObject table = worksheet.ListObjects.Create( "SalesTable", worksheet.Range["A1:D5"]);

            table.BuiltInTableStyle = TableBuiltInStyles.TableStyleMedium2;

            // Create a chart.
            IChartShape chart = worksheet.Charts.Add();
            chart.ChartType = ExcelChartType.Column_Clustered;
            chart.DataRange = worksheet.Range["A1:D5"];
            chart.IsSeriesInRows = false;
            chart.ChartTitle = "Product Sales";

            // Position the chart.
            chart.TopRow = 7;
            chart.LeftColumn = 1;
            chart.BottomRow = 22;
            chart.RightColumn = 8;

            // Adjust column widths.
            worksheet.UsedRange.AutofitColumns();

            // Save the workbook in XLSB format.
            workbook.SaveAs(Path.GetFullPath("../../../Output/SalesReport.xlsb"));
        }
    }
}