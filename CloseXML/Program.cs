using System;
using System.Data;
using ClosedXML.Excel;

namespace ClosedXmlExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // 1. Prepare sample data (DataTable format as used for a database or RDLC)
            DataTable dt = new DataTable("SalesReport");
            dt.Columns.Add("Product", typeof(string));
            dt.Columns.Add("Qty", typeof(int));
            dt.Columns.Add("Price", typeof(decimal));

            dt.Rows.Add("Apple", 10, 500);
            dt.Rows.Add("Orange", 5, 600);
            dt.Rows.Add("Banana", 12, 300);

            // 2. Create a new Excel Workbook
            using (var workbook = new XLWorkbook())
            {
                // Insert the DataTable directly into the worksheet (header and table style are added automatically)
                var worksheet = workbook.Worksheets.Add(dt, "Sales");

                // 3. Add a new column to calculate the Total
                worksheet.Cell("D1").Value = "Total";
                int lastRow = dt.Rows.Count + 1;

                for (int row = 2; row <= lastRow; row++)
                {
                    // Write Excel formula (Qty * Price)
                    worksheet.Cell(row, 4).FormulaA1 = $"=B{row}*C{row}";
                }

                // 4. Add Grand Total at the bottom
                int totalRow = lastRow + 1;
                worksheet.Cell(totalRow, 3).Value = "Grand Total:";
                worksheet.Cell(totalRow, 3).Style.Font.Bold = true;

                worksheet.Cell(totalRow, 4).FormulaA1 = $"=SUM(D2:D{lastRow})";
                worksheet.Cell(totalRow, 4).Style.Font.Bold = true;
                worksheet.Cell(totalRow, 4).Style.Fill.BackgroundColor = XLColor.LightYellow;

                // 5. Auto-fit column widths to content
                worksheet.Columns().AdjustToContents();

                // 6. Save to file
                string filePath = "SalesReport.xlsx";
                workbook.SaveAs(filePath);

                Console.WriteLine($"Excel file created successfully at: {filePath}");
            }
        }
    }
}
