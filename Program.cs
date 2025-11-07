using System;
using ClosedXML.Excel;
using System.Globalization;

namespace TimesheetCreator;

class Program
{
    static void Main()
    {
        string filePath = "Timesheets.xlsx";

        int[] years = { 2025, 2026, 2027, 2028, 2029, 2030 };

        using (var workbook = new XLWorkbook())
        {
            foreach (var year in years)
            {
                var worksheet = workbook.AddWorksheet(year.ToString());

                // Headers
                worksheet.Cell(1, 1).Value = "MONTH";
                worksheet.Cell(1, 2).Value = "DAY OF MONTH";
                worksheet.Cell(1, 3).Value = "DAY OF WEEK";
                worksheet.Cell(1, 4).Value = "TICKET NUMBER";
                worksheet.Cell(1, 5).Value = "DAYS WORK";

                // Format headers
                var headerRange = worksheet.Range(1, 1, 1, 5);
                headerRange.Style.Font.Bold = true;
                headerRange.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;

                int currentRow = 2;

                for (int month = 1; month <= 12; month++)
                {
                    string monthName = new DateTime(year, month, 1).ToString("MMMM");
                    int daysInMonth = DateTime.DaysInMonth(year, month);
                    bool firstDay = true;
                    int monthStartRow = currentRow;

                    for (int day = 1; day <= daysInMonth; day++)
                    {
                        worksheet.Cell(currentRow, 1).Value = firstDay ? monthName : "";
                        worksheet.Cell(currentRow, 2).Value = day;
                        worksheet.Cell(currentRow, 3).Value = new DateTime(year, month, day).DayOfWeek.ToString();
                        worksheet.Cell(currentRow, 4).Value = "";
                        worksheet.Cell(currentRow, 5).Value = "";
                        firstDay = false;
                        currentRow++;
                    }

                    // Total row
                    worksheet.Cell(currentRow, 4).Value = "Total";
                    worksheet.Cell(currentRow, 4).Style.Font.Bold = true;
                    worksheet.Cell(currentRow, 5).FormulaA1 = $"=SUM(E{monthStartRow}:E{currentRow-1})";
                    currentRow++;

                    // Blank row after month
                    currentRow++;
                }

                // Set column widths neatly
                worksheet.Columns(1, 5).AdjustToContents();
            }

            workbook.SaveAs(filePath);
        }

        Console.WriteLine($"Excel file saved as {filePath}");
    }
}
