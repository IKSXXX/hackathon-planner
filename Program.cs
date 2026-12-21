using ClosedXML.Excel;
using System;
using System.Linq;

class Program
{
    static void Main()
    {
        var wb = new XLWorkbook("Хакатоны призовые.xlsx");
        var ws = wb.Worksheet(1);
        int n = ws.LastRowUsed().RowNumber();
        var a = new XLCellValue[n + 1, 13];

        foreach (var c in ws.Range(1, 1, n, 13).Cells())
            a[c.Address.RowNumber, c.Address.ColumnNumber - 1] = c.Value;

        decimal sum = 0;
        var p = new int[13];

        for (int j = 1; j <= 12; j++)
        {
            decimal best = 0;
            for (int i = 2; i <= n; i++)
            {
                if (!a[i, j].IsNumber) continue;

                decimal x = (decimal)a[i, j].GetNumber();
                if (x > best)
                {
                    best = x;
                    p[j] = i;
                }
            }
            sum += best;
        }

        Console.WriteLine(sum);
        Console.WriteLine(string.Join("\n", Enumerable.Range(1, 12)
            .Where(j => p[j] != 0)
            .Select(j => $"{j}. {a[p[j], 0]}")));
    }
}
