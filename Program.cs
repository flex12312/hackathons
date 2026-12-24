using ClosedXML.Excel;

class Program
{
    static void Main()
    {
        string path = Path.Combine(AppContext.BaseDirectory, "Хакатоны призовые.xlsx");
        using var wb = new XLWorkbook(path);
        var ws = wb.Worksheet(1);
        var best = new decimal[13];
        var p = new int[13];

        foreach (var r in ws.RowsUsed().Skip(1))
        {
            for (int j = 1; j <= 12; j++)
            {
                if (r.Cell(j + 1).TryGetValue<decimal>(out var x) && x > best[j])
                {
                    best[j] = x;
                    p[j] = r.RowNumber();
                }
            }
        }

        Console.WriteLine(best.Sum());
        for (int j = 1; j <= 12; j++)
        {
            if (p[j] == 0)
                continue;

            string name = ws.Cell(p[j], 1).GetString();
            Console.WriteLine($"{j}. {name}");
        }
    }
}
