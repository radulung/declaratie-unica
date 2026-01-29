
using ClosedXML.Excel;

string filePath = "declaratie-2022.xlsx"; // Schimbă cu calea ta
string outputPath = "2022.xlsx"; // Sau același fișier dacă vrei să suprascrii
string sourceSheetName = "Closed Positions";
string isinColumn = "U"; // Coloana care conține ISIN-uri
string profitColumn = "K"; // Coloana care conține profitul
var cursMediuAnualUSD = 4.6885;

try
{
    // Încarcă workbook-ul existent
    string projectRoot = Directory.GetCurrentDirectory();
    string finalFilePath = Path.Combine(projectRoot, filePath);
    using (var workbook = new XLWorkbook(filePath))
    {
        // Verifică dacă worksheet-ul sursă există
        if (!workbook.TryGetWorksheet(sourceSheetName, out var sourceWorksheet))
        {
            Console.WriteLine($"Worksheet-ul '{sourceSheetName}' nu a fost găsit.");
            return;
        }

        // Colectează toate rândurile grupate după prefixul țării
        var countryRows = new SortedDictionary<string, List<IXLRow>>();
        var headerRow = sourceWorksheet.FirstRow(); // Presupunem că prima linie este header

        // Iterează prin toate rândurile (începând cu al doilea rând)
        foreach (var row in sourceWorksheet.RowsUsed().Skip(1))
        {
            var isinCell = row.Cell(isinColumn);

            string isin = isinCell.GetString();

            var countryPrefix = "1.Crypto";

            if (isin.Length >= 2)
                countryPrefix = isin.Substring(0, 2).ToUpper();

            if (!countryRows.ContainsKey(countryPrefix))
            {
                countryRows[countryPrefix] = new List<IXLRow>();
            }

            countryRows[countryPrefix].Add(row);
        }

        // Creează worksheet-uri noi pentru fiecare țară
        foreach (var country in countryRows.Keys)
        {
            // Șterge worksheet-ul existent dacă există
            if (workbook.Worksheets.Contains(country))
            {
                workbook.Worksheets.Delete(country);
            }

            var newWorksheet = workbook.Worksheets.Add(country);

            // Copiază header-ul
            for (int col = 1; col <= headerRow.CellsUsed().Count(); col++)
            {
                newWorksheet.Cell(1, col).Value = headerRow.Cell(col).Value;
            }

            // Copiază rândurile
            int currentRow = 2;
            foreach (var row in countryRows[country])
            {
                for (int col = 1; col <= row.CellsUsed().Count(); col++)
                {
                    newWorksheet.Cell(currentRow, col).Value = row.Cell(col).Value;
                }

                currentRow++;
            }

            // Adăugare header "Profit" în coloana X (coloana 24)
            newWorksheet.Cell(1, 24).Value = "Profit USD";
            newWorksheet.Cell(1, 25).Value = "Profit RON";

            // Calcul sumă profit și adăugare la final
            if (currentRow > 2) // Dacă există date
            {
                // Adăugare sumă pe coloana X
                newWorksheet.Cell(2, 24).FormulaA1 = $"SUM({profitColumn}2:{profitColumn}{currentRow - 1})";
                newWorksheet.Cell(2, 25).FormulaA1 = $"X2*{cursMediuAnualUSD.ToString(System.Globalization.CultureInfo.InvariantCulture)}";

                // Format the USD row differently
                newWorksheet.Cell(2, 25).Style.Font.Bold = true;
                newWorksheet.Cell(2, 25).Style.Fill.BackgroundColor = XLColor.LightBlue;
            }
        }

        // Salvează modificările
        workbook.SaveAs(outputPath);
        Console.WriteLine($"Procesul a fost finalizat cu succes. Fișierul a fost salvat la: {Path.GetFullPath(outputPath)}");
    }
}
catch (Exception ex)
{
    Console.WriteLine($"A apărut o eroare: {ex.Message}");
}
