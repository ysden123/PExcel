using ExcelDataReader;

namespace PExcel
{
    internal class Book1
    {
        private static readonly string _fileName = @"Data\Book1.xlsx";

        public static void ReadAllRows()
        {
            Console.WriteLine("==>ReadAllRows");

            try
            {
                using var stream = File.Open(_fileName, FileMode.Open, FileAccess.Read);
                using var reader = ExcelReaderFactory.CreateReader(stream);

                Console.WriteLine($"Number of sheets: {reader.ResultsCount} ");
                Console.WriteLine($"Current sheet: {reader.Name} ");
                Console.WriteLine($"Number of rows: {reader.RowCount} ");
                do
                {
                    Console.WriteLine($"reader.ActiveSheet: {reader.ActiveSheet}");
                    bool firstRowAsHeader = true;
                    while (reader.Read())
                    {
                        if (firstRowAsHeader)
                        {
                            firstRowAsHeader = false;
                            continue; // Skip header row
                        }

                        for (int i = 0; i < reader.FieldCount; i++)
                        {
                            Console.Write($"{reader.GetValue(i)}\t");
                        }
                        Console.WriteLine();
                    }
                } while (reader.NextResult());
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
       
        public static void ReadAllRowsWithLoop()
        {
            Console.WriteLine("==>ReadAllRowsWithLoop");

            try
            {
                using var stream = File.Open(_fileName, FileMode.Open, FileAccess.Read);
                using var reader = ExcelReaderFactory.CreateReader(stream);

                Console.WriteLine($"Number of sheets: {reader.ResultsCount} ");
                Console.WriteLine($"Current sheet: {reader.Name} ");
                Console.WriteLine($"Number of rows: {reader.RowCount} ");
                do
                {
                    Console.WriteLine($"reader.ActiveSheet: {reader.ActiveSheet}");
                    for (int row = 1; row <= reader.RowCount; row++)
                    {
                        reader.Read();
                        if (row == 1)
                        {
                            continue; // Skip header row
                        }
                        for (int i = 0; i < reader.FieldCount; i++)
                        {
                            Console.Write($"{reader.GetValue(i)}\t");
                        }
                        Console.WriteLine();
                    }
                } while (reader.NextResult());
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        public static void Read4LINQ()
        {
            Console.WriteLine("==>Read4LINQ");

            try
            {
                using var stream = File.Open(_fileName, FileMode.Open, FileAccess.Read);
                using var reader = ExcelReaderFactory.CreateReader(stream);

                var query = from value in GettValuesFrom1stColumn(reader)
                            where value > 4
                            orderby value descending
                            select value;

                Console.WriteLine("1st query execution");
                foreach (var item in query.ToList())
                {
                    Console.WriteLine(item);
                }

                // ...

                Console.WriteLine("2nd query execution");
                foreach (var item in query.ToList())
                {
                    Console.WriteLine(item);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        public static IEnumerable<double> GettValuesFrom1stColumn(IExcelDataReader? reader)
        {
            if (reader == null)
            {
                yield break;
            }

            reader.Reset();

            for (int row = 1; row <= reader.RowCount; row++)
            {
                reader.Read();
                if (row == 1)
                {
                    continue; // Skip header row
                }

                if (reader.FieldCount > 0 && reader.GetDouble(0) is double value)
                {
                    yield return value;
                }
            }
        }
    }
}
