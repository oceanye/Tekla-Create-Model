using System;
using System.Data.SQLite;
using System.IO;
using ICSharpCode.SharpZipLib.Zip;
using NPOI.XSSF.UserModel;

internal static class DependencySmoke
{
    private static int Main()
    {
        try
        {
            if (IntPtr.Size != 8) throw new Exception("Expected an x64 process.");
            if (typeof(ZipInputStream).Assembly.GetName().Version != new Version(1, 3, 3, 11))
                throw new Exception("The patched SharpZipLib assembly was not loaded.");

            byte[] data;
            var workbook = new XSSFWorkbook();
            using (var stream = new MemoryStream())
            {
                try
                {
                    workbook.CreateSheet("Smoke").CreateRow(0).CreateCell(0).SetCellValue("round-trip");
                    workbook.Write(stream);
                    data = stream.ToArray();
                }
                finally { workbook.Close(); }
            }
            workbook = new XSSFWorkbook(new MemoryStream(data));
            try
            {
                if (workbook.GetSheetAt(0).GetRow(0).GetCell(0).StringCellValue != "round-trip")
                    throw new Exception("NPOI XLSX round-trip failed.");
            }
            finally { workbook.Close(); }
            Console.WriteLine("PASS: NPOI XLSX write/read with patched SharpZipLib.");

            using (var connection = new SQLiteConnection("Data Source=:memory:;Version=3;"))
            {
                connection.Open();
                using (var command = connection.CreateCommand())
                {
                    command.CommandText = "SELECT 42";
                    if (Convert.ToInt32(command.ExecuteScalar()) != 42)
                        throw new Exception("SQLite query failed.");
                }
            }
            Console.WriteLine("PASS: x64 SQLite in-memory query.");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex);
            return 1;
        }
    }
}
