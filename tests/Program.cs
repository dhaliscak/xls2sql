// On Windows, run dotnet run --project tests/SaveTests.csproj -c Release -f net8.0-windows
// and repeat with -f net48. Each run uses a private directory under the system temp folder.
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using xls2sql;

internal static class Program
{
    private static void Main()
    {
#if NET8_0_OR_GREATER
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
#endif
        var settings = new SqlSettings { TableName = "items", DatabaseName = "demo", Separator = 1000, TrimWhiteSpaces = true };
        string directory = Directory.CreateDirectory(Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString())).FullName;
        try
        {
            string input = Path.Combine(directory, "input.csv");
            string target = Path.Combine(directory, "items.txt");

            foreach (string csv in new[] { "", "id,name\r\n", " , \r\n1,foo\r\n" })
            {
                File.WriteAllText(input, csv);
                SheetData data = SheetReader.Load(input, "input");
                Expect<InvalidDataException>(() => SqlGenerator.Generate(settings, data));
            }

            var rows = new List<string[]> { new[] { "id", "name" } };
            for (int i = 0; i < 2050; i++)
                rows.Add(new[] { i.ToString(), "O'Neil 中文" });
            SqlOutput output = SqlGenerator.Generate(settings, new SheetData(rows));
            byte[] expected = Encoding.UTF8.GetBytes(output.ToText());

            Expect<InvalidOperationException>(() => SqlOutput.Empty.Save(target));
            Check(!File.Exists(target), "Empty output created a file.");
            File.WriteAllText(target, "previous script");
            Expect<InvalidOperationException>(() => SqlOutput.Empty.Save(target));
            using (File.Open(target, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                Expect<IOException>(() => output.Save(target));
            Check(File.ReadAllText(target) == "previous script", "A failed save changed the existing script.");
            Check(Directory.GetFiles(directory).Length == 2, "A failed save left a temporary file.");

            output.Save(target);
            Check(File.ReadAllBytes(target).SequenceEqual(expected), "Replacement changed the UTF-8 bytes.");
            File.Delete(target);
            output.Save(target);
            Check(File.ReadAllBytes(target).SequenceEqual(expected), "New file differs from preview.");
            Check(Directory.GetFiles(directory).Length == 2, "A successful save left a temporary file.");

            // A blank column between two named ones is still a supported input.
            File.WriteAllText(input, "id,,name\r\n1,x,y\r\n");
            var sparse = SqlGenerator.Generate(settings, SheetReader.Load(input, "input"));
            Check(sparse.ToText().Contains("('1', N'x')"), "The original positional column mapping changed.");
            Console.WriteLine("Save regression checks passed.");
        }
        finally
        {
            Directory.Delete(directory, recursive: true);
        }
    }

    private static void Expect<T>(Action action) where T : Exception
    {
        try { action(); }
        catch (T) { return; }
        throw new InvalidOperationException($"Expected {typeof(T).Name}.");
    }

    private static void Check(bool condition, string message)
    {
        if (!condition) throw new InvalidOperationException(message);
    }
}
