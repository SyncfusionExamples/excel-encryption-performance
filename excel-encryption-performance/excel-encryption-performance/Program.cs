using Syncfusion.XlsIO;
using System.Diagnostics;

class Program
{
    static void Main(string[] args)
    {
        string? inputPath = args.Length > 0 ? args[0] : null;
        if (inputPath == null)
        {
            Console.Write("Enter the input Excel file path: ");
            inputPath = Console.ReadLine()?.Trim().Trim('"');
        }

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file not found: {inputPath}");
            return;
        }

        string outputFolder = Path.GetFullPath(Path.Combine(AppContext.BaseDirectory, "../../../Output"));
        Directory.CreateDirectory(outputFolder);
        string outputPath = Path.Combine(outputFolder,
            $"{Path.GetFileNameWithoutExtension(inputPath)}_encrypted{Path.GetExtension(inputPath)}");

        // Initialize ExcelEngine
        using (ExcelEngine excelEngine = new ExcelEngine())
        {
            IApplication application = excelEngine.Excel;

            //Set the default application version
            application.DefaultVersion = ExcelVersion.Xlsx;

            Stopwatch totalWatch = Stopwatch.StartNew();
            Stopwatch watch = new Stopwatch();

            // Step 1: Open the Excel document
            watch.Start();

            //Load the existing Excel workbook into IWorkbook
            IWorkbook workbook = application.Workbooks.Open(inputPath);

            watch.Stop();
            Console.WriteLine($"Excel Open Document completed in {(watch.ElapsedMilliseconds)}");

            // Step 2: Set the password to encrypt the Excel document
            watch.Restart();

            workbook.PasswordToOpen = "syncfusion";

            watch.Stop();
            Console.WriteLine($"Excel Set Password completed in {(watch.ElapsedMilliseconds)}");

            // Step 3: Save the Excel document
            watch.Restart();

            //Save the Excel document
            workbook.SaveAs(outputPath);

            watch.Stop();
            Console.WriteLine($"Excel Save Document completed in {(watch.ElapsedMilliseconds)}");

            totalWatch.Stop();

            Console.WriteLine($"Excel Total processing time: {(totalWatch.ElapsedMilliseconds)}");
            Console.WriteLine($"Encrypted file saved to: {outputPath}");
        }
    }
}
