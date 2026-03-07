namespace ThetisAutomation.Service
{
    using System.Diagnostics;
    using System.Text;
    using System.Text.Json;
    using ThetisAutomation.Models;

    public class XmlGenerationService
    {
        private readonly IWebHostEnvironment _env;
        private readonly IConfiguration _configuration;

        public XmlGenerationService(IWebHostEnvironment env, IConfiguration configuration)
        {
            _env = env;
            _configuration = configuration;
        }

        public async Task<PythonXmlResult> GenerateAsync(IndexModel model)
        {
            if (model.ExcelFile == null || model.ExcelFile.Length == 0)
                throw new Exception("Excel file is required.");

            string pythonExe = _configuration["PythonSettings:PythonExe"] ?? "python";
            string scriptPath = Path.Combine(_env.ContentRootPath, "Python", "generate_thetis_xml.py");

            string baseTempFolder = Path.Combine(_env.ContentRootPath, "App_Data", "XmlGeneration");
            Directory.CreateDirectory(baseTempFolder);

            string jobFolder = Path.Combine(baseTempFolder, Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(jobFolder);

            string inputExcelPath = Path.Combine(jobFolder, SanitizeFileName(model.ExcelFile.FileName));
            await using (var fs = new FileStream(inputExcelPath, FileMode.Create))
            {
                await model.ExcelFile.CopyToAsync(fs);
            }

            string outputFolder = Path.Combine(jobFolder, "output");
            Directory.CreateDirectory(outputFolder);

            string arguments = BuildArguments(
                scriptPath,
                inputExcelPath,
                model,
                outputFolder
            );

            var psi = new ProcessStartInfo
            {
                FileName = pythonExe,
                Arguments = arguments,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true,
                StandardOutputEncoding = Encoding.UTF8,
                StandardErrorEncoding = Encoding.UTF8
            };

            using var process = new Process { StartInfo = psi };

            process.Start();

            string stdout = await process.StandardOutput.ReadToEndAsync();
            string stderr = await process.StandardError.ReadToEndAsync();

            await process.WaitForExitAsync();

            string debugPath = Path.Combine(jobFolder, "python_debug.txt");
            await File.WriteAllTextAsync(
                debugPath,
                $"Exit Code: {process.ExitCode}{Environment.NewLine}{Environment.NewLine}" +
                $"STDOUT:{Environment.NewLine}{stdout}{Environment.NewLine}{Environment.NewLine}" +
                $"STDERR:{Environment.NewLine}{stderr}"
            );

            PythonXmlResult? result;
            try
            {
                result = JsonSerializer.Deserialize<PythonXmlResult>(stdout);
            }
            catch
            {
                throw new Exception("Failed to parse Python output. Raw output: " + stdout +
                    (string.IsNullOrWhiteSpace(stderr) ? "" : $" Error: {stderr}"));
            }

            if (result == null)
                throw new Exception("Python output was empty or invalid.");

            if (!result.Success)
                throw new Exception(string.IsNullOrWhiteSpace(result.Message)
                    ? "Python script failed."
                    : result.Message);

            // Optional: make returned paths relative or verify files exist
            if (!string.IsNullOrWhiteSpace(result.ProcessedExcel) && !File.Exists(result.ProcessedExcel))
                throw new Exception("Processed Excel file was not created.");

            foreach (var file in result.Files)
            {
                if (!File.Exists(file))
                    throw new Exception($"Expected XML file not found: {file}");
            }

            return result;
        }

        private static string BuildArguments(
            string scriptPath,
            string inputExcelPath,
            IndexModel model,
            string outputFolder)
        {
            var args = new StringBuilder();

            args.Append(Quote(scriptPath)).Append(' ');
            args.Append("--input ").Append(Quote(inputExcelPath)).Append(' ');
            args.Append("--sheet ").Append(Quote(model.SheetName ?? "Sheet1")).Append(' ');
            args.Append("--output-folder ").Append(Quote(outputFolder)).Append(' ');
            args.Append("--output-base ").Append(Quote(model.OutputBaseName ?? "Voyage_Emissions")).Append(' ');
            args.Append("--ship-imo ").Append(Quote(model.ShipImo)).Append(' ');
            args.Append("--ship-type ").Append(Quote(model.ShipType)).Append(' ');

            if (string.Equals(model.ShipType?.Replace(" ", "").Replace("-", ""), "ROPAX",
                StringComparison.OrdinalIgnoreCase))
            {
                args.Append("--passenger-cargo-field-code ")
                    .Append(Quote(model.PassengerCargoFieldCode)).Append(' ');
                args.Append("--cargo-mass-field-code ")
                    .Append(Quote(model.CargoMassFieldCode)).Append(' ');
            }
            else
            {
                args.Append("--cargo-field-code ")
                    .Append(Quote(model.CargoFieldCode)).Append(' ');
            }

            // Fixed template fuel columns, only codes from UI
            args.Append("--fuel ").Append(Quote($"HFO:15:25:{model.HfoThetisCode}")).Append(' ');
            args.Append("--fuel ").Append(Quote($"MGO:16:26:{model.MgoThetisCode}"));

            return args.ToString();
        }

        private static string Quote(string value)
        {
            return $"\"{value.Replace("\"", "\\\"")}\"";
        }

        private static string SanitizeFileName(string fileName)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
                fileName = fileName.Replace(c, '_');

            return fileName;
        }
    }
}
