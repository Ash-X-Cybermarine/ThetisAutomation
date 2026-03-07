using System.Diagnostics;

namespace ThetisAutomation;

public static class PythonExecutor
{
    public static async Task<(bool Success, string Output, string Error)> ExecuteScriptAsync(string scriptPath, string logPath)
    {
        try
        {
            var startInfo = new ProcessStartInfo
            {
                FileName = "python",
                Arguments = $"\"{scriptPath}\"",
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                UseShellExecute = false,
                CreateNoWindow = true
            };

            using var process = new Process { StartInfo = startInfo };
            process.Start();

            string output = await process.StandardOutput.ReadToEndAsync();
            string error = await process.StandardError.ReadToEndAsync();

            await process.WaitForExitAsync();

            string logContent = $"--- Execution at {DateTime.Now} ---\nOutput:\n{output}\nError:\n{error}\nExit Code: {process.ExitCode}\n";
            await File.AppendAllTextAsync(logPath, logContent);

            return (process.ExitCode == 0, output, error);
        }
        catch (Exception ex)
        {
            string errorLog = $"--- Execution Failed at {DateTime.Now} ---\nException: {ex.Message}\n";
            await File.AppendAllTextAsync(logPath, errorLog);
            return (false, string.Empty, ex.Message);
        }
    }
}
