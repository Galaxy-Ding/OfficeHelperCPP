using System.Diagnostics;
using System.Text;

public sealed class OfficeHelperCliBridge
{
    private readonly string _exePath;

    public OfficeHelperCliBridge(string exePath)
    {
        _exePath = exePath;
    }

    public int AnalyzeCanonical(string pptxPath, string outputJsonPath, out string stdout, out string stderr)
    {
        var args = $"--mode extract --input \"{pptxPath}\" --output \"{outputJsonPath}\"";
        return Run(args, out stdout, out stderr);
    }

    public int AnalyzeLegacy(
        string pptxPath,
        string outputJsonPath,
        string titleYamlPath,
        string titleVersion,
        bool titleFallback,
        bool titleDiagnostics,
        out string stdout,
        out string stderr)
    {
        var args =
            $"--mode extract-legacy --input \"{pptxPath}\" --output \"{outputJsonPath}\" " +
            $"--title-yaml \"{titleYamlPath}\" --title-version \"{titleVersion}\" " +
            $"--title-fallback {(titleFallback ? 1 : 0)} --title-diagnostics {(titleDiagnostics ? 1 : 0)}";
        return Run(args, out stdout, out stderr);
    }

    public int AnalyzeCanonicalCompat(
        string pptxPath,
        string outputJsonPath,
        string titleYamlPath,
        string titleVersion,
        bool titleFallback,
        bool titleDiagnostics,
        out string stdout,
        out string stderr)
    {
        var args =
            $"--mode extract-canonical-compat --input \"{pptxPath}\" --output \"{outputJsonPath}\" " +
            $"--title-yaml \"{titleYamlPath}\" --title-version \"{titleVersion}\" " +
            $"--title-fallback {(titleFallback ? 1 : 0)} --title-diagnostics {(titleDiagnostics ? 1 : 0)}";
        return Run(args, out stdout, out stderr);
    }

    public int CompareLegacyWithBaseline(
        string generatedLegacyJson,
        string baselineDebugJson,
        string diffReportJson,
        bool strictSchema,
        bool strictValues,
        out string stdout,
        out string stderr)
    {
        var args =
            $"--mode compare --input \"{generatedLegacyJson}\" --baseline \"{baselineDebugJson}\" --output \"{diffReportJson}\" " +
            $"--strict-schema {(strictSchema ? 1 : 0)} --strict-values {(strictValues ? 1 : 0)}";
        return Run(args, out stdout, out stderr);
    }

    private int Run(string args, out string stdout, out string stderr)
    {
        var psi = new ProcessStartInfo
        {
            FileName = _exePath,
            Arguments = args,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
            UseShellExecute = false,
            CreateNoWindow = true,
            StandardOutputEncoding = Encoding.UTF8,
            StandardErrorEncoding = Encoding.UTF8
        };

        using var process = Process.Start(psi)!;
        stdout = process.StandardOutput.ReadToEnd();
        stderr = process.StandardError.ReadToEnd();
        process.WaitForExit();
        return process.ExitCode;
    }
}
