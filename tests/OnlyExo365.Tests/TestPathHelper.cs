using System.Diagnostics;
using System.Runtime.CompilerServices;

namespace OnlyExo365.Tests;

internal static class TestPathHelper
{
    private static readonly Lazy<string> RepositoryRoot = new(ResolveRepositoryRoot);
    private static readonly Lazy<string> ScratchRoot = new(ResolveScratchRoot);

    public static string NewFixturePath([CallerFilePath] string source = "")
        => Path.Combine(ScratchRoot.Value, Path.GetFileNameWithoutExtension(source) + "-" + Guid.NewGuid().ToString("N"));

    private static string ResolveScratchRoot()
    {
        var start = new ProcessStartInfo("pwsh")
        {
            WorkingDirectory = RepositoryRoot.Value,
            UseShellExecute = false,
            RedirectStandardOutput = true,
            CreateNoWindow = true
        };
        foreach (var argument in new[] { "-NoProfile", "-Command", ". ./scripts/internal/common.ps1; New-ArtifactScratchDirectory (Get-Location).Path 'tests'" })
            start.ArgumentList.Add(argument);
        using var process = Process.Start(start)!;
        var path = process.StandardOutput.ReadToEnd().Trim();
        process.WaitForExit();
        if (process.ExitCode != 0 || !Path.IsPathFullyQualified(path) || !Directory.Exists(path))
            throw new IOException("Unable to initialize the test fixture directory.");
        return path;
    }

    public static string GetRepositoryPath(params string[] segments)
    {
        return Path.GetFullPath(Path.Combine(RepositoryRoot.Value, Path.Combine(segments)));
    }

    private static string ResolveRepositoryRoot()
    {
        foreach (var candidateRoot in EnumerateCandidateRoots())
        {
            if (File.Exists(Path.Combine(candidateRoot, "OnlyExo365.sln")) &&
                File.Exists(Path.Combine(candidateRoot, "global.json")) &&
                File.Exists(Path.Combine(candidateRoot, "Directory.Build.props")))
            {
                return candidateRoot;
            }
        }

        throw new DirectoryNotFoundException(
            $"Unable to resolve the repository root from '{AppContext.BaseDirectory}' or '{Directory.GetCurrentDirectory()}'.");
    }

    private static IEnumerable<string> EnumerateCandidateRoots([CallerFilePath] string source = "")
    {
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var startPath in new[] { Environment.GetEnvironmentVariable("ONLYEXO365_REPOSITORY_ROOT"),
                     AppContext.BaseDirectory, Directory.GetCurrentDirectory(), Path.GetDirectoryName(source) })
        {
            if (string.IsNullOrWhiteSpace(startPath))
            {
                continue;
            }

            var current = new DirectoryInfo(Path.GetFullPath(startPath));
            while (current is not null)
            {
                if (seen.Add(current.FullName))
                {
                    yield return current.FullName;
                }

                current = current.Parent;
            }
        }
    }
}

