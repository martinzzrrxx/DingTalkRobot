using System.Diagnostics;
using System.Globalization;
using System.Text;

Console.OutputEncoding = Encoding.UTF8;

const string CommitPrefix = "<<<COMMIT>>>";
const string DefaultRepoPath = @"C:\Dev\branches\v26";

string repoPath = DefaultRepoPath;
string? outputPath = null;

for (int i = 0; i < args.Length; i++)
{
    switch (args[i])
    {
        case "-h":
        case "--help":
            PrintUsage();
            return 0;

        case "-r":
        case "--repo":
            if (i + 1 >= args.Length) return Fail("Missing value for --repo.");
            repoPath = args[++i];
            break;

        case "-o":
        case "--output":
            if (i + 1 >= args.Length) return Fail("Missing value for --output.");
            outputPath = args[++i];
            break;

        default:
            if (args[i].StartsWith('-')) return Fail($"Unknown option: {args[i]}");
            repoPath = args[i];
            break;
    }
}

if (!Directory.Exists(repoPath))
{
    Console.Error.WriteLine($"Error: Repository directory not found: {repoPath}");
    return 1;
}

DateTimeOffset until = DateTimeOffset.Now;
DateTimeOffset since = until.AddHours(-24);

// Equivalent git command:
// git -C <repoPath> -c core.quotepath=false -c i18n.logOutputEncoding=utf-8 log --use-mailmap --no-merges --numstat --since="<since>" --until="<until>" --format="<<<COMMIT>>>%x1f%aN"
var psi = new ProcessStartInfo("git")
{
    RedirectStandardOutput = true,
    RedirectStandardError = true,
    UseShellExecute = false,
    CreateNoWindow = true,
    StandardOutputEncoding = Encoding.UTF8,
    StandardErrorEncoding = Encoding.UTF8
};

psi.ArgumentList.Add("-C");
psi.ArgumentList.Add(repoPath);
psi.ArgumentList.Add("-c");
psi.ArgumentList.Add("core.quotepath=false");
psi.ArgumentList.Add("-c");
psi.ArgumentList.Add("i18n.logOutputEncoding=utf-8");
psi.ArgumentList.Add("log");
psi.ArgumentList.Add("--use-mailmap");
psi.ArgumentList.Add("--no-merges");
psi.ArgumentList.Add("--numstat");
psi.ArgumentList.Add($"--since={since:yyyy-MM-ddTHH:mm:sszzz}");
psi.ArgumentList.Add($"--until={until:yyyy-MM-ddTHH:mm:sszzz}");
psi.ArgumentList.Add($"--format={CommitPrefix}%x1f%aN");

using var process = Process.Start(psi);
if (process is null)
{
    Console.Error.WriteLine("Error: Failed to start git. Ensure git is installed and in PATH.");
    return 1;
}

Task<string> stderrTask = process.StandardError.ReadToEndAsync();
var statsByDev = new Dictionary<string, DevStats>(StringComparer.OrdinalIgnoreCase);
DevStats? current = null;

while (await process.StandardOutput.ReadLineAsync() is { } line)
{
    if (string.IsNullOrWhiteSpace(line)) continue;

    if (line.StartsWith(CommitPrefix + "\u001f", StringComparison.Ordinal))
    {
        string author = line[(CommitPrefix.Length + 1)..].Trim();
        if (!statsByDev.TryGetValue(author, out current))
        {
            current = new DevStats(author);
            statsByDev[author] = current;
        }
        current.Commits++;
        continue;
    }

    if (current is null) continue;

    string[] parts = line.Split('\t', 3);
    if (parts.Length < 3) continue;

    bool validAdd = parts[0] == "-" || long.TryParse(parts[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out _);
    bool validDel = parts[1] == "-" || long.TryParse(parts[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out _);
    if (!validAdd || !validDel) continue;

    current.Files++;
    current.Additions += parts[0] == "-" ? 0 : long.Parse(parts[0], CultureInfo.InvariantCulture);
    current.Deletions += parts[1] == "-" ? 0 : long.Parse(parts[1], CultureInfo.InvariantCulture);
}

await process.WaitForExitAsync();
string stderr = await stderrTask;

if (process.ExitCode != 0)
{
    Console.Error.WriteLine($"git failed (exit code {process.ExitCode}):");
    Console.Error.WriteLine(stderr.Trim());
    return process.ExitCode;
}

List<DevStats> rows = statsByDev.Values
    .OrderByDescending(x => x.Commits)
    .ThenByDescending(x => x.Additions)
    .ThenBy(x => x.Developer, StringComparer.OrdinalIgnoreCase)
    .ToList();

string markdown = rows.Count == 0
    ? "No commits found in the last 24 hours." + Environment.NewLine
    : BuildMarkdownTable(rows);

Console.Write(markdown);

if (!string.IsNullOrWhiteSpace(outputPath))
{
    string fullPath = Path.GetFullPath(outputPath);
    string? dir = Path.GetDirectoryName(fullPath);
    if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
    await File.WriteAllTextAsync(fullPath, markdown, new UTF8Encoding(false));
    Console.WriteLine($"\nSaved to: {fullPath}");
}

return 0;

static string BuildMarkdownTable(List<DevStats> rows)
{
    string[] headers = ["Developer", "Commits", "Files", "Additions", "Deletions"];
    var dataRows = rows.Select(r => new[]
    {
        EscapeMarkdown(r.Developer),
        r.Commits.ToString("N0", CultureInfo.InvariantCulture),
        r.Files.ToString("N0", CultureInfo.InvariantCulture),
        r.Additions.ToString("N0", CultureInfo.InvariantCulture),
        r.Deletions.ToString("N0", CultureInfo.InvariantCulture)
    }).ToList();

    string[] totalRow =
    [
        $"**Total ({rows.Count})**",
        $"**{rows.Sum(x => x.Commits).ToString("N0", CultureInfo.InvariantCulture)}**",
        $"**{rows.Sum(x => x.Files).ToString("N0", CultureInfo.InvariantCulture)}**",
        $"**{rows.Sum(x => x.Additions).ToString("N0", CultureInfo.InvariantCulture)}**",
        $"**{rows.Sum(x => x.Deletions).ToString("N0", CultureInfo.InvariantCulture)}**"
    ];

    int[] widths = headers.Select(h => h.Length).ToArray();
    foreach (var row in dataRows.Append(totalRow))
    {
        for (int i = 0; i < row.Length; i++)
        {
            widths[i] = Math.Max(widths[i], row[i].Length);
        }
    }

    var sb = new StringBuilder();
    sb.AppendLine(FormatRow(headers, widths));
    sb.AppendLine($"| :{new string('-', widths[0] - 1)} | {string.Join(" | ", widths.Skip(1).Select(w => new string('-', w - 1) + ":"))} |");
    foreach (var row in dataRows)
    {
        sb.AppendLine(FormatRow(row, widths));
    }
    sb.AppendLine(FormatRow(totalRow, widths));
    return sb.ToString();
}

static string FormatRow(string[] cells, int[] widths)
{
    var sb = new StringBuilder("|");
    for (int i = 0; i < cells.Length; i++)
    {
        string padded = i == 0 ? cells[i].PadRight(widths[i]) : cells[i].PadLeft(widths[i]);
        sb.Append(' ').Append(padded).Append(" |");
    }
    return sb.ToString();
}

static string EscapeMarkdown(string text) =>
    text.Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");

static int Fail(string message)
{
    Console.Error.WriteLine($"Error: {message}\n");
    PrintUsage();
    return 1;
}

static void PrintUsage()
{
    Console.WriteLine("""
        Usage:
          GitCommitStats [repoPath] [-o <output.md>]

        Options:
          -r, --repo <path>     Git repository path (default: C:\Dev\branches\v26)
          -o, --output <path>   Save Markdown output to file (UTF-8)
          -h, --help            Show help
        """);
}

sealed class DevStats(string developer)
{
    public string Developer { get; } = developer;
    public long Commits { get; set; }
    public long Files { get; set; }
    public long Additions { get; set; }
    public long Deletions { get; set; }
}
