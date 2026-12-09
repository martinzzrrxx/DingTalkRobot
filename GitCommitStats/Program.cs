using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;

namespace GitCommitStats
{
    internal class Program
    {
        private const string CommitPrefix = "<<<COMMIT>>>";
        private const string DefaultRepoPath = @"C:\Dev\branches\v26";

        private static int Main(string[] args)
        {
            Console.OutputEncoding = Encoding.UTF8;

            string repoPath = DefaultRepoPath;
            string outputPath = null;

            for (int i = 0; i < args.Length; i++)
            {
                string arg = args[i];
                if (arg == "-h" || arg == "--help")
                {
                    PrintUsage();
                    return 0;
                }
                else if (arg == "-r" || arg == "--repo")
                {
                    if (i + 1 >= args.Length) return Fail("Missing value for --repo.");
                    repoPath = args[++i];
                }
                else if (arg == "-o" || arg == "--output")
                {
                    if (i + 1 >= args.Length) return Fail("Missing value for --output.");
                    outputPath = args[++i];
                }
                else
                {
                    if (arg.StartsWith("-")) return Fail("Unknown option: " + arg);
                    repoPath = arg;
                }
            }

            if (!Directory.Exists(repoPath))
            {
                Console.Error.WriteLine("Error: Repository directory not found: " + repoPath);
                return 1;
            }

            DateTime until = DateTime.Now;
            DateTime since = until.AddHours(-24);

            string gitArgs = string.Join(" ", new string[]
            {
                "-C", QuoteArg(repoPath),
                "-c", "core.quotepath=false",
                "-c", "i18n.logOutputEncoding=utf-8",
                "log",
                "--use-mailmap",
                "--no-merges",
                "--numstat",
                QuoteArg("--since=" + FormatGitTimestamp(since)),
                QuoteArg("--until=" + FormatGitTimestamp(until)),
                QuoteArg("--format=" + CommitPrefix + "%x1f%aN")
            });

            // Equivalent git command:
            // git -C <repoPath> -c core.quotepath=false -c i18n.logOutputEncoding=utf-8 log --use-mailmap --no-merges --numstat --since="<since>" --until="<until>" --format="<<<COMMIT>>>%x1f%aN"
            ProcessStartInfo psi = new ProcessStartInfo("git", gitArgs);
            psi.RedirectStandardOutput = true;
            psi.RedirectStandardError = true;
            psi.UseShellExecute = false;
            psi.CreateNoWindow = true;
            psi.StandardOutputEncoding = Encoding.UTF8;
            psi.StandardErrorEncoding = Encoding.UTF8;

            Dictionary<string, DevStats> statsByDev = new Dictionary<string, DevStats>(StringComparer.OrdinalIgnoreCase);
            StringBuilder stderrBuilder = new StringBuilder();
            int exitCode;

            using (Process process = new Process())
            {
                process.StartInfo = psi;
                process.ErrorDataReceived += delegate(object sender, DataReceivedEventArgs e)
                {
                    if (e.Data != null)
                    {
                        lock (stderrBuilder)
                        {
                            stderrBuilder.AppendLine(e.Data);
                        }
                    }
                };

                try
                {
                    if (!process.Start())
                    {
                        Console.Error.WriteLine("Error: Failed to start git. Ensure git is installed and in PATH.");
                        return 1;
                    }
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine("Error: Failed to start git: " + ex.Message);
                    return 1;
                }

                process.BeginErrorReadLine();

                DevStats current = null;
                string line;
                while ((line = process.StandardOutput.ReadLine()) != null)
                {
                    if (IsNullOrWhiteSpace(line)) continue;

                    if (line.StartsWith(CommitPrefix + "\u001f", StringComparison.Ordinal))
                    {
                        string author = line.Substring(CommitPrefix.Length + 1).Trim();
                        if (!statsByDev.TryGetValue(author, out current))
                        {
                            current = new DevStats(author);
                            statsByDev[author] = current;
                        }
                        current.Commits++;
                        continue;
                    }

                    if (current == null) continue;

                    string[] parts = line.Split(new char[] { '\t' }, 3);
                    if (parts.Length < 3) continue;

                    long added = 0;
                    long deleted = 0;
                    bool validAdd = parts[0] == "-" || long.TryParse(parts[0], NumberStyles.Integer, CultureInfo.InvariantCulture, out added);
                    bool validDel = parts[1] == "-" || long.TryParse(parts[1], NumberStyles.Integer, CultureInfo.InvariantCulture, out deleted);
                    if (!validAdd || !validDel) continue;

                    current.Files++;
                    current.Additions += added;
                    current.Deletions += deleted;
                }

                process.WaitForExit();
                exitCode = process.ExitCode;
            }

            if (exitCode != 0)
            {
                Console.Error.WriteLine("git failed (exit code " + exitCode + "):");
                Console.Error.WriteLine(stderrBuilder.ToString().Trim());
                return exitCode;
            }

            List<DevStats> rows = new List<DevStats>(statsByDev.Values);
            rows.Sort(CompareDevStats);

            string markdown = rows.Count == 0
                ? "No commits found in the last 24 hours." + Environment.NewLine
                : BuildMarkdownTable(rows);

            Console.Write(markdown);

            if (!IsNullOrWhiteSpace(outputPath))
            {
                string fullPath = Path.GetFullPath(outputPath);
                string dir = Path.GetDirectoryName(fullPath);
                if (!IsNullOrEmpty(dir))
                {
                    Directory.CreateDirectory(dir);
                }
                File.WriteAllText(fullPath, markdown, new UTF8Encoding(false));
                Console.WriteLine();
                Console.WriteLine("Saved to: " + fullPath);
            }

            return 0;
        }

        private static int CompareDevStats(DevStats x, DevStats y)
        {
            int cmp = (y.Additions + y.Deletions).CompareTo(x.Additions + x.Deletions);
            if (cmp != 0) return cmp;
            cmp = y.Commits.CompareTo(x.Commits);
            if (cmp != 0) return cmp;
            cmp = y.Additions.CompareTo(x.Additions);
            if (cmp != 0) return cmp;
            return StringComparer.OrdinalIgnoreCase.Compare(x.Developer, y.Developer);
        }

        private static string BuildMarkdownTable(List<DevStats> rows)
        {
            string[] headers = new string[] { "Name", "Rev.", "Files", "Add", "Del" };
            List<string[]> dataRows = new List<string[]>(rows.Count);

            long totalCommits = 0;
            long totalFiles = 0;
            long totalAdditions = 0;
            long totalDeletions = 0;

            for (int i = 0; i < rows.Count; i++)
            {
                DevStats r = rows[i];
                totalCommits += r.Commits;
                totalFiles += r.Files;
                totalAdditions += r.Additions;
                totalDeletions += r.Deletions;

                dataRows.Add(new string[]
                {
                    (i + 1) + ". " + EscapeMarkdown(ShortName(r.Developer)),
                    r.Commits.ToString("N0", CultureInfo.InvariantCulture),
                    r.Files.ToString("N0", CultureInfo.InvariantCulture),
                    r.Additions.ToString("N0", CultureInfo.InvariantCulture),
                    r.Deletions.ToString("N0", CultureInfo.InvariantCulture)
                });
            }

            string[] totalRow = new string[]
            {
                "**Total (" + rows.Count + ")**",
                "**" + totalCommits.ToString("N0", CultureInfo.InvariantCulture) + "**",
                "**" + totalFiles.ToString("N0", CultureInfo.InvariantCulture) + "**",
                "**" + totalAdditions.ToString("N0", CultureInfo.InvariantCulture) + "**",
                "**" + totalDeletions.ToString("N0", CultureInfo.InvariantCulture) + "**"
            };

            int[] widths = new int[headers.Length];
            for (int i = 0; i < headers.Length; i++)
            {
                widths[i] = headers[i].Length;
            }

            for (int i = 0; i < dataRows.Count; i++)
            {
                string[] row = dataRows[i];
                for (int j = 0; j < row.Length; j++)
                {
                    if (row[j].Length > widths[j]) widths[j] = row[j].Length;
                }
            }

            for (int j = 0; j < totalRow.Length; j++)
            {
                if (totalRow[j].Length > widths[j]) widths[j] = totalRow[j].Length;
            }

            StringBuilder sb = new StringBuilder();
            sb.AppendLine(FormatRow(headers, widths));

            string[] alignCells = new string[widths.Length];
            alignCells[0] = ":" + new string('-', widths[0] - 1);
            for (int i = 1; i < widths.Length; i++)
            {
                alignCells[i] = new string('-', widths[i] - 1) + ":";
            }
            sb.AppendLine("| " + string.Join(" | ", alignCells) + " |");

            for (int i = 0; i < dataRows.Count; i++)
            {
                sb.AppendLine(FormatRow(dataRows[i], widths));
            }
            // sb.AppendLine(FormatRow(totalRow, widths));
            return sb.ToString();
        }

        private static string FormatRow(string[] cells, int[] widths)
        {
            StringBuilder sb = new StringBuilder("|");
            for (int i = 0; i < cells.Length; i++)
            {
                string padded = i == 0 ? cells[i].PadRight(widths[i]) : cells[i].PadLeft(widths[i]);
                sb.Append(' ').Append(padded).Append(" |");
            }
            return sb.ToString();
        }

        private static string EscapeMarkdown(string text)
        {
            return text.Replace("|", "\\|").Replace("\r", " ").Replace("\n", " ");
        }
        private static string ShortName(string name) {
          int idx = name.IndexOf(' ');
          if (idx > 0) return name.Substring(0, idx);
          return name;
        }

        private static string FormatGitTimestamp(DateTime dt)
        {
            TimeSpan offset = TimeZone.CurrentTimeZone.GetUtcOffset(dt);
            string sign = offset < TimeSpan.Zero ? "-" : "+";
            TimeSpan absOffset = offset.Duration();
            return string.Format(
                CultureInfo.InvariantCulture,
                "{0:yyyy-MM-ddTHH:mm:ss}{1}{2:00}:{3:00}",
                dt,
                sign,
                (int)absOffset.TotalHours,
                absOffset.Minutes);
        }

        private static string QuoteArg(string arg)
        {
            if (arg.Length == 0) return "\"\"";
            if (arg.IndexOfAny(new char[] { ' ', '\t', '"' }) < 0) return arg;

            StringBuilder sb = new StringBuilder();
            sb.Append('"');
            int backslashes = 0;
            for (int i = 0; i < arg.Length; i++)
            {
                char c = arg[i];
                if (c == '\\')
                {
                    backslashes++;
                }
                else if (c == '"')
                {
                    sb.Append('\\', backslashes * 2 + 1);
                    sb.Append('"');
                    backslashes = 0;
                }
                else
                {
                    if (backslashes > 0)
                    {
                        sb.Append('\\', backslashes);
                        backslashes = 0;
                    }
                    sb.Append(c);
                }
            }
            if (backslashes > 0)
            {
                sb.Append('\\', backslashes * 2);
            }
            sb.Append('"');
            return sb.ToString();
        }

        private static bool IsNullOrEmpty(string value)
        {
            return value == null || value.Length == 0;
        }

        private static bool IsNullOrWhiteSpace(string value)
        {
            return value == null || value.Trim().Length == 0;
        }

        private static int Fail(string message)
        {
            Console.Error.WriteLine("Error: " + message);
            Console.Error.WriteLine();
            PrintUsage();
            return 1;
        }

        private static void PrintUsage()
        {
            Console.WriteLine("Usage:");
            Console.WriteLine("  GitCommitStats [repoPath] [-o <output.md>]");
            Console.WriteLine();
            Console.WriteLine("Options:");
            Console.WriteLine(@"  -r, --repo <path>     Git repository path (default: C:\Dev\branches\v26)");
            Console.WriteLine("  -o, --output <path>   Save Markdown output to file (UTF-8)");
            Console.WriteLine("  -h, --help            Show help");
        }

        private sealed class DevStats
        {
            public string Developer;
            public long Commits;
            public long Files;
            public long Additions;
            public long Deletions;

            public DevStats(string developer)
            {
                Developer = developer;
            }
        }
    }
}
