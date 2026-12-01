using System;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Newtonsoft.Json.Linq;

namespace SwExcelBomChecker.Services
{
    public sealed class UpdateCheckResult
    {
        public bool Success { get; set; }
        public bool IsUpdateAvailable { get; set; }
        public Version CurrentVersion { get; set; }
        public Version LatestVersion { get; set; }
        public string TagName { get; set; } = string.Empty;
        public string ReleaseTitle { get; set; } = string.Empty;
        public string ReleaseNotes { get; set; } = string.Empty;
        public string HtmlUrl { get; set; } = string.Empty;
        public string ZipAssetUrl { get; set; } = string.Empty;
        public string ZipAssetName { get; set; } = string.Empty;
        public string Message { get; set; } = string.Empty;
    }

    public sealed class GitHubUpdateService
    {
        private static readonly Regex VersionRegex = new Regex(@"(\d+)\.(\d+)(?:\.(\d+))?(?:\.(\d+))?", RegexOptions.Compiled);

        public static Version GetCurrentVersion()
        {
            Version v = Assembly.GetExecutingAssembly().GetName().Version ?? new Version(1, 0, 0, 0);
            return NormalizeVersion(v);
        }

        public static bool TryNormalizeRepositorySlug(string input, out string owner, out string repo)
        {
            owner = string.Empty;
            repo = string.Empty;

            if (string.IsNullOrWhiteSpace(input))
            {
                return false;
            }

            string trimmed = input.Trim();
            if (trimmed.StartsWith("http", StringComparison.OrdinalIgnoreCase))
            {
                if (Uri.TryCreate(trimmed, UriKind.Absolute, out Uri uri))
                {
                    trimmed = uri.AbsolutePath.Trim('/');
                }
            }

            trimmed = trimmed.Trim('/');
            if (trimmed.EndsWith(".git", StringComparison.OrdinalIgnoreCase))
            {
                trimmed = trimmed.Substring(0, trimmed.Length - 4);
            }

            string[] parts = trimmed.Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length < 2)
            {
                return false;
            }

            owner = parts[0];
            repo = parts[1];
            return !string.IsNullOrWhiteSpace(owner) && !string.IsNullOrWhiteSpace(repo);
        }

        public static Version ParseTagVersion(string tag)
        {
            if (string.IsNullOrWhiteSpace(tag))
            {
                return null;
            }

            Match m = VersionRegex.Match(tag);
            if (!m.Success)
            {
                return null;
            }

            int major = int.Parse(m.Groups[1].Value);
            int minor = int.Parse(m.Groups[2].Value);
            int build = m.Groups[3].Success ? int.Parse(m.Groups[3].Value) : 0;
            int rev = m.Groups[4].Success ? int.Parse(m.Groups[4].Value) : 0;

            return NormalizeVersion(new Version(major, minor, build, rev));
        }

        public async Task<UpdateCheckResult> CheckForUpdatesAsync(string repositoryInput)
        {
            Version current = GetCurrentVersion();

            if (!TryNormalizeRepositorySlug(repositoryInput, out string owner, out string repo))
            {
                return new UpdateCheckResult
                {
                    Success = false,
                    CurrentVersion = current,
                    Message = "Укажите репозиторий GitHub в формате «владелец/репозиторий» (например, user/SwExcelBomChecker)."
                };
            }

            try
            {
                ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;

                using (var client = new HttpClient())
                {
                    client.Timeout = TimeSpan.FromSeconds(15);
                    client.DefaultRequestHeaders.UserAgent.ParseAdd($"SwExcelBomChecker/{current}");
                    client.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json");

                    string url = $"https://api.github.com/repos/{owner}/{repo}/releases/latest";
                    HttpResponseMessage response = await client.GetAsync(url).ConfigureAwait(false);
                    string json = await response.Content.ReadAsStringAsync().ConfigureAwait(false);

                    if (response.StatusCode == HttpStatusCode.NotFound)
                    {
                        return new UpdateCheckResult
                        {
                            Success = false,
                            CurrentVersion = current,
                            Message = $"Релизы в репозитории {owner}/{repo} не найдены (404)."
                        };
                    }

                    if (!response.IsSuccessStatusCode)
                    {
                        return new UpdateCheckResult
                        {
                            Success = false,
                            CurrentVersion = current,
                            Message = $"Ошибка GitHub API ({(int)response.StatusCode}): {response.ReasonPhrase}"
                        };
                    }

                    return ParseReleasePayload(json, current);
                }
            }
            catch (Exception ex)
            {
                return new UpdateCheckResult
                {
                    Success = false,
                    CurrentVersion = current,
                    Message = $"Не удалось проверить обновления: {ex.Message}"
                };
            }
        }

        public static UpdateCheckResult ParseReleasePayload(string json, Version currentVersion)
        {
            currentVersion = NormalizeVersion(currentVersion ?? new Version(1, 0, 0, 0));
            JObject root = JObject.Parse(json);

            string tag = root.Value<string>("tag_name") ?? string.Empty;
            string name = root.Value<string>("name") ?? tag;
            string body = root.Value<string>("body") ?? string.Empty;
            string htmlUrl = root.Value<string>("html_url") ?? string.Empty;

            Version latest = ParseTagVersion(tag);
            bool isNewer = latest != null && latest > currentVersion;

            string zipUrl = string.Empty;
            string zipName = string.Empty;

            if (root["assets"] is JArray assets)
            {
                foreach (JToken asset in assets)
                {
                    string assetName = asset.Value<string>("name") ?? string.Empty;
                    string dlUrl = asset.Value<string>("browser_download_url") ?? string.Empty;
                    if (assetName.EndsWith(".zip", StringComparison.OrdinalIgnoreCase) && !string.IsNullOrWhiteSpace(dlUrl))
                    {
                        zipName = assetName;
                        zipUrl = dlUrl;
                        break;
                    }
                }
            }

            string msg = isNewer
                ? $"Доступна новая версия: {latest} (текущая {currentVersion})."
                : $"Установлена актуальная версия ({currentVersion}).";

            return new UpdateCheckResult
            {
                Success = true,
                IsUpdateAvailable = isNewer,
                CurrentVersion = currentVersion,
                LatestVersion = latest ?? currentVersion,
                TagName = tag,
                ReleaseTitle = name,
                ReleaseNotes = body,
                HtmlUrl = htmlUrl,
                ZipAssetUrl = zipUrl,
                ZipAssetName = zipName,
                Message = msg
            };
        }

        public async Task<string> DownloadAndLaunchUpdaterAsync(UpdateCheckResult release)
        {
            if (release == null || string.IsNullOrWhiteSpace(release.ZipAssetUrl))
            {
                throw new InvalidOperationException("В этом релизе нет прикреплённого ZIP-архива для автоматического обновления.");
            }

            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;

            string tempRoot = Path.Combine(Path.GetTempPath(), "SwExcelBomChecker_Update");
            if (Directory.Exists(tempRoot))
            {
                Directory.Delete(tempRoot, recursive: true);
            }

            Directory.CreateDirectory(tempRoot);
            string zipPath = Path.Combine(tempRoot, "update.zip");
            string extractDir = Path.Combine(tempRoot, "extracted");

            using (var client = new HttpClient())
            {
                client.Timeout = TimeSpan.FromMinutes(3);
                client.DefaultRequestHeaders.UserAgent.ParseAdd($"SwExcelBomChecker/{GetCurrentVersion()}");

                byte[] bytes = await client.GetByteArrayAsync(release.ZipAssetUrl).ConfigureAwait(false);
                File.WriteAllBytes(zipPath, bytes);
            }

            ZipFile.ExtractToDirectory(zipPath, extractDir);

            // Если внутри архива одна корневая папка — берём содержимое из неё
            string sourceDir = extractDir;
            string[] topDirs = Directory.GetDirectories(extractDir);
            string[] topFiles = Directory.GetFiles(extractDir);
            if (topFiles.Length == 0 && topDirs.Length == 1)
            {
                sourceDir = topDirs[0];
            }

            string appDir = AppDomain.CurrentDomain.BaseDirectory.TrimEnd('\\');
            string exePath = Process.GetCurrentProcess().MainModule?.FileName
                ?? Path.Combine(appDir, "SwExcelBomChecker.exe");
            int currentPid = Process.GetCurrentProcess().Id;

            string scriptPath = Path.Combine(tempRoot, "apply_update.cmd");
            var cmd = new StringBuilder();
            cmd.AppendLine("@echo off");
            cmd.AppendLine("chcp 65001 >nul");
            cmd.AppendLine(":waitloop");
            cmd.AppendLine($"tasklist /FI \"PID eq {currentPid}\" 2>NUL | find /I \"{currentPid}\" >NUL");
            cmd.AppendLine("if \"%ERRORLEVEL%\"==\"0\" (");
            cmd.AppendLine("  timeout /t 1 /nobreak >nul");
            cmd.AppendLine("  goto waitloop");
            cmd.AppendLine(")");
            cmd.AppendLine($"xcopy \"{sourceDir}\\*\" \"{appDir}\\\" /E /Y /I >nul");
            cmd.AppendLine($"start \"\" \"{exePath}\"");
            cmd.AppendLine($"rmdir /S /Q \"{tempRoot}\" >nul 2>&1");

            File.WriteAllText(scriptPath, cmd.ToString(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));

            Process.Start(new ProcessStartInfo
            {
                FileName = "cmd.exe",
                Arguments = $"/c \"{scriptPath}\"",
                CreateNoWindow = true,
                UseShellExecute = false,
                WindowStyle = ProcessWindowStyle.Hidden
            });

            return scriptPath;
        }

        private static Version NormalizeVersion(Version v)
        {
            return new Version(
                Math.Max(0, v.Major),
                Math.Max(0, v.Minor),
                Math.Max(0, v.Build),
                Math.Max(0, v.Revision));
        }
    }
}
