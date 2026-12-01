using System;
using SwExcelBomChecker.Services;
using Xunit;

namespace SwExcelBomChecker.Tests
{
    public class GitHubUpdateServiceTests
    {
        [Theory]
        [InlineData("user/SwExcelBomChecker", true, "user", "SwExcelBomChecker")]
        [InlineData("https://github.com/myorg/SwExcelBomChecker", true, "myorg", "SwExcelBomChecker")]
        [InlineData("https://github.com/myorg/SwExcelBomChecker.git", true, "myorg", "SwExcelBomChecker")]
        [InlineData("invalid_slug", false, "", "")]
        [InlineData("", false, "", "")]
        public void TryNormalizeRepositorySlug_ParsesOwnerAndRepo(
            string input, bool expectedOk, string expectedOwner, string expectedRepo)
        {
            bool ok = GitHubUpdateService.TryNormalizeRepositorySlug(input, out string owner, out string repo);

            Assert.Equal(expectedOk, ok);
            Assert.Equal(expectedOwner, owner);
            Assert.Equal(expectedRepo, repo);
        }

        [Theory]
        [InlineData("v1.2.3", 1, 2, 3, 0)]
        [InlineData("1.0.5", 1, 0, 5, 0)]
        [InlineData("release-2.4", 2, 4, 0, 0)]
        public void ParseTagVersion_ExtractsSemanticVersion(string tag, int major, int minor, int build, int rev)
        {
            Version parsed = GitHubUpdateService.ParseTagVersion(tag);
            Assert.Equal(new Version(major, minor, build, rev), parsed);
        }

        [Fact]
        public void ParseReleasePayload_DetectsNewerReleaseAndZipAsset()
        {
            const string json = @"{
              ""tag_name"": ""v1.2.0"",
              ""name"": ""Release 1.2.0"",
              ""body"": ""Поддержка двух мониторов"",
              ""html_url"": ""https://github.com/user/repo/releases/tag/v1.2.0"",
              ""assets"": [
                {
                  ""name"": ""SwExcelBomChecker-v1.2.0-x64.zip"",
                  ""browser_download_url"": ""https://github.com/user/repo/releases/download/v1.2.0/SwExcelBomChecker-v1.2.0-x64.zip""
                }
              ]
            }";

            UpdateCheckResult res = GitHubUpdateService.ParseReleasePayload(json, new Version(1, 0, 0, 0));

            Assert.True(res.Success);
            Assert.True(res.IsUpdateAvailable);
            Assert.Equal(new Version(1, 2, 0, 0), res.LatestVersion);
            Assert.Equal("SwExcelBomChecker-v1.2.0-x64.zip", res.ZipAssetName);
            Assert.Contains("Поддержка двух мониторов", res.ReleaseNotes);
        }

        [Fact]
        public void ParseReleasePayload_ReportsUpToDateWhenVersionMatches()
        {
            const string json = @"{ ""tag_name"": ""v1.0.0"", ""assets"": [] }";
            UpdateCheckResult res = GitHubUpdateService.ParseReleasePayload(json, new Version(1, 0, 0, 0));

            Assert.True(res.Success);
            Assert.False(res.IsUpdateAvailable);
        }
    }
}
