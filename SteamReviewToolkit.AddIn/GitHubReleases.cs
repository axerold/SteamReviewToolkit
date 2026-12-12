using System;
using System.Linq;
using System.Net;
using System.Net.Http;
using System.Reflection;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Authentication;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

namespace SteamReviewToolkit.AddIn
{
    internal static class GitHubReleases
    {
        internal const string Repository = "https://github.com/axerold/SteamReviewToolkit";
        private const string Api = "https://api.github.com/repos/axerold/SteamReviewToolkit/releases";
        private static readonly HttpClient Client = CreateClient();
        private static readonly Regex ReleaseTag = new Regex(
            @"^v(?<version>(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*)\.(?:0|[1-9][0-9]*))(?<test>-test)?\z",
            RegexOptions.CultureInvariant);

        internal static PublishedVersion Installed { get; } = Parse("v" + typeof(GitHubReleases).Assembly
            .GetCustomAttribute<AssemblyInformationalVersionAttribute>()?.InformationalVersion);

        internal static async Task<PublishedVersion> FindLatestAsync(bool includeTest, CancellationToken cancellationToken,
            HttpClient client = null)
        {
            PublishedVersion latest = null;
            client = client ?? Client;
            for (var page = 1; ; page++)
            {
                using (var response = await client.GetAsync($"{Api}?per_page=100&page={page}", cancellationToken)
                    .ConfigureAwait(false))
                {
                    if (response.StatusCode == HttpStatusCode.NotFound)
                        throw new HttpRequestException("GitHub releases are unavailable without authentication.");
                    response.EnsureSuccessStatusCode();

                    using (var stream = await response.Content.ReadAsStreamAsync().ConfigureAwait(false))
                    {
                        var serializer = new DataContractJsonSerializer(typeof(Release[]));
                        var releases = serializer.ReadObject(stream) as Release[] ??
                            throw new SerializationException("Invalid GitHub releases response.");
                        foreach (var release in releases)
                        {
                            var version = release == null || release.Draft ? null : Parse(release.Tag);
                            if (version == null || version.IsTest != release.Prerelease || (version.IsTest && !includeTest))
                                continue;
                            var expectedAsset = "SteamReviewToolkit-Setup-" + version.Label + ".exe";
                            if (Array.Exists(release.Assets ?? Array.Empty<Asset>(),
                                asset => asset?.Name == expectedAsset && asset.State == "uploaded")
                                && version.IsNewerThan(latest))
                                latest = version;
                        }
                    }

                    if (!response.Headers.TryGetValues("Link", out var links) ||
                        !links.Any(link => link.Contains("rel=\"next\"")))
                        return latest;
                }
            }
        }

        private static PublishedVersion Parse(string tag)
        {
            var match = ReleaseTag.Match(tag ?? "");
            return match.Success && Version.TryParse(match.Groups["version"].Value, out var number)
                ? new PublishedVersion(number, match.Groups["test"].Success)
                : null;
        }

        private static HttpClient CreateClient()
        {
            // Word's .NET Framework host can use legacy TLS defaults.
            var handler = new HttpClientHandler { SslProtocols = SslProtocols.Tls12 };
            var client = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(10), MaxResponseContentBufferSize = 8 * 1024 * 1024 };
            client.DefaultRequestHeaders.UserAgent.ParseAdd("SteamReviewToolkit/1.0");
            client.DefaultRequestHeaders.Accept.ParseAdd("application/vnd.github+json");
            return client;
        }

        internal sealed class PublishedVersion
        {
            private readonly Version number;

            internal PublishedVersion(Version number, bool isTest)
            {
                this.number = number;
                IsTest = isTest;
            }

            internal bool IsTest { get; }
            internal string Label => number + (IsTest ? "-test" : "");
            internal string Page => Repository + "/releases/tag/v" + Label;

            internal bool IsNewerThan(PublishedVersion other) => other == null || number > other.number ||
                (number == other.number && !IsTest && other.IsTest);
        }

        [DataContract]
        private sealed class Release
        {
            [DataMember(Name = "tag_name")]
            public string Tag { get; set; }
            [DataMember(Name = "draft")]
            public bool Draft { get; set; }
            [DataMember(Name = "prerelease")]
            public bool Prerelease { get; set; }
            [DataMember(Name = "assets")]
            public Asset[] Assets { get; set; }
        }

        [DataContract]
        private sealed class Asset
        {
            [DataMember(Name = "name")]
            public string Name { get; set; }
            [DataMember(Name = "state")]
            public string State { get; set; }
        }
    }
}
