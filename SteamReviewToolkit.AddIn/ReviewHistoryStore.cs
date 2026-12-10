using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Security.Cryptography;
using System.Text;
using System.Xml;

namespace SteamReviewToolkit.AddIn
{
    [DataContract]
    internal sealed class ReviewSnapshot
    {
        [DataMember] public DateTime CreatedUtc { get; set; }
        [DataMember] public string Note { get; set; }
        [DataMember] public string Scope { get; set; }
        [DataMember] public string ScopeKey { get; set; }
        [DataMember] public string BbCode { get; set; }
        [DataMember] public SnapshotSection[] Sections { get; set; }

        public int Length => BbCode.Length;
    }

    [DataContract]
    internal sealed class SnapshotSection
    {
        [DataMember] public string Title { get; set; }
        [DataMember] public int Level { get; set; }
        [DataMember] public int ParentIndex { get; set; }
        [DataMember] public int OwnLength { get; set; }
        [DataMember] public int TotalLength { get; set; }
    }

    internal sealed class ReviewHistoryStore
    {
        private readonly string directory;

        public ReviewHistoryStore(string documentPath)
        {
            using (var sha = SHA256.Create())
            {
                var path = documentPath.Replace('/', '\\').ToUpperInvariant();
                var hash = sha.ComputeHash(Encoding.UTF8.GetBytes(path));
                directory = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                    "SteamReviewToolkit", "ReviewHistory", "v1", BitConverter.ToString(hash).Replace("-", ""));
            }
        }

        public List<ReviewSnapshot> Load(out int skipped)
        {
            skipped = 0;
            var snapshots = new List<ReviewSnapshot>();
            if (!Directory.Exists(directory))
                return snapshots;

            var serializer = new DataContractJsonSerializer(typeof(ReviewSnapshot));
            foreach (var file in Directory.EnumerateFiles(directory, "*.json"))
            {
                try
                {
                    using (var stream = File.OpenRead(file))
                    {
                        var snapshot = (ReviewSnapshot)serializer.ReadObject(stream);
                        if (snapshot?.BbCode == null || snapshot.Sections == null || snapshot.ScopeKey == null ||
                            snapshot.CreatedUtc == default(DateTime) || snapshot.Sections.Any(section => section == null))
                            skipped++;
                        else
                            snapshots.Add(snapshot);
                    }
                }
                catch (Exception error) when (error is SerializationException || error is XmlException ||
                    error is IOException || error is UnauthorizedAccessException)
                {
                    skipped++;
                }
            }
            return snapshots.OrderBy(snapshot => snapshot.CreatedUtc).ToList();
        }

        public void Save(ReviewSnapshot snapshot)
        {
            Directory.CreateDirectory(directory);
            var path = Path.Combine(directory, Guid.NewGuid().ToString("N"));
            var temporary = path + ".tmp";
            try
            {
                using (var stream = new FileStream(temporary, FileMode.CreateNew))
                    new DataContractJsonSerializer(typeof(ReviewSnapshot)).WriteObject(stream, snapshot);
                File.Move(temporary, path + ".json");
            }
            finally
            {
                if (File.Exists(temporary))
                    File.Delete(temporary);
            }
        }
    }
}
