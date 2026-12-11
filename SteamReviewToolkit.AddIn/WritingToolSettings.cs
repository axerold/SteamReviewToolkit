using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Json;
using System.Xml;
using SteamReviewToolkit.Core;

namespace SteamReviewToolkit.AddIn
{
    [DataContract]
    internal sealed class WritingToolSettings
    {
        private static readonly string DirectoryPath = Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "SteamReviewToolkit");
        private static string SettingsPath => Path.Combine(DirectoryPath, "WritingTools.json");

        [DataMember] public List<string> RecentSymbols { get; set; } = new List<string>();
        [DataMember] public TypographyDash Dash { get; set; } = TypographyDash.Em;
        [DataMember] public bool RepeatedSpaces { get; set; } = true;
        [DataMember] public bool PunctuationSpacing { get; set; } = true;
        [DataMember] public bool Quotes { get; set; } = true;
        [DataMember(EmitDefaultValue = false)] public WordFilterMode FilterMode { get; set; }

        public static WritingToolSettings Load()
        {
            try
            {
                if (File.Exists(SettingsPath))
                {
                    using (var stream = File.OpenRead(SettingsPath))
                    {
                        var settings = (WritingToolSettings)new DataContractJsonSerializer(typeof(WritingToolSettings)).ReadObject(stream);
                        if (settings != null)
                        {
                            settings.RecentSymbols = settings.RecentSymbols ?? new List<string>();
                            return settings;
                        }
                    }
                }
            }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException ||
                error is SerializationException || error is XmlException)
            {
                Trace.TraceWarning("Writing tools settings could not be read: {0}", error.Message);
            }
            return new WritingToolSettings();
        }

        public void RecordSymbol(string symbol)
        {
            RecentSymbols.RemoveAll(recent => recent == symbol);
            RecentSymbols.Insert(0, symbol);
            if (RecentSymbols.Count > 12)
                RecentSymbols.RemoveRange(12, RecentSymbols.Count - 12);
            Save();
        }

        public TypographyOptions Typography => new TypographyOptions(Dash, RepeatedSpaces, PunctuationSpacing, Quotes);

        public void RecordFilterMode(WordFilterMode mode)
        {
            if (FilterMode == mode)
                return;
            FilterMode = mode;
            Save();
        }

        public void RecordTypography(TypographyOptions options)
        {
            if (Dash == options.Dash && RepeatedSpaces == options.RepeatedSpaces &&
                PunctuationSpacing == options.PunctuationSpacing && Quotes == options.Quotes)
                return;
            Dash = options.Dash;
            RepeatedSpaces = options.RepeatedSpaces;
            PunctuationSpacing = options.PunctuationSpacing;
            Quotes = options.Quotes;
            Save();
        }

        private void Save()
        {
            var temporary = Path.Combine(DirectoryPath, Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                Directory.CreateDirectory(DirectoryPath);
                using (var stream = new FileStream(temporary, FileMode.CreateNew))
                    new DataContractJsonSerializer(typeof(WritingToolSettings)).WriteObject(stream, this);
                try
                {
                    File.Replace(temporary, SettingsPath, null);
                }
                catch (FileNotFoundException)
                {
                    File.Move(temporary, SettingsPath);
                }
            }
            catch (Exception error) when (error is IOException || error is UnauthorizedAccessException || error is SerializationException)
            {
                Trace.TraceWarning("Writing tools settings could not be saved: {0}", error.Message);
            }
            finally
            {
                try { File.Delete(temporary); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }
    }
}
