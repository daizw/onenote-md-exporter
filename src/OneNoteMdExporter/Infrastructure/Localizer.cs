using Newtonsoft.Json.Linq;
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;

namespace alxnbl.OneNoteMdExporter.Infrastructure
{
    public static class Localizer
    {
        private static readonly ConcurrentDictionary<string, Dictionary<string, string>> Cache = new(StringComparer.OrdinalIgnoreCase);

        private static string ResolveResourcePath(string fileName)
        {
            var baseDirCandidate = Path.Combine(AppContext.BaseDirectory, "Resources", fileName);
            if (File.Exists(baseDirCandidate))
                return baseDirCandidate;

            return Path.Combine("Resources", fileName);
        }

        private static Dictionary<string, string> LoadLanguageDict(string lang)
        {
            return Cache.GetOrAdd(lang, key =>
            {
                var path = ResolveResourcePath($"trad.{key}.json");
                if (!File.Exists(path))
                    return null;

                var json = File.ReadAllText(path);
                var obj = JObject.Parse(json);
                var dict = new Dictionary<string, string>(StringComparer.Ordinal);
                foreach (var prop in obj.Properties())
                {
                    if (prop.Value != null && prop.Value.Type != JTokenType.Null)
                        dict[prop.Name] = prop.Value.ToString();
                }
                return dict;
            });
        }

        public static string GetString(string code)
        {
            var lang = CultureInfo.CurrentCulture.TwoLetterISOLanguageName;
            string localizedText = null;

            var langDict = LoadLanguageDict(lang);
            if (langDict != null)
                langDict.TryGetValue(code, out localizedText);

            if (localizedText == null)
            {
                // Translation not found in current language
                var enDict = LoadLanguageDict("en");
                if (enDict == null || !enDict.TryGetValue(code, out localizedText) || localizedText == null)
                    throw new InvalidOperationException($"Missing translation for code {code}");
            }

            return localizedText;
        }
    }
}
