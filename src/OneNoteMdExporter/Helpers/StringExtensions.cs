using System;
using System.IO;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace alxnbl.OneNoteMdExporter.Helpers
{
    public static class StringExtensions
    {
        private static readonly HashSet<string> WindowsReservedNames = new(StringComparer.OrdinalIgnoreCase)
        {
            "CON", "PRN", "AUX", "NUL",
            "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9",
            "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
        };

        public static string RemoveInvalidFileNameChars(this string filename)
        {
            if (string.IsNullOrEmpty(filename))
                return string.Empty;

            var invalidChars = Path.GetInvalidFileNameChars();
            var sb = new StringBuilder(filename.Length);
            foreach (var ch in filename)
            {
                if (ch == '\r' || ch == '\n' || ch == '\t')
                    sb.Append(' ');
                else if (!char.IsControl(ch) && Array.IndexOf(invalidChars, ch) < 0)
                    sb.Append(ch);
            }
            return sb.ToString();
        }

        /// <summary>
        /// Sanitize an arbitrary OneNote title into a safe Windows file/directory path segment:
        /// strips invalid/control chars, truncates without splitting UTF-16 surrogate pairs,
        /// trims trailing spaces/dots (which Win32 strips silently), and guards empty or reserved names.
        /// </summary>
        public static string SanitizeFileNameSegment(this string name, int maxLength, string fallback = "Untitled")
        {
            var cleaned = (name ?? string.Empty).RemoveInvalidFileNameChars().Trim();
            cleaned = cleaned.Left(maxLength).TrimEnd(' ', '.');

            if (string.IsNullOrEmpty(cleaned))
                cleaned = fallback;

            var stem = Path.GetFileNameWithoutExtension(cleaned);
            if (WindowsReservedNames.Contains(cleaned) || (!string.IsNullOrEmpty(stem) && WindowsReservedNames.Contains(stem)))
                cleaned += "_";

            return cleaned;
        }

        public static string NormalizeTitle(this string title, int maxLength)
        {
            if (string.IsNullOrEmpty(title))
                return string.Empty;

            var singleLine = Regex.Replace(title, @"[\r\n\t]+", " ").Trim();
            if (maxLength > 0 && singleLine.Length > maxLength)
                return singleLine.Left(maxLength) + "...";

            return singleLine;
        }

        public static string AddPrefixLevel(this string label, int level)
        {
            var prefix = "";
            for (int i = 1; i < level; i++) prefix += "---";
            return prefix + (!string.IsNullOrEmpty(prefix) ? " " : "") + label;
        }

        /// <summary>
        /// Remove space character that is not supported for md references
        /// </summary>
        /// <param name="reference"></param>
        /// <returns></returns>
        public static string RemoveMdReferenceInvalidChars(this string reference)
            => reference?.Replace(" ", "_");

        public static string Left(this string input, int length)
        {
            if (string.IsNullOrEmpty(input) || length >= input.Length)
                return input ?? string.Empty;
            if (length <= 0)
                return string.Empty;

            // Never slice between a high and low UTF-16 surrogate pair (e.g. emoji in titles).
            if (char.IsHighSurrogate(input[length - 1]))
                length--;

            return length <= 0 ? string.Empty : input[..length];
        }
    }
}
