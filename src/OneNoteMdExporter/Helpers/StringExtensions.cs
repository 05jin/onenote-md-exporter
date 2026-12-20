using System;
using System.IO;

namespace alxnbl.OneNoteMdExporter.Helpers
{
    public static class StringExtensions
    {
        public static string RemoveInvalidFileNameChars(this string filename)
            => string.Concat(filename.Split(Path.GetInvalidFileNameChars()));

        /// <summary>
        /// Build a Windows-safe file or folder name.
        /// Trailing dots and spaces are removed because Windows drops them from folder names.
        /// Empty results become "untitled" so a title such as "//" still gets a file.
        /// </summary>
        public static string ToSafeFileName(this string filename, int? maxLength = null)
        {
            var name = (filename ?? string.Empty).RemoveInvalidFileNameChars().Trim().TrimEnd('.', ' ');
            if (maxLength.HasValue && name.Length > maxLength.Value)
                name = name.Left(maxLength.Value).TrimEnd('.', ' ');
            if (string.IsNullOrWhiteSpace(name))
                name = "untitled";
            return name;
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

        public static string Left(this String input, int length)
         => (input.Length < length) ? input : input[..length];
        
    }
}
