using System.Collections.Generic;

namespace MSOPx.Core
{
    /// <summary>Project cuts long document properties when saving, without a warning.</summary>
    public static class LongText
    {
        /// <summary>Parts of limited length, to be joined with commas again.</summary>
        public static IReadOnlyList<string> Split(string text, int maxLength)
        {
            var parts = new List<string>();
            while (text.Length > maxLength)
            {
                int comma = text.LastIndexOf(',', maxLength);
                parts.Add(text.Substring(0, comma));
                text = text.Substring(comma + 1);
            }

            parts.Add(text);
            return parts;
        }
    }
}
