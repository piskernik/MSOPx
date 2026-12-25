using System;
using System.Globalization;
using System.Xml;
using MSOPx.Core;
using Newtonsoft.Json.Linq;

namespace MSOPx.OpenProject
{
    /// <summary>Reads values from HAL documents. Missing and null are treated alike.</summary>
    internal static class HalExtensions
    {
        public static string? Text(this JObject json, string name) =>
            json[name] is JValue value && value.Type != JTokenType.Null
                ? Convert.ToString(value.Value, CultureInfo.InvariantCulture)
                : null;

        public static int? Int(this JObject json, string name) =>
            json[name] is JValue value && (value.Type == JTokenType.Integer || value.Type == JTokenType.Float)
                ? Convert.ToInt32(value.Value, CultureInfo.InvariantCulture)
                : (int?)null;

        public static bool Bool(this JObject json, string name) =>
            json[name] is JValue value && value.Type == JTokenType.Boolean && (bool)value.Value!;

        public static DateTime? Date(this JObject json, string name)
        {
            string? text = json.Text(name);
            if (text == null)
            {
                return null;
            }

            return DateTime.TryParseExact(text, "yyyy-MM-dd", CultureInfo.InvariantCulture, DateTimeStyles.None,
                out DateTime date) ? date : throw ApiConnection.Unexpected($"'{name}' is not a date.");
        }

        /// <summary>An ISO 8601 duration such as P1DT8H, in hours as OpenProject shows them.</summary>
        public static decimal? Hours(this JObject json, string name) =>
            json.ExactHours(name) is double hours ? RemoteWorkPackage.RoundHours(hours) : (decimal?)null;

        /// <summary>The same without rounding.</summary>
        public static double? ExactHours(this JObject json, string name)
        {
            string? text = json.Text(name);
            try
            {
                return text == null ? (double?)null : XmlConvert.ToTimeSpan(text).TotalHours;
            }
            catch (Exception e) when (e is FormatException || e is OverflowException)
            {
                throw ApiConnection.Unexpected($"'{name}' is not a duration.");
            }
        }

        public static int Id(this JObject json) =>
            json.Int("id") ?? throw ApiConnection.Unexpected("The answer has no id.");

        public static string? Href(this JObject json, string link) =>
            (json["_links"]?[link] as JObject)?.Text("href");

        public static string? LinkTitle(this JObject json, string link) =>
            (json["_links"]?[link] as JObject)?.Text("title");

        /// <summary>The id at the end of a link, null if the link is empty.</summary>
        public static int? LinkId(this JObject json, string link)
        {
            string? href = json.Href(link);
            return href != null && int.TryParse(href.Substring(href.LastIndexOf('/') + 1), NumberStyles.None,
                CultureInfo.InvariantCulture, out int id) ? id : (int?)null;
        }

        public static int RequiredLinkId(this JObject json, string link) =>
            json.LinkId(link) ?? throw ApiConnection.Unexpected($"The answer has no link '{link}'.");

        public static ErrorDetail ToErrorDetail(this JObject error) => new ErrorDetail(
            (error.SelectToken("_embedded.details") as JObject)?.Text("attribute"), error.Text("message") ?? "");
    }
}
