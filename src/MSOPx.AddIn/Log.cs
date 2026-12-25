using System;
using System.Reflection;
using MSOPx.Core;

namespace MSOPx.AddIn
{
    /// <summary>The log file of this user. See <see cref="LogFile"/> for what must stay out of it.</summary>
    internal static class Log
    {
        private static readonly LogFile Target = new LogFile(System.IO.Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "MSOPx", "msopx.log"));

        public static string Path => Target.Path;

        /// <summary>Version of the add-in as shown to the user.</summary>
        public static string Version { get; } = Assembly.GetExecutingAssembly().GetName().Version.ToString(3);

        public static void Write(string text) => Target.Write(text);

        public static void Write(Exception error) => Target.Write(error);
    }
}
