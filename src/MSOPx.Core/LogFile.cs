using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;

namespace MSOPx.Core
{
    /// <summary>
    /// A small text log for support. Callers must not pass names, addresses or tokens.
    /// Logging never fails: a problem with the file must not disturb the work.
    /// </summary>
    public sealed class LogFile
    {
        private readonly object _lock = new object();
        private readonly long _maxBytes;

        /// <param name="maxBytes">Beyond this size the file is renamed to "….old", replacing the previous one.</param>
        public LogFile(string path, long maxBytes = 1024 * 1024)
        {
            Path = path;
            _maxBytes = maxBytes;
        }

        public string Path { get; }

        public void Write(string text)
        {
            string line = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff ", CultureInfo.InvariantCulture)
                + text.Replace("\r", "").Replace('\n', ' ') + Environment.NewLine;
            lock (_lock)
            {
                try
                {
                    Directory.CreateDirectory(System.IO.Path.GetDirectoryName(Path)!);
                    var file = new FileInfo(Path);
                    if (file.Exists && file.Length + line.Length > _maxBytes)
                    {
                        string old = Path + ".old";
                        File.Delete(old);
                        File.Move(Path, old);
                    }

                    File.AppendAllText(Path, line, new UTF8Encoding(false));
                }
                catch (Exception e) when (e is IOException || e is UnauthorizedAccessException)
                {
                    // Disk full, file locked or no permission.
                }
            }
        }

        /// <summary>
        /// Type and call stack only. Messages may quote content of the plan, file paths contain the user name.
        /// </summary>
        public void Write(Exception error)
        {
            for (Exception? e = error; e != null; e = e.InnerException)
            {
                StackFrame[] frames = new StackTrace(e, true).GetFrames() ?? new StackFrame[0];
                Write(e.GetType().FullName + string.Concat(frames.Select(f =>
                    " < " + f.GetMethod()?.DeclaringType?.FullName + "." + f.GetMethod()?.Name + ":" + f.GetFileLineNumber())));
            }
        }
    }
}
