namespace MSOPx.Core.Tests;

public sealed class LogFileTests : IDisposable
{
    private readonly string _folder = Path.Combine(Path.GetTempPath(), "msopx-" + Guid.NewGuid().ToString("N"));
    private string File1 => Path.Combine(_folder, "msopx.log");

    public void Dispose()
    {
        if (Directory.Exists(_folder))
        {
            Directory.Delete(_folder, recursive: true);
        }
    }

    [Fact]
    public void Entries_are_single_lines_with_a_timestamp()
    {
        var log = new LogFile(File1);
        log.Write("one\r\ntwo");
        log.Write("three");

        string[] lines = File.ReadAllLines(File1);
        Assert.Equal(2, lines.Length);
        Assert.Matches(@"^\d{4}-\d\d-\d\d \d\d:\d\d:\d\d\.\d{3} one two$", lines[0]);
    }

    [Fact]
    public void Exceptions_are_logged_without_their_message()
    {
        var log = new LogFile(File1);
        try
        {
            throw new InvalidOperationException("Task 'Secret project'", new ArgumentException("Secret inner"));
        }
        catch (InvalidOperationException e)
        {
            log.Write(e);
        }

        string text = File.ReadAllText(File1);
        Assert.Contains("System.InvalidOperationException", text);
        Assert.Contains("System.ArgumentException", text);
        Assert.Contains(nameof(Exceptions_are_logged_without_their_message), text);
        Assert.DoesNotContain("Secret", text);

        // Paths of source files contain the name of the user.
        Assert.DoesNotContain(".cs", text);
    }

    [Fact]
    public void Full_files_are_replaced_keeping_one_older_file()
    {
        var log = new LogFile(File1, maxBytes: 200);
        for (int i = 0; i < 50; i++)
        {
            log.Write("entry " + i);
        }

        Assert.EndsWith("entry 49", File.ReadAllLines(File1).Last());
        Assert.Equal(2, Directory.GetFiles(_folder).Length);
        Assert.All(Directory.GetFiles(_folder), f => Assert.True(new FileInfo(f).Length < 300));
    }

    [Fact]
    public void A_locked_file_does_not_disturb_the_work()
    {
        Directory.CreateDirectory(_folder);
        using (new FileStream(File1, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
        {
            new LogFile(File1).Write("lost");
        }
    }
}
