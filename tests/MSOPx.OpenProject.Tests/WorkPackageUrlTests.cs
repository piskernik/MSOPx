namespace MSOPx.OpenProject.Tests;

public class WorkPackageUrlTests
{
    [Theory]
    [InlineData("https://example.org", "https://example.org/work_packages/42")]
    [InlineData("https://example.org/", "https://example.org/work_packages/42")]
    [InlineData("https://example.org/openproject/api/v3", "https://example.org/openproject/work_packages/42")]
    public void Points_to_the_work_package(string instance, string expected) =>
        Assert.Equal(expected, OpenProjectClient.WorkPackageUrl(instance, 42).AbsoluteUri);

    /// <summary>The address comes from the plan file, which may be from anybody, and is handed to Windows.</summary>
    [Theory]
    [InlineData("file:///C:/Windows/System32/calc.exe")]
    [InlineData("http://example.org")]
    [InlineData("https://user@example.org")]
    [InlineData("calc.exe")]
    [InlineData(null)]
    public void Refuses_anything_but_https(string? instance) =>
        Assert.Throws<ArgumentException>(() => OpenProjectClient.WorkPackageUrl(instance!, 42));
}
