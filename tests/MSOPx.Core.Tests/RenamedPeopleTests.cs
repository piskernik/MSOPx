using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan phase 15: people renamed in OpenProject.</summary>
public class RenamedPeopleTests
{
    private readonly Dictionary<Guid, string> _resources = new();
    private readonly Dictionary<Guid, int> _mapped = new();
    private readonly PersonNames _names = new();

    private static RemotePrincipal User(int id, string name) => new(id, name, "users");

    /// <summary>A mapped resource whose person had the given name at the last comparison.</summary>
    private Guid Map(string resource, int person, string? known)
    {
        var guid = Guid.NewGuid();
        _resources[guid] = resource;
        _mapped[guid] = person;
        if (known != null)
        {
            _names.Note(User(person, known));
        }

        return guid;
    }

    private IReadOnlyList<RenamedPerson> Compute(params RemotePrincipal[] people) =>
        RenamedPeople.Compute(people, _resources, _mapped, _names, ";");

    [Fact]
    public void A_renamed_person_renames_the_resource()
    {
        Guid guid = Map("Anna Alt", 20, "Anna Alt");
        RenamedPerson renamed = Assert.Single(Compute(User(20, "Anna Neu")));
        Assert.Equal((guid, "Anna Alt", "Anna Neu", true), (renamed.Resource, renamed.OldName, renamed.NewName, renamed.SelectedByDefault));
    }

    [Fact]
    public void Another_name_in_the_plan_is_no_change()
    {
        Map("Bauleitung", 20, "Anna");
        Assert.Empty(Compute(User(20, "Anna")));
    }

    [Fact]
    public void A_name_chosen_by_the_user_is_not_replaced_by_default()
    {
        Map("Bauleitung", 20, "Anna Alt");
        Assert.False(Assert.Single(Compute(User(20, "Anna Neu"))).SelectedByDefault);
    }

    [Fact]
    public void Without_a_known_name_nothing_is_offered()
    {
        Map("Anna Alt", 20, null);
        Assert.Empty(Compute(User(20, "Anna Neu")));
    }

    [Fact]
    public void Nothing_to_do_if_the_resource_has_the_new_name_already()
    {
        Map("anna neu", 20, "Anna Alt");
        Assert.Empty(Compute(User(20, "Anna Neu")));
    }

    [Fact]
    public void Deleted_resources_and_people_with_several_resources_are_left_out()
    {
        _resources.Remove(Map("Gone", 20, "Gone"));
        Map("Ben", 21, "Ben");
        Map("Ben 2", 21, "Ben");
        Assert.Empty(Compute(User(20, "New"), User(21, "Benjamin")));
    }

    [Fact]
    public void New_names_are_acceptable_for_project_and_unique()
    {
        Map("Anna", 20, "Anna");
        Map("Ben", 21, "Ben");
        Map("Clara", 22, "Clara");
        Map("Dora", 23, "Dora");
        Assert.Equal(["Muster (A)", "Dora (#21)", "Same (#22)", "Same (#23)"],
            Compute(User(20, "Muster; [A]"), User(21, "Dora"), User(22, "Same"), User(23, "Same")).Select(r => r.NewName));
    }

    [Fact]
    public void Names_survive_as_text_without_being_readable()
    {
        Assert.True(_names.Note(User(20, "Anna")));
        Assert.False(_names.Note(User(20, "Anna")));
        Assert.True(_names.Note(User(7, "Ben")));
        string text = _names.ToString();
        Assert.DoesNotContain("Anna", text);

        PersonNames read = PersonNames.Parse(text);
        Assert.Equal(text, read.ToString());
        Assert.True(read.IsKnown(20));
        Assert.False(read.Note(User(20, "Anna")));
        Assert.True(read.Note(User(20, "Anne")));
    }

    [Theory]
    [InlineData(null)]
    [InlineData("")]
    [InlineData("x=1,20,=,20=zz")]
    public void Unreadable_entries_are_ignored(string? text) => Assert.Equal("", PersonNames.Parse(text).ToString());
}
