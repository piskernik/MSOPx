using MSOPx.Core;

namespace MSOPx.Core.Tests;

/// <summary>Plan phase 14: people of OpenProject that have no resource in the plan yet.</summary>
public class MissingPeopleTests
{
    private static readonly Guid A = Guid.NewGuid(), B = Guid.NewGuid();

    private readonly Dictionary<Guid, string> _resources = new();
    private readonly Dictionary<Guid, int> _mapped = new();

    private IReadOnlyList<MissingPerson> Compute(params RemotePrincipal[] people) =>
        MissingPeople.Compute(people, _resources, _mapped, ";");

    private static RemotePrincipal User(int id, string name) => new(id, name, "users");

    [Fact]
    public void People_without_a_resource_are_offered()
    {
        (_resources[A], _mapped[A]) = ("Anna", 20);
        MissingPerson person = Assert.Single(Compute(User(20, "Anna M."), User(21, "Ben")));
        Assert.Equal((21, "Ben", false, false, true),
            (person.Person.Id, person.Name, person.IsRenamed, person.HasNamesake, person.SelectedByDefault));
    }

    [Fact]
    public void Mapping_of_a_deleted_resource_does_not_count()
    {
        _mapped[A] = 20;
        Assert.Single(Compute(User(20, "Anna")));
    }

    [Theory]
    [InlineData("users", true)]
    [InlineData("groups", false)]
    [InlineData("placeholder_users", false)]
    public void Only_users_are_selected(string kind, bool selected) =>
        Assert.Equal(selected, Assert.Single(Compute(new RemotePrincipal(20, "X", kind))).SelectedByDefault);

    [Theory]
    [InlineData("Anna")]
    [InlineData(" anna ")]
    public void Free_resource_of_the_same_name_is_to_be_mapped_instead(string name)
    {
        _resources[A] = name;
        MissingPerson person = Assert.Single(Compute(User(20, "Anna")));
        Assert.True(person.HasNamesake);
        Assert.False(person.SelectedByDefault);
    }

    [Fact]
    public void Namesake_is_found_by_the_name_project_accepts()
    {
        _resources[A] = "Muster Anna";
        Assert.True(Assert.Single(Compute(User(20, "Muster; Anna"))).HasNamesake);
        Assert.True(MissingPeople.IsNamesake(User(20, "Muster; Anna"), "Muster Anna", ";"));
        Assert.True(MissingPeople.IsNamesake(User(20, "Muster; Anna"), "muster; anna", ";"));
        Assert.False(MissingPeople.IsNamesake(User(20, "Anna"), "Ann", ";"));
    }

    [Fact]
    public void Resource_mapped_to_another_person_is_no_namesake_but_its_name_is_taken()
    {
        (_resources[A], _mapped[A]) = ("Anna", 20);
        MissingPerson person = Assert.Single(Compute(User(20, "Anna"), User(21, "Anna")));
        Assert.Equal((21, "Anna (#21)", true, false), (person.Person.Id, person.Name, person.IsRenamed, person.HasNamesake));
    }

    [Fact]
    public void People_with_equal_names_get_different_ones()
    {
        Assert.Equal(["Anna (#20)", "anna (#21)", "Ben"],
            Compute(User(21, "anna"), User(20, "Anna"), User(22, "Ben")).Select(p => p.Name));
    }

    [Fact]
    public void Names_that_become_equal_by_cleaning_get_different_ones()
    {
        Assert.Equal(["A B (#20)", "A B (#21)"], Compute(User(20, "A;B"), User(21, "A B")).Select(p => p.Name));
    }

    [Fact]
    public void Made_up_name_is_never_one_that_exists()
    {
        (_resources[A], _mapped[A]) = ("Anna", 20);
        (_resources[B], _mapped[B]) = ("Anna (#21)", 22);
        MissingPerson person = Assert.Single(Compute(User(20, "Anna"), User(21, "Anna"), User(22, "Other")));
        Assert.DoesNotContain(person.Name, _resources.Values);
    }

    /// <summary>Measured: Project rejects brackets, the list separator, control characters and more than 255 characters.</summary>
    [Theory]
    [InlineData("Anna [Extern]", ";", "Anna (Extern)")]
    [InlineData("Muster; Anna", ";", "Muster Anna")]
    [InlineData("Muster, Anna", ";", "Muster, Anna")]
    [InlineData("Muster, Anna", ",", "Muster Anna")]
    [InlineData("Anna\tTab\nLine", ";", "Anna Tab Line")]
    [InlineData("  Anna  M ", ";", "Anna M")]
    [InlineData(" ; ", ";", "#20")]
    public void Names_are_cleaned(string name, string separator, string expected)
    {
        MissingPerson person = MissingPeople.Compute([User(20, name)], _resources, _mapped, separator).Single();
        Assert.Equal((expected, expected != name), (person.Name, person.IsRenamed));
    }

    [Fact]
    public void Long_names_are_cut_without_breaking_a_character_and_stay_different()
    {
        string name = new string('x', 254) + "😀";
        Assert.Equal(new string('x', 254), Compute(User(20, name)).Single().Name);
        string[] names = Compute(User(20, name), User(21, name)).Select(p => p.Name).ToArray();
        Assert.Equal(2, names.Distinct().Count());
        Assert.All(names, n => Assert.True(n.Length <= 255));
    }

    [Fact]
    public void Assigned_people_without_a_resource_are_counted()
    {
        var plan = new PlanSnapshot();
        var remote = new RemoteSnapshot();
        var options = new SyncOptions();
        remote.WorkPackages.AddRange([
            new() { Id = 1, AssigneeId = 30 }, new() { Id = 2, ParentId = 1, AssigneeId = 20 }, new() { Id = 3, ParentId = 1, AssigneeId = 20 },
            new() { Id = 4, AssigneeId = 21 }, new() { Id = 5 }]);

        // Persons of summaries are never taken over.
        Assert.Equal(2, MissingPeople.CountAssigned(plan, remote, options));

        plan.Resources[A] = "Anna";
        (options.Assignees[A], options.Assignees[B]) = (20, 21);
        Assert.Equal(1, MissingPeople.CountAssigned(plan, remote, options));

        // Who cannot be assigned any more is not offered in the dialog.
        remote.Assignees = [User(20, "Anna")];
        Assert.Equal(0, MissingPeople.CountAssigned(plan, remote, options));

        remote.Assignees = null;
        options.Settings.Off.Add(PlanField.Assignee);
        Assert.Equal(0, MissingPeople.CountAssigned(plan, remote, options));
    }
}
