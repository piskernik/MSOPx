using System;
using System.Collections.Generic;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>Somebody in OpenProject who has no resource in the plan.</summary>
    public sealed class MissingPerson
    {
        internal MissingPerson(RemotePrincipal person, string name, bool hasNamesake)
        {
            Person = person;
            Name = name;
            HasNamesake = hasNamesake;
        }

        public RemotePrincipal Person { get; }

        /// <summary>For the new resource. Project accepts it, and no other resource has it.</summary>
        public string Name { get; }

        public bool IsRenamed => Name != Person.Name;

        /// <summary>A resource of this name is not mapped to anybody. It is to be mapped instead of creating a second one.</summary>
        public bool HasNamesake { get; }

        /// <summary>Groups and placeholders are rarely meant to be resources.</summary>
        public bool SelectedByDefault => !HasNamesake && Person.Kind == "users";
    }

    /// <summary>Finds out which resources could be created for the people in OpenProject. Creates nothing.</summary>
    public static class MissingPeople
    {
        private const int MaxNameLength = 255; // Measured: Project rejects longer names.

        /// <param name="people">Everybody who can be assigned.</param>
        /// <param name="resources">Names by resource.</param>
        /// <param name="mapped">Person by resource. Entries of deleted resources do not count.</param>
        /// <param name="listSeparator">The one used by Project. It is not allowed in names.</param>
        /// <returns>Ordered by name.</returns>
        public static IReadOnlyList<MissingPerson> Compute(IEnumerable<RemotePrincipal> people,
            IReadOnlyDictionary<Guid, string> resources, IReadOnlyDictionary<Guid, int> mapped, string listSeparator)
        {
            var done = new HashSet<int>(mapped.Where(m => resources.ContainsKey(m.Key)).Select(m => m.Value));
            string[] free = resources.Where(r => !mapped.ContainsKey(r.Key)).Select(r => r.Value).ToArray();
            var taken = new HashSet<string>(resources.Values.Select(n => n.Trim()), StringComparer.CurrentCultureIgnoreCase);
            var missing = people.Where(p => !done.Contains(p.Id)).Select(p => new
            {
                Person = p,
                Name = CleanName(p, listSeparator),
                HasNamesake = free.Any(n => IsNamesake(p, n, listSeparator)),
            }).OrderBy(p => p.Name, StringComparer.CurrentCultureIgnoreCase).ThenBy(p => p.Person.Id).ToList();
            var twice = new HashSet<string>(missing.GroupBy(p => p.Name, StringComparer.CurrentCultureIgnoreCase)
                .Where(g => g.Count() > 1).Select(g => g.Key), StringComparer.CurrentCultureIgnoreCase);

            var result = new List<MissingPerson>();
            foreach (var entry in missing)
            {
                string name = entry.Name;
                if (!entry.HasNamesake)
                {
                    name = UniqueName(name, entry.Person.Id, taken, twice.Contains(name));
                }

                result.Add(new MissingPerson(entry.Person, name, entry.HasNamesake));
            }

            return result;
        }

        /// <summary>True if the resource has the name of the person, or the one it would get in Project.</summary>
        public static bool IsNamesake(RemotePrincipal person, string resourceName, string listSeparator)
        {
            string name = resourceName.Trim();
            return string.Equals(name, person.Name.Trim(), StringComparison.CurrentCultureIgnoreCase)
                || string.Equals(name, CleanName(person, listSeparator), StringComparison.CurrentCultureIgnoreCase);
        }

        /// <summary>
        /// How many people without a resource are assigned to work packages. 0 if assignees are switched off. Those of
        /// summaries do not count, because they are never taken over.
        /// </summary>
        public static int CountAssigned(PlanSnapshot plan, RemoteSnapshot remote, SyncOptions options)
        {
            if (!options.Settings.IsSynced(PlanField.Assignee))
            {
                return 0;
            }

            var known = new HashSet<int>(options.Assignees.Where(a => plan.Resources.ContainsKey(a.Key)).Select(a => a.Value));
            return WorkPackagesByPerson(remote).Keys.Count(id => !known.Contains(id) && (remote.Assignees == null || remote.Assignees.Any(p => p.Id == id)));
        }

        /// <summary>Adds the id if the name is taken, and takes the result.</summary>
        /// <param name="addId">Always add the id, because several people have this name.</param>
        internal static string UniqueName(string name, int personId, ISet<string> taken, bool addId)
        {
            string unique = name;
            for (int i = 1; taken.Contains(unique) || (i == 1 && addId); i++)
            {
                string suffix = $" (#{personId}{(i == 1 ? "" : "-" + i)})";
                unique = Cut(name, MaxNameLength - suffix.Length) + suffix;
            }

            taken.Add(unique);
            return unique;
        }

        /// <summary>Everybody who is assigned, with the number of work packages. Summaries do not count.</summary>
        public static IReadOnlyDictionary<int, int> WorkPackagesByPerson(RemoteSnapshot remote)
        {
            var parents = new HashSet<int>(remote.WorkPackages.Where(w => w.ParentId != null).Select(w => w.ParentId!.Value));
            return remote.WorkPackages.Where(w => w.AssigneeId != null && !parents.Contains(w.Id))
                .GroupBy(w => w.AssigneeId!.Value).ToDictionary(g => g.Key, g => g.Count());
        }

        /// <summary>Measured: Project rejects control characters, square brackets and its list separator.</summary>
        internal static string CleanName(RemotePrincipal person, string listSeparator)
        {
            string name = new string(person.Name.Select(c => char.IsControl(c) ? ' ' : c).ToArray())
                .Replace('[', '(').Replace(']', ')');
            if (!string.IsNullOrWhiteSpace(listSeparator))
            {
                name = name.Replace(listSeparator.Trim(), " ");
            }

            name = Cut(string.Join(" ", name.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries)), MaxNameLength);
            return name.Length > 0 ? name : "#" + person.Id;
        }

        private static string Cut(string name, int length)
        {
            if (name.Length <= length)
            {
                return name;
            }

            // Do not leave half of a character that consists of two.
            return name.Substring(0, char.IsHighSurrogate(name[length - 1]) ? length - 1 : length).TrimEnd();
        }
    }
}
