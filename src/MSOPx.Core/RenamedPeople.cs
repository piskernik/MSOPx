using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;

namespace MSOPx.Core
{
    /// <summary>The last known names of the people in OpenProject, kept in the plan as hashes.</summary>
    public sealed class PersonNames
    {
        private const int HashLength = 16;
        private readonly SortedDictionary<int, string> _hashes = new SortedDictionary<int, string>();

        /// <summary>Entries it does not understand are left out. They are noted again.</summary>
        public static PersonNames Parse(string? text)
        {
            var names = new PersonNames();
            foreach (string[] entry in (text ?? "").Split(',').Select(e => e.Split('=')))
            {
                if (entry.Length == 2 && int.TryParse(entry[0], NumberStyles.None, CultureInfo.InvariantCulture, out int id)
                    && entry[1].Length == HashLength)
                {
                    names._hashes[id] = entry[1];
                }
            }

            return names;
        }

        public bool IsKnown(int id) => _hashes.ContainsKey(id);

        /// <summary>Returns false if the name was known already.</summary>
        public bool Note(RemotePrincipal person)
        {
            if (Has(person.Id, person.Name))
            {
                return false;
            }

            _hashes[person.Id] = HashOf(person.Name);
            return true;
        }

        public override string ToString() => string.Join(",",
            _hashes.Select(h => h.Key.ToString(CultureInfo.InvariantCulture) + "=" + h.Value));

        internal bool Has(int id, string name) => _hashes.TryGetValue(id, out string? hash) && hash == HashOf(name);

        private static string HashOf(string name) => SyncState.Sha256(name.Trim()).Substring(0, HashLength);
    }

    /// <summary>A resource whose person got another name in OpenProject.</summary>
    public sealed class RenamedPerson
    {
        internal RenamedPerson(Guid resource, RemotePrincipal person, string oldName, string newName, bool hadOldName)
        {
            Resource = resource;
            Person = person;
            OldName = oldName;
            NewName = newName;
            SelectedByDefault = hadOldName;
        }

        public Guid Resource { get; }
        public RemotePrincipal Person { get; }

        /// <summary>The name in the plan.</summary>
        public string OldName { get; }

        /// <summary>Project accepts it, and no other resource has it.</summary>
        public string NewName { get; }

        /// <summary>False if the resource had another name than the person before. That may be intended.</summary>
        public bool SelectedByDefault { get; }
    }

    /// <summary>Finds people who were renamed since the last comparison. Names go from OpenProject to the plan only.</summary>
    public static class RenamedPeople
    {
        /// <param name="people">Everybody who can be assigned.</param>
        /// <param name="resources">Names by resource.</param>
        /// <param name="mapped">Person by resource.</param>
        /// <param name="listSeparator">The one used by Project. It is not allowed in names.</param>
        public static IReadOnlyList<RenamedPerson> Compute(IEnumerable<RemotePrincipal> people,
            IReadOnlyDictionary<Guid, string> resources, IReadOnlyDictionary<Guid, int> mapped, PersonNames names, string listSeparator)
        {
            ILookup<int, Guid> resourcesOf = mapped.Where(m => resources.ContainsKey(m.Key)).ToLookup(m => m.Value, m => m.Key);
            var renamed = people.Where(p => names.IsKnown(p.Id) && !names.Has(p.Id, p.Name) && resourcesOf[p.Id].Count() == 1)
                .Select(p => (Person: p, Resource: resourcesOf[p.Id].Single(), Name: MissingPeople.CleanName(p, listSeparator)))
                .Where(p => !MissingPeople.IsNamesake(p.Person, resources[p.Resource], listSeparator)).ToList();
            var twice = new HashSet<string>(renamed.GroupBy(p => p.Name, StringComparer.CurrentCultureIgnoreCase)
                .Where(g => g.Count() > 1).Select(g => g.Key), StringComparer.CurrentCultureIgnoreCase);

            // The old names count too, because the user may leave out some of the rows.
            var taken = new HashSet<string>(resources.Values.Select(n => n.Trim()), StringComparer.CurrentCultureIgnoreCase);
            return renamed.Select(p => new RenamedPerson(p.Resource, p.Person, resources[p.Resource],
                MissingPeople.UniqueName(p.Name, p.Person.Id, taken, twice.Contains(p.Name)),
                names.Has(p.Person.Id, resources[p.Resource]))).ToList();
        }
    }
}
