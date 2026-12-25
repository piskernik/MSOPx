using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text;

namespace MSOPx.Core
{
    /// <summary>
    /// All work packages the plan has ever been linked to, stored in the plan as <c>5-9,12,15:1A2B3C4D</c>. One without
    /// a task was deleted from the plan, an unknown one is new in OpenProject. The part after the colon is the
    /// beginning of a foreign "MSP GUID" that was there when the work package was imported.
    /// </summary>
    public sealed class LinkLedger
    {
        private const int GuidLength = 8;

        /// <summary>Protects against a damaged plan.</summary>
        private const int MaxCount = 1000000;

        private readonly SortedSet<int> _ids = new SortedSet<int>();
        private readonly Dictionary<int, string> _guids = new Dictionary<int, string>();

        /// <summary>Leaves out what it does not understand. The links themselves are stored at the tasks.</summary>
        public static LinkLedger Parse(string? text)
        {
            var ledger = new LinkLedger();
            foreach (string part in (text ?? "").Split(','))
            {
                string[] range = part.Split('-'), marked = part.Split(':');
                if (marked.Length == 2 && TryId(marked[0], out int id) && marked[1].Length == GuidLength
                    && uint.TryParse(marked[1], NumberStyles.AllowHexSpecifier, CultureInfo.InvariantCulture, out _))
                {
                    ledger._ids.Add(id);
                    ledger._guids[id] = marked[1];
                }
                else if (range.Length <= 2 && TryId(range[0], out int first) && TryId(range[range.Length - 1], out int last)
                    && last >= first && last - first < MaxCount - ledger._ids.Count)
                {
                    ledger._ids.UnionWith(Enumerable.Range(first, last - first + 1));
                }
            }

            return ledger;
        }

        public bool Contains(int workPackageId) => _ids.Contains(workPackageId);

        public void Add(int workPackageId) => _ids.Add(workPackageId);

        /// <summary>For an import, which leaves a foreign GUID in place.</summary>
        public void Add(RemoteWorkPackage workPackage)
        {
            _ids.Add(workPackage.Id);
            if (Beginning(workPackage) is string guid)
            {
                _guids[workPackage.Id] = guid;
            }
        }

        /// <summary>For a task that got a new GUID. The work package may still hold the old one.</summary>
        internal void AddFormer(int workPackageId, Guid guid)
        {
            _ids.Add(workPackageId);
            if (!_guids.ContainsKey(workPackageId))
            {
                _guids[workPackageId] = SyncState.FormatGuid(guid).Substring(0, GuidLength);
            }
        }

        /// <summary>True if the GUID was there before the import, so no other plan has written it since.</summary>
        public bool HasSeenGuidOf(RemoteWorkPackage workPackage) =>
            _guids.TryGetValue(workPackage.Id, out string? guid) && guid == Beginning(workPackage);

        public override string ToString()
        {
            var text = new StringBuilder();
            int? first = null, last = null;

            void Flush()
            {
                if (first != null)
                {
                    Append(first == last ? Number(first.Value) : Number(first.Value) + "-" + Number(last!.Value));
                    first = null;
                }
            }

            void Append(string part) => text.Append(text.Length > 0 ? "," : "").Append(part);

            foreach (int id in _ids)
            {
                if (_guids.TryGetValue(id, out string? guid))
                {
                    Flush();
                    Append(Number(id) + ":" + guid);
                    continue;
                }

                if (first == null || id != last + 1)
                {
                    Flush();
                    first = id;
                }

                last = id;
            }

            Flush();
            return text.ToString();
        }

        private static string? Beginning(RemoteWorkPackage workPackage) =>
            TaskLinker.GuidOf(workPackage) is Guid guid ? SyncState.FormatGuid(guid).Substring(0, GuidLength) : null;

        private static bool TryId(string text, out int id) =>
            int.TryParse(text, NumberStyles.None, CultureInfo.InvariantCulture, out id) && id > 0;

        private static string Number(int id) => id.ToString(CultureInfo.InvariantCulture);
    }
}
