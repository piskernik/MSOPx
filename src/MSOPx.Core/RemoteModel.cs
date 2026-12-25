using System;
using System.Collections.Generic;

namespace MSOPx.Core
{
    /// <summary>All work packages of the connected OpenProject project, closed ones included.</summary>
    public sealed class RemoteSnapshot
    {
        public List<RemoteWorkPackage> WorkPackages { get; } = new List<RemoteWorkPackage>();
        public List<RemoteRelation> Relations { get; } = new List<RemoteRelation>();
        public WorkCalendar Calendar { get; set; } = new WorkCalendar();

        /// <summary>Who can be assigned in the project. Null if unknown, then nobody is assigned.</summary>
        public List<RemotePrincipal>? Assignees { get; set; }

        /// <summary>Only loaded for the earned value, otherwise null.</summary>
        public List<TimeEntry>? TimeEntries { get; set; }
    }

    public sealed class RemoteWorkPackage
    {
        public int Id { get; set; }
        public int LockVersion { get; set; }
        public string Subject { get; set; } = "";
        public int TypeId { get; set; }

        /// <summary>True if the type has a single date.</summary>
        public bool IsMilestone { get; set; }

        public int? ParentId { get; set; }

        /// <summary>For milestones both dates hold the single <c>date</c>.</summary>
        public DateTime? StartDate { get; set; }

        public DateTime? DueDate { get; set; }
        public bool ScheduleManually { get; set; } = true;
        public bool IgnoreNonWorkingDays { get; set; }

        /// <summary>Content of the custom field "MSP GUID".</summary>
        public string? MspGuid { get; set; }

        public int? PercentageDone { get; set; }
        public string? StatusName { get; set; }

        /// <summary>Planned effort of the work package itself, without its children.</summary>
        public decimal? EstimatedHours { get; set; }

        /// <summary>Booked time including the children. Null if the user may not see it.</summary>
        public decimal? SpentHours { get; set; }

        public int? AssigneeId { get; set; }
        public string? AssigneeName { get; set; }

        /// <summary>OpenProject keeps hundredths of an hour.</summary>
        public static decimal RoundHours(double hours) => Math.Round((decimal)hours, 2, MidpointRounding.AwayFromZero);
    }

    /// <summary>A user, group or placeholder. Their ids do not overlap.</summary>
    public sealed class RemotePrincipal
    {
        public RemotePrincipal(int id, string name, string kind)
        {
            Id = id;
            Name = name;
            Kind = kind;
        }

        public int Id { get; }
        public string Name { get; }

        /// <summary>Name in API links: users, groups or placeholder_users.</summary>
        public string Kind { get; }
    }

    public sealed class RemoteRelation
    {
        public const string Follows = "follows";
        public const string Precedes = "precedes";
        public const string Relates = "relates";

        /// <summary>Description that marks relations created by MSOPx. All others are never touched.</summary>
        public const string OwnMarker = "MSOPx";

        public int Id { get; set; }

        /// <summary>For <see cref="Follows"/> this is the successor.</summary>
        public int FromId { get; set; }

        public int ToId { get; set; }
        public string Type { get; set; } = Follows;
        public int Lag { get; set; }
        public string? Description { get; set; }

        public bool IsOwn => Description == OwnMarker;
    }

    /// <summary>Working days as configured in OpenProject.</summary>
    public sealed class WorkCalendar
    {
        public HashSet<DayOfWeek> NonWorkingWeekdays { get; } =
            new HashSet<DayOfWeek> { DayOfWeek.Saturday, DayOfWeek.Sunday };

        public HashSet<DateTime> Holidays { get; } = new HashSet<DateTime>();

        public bool IsWorkingDay(DateTime date) =>
            !NonWorkingWeekdays.Contains(date.DayOfWeek) && !Holidays.Contains(date.Date);

        /// <summary>
        /// Working days after <paramref name="from"/> up to and including <paramref name="to"/>,
        /// negative when <paramref name="to"/> is earlier.
        /// </summary>
        public int WorkingDaysBetween(DateTime from, DateTime to)
        {
            if (to < from)
            {
                return -WorkingDaysBetween(to, from);
            }

            int count = 0;
            for (DateTime day = from.Date.AddDays(1); day <= to.Date; day = day.AddDays(1))
            {
                if (IsWorkingDay(day))
                {
                    count++;
                }
            }

            return count;
        }
    }
}
