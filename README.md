# MSOPx

A free add-in for Microsoft Project (Windows desktop) that synchronizes a plan with a project in [OpenProject](https://www.openproject.org).

- **Send** tasks, outline, dates, milestones, relations, work and assignees to OpenProject
- **Get** status, progress and spent time back into the plan, and take over names, dates, work and assignees changed in OpenProject
- **Import** an existing OpenProject project once into an empty plan, in the order of a view you choose
- **Earned value** (optional): actual costs from booked time, for the earned value tables of Project
- **Settings** per plan: which fields are compared and who wins conflicts
- Every change is shown before anything is written
- **Open in OpenProject** jumps from a task to its work package
- Nothing is ever deleted in OpenProject
- User interface in English and German

**Status:** pre-release 0.18.1. The installer is not signed yet. Tested with Project 2024 and OpenProject 17.1.0.

User guide: [English](docs/QuickGuide.md) · [Deutsch](docs/Kurzanleitung.md)

## Synchronized fields

For linked tasks, each field has one direction: Project leads the plan, OpenProject leads status, progress and spent time. The tables show the defaults.

### Send: Project → OpenProject

| Microsoft Project | OpenProject | Rule |
|---|---|---|
| Name | Subject | Cut to 255 characters, with a warning |
| Outline | Parent | |
| Task, milestone or summary task | Type | One type each, chosen under **Connect** |
| Start, Finish | Start date, finish date | Day only, no time of day. Work packages are scheduled manually so that OpenProject does not move them. Not sent for summary tasks: OpenProject derives their dates from the children |
| Finish of a milestone | Date | |
| Finish-to-start link with lag | "Follows" relation with lag | Lag in whole working days, rounded with a warning |
| Other link types | "Relates to" relation | Without lag, with a warning |
| Work | Work | In hours. Not sent for summary tasks |
| Resource | Assignee | The resource with the most work, matched to a user under **Resources**. Not sent for summary tasks |

The GUID of the task is also written to the custom field "MSP GUID", which identifies the work package. Inactive tasks, tasks without a name and links to other plans are skipped with a warning.

### Get: OpenProject → Project

| OpenProject | Microsoft Project | Rule |
|---|---|---|
| Status | Text field, `Text29` by default | For display only |
| % Complete | % Complete | Not for summary tasks. Sent to OpenProject only once, as a starting value together with work, if OpenProject has no progress yet |
| Spent time | Number field, `Number20` by default | In hours, for parents including the children. Actual work in Project stays unchanged |
| Time entries × standard rate | Actual cost | Only with **Earned value** switched on. Per person and day, up to the status date. Not for summary tasks |
| % Complete | Physical % Complete | Only with **Earned value** switched on |

If taking over progress would move dates in the plan, MSOPx reverts the change.

**Values changed in OpenProject** since the last sync can be taken over row by row: name, dates, work and assignee. Values that were also changed in the plan are not selected by default, and neither are dates. If dates would move other tasks along, MSOPx lists them and asks first. A changed parent is only reported.

**Work packages without a task** can be added to the plan with **Get**, or imported into an empty plan. This is the only case in which outline, milestones and "follows" relations go from OpenProject to Project. An assignee needs a matched resource in the plan. **Resources**, the import and **Get** create missing ones for the people you choose, never automatically. If a person was renamed in OpenProject, **Get** offers the new name for the resource.

### Conflicts and empty values

- If a sent field was also changed in OpenProject, the preview shows a conflict. Project wins unless you clear the row. If **Get** could take over such changes, **Send** says so and offers to switch to it first.
- **Settings** switches fields off per plan. For name, type, outline, dates, work and assignee it can also let OpenProject win: its value then stays there when you send. Relations can only be synchronized together with dates.
- Without work or a resource in Project, the value in OpenProject stays, unless MSOPx set it and it is unchanged since. Then it is cleared.
- Relations removed from the plan are reported, not deleted. Relations created by hand in OpenProject are never changed.

**Not synchronized:** descriptions, comments, priorities, other custom fields, baselines, calendars, costs (except the actual costs for the earned value), and material and cost resources.

## Build

The add-in needs Windows and an x64 edition of Visual Studio with the workload "Office/SharePoint development". The ARM64 edition lacks the Office build files. The project signs its manifests with a certificate that is not part of the repository, so create your own test certificate in the project properties under "Signing".

```
msbuild MSOPx.sln /restore /p:Configuration=Debug
```

The build registers the add-in in Project for the current user.

To build the installer you also need [Inno Setup 6](https://jrsoftware.org/isinfo.php):

```
installer\Build-Installer.ps1 -MSBuild <path to MSBuild.exe> -Iscc <path to ISCC.exe>
```

The result is `dist\MSOPx-Setup-<version>.exe`.

The synchronization logic and the API client do not depend on Office. They can be built and tested with the .NET SDK alone:

```
dotnet test MSOPx.Core.slnf
```

One test runs against a real OpenProject instance and is skipped unless `MSOPX_TEST_URL`, `MSOPX_TEST_TOKEN` and `MSOPX_TEST_PROJECT` are set. It creates seven work packages on every run. Never use a production instance.

## Structure

| Folder | Content |
|---|---|
| `src/MSOPx.Core` | Model, field mapping, comparison (`netstandard2.0`) |
| `src/MSOPx.OpenProject` | Client for the OpenProject API v3 (`netstandard2.0`) |
| `src/MSOPx.AddIn` | Ribbon, dialogs, access to Project (VSTO, .NET Framework 4.8) |
| `installer` | Setup script (Inno Setup) |

## License

[MIT](LICENSE). MSOPx is not affiliated with Microsoft or OpenProject.
