# MSOPx

A free add-in for Microsoft Project (Windows desktop) that synchronizes a plan with a project in [OpenProject](https://www.openproject.org).

- **Send** tasks, outline, dates, milestones, relations, work and assignees to OpenProject
- **Get** status, progress and spent time back into the plan
- **Import** an existing OpenProject project once into an empty plan
- **Settings** per plan: which fields are compared and who wins conflicts
- Every change is shown before anything is written
- **Open in OpenProject** jumps from a task to its work package
- Nothing is ever deleted in OpenProject
- User interface in English and German

**Status:** pre-release 0.13.0. The installer is not signed yet. Tested with Project 2024 and OpenProject 17.1.0.

User guide: [English](docs/QuickGuide.md) · [Deutsch](docs/Kurzanleitung.md)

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
