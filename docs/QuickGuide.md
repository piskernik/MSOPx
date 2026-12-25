# MSOPx – Quick guide

MSOPx keeps a Microsoft Project plan in step with a project in OpenProject. It writes only after you confirm, and it never deletes anything in OpenProject.

| Direction | Content |
|---|---|
| **Send** (Project → OpenProject) | Tasks, outline, dates, milestones, relations |
| **Get** (OpenProject → Project) | Status and progress |

**The plan is maintained in Project.** If the project already exists in OpenProject, you can import it once into an empty plan.

MSOPx does not transfer resources, costs, baselines or calendars.

## Requirements

- Microsoft Project desktop for Windows. Tested with Project 2024
- .NET Framework 4.8
- OpenProject, reachable over `https` with TLS 1.2. Tested with 17.1.0
- An OpenProject account that may create and edit work packages and relations in the project

## Install

1. Close Project and run `MSOPx-Setup-….exe`. Administrator rights are not needed.
2. The setup is not signed yet, so Windows may warn about an unknown publisher. Continue only if the file comes from the official source.
3. Start Project. It asks once whether to install the customization and names an unknown publisher. Click **Install**.

You can remove MSOPx in the Windows settings under **Apps**. If needed, delete the stored token in Credential Manager (entry `MSOPx:…`) and the log in the folder `%LOCALAPPDATA%\MSOPx`.

## Prepare OpenProject once

This requires administrator rights:

1. Create a custom field for work packages with the name **MSP GUID** and the format **Text** (not "Long text").
2. Activate it for the project and for every type you use, such as Task, Milestone and Phase.

MSOPx uses this field to recognize which work package belongs to which task.

## Connect

1. In OpenProject, create an API token under **My account > Access tokens**.
2. Open the plan in Project and click **Connect** on the **MSOPx** tab.
3. Enter address and token and click **Check connection**.
4. Choose the project and one type each for tasks, milestones and summary tasks.
5. Click **Connect** and save the plan.

MSOPx uses three text fields of each task, `Text28` to `Text30` by default. Choose other numbers if you already use these. The token is stored in Windows Credential Manager, not in the plan.

## Import an existing project

1. Create a new, empty plan in Project and click **Get**. Connect the plan if asked to.
2. MSOPx shows all work packages. Choose what the plan should contain and click **Import**. Parents and children are selected and cleared together.
3. Save the plan.

The import takes over outline, dates, milestones, status, progress and relations of the type "follows". It changes only two things in OpenProject: the work packages get the "MSP GUID" and are scheduled manually.

- **Dates stay the same.** If Project would move a task, for example off a weekend, the task is scheduled manually.
- **Not selected by default** are work packages without dates and those that already belong to another plan. If you import the latter, the other plan loses them.
- **Undo:** Ctrl+Z removes the tasks from the plan. The "MSP GUID" stays in OpenProject. To try again, click **Select all**.
- **Cancelled?** Save the plan and click **Send**, which completes the links.

## Send

1. **Preview** shows all changes without writing anything.
2. **Send** shows the same table with check boxes. Clear the rows you do not want to transfer and click **Send**.
3. Save the plan afterwards, so that the links are kept.

Large plans take several minutes. You can cancel at any time and send again later without creating duplicates.

| Action | Meaning |
|---|---|
| Conflict | The work package was also changed in OpenProject. Project wins when you send, unless you clear the row. |
| Not found in OpenProject | The work package was deleted or moved. MSOPx does not send this row. Select it under **Send** and click **Remove link**, then MSOPx offers to create the work package again. |
| Not in this plan | The work package has no task any more or belongs to another plan. MSOPx does not change it. |

## Get

**Get** shows status and progress from OpenProject for tasks you have already sent or imported. It creates no tasks in a plan that already has some. **Take over** writes the selected rows to the plan, and **Ctrl+Z** undoes all of it in one step.

If this would move dates, MSOPx reverts the change and clears the rows that cause it.

OpenProject calculates progress from work or status, Project from duration. The same number can therefore mean different things.

## Troubleshooting

- **Sign-in failed:** The token is wrong or has expired. Enter a new one under **Connect**.
- **Field "MSP GUID" is missing:** The field is not active for the chosen type or project.
- **Log:** In the **Connect** dialog, click **Show log file** at the bottom left. The file contains times, counts, work package numbers and kinds of errors, but no token, server address or task names.
