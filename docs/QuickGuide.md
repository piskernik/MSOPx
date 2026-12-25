# MSOPx – Quick guide

MSOPx keeps a Microsoft Project plan in step with a project in OpenProject. It writes only after you confirm, and it never deletes anything in OpenProject.

| Direction | Content |
|---|---|
| **Send** (Project → OpenProject) | Tasks, outline, dates, milestones, relations, work, assignee |
| **Get** (OpenProject → Project) | Status, progress, spent time |

**The plan is maintained in Project.** If the project already exists in OpenProject, you can import it once into an empty plan.

MSOPx does not transfer costs, baselines or calendars.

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

MSOPx uses three text fields of each task, `Text28` to `Text30` by default, and the number field `Number20` for spent time. Choose other numbers if you already use these. With 0 for the number field, MSOPx gets no spent time. The token is stored in Windows Credential Manager, not in the plan.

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

1. Click **Send** in the ribbon. MSOPx shows all changes and writes nothing yet. If you only want to look, click **Close**.
2. Clear the rows you do not want to transfer and click **Send** in the dialog.
3. Save the plan afterwards, so that the links are kept.

Large plans take several minutes. You can cancel at any time and send again later without creating duplicates.

| Action | Meaning |
|---|---|
| Conflict | The work package was also changed in OpenProject. Project wins when you send, unless you clear the row or choose otherwise under **Settings**. |
| Not found in OpenProject | The work package was deleted or moved. MSOPx does not send this row. Select it under **Send** and click **Remove link**, then MSOPx offers to create the work package again. |
| Not in this plan | The work package has no task any more or belongs to another plan. MSOPx does not change it. Show these rows with the check box below the table. |

**Belongs to another plan by now:** This happens if you import the same work packages into a second plan. MSOPx does not select these rows. If you select and send them yourself, the work packages belong to this plan again, and the other plan loses them.

**Open in OpenProject** shows the work package of the selected task in the browser.

### Work

**Send** transfers the `Work` of each task. Tasks without work and summary tasks do not change the work in OpenProject.

When the work changes, OpenProject keeps the hours already done and recalculates the progress: 50 % of 16 h becomes 25 % of 32 h. **Get** may therefore show a new progress afterwards.

### Resources

1. Click **Resources** and choose the user in OpenProject for each resource. If the names are equal, MSOPx makes a suggestion that you can enter with **Use suggestions**.
2. Click **Save** and save the plan.

From then on, **Send** sets the user as assignee.

- OpenProject has one assignee per work package. If a task has several resources, the one with the most work counts.
- If no user is chosen for that resource, the assignee in OpenProject stays as it is.
- MSOPx does not transfer material and cost resources, nor resources of summary tasks.
- You can only choose users who may be assigned in the project.

## Get

**Get** shows status, progress and spent time from OpenProject for tasks you have already sent or imported. It creates no tasks in a plan that already has some. **Take over** writes the selected rows to the plan, and **Ctrl+Z** undoes all of it in one step.

If this would move dates, MSOPx reverts the change and clears the rows that cause it.

OpenProject calculates progress from work or status, Project from duration. The same number can therefore mean different things.

Spent time is stored as hours in the chosen number field. MSOPx names it **Spent time (OpenProject)** unless you already gave it a name. To show it, click **Add New Column** in the table and choose that name. For parents it includes the children. MSOPx does not change the actual work in Project. If you connected the plan with a version before 0.11, open **Connect** once and choose a number field. Your OpenProject account must be allowed to see spent time.

## Settings

Under **Settings** you choose for each field whether MSOPx compares it and who wins conflicts. The settings apply to this plan and are stored in it. Save the plan afterwards.

- **Compare off:** The field stays unchanged on both sides. New work packages still get name, type and outline, but no dates, for example, if these are switched off.
- **OpenProject wins:** If the value was changed there, it stays. The plan does not change either, and **Send** shows a note. MSOPx sends the other fields as usual.
- **Relations need dates:** If you switch dates off, switch relations off too.
- **Spent time** is switched off under **Connect** with the number field.

Send and Get show what differs from the defaults. **Restore defaults** and **Save** reset everything.

## Troubleshooting

- **Sign-in failed:** The token is wrong or has expired. Enter a new one under **Connect**.
- **Field "MSP GUID" is missing:** The field is not active for the chosen type or project.
- **Log:** In the **Connect** dialog, click **Show log file** at the bottom left. The file contains times, counts, work package numbers and kinds of errors, but no token, server address or names of tasks or people.
