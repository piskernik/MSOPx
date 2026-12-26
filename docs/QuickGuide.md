# MSOPx – Quick guide

MSOPx keeps a Microsoft Project plan in step with a project in OpenProject. It writes only after you confirm, and it never deletes anything in OpenProject.

| Direction | Content |
|---|---|
| **Send** (Project → OpenProject) | Tasks, outline, dates, milestones, relations, work, assignee |
| **Get** (OpenProject → Project) | Status, progress, spent time, new work packages. On request also names, dates, work and assignees that were changed in OpenProject |

**The plan is maintained in Project.** Changes made in OpenProject get into the plan only if you select them. If the project already exists in OpenProject, you can import it once into an empty plan.

On request, MSOPx calculates the actual costs for an [earned value analysis](#earned-value-analysis) from the booked time. It sends no costs to OpenProject, and it does not transfer baselines or calendars.

## Requirements

- Microsoft Project desktop for Windows. Tested with Project 2024
- .NET Framework 4.8
- OpenProject, reachable over `https` with TLS 1.2. Tested with 17.1.0
- An OpenProject account that may create and edit work packages and relations in the project

## Install

1. Close Project and run `MSOPx-Setup-….exe`. Administrator rights are not needed.
2. The setup is not signed yet, so Windows may warn about an unknown publisher. Continue only if the file comes from the official source.
3. Start Project. It asks once whether to install the customization and names an unknown publisher. Click **Install**.

You can remove MSOPx in the Windows settings under **Apps**. If needed, delete stored tokens in Credential Manager (entries `MSOPx:…`) and the log in the folder `%LOCALAPPDATA%\MSOPx`.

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

**Further plans** start with the same address and token. You only choose the project.

**Another connection for one plan:** Enter address or token and clear **Use as default for all plans**. The other plans keep their connection. To return to the default later, enter its token and select the check box. If the plan's own token is missing, for example on another computer, MSOPx asks for it.

## Import an existing project

1. Create a new, empty plan in Project and connect it.
2. Click **Get**. MSOPx shows all work packages. Choose what the plan should contain. Parents and children are selected and cleared together.
3. To use the order of a view in OpenProject, choose it below the table.
4. To include the assignees, click **Create missing people** and choose them.
5. Click **Import**. The tasks appear in the plan step by step. **Cancel** removes them again. Project does not save the plan automatically while the import is running.
6. Save the plan. It holds the links to the work packages.

The import takes over outline, dates, milestones, work, assignee, status, progress and relations of the type "follows". The import changes nothing in OpenProject. A work package gets the "MSP GUID" when you first send a change to it.

- **Dates stay the same.** If Project would move a task, for example off a weekend, the task is scheduled manually.
- **Order:** The outline always comes from OpenProject, the view orders the tasks within each level. If work packages are missing from it, for example because of a filter, MSOPx warns you and says how many. They then come last on their level. Without a view, the number counts.
- **Assignees** are taken over only if they have a resource. If any are missing, a note below the table says so. You can also create them after the import in **Get** or under **Resources**. Without work, the import does not assign the person, because Project would otherwise enter some work itself. **Get** then offers the assignee.
- **Not selected by default** are work packages without dates and those that already belong to another plan. If you import the latter and send changes to them later, the other plan loses them.
- **Undo:** Ctrl+Z removes the tasks and the resources created with them from the plan. You can import again afterwards.

## Send

If tasks were changed in OpenProject, **Send** tells you. **Get first** then opens **Get** without sending anything. If you send anyway, MSOPx overwrites the changes made there, unless you clear the conflicts.

1. Click **Send** in the ribbon. MSOPx shows all changes and writes nothing yet. If you only want to look, click **Close**.
2. Clear the rows you do not want to transfer and click **Send** in the dialog.
3. Save the plan afterwards, so that the links are kept.

Large plans take several minutes. You can cancel at any time and send again later without creating duplicates.

| Action | Meaning |
|---|---|
| Conflict | The work package was also changed in OpenProject. Project wins when you send, unless you take over the value with **Get** first, clear the row or choose otherwise under **Settings**. |
| Not found in OpenProject | The work package was deleted or moved. MSOPx does not send this row. Select it under **Send** and click **Remove link**, then MSOPx offers to create the work package again. |
| New in OpenProject | The work package was added in OpenProject and has never been in this plan. MSOPx does not change it. Use **Get** to add it to the plan. |
| Deleted from the plan | The task is gone from the plan, the work package still exists. MSOPx does not delete it. Remove it in OpenProject yourself if needed. |
| Not in this plan | The work package belongs to another plan. MSOPx does not change it. |

Show the last three with the check box below the table. It also says how many there are. For this, MSOPx remembers in the plan which work packages it has contained. It cannot recognize tasks as deleted if you deleted them before version 0.14.

**Plan saved under another name:** the links are kept. If you saved it under another name before version 0.14, MSOPx asks once. Go on with only one of the two files.

**Belongs to another plan by now:** This happens if you import the same work packages into a second plan and send from there. MSOPx does not select these rows. If you select and send them yourself, the work packages belong to this plan again, and the other plan loses them.

**Open in OpenProject** shows the work package of the selected task in the browser.

### Work

**Send** transfers the `Work` of each task. Tasks without work and summary tasks do not change the work in OpenProject.

When the work changes, OpenProject keeps the hours already done and recalculates the progress: 50 % of 16 h becomes 25 % of 32 h. **Get** may therefore show a new progress afterwards.

### Resources

1. Click **Resources** and choose the user in OpenProject for each resource. If the names are equal, MSOPx makes a suggestion that you can enter with **Use suggestions**.
2. Click **Save** and save the plan.

**Create missing people** saves you from adding resources by hand, even in an empty plan. Choose who gets a resource. To help you decide, it shows how many work packages are assigned to each person. The resources are created only when you click **Save**, and are matched right away. The import and **Get** have the same button if assigned people are missing. There, the resources are created together with the selected rows.

- Groups and placeholders are not selected by default.
- If an unmatched resource of the same name exists, MSOPx does not create a second one. Match it with **Use suggestions**.
- If two people have the same name, the number from OpenProject is added, for example "Anna Muster (#21)". MSOPx replaces characters that Project does not allow.
- You enter the standard rate yourself. It is only needed for the earned value.
- **Ctrl+Z** removes the new resources again.
- **Renamed in OpenProject:** **Get** offers the new name for the resource. If the resource already had a different name in the plan, the row is not selected by default. MSOPx never sends names from the plan.

From then on, **Send** sets the user as assignee.

- OpenProject has one assignee per work package. If a task has several resources, the one with the most work counts.
- If no user is chosen for that resource, the assignee in OpenProject stays as it is.
- MSOPx does not transfer material and cost resources, nor resources of summary tasks.
- You can only choose users who may be assigned in the project.

## Get

**Get** shows status, progress and spent time from OpenProject for tasks you have already sent or imported. It also shows changed names, dates, work and assignees, and work packages that are new in OpenProject. **Take over** writes the selected rows to the plan, and **Ctrl+Z** undoes all of it in one step.

If progress, work or assignees would move dates, MSOPx reverts the change and clears the rows that cause it.

### Take over changes made in OpenProject

If name, dates, work or assignee were changed in OpenProject since the last sync, each change has a row of its own. **Send** shows what you do not take over as a conflict.

- **Also changed in the plan:** The row is not selected by default. If you take it over, it replaces the value in the plan.
- **Dates** are always your choice. If they move other tasks along, MSOPx lists these first and asks. If Project does not allow a date, for example because of a predecessor, MSOPx takes over nothing and clears the row. The task gets the constraint "Start No Earlier Than". For tasks that have started, change the dates in the plan yourself.
- **Work** does not change the duration, and new dates do not change the work. MSOPx takes over no work for milestones and summary tasks.
- **Assignees** are taken over if the person is matched to exactly one resource under **Resources** and the task has no more than one resource. Work and duration stay. If the task has no work, Project enters some itself (duration × 100%). This is why the row is not selected by default.
- **Outline:** If a work package was moved in OpenProject, MSOPx only tells you. Move the task in the plan yourself, otherwise **Send** restores the old parent.
- MSOPx does not get changed types and relations.

When MSOPx asks or rejects a row, it has tried the change and reverted it. Project may then ask on closing whether to save the plan, even if nothing was taken over.

### Add new work packages to the plan

New work packages are at the end of the table and are not selected by default. Select some of them or click **Select new ones**, then **Take over**. Save the plan afterwards. Nothing changes in OpenProject.

- **Place in the plan:** below the parent task as the last one, otherwise at the end of the plan.
- **Existing tasks keep their dates.** If a new task would move them, MSOPx takes over nothing and clears the rows that cause it. It leaves out a relation that would move an existing task and tells you.
- **"Select new ones" skips**, among others, work packages without dates, those with the name of a task not sent yet, and those that would turn a task into a summary task. The reason is shown under **Note**. You can select them yourself.
- **Bring back deleted tasks:** show them with the check box below the table. You also find the work packages there after **Ctrl+Z**.
- **Work and assignee** are included. The assignee only if matched under **Resources** and if the work package has work, because Project would otherwise enter some itself.

OpenProject calculates progress from work or status, Project from duration. The same number can therefore mean different things.

Spent time is stored as hours in the chosen number field. MSOPx names it **Spent time (OpenProject)** unless you already gave it a name. To show it, click **Add New Column** in the table and choose that name. For parents it includes the children. MSOPx does not change the actual work in Project. If you connected the plan with a version before 0.11, open **Connect** once and choose a number field. Your OpenProject account must be allowed to see spent time.

## Earned value analysis

MSOPx can bring actual costs and completion into the plan so that the earned value tables of Project work with them. This is off by default.

**Set up once**

1. In the **Resource Sheet** view, enter the **standard rate** of each resource.
2. Under **Resources**, choose the user in OpenProject for each resource.
3. Check that the tasks have work and resources, and set the **baseline** in Project. MSOPx never sets one itself.
4. Under **Settings**, switch on **Earned value**. MSOPx asks whether it may switch off the Project option "Actual costs are always calculated by Project". This applies to the whole plan: you then also enter the actual costs of tasks without a work package yourself.

**For each evaluation**

1. Set the **status date** in Project (**Project** tab).
2. Click **Get** and **Take over**. Do this after every new status date too, otherwise the values are wrong.
3. Open the earned value table in Project.

**How MSOPx calculates**

- **Actual costs:** booked hours × standard rate of the person on the day of the booking, up to the status date. Without a status date, today counts. The previous actual costs of the task are replaced, by 0 for tasks without booked time.
- **Earned value:** The progress from OpenProject goes to **Physical % Complete**, and the earned value method of the task is changed to it. It is always the current progress, even for an earlier status date.
- **The actual costs stay as they are** if a person is not matched, a rate is missing, you cannot see the bookings, or the task has fixed costs, material or cost resources. The reason is shown under **Note**.
- Time booked directly on a summary task is missing in the actual costs. MSOPx reports it.

Rates are stored readable in the plan file. Be careful whom you give it to.

If you switch earned value off again, the values and the Project option stay as they are.

## Settings

Under **Settings** you choose for each field whether MSOPx compares it and who wins conflicts. The settings apply to this plan and are stored in it. Save the plan afterwards.

- **Compare off:** The field stays unchanged on both sides. New work packages still get name, type and outline, but no dates, for example, if these are switched off.
- **OpenProject wins:** If the value was changed there, it stays when you send, and **Send** shows a note. It gets into the plan only if you take it over with **Get**. MSOPx sends the other fields as usual.
- **Relations need dates:** If you switch dates off, switch relations off too.
- **Spent time** is switched off under **Connect** with the number field.
- **Earned value** gets actual costs and the physical progress, see [Earned value analysis](#earned-value-analysis). Versions before 0.16 refuse a plan with this setting.

Send and Get show what differs from the defaults. **Restore defaults** and **Save** reset everything.

## Troubleshooting

- **Sign-in failed:** The token is wrong or has expired. Enter a new one under **Connect**.
- **Field "MSP GUID" is missing:** The field is not active for the chosen type or project.
- **Log:** In the **Connect** dialog, click **Show log file** at the bottom left. The file contains times, counts, work package numbers and kinds of errors, but no token, server address or names of tasks or people.
