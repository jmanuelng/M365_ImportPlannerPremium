# Licences and access: what the person who runs the import needs

**Applies to:** Planner premium plans (Project for the web), Dataverse · **Updated:** 2026-12-13

Premium plans are not like basic plans. They live in **Microsoft Dataverse** (a database service that is part of the Power Platform), and creating one through the API needs both a **licence** and **access to a Dataverse environment**. This page tells you what to check, who can check it, and how to find the environment address you pass to `-OrgUrl`.

Sources: [Planner subscriptions](https://learn.microsoft.com/en-us/planner/licensing) (page last updated 2026-06-01), [Planner service description](https://learn.microsoft.com/en-us/office365/servicedescriptions/microsoft-planner-service-description), [Assign licenses to users](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/assign-licenses-to-users), [Group-based licensing](https://learn.microsoft.com/en-us/entra/identity/users/licensing-groups-assign), [View developer resources](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/view-download-developer-resources) (page last updated 2026-08-26), [Discovery service](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/discovery-service), [Deploying Project for the web](https://learn.microsoft.com/en-us/project-for-the-web/deploying-project), [Security roles for Project for the web](https://learn.microsoft.com/en-us/project-for-the-web/project-for-the-web-security-roles), [Project schedule API](https://learn.microsoft.com/en-us/dynamics365/project-operations/project-management/schedule-api-preview), [View developer resources](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/view-download-developer-resources), [Environments overview](https://learn.microsoft.com/en-us/power-platform/admin/environments-overview). Checked 2026-12-11 to 2026-12-13.

## Who needs what

The script acts **as you**. Everything below is about **your own account**, the one you sign in with. People you assign tasks to need much less (see [assignees](#people-you-assign-tasks-to)).

| Requirement | What it means in plain words | Who can check it |
| --- | --- | --- |
| **A Planner premium subscription** on your account | A paid licence assigned to you. Microsoft's Planner licensing page lists two premium subscriptions: **Planner Plan 1** and **Planner and Project Plan 3**. **Planner and Project Plan 5** reached end of sale on 2026-05-01; existing subscriptions may continue and include everything in Plan 3 (Planner service description). Planner that comes with Microsoft 365 (basic plans) is **not** enough. | You (try Planner), or an admin (Microsoft 365 admin center) |
| **Access to the Dataverse environment** that holds the plans | Premium plans are stored in one Dataverse environment. In most tenants this is the **Default environment**, which every user in the tenant can use. | You (Power Apps) or a Power Platform admin |
| **Project User** and **Project Common** security roles | **Only if the environment is not the Default one.** An admin assigns them. In the Default environment a licence is enough. | A Power Platform admin |

Microsoft documents that application users, system users and integration users cannot use the Project schedule API. That is why this tool always signs in as a person, never with a client secret or certificate.

## How to check your licence

**Option 1: ask or look (admin).** In the [Microsoft 365 admin center](https://admin.microsoft.com): **Users > Active users >** select your name **> Licenses and apps**. Look for **Planner Plan 1**, **Planner and Project Plan 3** or (if you still have it) **Planner and Project Plan 5**. In our test tenant it showed as **Planner Plan 1** (next section). See Microsoft's [Assign licenses to users](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/assign-licenses-to-users).

**Option 2: try it yourself (no admin).** Open [Planner](https://planner.cloud.microsoft) and look at the plan types offered when you create a new plan. If **premium** plan creation is offered to you and works, you are licensed. If it is not offered, or Planner says you need a subscription, you are not. (Planner's menus change; if you cannot tell, ask your administrator.)

**Option 3: let the script tell you the cheap way.** If you are not licensed, the first **write** fails with a licence message from Dataverse; nothing is created. See [Troubleshooting: Dataverse errors](TROUBLESHOOTING.md#dataverse-errors). `CheckSetup` cannot read licences, so it only reminds you ("Licence: INFO").

**Trial licences.** Microsoft offers trials for Planner premium plans in some tenants. Whether you can start one depends on your tenant's settings; ask your administrator.

### What the licence looks like in the admin center

> **Picture:** Microsoft 365 admin center > Users > Active users > a user > Licenses and apps, with **Show apps for** set to **Planner Plan 1**. Names, the organisation and the picture were replaced with examples.
>
> ![Licenses and apps pane showing Planner Plan 1](images/licenses-planner-plan1.png)

* **The licence can be called Planner Plan 1.** That is the current product name. The apps listed under it still carry older names: **Project P1**, **Project Online Essentials**, **Common Data Service for Project P1**, **Data Integration for Project P1 with Power Automate** and **Microsoft Planner**. That is normal; it is the same product.
* **The licence can come from a group.** Many organisations give licences to a group and put people in it. The apps are then shown with greyed-out ticks and the message *"This app is from a group-based license and can't be changed here. To change it, change the license that is assigned to the group from Groups pivot in License details."* You cannot change it on the user. Microsoft explains that for group-based assignments the group name appears in the licence list instead of individual users ([Assign licenses to users](https://learn.microsoft.com/en-us/microsoft-365/admin/manage/assign-licenses-to-users), [Group-based licensing](https://learn.microsoft.com/en-us/entra/identity/users/licensing-groups-assign)). Our live import ran fine with a **group-assigned Planner Plan 1**, so you do not need a direct assignment.
* **You may not be allowed to change licences.** If you open the pane and see a message that you do not have permission to edit licences, you can still **read** it. Microsoft says you must be at least a License Administrator or User Administrator to assign licences. You do not need to change anything for this tool; you only need the licence to be there.


## Find the environment URL (what to pass as -OrgUrl)

You need the address of your Dataverse environment, for example `https://contoso.crm.dynamics.com`. Yours has a different first word, and the part after `crm` may be a number (`crm2`, `crm4` ...) depending on the region.

### The easy way: Power Apps

1. Go to **https://make.powerapps.com** and sign in with the same work account.
2. Look at the **top-right corner**. The environment name is shown there. In most tenants it says your organisation's name followed by "(default)". If you know your plans live in another environment, select it.
3. Select the **gear icon** (Settings) in the top-right corner, then **Developer resources**.
4. Find **Web API endpoint**. In current tenants it looks like `https://contoso.api.crm2.dynamics.com/api/data/v9.2` (note the `.api` in the host name). Older pages and examples show it without `.api`.
5. Turn it into the **environment URL**: remove `/api/data/v9.2` **and** remove `.api` from the host name. That is your `-OrgUrl`:

```text
Web API endpoint:   https://contoso.api.crm2.dynamics.com/api/data/v9.2
You use:            https://contoso.crm2.dynamics.com
```

> **Picture:** Power Apps > Settings > Developer resources. Environment, IDs and endpoint were replaced with examples; the layout is real.
>
> ![Power Apps Developer resources pane](images/power-apps-developer-resources.png)

### Environment URL or Web API endpoint: which one does the script want?

Both names describe the same Dataverse environment, in two forms:

| Name | Looks like | Where you see it | Use it for |
| --- | --- | --- | --- |
| **Environment URL** | `https://contoso.crm2.dynamics.com` | Power Platform admin center (environment details) and the form most Dataverse examples use | **`-OrgUrl`: use this one.** Every live test of this tool (Import, Verify, Undo) used this form. |
| **Web API endpoint** | `https://contoso.api.crm2.dynamics.com/api/data/v9.2` | Power Apps > Settings > Developer resources | The address of the Web API. The script adds `/api/data/v9.2` itself, so do **not** put it in `-OrgUrl`. |
| **Discovery `ApiUrl`** | `https://contoso.api.crm.dynamics.com` | The Dataverse discovery service | Microsoft describes it as "the location of web services client applications should use". Same `.api` host as the Web API endpoint. |

What we checked: Microsoft's [View developer resources](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/view-download-developer-resources) page says the Web API endpoint is "the URL for the Web API for your instance"; the [Discovery service](https://learn.microsoft.com/en-us/power-apps/developer/data-platform/discovery-service) page shows an `ApiUrl` with the `.api` host. In our test tenant the two hosts differ only by `.api` (same name, same region).

The script's format check accepts both hosts. On 2026-12-13 a read-only **CheckSetup** with the `.api` host also passed. **Import, Verify and Undo were only run with the host without `.api`**, so use that one. If you paste the Web API endpoint by mistake, remove `/api/data/v9.2` first (the script rejects the path), then remove `.api` to be safe.

### If you cannot open Power Apps

Ask your Power Platform administrator for the **Environment URL** of the environment where Planner premium plans live. They can see it in the [Power Platform admin center](https://admin.powerplatform.microsoft.com): **Manage > Environments >** select the environment **> Details**. Microsoft documents this page for the environment and organization IDs ([Find environment and organization IDs](https://learn.microsoft.com/en-us/power-platform/admin/determine-org-id-name)); the environment address is shown with the same details. Menus change; if you cannot find it, ask for the "Dataverse Web API endpoint".

### How do I know it is the right environment?

Run `CheckSetup` (see [STEP-BY-STEP, part 8](STEP-BY-STEP.md#part-8-sign-in-and-check-your-setup)). It checks that the Project tables (`msdyn_project` and `msdyn_projecttask`) exist in that environment. If they do not, you have the wrong environment and the script says so. You can safely try more than one URL; `CheckSetup` only reads.

**Tip:** the Default environment is the usual home of plans created in Planner. If you only ever used Planner (never the Power Platform), your plans are almost certainly in the Default environment.

### Which cloud?

The examples use the public (commercial) cloud, `*.crm.dynamics.com` and its regional variants. The script accepts `crm` followed by any digits (for example `crm2` or `crm4`) on `dynamics.com`. Government and China clouds use other domains and the script has not been tested with them.

## People you assign tasks to

For a task to show an owner, the person in the `AssigneeUPN` column must:

1. **Exist as a user in the same Dataverse environment.** In the Default environment every user of the tenant is a member.
2. **Be enabled.**
3. Have exactly **one bookable resource** record in the environment (the record Planner premium uses to assign work to a person). In our live test the person who ran the import had one. The script cannot create it.

If any of these is not true, the script **does not fail**. It prints a warning like `Assignee jane@contoso.com was not found as a user in this environment (0 matches); their tasks stay unassigned.` and carries on. Fix the person, then assign those tasks in Planner by hand. See [Troubleshooting: assignees](TROUBLESHOOTING.md#assignments).

`CheckSetup` with `-ExcelPath` lists every assignee and whether they can be found, before you write anything. Use it.

What each person can do with the plan afterwards (open it, edit it) depends on their own licence and on how the plan is shared. Microsoft's [Planner licensing](https://learn.microsoft.com/en-us/planner/licensing) page describes what basic and premium subscriptions include; check it before you share the plan.

## Who owns the new plan

The person who runs the import becomes the plan's **owner** and is added to the plan's team automatically (as "Project Manager 1" in our test). A new plan is **private** ("Only you") until you share it in Planner. See [Plan not in My plans](TROUBLESHOOTING.md#plan-not-in-my-plans).

## Quick self-check

- [ ] I can open Planner and I know premium plans are available to me.
- [ ] I have the Dataverse environment URL and it ends in `dynamics.com` (no `/api/data` at the end, and no `.api` in the host name).
- [ ] If the environment is not the Default one, an admin gave me **Project User** and **Project Common**.
- [ ] I know which colleagues I want as assignees and have their exact sign-in names (UPNs).
