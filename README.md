# VET.SharePointProvisioning

VET.SharePointProvisioning is Virtual Edge Tech’s PowerShell module for repeatable SharePoint Online installations. Define lists, document libraries, and fields in a CSV, validate the definition locally, then reuse it across test and production sites. The module configures fields and default views and can apply list permissions and load seed data for newly created generic lists. This replaces the work of setting up each list by hand and gives administrators a configuration they can review and maintain.

The module and examples are free to use under the [MIT License](LICENSE). Virtual Edge Tech offers [optional professional installation](#professional-installation).

## Requirements

- PowerShell 7.4 or later and a compatible version of [PnP.PowerShell](https://pnp.github.io/powershell/).
- An existing SharePoint Online site. For the first run, use a test site where the sample list names **Task Categories** and **Tasks** are available.
- The default Documents library must retain its original URL ending in `/Shared Documents`. Changing that URL is unsupported; changing only its display name does not affect this requirement.
- A Microsoft Entra application registration configured for interactive PnP sign-in. Have its **Application (client) ID** ready. The registration needs consent for the required delegated SharePoint permissions, and the account you sign in with needs permission to create and configure lists and manage list permissions on the target site. Reuse an appropriately configured registration or follow the [setup steps below](#app-registration-for-interactive-sign-in).

## Install from PowerShell Gallery

Install the module from [PowerShell Gallery](https://www.powershellgallery.com/packages/VET.SharePointProvisioning) using PowerShell 7.4 or later. `PnP.PowerShell` is installed automatically as a dependency.

```powershell
Install-Module VET.SharePointProvisioning -Scope CurrentUser
Import-Module VET.SharePointProvisioning -ErrorAction Stop
Get-Command -Module VET.SharePointProvisioning
```

## Install from source

Clone or download the repository and open PowerShell in the folder containing the module manifest. Install PnP.PowerShell if it is missing, then import the manifest.

```powershell
if (-not (Get-Module -ListAvailable -Name PnP.PowerShell)) {
    Install-PSResource -Name PnP.PowerShell -Repository PSGallery -Scope CurrentUser -ErrorAction Stop
}
Import-Module .\VET.SharePointProvisioning.psd1 -ErrorAction Stop
Get-Command -Module VET.SharePointProvisioning
```

## App registration for interactive sign-in

An Entra app registration is required for interactive sign-in. You can reuse an existing registration configured for interactive PnP sign-in with the delegated SharePoint permissions your provisioning tasks require. You only need to create a registration if you don't already have a suitable one.

To create a registration, run the example below after installing PnP.PowerShell. Replace `yourtenant.onmicrosoft.com` with your tenant's domain.

This example creates a shared PnP administration app registration with delegated Microsoft Graph and SharePoint permissions. These permissions support provisioning and other administrative tasks. Operations run under the signed-in user's identity and require that user to have the necessary permissions.

```powershell
Register-PnPEntraIDAppForInteractiveLogin `
    -ApplicationName "PnP-PowerShell" `
    -Tenant "yourtenant.onmicrosoft.com" `
    -GraphDelegatePermissions `
        "Group.ReadWrite.All", `
        "User.ReadWrite.All" `
    -SharePointDelegatePermissions `
        "AllSites.FullControl"
```

Sign in with an account authorized to register applications. Have an authorized administrator grant consent to the requested permissions as required by your tenant. Save the resulting **Application (client) ID** and use it for `ClientId` in the quick start and `-ClientId` in subsequent connections. Reuse this registration for later runs; you do not need to create one for each site or installation.

For more information, see the [registration command reference](https://pnp.github.io/powershell/cmdlets/Register-PnPEntraIDAppForInteractiveLogin.html) and [PnP's interactive-login registration guide](https://pnp.github.io/powershell/articles/registerapplication.html#setting-up-access-to-your-own-entra-id-app-for-interactive-login).

## Quick start

The [sample list definition](examples/SampleListDefinitions.csv) creates two related lists: **Task Categories** and **Tasks**. Tasks includes a Category lookup to Task Categories, Status and Priority choices, an Assigned To user field, and a Due Date field. No seed data file is included. Run these commands after importing the module. The sample is included with both the Gallery package and the source repository.

### Validate the definition

```powershell
$exampleFolder = Join-Path (Get-Module VET.SharePointProvisioning).ModuleBase 'examples'
$definitionPath = Join-Path $exampleFolder 'SampleListDefinitions.csv'

if (-not (Test-VETSharePointListDefinition -ListDefinitionPath $definitionPath)) {
    throw 'Correct the CSV validation errors before provisioning.'
}
```

The validator returns `$true` for a valid CSV or reports warnings and returns `$false` for validation errors. It runs locally. Check list-name availability and any external lookup targets on the target site separately. The sample's Task Categories lookup target is defined before Tasks in the CSV.

### Create the lists

Replace the site URL and client ID with your values. The command opens an interactive sign-in.

```powershell
$sample = @{
    SharePointSiteUrl  = 'https://contoso.sharepoint.com/sites/TasksTest'
    ListDefinitionPath = $definitionPath
    ClientId           = '00000000-0000-0000-0000-000000000000'
    ErrorAction        = 'Stop'
}

New-VETSharePointApplication @sample
```

To reuse a connection you already have, or to sign in another way such as with a certificate, pass `-Connection` in place of `-SharePointSiteUrl` and `-ClientId`.

```powershell
$connection = Connect-PnPOnline -Url 'https://contoso.sharepoint.com/sites/TasksTest' -ClientId '00000000-0000-0000-0000-000000000000' -Interactive -ReturnConnection

New-VETSharePointApplication -Connection $connection -ListDefinitionPath $definitionPath -ErrorAction Stop
```

### Verify the example

Open **Site contents** and confirm that **Task Categories** and **Tasks** were created. Both lists start empty. Using an account with permission to add Task Categories items, create a category such as **General**. In **Tasks**, open a new item form and confirm that the **Category** lookup offers General, **Status** defaults to Not Started, and **Priority** defaults to Medium. The sample's **Assigned To** field accepts one user; set its `Allow Multiple Values` cell to `Yes` before provisioning if you want multiple users.

## List definition CSV

Each row defines a field. Keep each list's rows together, put list-level settings on its first row, and place lookup targets before the fields that reference them. A lookup can also reference a list that already exists on the target site. Use the [sample definition](examples/SampleListDefinitions.csv) as a starting point.

Keep all 23 headers, including columns whose cells are blank.

| Column | What to enter |
| --- | --- |
| `List Name` | SharePoint list or library name. |
| `Display Name` | Label shown to users. For the built-in `Title` field, this renames its label. |
| `Internal Name` | Field name used by SharePoint and by integrations. Use `Title` to configure the built-in field. |
| `Field Type` | `Text`, `Note`, `Number`, `Currency`, `Integer`, `Boolean`, `Date`, `DateTime`, `Choice`, `Lookup`, `URL`, or `User`. |
| `Allow Multiple Values` | `Yes` to allow multiple values in a `Lookup` or `User` field. Use `No` or leave blank for a single value. |
| `Lookup List` | Target list name. Required for `Lookup`. |
| `Lookup Display Field` | Internal name of the field to display from the target list, such as `Title`. Required for `Lookup`. |
| `Choices` | Comma-separated choices. Quote the CSV cell when it contains commas. |
| `Choice Pillbox Style` | `Soft`, `Solid`, or `Outline` for generated choice formatting. Leave blank to omit it. |
| `Default Value` | Field default where supported. See [date defaults](#date-defaults) for date fields. |
| `Include In Default View` | `Yes` to add a new field to the default view. `No` removes the built-in title column from the default view of a generic list. |
| `Required` | `Yes` to require a value. |
| `Show On New Form` | `No` to hide the field on a generic list's new-item form. |
| `Show On Edit Form` | `No` to hide the field on the edit form. |
| `Show On Display Form` | `No` to hide the field on the display form. |
| `Text Mode` | `Enhanced` to enable enhanced rich text on a `Note` field. |
| `Link Label` | Friendly link text for a `URL` field. |
| `Allow Attachments` | `Yes` to enable attachments on a generic list. Set on the list's first row. |
| `Member Permissions` | `Unchanged`, `Read`, or `None`. Set on the list's first row. |
| `Access Group Permissions` | `None`, `Read`, `Contribute`, or `ContributeOwnItems`. Set on the list's first row. |
| `Initial Data` | `Yes` documents that a matching seed CSV should accompany the definition. |
| `Column Formatting` | Required header. Leave its cells blank for this version. |
| `List Type` | `GenericList` or `DocumentLibrary`. Use the same value on every row for the list or library. |

### Date defaults

- Use `Date` for a date-only display and a literal default if needed.
- For `DateTime`, leave the default blank to clear it, or enter a whole-number hour from `0` through `23`. The value `0` means today at midnight. Values `1` through `23` mean today at the specified hour.

### Seed data

Pass `-ListDataFolderPath` to load seed data into newly created or recreated generic lists. The installer looks in that folder for a CSV named exactly `<List Name>.csv`. File selection depends on the folder and filename. The `Initial Data` column documents which lists should have a companion file.

Seed CSV headers must match field **display names**. To supply your own seed data for the sample, create `Task Categories.csv` in your data folder with a `Category Name` header, matching the display name of the built-in `Title` field:

```csv
Category Name
General
Maintenance
```

Pass that folder as `-ListDataFolderPath` on the initial provisioning run. The shipped sample has `Initial Data` set to `No`; change it to `Yes` for Task Categories to document your companion file. File loading itself depends on the folder and filename. Blank cells are omitted from the item creation request so field defaults can apply. Rows are added one at a time, and an import failure leaves any previously added items in place.

## Permissions

`New-VETSharePointApplication` applies the first row's permission settings to newly created or recreated generic lists. Document libraries receive field configuration through the installer. Configure library permissions separately as needed.

| Setting | Value | Effect |
| --- | --- | --- |
| `Member Permissions` | `Unchanged` | Keeps the site's associated Members group assignment as it is. |
| `Member Permissions` | `Read` | Replaces the Members group's direct list assignment with Read. |
| `Member Permissions` | `None` | Removes the Members group's direct list assignment. |
| `Access Group Permissions` | `None` | Leaves the access group without a new assignment. |
| `Access Group Permissions` | `Read` | Grants Read to the access group. |
| `Access Group Permissions` | `Contribute` | Grants Contribute to the access group. |
| `Access Group Permissions` | `ContributeOwnItems` | Grants Contribute and applies list-wide restrictions on reading and editing items created by others. Users with elevated permissions can bypass these restrictions. |

If your definition requests an access group grant, supply `-AccessGroupName` with the appropriate SharePoint group. The default, `EveryoneExceptExternalUsers`, includes internal tenant users. The sample sets `Access Group Permissions` to `None` on both lists. It sets `Member Permissions` to `Read` for Task Categories and `Unchanged` for Tasks.

When the module breaks inheritance, it initially copies the existing role assignments. Users can retain access through other groups or direct assignments. Verify effective permissions with a representative account when access matters to the solution.

## Commands

| Command | Purpose |
| --- | --- |
| `Test-VETSharePointListDefinition` | Validates a definition CSV locally and returns a Boolean result. |
| `Test-VETSharePointList` | Checks that the target site has the list titles and field internal names required by the definition CSV. Returns a Boolean and warns about missing lists and fields. |
| `New-VETSharePointApplication` | Connects to an existing site (or uses a supplied PnP connection), provisions the lists and libraries in a definition, and applies list permissions and seed data where configured. |
| `New-VETSharePointList` | Creates one list or library from a definition. Returns `$true` after provisioning or `$false` when an existing resource is skipped. |
| `New-VETSharePointListView` | Creates or updates list and library views from a view-definition CSV. The application command can invoke it through `-ListViewDefinitionPath`. |
| `Set-VETSharePointListPermission` | Configures Members and access-group permissions on a list. |
| `Initialize-VETSharePointListData` | Adds rows from a seed CSV to a list. |
| `Clear-VETSharePointList` | Deletes items while preserving the list and its configuration. Supports `-WhatIf`. |

Use built-in help for parameters and examples.

```powershell
Get-Help Test-VETSharePointListDefinition -Full
Get-Help Test-VETSharePointList -Full
Get-Help New-VETSharePointApplication -Full
Get-Help New-VETSharePointList -Examples
```

The lower-level provisioning, permission, and data commands take an authenticated PnP connection. After installing the sample and adding a category, you can preview an item-clear operation with `-WhatIf`.

```powershell
$connection = Connect-PnPOnline `
    -Url $sample.SharePointSiteUrl `
    -ClientId $sample.ClientId `
    -Interactive `
    -ReturnConnection

Clear-VETSharePointList -ListName 'Task Categories' -Connection $connection -WhatIf
```

## Existing lists and destructive operations

- The Quick Start is for fresh application lists. Existing generic lists and custom libraries are skipped by default. If a run fails partway through, inspect the site before retrying. A skipped list can still be incomplete.
- The default Documents library is preserved when its URL ends in `/Shared Documents`. Changing that URL is unsupported and prevents the module from recognizing the library as protected. Do not use `-Force` against a default library whose URL has been changed.
- `-Force` on `New-VETSharePointApplication` or `New-VETSharePointList` can permanently delete and recreate existing lists and libraries, including content, permissions, and settings. Recreated resources receive new list IDs. Use the Quick Start on a site with the required names available.
- `Initialize-VETSharePointListData -Force` clears the existing items before inserting the seed rows. `Clear-VETSharePointList` deletes items directly and normally prompts for confirmation. Use `-WhatIf` with `Clear-VETSharePointList` to preview the operation.
- Completed changes remain in place if a later step fails.

## Professional installation

Virtual Edge Tech offers fixed-scope installation for organizations that want help deploying and validating a complete solution. Depending on the engagement, the service can include prerequisite review, SharePoint provisioning, application and workflow configuration, connection and ownership setup, testing, documentation, and administrator handoff. Organizations can use the module independently under the MIT License.

- [Virtual Edge Tech](https://virtualedgetech.com/)
- [Microsoft 365 services](https://virtualedgetech.com/services)
- [Expense Report installation](https://virtualedgetech.com/services/expense-report-installation)
- [Virtual Edge Tech on GitHub](https://github.com/virtualedgetech)

## Documentation and support

Problems and enhancement requests are tracked on the Virtual Edge Tech website, not in GitHub Issues.

- [Application user guides](https://virtualedgetech.com/resources/application-user-guides)
- [Training videos](https://virtualedgetech.com/resources/training-videos)
- [FAQs and help](https://virtualedgetech.com/support/faqs)
- [Known issues](https://virtualedgetech.com/support/known-issues)
- [Report a problem](https://virtualedgetech.com/support/report-a-problem)
- [Request an enhancement](https://virtualedgetech.com/support/request-an-enhancement)

When reporting a problem, include the module, PowerShell, and PnP.PowerShell versions, the affected command, the expected and actual behavior, and steps to reproduce it. Remove credentials, tokens, tenant identifiers, and customer data from public reports. Professional support, customization, and tenant administration are available under a separate agreement.

## License

The module and the examples in this repository are available under the [MIT License](LICENSE).
