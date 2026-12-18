function New-VETSharePointApplication {
    <#
.SYNOPSIS
Creates SharePoint lists and document libraries from CSV definitions, configures
list permissions, and optionally loads initial list data.

.DESCRIPTION
Connects interactively to a SharePoint Online site using PnP.PowerShell and
an existing Microsoft Entra application registration, or uses an existing
authenticated PnP.PowerShell connection supplied through Connection.

Creates SharePoint lists and document libraries, including their fields, using
definitions supplied in a CSV file. Lists and fields must appear in their
required creation order.

Existing generic lists and custom document libraries are skipped unless Force
is specified, in which case they are deleted and recreated.

The default SharePoint Documents library is preserved when its URL ends in
/Shared Documents. Changing that URL is unsupported.
Existing fields other than Title are skipped. The Title field receives special
configuration, and missing fields are created from their CSV definitions.

The first row for each list or document library supplies its list-level
settings, including attachment settings and permissions.

Permission configuration and initial data loading apply only to newly created
or recreated non-library lists (GenericList or Events). Document libraries are excluded from these
operations.

When a data folder is supplied, the function looks for a CSV file named
<List Name>.csv for each newly created or recreated generic list. If the file
exists, its rows are added to the list. Otherwise, data loading is skipped.

.PARAMETER SharePointSiteUrl
The URL of the SharePoint Online site where the lists and document libraries
will be created. Used with ClientId to open an interactive connection.
Cannot be combined with Connection.

Example:
https://contoso.sharepoint.com/sites/BusinessApplication

.PARAMETER ListDefinitionPath
The path to the CSV file defining the lists, document libraries, fields,
and list-level settings. The file must exist.

Rows must be grouped by list or document library. Lists and fields must
appear in their required creation order. The function preserves that order.

The definition CSV requires the following headers:
List Name, List Type, Display Name, Internal Name, Field Type,
Allow Multiple Values, Lookup List, Lookup Display Field, Choices,
Choice Pillbox Style, Default Value, Include In Default View, Required,
Show On New Form, Show On Edit Form, Show On Display Form, Text Mode,
Link Label, Allow Attachments, Member Permissions, Access Group Permissions,
Initial Data, and Column Formatting.

Initial Data documents an expected seed file but does not control loading.
Column Formatting is a required header whose cell values are currently unused.

List Type specifies GenericList, DocumentLibrary, or Events.
Events follows the non-library creation path. In New-VETSharePointApplication,
new or recreated Events lists also receive permissions and optional seed data.

For Choice fields, Choices contains comma-separated values. Choice Pillbox
Style optionally specifies the formatting style used to generate SharePoint
colored-pill column formatting. Leave it blank to omit that formatting.

Allow Attachments, Member Permissions, and Access Group Permissions are
list-level settings. Only their values on the first row for each list
are used.

.PARAMETER ListViewDefinitionPath
An optional path to a CSV defining list and document library views.
The file must exist. After list provisioning completes, views are created or
updated, including views on existing lists skipped during provisioning.
Referenced lists and fields must exist. See New-VETSharePointListView for
the CSV format. Omit this parameter to skip view provisioning.

.PARAMETER ListDataFolderPath
An optional folder containing CSV files used to initialize newly created
or recreated non-library lists (GenericList or Events).

Each filename must match its list name followed by .csv, such as:
Application Settings.csv

CSV column names must match the display names of supported fields in the
destination list. Blank values are omitted when creating items.

If this parameter is omitted or a matching file does not exist, initial
data loading is skipped.

Document libraries are not initialized from CSV files.

.PARAMETER AccessGroupName
The SharePoint group to grant the Access Group permissions specified in the
list definition file, or the special value EveryoneExceptExternalUsers.

The default is EveryoneExceptExternalUsers.

This default represents internal tenant users. Select a more restrictive
SharePoint group when the provisioned lists contain sensitive information.

This parameter is used only when Access Group Permissions specifies Read,
Contribute, or ContributeOwnItems.

.PARAMETER ClientId
The Application (client) ID of the Microsoft Entra application used for
interactive PnP.PowerShell authentication.

The application registration and signed-in user must have the permissions
required to perform the provisioning operations.

Required with SharePointSiteUrl. Cannot be combined with Connection.

.PARAMETER Connection
An existing authenticated PnP.PowerShell connection to the SharePoint Online
site where the lists and document libraries will be created, such as one
returned by Connect-PnPOnline -ReturnConnection.

Use this instead of SharePointSiteUrl and ClientId to reuse a connection or to
authenticate with a method other than interactive sign-in, such as a
certificate or managed identity. The connection's identity must have the
permissions required to perform the provisioning operations.

.PARAMETER Force
Deletes and recreates existing generic lists and custom document libraries,
including their contents and configuration, assigning new list IDs.

The default SharePoint Documents library is preserved, even with Force, only
when its URL ends in /Shared Documents. Changing that URL is unsupported.

Permissions are configured on recreated non-library lists. Initial data is loaded
only when ListDataFolderPath is supplied and a matching CSV file exists.

.EXAMPLE
New-VETSharePointApplication `
    -SharePointSiteUrl 'https://contoso.sharepoint.com/sites/BusinessApplication' `
    -ListDefinitionPath '.\SharePointLists.csv' `
    -ClientId '00000000-0000-0000-0000-000000000000'

Creates the generic lists and document libraries defined in
SharePointLists.csv.

Configures permissions on newly created generic lists using
EveryoneExceptExternalUsers as the Access Group where requested.

Existing generic lists and custom document libraries are skipped.
With its original /Shared Documents URL, the default library is preserved and missing fields are added.
No initial data files are loaded.

.EXAMPLE
New-VETSharePointApplication `
    -SharePointSiteUrl 'https://contoso.sharepoint.com/sites/BusinessApplication' `
    -ListDefinitionPath '.\SharePointLists.csv' `
    -ListDataFolderPath '.\InitialData' `
    -AccessGroupName 'Business Application Users' `
    -ClientId '00000000-0000-0000-0000-000000000000'

Creates missing generic lists and document libraries, configures permissions
on newly created generic lists using the Business Application Users SharePoint
group where requested, and loads matching CSV files from InitialData.

Existing generic lists and custom document libraries are skipped.
With its original /Shared Documents URL, the default library is preserved and missing fields are added.

.EXAMPLE
New-VETSharePointApplication `
    -SharePointSiteUrl 'https://contoso.sharepoint.com/sites/BusinessApplication' `
    -ListDefinitionPath '.\SharePointLists.csv' `
    -ListDataFolderPath '.\InitialData' `
    -ClientId '00000000-0000-0000-0000-000000000000' `
    -Force

Deletes and recreates existing generic lists and custom document libraries
defined in SharePointLists.csv.

Configures permissions and loads matching CSV data files for newly created
or recreated non-library lists (GenericList or Events).

The default SharePoint Documents library is preserved when its URL ends in /Shared Documents.

.EXAMPLE
$Connection = Connect-PnPOnline `
    -Url 'https://contoso.sharepoint.com/sites/BusinessApplication' `
    -ClientId '00000000-0000-0000-0000-000000000000' `
    -Interactive `
    -ReturnConnection

New-VETSharePointApplication `
    -Connection $Connection `
    -ListDefinitionPath '.\SharePointLists.csv'

Provisions the lists and document libraries defined in SharePointLists.csv
using an existing PnP.PowerShell connection instead of opening a new one.

.OUTPUTS
None. This function does not emit objects. Progress messages are written to the
host.

.NOTES
Requires PnP.PowerShell.

Before calling this function with SharePointSiteUrl and ClientId, register
or identify a Microsoft Entra application configured for interactive
PnP.PowerShell authentication. When Connection is supplied, the function uses
it as is and does not open a new connection.

The list definition file is validated before provisioning begins.
The function calls New-VETSharePointList with SkipValidation to avoid
repeating validation for each list.

The list definition file must be prepared in the required provisioning order.
This function does not sort lists or fields or resolve their dependency order.
Referenced lookup lists must exist when their lookup fields are created.

This function provisions lists and document libraries but does not maintain
existing generic lists or custom document libraries.

The default Documents library is an exception because SharePoint creates it
automatically. Existing fields other than Title are skipped, and missing
fields are created from their CSV definitions.

Member Permissions and Access Group Permissions are configured only for
newly created or recreated non-library lists (GenericList or Events). Document library permissions
are not modified.

Access Group Permissions set to None means no Access Group assignment is
configured. Member Permissions set to None removes the Members group's
direct permission assignment. Other group memberships may still provide access.

ContributeOwnItems assigns the Access Group Contribute permissions and
configures list-wide item-level security. These item-level restrictions
are not exclusive to the Access Group.

Force permanently deletes existing generic lists and custom document
libraries before recreating them. Provisioning is not transactional:
a failure does not restore deleted lists or libraries, preserve their
original IDs, or undo completed operations.

.LINK
https://virtualedgetech.com
#>

    [CmdletBinding(DefaultParameterSetName = 'Interactive')]
    [OutputType([void])]
    param(
        [Parameter(Mandatory, ParameterSetName = 'Interactive')]
        [uri]$SharePointSiteUrl,

        [Parameter(Mandatory, ParameterSetName = 'Connection')]
        [PnP.PowerShell.Commands.Base.PnPConnection]
        $Connection,

        [Parameter(Mandatory)]
        [ValidateScript({
                if (-not (Test-Path -LiteralPath $_ -PathType Leaf)) {
                    throw "The list definition file does not exist: $_"
                }
                $true
            })]
        [string]$ListDefinitionPath,

        [ValidateScript({
                if (-not (Test-Path -LiteralPath $_ -PathType Leaf)) {
                    throw "The view definition file does not exist: $_"
                }
                $true
            })]
        [string]$ListViewDefinitionPath,

        [string]$ListDataFolderPath,

        [string]$AccessGroupName = 'EveryoneExceptExternalUsers',

        [Parameter(Mandatory, ParameterSetName = 'Interactive')]
        [guid]$ClientId,

        [switch]$Force
    )

    # Validate the list definition file (Test-VETSharePointListDefinition will display any errors)
    if (-not (Test-VETSharePointListDefinition -ListDefinitionPath $ListDefinitionPath)) {
        throw "List definition validation failed."
    }

    # Connect to the SharePoint site that will host the provisioned application,
    # unless the caller supplied an existing connection.
    if ($PSCmdlet.ParameterSetName -eq 'Interactive') {
        $Connection = Connect-PnPOnline `
            -Url $SharePointSiteUrl `
            -ClientId $ClientId `
            -Interactive `
            -ReturnConnection `
            -ErrorAction Stop
    }

    # Read the list definitions in their supplied creation order. Rows must be
    # grouped by list, and the first row supplies each list's settings.
    $ListDefinitions = Import-Csv -LiteralPath $ListDefinitionPath -ErrorAction Stop
    $PreviousListName = $null
    $Lists = @()
    foreach ($Definition in $ListDefinitions) {
        $CurrentListName = $Definition.'List Name'
        if ($CurrentListName -ne $PreviousListName) {
            $Lists += $Definition
            $PreviousListName = $CurrentListName
        }
    }

    # Process each list in the list definitions file
    foreach ($List in $Lists) {

        # Create the list
        $Created = New-VETSharePointList `
            -ListName $List.'List Name' `
            -ListDefinitionPath $ListDefinitionPath `
            -Connection $Connection `
            -Force:$Force `
            -SkipValidation `
            -ErrorAction Stop

        if ($Created) {
            Write-Host "List '$($List.'List Name')' successfully provisioned."
        }
        else {
            Write-Host "List '$($List.'List Name')' already exists. Skipping."
        }

        # Skip permission configuration and initial data loading for lists that were not created or recreated, or for document libraries.
        if (-not $Created -or $List.'List Type' -eq 'DocumentLibrary') {
            continue
        }

        # Normalize blank permission settings to their defaults.
        $MemberPermissions = $List.'Member Permissions'
        if ([string]::IsNullOrWhiteSpace($MemberPermissions)) {
            $MemberPermissions = 'Unchanged'
        }

        $AccessGroupPermissions = $List.'Access Group Permissions'
        if ([string]::IsNullOrWhiteSpace($AccessGroupPermissions)) {
            $AccessGroupPermissions = 'None'
        }

        # Apply requested Member and Access Group permissions to the new list.
        if ($List.'Member Permissions' -in @('Read', 'None') -or $List.'Access Group Permissions' -in @('Read', 'Contribute', 'ContributeOwnItems')) {
            Set-VETSharePointListPermission -ListName $List.'List Name' `
                -MemberPermissions $MemberPermissions `
                -AccessGroupPermissions $AccessGroupPermissions `
                -AccessGroupName $AccessGroupName `
                -ErrorAction Stop `
                -Connection $Connection
        }

        # Load initial data into the newly created or recreated list when a matching CSV exists.
        if (-not [string]::IsNullOrWhiteSpace($ListDataFolderPath)) {
            $ListDataFilePath = Join-Path `
                -Path $ListDataFolderPath `
                -ChildPath "$($List.'List Name').csv"

            if (Test-Path -LiteralPath $ListDataFilePath -PathType Leaf) {
                Initialize-VETSharePointListData `
                    -ListName $List.'List Name' `
                    -InitialListDataPath $ListDataFilePath `
                    -Connection $Connection `
                    -ErrorAction Stop
            }
        }
    }

    # Create or update list views
    if (-not [string]::IsNullOrWhiteSpace($ListViewDefinitionPath)) {
        New-VETSharePointListView `
            -ViewDefinitionPath $ListViewDefinitionPath `
            -Connection $Connection `
            -ErrorAction Stop
    }
}

function Test-VETSharePointList {
    <#
    .SYNOPSIS
    Checks whether a customer site has the lists and fields required by a solution.

    .DESCRIPTION
    Reads the List Name and Internal Name columns in the definition CSV.
    Matches list titles and field internal names on the site and warns about
    missing requirements. This check does not modify SharePoint.

    .EXAMPLE
    Test-VETSharePointList -SharePointSiteUrl $siteUrl -ListDefinitionPath $definitionPath -ClientId $clientId

    .OUTPUTS
    System.Boolean. True when all declared lists and fields are present.
    #>
    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)]
        [uri]$SharePointSiteUrl,

        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ListDefinitionPath,

        [Parameter(Mandatory)]
        [guid]$ClientId
    )

    $Definitions = @(Import-Csv -LiteralPath $ListDefinitionPath -ErrorAction Stop)
    if ($Definitions.Count -eq 0) {
        Write-Warning 'The list definition file contains no definitions.'
        return $false
    }

    $Columns = $Definitions[0].PSObject.Properties.Name
    if ('List Name' -notin $Columns -or 'Internal Name' -notin $Columns) {
        Write-Warning 'The list definition file must contain List Name and Internal Name columns.'
        return $false
    }

    $IsReady = $true
    $ValidDefinitions = foreach ($Definition in $Definitions) {
        if ([string]::IsNullOrWhiteSpace($Definition.'List Name') -or
            [string]::IsNullOrWhiteSpace($Definition.'Internal Name')) {
            Write-Warning 'Each definition must have a List Name and an Internal Name.'
            $IsReady = $false
            continue
        }

        $Definition
    }

    if (-not $ValidDefinitions) {
        return $false
    }

    $Connection = Connect-PnPOnline -Url $SharePointSiteUrl -ClientId $ClientId -Interactive -ReturnConnection -ErrorAction Stop

    $SiteLists = @{}
    foreach ($List in (Get-PnPList -Connection $Connection -ErrorAction Stop)) {
        $SiteLists[$List.Title] = $List.Id
    }

    foreach ($ListGroup in ($ValidDefinitions | Group-Object -Property 'List Name')) {
        $ListName = $ListGroup.Name
        if (-not $SiteLists.ContainsKey($ListName)) {
            Write-Warning "SharePoint list '$ListName' is missing from the site."
            $IsReady = $false
            continue
        }

        $InternalNames = Get-PnPField -List $SiteLists[$ListName] -Connection $Connection -ErrorAction Stop |
            Select-Object -ExpandProperty InternalName
        foreach ($Definition in $ListGroup.Group) {
            $FieldName = $Definition.'Internal Name'
            if ($FieldName -notin $InternalNames) {
                Write-Warning "SharePoint list '$ListName' is missing field '$FieldName'."
                $IsReady = $false
            }
        }
    }

    return $IsReady
}

function Test-VETSharePointListDefinition {

    <#
.SYNOPSIS
Validates a CSV file containing SharePoint list and document library definitions.

.DESCRIPTION
Validates the structure and contents of a CSV definition file before
SharePoint lists and document libraries are provisioned.

Checks required columns, list types, list grouping, duplicate fields,
field types, field-specific properties, default values, and permissions.

Reports all detected validation errors without modifying SharePoint.

.PARAMETER ListDefinitionPath
The path to the CSV file containing the list and document library definitions.

.OUTPUTS
System.Boolean

Returns $true when all definitions are valid, otherwise $false.

.NOTES
This function does not connect to SharePoint or verify that referenced
lists and fields exist.

.LINK
https://virtualedgetech.com
#>

    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ListDefinitionPath
    )

    # Initialize validation errors.
    $Errors = [System.Collections.Generic.List[string]]::new()

    # Define required CSV columns.
    $RequiredColumns = @(
        'List Name',
        'Display Name',
        'Internal Name',
        'Field Type',
        'Allow Multiple Values',
        'Lookup List',
        'Lookup Display Field',
        'Choices',
        'Choice Pillbox Style',
        'Default Value',
        'Include In Default View',
        'Required',
        'Show On New Form',
        'Show On Edit Form',
        'Show On Display Form',
        'Text Mode',
        'Link Label',
        'Allow Attachments',
        'Member Permissions',
        'Access Group Permissions',
        'Initial Data',
        'Column Formatting',
        'List Type'
    )

    # Define supported values.
    $ListTypes = @('GenericList', 'DocumentLibrary', 'Events')

    $FieldTypes = @(
        'Text',
        'Note',
        'Number',
        'Currency',
        'Integer',
        'Boolean',
        'Date',
        'DateTime',
        'Choice',
        'Lookup',
        'URL',
        'User'
    )

    $MemberPermissionValues = @('Unchanged', 'Read', 'None')

    $AccessGroupPermissionValues = @(
        'None',
        'Read',
        'Contribute',
        'ContributeOwnItems'
    )

    $ChoicePillboxStyles = @('Soft', 'Solid', 'Outline')

    # Verify the definition file exists.
    if (-not (Test-Path -LiteralPath $ListDefinitionPath -PathType Leaf)) {
        throw "List definition file not found: '$ListDefinitionPath'."
    }

    # Import the CSV definitions.
    $ListDefinitions = @(
        Import-Csv -LiteralPath $ListDefinitionPath -ErrorAction Stop
    )

    if ($ListDefinitions.Count -eq 0) {
        Write-Warning "The list definition file contains no definitions."
        return $false
    }

    # Validate required CSV columns.
    $CsvColumns = $ListDefinitions[0].PSObject.Properties.Name

    foreach ($Column in $RequiredColumns) {
        if ($Column -notin $CsvColumns) {
            $Errors.Add("Missing required column: '$Column'.")
        }
    }

    # Stop if required columns are missing.
    if ($Errors.Count -gt 0) {
        foreach ($ErrorMessage in $Errors) {
            Write-Warning $ErrorMessage
        }
        return $false
    }

    # Track list grouping and duplicate fields.
    $ProcessedLists = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )

    $ProcessedFields = [System.Collections.Generic.HashSet[string]]::new(
        [System.StringComparer]::OrdinalIgnoreCase
    )

    $PreviousListName = $null
    $CurrentListType = $null

    # Validate each CSV definition.
    foreach ($ListDefinition in $ListDefinitions) {

        $ListName = $ListDefinition.'List Name'
        $ListType = $ListDefinition.'List Type'
        $FieldName = $ListDefinition.'Internal Name'
        $FieldType = $ListDefinition.'Field Type'

        # Validate required names.
        if ([string]::IsNullOrWhiteSpace($ListName)) {
            $Errors.Add("List Name cannot be blank.")
            continue
        }

        if ([string]::IsNullOrWhiteSpace($FieldName)) {
            $Errors.Add("Internal Name cannot be blank in list '$ListName'.")
            continue
        }

        if ([string]::IsNullOrWhiteSpace($ListDefinition.'Display Name')) {
            $Errors.Add("Display Name cannot be blank for field '$FieldName' in list '$ListName'.")
        }

        # Validate list type.
        if ($ListType -notin $ListTypes) {
            $Errors.Add("Invalid List Type '$ListType' for list '$ListName'.")
        }

        # Detect the beginning of a new list.
        if ($ListName -ne $PreviousListName) {

            # Verify list definitions are contiguous.
            if (-not $ProcessedLists.Add($ListName)) {
                $Errors.Add("List '$ListName' appears in multiple groups. All definitions for a list must be contiguous.")
            }

            $PreviousListName = $ListName
            $CurrentListType = $ListType

            # Reset field tracking for the new list.
            $ProcessedFields.Clear()

            # Validate list-level settings.
            if ($ListDefinition.'Member Permissions' -notin $MemberPermissionValues -and
                -not [string]::IsNullOrWhiteSpace($ListDefinition.'Member Permissions')) {

                $Errors.Add("Invalid Member Permissions value '$($ListDefinition.'Member Permissions')' for list '$ListName'.")
            }

            if ($ListDefinition.'Access Group Permissions' -notin $AccessGroupPermissionValues -and
                -not [string]::IsNullOrWhiteSpace($ListDefinition.'Access Group Permissions')) {

                $Errors.Add("Invalid Access Group Permissions value '$($ListDefinition.'Access Group Permissions')' for list '$ListName'.")
            }

            if ($ListDefinition.'Allow Attachments' -notin @('Yes', 'No', '')) {
                $Errors.Add("Invalid Allow Attachments value for list '$ListName'.")
            }
        }

        # Verify consistent list types.
        if ($ListType -ne $CurrentListType) {
            $Errors.Add("Inconsistent List Type for list '$ListName'.")
        }

        # Detect duplicate field definitions.
        if (-not $ProcessedFields.Add($FieldName)) {
            $Errors.Add("Duplicate field '$FieldName' in list '$ListName'.")
        }

        # Validate supported field types.
        if ($FieldType -notin $FieldTypes) {
            $Errors.Add("Unsupported Field Type '$FieldType' for field '$FieldName' in list '$ListName'.")
            continue
        }

        # Validate Yes/No field properties.
        $YesNoColumns = @(
            'Allow Multiple Values',
            'Include In Default View',
            'Required',
            'Show On New Form',
            'Show On Edit Form',
            'Show On Display Form'
        )

        foreach ($Column in $YesNoColumns) {
            $Value = $ListDefinition.$Column

            if ($Value -notin @('Yes', 'No', '')) {
                $Errors.Add("Invalid value '$Value' for '$Column' on field '$FieldName' in list '$ListName'.")
            }
        }

        # Validate field-specific properties.
        switch ($FieldType) {

            'Lookup' {

                if ([string]::IsNullOrWhiteSpace($ListDefinition.'Lookup List')) {
                    $Errors.Add("Lookup List is required for field '$FieldName' in list '$ListName'.")
                }

                if ([string]::IsNullOrWhiteSpace($ListDefinition.'Lookup Display Field')) {
                    $Errors.Add("Lookup Display Field is required for field '$FieldName' in list '$ListName'.")
                }
            }

            'Choice' {

                if ([string]::IsNullOrWhiteSpace($ListDefinition.Choices)) {
                    $Errors.Add("Choices are required for field '$FieldName' in list '$ListName'.")
                }
                else {
                    $Choices = @(
                        $ListDefinition.Choices -split ',' |
                        ForEach-Object { $_.Trim() }
                    )

                    if ($Choices -contains '') {
                        $Errors.Add("Choice field '$FieldName' in list '$ListName' contains a blank choice.")
                    }

                    if (@($Choices | Select-Object -Unique).Count -ne $Choices.Count) {
                        $Errors.Add("Choice field '$FieldName' in list '$ListName' contains duplicate choices.")
                    }
                }

                if (-not [string]::IsNullOrWhiteSpace($ListDefinition.'Choice Pillbox Style')) {
                    if ($ListDefinition.'Choice Pillbox Style' -notin $ChoicePillboxStyles) {
                        $Errors.Add("Invalid Choice Pillbox Style for field '$FieldName' in list '$ListName'.")
                    }
                }

                if (-not [string]::IsNullOrWhiteSpace($ListDefinition.'Default Value') -and
                    $Choices -notcontains $ListDefinition.'Default Value') {

                    $Errors.Add("Default Value for Choice field '$FieldName' in list '$ListName' must match one of its choices.")
                }
            }

            'DateTime' {

                if (-not [string]::IsNullOrWhiteSpace($ListDefinition.'Default Value')) {

                    $DefaultHour = 0

                    if (-not [int]::TryParse(
                            $ListDefinition.'Default Value',
                            [ref]$DefaultHour
                        ) -or
                        $DefaultHour -lt 0 -or
                        $DefaultHour -gt 23) {

                        $Errors.Add("Default Value for DateTime field '$FieldName' in list '$ListName' must be an hour from 0 to 23.")
                    }
                }
            }

            'Boolean' {

                if (-not [string]::IsNullOrWhiteSpace($ListDefinition.'Default Value')) {

                    if ($ListDefinition.'Default Value' -notmatch '^(true|false|1|0)$') {
                        $Errors.Add("Default Value for Boolean field '$FieldName' in list '$ListName' must be true, false, 1, or 0.")
                    }
                }
            }

            { $_ -in @('Number', 'Currency', 'Integer') } {

                if (-not [string]::IsNullOrWhiteSpace($ListDefinition.'Default Value')) {

                    $DefaultNumber = 0.0

                    if (-not [double]::TryParse(
                            $ListDefinition.'Default Value',
                            [ref]$DefaultNumber
                        )) {

                        $Errors.Add("Default Value for numeric field '$FieldName' in list '$ListName' must be a number.")
                    }
                    elseif ($FieldType -eq 'Integer' -and
                        $DefaultNumber -ne [math]::Truncate($DefaultNumber)) {

                        $Errors.Add("Default Value for Integer field '$FieldName' in list '$ListName' must be a whole number.")
                    }
                }
            }

            'Note' {

                if ($ListDefinition.'Text Mode' -notin @('', 'Enhanced')) {
                    $Errors.Add("Invalid Text Mode for field '$FieldName' in list '$ListName'.")
                }
            }
        }
        # Allow Multiple Values is supported for Lookup and User fields.
        if ($ListDefinition.'Allow Multiple Values' -eq 'Yes' -and
            $FieldType -notin @('Lookup', 'User')) {

            $Errors.Add("Allow Multiple Values is not supported for field type '$FieldType' on field '$FieldName' in list '$ListName'.")
        }
    }

    # Report validation errors.
    if ($Errors.Count -gt 0) {

        Write-Warning "List definition validation failed with $($Errors.Count) error(s)."

        foreach ($ErrorMessage in $Errors) {
            Write-Warning $ErrorMessage
        }

        return $false
    }

    Write-Verbose "List definition validation completed successfully."

    return $true
}

function New-VETSharePointList {
    <#
.SYNOPSIS
Creates SharePoint lists and document libraries and configures their fields
from CSV definitions.

.DESCRIPTION
Creates a SharePoint generic list or document library and configures its
fields using definitions contained in a CSV file.

The list type is determined by the List Type column, which specifies
GenericList, DocumentLibrary, or Events.

The function processes the field definitions associated with the specified
list or document library, configuring properties such as display names,
field types, required fields, default values, lookup fields, column formatting,
form visibility, and default view membership.

If a generic list or custom document library already exists, provisioning
is skipped unless Force is specified, in which case it is deleted and recreated.

The default SharePoint Documents library is preserved, even with Force, only
when its URL ends in /Shared Documents. Changing that URL is unsupported. Existing fields other than Title are skipped, and
missing fields are created using their CSV definitions.

The built-in Title field receives special handling to configure its display
name, required setting, default value, and default view membership.

This function provisions lists, document libraries, and their fields.
It does not configure list permissions or load initial data.

.PARAMETER ListName
Specifies the name of the SharePoint list or document library to create
or configure.

The value must match the List Name column in the CSV definition file.

.PARAMETER ListDefinitionPath
Specifies the path to the CSV file containing SharePoint list and document
library definitions.

The file must exist before the function is called.

Rows must be grouped by list or document library. Fields must appear in
their required creation order.

The definition CSV requires the following headers:
List Name, List Type, Display Name, Internal Name, Field Type,
Allow Multiple Values, Lookup List, Lookup Display Field, Choices,
Choice Pillbox Style, Default Value, Include In Default View, Required,
Show On New Form, Show On Edit Form, Show On Display Form, Text Mode,
Link Label, Allow Attachments, Member Permissions, Access Group Permissions,
Initial Data, and Column Formatting.

Initial Data documents an expected seed file but does not control loading.
Column Formatting is a required header whose cell values are currently unused.

List Type specifies GenericList, DocumentLibrary, or Events.
Events follows the non-library creation path. In New-VETSharePointApplication,
new or recreated Events lists also receive permissions and optional seed data.

For Choice fields, Choices contains comma-separated values. Choice Pillbox
Style optionally specifies the formatting style used to generate SharePoint
colored-pill column formatting. Leave it blank to omit that formatting.

For Lookup fields, Lookup List identifies the referenced list and Lookup
Display Field identifies the field whose value will be displayed.
Allow Multiple Values permits multiple values for Lookup and User fields when
set to Yes. No or blank leaves newly created fields single-valued.

Allow Attachments is a list-level setting. Only its value on the first
matching row is used when creating a GenericList or Events list.

Member Permissions and Access Group Permissions are processed by
New-VETSharePointApplication, not by this function.

.PARAMETER Connection
Specifies an authenticated PnP.PowerShell connection to the SharePoint
Online site where the list or document library will be provisioned.

.PARAMETER SkipValidation
Skips validation of the CSV list definition file.

By default, the function validates the definition file before provisioning.

Use this parameter only when the definition file has already been validated.
New-VETSharePointApplication uses this parameter to avoid repeated validation
when processing multiple lists and document libraries.

.PARAMETER Force
Deletes and recreates an existing generic list or custom document library,
including its items, documents, attachments, views, permissions, and settings.

The recreated list or document library receives a new list ID.

The default SharePoint Documents library is preserved, even with Force, only
when its URL ends in /Shared Documents. Changing that URL is unsupported. Existing fields other than Title are skipped, and
missing fields are created from their CSV definitions.

Use this parameter with caution. Deleted lists and document libraries are
not moved to the SharePoint recycle bin.

.EXAMPLE
New-VETSharePointList `
    -ListName 'Application Settings' `
    -ListDefinitionPath '.\SharePointLists.csv' `
    -Connection $Connection

Creates the Application Settings generic list and configures its fields
using the definitions in SharePointLists.csv.

If the list already exists, provisioning is skipped.

.EXAMPLE
New-VETSharePointList `
    -ListName 'Application Settings' `
    -ListDefinitionPath '.\SharePointLists.csv' `
    -Connection $Connection `
    -Force

Deletes and recreates the Application Settings list if it already exists,
then configures its fields from SharePointLists.csv.

.EXAMPLE
New-VETSharePointList `
    -ListName 'Project Documents' `
    -ListDefinitionPath '.\SharePointLists.csv' `
    -Connection $Connection

Creates the Project Documents document library and configures its fields
using the definitions in SharePointLists.csv.

If the library already exists, provisioning is skipped.

.EXAMPLE
New-VETSharePointList `
    -ListName 'Documents' `
    -ListDefinitionPath '.\SharePointLists.csv' `
    -Connection $Connection

Configures the existing default SharePoint Documents library.

The library and its documents are preserved. Existing fields other than
Title are skipped, and missing fields are added from the CSV definitions.

.EXAMPLE
New-VETSharePointList `
    -ListName 'Application Settings' `
    -ListDefinitionPath '.\SharePointLists.csv' `
    -Connection $Connection `
    -SkipValidation

Creates the Application Settings list without validating the CSV definition
file. Intended for use when validation has already been completed.

.OUTPUTS
System.Boolean

Returns $true when the list or document library is successfully created,
recreated, or configured.

Returns $false when an existing generic list or custom document library
is skipped because Force was not specified.

.NOTES
Requires PnP.PowerShell and an authenticated PnPConnection.

The list definition file must be prepared in the required provisioning
order. This function does not sort fields or resolve their dependencies.

Lookup lists referenced by lookup fields must already exist before their
fields are created.

Existing fields other than Title are skipped rather than recreated or
updated. This prevents attempts to recreate SharePoint built-in fields
and preserves existing custom fields in the default Documents library.

The Title field is processed separately because SharePoint creates it
automatically.

CSV field types Date and DateTime both create SharePoint DateTime fields.
Date fields use SharePoint's date-only display format. DateTime fields use
the date-and-time display format.

For a CSV DateTime field, Default Value must be blank or an integer hour
from 0 through 23. A blank value explicitly clears SharePoint's automatically
assigned default. A value of 0 uses today at midnight; values 1 through 23
use today at the specified hour. These hour-based rules do not apply to CSV
Date fields.

For document libraries, the Show On New Form setting is not applied.
Show On Edit Form and Show On Display Form are processed when requested.

This function does not configure Member Permissions or Access Group
Permissions and does not initialize lists from CSV data files. Those
operations are handled separately by New-VETSharePointApplication.

Force permanently deletes existing generic lists and custom document
libraries before recreating them. Provisioning is not transactional:
a failure does not restore deleted lists or libraries, preserve their
original IDs, or undo completed operations.

.LINK
https://virtualedgetech.com
#>

    [CmdletBinding()]
    [OutputType([bool])]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ListName,

        [Parameter(Mandatory)]
        [ValidateScript({
                if (-not (Test-Path -LiteralPath $_ -PathType Leaf)) {
                    throw "The list definition file does not exist: $_"
                }
                $true
            })]
        [string]$ListDefinitionPath,

        [switch]$SkipValidation,
        [switch]$Force,

        [Parameter(Mandatory)]
        [ValidateNotNull()]
        [PnP.PowerShell.Commands.Base.PnPConnection]
        $Connection
    )

    # Validate the list definition file unless SkipValidation is specified.
    if (-not $SkipValidation) {
        if (-not (Test-VETSharePointListDefinition -ListDefinitionPath $ListDefinitionPath)) {
            throw "List definition validation failed."
        }
    }

    # Load the column definitions for the specified list
    $ListFields = Import-Csv -LiteralPath $ListDefinitionPath | Where-Object 'List Name' -eq $ListName
    if (-not $ListFields) {
        throw "No definitions were found for list '$ListName' in '$ListDefinitionPath'."
    }

    # Get the list so we can check if it exists
    $ExistingList = Get-PnPList -Identity $ListName -Connection $Connection -ErrorAction SilentlyContinue

    # Is this the default document library
    $IsDefaultDocumentsLibrary = $null -ne $ExistingList -and $ExistingList.RootFolder.ServerRelativeUrl -like '*/Shared Documents'

    # Prevent the default document library from being treated as a generic list
    if ($IsDefaultDocumentsLibrary -and $ListFields[0].'List Type' -ne 'DocumentLibrary') {
        throw "The default Documents library cannot be provisioned as a generic list."
    }

    # Handle non-library lists, including GenericList and Events.
    if ($ListFields[0].'List Type' -ne 'DocumentLibrary') {

        # If the list exists, delete it if Force was specified
        if ($null -ne $ExistingList) {
            if (-not $Force) {
                Write-Verbose "List '$ListName' already exists. Skipping creation."
                return $false
            }
            else {
                Remove-PnPList -Identity $ListName -Connection $Connection -Force -ErrorAction Stop | Out-Null
            }
        }

        # Create the list
        New-PnPList -Title $ListName -Template $ListFields[0].'List Type' -Connection $Connection -ErrorAction Stop | Out-Null

        # Set up the parameter for enable attachments
        if ($ListFields[0].'Allow Attachments' -eq 'Yes') {
            $EnableAttachments = $true
        }
        else {
            $EnableAttachments = $false
        }

        # Configure list-level settings
        Set-PnPList `
            -Identity $ListName `
            -EnableAttachments $EnableAttachments `
            -DisableCommenting $true `
            -Connection $Connection `
            -ErrorAction Stop | Out-Null
    }

    # Handle document libraries except for the default document library
    elseif (-not $IsDefaultDocumentsLibrary) {

        # If the list exists, delete it if Force was specified
        if ($null -ne $ExistingList) {
            if (-not $Force) {
                Write-Verbose "List '$ListName' already exists. Skipping creation."
                return $false
            }
            else {
                Remove-PnPList -Identity $ListName -Connection $Connection -Force -ErrorAction Stop | Out-Null
            }
        }

        # Create the document library
        New-PnPList -Title $ListName -Template DocumentLibrary -Connection $Connection -ErrorAction Stop | Out-Null
    }

    # Create the list fields
    $ExistingFields = Get-PnPField -List $ListName -Connection $Connection
    foreach ($ListField in $ListFields) {

        # Skip existing fields except for title
        if ($ListField.'Internal Name' -ne 'Title' -and $ListField.'Internal Name' -in $ExistingFields.InternalName) {
            Write-Verbose "Field '$($ListField.'Internal Name')' already exists. Skipping."
            continue
        }

        # The built-in Title field does not need to be added, but its display name may need to be updated
        if ($ListField.'Internal Name' -eq 'Title' ) {
            $SetValues = @{
                Title    = $ListField.'Display Name'
                Required = $ListField.Required -eq 'Yes'
            }

            if (-not [string]::IsNullOrWhiteSpace($ListField.'Default Value')) {
                $SetValues['DefaultValue'] = $ListField.'Default Value'
            }
            Set-PnPField `
                -List $ListName `
                -Identity 'Title' `
                -Values $SetValues `
                -Connection $Connection `
                -ErrorAction Stop | Out-Null

            # If requested, remove title in the default view
            if ($ListField.'Include In Default View' -eq 'No') {
                $View = Get-PnPView `
                    -List $ListName `
                    -Connection $Connection `
                    -ErrorAction Stop |
                Where-Object { $_.DefaultView }

                $Fields = @($View.ViewFields | Where-Object { $_ -ne 'LinkTitle' })

                Set-PnPView `
                    -List $ListName `
                    -Identity $View.Id `
                    -Fields $Fields `
                    -Connection $Connection `
                    -ErrorAction Stop | Out-Null
            }
        }

        # Create lookup fields using CAML so lookup-specific properties can be configured
        elseif ($ListField.'Field Type' -eq 'Lookup') {
            $DisplayName = $ListField.'Display Name'
            $InternalName = $ListField.'Internal Name'
            $ShowField = $ListField.'Lookup Display Field'
            $AllowMultiple = $ListField.'Allow Multiple Values' -eq 'Yes'

            $LookupList = Get-PnPList `
                -Identity $ListField.'Lookup List' `
                -Connection $Connection `
                -ErrorAction Stop

            if ($null -eq $LookupList) {
                throw "Lookup list '$($ListField.'Lookup List')' was not found."
            }

            # Build XML safely: SetAttribute escapes attribute values automatically.
            $XmlDocument = [System.Xml.XmlDocument]::new()
            $FieldElement = $XmlDocument.CreateElement('Field')
            $null = $XmlDocument.AppendChild($FieldElement)

            $Attributes = [ordered]@{
                Type        = if ($AllowMultiple) { 'LookupMulti' } else { 'Lookup' }
                DisplayName = $DisplayName
                Name        = $InternalName
                StaticName  = $InternalName
                List        = $LookupList.Id.ToString('B')
                ShowField   = $ShowField
                Required    = if ($ListField.Required -eq 'Yes') { 'TRUE' } else { 'FALSE' }
                Mult        = if ($AllowMultiple) { 'TRUE' } else { 'FALSE' }
                Group       = 'Custom Columns'
            }

            foreach ($Attribute in $Attributes.GetEnumerator()) {
                $FieldElement.SetAttribute($Attribute.Key, [string]$Attribute.Value)
            }

            Add-PnPFieldFromXml `
                -List $ListName `
                -FieldXml $XmlDocument.OuterXml `
                -Connection $Connection `
                -ErrorAction Stop |
            Out-Null

            # If requested, add the field to the default view.
            if ($ListField.'Include In Default View' -eq 'Yes') {
                $DefaultViews = @(
                    Get-PnPView `
                        -List $ListName `
                        -Connection $Connection `
                        -ErrorAction Stop |
                    Where-Object { $_.DefaultView -eq $true }
                )

                if ($DefaultViews.Count -ne 1) {
                    throw "Expected one default view for list '$ListName'; found $($DefaultViews.Count)."
                }

                $DefaultView = $DefaultViews[0]
                $ViewFields = @($DefaultView.ViewFields)

                if ($ViewFields -notcontains $InternalName) {
                    $ViewFields += $InternalName

                    Set-PnPView `
                        -List $ListName `
                        -Identity $DefaultView.Id `
                        -Fields $ViewFields `
                        -Connection $Connection `
                        -ErrorAction Stop |
                    Out-Null
                }
            }
        }

        # Add all remaining non-lookup fields
        else {
            $Params = @{}

            # Configure default-view membership and choices for Choice fields.
            if ($ListField.'Include In Default View' -eq 'Yes') {
                $Params['AddToDefaultView'] = $true
            }

            if ($ListField.'Field Type' -eq 'Choice') {
                $Params['Choices'] = @(
                    $ListField.Choices -split ',' |
                    ForEach-Object { $_.Trim() }
                )
            }

            $FieldType = $ListField.'Field Type'
            if ($ListField.'Field Type' -eq 'Date') {
                $FieldType = 'DateTime'
            }

            Add-PnPField -List $ListName `
                -DisplayName $ListField.'Display Name' `
                -InternalName $ListField.'Internal Name' `
                -Type $FieldType `
                -Required:($ListField.Required -eq 'Yes') `
                -ErrorAction Stop `
                -Connection $Connection @Params | Out-Null

            # Handle additional field properties that cannot be set during creation.
            $SetValues = @{}

            if ($ListField.'Field Type' -eq 'Date') {
                $SetValues['DisplayFormat'] = 0
            }

            if ($ListField.'Field Type' -eq 'User' -and
                $ListField.'Allow Multiple Values' -eq 'Yes') {

                $SetValues['AllowMultipleValues'] = $true
            }

            if ($ListField.'Field Type' -eq 'DateTime') {

                $SetValues['DisplayFormat'] = 1

                if ([string]::IsNullOrWhiteSpace($ListField.'Default Value')) {
                    # SharePoint assigns today at midnight to new DateTime fields by default.
                    # Clear both properties when no default was requested.
                    $SetValues['DefaultValue'] = $null
                    $SetValues['DefaultFormula'] = $null
                }
                else {
                    $DefaultHour = [int]$ListField.'Default Value'

                    if ($DefaultHour -eq 0) {
                        $SetValues['DefaultFormula'] = '=TODAY()'
                    }
                    else {
                        $SetValues['DefaultFormula'] = "=TODAY()+($DefaultHour/24)"
                    }
                }
            }
            elseif (-not [string]::IsNullOrWhiteSpace($ListField.'Default Value')) {
                $SetValues['DefaultValue'] = $ListField.'Default Value'
            }

            # Apply additional field properties.
            if ($SetValues.Count -gt 0) {
                Set-PnPField `
                    -List $ListName `
                    -Identity $ListField.'Internal Name' `
                    -Values $SetValues `
                    -Connection $Connection `
                    -ErrorAction Stop | Out-Null
            }

            # Apply Choice field column formatting.
            if ($ListField.'Field Type' -eq 'Choice' -and
                -not [string]::IsNullOrWhiteSpace($ListField.'Choice Pillbox Style')) {

                $FormattingJson = New-ChoicePillFormatting `
                    -Choices $ListField.Choices `
                    -Style $ListField.'Choice Pillbox Style'

                $Field = Get-PnPField `
                    -List $ListName `
                    -Identity $ListField.'Internal Name' `
                    -Connection $Connection `
                    -ErrorAction Stop

                $Field.CustomFormatter = $FormattingJson

                $Field.Update()

                Invoke-PnPQuery `
                    -Connection $Connection `
                    -ErrorAction Stop
            }
        }

        ###########################################################################################################
        # Handle Note field to support enhanced text
        ###########################################################################################################
        if ($ListField.'Field Type' -eq 'Note' -and $ListField.'Text Mode' -eq 'Enhanced') {

            $Field = Get-PnPField `
                -List $ListName `
                -Identity $ListField.'Internal Name' `
                -ErrorAction Stop `
                -Connection $Connection

            [xml]$FieldSchemaXml = $Field.SchemaXml

            $FieldSchemaXml.Field.SetAttribute('RichText', 'TRUE')
            $FieldSchemaXml.Field.SetAttribute('RichTextMode', 'FullHtml')
            $FieldSchemaXml.Field.SetAttribute('AppendOnly', 'FALSE')
            $FieldSchemaXml.Field.SetAttribute('NumLines', '6')

            Set-PnPField `
                -List $ListName `
                -Identity $ListField.'Internal Name' `
                -Values @{
                SchemaXml = $FieldSchemaXml.OuterXml
            } `
                -Connection $Connection `
                -ErrorAction Stop | Out-Null
        }

        # Apply friendly display text to URL fields
        if ($ListField.'Field Type' -eq 'URL' -and -not [string]::IsNullOrWhiteSpace($ListField.'Link Label')) {
            $ColumnFormattingObject = [ordered]@{
                '$schema'  = 'https://developer.microsoft.com/json-schemas/sp/v2/column-formatting.schema.json'
                elmType    = 'a'
                attributes = [ordered]@{
                    href   = '@currentField'
                    target = '_blank'
                }
                style      = [ordered]@{
                    display       = "=if(@currentField == '', 'none', 'flex')"
                    'align-items' = 'center'
                    height        = '100%'
                    'box-sizing'  = 'border-box'
                }
                txtContent = $ListField.'Link Label'
            }

            [string]$ColumnFormatting = $ColumnFormattingObject |
            ConvertTo-Json -Depth 10 -Compress

            Set-PnPField `
                -List $ListName `
                -Identity $ListField.'Internal Name' `
                -Values @{
                CustomFormatter = $ColumnFormatting
            } `
                -Connection $Connection `
                -ErrorAction Stop | Out-Null
        }

        # Configure field visibility on SharePoint forms when requested
        if (
            $ListField.'Show On New Form' -eq 'No' -or
            $ListField.'Show On Edit Form' -eq 'No' -or
            $ListField.'Show On Display Form' -eq 'No'
        ) {
            $Field = Get-PnPField `
                -List $ListName `
                -Identity $ListField.'Internal Name' `
                -Connection $Connection `
                -ErrorAction Stop

            if ($ListField.'Show On New Form' -eq 'No' -and $ListFields[0].'List Type' -ne 'DocumentLibrary') {
                $Field.SetShowInNewForm($false)
                Invoke-PnPQuery -Connection $Connection -ErrorAction Stop | Out-Null
            }

            if ($ListField.'Show On Edit Form' -eq 'No') {
                $Field.SetShowInEditForm($false)
                Invoke-PnPQuery -Connection $Connection -ErrorAction Stop | Out-Null
            }

            if ($ListField.'Show On Display Form' -eq 'No') {
                $Field.SetShowInDisplayForm($false)
                Invoke-PnPQuery -Connection $Connection -ErrorAction Stop | Out-Null
            }
        }
    }
    return $true
}

function Set-VETSharePointListPermission {

    <#
.SYNOPSIS
Configures Member and Access Group permissions for a SharePoint list.

.DESCRIPTION
Configures SharePoint list permissions based on the specified Member Permissions
and Access Group Permissions settings.

Member Permissions controls access for the site's Members group.
Valid values are Unchanged, Read, and None.

Unchanged leaves the existing Members permissions unchanged.
Read grants Members read-only access.
None removes the Members group's permission assignment from the list.

Access Group Permissions controls access for a specified SharePoint group
or Everyone Except External Users.

Valid values are None, Read, Contribute, and ContributeOwnItems.

None does not configure Access Group permissions.
Read allows users to view list items.
Contribute allows users to read, create, edit, and delete list items.
ContributeOwnItems allows users to create items and limits reading and
modifying items to those they create.

Permission inheritance is broken only when required to configure permissions.
Existing role assignments are copied when inheritance is first broken. The
Members group's copied assignment is then replaced when Member Permissions is
not Unchanged, and the requested Access Group assignment is added.

When Member Permissions is Unchanged and Access Group Permissions is None,
existing list permissions and inheritance are left unchanged.

.PARAMETER ListName
The name of the SharePoint list.

.PARAMETER MemberPermissions
The permission setting for the site's Members group.
Valid values are Unchanged, Read, and None.
The default is Unchanged.

.PARAMETER AccessGroupPermissions
The permission setting for the Access Group.
Valid values are None, Read, Contribute, and ContributeOwnItems.
The default is None.

.PARAMETER AccessGroupName
The SharePoint group to grant access, or EveryoneExceptExternalUsers.
Not required when AccessGroupPermissions is None.

The default, EveryoneExceptExternalUsers, represents all internal users in
the Microsoft 365 tenant, not only members of the current SharePoint site.

.PARAMETER Connection
The active PnP PowerShell connection.

.EXAMPLE
Set-VETSharePointListPermission `
    -ListName 'Requests' `
    -MemberPermissions 'Unchanged' `
    -AccessGroupPermissions 'ContributeOwnItems' `
    -AccessGroupName 'EveryoneExceptExternalUsers' `
    -Connection $Connection

Leaves the Members group's permissions unchanged and grants Contribute
access to Everyone Except External Users, with item-level restrictions
limiting users to their own items.

.EXAMPLE
Set-VETSharePointListPermission `
    -ListName 'Application Settings' `
    -MemberPermissions 'Read' `
    -AccessGroupPermissions 'None' `
    -Connection $Connection

Configures the Application Settings list with read-only access for
the site's Members group and no additional Access Group permissions.

.EXAMPLE
Set-VETSharePointListPermission `
    -ListName 'Reference Data' `
    -MemberPermissions 'Unchanged' `
    -AccessGroupPermissions 'None' `
    -Connection $Connection

Leaves the existing list permissions and inheritance unchanged.

.OUTPUTS
None. This function does not emit objects.

.NOTES
Requires the PnP.PowerShell module.

This function is intended for newly created or recreated lists.

SharePoint permissions are cumulative. Users may retain access through
other group memberships or direct permission assignments.

Unchanged does not explicitly modify Members permissions. If inheritance
must be broken for Access Group permissions, existing role assignments are
copied initially. Requested changes made later by this function can still
replace the Members assignment or add an Access Group assignment.

ContributeOwnItems requires configuring SharePoint list item-level
permissions in addition to granting Contribute access. These restrictions
apply at the list level and are not specific to the Access Group.
Users with elevated permissions may bypass these restrictions.
#>

    [CmdletBinding()]
    [OutputType([void])]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ListName,

        [ValidateSet('Unchanged', 'Read', 'None')]
        [string]$MemberPermissions = 'Unchanged',

        [ValidateSet('None', 'Read', 'Contribute', 'ContributeOwnItems')]
        [string]$AccessGroupPermissions = "None",

        [string]$AccessGroupName = 'EveryoneExceptExternalUsers',

        [Parameter(Mandatory)]
        [PnP.PowerShell.Commands.Base.PnPConnection]
        $Connection
    )

    # Make sure we really need to do something.
    if ($MemberPermissions -eq 'Unchanged' -and $AccessGroupPermissions -eq 'None') {
        Write-Verbose -Message "No permission changes requested for list '$ListName'."
        return
    }

    # Break inheritance only when necessary. If the list already has unique role assignments,
    # we can still modify the Members group assignment and add an Access Group assignment.
    $List = Get-PnPList `
        -Identity $ListName `
        -Includes HasUniqueRoleAssignments `
        -Connection $Connection `
        -ErrorAction Stop

    if (-not $List.HasUniqueRoleAssignments) {
        $null = Set-PnPList `
            -Identity $ListName `
            -BreakRoleInheritance `
            -CopyRoleAssignments `
            -Connection $Connection `
            -ErrorAction Stop 
    }

    # Configure the site's Members group permissions.
    if ($MemberPermissions -ne 'Unchanged') {

        # Get the site's Members group
        $MembersGroup = Get-PnPGroup `
            -AssociatedMemberGroup `
            -Connection $Connection `
            -ErrorAction Stop

        # Retrieve existing role assignments
        $List = Get-PnPList `
            -Identity $ListName `
            -Includes RoleAssignments `
            -Connection $Connection `
            -ErrorAction Stop

        $Context = Get-PnPContext -Connection $Connection

        # Load the principals for each assignment
        foreach ($Assignment in $List.RoleAssignments) {
            $Context.Load($Assignment.Member)
        }

        Invoke-PnPQuery -Connection $Connection -ErrorAction Stop

        # Remove the Members group's existing assignment
        foreach ($Assignment in @($List.RoleAssignments)) {
            if ($Assignment.Member.Id -eq $MembersGroup.Id) {
                $Assignment.DeleteObject()
                break
            }
        }

        Invoke-PnPQuery -Connection $Connection -ErrorAction Stop

        # Read receives a replacement role; None leaves the Members group
        # without a direct assignment on the list.
        if ($MemberPermissions -eq 'Read') {
            Set-PnPListPermission `
                -Identity $ListName `
                -Group $MembersGroup.Title `
                -AddRole 'Read' `
                -Connection $Connection `
                -ErrorAction Stop | Out-Null
        }
    }

    # Configure the requested Access Group permissions.
    If ($AccessGroupPermissions -ne 'None') {

        $PermissionLevel = $AccessGroupPermissions
        if ($AccessGroupPermissions -eq 'ContributeOwnItems') {

            $PermissionLevel = 'Contribute'

            $null = Set-PnPList `
                -Identity $ListName `
                -ReadSecurity 'AllUsersReadAccessOnItemsTheyCreate' `
                -WriteSecurity 'WriteOnlyMyItems' `
                -Connection $Connection `
                -ErrorAction Stop
        }

        if ($AccessGroupName -eq 'EveryoneExceptExternalUsers') {

            # Get the account for EveryoneExceptExternalUsers
            $TenantId = Get-PnPTenantId -Connection $Connection -ErrorAction Stop
            $LoginName = "c:0-.f|rolemanager|spo-grid-all-users/$TenantId"
            $EveryoneExceptExternalUsers = New-PnPUser `
                -LoginName $LoginName `
                -Connection $Connection `
                -ErrorAction Stop

            Set-PnPListPermission `
                -Identity $ListName `
                -User $EveryoneExceptExternalUsers.LoginName `
                -AddRole $PermissionLevel `
                -Connection $Connection `
                -ErrorAction Stop | Out-Null
        }
        else {
            Set-PnPListPermission `
                -Identity $ListName `
                -Group $AccessGroupName `
                -AddRole $PermissionLevel `
                -Connection $Connection `
                -ErrorAction Stop | Out-Null
        }
    }
}

function Initialize-VETSharePointListData {
    <#
.SYNOPSIS
Initializes a SharePoint list with data from a CSV file.

.DESCRIPTION
Imports data from a CSV file and adds each row as a new item in the specified
SharePoint list.

CSV column names must match the display names of fields in the SharePoint list.
The function automatically converts the display names to the corresponding
SharePoint internal field names before creating each list item.

Columns with blank values are skipped.

Skipping a blank value means the field is omitted from the item request. The
field can therefore receive a SharePoint default value if one is configured.

If -Force is specified, all existing items in the list are deleted before the
CSV data is imported.

.PARAMETER ListName
Specifies the name of the SharePoint list to initialize.

.PARAMETER InitialListDataPath
Specifies the path to the CSV file containing the initial list data.

The CSV column names must match the display names of fields in the SharePoint
list.

.PARAMETER Connection
Specifies the active PnP PowerShell connection to the SharePoint site.

.PARAMETER Force
Deletes all existing items from the list before importing the CSV data.

If -Force is not specified, the CSV rows are added to any existing list items.

.EXAMPLE
Initialize-VETSharePointListData `
    -ListName 'Application Settings' `
    -InitialListDataPath '.\Application Settings.csv' `
    -Connection $Connection

Adds the data from Application Settings.csv to the Application Settings list.

.EXAMPLE
Initialize-VETSharePointListData `
    -ListName 'Application Settings' `
    -InitialListDataPath '.\Application Settings.csv' `
    -Connection $Connection `
    -Force

Deletes all existing items from the Application Settings list and recreates
the items using the data in Application Settings.csv.

.OUTPUTS
System.Void

.NOTES
The function validates CSV column names and prepares all rows before -Force
clears the list. Item creation then occurs one row at a time and is not
transactional. If an item fails to import, previously created items remain and,
when -Force was used, the original items are not restored.
#>

    [CmdletBinding()]
    [OutputType([void])]
    param(
        [Parameter(Mandatory)]
        [ValidateNotNullOrEmpty()]
        [string]$ListName,

        [Parameter(Mandatory)]
        [ValidateScript({
                if ($_ -and -not (Test-Path -LiteralPath $_ -PathType Leaf)) {
                    throw "The initial list data file does not exist: $_"
                }
                $true
            })]
        [string]$InitialListDataPath,

        [Parameter(Mandatory)]
        [ValidateNotNull()]
        [PnP.PowerShell.Commands.Base.PnPConnection]
        $Connection,

        [switch]$Force
    )

    # Import the initial list data
    $Rows = Import-Csv -LiteralPath $InitialListDataPath -ErrorAction Stop

    # Build a lookup table that maps display names to internal field names
    $Fields = Get-PnPField -List $ListName -Connection $Connection -ErrorAction Stop | Where-Object { $_.InternalName -eq 'Title' -or $_.CanBeDeleted }
    $InternalNames = @{}
    foreach ($Field in $Fields) {
        $InternalNames[$Field.Title] = $Field.InternalName
    }


    # Validate column names and prepare all item values before changing the list.
    $PreparedRows = foreach ($Row in $Rows) {
        $Values = @{}

        foreach ($Column in $Row.PSObject.Properties) {
            $InternalName = $InternalNames[$Column.Name]

            if (-not $InternalName) {
                throw "Column '$($Column.Name)' in '$InitialListDataPath' does not match a field in list '$ListName'."
            }

            if (-not [string]::IsNullOrWhiteSpace($Column.Value)) {
                $Values[$InternalName] = $Column.Value
            }
        }

        $Values
    }

    # Clear existing items once, after all rows have been prepared.
    if ($Force.IsPresent) {
        Clear-VETSharePointList `
            -ListName $ListName `
            -Connection $Connection `
            -Force `
            -ErrorAction Stop
    }

    # Insert each prepared row once.
    foreach ($Values in $PreparedRows) {
        Add-PnPListItem `
            -List $ListName `
            -Values $Values `
            -Connection $Connection `
            -ErrorAction Stop | Out-Null
    }
}

function Clear-VETSharePointList {
    <#
    .SYNOPSIS
        Removes all items from a SharePoint list.

    .DESCRIPTION
        Removes all items from the specified SharePoint list while preserving
        the list definition, fields, views, permissions, and other configuration.

        By default, the function prompts for confirmation before deleting list
        items. Use -Force to suppress the confirmation prompt.

    .PARAMETER ListName
        Specifies the name of the SharePoint list to clear.

    .PARAMETER Connection
        Specifies the PnP PowerShell connection to use.

    .PARAMETER Force
        Suppresses the confirmation prompt before deleting list items.

    .EXAMPLE
        Clear-VETSharePointList `
            -ListName "Application Settings" `
            -Connection $Connection

        Prompts for confirmation and removes all items from the Application Settings list.

    .EXAMPLE
        Clear-VETSharePointList `
            -ListName "Application Settings" `
            -Connection $Connection `
            -Force

        Removes all items from the Application Settings list without prompting.

    .EXAMPLE
        Clear-VETSharePointList `
            -ListName "Application Settings" `
            -Connection $Connection `
            -WhatIf

        Shows which list and how many items would be affected without deleting
        any items.

    .OUTPUTS
        System.Void

    .NOTES
        This function removes list items only. It does not delete or recreate
        the SharePoint list. Items are deleted directly rather than moved to
        the SharePoint recycle bin.
    #>

    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High')]
    [OutputType([void])]
    param (
        [Parameter(Mandatory = $true)]
        [ValidateNotNullOrEmpty()]
        [string]$ListName,

        [Parameter(Mandatory = $true)]
        [ValidateNotNull()]
        [PnP.PowerShell.Commands.Base.PnPConnection]$Connection,

        [Parameter()]
        [switch]$Force
    )

    # Verify that the list exists.
    $List = Get-PnPList `
        -Identity $ListName `
        -Connection $Connection `
        -ErrorAction Stop

    # Retrieve the list items using only the ID field because no other
    # item data is required to remove the items.
    $Items = Get-PnPListItem `
        -List $List `
        -Fields "ID" `
        -PageSize 500 `
        -Connection $Connection `
        -ErrorAction Stop

    if ($Items.Count -eq 0) {
        Write-Warning "SharePoint list '$ListName' does not contain any items."
        return
    }

    $PreviousConfirmPreference = $ConfirmPreference

    try {
        if ($Force) {
            $ConfirmPreference = 'None'
        }

        if ($PSCmdlet.ShouldProcess(
                "$ListName ($($Items.Count) items)",
                "Remove all SharePoint list items"
            )) {
            foreach ($Item in $Items) {
                Remove-PnPListItem `
                    -List $List `
                    -Identity $Item.Id `
                    -Force `
                    -Connection $Connection `
                    -ErrorAction Stop
            }

            Write-Verbose "$($Items.Count) item(s) were removed from SharePoint list '$ListName'."
        }
    }
    finally {
        $ConfirmPreference = $PreviousConfirmPreference
    }
    return
}
function New-ChoicePillFormatting {
    <#
    .SYNOPSIS
        Generates SharePoint Choice Pill column formatting JSON.

    .DESCRIPTION
        Creates SharePoint column formatting JSON that displays Choice
        field values as colored pills.

        Colors are selected automatically based on the meaning of the
        choice values. Recognized values use predefined semantic colors.

        Unrecognized values receive deterministic colors when using
        Soft formatting. Solid and Outline formatting use neutral
        colors for unrecognized values.

        Three formatting styles are supported:

            Soft    - Light background with darker colored text.
            Solid   - Solid background with white text.
            Outline - White background with colored border and text.

        The function generates JSON compatible with the SharePoint
        CustomFormatter field property.

    .PARAMETER Choices
        Comma-separated list of choice values.

    .PARAMETER Style
        Specifies the pill formatting style.

        Valid values:
            Soft
            Solid
            Outline

        Default: Soft

    .OUTPUTS
        System.String
        SharePoint column formatting JSON.

    .EXAMPLE
        $Json = New-ChoicePillFormatting `
            -Choices "General,Issue,Project" `
            -Style Soft

    .EXAMPLE
        $Json = New-ChoicePillFormatting `
            -Choices "Not Started,In Progress,On Hold,Completed,Canceled" `
            -Style Solid

    .EXAMPLE
        $Json = New-ChoicePillFormatting `
            -Choices "Low,Medium,High,Critical" `
            -Style Outline

    .NOTES
        Designed for VET.SharePointProvisioning.

        Colors are assigned automatically using predefined semantic
        mappings and a deterministic fallback palette.

        This function generates formatting JSON but does not modify
        the SharePoint field.
    #>

    [CmdletBinding()]
    [OutputType([string])]
    param (
        [Parameter(Mandatory = $true)]
        [string]$Choices,

        [Parameter()]
        [ValidateSet('Soft', 'Solid', 'Outline')]
        [string]$Style = 'Soft'
    )

    # Parse and validate choices
    $ChoiceArray = @(
        $Choices.Split(',') | ForEach-Object { $_.Trim() }
    )

    for ($i = 0; $i -lt $ChoiceArray.Count; $i++) {
        if ([string]::IsNullOrWhiteSpace($ChoiceArray[$i])) {
            throw "Choice value at position $($i + 1) cannot be empty."
        }
    }

    $NormalizedChoices = @(
        $ChoiceArray | ForEach-Object {
            ($_ -replace '\s+', ' ').Trim().ToLowerInvariant()
        }
    )

    if (@($NormalizedChoices | Select-Object -Unique).Count -ne $ChoiceArray.Count) {
        throw "Duplicate Choice values are not allowed."
    }

    # Define coordinated color families
    $ColorPalette = @{
        Gray   = @{
            SoftBg    = '#DCE1E7'
            SoftText  = '#475569'
            SolidBg   = '#64748B'
            SolidText = '#FFFFFF'
            Outline   = '#64748B'
        }
        Blue   = @{
            SoftBg    = '#DBEAFE'
            SoftText  = '#1D4ED8'
            SolidBg   = '#2563EB'
            SolidText = '#FFFFFF'
            Outline   = '#2563EB'
        }
        Purple = @{
            SoftBg    = '#EDE9FE'
            SoftText  = '#6D28D9'
            SolidBg   = '#7C3AED'
            SolidText = '#FFFFFF'
            Outline   = '#7C3AED'
        }
        Green  = @{
            SoftBg    = '#DCFCE7'
            SoftText  = '#166534'
            SolidBg   = '#15803D'
            SolidText = '#FFFFFF'
            Outline   = '#15803D'
        }
        Amber  = @{
            SoftBg    = '#FEF3C7'
            SoftText  = '#92400E'
            SolidBg   = '#A16207'
            SolidText = '#FFFFFF'
            Outline   = '#A16207'
        }
        Orange = @{
            SoftBg    = '#FFEDD5'
            SoftText  = '#9A3412'
            SolidBg   = '#C2410C'
            SolidText = '#FFFFFF'
            Outline   = '#C2410C'
        }
        Red    = @{
            SoftBg    = '#FEE2E2'
            SoftText  = '#991B1B'
            SolidBg   = '#B91C1C'
            SolidText = '#FFFFFF'
            Outline   = '#B91C1C'
        }
        Teal   = @{
            SoftBg    = '#CCFBF1'
            SoftText  = '#115E59'
            SolidBg   = '#0F766E'
            SolidText = '#FFFFFF'
            Outline   = '#0F766E'
        }
        Pink   = @{
            SoftBg    = '#FCE7F3'
            SoftText  = '#9D174D'
            SolidBg   = '#BE185D'
            SolidText = '#FFFFFF'
            Outline   = '#BE185D'
        }
    }

    # Map recognized choice values to semantic color families
    $ChoiceColorMap = @{

        # Classification
        'general'                  = 'Gray'
        'project'                  = 'Purple'
        'issue'                    = 'Blue'
        'task'                     = 'Blue'
        'inspection'               = 'Teal'
        'maintenance'              = 'Orange'

        # Initial states
        'new'                      = 'Blue'
        'not started'              = 'Blue'
        'draft'                    = 'Blue'
        'scheduled'                = 'Blue'
        'planned'                  = 'Blue'

        # Active states
        'in progress'              = 'Purple'
        'in process'               = 'Purple'
        'active'                   = 'Purple'
        'working'                  = 'Purple'
        'submitted'                = 'Blue'

        # Waiting states
        'pending'                  = 'Amber'
        'pending approval'         = 'Amber'
        'pending manager approval' = 'Amber'
        'pending finance approval' = 'Amber'
        'hold'                     = 'Amber'
        'on hold'                  = 'Amber'
        'waiting'                  = 'Amber'
        'overdue'                  = 'Orange'
        'behind'                   = 'Orange'

        # Successful states
        'completed'                = 'Green'
        'complete'                 = 'Green'
        'approved'                 = 'Green'
        'resolved'                 = 'Green'
        'closed'                   = 'Green'
        'successful'               = 'Green'
        'success'                  = 'Green'

        # Negative states
        'blocked'                  = 'Red'
        'rejected'                 = 'Red'
        'failed'                   = 'Red'
        'error'                    = 'Red'
        'expired'                  = 'Red'

        # Inactive states
        'canceled'                 = 'Gray'
        'cancelled'                = 'Gray'
        'inactive'                 = 'Gray'
        'deferred'                 = 'Gray'

        # Priorities
        'low'                      = 'Green'
        'medium'                   = 'Blue'
        'normal'                   = 'Blue'
        'high'                     = 'Amber'
        'critical'                 = 'Red'
        'urgent'                   = 'Red'
    }

    # Fallback palette for unrecognized Soft choices
    $FallbackColors = @(
        'Blue',
        'Purple',
        'Teal',
        'Pink',
        'Green',
        'Amber',
        'Orange'
    )

    # Default colors for unmatched SharePoint field values
    $DefaultColor = $ColorPalette['Gray']

    # Assign formatting colors to every choice
    $ChoiceFormatting = @(
        foreach ($Choice in $ChoiceArray) {

            $NormalizedChoice = (
                $Choice -replace '\s+', ' '
            ).Trim().ToLowerInvariant()

            if ($ChoiceColorMap.ContainsKey($NormalizedChoice)) {
                $ColorName = $ChoiceColorMap[$NormalizedChoice]
            }
            elseif ($Style -eq 'Soft') {

                # Stable hash ensures identical values receive identical colors
                $HashValue = [long]0

                foreach ($Character in $NormalizedChoice.ToCharArray()) {
                    $HashValue = (
                        ($HashValue * 31) + [int]$Character
                    ) % 2147483647
                }

                $ColorIndex = [int]($HashValue % $FallbackColors.Count)
                $ColorName = $FallbackColors[$ColorIndex]
            }
            else {
                $ColorName = 'Gray'
            }

            $Color = $ColorPalette[$ColorName]

            # Determine colors based on formatting style
            switch ($Style) {

                'Soft' {
                    $BackgroundColor = $Color.SoftBg
                    $TextColor = $Color.SoftText
                    $BorderColor = $Color.SoftBg
                }

                'Solid' {
                    $BackgroundColor = $Color.SolidBg
                    $TextColor = $Color.SolidText
                    $BorderColor = $Color.SolidBg
                }

                'Outline' {
                    $BackgroundColor = '#FFFFFF'
                    $TextColor = $Color.Outline
                    $BorderColor = $Color.Outline
                }
            }

            [PSCustomObject]@{
                Choice     = $Choice
                Background = $BackgroundColor
                Text       = $TextColor
                Border     = $BorderColor
            }
        }
    )

    # Establish default formatting for unmatched field values
    switch ($Style) {

        'Soft' {
            $DefaultBackground = $DefaultColor.SoftBg
            $DefaultText = $DefaultColor.SoftText
            $DefaultBorder = $DefaultColor.SoftBg
        }

        'Solid' {
            $DefaultBackground = $DefaultColor.SolidBg
            $DefaultText = $DefaultColor.SolidText
            $DefaultBorder = $DefaultColor.SolidBg
        }

        'Outline' {
            $DefaultBackground = '#FFFFFF'
            $DefaultText = $DefaultColor.Outline
            $DefaultBorder = $DefaultColor.Outline
        }
    }

    # Build conditional SharePoint expression
    function New-ChoiceExpression {
        [OutputType([System.Collections.Hashtable], [string])]
        param (
            [array]$Values,
            [string]$Property,
            [string]$DefaultValue
        )

        $Expression = $DefaultValue

        for ($i = $Values.Count - 1; $i -ge 0; $i--) {
            $Expression = @{
                operator = '?'
                operands = @(
                    @{
                        operator = '=='
                        operands = @(
                            '@currentField',
                            $Values[$i].Choice
                        )
                    },
                    $Values[$i].$Property,
                    $Expression
                )
            }
        }

        return $Expression
    }

    # Build conditional style expressions
    $BackgroundExpression = New-ChoiceExpression `
        -Values $ChoiceFormatting `
        -Property 'Background' `
        -DefaultValue $DefaultBackground

    $TextExpression = New-ChoiceExpression `
        -Values $ChoiceFormatting `
        -Property 'Text' `
        -DefaultValue $DefaultText

    $BorderExpression = New-ChoiceExpression `
        -Values $ChoiceFormatting `
        -Property 'Border' `
        -DefaultValue $DefaultBorder

    # Build SharePoint column formatting structure
    $Formatting = @{
        '$schema' = 'https://developer.microsoft.com/json-schemas/sp/v2/column-formatting.schema.json'

        elmType   = 'div'

        style     = @{
            display     = 'flex'
            'flex-wrap' = 'wrap'
        }

        children  = @(
            @{
                elmType    = 'div'

                style      = @{
                    'box-sizing'       = 'border-box'
                    padding            = '4px 11px'
                    overflow           = 'hidden'
                    'text-overflow'    = 'ellipsis'
                    display            = "=if(@currentField == '', 'none', 'flex')"
                    'border-radius'    = '16px'
                    'min-height'       = '24px'
                    'align-items'      = 'center'
                    'white-space'      = 'nowrap'
                    margin             = '4px'
                    'font-size'        = '12px'
                    'line-height'      = '16px'
                    'font-weight'      = '400'
                    'border-style'     = 'solid'
                    'border-width'     = '1px'
                    'background-color' = $BackgroundExpression
                    color              = $TextExpression
                    'border-color'     = $BorderExpression
                }

                txtContent = '@currentField'
            }
        )
    }

    # Generate JSON
    return ConvertTo-Json `
        -InputObject $Formatting `
        -Depth 100 `
        -Compress
}


function New-VETSharePointListView {

    <#
.SYNOPSIS
Creates or updates SharePoint list views from a CSV definition file.

.DESCRIPTION
Creates or updates public views for SharePoint lists and document
libraries using the definitions in the supplied CSV file.

The CSV file contains the following columns:

    List Name
    View Name
    View Fields
    View Type
    Default View
    Row Limit
    Paged
    Query
    View Formatting

View Fields contains comma-separated SharePoint internal field names
in the order in which they appear in the view.

Query contains CAML XML defining filtering, sorting, and grouping.
The outer Query element must not be included.

View Formatting optionally contains SharePoint JSON view formatting.

Existing views are updated without being deleted. Existing views
not included in the CSV file are not modified or removed.

A blank View Formatting value preserves existing view formatting.

.PARAMETER ViewDefinitionPath
Specifies the path to the CSV file containing the view definitions.

.PARAMETER Connection
Specifies the active PnP PowerShell connection to the SharePoint site.

.EXAMPLE
New-VETSharePointListView `
    -ViewDefinitionPath '.\WorkspaceViewDefinitions.csv' `
    -Connection $Connection

.OUTPUTS
System.Void

.NOTES
All referenced lists, document libraries, and fields must exist
before this function is executed.

View Type is applied when a view is created. Existing view types
are not changed.

Requires the PnP.PowerShell module.
#>

    [CmdletBinding()]
    [OutputType([void])]
    param(
        [Parameter(Mandatory)]
        [ValidateScript({
                if (-not (Test-Path -LiteralPath $_ -PathType Leaf)) {
                    throw "The view definition file does not exist: $_"
                }
                $true
            })]
        [string]$ViewDefinitionPath,

        [Parameter(Mandatory)]
        [ValidateNotNull()]
        [PnP.PowerShell.Commands.Base.PnPConnection]
        $Connection
    )

    # Import the view definitions
    $ViewDefinitions = Import-Csv -LiteralPath $ViewDefinitionPath

    # Process the views for each list
    foreach ($List in ($ViewDefinitions | Group-Object -Property 'List Name')) {

        $ListName = $List.Name

        # Retrieve existing views
        $ExistingViews = Get-PnPView `
            -List $ListName `
            -Connection $Connection `
            -ErrorAction Stop

        foreach ($ViewDefinition in $List.Group) {

            $ViewName = $ViewDefinition.'View Name'

            # Convert CSV values to the required data types
            $ViewFields = @(
                $ViewDefinition.'View Fields' -split ',' |
                ForEach-Object { $_.Trim() } |
                Where-Object { $_ -ne '' }
            )

            $ViewType = $ViewDefinition.'View Type'
            $DefaultView = $ViewDefinition.'Default View' -eq 'Yes'
            $RowLimit = [uint32]$ViewDefinition.'Row Limit'
            $Paged = $ViewDefinition.'Paged' -eq 'Yes'
            $Query = [string]$ViewDefinition.'Query'
            $ViewFormatting = $ViewDefinition.'View Formatting'

            # Determine whether the view already exists
            $ExistingView = $ExistingViews |
            Where-Object { $_.Title -eq $ViewName } |
            Select-Object -First 1

            if ($ExistingView) {

                Write-Verbose "Updating view '$ViewName' in '$ListName'."

                # Define the view properties to update
                $ViewValues = @{
                    ViewQuery = $Query
                    RowLimit  = $RowLimit
                    Paged     = $Paged
                }

                if ($DefaultView) {
                    $ViewValues.DefaultView = $true
                }

                if (-not [string]::IsNullOrWhiteSpace($ViewFormatting)) {
                    $ViewValues.CustomFormatter = $ViewFormatting
                }

                Set-PnPView `
                    -List $ListName `
                    -Identity $ExistingView.Id `
                    -Fields $ViewFields `
                    -Values $ViewValues `
                    -Connection $Connection `
                    -ErrorAction Stop | Out-Null
            }
            else {

                Write-Verbose "Creating view '$ViewName' in '$ListName'."

                # Create the view
                $NewView = Add-PnPView `
                    -List $ListName `
                    -Title $ViewName `
                    -Fields $ViewFields `
                    -ViewType $ViewType `
                    -Query $Query `
                    -RowLimit $RowLimit `
                    -Paged:$Paged `
                    -SetAsDefault:$DefaultView `
                    -Connection $Connection `
                    -ErrorAction Stop

                # Apply optional view formatting
                if (-not [string]::IsNullOrWhiteSpace($ViewFormatting)) {

                    Set-PnPView `
                        -List $ListName `
                        -Identity $NewView.Id `
                        -Values @{
                        CustomFormatter = $ViewFormatting
                    } `
                        -Connection $Connection `
                        -ErrorAction Stop | Out-Null
                }
            }
        }
    }
}
