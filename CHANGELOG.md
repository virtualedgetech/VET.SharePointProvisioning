# Changelog

Notable changes to VET.SharePointProvisioning are recorded here, with the newest version first.

## 1.1.0 — Unreleased

Replace `Unreleased` with the release date when publishing.

### Added

- `Test-VETSharePointList` checks that a site has the lists and field internal names required by a definition CSV. It returns a Boolean and warns about each missing list or field without changing SharePoint.
- `New-VETSharePointApplication` accepts an existing PnP.PowerShell connection through `-Connection`, as an alternative to `-SharePointSiteUrl` and `-ClientId`. Use it to reuse a connection or to authenticate non-interactively, such as with a certificate.

### Changed

- `New-VETSharePointApplication` and `Set-VETSharePointListPermission` no longer write list objects to the pipeline. Both now declare no output.
- The module now requires PnP.PowerShell 3.5.0 or later.
- `Test-VETSharePointListDefinition` accepts only a blank value or `Enhanced` for a Note field's `Text Mode`. `Plain` and `Rich` are now reported as errors, matching the values provisioning uses.

## 1.0.0 — 2026-12-12

Initial public release, available on [PowerShell Gallery](https://www.powershellgallery.com/packages/VET.SharePointProvisioning/1.0.0).

### Added

- Local CSV validation for list and field definitions.
- Provisioning for SharePoint Online generic lists, document libraries, and Events lists.
- Field configuration, including defaults, required values, form visibility, default-view membership, and multi-value Lookup and User fields.
- Choice pill formatting with Soft, Solid, and Outline styles, enhanced rich text for Note fields, and friendly URL labels.
- List permissions for the site's Members group and a specified access group, including list-wide restrictions for contributing only to one's own items.
- CSV seed-data import using field display names as column headers.
- Creation and updating of list and library views from CSV definitions.
- List-item clearing with confirmation and `-WhatIf` support.
- Sample definitions for Task Categories and Tasks.
- Installation, interactive app-registration, provisioning, and permission guidance in the README.

### Known limitations

- Existing non-library lists and custom document libraries are skipped unless `-Force` is specified. Editing the definition CSV and rerunning provisioning does not update those existing resources.
- `-Force` permanently deletes and recreates existing lists and custom libraries, including their contents and configuration, and assigns new list IDs.
- The default Documents library is preserved only when its URL ends in `/Shared Documents`. Changing that URL is unsupported. Existing fields other than Title are skipped in that library.
- Application provisioning does not configure document-library permissions or load library content from seed CSV files.
- Lists and fields must be defined in creation order; lookup targets must exist when their fields are created.
- Provisioning and seed-data import are not transactional. Completed changes remain if a later operation fails.
- The `Column Formatting` CSV header is required, but its cell values are unused. Generated formatting is configured through Choice Pillbox Style and Link Label.
