# Church TV — Exchange Online setup
# Lets the "Church TV Calendar" app read ONE mailbox's calendar and nothing else.
# Run in PowerShell 7 with:  Install-Module ExchangeOnlineManagement  (once)

param(
  [Parameter(Mandatory)] [string] $AppId,        # App registration → Application (client) ID
  [Parameter(Mandatory)] [string] $SpObjectId,   # Enterprise applications → this app → Object ID  (NOT the app registration's object ID)
  [Parameter(Mandatory)] [string] $Mailbox,      # e.g. calendar@parkbaptist.org
  [string] $DisplayName = 'Church TV Calendar',
  [switch] $CategorySetup,        # TEMPORARY: also let the app create Outlook categories on that mailbox
  [switch] $RemoveCategorySetup   # run after setupCategories() has finished: back to read-only
)

Connect-ExchangeOnline

$scopeName = "$DisplayName - mailbox"

if ($RemoveCategorySetup) {
  Get-ManagementRoleAssignment -App $AppId | Where-Object { $_.Role -eq 'Application MailboxSettings.ReadWrite' } | Remove-ManagementRoleAssignment -Confirm:$false
  Write-Host 'Category write access removed. The app is read-only again.'
  return
}

if ($CategorySetup) {
  # Scope already exists from the first run; only add the extra role
  New-ManagementRoleAssignment -App $AppId -Role 'Application MailboxSettings.ReadWrite' -CustomResourceScope $scopeName
  Write-Host 'Added. Wait up to ~30 min, then run setupCategories() in Apps Script.'
  return
}

# 1. Tell Exchange about the app's service principal
New-ServicePrincipal -AppId $AppId -ObjectId $SpObjectId -DisplayName $DisplayName

# 2. A scope that contains only the calendar mailbox
New-ManagementScope -Name $scopeName -RecipientRestrictionFilter "PrimarySmtpAddress -eq '$Mailbox'"

# 3. Read-only calendar access, limited to that scope
New-ManagementRoleAssignment -App $AppId -Role 'Application Calendars.Read' -CustomResourceScope $scopeName

# 4. Check it (can take up to ~30 min, occasionally longer, to take effect)
Test-ServicePrincipalAuthorization -Identity $AppId -Resource $Mailbox

# Optional: give staff Editor rights on the shared calendar
# Add-MailboxFolderPermission -Identity "${Mailbox}:\Calendar" -User someone@parkbaptist.org -AccessRights Editor
