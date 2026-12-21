# Park Baptist - room resource mailboxes (Exchange Online)
# Creates a room mailbox for each public room that doesn't have one yet, and puts ALL the
# public rooms (new and existing) in one room list so Outlook's room finder shows them.
# Rooms that already exist are only added to the list; their settings are not touched.
#
# Run in PowerShell 7 (pwsh):   Install-Module ExchangeOnlineManagement -Scope CurrentUser   (once)
# Try it first without changing anything:   ./rooms-setup.ps1 -WhatIf
# Then for real:                            ./rooms-setup.ps1
#
# Room mailboxes are free (no license). Safe to re-run.
# Naming follows what you already have: Display name "Room 101", address room101@parkbaptist.com.

param(
  [string] $Domain   = 'parkbaptist.com',
  [string] $ListName = 'Park Baptist Rooms',
  [switch] $WhatIf
)

Connect-ExchangeOnline

# Name = what shows up as the event location. Id = the part before @ in the address.
# Capacity is left out; add later with:  Set-Mailbox room103 -ResourceCapacity 20
$rooms = @(
  # Main level
  @{ Name = 'Sanctuary';       Id = 'sanctuary' }        # exists
  @{ Name = 'Fellowship Hall'; Id = 'fellowshiphall' }   # exists
  @{ Name = 'Library';         Id = 'library' }
  @{ Name = 'Room 101';        Id = 'room101' }          # exists
  @{ Name = 'Room 103';        Id = 'room103' }
  @{ Name = 'Room 105';        Id = 'room105' }          # exists
  @{ Name = 'Room 106';        Id = 'room106' }
  @{ Name = 'Room 107';        Id = 'room107' }
  @{ Name = 'Room 109';        Id = 'room109' }
  # Upper level
  @{ Name = 'Room 201';        Id = 'room201' }
  @{ Name = 'Room 202';        Id = 'room202' }
  @{ Name = 'Room 204';        Id = 'room204' }
  @{ Name = 'Room 206';        Id = 'room206' }
  @{ Name = 'Room 208';        Id = 'room208' }
  # Lower level
  @{ Name = 'Room LL02';       Id = 'roomll02' }
  @{ Name = 'Room LL03';       Id = 'roomll03' }
  @{ Name = 'Room LL04';       Id = 'roomll04' }
  @{ Name = 'Room LL05';       Id = 'roomll05' }
  @{ Name = 'Bean Redeemed Coffee Shop'; Id = 'coffeeshop' }

)

# 1. The room list (a special distribution group Outlook uses for the room finder)
$listAlias = 'park-baptist-rooms'
if (-not (Get-DistributionGroup -Identity $listAlias -ErrorAction SilentlyContinue)) {
  New-DistributionGroup -Name $ListName -Alias $listAlias -RoomList -WhatIf:$WhatIf | Out-Null
  Write-Host "Created room list: $ListName"
}

# 2. The rooms
foreach ($r in $rooms) {
  $smtp = "$($r.Id)@$Domain"
  $isNew = $false
  if (Get-Mailbox -Identity $smtp -ErrorAction SilentlyContinue) {
    Write-Host "exists:  $($r.Name)  <$smtp>  (left as is)"
  } else {
    New-Mailbox -Room -Name $r.Name -DisplayName $r.Name -Alias $r.Id -PrimarySmtpAddress $smtp -WhatIf:$WhatIf | Out-Null
    Write-Host "created: $($r.Name)  <$smtp>"
    $isNew = $true
  }

  if (-not $WhatIf) {
    if ($isNew) {
      # Accept anything that doesn't overlap another booking; decline double-booking; book up to a year ahead
      Set-CalendarProcessing -Identity $smtp -AutomateProcessing AutoAccept -AllowConflicts $false `
        -BookingWindowInDays 365 -MaximumDurationInMinutes 1440 -DeleteComments $false -DeleteSubject $false -AddOrganizerToSubject $false
    }
    Add-DistributionGroupMember -Identity $listAlias -Member $smtp -ErrorAction SilentlyContinue
  }
}

Write-Host "`nDone. Rooms can take a few minutes to show up in Outlook's room finder."
