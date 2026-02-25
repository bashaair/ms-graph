# Requires Microsoft Graph PowerShell SDK
# Install-Module Microsoft.Graph -Scope CurrentUser

Import-Module Microsoft.Graph

# ----------------------------
# CONFIG
# ----------------------------
$GroupId = "439413ce-069b-42b6-a41c-64596f418beb"  # <-- put your group Object ID here
$UseTransitiveMembers = $false  # true = includes members of nested groups; false = direct members only
$OutputCsv = Join-Path $PWD "Users_With_Multiple_Intune_ManagedDevices.csv"

# ----------------------------
# AUTH
# ----------------------------
$scopes = @(
  "Group.Read.All",
  "GroupMember.Read.All",
  "User.Read.All",
  "Device.Read.All",
  "Directory.Read.All",
  "DeviceManagementManagedDevices.Read.All"
)
Connect-MgGraph -Scopes $scopes

# ----------------------------
# GET USERS IN GROUP
# ----------------------------
Write-Host "Fetching group members..." -ForegroundColor Cyan

$memberObjects =
if ($UseTransitiveMembers) {
  Get-MgGroupTransitiveMember -GroupId $GroupId -All -Property "id"
} else {
  Get-MgGroupMember -GroupId $GroupId -All -Property "id"
}

# Filter to users only (Graph SDK returns heterogeneous directory objects)
# ODataType often looks like: "#microsoft.graph.user"
$users = $memberObjects | Where-Object { $_.AdditionalProperties.'@odata.type' -eq '#microsoft.graph.user' }

Write-Host "Total user members found: $($users.Count)" -ForegroundColor Cyan

# ----------------------------
# FOR EACH USER: FIND MANAGED DEVICES
# ----------------------------
$results = New-Object System.Collections.Generic.List[object]

$i = 0
foreach ($u in $users) {
  $i++
  $userId = $u.Id

  # Pull minimal user details once
  try {
    $user = Get-MgUser -UserId $userId -Property "id,displayName,userPrincipalName" -ErrorAction Stop
  } catch {
    Write-Warning "Skipping userId $userId (could not read user)."
    continue
  }

  Write-Host ("[{0}/{1}] Checking {2}" -f $i, $users.Count, $user.UserPrincipalName)

  # Query Intune managed devices assigned to this user
  # NOTE: managedDevices.userId is a GUID; filter is safe and fast.
  try {
    $managedDevices = Get-MgDeviceManagementManagedDevice -All `
      -Filter "userId eq '$($user.Id)'" `
      -Property "id,deviceName,operatingSystem,serialNumber,model,manufacturer,lastSyncDateTime,enrolledDateTime"
  } catch {
    Write-Warning "Failed device query for $($user.UserPrincipalName)."
    continue
  }

  if ($managedDevices.Count -gt 1) {
    foreach ($d in $managedDevices) {
      $results.Add([pscustomobject]@{
        UserPrincipalName = $user.UserPrincipalName
        DisplayName       = $user.DisplayName
        DeviceCount       = $managedDevices.Count
        DeviceName        = $d.DeviceName
        OperatingSystem   = $d.OperatingSystem
        SerialNumber      = $d.SerialNumber
        Manufacturer      = $d.Manufacturer
        Model             = $d.Model
        EnrolledDate      = $d.EnrolledDateTime
        LastSync          = $d.LastSyncDateTime
        ManagedDeviceId   = $d.Id
      })
    }
  }
}

# ----------------------------
# OUTPUT
# ----------------------------
if ($results.Count -eq 0) {
  Write-Host "No users found with more than one Intune managed device assigned." -ForegroundColor Yellow
} else {
  # Summary per user
  $summary = $results |
    Group-Object UserPrincipalName |
    ForEach-Object {
      [pscustomobject]@{
        UserPrincipalName = $_.Name
        DisplayName       = ($_.Group | Select-Object -First 1).DisplayName
        DeviceCount       = ($_.Group | Select-Object -First 1).DeviceCount
      }
    } |
    Sort-Object DeviceCount -Descending, UserPrincipalName

  Write-Host "`nUsers with >1 assigned Intune managed device:" -ForegroundColor Green
  $summary | Format-Table -AutoSize

  $results | Export-Csv -NoTypeInformation -Path $OutputCsv
  Write-Host "`nSaved device-level results to: $OutputCsv" -ForegroundColor Green
}
