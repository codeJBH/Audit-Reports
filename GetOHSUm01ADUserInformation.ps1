## Title:   GetOHSUm01ADUserInfo
## Version: 2.0
## Date:    09/01/2020
## Author:  Jim Hicks
## Loop through OSUM01 AD Users and Report information to file

$dcServerObj = Get-ADDomainController -Filter {IsGlobalCatalog -eq $true -and IsReadOnly -eq $false} -Server ohsum01.ohsu.edu | Get-Random
$dcServer = $dcServerObj.Hostname

$usersdata = @()
$ScriptDir = Get-Location

New-PSDrive -Name OHSUM01 -PSProvider ActiveDirectory -Root "//RootDSE/" -Server ohsum01.ohsu.edu:3268 -GlobalCatalog
Set-Location OHSUM01:

$users = Get-ADUser -Filter * -SearchBase "DC=ohsum01,DC=ohsu,DC=edu" -Server $dcServer -Properties Initials, Department, Title, AccountExpirationDate, LockedOut, CannotChangePassword, `
    EmailAddress, DisplayName, HomeDirectory, HomeDrive, LastLogonDate, logonCount, PasswordExpired, PasswordLastSet, PasswordNeverExpires, EmployeeID, msExchMailboxGuid, `
    msExchHomeServerName, Manager, Office, Created, mailNickname, PasswordNotRequired, OfficePhone, Company, CanonicalName, Description, info

Set-Location -Path $ScriptDir.Path

foreach ($user in $users) {
	
	if ($user.msExchMailboxGuid) {
		
		$Exchange = 'Yes'
		
	}
	else {
		
		$exchange = 'No'
		
	}
	
	if ($user.msExchHomeServerName) {
		
		$onPremExchange = 'Yes'
		
	}
	else {
		
		$onPremExchange = 'No'
		
	}

    # collect information

    $userItems = New-Object psobject
    $userItems | Add-Member -MemberType NoteProperty -Name 'UserName'               -Value $user.Name
    $userItems | Add-Member -MemberType NoteProperty -Name 'GivenName'              -Value $user.GivenName
    $userItems | Add-Member -MemberType NoteProperty -Name 'Init'                   -Value $user.Initials
    $userItems | Add-Member -MemberType NoteProperty -Name 'Surname'                -Value $user.Surname
    $userItems | Add-Member -MemberType NoteProperty -Name 'Department'             -Value $user.Department
    $userItems | Add-Member -MemberType NoteProperty -Name 'Title'                  -Value $user.Title
    $userItems | Add-Member -MemberType NoteProperty -Name 'Enabled'                -Value $user.Enabled
    $userItems | Add-Member -MemberType NoteProperty -Name 'DistinguishedName'      -Value $user.DistinguishedName
    $userItems | Add-Member -MemberType NoteProperty -Name 'EmailAddress'           -Value $user.EmailAddress
    $userItems | Add-Member -MemberType NoteProperty -Name 'EmpEID'                 -Value $user.EmployeeID
    $userItems | Add-Member -MemberType NoteProperty -Name 'Office'                 -Value $user.Office
    $userItems | Add-Member -MemberType NoteProperty -Name 'OfficePhone'            -Value $user.OfficePhone
    $userItems | Add-Member -MemberType NoteProperty -Name 'Company'                -Value $user.Company
    $userItems | Add-Member -MemberType NoteProperty -Name 'DisplayName'            -Value $user.DisplayName
    $userItems | Add-Member -MemberType NoteProperty -Name 'HomeDirectory'          -Value $user.HomeDirectory
    $userItems | Add-Member -MemberType NoteProperty -Name 'HomeDrive'              -Value $user.HomeDrive
    $userItems | Add-Member -MemberType NoteProperty -Name 'LockedOut'              -Value $user.LockedOut
    $userItems | Add-Member -MemberType NoteProperty -Name 'Created'                -Value $user.Created
    $userItems | Add-Member -MemberType NoteProperty -Name 'LastLogonDate'          -Value $user.LastLogonDate
    $userItems | Add-Member -MemberType NoteProperty -Name 'ExpirationDate'         -Value $user.AccountExpirationDate
    $userItems | Add-Member -MemberType NoteProperty -Name 'LogonCount'             -Value $user.LogonCount
    $userItems | Add-Member -MemberType NoteProperty -Name 'PasswordExpired'        -Value $user.PasswordExpired
    $userItems | Add-Member -MemberType NoteProperty -Name 'PasswordLastSet'        -Value $user.PasswordLastSet
    $userItems | Add-Member -MemberType NoteProperty -Name 'PasswordNeverExpires'   -Value $user.PasswordNeverExpires
    $userItems | Add-Member -MemberType NoteProperty -Name 'CannotChangePwd'        -Value $user.CannotChangePassword
    $userItems | Add-Member -MemberType NoteProperty -Name 'PasswordNotRequired'    -Value $user.PasswordNotRequired
    $userItems | Add-Member -MemberType NoteProperty -Name 'SamAccountName'         -Value $user.SamAccountName
    $userItems | Add-Member -MemberType NoteProperty -Name 'Exchange'               -Value $exchange
    $userItems | Add-Member -MemberType NoteProperty -Name 'OnPremExchange'         -Value $onPremExchange
    $userItems | Add-Member -MemberType NoteProperty -Name 'Manager'                -Value $user.Manager
    $userItems | Add-Member -MemberType NoteProperty -Name 'Alias'                  -Value $user.mailNickname
    $userItems | Add-Member -MemberType NoteProperty -Name 'UserPrincipalName'      -Value $user.UserPrincipalName
    $userItems | Add-Member -MemberType NoteProperty -Name 'CanonicalName'          -Value $user.CanonicalName
    $userItems | Add-Member -MemberType NoteProperty -Name 'SID'                    -Value $user.SID
    $userItems | Add-Member -MemberType NoteProperty -Name 'Description'            -Value $user.Description
    $userItems | Add-Member -MemberType NoteProperty -Name 'Notes'                  -Value $user.info
    $usersdata += $userItems

}

$usersdata | Export-Csv -path   ".\OHSUM01 AD User Information.csv" -NoTypeInformation

Remove-PSDrive -Name OHSUM01
