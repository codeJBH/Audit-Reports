## Title:   GetIHSUCCADUserInfo
## Version: 1.0
## Date:    08/11/2020
## Author:  Jim Hicks
## Loop through AD Users and Report information to file

$ohsuccCred = Get-Credential -Message "Use ohsucc\xxx-admin"

$usersdata = @()
$ScriptDir = Get-Location

New-PSDrive -Name OHSUCC -PSProvider ActiveDirectory -Credential $ohsuccCred -Root "//RootDSE/" -Server ohsucc.org:3268 -GlobalCatalog

Set-Location OHSUCC:

$users = Get-ADUser -Filter * -Credential $ohsuccCred -Properties Initials, Department, Title, AccountExpirationDate, LockedOut, CannotChangePassword, `
    EmailAddress, DisplayName, HomeDirectory, HomeDrive, LastLogonDate, logonCount, PasswordExpired, PasswordLastSet, PasswordNeverExpires, EmployeeID, Manager, Office, Created, `
    PasswordNotRequired, OfficePhone, Company, CanonicalName, Description, info


foreach ($user in $users) {

    # collect information

    $userItems = New-Object psobject
    $userItems | Add-Member -MemberType NoteProperty -Name 'UserName'               -Value $user.Name
    $userItems | Add-Member -MemberType NoteProperty -Name 'GivenName'              -Value $user.GivenName
    $userItems | Add-Member -MemberType NoteProperty -Name 'Surname'                -Value $user.Surname
    $userItems | Add-Member -MemberType NoteProperty -Name 'Enabled'                -Value $user.Enabled
    $userItems | Add-Member -MemberType NoteProperty -Name 'DistinguishedName'      -Value $user.DistinguishedName
    $userItems | Add-Member -MemberType NoteProperty -Name 'EmailAddress'           -Value $user.EmailAddress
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
    # $userItems | Add-Member -MemberType NoteProperty -Name 'HomeMTA'                -Value $user.homeMTA
    # $userItems | Add-Member -MemberType NoteProperty -Name 'HomeMDB'                -Value $user.homeMDB
    # $userItems | Add-Member -MemberType NoteProperty -Name 'Alias'                  -Value $user.mailNickname
    $userItems | Add-Member -MemberType NoteProperty -Name 'UserPrincipalName'      -Value $user.UserPrincipalName
    $userItems | Add-Member -MemberType NoteProperty -Name 'CanonicalName'          -Value $user.CanonicalName
    $userItems | Add-Member -MemberType NoteProperty -Name 'SID'                    -Value $user.SID
    $userItems | Add-Member -MemberType NoteProperty -Name 'Description'            -Value $user.Description
    $userItems | Add-Member -MemberType NoteProperty -Name 'Notes'                  -Value $user.info
    $userItems | Add-Member -MemberType NoteProperty -Name 'Department'             -Value $user.Department
    $userItems | Add-Member -MemberType NoteProperty -Name 'Title'                  -Value $user.Title    
    $userItems | Add-Member -MemberType NoteProperty -Name 'Init'                   -Value $user.Initials
    $userItems | Add-Member -MemberType NoteProperty -Name 'EmpEID'                 -Value $user.EmployeeID
    $userItems | Add-Member -MemberType NoteProperty -Name 'Office'                 -Value $user.Office
    $userItems | Add-Member -MemberType NoteProperty -Name 'OfficePhone'            -Value $user.OfficePhone
    $userItems | Add-Member -MemberType NoteProperty -Name 'Company'                -Value $user.Company
    $userItems | Add-Member -MemberType NoteProperty -Name 'DisplayName'            -Value $user.DisplayName
    $userItems | Add-Member -MemberType NoteProperty -Name 'HomeDirectory'          -Value $user.HomeDirectory
    $userItems | Add-Member -MemberType NoteProperty -Name 'HomeDrive'              -Value $user.HomeDrive
    $userItems | Add-Member -MemberType NoteProperty -Name 'Manager'                -Value $user.Manager

    $usersdata += $userItems

}

Set-Location $ScriptDir

$usersdata | Export-Csv -path ".\ohsuccADUserInformation.csv" -NoTypeInformation

# Remove-PSDrive -Name OHSUM01
