## Title:   Get-Ohsum01ADUserInfo (02/05/2025 - changed name from GetOHSUm01ADUserInformation)
## Version: 2.0
## Creation Date: 09/01/2020
## Author:  Jim Hicks
## Loop through OSUM01 AD Users and Report information to file
## Modify Date: 02/04/2025 - Added fields, changed order of fields

# $dcServerObj = Get-ADDomainController -Filter {IsGlobalCatalog -eq $true -and IsReadOnly -eq $false} -Server ohsum01.ohsu.edu | Get-Random
# $dcServer = $dcServerObj.Hostname

$usersdata = @()
$ScriptDir = Get-Location

New-PSDrive -Name OHSUM01 -PSProvider ActiveDirectory -Root "//RootDSE/" -Server ohsum01.ohsu.edu:3268 -GlobalCatalog
Set-Location OHSUM01:

$users = Get-ADUser -Filter * -SearchBase "DC=ohsum01,DC=ohsu,DC=edu" -Properties Initials, Department, `
    Title, userAccountControl, mailNickname, EmailAddress, targetAddress, EmployeeID, Office, DisplayName, HomeDirectory, `
    HomeDrive, logonCount, LockedOut, Created, LastLogonDate, AccountExpirationDate, PasswordLastSet, PasswordExpired, `
    PasswordNeverExpires, CannotChangePassword, PasswordNotRequired, CanonicalName, msExchVersion, msExchHomeServerName, `
    extensionAttribute8, extensionAttribute9, proxyAddresses, PrimaryGroup, OfficePhone, Fax, Manager, Company, `
    Description, info


Set-Location -Path $ScriptDir.Path

$exportPath = ".\OHSUM01 AD User Information " + (get-date -format yyyyMMdd) + '.csv'

foreach ($user in $users) {
	
	if ($user.msExchVersion) {
		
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

    if ($user.Manager) {

        [array]$separateManger = ($user.Manager) -split ","
        $managerTemp = $separateManger[0]
        $manager = $managerTemp.Substring(3)

    }
    else {

        $manager = ''

    }

    if ($user.proxyAddresses) {

        $proxyAddresses = $user.proxyAddresses
        [string]$addresses = ''

        foreach ($address in $proxyAddresses) {

            if (($address -notlike "*@ex-smtp.ohsu.edu") -and ($address -notlike "*@exsmtp.ohsu.edu") -and ($address -notlike "*@gwexmigrate.ohsu.edu") -and ($address -notlike "*@voicemail.ohsu.edu")) {
    
                $addresses += $address + "`n"

            }

        }
        $addresses = $addresses.Substring(0, $addresses.Length -2)

    }
    else {

        [string]$addresses = ''

    }

    # collect information

    $userItems = New-Object psobject
    $userItems | Add-Member -MemberType NoteProperty -Name 'UserName'               -Value ($user.Name)
    $userItems | Add-Member -MemberType NoteProperty -Name 'GivenName'              -Value ($user.GivenName)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Init'                   -Value ($user.Initials)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Surname'                -Value ($user.Surname)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Department'             -Value ($user.Department)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Title'                  -Value ($user.Title)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Enabled'                -Value ($user.Enabled)
    $userItems | Add-Member -MemberType NoteProperty -Name 'UserAccountControl'     -Value ($user.userAccountControl)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Alias'                  -Value ($user.mailNickname)
    $userItems | Add-Member -MemberType NoteProperty -Name 'EmailAddress'           -Value ($user.EmailAddress)
    $userItems | Add-Member -MemberType NoteProperty -Name 'EXOTargetAddress'       -Value ($user.targetAddress)
    $userItems | Add-Member -MemberType NoteProperty -Name 'EID'                    -Value ($user.EmployeeID)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Office'                 -Value ($user.Office)
    $userItems | Add-Member -MemberType NoteProperty -Name 'DisplayName'            -Value ($user.DisplayName)
    $userItems | Add-Member -MemberType NoteProperty -Name 'HomeDirectory'          -Value ($user.HomeDirectory)
    $userItems | Add-Member -MemberType NoteProperty -Name 'HomeDrive'              -Value ($user.HomeDrive)
    $userItems | Add-Member -MemberType NoteProperty -Name 'LogonCount'             -Value ($user.LogonCount)
    $userItems | Add-Member -MemberType NoteProperty -Name 'LockedOut'              -Value ($user.LockedOut)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Created'                -Value ($user.Created)
    $userItems | Add-Member -MemberType NoteProperty -Name 'LastLogonDate'          -Value ($user.LastLogonDate)
    $userItems | Add-Member -MemberType NoteProperty -Name 'ExpirationDate'         -Value ($user.AccountExpirationDate)
    $userItems | Add-Member -MemberType NoteProperty -Name 'PasswordLastSet'        -Value ($user.PasswordLastSet)
    $userItems | Add-Member -MemberType NoteProperty -Name 'PasswordExpired'        -Value ($user.PasswordExpired)
    $userItems | Add-Member -MemberType NoteProperty -Name 'PasswordNeverExpires'   -Value ($user.PasswordNeverExpires)
    $userItems | Add-Member -MemberType NoteProperty -Name 'CannotChangePwd'        -Value ($user.CannotChangePassword)
    $userItems | Add-Member -MemberType NoteProperty -Name 'PasswordNotRequired'    -Value ($user.PasswordNotRequired)
    $userItems | Add-Member -MemberType NoteProperty -Name 'SamAccountName'         -Value ($user.SamAccountName)
    $userItems | Add-Member -MemberType NoteProperty -Name 'DistinguishedName'      -Value ($user.DistinguishedName)
    $userItems | Add-Member -MemberType NoteProperty -Name 'UserPrincipalName'      -Value ($user.UserPrincipalName)
    $userItems | Add-Member -MemberType NoteProperty -Name 'CanonicalName'          -Value ($user.CanonicalName)
    $userItems | Add-Member -MemberType NoteProperty -Name 'SID'                    -Value ($user.SID)
    $userItems | Add-Member -MemberType NoteProperty -Name 'GUID'                   -Value ($user.ObjectGUID)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Exchange'               -Value ($exchange)
    $userItems | Add-Member -MemberType NoteProperty -Name 'OnPremExchange'         -Value ($onPremExchange)
    $userItems | Add-Member -MemberType NoteProperty -Name 'ECA8'                   -Value ($user.extensionAttribute8)
    $userItems | Add-Member -MemberType NoteProperty -Name 'ECA9'                   -Value ($user.extensionAttribute9)
    $userItems | Add-Member -MemberType NoteProperty -Name 'ProxyAddresses'      	-Value $addresses
    $userItems | Add-Member -MemberType NoteProperty -Name 'PrimaryGroup'           -Value ($user.PrimaryGroup)
    $userItems | Add-Member -MemberType NoteProperty -Name 'OfficePhone'            -Value ($user.OfficePhone)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Fax'                    -Value ($user.Fax)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Manager'                -Value $manager
    $userItems | Add-Member -MemberType NoteProperty -Name 'Company'                -Value ($user.Company)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Description'            -Value ($user.Description)
    $userItems | Add-Member -MemberType NoteProperty -Name 'Notes'                  -Value ($user.info)


    $usersdata += $userItems

}

$usersdata | Export-Csv -path   $exportPath -NoTypeInformation

Remove-PSDrive -Name OHSUM01
