## Title:   GetOHSUM01ADGroupMemberInformation
## Version: 1.0
## Date:    08/17/2020
## Author:  Jim Hicks
## Loop through AD users, groups, and contacts and Report member of information to file
## 7/21/2023 - Split into 2 reports due to report has now more records than Excel can list.
## 7/10/2026 - Due to the length of time between getting initial group information, member OU may change. Strips member information
##     to account name before finding member information

$groupMemberOutputToL = @()
$groupMemberOutputFromM = @()

$startDate = get-date -Format "yyyyMMdd"

$currentLocation = Get-Location

$startString = 3

New-PSDrive -Name OHSUM01 -PSProvider ActiveDirectory -Root "//RootDSE/" -Server ohsum01.ohsu.edu:3268 -GlobalCatalog
Set-Location OHSUM01:

## get all groups
$adGroups = Get-ADGroup -Filter * -Properties Members

## loop through groups
foreach ($individualGroup in $adGroups) {

    ## check for members
    [array]$individualMembers = $individualMembers
    if ($individualMembers) {

        ## loop through members
        foreach ($groupMember in $individualMembers) {
			
			# get member name
			$startStringLen = $groupMember.IndexOf(",") - 3
			$objectName = $groupMember.Substring($startString,$startStringLen)

            ## find object type
            $adObjectProps = Get-ADObject -Filter {Name -like $objectName}
            [string]$objectClass = $adObjectProps.ObjectClass

            # add object type and name
            $item = New-Object psobject
            $item | Add-Member -MemberType NoteProperty -Name 'Group Name' -Value $individualGroup.Name
            $item | Add-Member -MemberType NoteProperty -Name 'Member Type' -Value $objectClass
            $item | Add-Member -MemberType NoteProperty -Name 'Member ID' -Value $objectName

            ## build information by object type
            
                if ($adObjectProps.ObjectClass -like "group") {

                    # get group information
                    $groupInfo = Get-ADGroup -Filter {Name -like $objectName} -Properties DisplayName

                    $item | Add-Member -MemberType NoteProperty -Name 'Member Display Name' -Value $groupInfo.DisplayName
                    $item | Add-Member -MemberType NoteProperty -Name 'Member DistinguishedName' -Value $groupInfo.DistinguishedName

                } #group
                elseif ($adObjectProps.ObjectClass -like "user") {

                    $userInfo = Get-ADUser -Filter {Name -like $objectName} -Properties DisplayName

                    $item | Add-Member -MemberType NoteProperty -Name 'Member Display Name' -Value $userInfo.DisplayName
                    $item | Add-Member -MemberType NoteProperty -Name 'Member DistinguishedName' -Value $userInfo.DistinguishedName

                } #user
				else {

                    $item | Add-Member -MemberType NoteProperty -Name 'Member Display Name' -Value ''
                    $item | Add-Member -MemberType NoteProperty -Name 'Member DistinguishedName' -Value ''

                } #other




            # add data to array
            if ($objectName -le "l*") {

                $groupMemberOutputToL += $item

            }
            else {

                $groupMemberOutputFromM += $item

            }

        } #foreach

    } #if

    else {

        $item = New-Object psobject
        $item | Add-Member -MemberType NoteProperty -Name 'Group Name' -Value $individualGroup.Name
        $item | Add-Member -MemberType NoteProperty -Name 'Member Type' -Value 'NONE'
        $item | Add-Member -MemberType NoteProperty -Name 'Member ID' -Value ''
        $item | Add-Member -MemberType NoteProperty -Name 'Member Display Name' -Value ''
        $item | Add-Member -MemberType NoteProperty -Name 'Member DistinguishedName' -Value ''
        $groupMemberOutputToL += $item

    } #else

} #foreach

Set-Location $currentLocation

$toFirstPath = ".\ohsum01 AD Group Members Blank-K - " + $startDate + ".csv"
$toLastPath = ".\ohsum01 AD Group Members L-Z - " + $startDate + ".csv"



$groupMemberOutputToL | Export-Csv -Path $toFirstPath -NoTypeInformation
$groupMemberOutputFromM | Export-Csv -Path $toLastPath -NoTypeInformation
