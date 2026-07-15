## Title:   GetOHSUM01ADGroupMemberInformation
## Version: 1.0
## Date:    08/17/2020
## Author:  Jim Hicks
## Loop through AD users, groups, and contacts and Report member of information to file
## 7/21/2023 - Split into 2 reports due to report has now more records than Excel can list.

$groupMemberOutputToL = @()
$groupMemberOutputFromM = @()

$currentLocation = Get-Location

New-PSDrive -Name OHSUM01 -PSProvider ActiveDirectory -Root "//RootDSE/" -Server ohsum01.ohsu.edu:3268 -GlobalCatalog
Set-Location OHSUM01:

## get all groups
$adGroups = Get-ADGroup -Filter * -Properties Members

## loop through groups
foreach ($individualGroup in $adGroups) {

    ## check for members
    if ($individualGroup.Members -ne $null) {

        ## loop through members
        foreach ($groupMember in $individualGroup.Members) {

            ## find object type
            $adObjectProps = Get-ADObject -Identity $groupMember
            $adObjectName = $adObjectProps.Name

            # add object type and name
            $item = New-Object psobject
            $item | Add-Member -MemberType NoteProperty -Name 'Group Name' -Value $individualGroup.Name
            $item | Add-Member -MemberType NoteProperty -Name 'Member Type' -Value $adObjectProps.ObjectClass
            $item | Add-Member -MemberType NoteProperty -Name 'Member ID' -Value $adObjectName

            ## build information by object type
            switch ($adObjectProps.ObjectClass) {

                "group" {

                    # get group information
                    $groupInfo = Get-ADGroup -Identity $adObjectProps.DistinguishedName -Properties DisplayName

                    $item | Add-Member -MemberType NoteProperty -Name 'Member Display Name' -Value $groupInfo.DisplayName
                    $item | Add-Member -MemberType NoteProperty -Name 'Member DistinguishedName' -Value $groupInfo.DistinguishedName

                } #group

                "user" {

                    # get user information
                    $userInfo = Get-ADUser -Identity $adObjectProps.DistinguishedName -Properties DisplayName

                    $item | Add-Member -MemberType NoteProperty -Name 'Member Display Name' -Value $userInfo.DisplayName
                    $item | Add-Member -MemberType NoteProperty -Name 'Member DistinguishedName' -Value $userInfo.DistinguishedName

                } #user

                Default {

                    $item | Add-Member -MemberType NoteProperty -Name 'Member Display Name' -Value ''
                    $item | Add-Member -MemberType NoteProperty -Name 'Member DistinguishedName' -Value ''

                } #Default


            } #switch

            # add data to array
            if ($adObjectName -le "l*") {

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

$groupMemberOutputToL | Export-Csv -Path ".\ohsum01 AD Group Members Blank-K.csv" -NoTypeInformation
$groupMemberOutputFromM | Export-Csv -Path ".\ohsum01 AD Group Members L-Z.csv" -NoTypeInformation
