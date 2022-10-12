## Title:   GetOHSUSystemsADGroupMemberInformation
## Version: 1.0
## Date:    08/14/2020
## Author:  Jim Hicks
## Loop through AD users, groups, and contacts and Report member of information to file

$groupMemberOutput = @()

$currentLocation = Get-Location

New-PSDrive -Name OHSUSystems -PSProvider ActiveDirectory -Root "//RootDSE/" -Server OHSUSystems.forest:3268 -GlobalCatalog -Credential $ohsuccCred
Set-Location OHSUSystems:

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

            # add object type and name
            $item = New-Object psobject
            $item | Add-Member -MemberType NoteProperty -Name 'Group Name' -Value $individualGroup.Name
            $item | Add-Member -MemberType NoteProperty -Name 'Member Type' -Value $adObjectProps.ObjectClass
            $item | Add-Member -MemberType NoteProperty -Name 'Member ID' -Value $adObjectProps.Name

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
            $groupMemberOutput += $item

        } #foreach

    } #if

    else {

        $item = New-Object psobject
        $item | Add-Member -MemberType NoteProperty -Name 'Group Name' -Value $individualGroup.Name
        $item | Add-Member -MemberType NoteProperty -Name 'Member Type' -Value 'NONE'
        $item | Add-Member -MemberType NoteProperty -Name 'Member ID' -Value ''
        $item | Add-Member -MemberType NoteProperty -Name 'Member Display Name' -Value ''
        $item | Add-Member -MemberType NoteProperty -Name 'Member DistinguishedName' -Value ''
        $groupMemberOutput += $item

    } #else

} #foreach

Set-Location $currentLocation

$groupMemberOutput | Export-Csv -Path ".\ohsuSystems AD Group Members.csv" -NoTypeInformation
