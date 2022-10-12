## Title:   GetOHSUCCADGroupMemberInformation
## Version: 1.0
## Date:    08/14/2020
## Author:  Jim Hicks
## Loop through AD users, groups, and contacts and Report member of information to file

$groupMemberOutput = @()

$currentLocation = Get-Location
# $searchRoot = "DC=ohsucc,DC=org"
$ohsuccCred = Get-Credential -Message "Use ohsucc -admin account"

New-PSDrive -Name OHSUcc -PSProvider ActiveDirectory -Credential $ohsuccCred -Root "//RootDSE/" -Server ohsucc.org:3268 -GlobalCatalog
Set-Location OHSUcc:

## get all groups
$adGroups = Get-ADGroup -Filter * -Properties Members -Credential $ohsuccCred

## loop through groups
foreach ($individualGroup in $adGroups) {

    # Initialize array
    

    ## check for members
    if ($individualGroup.Members -ne $null) {

        ## loop through members
        foreach ($groupMember in $individualGroup.Members) {

            ## find object type
            $adObjectProps = Get-ADObject -Identity $groupMember -Credential $ohsuccCred

            # add object type and name
            $item = New-Object psobject
            $item | Add-Member -MemberType NoteProperty -Name 'Group Name' -Value $individualGroup.Name
            $item | Add-Member -MemberType NoteProperty -Name 'Member Type' -Value $adObjectProps.ObjectClass
            $item | Add-Member -MemberType NoteProperty -Name 'Member ID' -Value $adObjectProps.Name

            ## build information by object type
            switch ($adObjectProps.ObjectClass) {

                "group" {

                    # get group information
                    $groupInfo = Get-ADGroup -Identity $adObjectProps.DistinguishedName -Properties DisplayName -Credential $ohsuccCred

                    $item | Add-Member -MemberType NoteProperty -Name 'Member Display Name' -Value $groupInfo.DisplayName
                    $item | Add-Member -MemberType NoteProperty -Name 'Member DistinguishedName' -Value $groupInfo.DistinguishedName

                } #group

                "user" {

                    # get user information
                    $userInfo = Get-ADUser -Identity $adObjectProps.DistinguishedName -Properties DisplayName -Credential $ohsuccCred
                    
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

$groupMemberOutput | Export-Csv -Path ".\ohsucc AD Group Members.csv" -NoTypeInformation
