## Title:   GetOHSUCCADGroupInfo
## Version: 1.0
## Date:    08/20/2020
## Author:  Jim Hicks
## Loop through AD Groups and Report information to file

$ohsuccCred = Get-Credential -Message "Use ohsucc\xxx-admin"

$groupsdata = @()
$ScriptDir = Get-Location

New-PSDrive -Name OHSUCC -PSProvider ActiveDirectory -Credential $ohsuccCred -Root "//RootDSE/" -Server ohsucc.org:3268 -GlobalCatalog

Set-Location OHSUCC:

$adGroups = Get-ADGroup -filter * -Properties CanonicalName,Created,Description,DisplayName,ManagedBy,SamAccountName,info,mail,Members,MemberOf -Credential $ohsuccCred


foreach ($adGroup in $adGroups) {

    # collect information

    $groupItems = New-Object psobject
    $groupItems | Add-Member -MemberType NoteProperty -Name 'Group Name'           -Value $adGroup.Name
    $groupItems | Add-Member -MemberType NoteProperty -Name 'Description'          -Value $adGroup.Description
    $groupItems | Add-Member -MemberType NoteProperty -Name 'Created'              -Value $adGroup.Created
    $groupItems | Add-Member -MemberType NoteProperty -Name 'Category'             -Value $adGroup.GroupCategory
    $groupItems | Add-Member -MemberType NoteProperty -Name 'Scope'                -Value $adGroup.GroupScope
    $groupItems | Add-Member -MemberType NoteProperty -Name 'Num Of Members'       -Value $adGroup.Members.Count
    $groupItems | Add-Member -MemberType NoteProperty -Name 'Num Member Of'        -Value $adGroup.MemberOf.Count
    $groupItems | Add-Member -MemberType NoteProperty -Name 'Managed By'           -Value $adGroup.ManagedBy
    $groupItems | Add-Member -MemberType NoteProperty -Name 'Email Address'        -Value $adGroup.mail
    $groupItems | Add-Member -MemberType NoteProperty -Name 'Distinguished Name'   -Value $adGroup.DistinguishedName
    $groupItems | Add-Member -MemberType NoteProperty -Name 'SamAccountName'       -Value $adGroup.SamAccountName
    $groupItems | Add-Member -MemberType NoteProperty -Name 'Canonical Name'       -Value $adGroup.CanonicalName
    $groupItems | Add-Member -MemberType NoteProperty -Name 'Info'                 -Value $adGroup.info

    $groupsdata += $groupItems

}

Set-Location $ScriptDir

$groupsdata | Export-Csv -path ".\ohsucc AD Group Information.csv" -NoTypeInformation

# Remove-PSDrive -Name OHSUM01
