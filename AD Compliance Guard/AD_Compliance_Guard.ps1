#Enter the Active Directory OU to search in the variable
# The owner is read in the same query, rather than looking up each computer again (much faster on large OUs)
$AllComputers = Get-ADComputer -LDAPFilter "(name=*)" -SearchBase "OU=sample,DC=yoink4cm,DC=com" -SearchScope Subtree -Properties NTSecurityDescriptor

$Output = [System.Collections.Generic.List[PSObject]]::new()
# using a generic list is more efficient with big collections of objects ( vs array)

foreach ($Computer in $AllComputers)
    {
     $Owner = $Computer.NTSecurityDescriptor.Owner
     #Building a PSObject with all the properties need
     $obj = [PSCustomObject]@{ComputerName = $Computer.Name
               Owner= $owner
               }
    # Adding $Obj to $Output using the .add method
    $Output.add($Obj)
    }
$Output | export-csv ComputerDomainJoinReport.csv -notypeinformation
