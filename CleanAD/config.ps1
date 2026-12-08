$DaysInactive = 730  #How many days without a logon before a PC is reported/moved? (PCs that never logged on are included once they are this old)
$SearchOU = "OU=SearchOU,OU=Computer-Accounts,DC=yourdomain,DC=com" #which OU would you like to search for unused computers?
$FilteredOU = "OU=FilteredOU,OU=Computer-Accounts,DC=yourdomain,DC=com" #which OU would you like to move unused computers to?