In carrying out a mail merge, it became necessary to create a data source for personal details of addressees. Also, some quick and dirty scripting was also necessary to generate the appropriate salutations for respective individuals being reached.

The PowerShell script ***[contact-details-object.ps1](https://github.com/NarcOfficeAbuja/SOGP/blob/master/BOT/contact-details-object.ps1)*** contains the definition of a function that can be dot-sourced for this purpose. The function, `New-ContactDetailsObject` receives as input the *Title*, *Name*, *Address* and *Location* of an individual. An optional parameter `isFemale` is also provided.

The function returns a `PSCustomObject` with the following keys - `name`, `address`, `location` and `salutation`. These are the fields to be applied in the mail merge.

To create a CSV file, an array of all the `PSCustomObjects` should be created, viz
```
$contactsArray = @()
$contactsArray +=  New-ContactDetailsObject -title "Prof." -name "Maxwell Plum" -address "744, Total Pine Street, New Layout" -location "Abuja" 
$contactsArray +=  New-ContactDetailsObject -title "Mrs" -name "Jenna Cox" -address "6, Fairview Crescent, Victoria Island" -location "Lagos" -isFemale
# ...
# etc.

# Create and inspect CSV file
$csvFile = "./contacts-list.csv"
$contactsArray | Export-Csv -Path $csvFile -NoTypeInformation
Get-Content $csvFile
```

Similarly, files for other data exchange formats can be generated.
```
# JSON
$contactsArray | ConvertTo-Json -Depth 1 | Set-Content -Path "./contacts-list.json"

# XML
$contactsArray | ConvertTo-Xml -Depth 1 -As String -NoTypeInformation | Set-Content -Path "./contacts-list.xml"
```