### Export-PhoneContacts.ps1
### Exports Windows phone contacts to a formatted text file

function Export-PhoneContacts {
    param(
        [string]$OutputPath = "$HOME\contacts.txt",
        [string]$ContactsFolder = "$env:USERPROFILE\Contacts",
        [switch]$PassThru
    )

    $contactFiles = @()

    if (Test-Path $ContactsFolder) {
        $contactFiles = Get-ChildItem -Path $ContactsFolder -Filter "*.contact" -Recurse -ErrorAction SilentlyContinue
    }

    if ($contactFiles.Count -eq 0) {
        Write-Warning "No .contact files found in '$ContactsFolder'. Export skipped."
        return
    }

    $lines = [System.Collections.Generic.List[string]]::new()
    $lines.Add("Phone Contacts Export")
    $lines.Add("Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')")
    $lines.Add("=" * 50)
    $lines.Add("")

    $count = 0

    foreach ($file in ($contactFiles | Sort-Object Name)) {
        try {
            [xml]$xml = Get-Content $file.FullName -Encoding UTF8 -ErrorAction Stop

            $nsmgr = New-Object System.Xml.XmlNamespaceManager($xml.NameTable)
            $nsmgr.AddNamespace("c", "http://schemas.microsoft.com/Contact")

            $nameNode  = $xml.SelectSingleNode("//c:FormattedNames/c:FormattedName/c:FormattedString", $nsmgr)
            $phoneNodes = $xml.SelectNodes("//c:Phones/c:Phone", $nsmgr)
            $emailNodes = $xml.SelectNodes("//c:EmailAddresses/c:EmailAddress", $nsmgr)

            $name = if ($nameNode) { $nameNode.InnerText.Trim() } else { [System.IO.Path]::GetFileNameWithoutExtension($file.Name) }

            $lines.Add("Name:  $name")

            foreach ($phone in $phoneNodes) {
                $number    = $phone.SelectSingleNode("c:Number", $nsmgr)?.InnerText.Trim()
                $phoneType = $phone.SelectSingleNode("c:PhoneType", $nsmgr)?.InnerText.Trim()
                if ($number) {
                    $label = if ($phoneType) { $phoneType } else { "Phone" }
                    $lines.Add("$label`:  $number")
                }
            }

            foreach ($email in $emailNodes) {
                $address = $email.SelectSingleNode("c:Address", $nsmgr)?.InnerText.Trim()
                if ($address) {
                    $lines.Add("Email: $address")
                }
            }

            $lines.Add("-" * 30)
            $count++
        } catch {
            Write-Warning "Could not parse '$($file.Name)': $_"
        }
    }

    $lines.Add("")
    $lines.Add("Total contacts exported: $count")

    $lines | Set-Content -Path $OutputPath -Encoding UTF8
    Write-Host "Exported $count contact(s) to '$OutputPath'" -ForegroundColor Green

    if ($PassThru) { Get-Content $OutputPath }
}

Export-PhoneContacts @args
