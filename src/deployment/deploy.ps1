$siteUrl = "https://sharepoint.contoso.local/sites/SPFX"
Connect-PnPOnline -Url $siteUrl -CurrentCredentials
Add-PnPApplicationCustomizer -Title "Otto" -Scope Site -ClientSideComponentId 'c681308a-bec1-47b7-b785-1b0f94800040'