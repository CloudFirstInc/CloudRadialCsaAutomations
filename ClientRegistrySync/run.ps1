param($Timer)
$ErrorActionPreference='Stop'
$drySetting=[Environment]::GetEnvironmentVariable('ClientRegistrySync_DryRun')
if ([string]::IsNullOrWhiteSpace($drySetting)) {$drySetting=[Environment]::GetEnvironmentVariable('SYNC_DRY_RUN')}
$dry=($drySetting -notmatch '^(?i:false|0|no)$')
$metrics=[ordered]@{Scanned=0;Eligible=0;Created=0;Updated=0;Unchanged=0;Skipped=0;Errors=0;DryRun=$dry}
function Get-Setting([string]$Name,[string]$LegacyName,[string]$Default=$null){
 $value=[Environment]::GetEnvironmentVariable($Name)
 if([string]::IsNullOrWhiteSpace($value) -and $LegacyName){$value=[Environment]::GetEnvironmentVariable($LegacyName)}
 if([string]::IsNullOrWhiteSpace($value)){$value=$Default}
 return $value
}
function Require([string]$name,[string]$legacyName=$null){
 $v=Get-Setting $name $legacyName
 if([string]::IsNullOrWhiteSpace($v)){
  if($legacyName){throw "Missing setting $name (legacy alias: $legacyName)"}
  throw "Missing setting $name"
 }
 return $v.Trim()
}
function Api([string]$Method,[string]$Url,[hashtable]$Headers,[object]$Body=$null){
 $params=@{Method=$Method;Uri=$Url;Headers=$Headers;ErrorAction='Stop';TimeoutSec=90}
 if($null -ne $Body){$params.ContentType='application/json';$params.Body=($Body|ConvertTo-Json -Depth 15 -Compress)}
 for($attempt=0;$attempt -lt 5;$attempt++){
  try{
   $response=Invoke-RestMethod @params
   return $response
  }
  catch{
   $status=0;try{$status=[int]$_.Exception.Response.StatusCode}catch{}
   if(($status -notin @(408,429,500,502,503,504)) -or $attempt -eq 4){throw}
   Start-Sleep -Seconds ([Math]::Min(30,[Math]::Pow(2,$attempt+1)))
  }
 }
}
function GraphToken([object]$Connection,[bool]$Diagnostics=$false,[string]$ExpectedClientId='') {
 if($Diagnostics){
  $decoded=Get-PnPAccessToken -ResourceTypeName Graph -Connection $Connection -Decoded -ErrorAction Stop
  $token=[string]$decoded.RawData
  $audiences=@($decoded.Claims|Where-Object Type -eq 'aud'|ForEach-Object Value)
  $roles=@($decoded.Claims|Where-Object Type -eq 'roles'|ForEach-Object Value)
  $clientIds=@($decoded.Claims|Where-Object Type -in @('appid','azp')|ForEach-Object Value)
  $clientMatches=if($clientIds.Count -eq 0){'unknown'}elseif($clientIds -contains $ExpectedClientId){'true'}else{'false'}
  $audienceText=if($audiences.Count){$audiences -join ', '}else{'(none)'}
  $roleText=if($roles.Count){$roles -join ', '}else{'(none)'}
  Write-Host "ClientRegistrySync Graph authentication diagnostics: Audience=$audienceText; Roles=$roleText; ClientIdMatches=$clientMatches"
 }else{
  $token=Get-PnPAccessToken -ResourceTypeName Graph -Connection $Connection -ErrorAction Stop
 }
 if([string]::IsNullOrWhiteSpace([string]$token)){throw 'Certificate authentication returned no Microsoft Graph access token.'}
 return [string]$token
}
function Get-HyperlinkUrl([object]$Value) {
 if($null -eq $Value -or ($Value -is [string] -and [string]::IsNullOrWhiteSpace($Value))){return $null}
 if($Value -isnot [System.Collections.IDictionary] -and $Value -isnot [pscustomobject]){
  throw 'ConnectWiseCompanyURL has an unexpected Graph value; expected a hyperlink object.'
 }
 if($Value.Url -isnot [string]){throw 'ConnectWiseCompanyURL hyperlink object has no string Url.'}
 return $Value.Url
}
function Confirm-Hyperlink([string]$ItemId,[string]$ExpectedUrl,[string]$GraphRoot,[hashtable]$Headers) {
 if([string]::IsNullOrWhiteSpace($ItemId)){throw 'Graph returned no item ID; cannot verify the ConnectWise hyperlink.'}
 $fields=Api 'GET' "$GraphRoot/$ItemId/fields?`$select=ConnectWiseCompanyURL" $Headers
 $actual=Get-HyperlinkUrl $fields.ConnectWiseCompanyURL
 if($actual -cne $ExpectedUrl){throw "ConnectWise hyperlink verification failed for registry item $ItemId."}
}
try{
 $pilotSetting=(Get-Setting 'ClientRegistrySync_CityOfRyeOnly' $null 'true').Trim()
 if($pilotSetting -match '^(?i:true|1|yes)$'){$pilotOnly=$true}
 elseif($pilotSetting -match '^(?i:false|0|no)$'){$pilotOnly=$false}
 else{throw 'ClientRegistrySync_CityOfRyeOnly must be true or false.'}
 if($pilotOnly){Write-Host 'ClientRegistrySync pilot limit: company 20385 only.'}
 else{Write-Host 'ClientRegistrySync pilot limit disabled: all eligible companies may sync.'}
 $cwBase=(Require 'ConnectWisePsa_ApiBaseUrl' 'CW_BASE_URL').TrimEnd('/')
 $cwUri=$null
 if(-not [Uri]::TryCreate($cwBase,[UriKind]::Absolute,[ref]$cwUri) -or $cwUri.Scheme -ne 'https' -or
    -not [string]::IsNullOrWhiteSpace($cwUri.UserInfo) -or -not [string]::IsNullOrWhiteSpace($cwUri.Query) -or
    -not [string]::IsNullOrWhiteSpace($cwUri.Fragment)){
  throw 'ConnectWisePsa_ApiBaseUrl must be a valid HTTPS URL without credentials, query, or fragment.'
 }
 if($cwUri.AbsolutePath.TrimEnd('/') -eq ''){
  $cwBase=$cwBase+'/v4_6_release/apis/3.0'
 }elseif($cwUri.AbsolutePath.TrimEnd('/') -ne '/v4_6_release/apis/3.0'){
  throw 'ConnectWisePsa_ApiBaseUrl must be the HTTPS API host or end in /v4_6_release/apis/3.0.'
 }
 $company=Require 'ConnectWisePsa_ApiCompanyId' 'CW_COMPANY_ID'
 $pub=Require 'ConnectWisePsa_ApiPublicKey' 'CW_PUBLIC_KEY'
 $priv=Require 'ConnectWisePsa_ApiPrivateKey' 'CW_PRIVATE_KEY'
 $client=Require 'ConnectWisePsa_ApiClientId' 'CW_CLIENT_ID'
 $apiVersion=Get-Setting 'ConnectWisePsa_ApiVersion' $null '2022.1'
 $graphBase=(Get-Setting 'ClientRegistrySync_GraphApiBaseUrl' $null 'https://graph.microsoft.com/v1.0').TrimEnd('/')
 $graphUri=$null
 if(-not [Uri]::TryCreate($graphBase,[UriKind]::Absolute,[ref]$graphUri) -or $graphUri.Scheme -ne 'https' -or
    -not [string]::IsNullOrWhiteSpace($graphUri.Query) -or -not [string]::IsNullOrWhiteSpace($graphUri.Fragment)){
  throw 'ClientRegistrySync_GraphApiBaseUrl must be a valid HTTPS URL without query or fragment.'
 }
 $siteId='palaisparc.sharepoint.com,09ea010c-b09f-43bc-9e3d-c639dbb567ff,d0fcfb5e-2b02-4669-b6a9-a48d70096441'
 $listId='aa1a4f9e-0b4d-425a-9b38-bbde809b2a0a'
 $siteUrl='https://palaisparc.sharepoint.com/sites/ClientManagement'
 $typeName=(Get-Setting 'ClientRegistrySync_CompanyType' 'CW_TARGET_TYPE' 'Client - Managed Support').Trim()
 $basic=[Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes("$($company)+$($pub):$priv"))
 $cwHeaders=@{Authorization="Basic $basic";clientId=$client;Accept="application/vnd.connectwise.com+json; version=$apiVersion"}
 $tenantId=Require 'Ms365_TenantId'
 $appId=Require 'Ms365_AuthAppId'
 $certificate=Require 'Ms365_CertBase64'
 $password=Get-Setting 'Ms365_CertPassword' $null
 if([string]::IsNullOrWhiteSpace($password)){throw 'Missing setting Ms365_CertPassword'}
 Import-Module PnP.PowerShell -ErrorAction Stop
 $securePassword=ConvertTo-SecureString -String $password -AsPlainText -Force
 $connection=Connect-PnPOnline -Url $siteUrl -ClientId $appId -Tenant $tenantId -CertificateBase64Encoded $certificate -CertificatePassword $securePassword -ReturnConnection -ErrorAction Stop
 if($null -eq $connection){throw 'Certificate authentication returned no SharePoint connection.'}
 $authDiagnostics=(Get-Setting 'ClientRegistrySync_AuthDiagnostics' $null) -match '^(?i:true|1|yes)$'
 $graphHeaders=@{Authorization="Bearer $(GraphToken $connection $authDiagnostics $appId)";Accept='application/json'}
 $cwRoot="$cwBase/company"
 # Retrieve the type ID by exact name. Never assume a numeric type ID.
 $types=@();$page=1
 do{
  $batch=@(Api 'GET' "$cwRoot/companies/types?orderBy=id asc&page=$page&pageSize=1000" $cwHeaders)
  $types+=@($batch|Where-Object { $null -ne $_.id });$page++
  if($page -gt 100 -and $batch.Count -eq 1000){throw 'Company type pagination exceeded 100 pages; aborting to avoid incomplete sync'}
 }while($batch.Count -eq 1000)
 $matches=@($types|Where-Object {$_.name -eq $typeName})
 if($matches.Count -ne 1){throw "Expected one company type named '$typeName', found $($matches.Count)."}
 $typeId=[int]$matches[0].id
 # Full reconciliation: avoids missing companies when modified-time filters vary by PSA version.
 $companies=@();$page=1
 do{
  $batch=@(Api 'GET' "$cwRoot/companies?orderBy=id asc&page=$page&pageSize=1000" $cwHeaders)
  $companies+=@($batch);$page++
  if($page -gt 100){throw 'Company pagination exceeded 100 pages; aborting to avoid incomplete sync'}
 }while($batch.Count -eq 1000)
 $metrics.Scanned=$companies.Count
 # Read existing SharePoint records once; detect duplicate IDs before writing.
 $graphRoot="$graphBase/sites/$siteId/lists/$listId/items"
 $existing=@{};$next="$graphRoot`?`$expand=fields(`$select=Title,ConnectWiseCompanyID,ClientName,ConnectWiseCompanyIdentifier,ConnectWiseCompanyURL,SyncStatus)&`$top=200"
 while($next){
  $result=Api 'GET' $next $graphHeaders
  foreach($item in @($result.value)){
   $key=[string]$item.fields.ConnectWiseCompanyID
   if(-not $key){continue}
   if($existing.ContainsKey($key)){throw "Duplicate registry key '$key'. Resolve manually before syncing."}
   $existing[$key]=$item
  }
  $next=$result.'@odata.nextLink'
 }
 foreach($c in $companies){
  try{
   $idText=[string]$c.id
   $recId=[long]0
   if($idText -notmatch '^[0-9]+$' -or -not [long]::TryParse($idText,[ref]$recId) -or $recId -le 0){
    throw "Invalid ConnectWise company RecID '$idText'; expected a positive integer."
   }
   if($pilotOnly -and [string]$c.id -ne '20385'){$metrics.Skipped++;continue}
   $status=[string]$c.status.name
   if([string]::IsNullOrWhiteSpace($status)){throw "Missing company status for ID $($c.id); refusing to sync an unclassified company."}
   if($status.Trim() -ine 'Active'){$metrics.Skipped++;continue}
   # Confirm type membership using the per-company association endpoint.
   $associations=@(Api 'GET' "$cwRoot/companies/$($c.id)/typeAssociations?page=1&pageSize=1000" $cwHeaders)
   if(@($associations | Where-Object { ($null -ne $_.type -and $_.type.id -eq $typeId) -or ($null -ne $_.companyType -and $_.companyType.id -eq $typeId) -or ($null -ne $_.typeId -and $_.typeId -eq $typeId) }).Count -eq 0){$metrics.Skipped++;continue}
   $metrics.Eligible++
   $key=[string]$c.id;$name=[string]$c.name;$identifier=[string]$c.identifier
   if(-not $name -or -not $identifier){throw "Missing company name/identifier for ID $key"}
   $companyUrl="https://na.myconnectwise.net/v4_6_release/services/system_io/router/openrecord.rails?locale=en_US&recordType=CompanyFV&recid=$recId&companyName=cloudfirst"
   $desired=@{Title=$name;ConnectWiseCompanyID=$key;ClientName=$name;ConnectWiseCompanyIdentifier=$identifier;ConnectWiseCompanyURL=@{Url=$companyUrl;Description='Open in ConnectWise'}}
   # Do not translate arbitrary ConnectWise status into the registry's lifecycle choice.
   # Existing ClientStatus is preserved for onboarding/offboarding approval.
   if($existing.ContainsKey($key)){
    $item=$existing[$key];$delta=@{}
    foreach($field in @('Title','ClientName','ConnectWiseCompanyIdentifier')){
     if([string]$item.fields.$field -cne [string]$desired[$field]){$delta[$field]=$desired[$field]}
    }
    if((Get-HyperlinkUrl $item.fields.ConnectWiseCompanyURL) -cne $companyUrl){$delta.ConnectWiseCompanyURL=$desired.ConnectWiseCompanyURL}
    if($delta.Count -eq 0){$metrics.Unchanged++;continue}
    if($dry){
     Write-Host "DRYRUN update company $key fields $($delta.Keys -join ',')"
     if($delta.ContainsKey('ConnectWiseCompanyURL')){Write-Host "DRYRUN company $key ConnectWiseCompanyURL=$companyUrl"}
     continue
    }
    $graphHeaders.Authorization="Bearer $(GraphToken $connection)"
    $writeHeaders=@{}+$graphHeaders
    if($delta.ContainsKey('ConnectWiseCompanyURL')){$writeHeaders.Prefer='apiversion=2.1'}
    Api 'PATCH' "$graphRoot/$($item.id)/fields" $writeHeaders $delta | Out-Null
    if($delta.ContainsKey('ConnectWiseCompanyURL')){Confirm-Hyperlink ([string]$item.id) $companyUrl $graphRoot $graphHeaders}
    $metrics.Updated++
   }else{
    if($dry){Write-Host "DRYRUN create company $key ($name) ConnectWiseCompanyURL=$companyUrl";continue}
    # These fields are provisioned on the Client Registry list.
    $desired.SyncStatus='Pending Review'
    $graphHeaders.Authorization="Bearer $(GraphToken $connection)"
    $writeHeaders=@{}+$graphHeaders
    $writeHeaders.Prefer='apiversion=2.1'
    $created=Api 'POST' $graphRoot $writeHeaders @{fields=$desired}
    Confirm-Hyperlink ([string]$created.id) $companyUrl $graphRoot $graphHeaders
    $metrics.Created++
   }
  }catch{$metrics.Errors++;Write-Error "Company $($c.id) sync failed: $($_.Exception.Message)" -ErrorAction Continue}
 }
 if($metrics.Errors -gt 0){throw "$($metrics.Errors) company synchronization failures"}
 Write-Host ("ClientRegistrySync completed: " + ($metrics|ConvertTo-Json -Compress))
}catch{
 Write-Error "ClientRegistrySync failed: $($_.Exception.Message)" -ErrorAction Continue
 throw
}
