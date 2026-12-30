#requires -Version 7.2
# Run with: pwsh -NoProfile -File .\ClientRegistrySync\Test-Harness.ps1
$ErrorActionPreference='Stop'
$runPath=Join-Path $PSScriptRoot 'run.ps1'
$expectedGraphRoot='https://graph.mock/v1.0/sites/palaisparc.sharepoint.com,09ea010c-b09f-43bc-9e3d-c639dbb567ff,d0fcfb5e-2b02-4669-b6a9-a48d70096441/lists/aa1a4f9e-0b4d-425a-9b38-bbde809b2a0a/items'
$expectedUrl42='https://na.myconnectwise.net/v4_6_release/services/system_io/router/openrecord.rails?locale=en_US&recordType=CompanyFV&recid=42&companyName=cloudfirst'
$settingNames=@(
 'ConnectWisePsa_ApiBaseUrl','ConnectWisePsa_ApiCompanyId','ConnectWisePsa_ApiPublicKey',
 'ConnectWisePsa_ApiPrivateKey','ConnectWisePsa_ApiClientId','ConnectWisePsa_ApiVersion',
 'CW_BASE_URL','CW_COMPANY_ID','CW_PUBLIC_KEY','CW_PRIVATE_KEY','CW_CLIENT_ID',
 'SharePoint_SiteId','SharePoint_ClientRegistryListId','GRAPH_SITE_ID','GRAPH_REGISTRY_LIST_ID',
 'ClientRegistrySync_DryRun','SYNC_DRY_RUN','ClientRegistrySync_CompanyType','CW_TARGET_TYPE','ClientRegistrySync_AuthDiagnostics','ClientRegistrySync_CityOfRyeOnly',
 'ClientRegistrySync_GraphApiBaseUrl','ClientRegistrySync_GraphResource',
 'ClientRegistrySync_ManagedIdentityClientId','IDENTITY_ENDPOINT','IDENTITY_HEADER',
 'Ms365_TenantId','Ms365_AuthAppId','Ms365_CertBase64','Ms365_CertPassword'
)
$oldSettings=@{}
foreach($name in $settingNames){$oldSettings[$name]=[Environment]::GetEnvironmentVariable($name)}

function Assert-Test([string]$Name,[bool]$Condition){
 if(-not $Condition){throw "FAIL: $Name"}
 Write-Host "PASS: $Name"
}
function Set-TestSetting([string]$Name,[string]$Value){
 [Environment]::SetEnvironmentVariable($Name,$Value)
}
function Reset-TestScenario([string]$Scenario='dry-create'){
 $global:RegistrySyncScenario=$Scenario
 $global:RegistrySyncCalls=[Collections.Generic.List[object]]::new()
 $global:RegistrySyncTokenCalls=0
 $global:RegistrySyncConnected=$false
 $global:RegistrySyncSavedLink=$null
}
function Invoke-RetrySleep { }
function Start-Sleep {param($Seconds)}
function Import-Module {
 [CmdletBinding()]param($Name)
 if($Name -ne 'PnP.PowerShell'){throw "Unexpected module: $Name"}
}
function Connect-PnPOnline {
 [CmdletBinding()]param($Url,$ClientId,$Tenant,$CertificateBase64Encoded,$CertificatePassword,[switch]$ReturnConnection)
 if($Url -ne 'https://palaisparc.sharepoint.com/sites/ClientManagement' -or
    $ClientId -ne 'test-app' -or $Tenant -ne 'test-tenant' -or
    $CertificateBase64Encoded -ne 'test-certificate' -or
    ([System.Net.NetworkCredential]::new('',$CertificatePassword)).Password -cne ' test-password ' -or -not $ReturnConnection){
  throw 'Certificate connection parameters are incorrect'
 }
 if($global:RegistrySyncScenario -eq 'certificate-error'){throw 'Mock certificate authentication failure'}
 $global:RegistrySyncConnected=$true
 return [pscustomobject]@{Id='test-connection'}
}
function Get-PnPAccessToken {
 [CmdletBinding()]param($ResourceTypeName,$Connection,[switch]$Decoded)
 if($ResourceTypeName -ne 'Graph' -or $Connection.Id -ne 'test-connection'){throw 'Incorrect Graph token connection or resource'}
 $global:RegistrySyncTokenCalls++
 if($global:RegistrySyncScenario -eq 'empty-token'){return ''}
 if($global:RegistrySyncScenario -eq 'refresh-error' -and $global:RegistrySyncTokenCalls -gt 1){throw 'Mock token renewal failure'}
 if($Decoded){
  $claims=@(
   [pscustomobject]@{Type='aud';Value='https://graph.microsoft.com'},
   [pscustomobject]@{Type='roles';Value='Sites.ReadWrite.All'},
   [pscustomobject]@{Type='appid';Value='test-app'},
   [pscustomobject]@{Type='unrelated';Value='do-not-log-this-claim'}
  )
  if($global:RegistrySyncScenario -eq 'missing-claims'){$claims=@($claims|Where-Object Type -notin @('roles','appid'))}
  return [pscustomobject]@{RawData='mock-graph-token';Claims=$claims}
 }
 return 'mock-graph-token'
}
function Invoke-RestMethod {
 [CmdletBinding()]param($Method,$Uri,$Headers,$TimeoutSec,$ContentType,$Body)
 $global:RegistrySyncCalls.Add([pscustomobject]@{Method=$Method;Uri=[string]$Uri;Headers=$Headers;Body=$Body})
 if($Uri -like 'https://graph.mock/*' -and $Headers.Authorization -ne 'Bearer mock-graph-token'){throw 'Graph token was not sent'}
 if($Uri -match '^https://cw\.mock/v4_6_release/apis/3\.0/company/companies/types'){
  if($global:RegistrySyncScenario -eq 'pagination'){
   if($Uri -match '[?&]page=1&'){return ,@(1..1000|ForEach-Object {[pscustomobject]@{id=$_+100;name="Other $_"}})}
   return ,@([pscustomobject]@{id=10;name='Client - Managed Support'})
  }
  return ,@([pscustomobject]@{id=5;name='Other'},[pscustomobject]@{id=10;name='Client - Managed Support'})
 }
 if($Uri -match '^https://cw\.mock/v4_6_release/apis/3\.0/company/companies\?'){
  if($global:RegistrySyncScenario -eq 'pagination' -and $Uri -match '[?&]page=1&'){
   return ,@(1..1000|ForEach-Object {[pscustomobject]@{id=$_+100;status=[pscustomobject]@{name='Inactive'}}})
  }
  if($Uri -match '[?&]page=1&' -or $global:RegistrySyncScenario -eq 'pagination'){
   if($global:RegistrySyncScenario -in @('city-pilot','city-inactive','city-wrong-type')){
    $cityStatus=if($global:RegistrySyncScenario -eq 'city-inactive'){'Inactive'}else{'Active'}
    return ,@([pscustomobject]@{id=42;name='Example Client';identifier='example';status=[pscustomobject]@{name='Active'}},
     [pscustomobject]@{id=20385;name='City Of Rye';identifier='rye';status=[pscustomobject]@{name=$cityStatus}})
   }
   $status=switch($global:RegistrySyncScenario){
    'inactive' {'Inactive'}
    'not-approved' {'Not Approved'}
    'missing-status' {$null}
    'blank-status' {'  '}
    'active-variant' {' active '}
    default {'Active'}
   }
   $id=switch($global:RegistrySyncScenario){
    'invalid-zero' {0}
    'invalid-negative' {-1}
    'invalid-string' {'abc'}
    'invalid-missing' {$null}
    'invalid-overflow' {'99999999999999999999999'}
    default {42}
   }
   return ,@([pscustomobject]@{id=$id;name='Example Client';identifier='example';status=[pscustomobject]@{name=$status}},
    [pscustomobject]@{id=43;name='Inactive Client';identifier='inactive';status=[pscustomobject]@{name='Inactive'}})
  }
  return ,@()
 }
 if($Uri -match '^https://cw\.mock/v4_6_release/apis/3\.0/company/companies/(42|20385)/typeAssociations'){
  if($global:RegistrySyncScenario -in @('city-wrong-type','wrong-type')){return ,@([pscustomobject]@{type=[pscustomobject]@{id=5}})}
  return ,@([pscustomobject]@{type=[pscustomobject]@{id=5}},[pscustomobject]@{type=[pscustomobject]@{id=10}})
 }
 if(([string]$Uri).StartsWith("$expectedGraphRoot`?")){
  if($Uri -notlike '*ConnectWiseCompanyURL*'){throw 'Graph query did not select the hyperlink field'}
  if($global:RegistrySyncScenario -eq 'graph-denied'){throw 'Mock Graph 403'}
  if($global:RegistrySyncScenario -eq 'duplicate-registry'){
   return [pscustomobject]@{value=@(
    [pscustomobject]@{id='7';fields=[pscustomobject]@{ConnectWiseCompanyID='42'}},
    [pscustomobject]@{id='8';fields=[pscustomobject]@{ConnectWiseCompanyID='42'}}
   )}
  }
  if($global:RegistrySyncScenario -in @('update','inactive','city-pilot','link-missing','link-correct','link-wrong','link-unexpected','verify-bad-update','dry-link')){
   $name=if($global:RegistrySyncScenario -in @('update','inactive','city-pilot')){'Old Name'}else{'Example Client'}
   $identifier=if($global:RegistrySyncScenario -in @('update','inactive','city-pilot')){'old-id'}else{'example'}
   $link=switch($global:RegistrySyncScenario){
    {$_ -in @('update','link-correct')} {[pscustomobject]@{Url=$expectedUrl42;Description='Existing description'}}
    {$_ -in @('link-wrong','verify-bad-update')} {[pscustomobject]@{Url='https://wrong.example/';Description='Old link'}}
    'link-unexpected' {'https://unexpected.example/'}
    default {$null}
   }
   return [pscustomobject]@{value=@([pscustomobject]@{
    id='7';fields=[pscustomobject]@{
     Title=$name;ConnectWiseCompanyID='42';ClientName=$name;ConnectWiseCompanyIdentifier=$identifier;ConnectWiseCompanyURL=$link
    }
   })}
  }
  return [pscustomobject]@{value=@()}
 }
 if($Uri -eq $expectedGraphRoot -and $Method -eq 'POST'){
  if($Headers.Prefer -ne 'apiversion=2.1'){throw 'Missing Graph hyperlink preference'}
  $global:RegistrySyncPostedFields=$Body|ConvertFrom-Json -AsHashtable
  $global:RegistrySyncSavedLink=$global:RegistrySyncPostedFields.fields.ConnectWiseCompanyURL
  if($global:RegistrySyncScenario -eq 'create-no-id'){return [pscustomobject]@{}}
  return [pscustomobject]@{id='8'}
 }
 if($Uri -eq "$expectedGraphRoot/7/fields" -and $Method -eq 'PATCH'){
  $global:RegistrySyncPatchedFields=$Body|ConvertFrom-Json -AsHashtable
  if($global:RegistrySyncPatchedFields.ContainsKey('ConnectWiseCompanyURL')){
   if($Headers.Prefer -ne 'apiversion=2.1'){throw 'Missing Graph hyperlink preference'}
   $global:RegistrySyncSavedLink=$global:RegistrySyncPatchedFields.ConnectWiseCompanyURL
  }
  return [pscustomobject]@{}
 }
 if($Method -eq 'GET' -and $Uri -in @("$expectedGraphRoot/7/fields?`$select=ConnectWiseCompanyURL","$expectedGraphRoot/8/fields?`$select=ConnectWiseCompanyURL")){
  if($global:RegistrySyncScenario -in @('verify-bad-create','verify-bad-update')){return [pscustomobject]@{ConnectWiseCompanyURL=[pscustomobject]@{Url='https://wrong.example/'}}}
  return [pscustomobject]@{ConnectWiseCompanyURL=$global:RegistrySyncSavedLink}
 }
 throw "Unexpected mocked request: $Method $Uri"
}

try{
 foreach($name in $settingNames){Set-TestSetting $name $null}
 Set-TestSetting 'ConnectWisePsa_ApiBaseUrl' 'https://cw.mock'
 Set-TestSetting 'ConnectWisePsa_ApiCompanyId' 'company'
 Set-TestSetting 'ConnectWisePsa_ApiPublicKey' 'public'
 Set-TestSetting 'ConnectWisePsa_ApiPrivateKey' 'private'
 Set-TestSetting 'ConnectWisePsa_ApiClientId' 'api-client'
 Set-TestSetting 'ConnectWisePsa_ApiVersion' '2025.1'
 Set-TestSetting 'SharePoint_SiteId' 'wrong-site'
 Set-TestSetting 'SharePoint_ClientRegistryListId' 'wrong-list'
 Set-TestSetting 'GRAPH_SITE_ID' 'wrong-legacy-site'
 Set-TestSetting 'GRAPH_REGISTRY_LIST_ID' 'wrong-legacy-list'
 Set-TestSetting 'ClientRegistrySync_DryRun' 'true'
 Set-TestSetting 'ClientRegistrySync_CityOfRyeOnly' 'false'
 Set-TestSetting 'ClientRegistrySync_CompanyType' 'Client - Managed Support'
 Set-TestSetting 'ClientRegistrySync_GraphApiBaseUrl' 'https://graph.mock/v1.0'
 Set-TestSetting 'Ms365_TenantId' 'test-tenant'
 Set-TestSetting 'Ms365_AuthAppId' 'test-app'
 Set-TestSetting 'Ms365_CertBase64' 'test-certificate'
 Set-TestSetting 'Ms365_CertPassword' ' test-password '

 Reset-TestScenario
 & $runPath $null 6>$null
 Assert-Test 'canonical environment names produce a dry run' (@($global:RegistrySyncCalls|Where-Object Method -in @('POST','PATCH')).Count -eq 0)
 $cwRequest=@($global:RegistrySyncCalls|Where-Object Uri -like 'https://cw.mock/*')[0]
 Assert-Test 'ConnectWise API host is normalized and versioned' ($cwRequest.Uri -like 'https://cw.mock/v4_6_release/apis/3.0/company/*')
 Assert-Test 'configured ConnectWise API version is sent' ($cwRequest.Headers.Accept -like '*version=2025.1')
 Assert-Test 'certificate connection obtains a Microsoft Graph token' ($global:RegistrySyncConnected -and $global:RegistrySyncTokenCalls -eq 1 -and @($global:RegistrySyncCalls|Where-Object Uri -like 'https://graph.mock/*').Count -eq 1)

 Set-TestSetting 'ClientRegistrySync_AuthDiagnostics' 'true'
 Reset-TestScenario
 $diagnosticOutput=@(& $runPath $null 6>&1) -join "`n"
 Assert-Test 'opt-in diagnostic reports safe Graph token claims' ($diagnosticOutput -match 'Audience=https://graph\.microsoft\.com; Roles=Sites\.ReadWrite\.All; ClientIdMatches=true')
 Assert-Test 'diagnostic excludes tokens, secrets, and unrelated claims' ($diagnosticOutput -notmatch 'mock-graph-token|test-certificate|test-password|do-not-log-this-claim')
 Assert-Test 'diagnostic uses the decoded token for the Graph request' ($global:RegistrySyncTokenCalls -eq 1 -and @($global:RegistrySyncCalls|Where-Object Uri -like 'https://graph.mock/*').Count -eq 1)
 Reset-TestScenario 'missing-claims'
 $diagnosticOutput=@(& $runPath $null 6>&1) -join "`n"
 Assert-Test 'diagnostic surfaces missing role and client ID claims' ($diagnosticOutput -match 'Roles=\(none\); ClientIdMatches=unknown')
 Reset-TestScenario 'graph-denied'
 $messages=[Collections.Generic.List[string]]::new()
 $failed=$false
 try{& $runPath $null 6>&1 2>$null|ForEach-Object {$messages.Add([string]$_)}}catch{$failed=$true}
 Assert-Test 'diagnostic is logged before a Graph failure' ($failed -and ($messages -join "`n") -match 'Roles=Sites\.ReadWrite\.All; ClientIdMatches=true')
 Set-TestSetting 'ClientRegistrySync_AuthDiagnostics' $null

 Reset-TestScenario
 Set-TestSetting 'ClientRegistrySync_DryRun' 'false'
 & $runPath $null 6>$null
 Assert-Test 'explicit false permits a registry create' ($global:RegistrySyncPostedFields.fields.ConnectWiseCompanyID -eq '42')
 Assert-Test 'create writes only provisioned registry fields' ((@($global:RegistrySyncPostedFields.fields.Keys|Sort-Object) -join ',') -eq 'ClientName,ConnectWiseCompanyID,ConnectWiseCompanyIdentifier,ConnectWiseCompanyURL,SyncStatus,Title')
 Assert-Test 'create sets and verifies the authoritative company hyperlink' ($global:RegistrySyncPostedFields.fields.ConnectWiseCompanyURL.Url -ceq $expectedUrl42 -and $global:RegistrySyncPostedFields.fields.ConnectWiseCompanyURL.Description -ceq 'Open in ConnectWise' -and @($global:RegistrySyncCalls|Where-Object {$_.Method -eq 'GET' -and $_.Uri -like '*/8/fields?*'}).Count -eq 1)
 Assert-Test 'new record remains pending review' ($global:RegistrySyncPostedFields.fields.SyncStatus -eq 'Pending Review')
 Assert-Test 'registry URL uses fixed IDs despite conflicting settings' (@($global:RegistrySyncCalls|Where-Object {$_.Uri -eq $expectedGraphRoot -and $_.Method -eq 'POST'}).Count -eq 1)
 Assert-Test 'Graph token is refreshed before a write' ($global:RegistrySyncTokenCalls -eq 2)

 Set-TestSetting 'ClientRegistrySync_CityOfRyeOnly' $null
 Set-TestSetting 'ClientRegistrySync_DryRun' 'true'
 Reset-TestScenario 'city-pilot'
 $pilotOutput=@(& $runPath $null 6>&1) -join "`n"
 Assert-Test 'pilot dry run previews only City of Rye without writes' ($pilotOutput -match 'DRYRUN create company 20385' -and $pilotOutput -notmatch 'DRYRUN (create|update) company 42' -and @($global:RegistrySyncCalls|Where-Object Method -in @('POST','PATCH')).Count -eq 0)
 Set-TestSetting 'ClientRegistrySync_DryRun' 'false'
 Reset-TestScenario 'city-pilot'
 & $runPath $null 6>$null
 $writes=@($global:RegistrySyncCalls|Where-Object Method -in @('POST','PATCH'))
 $cityFields=($writes[0].Body|ConvertFrom-Json).fields
 Assert-Test 'default pilot creates only City of Rye and leaves other existing companies unchanged' ($writes.Count -eq 1 -and $writes[0].Method -eq 'POST' -and $cityFields.ConnectWiseCompanyID -eq '20385' -and @($global:RegistrySyncCalls|Where-Object Uri -like '*/companies/42/typeAssociations*').Count -eq 0)
 Assert-Test 'City of Rye link uses its numeric RecID and constant companyName' ($cityFields.ConnectWiseCompanyURL.Url -ceq 'https://na.myconnectwise.net/v4_6_release/services/system_io/router/openrecord.rails?locale=en_US&recordType=CompanyFV&recid=20385&companyName=cloudfirst')
 foreach($scenario in @('city-inactive','city-wrong-type')){
  Reset-TestScenario $scenario
  & $runPath $null 6>$null
  Assert-Test "$scenario still fails the eligibility checks" (@($global:RegistrySyncCalls|Where-Object Method -in @('POST','PATCH')).Count -eq 0)
 }
 Set-TestSetting 'ClientRegistrySync_CityOfRyeOnly' 'invalid'
 Reset-TestScenario 'city-pilot'
 $failed=$false
 try{& $runPath $null 6>$null 2>$null}catch{$failed=$true}
 Assert-Test 'invalid pilot setting fails without making API calls' ($failed -and $global:RegistrySyncCalls.Count -eq 0)
 Set-TestSetting 'ClientRegistrySync_CityOfRyeOnly' 'false'

 Reset-TestScenario 'pagination'
 & $runPath $null 6>$null
 Assert-Test 'full company type pages advance to the next page' (@($global:RegistrySyncCalls|Where-Object {$_.Uri -like '*companies/types?*page=2&*'}).Count -eq 1)
 Assert-Test 'full company pages advance to the next page' (@($global:RegistrySyncCalls|Where-Object {$_.Uri -match '/companies\?.*[&]page=2&'}).Count -eq 1)
 Assert-Test 'company and association arrays are enumerated' (@($global:RegistrySyncCalls|Where-Object {$_.Method -eq 'POST' -and $_.Uri -eq $expectedGraphRoot}).Count -eq 1)

 Reset-TestScenario 'update'
 & $runPath $null 6>$null
 Assert-Test 'update changes company name and identifier only' ((@($global:RegistrySyncPatchedFields.Keys|Sort-Object) -join ',') -eq 'ClientName,ConnectWiseCompanyIdentifier,Title')

 foreach($scenario in @('link-missing','link-wrong')){
  Reset-TestScenario $scenario
  & $runPath $null 6>$null
  Assert-Test "$scenario updates and verifies only the hyperlink" ((@($global:RegistrySyncPatchedFields.Keys) -join ',') -eq 'ConnectWiseCompanyURL' -and $global:RegistrySyncPatchedFields.ConnectWiseCompanyURL.Url -ceq $expectedUrl42 -and @($global:RegistrySyncCalls|Where-Object {$_.Method -eq 'GET' -and $_.Uri -like '*/7/fields?*'}).Count -eq 1)
 }
 Reset-TestScenario 'link-correct'
 & $runPath $null 6>$null
 Assert-Test 'correct hyperlink produces no unnecessary update' (@($global:RegistrySyncCalls|Where-Object Method -in @('POST','PATCH')).Count -eq 0)
 foreach($scenario in @('link-unexpected','verify-bad-create','verify-bad-update','create-no-id','duplicate-registry')){
  Reset-TestScenario $scenario
  $failed=$false
  try{& $runPath $null 6>$null 2>$null}catch{$failed=$true}
  Assert-Test "$scenario fails explicitly" ($failed)
  if($scenario -eq 'link-unexpected'){Assert-Test 'unexpected hyperlink shape is not overwritten' (@($global:RegistrySyncCalls|Where-Object Method -in @('POST','PATCH')).Count -eq 0)}
  if($scenario -in @('verify-bad-create','create-no-id')){Assert-Test "$scenario does not repeat the create" (@($global:RegistrySyncCalls|Where-Object Method -eq 'POST').Count -eq 1)}
  if($scenario -eq 'duplicate-registry'){Assert-Test 'duplicate identity keys prevent all writes' (@($global:RegistrySyncCalls|Where-Object Method -in @('POST','PATCH')).Count -eq 0)}
 }
 foreach($scenario in @('invalid-zero','invalid-negative','invalid-string','invalid-missing','invalid-overflow')){
  Reset-TestScenario $scenario
  $failed=$false
  try{& $runPath $null 6>$null 2>$null}catch{$failed=$true}
  Assert-Test "$scenario rejects the company without writing" ($failed -and @($global:RegistrySyncCalls|Where-Object Method -in @('POST','PATCH')).Count -eq 0)
 }
 Reset-TestScenario 'wrong-type'
 & $runPath $null 6>$null
 Assert-Test 'company without the required type is not synchronized' (@($global:RegistrySyncCalls|Where-Object Method -in @('POST','PATCH')).Count -eq 0)
 Set-TestSetting 'ClientRegistrySync_DryRun' $null
 Set-TestSetting 'SYNC_DRY_RUN' 'true'
 Reset-TestScenario 'dry-link'
 $dryOutput=@(& $runPath $null 6>&1) -join "`n"
 Assert-Test 'legacy dry run reports hyperlink updates without writing' ($dryOutput -match 'DRYRUN update company 42 fields .*ConnectWiseCompanyURL' -and $dryOutput.Contains($expectedUrl42) -and @($global:RegistrySyncCalls|Where-Object Method -in @('POST','PATCH')).Count -eq 0)
 Set-TestSetting 'SYNC_DRY_RUN' $null
 Set-TestSetting 'ClientRegistrySync_DryRun' 'false'

 Reset-TestScenario 'active-variant'
 & $runPath $null 6>$null
 Assert-Test 'active status ignores case and surrounding whitespace' (@($global:RegistrySyncCalls|Where-Object { $_.Method -eq 'POST' -and $_.Uri -eq $expectedGraphRoot }).Count -eq 1)

 foreach($scenario in @('inactive','not-approved')){
  Reset-TestScenario $scenario
  & $runPath $null 6>$null
  Assert-Test "$scenario company is not synchronized" (@($global:RegistrySyncCalls|Where-Object { $_.Method -in @('POST','PATCH') -or $_.Uri -like '*typeAssociations*' }).Count -eq 0)
 }
 foreach($scenario in @('missing-status','blank-status')){
  Reset-TestScenario $scenario
  $failed=$false
  try{& $runPath $null 6>$null 2>$null}catch{$failed=$true}
  Assert-Test "$scenario fails without synchronizing the company" ($failed -and @($global:RegistrySyncCalls|Where-Object { $_.Method -in @('POST','PATCH') -or $_.Uri -like '*typeAssociations*' }).Count -eq 0)
 }

 Set-TestSetting 'Ms365_CertBase64' $null
 Reset-TestScenario
 $failed=$false
 try{& $runPath $null 6>$null 2>$null}catch{$failed=$true}
 Assert-Test 'missing certificate fails before connecting or calling APIs' ($failed -and -not $global:RegistrySyncConnected -and $global:RegistrySyncCalls.Count -eq 0)
 Set-TestSetting 'Ms365_CertBase64' 'test-certificate'
 foreach($scenario in @('certificate-error','empty-token','refresh-error')){
  Reset-TestScenario $scenario
  $failed=$false
  try{& $runPath $null 6>$null 2>$null}catch{$failed=$true}
  Assert-Test "$scenario fails without registry writes" ($failed -and @($global:RegistrySyncCalls|Where-Object Method -in @('POST','PATCH')).Count -eq 0)
 }

 foreach($name in @('ConnectWisePsa_ApiBaseUrl','ConnectWisePsa_ApiCompanyId','ConnectWisePsa_ApiPublicKey','ConnectWisePsa_ApiPrivateKey','ConnectWisePsa_ApiClientId','ConnectWisePsa_ApiVersion','SharePoint_SiteId','SharePoint_ClientRegistryListId','ClientRegistrySync_DryRun','ClientRegistrySync_CompanyType','ClientRegistrySync_GraphApiBaseUrl')){
  Set-TestSetting $name $null
 }
 Set-TestSetting 'CW_BASE_URL' 'https://cw.mock/v4_6_release/apis/3.0'
 Set-TestSetting 'CW_COMPANY_ID' 'company'
 Set-TestSetting 'CW_PUBLIC_KEY' 'public'
 Set-TestSetting 'CW_PRIVATE_KEY' 'private'
 Set-TestSetting 'CW_CLIENT_ID' 'api-client'
 Set-TestSetting 'GRAPH_SITE_ID' 'wrong-legacy-site'
 Set-TestSetting 'GRAPH_REGISTRY_LIST_ID' 'wrong-legacy-list'
 Set-TestSetting 'SYNC_DRY_RUN' 'true'
 Set-TestSetting 'CW_TARGET_TYPE' 'Client - Managed Support'
 Set-TestSetting 'ClientRegistrySync_GraphApiBaseUrl' 'https://graph.mock/v1.0'
 Reset-TestScenario
 & $runPath $null 6>$null
 Assert-Test 'legacy README settings remain supported' (@($global:RegistrySyncCalls|Where-Object Method -in @('POST','PATCH')).Count -eq 0)
 $cwCalls=@($global:RegistrySyncCalls|Where-Object Uri -like 'https://cw.mock/*')
 Assert-Test 'full legacy ConnectWise API base is not duplicated' ($cwCalls[0].Uri -like 'https://cw.mock/v4_6_release/apis/3.0/company/*' -and $cwCalls[0].Uri -notlike '*/v4_6_release/apis/3.0/v4_6_release/*')

 Set-TestSetting 'ConnectWisePsa_ApiBaseUrl' 'http://insecure.mock'
 Reset-TestScenario
 $failed=$false
 try{& $runPath $null 6>$null}catch{$failed=$true}
 Assert-Test 'non-HTTPS ConnectWise configuration is rejected' ($failed -and $global:RegistrySyncCalls.Count -eq 0)
}
finally{
 foreach($name in $settingNames){[Environment]::SetEnvironmentVariable($name,$oldSettings[$name])}
 Remove-Variable RegistrySyncScenario -Scope Global -ErrorAction SilentlyContinue
 Remove-Variable RegistrySyncCalls -Scope Global -ErrorAction SilentlyContinue
 Remove-Variable RegistrySyncTokenCalls -Scope Global -ErrorAction SilentlyContinue
 Remove-Variable RegistrySyncConnected -Scope Global -ErrorAction SilentlyContinue
 Remove-Variable RegistrySyncSavedLink -Scope Global -ErrorAction SilentlyContinue
 Remove-Variable RegistrySyncPostedFields -Scope Global -ErrorAction SilentlyContinue
 Remove-Variable RegistrySyncPatchedFields -Scope Global -ErrorAction SilentlyContinue
}
