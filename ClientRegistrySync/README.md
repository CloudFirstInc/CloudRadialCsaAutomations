# Client Registry Sync

Timer-triggered Azure Functions v4 PowerShell function. The timer schedule is configured
in `function.json` and runs every 30 minutes (UTC).

## App settings

Use Azure Function App application settings for production. Do not put credentials in
source control or commit a `local.settings.json` containing secrets.

| Setting | Required | Description |
| --- | --- | --- |
| `AzureWebJobsStorage` | Yes | Secure timer-trigger storage configuration. |
| `FUNCTIONS_WORKER_RUNTIME` | Yes | Set to `powershell`. |
| `FUNCTIONS_EXTENSION_VERSION` | Yes | Set to `~4`. |
| `ConnectWisePsa_ApiBaseUrl` | Yes | HTTPS ConnectWise host or full `/v4_6_release/apis/3.0` API base. Legacy alias: `CW_BASE_URL`. |
| `ConnectWisePsa_ApiCompanyId` | Yes | ConnectWise integrator company. Legacy alias: `CW_COMPANY_ID`. |
| `ConnectWisePsa_ApiPublicKey` | Yes | ConnectWise public key; store as a Key Vault reference. Legacy alias: `CW_PUBLIC_KEY`. |
| `ConnectWisePsa_ApiPrivateKey` | Yes | ConnectWise private key; store as a Key Vault reference. Legacy alias: `CW_PRIVATE_KEY`. |
| `ConnectWisePsa_ApiClientId` | Yes | ConnectWise API client ID. Legacy alias: `CW_CLIENT_ID`. |
| `Ms365_TenantId` | Yes | Microsoft Entra tenant ID. |
| `Ms365_AuthAppId` | Yes | Application (client) ID for certificate authentication. |
| `Ms365_CertBase64` | Yes | Base64-encoded PFX with private key; use a Key Vault reference. |
| `Ms365_CertPassword` | Yes | PFX password; use a Key Vault reference. |
| `ClientRegistrySync_DryRun` | No | Defaults to dry run. Set explicitly to `false` to permit Graph writes. Legacy alias: `SYNC_DRY_RUN`. |
| `ClientRegistrySync_CityOfRyeOnly` | No | Temporary pilot limit; defaults to `true`, restricting sync to ConnectWise company ID `20385` (City of Rye). Set explicitly to `false` only when ready to sync all eligible companies. |
| `ClientRegistrySync_AuthDiagnostics` | No | Temporarily set to `true` to log Graph token audience, application roles, and whether the client ID matches. Defaults to off. |
| `ClientRegistrySync_CompanyType` | No | Exact ConnectWise company type name. Defaults to `Client - Managed Support`. Legacy alias: `CW_TARGET_TYPE`. |
| `ConnectWisePsa_ApiVersion` | No | ConnectWise REST API version used in `Accept`; defaults to `2022.1`. |
| `ClientRegistrySync_GraphApiBaseUrl` | No | Graph API base URL; defaults to `https://graph.microsoft.com/v1.0`. |

The function uses PnP.PowerShell certificate authentication to obtain Microsoft Graph
tokens. The app registration must have the certificate's public key and appropriate
Microsoft Graph application access with admin consent. For least-privilege site-scoped
access, use `Sites.Selected` plus an explicit write grant on the Client Management site.
Alternatively, tenant-wide `Sites.ReadWrite.All` or `Sites.FullControl.All` grants access
without a separate site grant. Access to another site alone does not grant access here.
The Function App must load PnP.PowerShell from its root `requirements.psd1`. The former
managed-identity settings `ClientRegistrySync_GraphResource` and
`ClientRegistrySync_ManagedIdentityClientId` no longer control this function.

The Client Management site ID and Client Registry list ID are hard-coded in `run.ps1`.
`SharePoint_SiteId`, `SharePoint_ClientRegistryListId`, `GRAPH_SITE_ID`, and
`GRAPH_REGISTRY_LIST_ID` do not override this function's target.

## Behavior

- Resolves the company type by exact name, then reconciles all ConnectWise companies and
  confirms membership through each company's type-association endpoint.
- While the default pilot limit is enabled, only City of Rye (company ID `20385`) can be
  created or updated. Other companies, including City of Rye - Police Department, are skipped.
- Syncs only companies whose ConnectWise status name is `Active` (case-insensitive).
  Companies with other statuses are skipped; a missing status fails the invocation.
- Existing SharePoint records for companies that are no longer active remain unchanged.
- Uses the numeric ConnectWise company ID as the SharePoint `ConnectWiseCompanyID` key.
- Rejects missing, nonnumeric, nonpositive, or out-of-range company IDs. For eligible
  companies, maintains `ConnectWiseCompanyURL` using the ConnectWise numeric RecID and
  fixed `companyName=cloudfirst`. A correct URL is not rewritten just to change its
  description.
- Creates records with `SyncStatus=Pending Review`; updates only the company name and
  identifier and ConnectWise hyperlink. It does not overwrite `ClientStatus` or other
  approval-controlled fields.
- Never deletes records or changes agreements, entitlements, owners, or provisioning.
- Dry-run is the safe default. Only an explicit false setting enables create/update calls.
- A full company scan runs every 30 minutes. Confirm the ConnectWise company type and
  association response shape in the target tenant before enabling writes.

Deploy the pilot limit with `ClientRegistrySync_DryRun=true` first and verify the dry-run
output identifies only company `20385`. To perform the pilot, set
`ClientRegistrySync_DryRun=false`; the timer can then create or update that company.
To expand the sync later, explicitly set `ClientRegistrySync_CityOfRyeOnly=false` and
use a dry run before permitting writes. The active-status and company-type checks remain
in effect in both modes.

The Client Registry list must contain `ConnectWiseCompanyID`, `ClientName`,
`ConnectWiseCompanyIdentifier`, `ConnectWiseCompanyURL` (a hyperlink column), and
`SyncStatus` fields. The hyperlink column must already exist; the sync does not create it.

### Hyperlink serialization and verification

Hyperlink writes use Graph list-item operations with a `{Url, Description}` value and
`Prefer: apiversion=2.1`. This is a [community-reported approach](https://learn.microsoft.com/en-us/answers/questions/645640/how-to-update-sharepoint-list-item-hyperlink-colum)
that routes through a beta SharePoint API; it may change and has not been validated
against the live Client Registry. The intended description is `Open in ConnectWise`.
The function reads the field back after creating or updating a hyperlink and fails the
invocation if the URL was not persisted. A failed verification can occur after a write
has already succeeded; inspect the registry before retrying. The URL is verified, but
the displayed description still needs live verification.

Before deploying or enabling writes, test both create and update on a nonproduction
SharePoint list with the same hyperlink field type and Graph permissions. Confirm the
URL, display text, read-back shape, and a second run with no unnecessary update.
The existing pilot and fixed target IDs should not be changed in production merely to
perform this test.

### Local tests

Run the mocked harness from the repository root:

```powershell
pwsh -NoProfile -ExecutionPolicy Bypass -File '.\ClientRegistrySync\Test-Harness.ps1'
```

It does not call ConnectWise or Microsoft Graph. `SYNC_DRY_RUN=true` also enables a dry
run when `ClientRegistrySync_DryRun` is unset; the latter setting takes precedence.

Configure Azure Monitor alerts for failed function invocations. Logs include counts and
record IDs but never API keys or access tokens.
For a 403 investigation, enable `ClientRegistrySync_AuthDiagnostics` and run in dry-run
mode. The diagnostic reports claims from the token used for the initial Graph request,
without logging the token or certificate. Remove the setting or set it to `false` after use.
