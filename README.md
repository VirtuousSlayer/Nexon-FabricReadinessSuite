# IL-FabricReadinessToolkit Enterprise v2.2

Purpose-built Power BI Premium P1 to Microsoft Fabric readiness toolkit for Integratedliving and Nexon repeatable assessments.

## Quick run
```powershell
Set-ExecutionPolicy -Scope Process Bypass -Force
.\IL-FabricReadinessToolkit.ps1 -InstallModules -ActivityDays 30 -OnlyDedicatedCapacity
```

## Recommended run for IL before Saturday
```powershell
.\IL-FabricReadinessToolkit.ps1 -InstallModules -ActivityDays 30 -OnlyDedicatedCapacity -CollectActivityLog -CollectGateways
```

## Deep refresh history run
Run outside business hours because it can be slower and may hit dataset-level permission limits:
```powershell
.\IL-FabricReadinessToolkit.ps1 -ActivityDays 30 -OnlyDedicatedCapacity -CollectRefreshDetails
```

## Outputs
- CSV inventory files
- JSON raw/structured exports
- HTML executive summary
- Excel workbook if ImportExcel is installed
- Detailed log file

## v2.2 changes
- Fixes the `Argument types do not match` issue by using strongly typed generic object lists and forcing arrays.
- Uses REST/Admin APIs instead of inconsistent Power BI cmdlets.
- Adds retry/backoff for throttling and transient failures.
- Exports workspace, report, semantic model and permissions data from a single Admin API collection pass.
- Keeps refresh history optional to avoid unnecessary 401/429 noise.

## Notes
The Fabric Capacity Metrics app remains the source for live CU utilisation, throttling and capacity health. This toolkit complements it with inventory, permissions and usage evidence.


## v2.2 changes
- Adds Nexon-style executive readiness dashboard.
- Adds readiness score, migration risk, and F64 recommendation fields.
- Adds top reports, top workspaces, top users and top semantic model analytics from the activity log.
- Adds report migration priority CSV for post-migration validation.
- Adds workspace governance findings for empty workspaces, single-admin workspaces and possible guest entries.
- Adds optional parameters: -CustomerName, -EngineerName, -RecommendedReplacementSku, -ObservedAverageUtilisation, -ObservedPeakUtilisation and -NoThrottlingObserved.

## Recommended IL executive run
```powershell
.\IL-FabricReadinessToolkit.ps1 -ActivityDays 30 -OnlyDedicatedCapacity -CollectActivityLog -CollectGateways -CustomerName "Integratedliving Australia" -EngineerName "Neil Tunnah" -RecommendedReplacementSku F64 -ObservedAverageUtilisation 0.72 -ObservedPeakUtilisation 40.21 -NoThrottlingObserved
```
