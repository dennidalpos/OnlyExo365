# Development workflow

## Pinned baseline

| Component | Repository requirement / source |
| --- | --- |
| Platform | Windows x64; packaging defaults to win-x64 |
| .NET SDK | 10.0.404 exactly; [global.json](../../global.json), roll-forward disabled |
| Target frameworks | .NET 10; Windows target for Shell/Tests |
| Worker PowerShell SDK | 7.6.9; [Worker project](../../src/OnlyExo365.Worker/OnlyExo365.Worker.csproj) |
| Worker cryptography packages | Xml/Pkcs 10.0.14 transitively through PowerShell SDK; Contracts ProtectedData 10.0.14; [audit](../audits/2026-10-27-application-audit.md) |
| External PowerShell | Scripts declare 7.0; Exchange bootstrap and tenant validation require 7.6+ |
| Approved modules | EXO 3.11.1; Graph Authentication, Users, Users.Actions, Identity.DirectoryManagement 2.41.2; [canonical policy](../../src/OnlyExo365.Contracts/Data/PowerShellModuleBootstrapPolicy.json) |
| Installer compiler | Inno Setup 6; shared release CI pins 6.7.1 |

EXO 3.11.1 includes Pkcs 10.0.13 in its netCore folder. EXO 3.10.1 included 10.0.0, affected by [GHSA-846f-f764-76mx](https://github.com/advisories/GHSA-846f-f764-76mx) and [GHSA-2fmv-rv2c-59x7](https://github.com/advisories/GHSA-2fmv-rv2c-59x7). Install the approved module through Tools before connecting. Do not replace DLLs in existing modules.

To verify import and CMS without a tenant, expose the approved module on the process PSModulePath, set ONLYEXO365_TEST_EXO_IMPORT to 1 and run the WorkerCmsUsesPatchedPkcs test. It reports the loaded assembly and checks the bundled version separately. The WPF test host can resolve a different assembly from the standalone Worker.

Keep the installed .NET 10 Desktop Runtime patched independently of the pinned build SDK. NuGet package updates do not update the host runtime or external PowerShell installation. Tests use xUnit 4.0.2 with StaFact 4.0.24, adapter 4.0.1 and `xunit.v3.core.mtp-off`: VSTest and coverage remain enabled; test parallelism is disabled through `ParallelizationAttribute`.

## Local commands

Run from repository root. Restore precedes compile/test when outputs are absent:

```powershell
pwsh ./scripts/agents/doctor.ps1 -CheckPackaging
pwsh ./scripts/bootstrap.ps1 -RuntimeIdentifier win-x64
pwsh ./scripts/build.ps1 -Configuration Debug -RuntimeIdentifier win-x64 -Clean:$false -LockedMode
pwsh ./scripts/start.ps1 -Configuration Debug -RuntimeIdentifier win-x64 -NoBuild
pwsh ./scripts/agents/compile.ps1 -Configuration Debug -RuntimeIdentifier win-x64 -NoBootstrap
pwsh ./scripts/agents/test.ps1 -Configuration Debug -RuntimeIdentifier win-x64 -NoBootstrap -NoBuild -NoRestore
pwsh ./build/assert-architecture-constraints.ps1
pwsh ./build/assert-no-vulnerable-packages.ps1 -SolutionPath OnlyExo365.sln
pwsh ./build/run-secret-scan.ps1 -SourcePath .
```

Local wrappers share a directory under `%LOCALAPPDATA%\OnlyExo365.Build\<host>\OnlyExo365-<checkout hash>\<host runtime>`. Set `ONLYEXO365_OUTPUT_ROOT` to an absolute base outside the checkout to choose another volume. The host, checkout and runtime suffixes also apply to overrides. To find the current paths or run a filtered test:

```powershell
. ./scripts/internal/common.ps1
$repo = (Get-Location).Path
Get-ArtifactsRoot $repo
dotnet test OnlyExo365.sln -c Release --artifacts-path (Get-BuildArtifactsPath $repo) --filter FullyQualifiedName~WorkerSupervisorTests --results-directory (New-ArtifactScratchDirectory $repo 'filtered-tests')
```

Unit test runs each get their own TRX directory. Synthetic fixtures, smoke recovery manifests and scratch are retained for inspection. Use the paths in the report or console to locate a run. Inspect and remove individual retained directories explicitly when they are no longer needed. Signing validation removes its disposable private key. Build and package working outputs have stable names for subsequent steps. Local report defaults keep separate runs. Explicit path parameters take precedence.

Release CI uses `artifacts/` in its workspace so upload and coverage steps find their inputs. Installed product settings, logs, exports and package-manager caches keep their own locations. The architecture gate checks required files and hotspot line limits. The release CI coverage minimum is 20% for its selected Worker/Contracts tests.

## Clean and gate

```powershell
pwsh ./scripts/clean.ps1 -DryRun
pwsh ./scripts/clean.ps1
pwsh ./scripts/gate.ps1 -RuntimeIdentifier win-x64
```

Run cleanup only when that deletion scope is intended; the dry run does not authorize deletion. Clean validates all targets before deletion: `build`, `publish` and `packages`, under the resolved output root, and direct .NET project bin/obj under src/tests. It rejects tracked files, reparse points, external/root/ancestor targets. Reports, coverage, IDE files, unknown directories and default exports/imports survive. Explicit export/import cleanup must stay under the matching artifacts directory. `-All` additionally clears NuGet HTTP cache. Locks and native failures return nonzero; build does not stop operator processes.

Gate runs prerequisite checks, locked restore, Debug compilation/tests, architecture/security and Release packaging. Reproducibility and disposable signing validation require `-RunReproducibility` / `-RunSigningValidation`. Gate does not invoke installer smoke, tenant validation or interactive UI qualification. It checks packaging prerequisites even when packaging is skipped; inspect [gate.ps1](../../scripts/gate.ps1) before choosing flags.

After an approved dependency change, regenerate lockfiles through NuGet:

```powershell
. ./scripts/internal/common.ps1
dotnet restore OnlyExo365.sln --force-evaluate --artifacts-path (Get-BuildArtifactsPath (Get-Location).Path) --runtime win-x64
```

`scripts/Install-InnoSetup.ps1` discovers the compiler; `-Install` requests installation. Packaging/assets, catalog maintenance and environment qualification are documented in [packaging](../releases/packaging.md), [catalog](../licensing/catalog.md) and [qualification](qualification.md).
