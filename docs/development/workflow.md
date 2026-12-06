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
pwsh ./build/assert-no-vulnerable-packages.ps1 -SolutionPath OnlyExo365.sln -ReportPath artifacts/security/nuget-vulnerabilities.json
pwsh ./build/run-secret-scan.ps1 -SourcePath . -ReportPath artifacts/security/gitleaks.sarif
```

The test runner accepts `-ResultsDirectory`; select focused cases directly through `dotnet test --filter` with `--artifacts-path artifacts/build`, as release CI does. The architecture gate checks required files and hotspot line limits. No dedicated formatter is configured; use `git diff --check` for whitespace. Coverage enforcement is in the shared release CI action, with a 20% Worker/Contracts minimum for its selected backend tests.

The public wrappers use `artifacts/` under the checkout; they do not expose a general output-root override. For an isolated build, invoke `dotnet build OnlyExo365.sln --configuration Release --artifacts-path <output-root> -p:RestoreLockedMode=true` with an approved output location, then launch the Shell executable from that build's `bin/OnlyExo365.Shell/release` directory. Replace `<output-root>` before execution. This is a parameterized example; the repository wrappers still use their own layout. The quick-start build disables their default cleanup with `-Clean:$false`.

## Clean and gate

```powershell
pwsh ./scripts/clean.ps1 -DryRun
pwsh ./scripts/clean.ps1
pwsh ./scripts/gate.ps1 -RuntimeIdentifier win-x64
```

Run cleanup only when that deletion scope is intended; the dry run does not authorize deletion. Clean validates all targets before deletion: `artifacts/build`, `artifacts/publish`, `artifacts/packages`, and direct .NET project bin/obj under src/tests. It rejects tracked files, reparse points, external/root/ancestor targets. Reports, coverage, IDE files, unknown directories and default exports/imports survive. Explicit export/import cleanup must stay under the matching artifacts directory. `-All` additionally clears NuGet HTTP cache. Locks and native failures return nonzero; build does not stop operator processes.

Gate performs clean `-All`, prerequisites, locked restore, Debug compilation/tests, architecture/security and Release packaging. Reproducibility and disposable signing validation require `-RunReproducibility` / `-RunSigningValidation`. Gate does not invoke installer smoke, tenant validation or interactive UI qualification. It checks packaging prerequisites even when packaging is skipped; inspect [gate.ps1](../../scripts/gate.ps1) before choosing flags.

After an approved dependency change, regenerate lockfiles through NuGet:

```powershell
dotnet restore OnlyExo365.sln --force-evaluate --artifacts-path artifacts/build --runtime win-x64
```

`scripts/Install-InnoSetup.ps1` discovers the compiler; `-Install` requests installation. Packaging/assets, catalog maintenance and environment qualification are documented in [packaging](../releases/packaging.md), [catalog](../licensing/catalog.md) and [qualification](qualification.md).
