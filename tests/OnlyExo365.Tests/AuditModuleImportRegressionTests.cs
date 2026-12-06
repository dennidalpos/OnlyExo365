using OnlyExo365.Contracts;
using OnlyExo365.Worker.PowerShell;

namespace OnlyExo365.Tests;

public sealed class AuditModuleImportRegressionTests
{
    [Fact]
    public async Task WorkerCmsUsesPatchedPkcs()
    {
        using var fixture = new LocalPowerShellFixture();
        // Opt in only on a host with the exact approved module on PSModulePath.
        using var liveEngine = Environment.GetEnvironmentVariable("ONLYEXO365_TEST_EXO_IMPORT") == "1"
            ? new PowerShellEngine() : null;
        var engine = liveEngine ?? fixture.Engine;
        if (liveEngine != null)
        {
            var initialized = await engine.InitializeAsync();
            Assert.True(initialized.IsModuleAvailable, "Approved EXO module could not be imported.");
            var policy = PowerShellModuleBootstrapPolicy.Resolve("ExchangeOnlineManagement")!;
            var imported = await engine.ExecuteAsync($$"""
                $ErrorActionPreference = "Stop"
                $exo = Get-Module ExchangeOnlineManagement
                if ($exo.Version -ne [version]'{{policy.RequiredVersion}}') { throw "Wrong module: $($exo.Path)" }
                $pkcs = [IO.Path]::Combine($exo.ModuleBase, 'netCore', 'System.Security.Cryptography.Pkcs.dll')
                $version = [Diagnostics.FileVersionInfo]::GetVersionInfo($pkcs).ProductVersion.Split('+')[0]
                if ([version]$version -lt [version]'10.0.13') { throw "Outdated EXO Pkcs: $version" }
                Get-Command Connect-ExchangeOnline, Connect-IPPSSession -Module ExchangeOnlineManagement -ErrorAction Stop
                """);
            Assert.True(imported.Success, imported.ErrorMessage);
        }

        var probe = await engine.ExecuteAsync("""
            $ErrorActionPreference = "Stop"
            $content = [System.Security.Cryptography.Pkcs.ContentInfo]::new([byte[]](1,2,3))
            $cms = [System.Security.Cryptography.Pkcs.SignedCms]::new($content)
            $signer = [System.Security.Cryptography.Pkcs.CmsSigner]::new(
                [System.Security.Cryptography.Pkcs.SubjectIdentifierType]::NoSignature)
            $cms.ComputeSignature($signer)
            $cms.Decode($cms.Encode())
            $cms.CheckHash()
            foreach ($assembly in [AppDomain]::CurrentDomain.GetAssemblies()) {
                if ($assembly.GetName().Name -ne 'System.Security.Cryptography.Pkcs') { continue }
                $version = [Diagnostics.FileVersionInfo]::GetVersionInfo($assembly.Location).ProductVersion.Split('+')[0]
                if ([version]$version -lt [version]'10.0.13') { throw "Outdated loaded Pkcs: $version" }
                "$version $([System.Runtime.Loader.AssemblyLoadContext]::GetLoadContext($assembly).Name) $($assembly.Location)"
            }
            """);
        Assert.True(probe.Success, probe.ErrorMessage);
        Assert.NotEmpty(probe.Output);
        foreach (var item in probe.Output)
            TestContext.Current.TestOutputHelper?.WriteLine(item.ToString());
    }

    [Theory]
    [InlineData("Microsoft.Graph", 4)]
    [InlineData("ExchangeOnlineManagement", 1)]
    public async Task Imports_SelectApprovedVersionEvenWhenNewerIsInstalled(string module, int expectedImports)
    {
        using var fixture = new LocalPowerShellFixture();
        var version = PowerShellModuleBootstrapPolicy.Resolve(module)!.RequiredVersion;
        await fixture.DefineCommandsAsync($$"""
            $global:approvedVersion = '{{version}}'
            $global:imports = 0
            function Get-Module {
                [pscustomobject]@{ Version = [version]'9.9.9' }
                [pscustomobject]@{ Version = [version]$global:approvedVersion }
            }
            function Import-Module {
                param($FullyQualifiedName)
                if ($null -eq $FullyQualifiedName -or $FullyQualifiedName.RequiredVersion -ne $global:approvedVersion) { throw 'Approved version not selected' }
                $global:imports++
            }
            """);
        var result = await fixture.Engine.ExecuteAsync(PowerShellModuleBootstrapPolicy.Resolve(module)!.BuildImportScript());
        Assert.True(result.Success, result.ErrorMessage);
        var imports = await fixture.Engine.ExecuteAsync("$global:imports");
        Assert.Equal(expectedImports, Convert.ToInt32(imports.Output.Single().BaseObject));
    }
    [Fact]
    public async Task MissingApprovedModule_FailsBeforeImportingNewerVersion()
    {
        using var fixture = new LocalPowerShellFixture();
        await fixture.DefineCommandsAsync("""
            function Get-Module { [pscustomobject]@{ Version = [version]'9.9.9' } }
            function Import-Module { throw 'Unapproved import attempted' }
            """);
        var result = await fixture.Engine.ExecuteAsync(ExoMailboxLicenseCommands.BuildImportRequiredGraphModulesScript());
        Assert.False(result.Success);
        Assert.Contains("is not installed. Install it from Tools", result.ErrorMessage, StringComparison.Ordinal);
    }
}
