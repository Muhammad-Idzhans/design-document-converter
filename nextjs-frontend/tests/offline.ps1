# Runs before every PowerShell script a test starts. Only the modules that ship with PowerShell and the test's own stand-in
# folder can be loaded, whatever the script does to PSModulePath later: anything else ends the process at once, without a
# result. Web requests go to a closed local port. Not covered: a script that opens its own socket, runspace or process
# through .NET. offline.test.mjs checks that no worker script does.
param([string]$Target)
$offlineStop = {
    param($reason)
    [Console]::Error.WriteLine('Tests are offline: ' + $reason + '.')
    [Environment]::Exit(97)
}
$offlineShipped = [IO.Path]::Combine($PSHOME, 'Modules')
# offline.mjs has checked this folder: inside the temporary folder and without compiled files.
$offlineStandIns = $env:OFFLINE_TEST_MODULES
$offlinePath = $offlineShipped + $(if ($offlineStandIns) { [IO.Path]::PathSeparator + $offlineStandIns })
$env:PSModulePath = $offlinePath
$env:HTTP_PROXY = $env:HTTPS_PROXY = $env:ALL_PROXY = 'http://127.0.0.1:9'
$env:NO_PROXY = $null
$offlineProxy = New-Object System.Net.WebProxy('http://127.0.0.1:9')
[System.Net.WebRequest]::DefaultWebProxy = $offlineProxy
if ($PSVersionTable.PSVersion.Major -ge 7) { [System.Net.Http.HttpClient]::DefaultProxy = $offlineProxy }

# The real commands, held here so that the checks below never look them up again.
$offlineImport = Get-Command -Name Import-Module -CommandType Cmdlet
$offlineList = Get-Command -Name Get-Module -CommandType Cmdlet
$offlineAllowed = {
    param($path)
    $full = [IO.Path]::GetFullPath($path)
    foreach ($root in @($offlineShipped, $offlineStandIns)) {
        if ($root -and $full.StartsWith([IO.Path]::GetFullPath($root).TrimEnd('\', '/') + [IO.Path]::DirectorySeparatorChar,
            [StringComparison]::OrdinalIgnoreCase)) { return $true }
    }
    $false
}.GetNewClosure()
# A module must be loaded already, for example made in memory by the test, or come from an allowed folder.
$offlineCheck = {
    param($bound)
    foreach ($module in @($bound['ModuleInfo'])) {
        if ($null -ne $module -and [IO.File]::Exists($module.Path) -and -not (& $offlineAllowed $module.Path)) { & $offlineStop "the module $($module.Path) was refused" }
    }
    if ($bound['Assembly']) { & $offlineStop 'loading a module from an assembly was refused' }
    foreach ($name in @(@($bound['Name']) + @($bound['FullyQualifiedName'] | ForEach-Object { $_.Name }) | Where-Object { $_ })) {
        if ($name -match '[\\/]') {
            $file = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($name)
            if (-not (& $offlineAllowed $file)) { & $offlineStop "the module $name was refused" }
        } elseif (-not (& $offlineList -Name $name) -and -not (& $offlineList -ListAvailable -Name $name)) { & $offlineStop "there is no stand-in for the module $name" }
    }
}.GetNewClosure()
# Import-Module with every parameter of the real one.
$offlineProxyCommand = [Management.Automation.ProxyCommand]
$offlineChecked = [ScriptBlock]::Create($offlineProxyCommand::GetCmdletBindingAttribute($offlineImport) +
    'param(' + $offlineProxyCommand::GetParamBlock($offlineImport) + ') process { & $offlineCheck $PSBoundParameters; & $offlineImport @PSBoundParameters }')

# Every command passes here before PowerShell looks for it, so a changed PSModulePath is never used, not even to load a
# module automatically.
$ExecutionContext.InvokeCommand.PreCommandLookupAction = {
    param($name, $lookup)
    if ($env:PSModulePath -cne $offlinePath) { $env:PSModulePath = $offlinePath }
}.GetNewClosure()
# And here with what was found. A function of the test itself, such as its own Import-Module, stays as it is.
$ExecutionContext.InvokeCommand.PostCommandLookupAction = {
    param($name, $lookup)
    $found = $lookup.Command
    if ($found -is [Management.Automation.AliasInfo]) { $found = $found.ResolvedCommand }
    if ($found -is [Management.Automation.ApplicationInfo]) { & $offlineStop "starting $($found.Name) was refused" }
    if ($found -isnot [Management.Automation.CmdletInfo]) { return }
    if ($found.Name -eq 'Import-Module') { $lookup.CommandScriptBlock = $offlineChecked }
    elseif ($found.Name -in 'Start-Process', 'Start-Job', 'New-PSSession', 'Enter-PSSession') { & $offlineStop "$($found.Name) was refused" }
}.GetNewClosure()

if ($Target) {
    # "using module" and "#requires -Modules" load before the script's first command.
    $parsed = [Management.Automation.Language.Parser]::ParseFile($Target, [ref]$null, [ref]$null)
    if (@($parsed.UsingStatements | Where-Object { "$($_.UsingStatementKind)" -ne 'Namespace' }).Count -or
        ($parsed.ScriptRequirements -and $parsed.ScriptRequirements.RequiredModules.Count)) { & $offlineStop 'using module and #requires -Modules were refused' }
    & $Target
    exit $LASTEXITCODE
}
