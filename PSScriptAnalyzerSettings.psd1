# PSScriptAnalyzer settings for this repository.
# Run: Invoke-ScriptAnalyzer -Path . -Recurse -Settings ./PSScriptAnalyzerSettings.psd1
@{
    Severity     = @('Error', 'Warning', 'Information')
    ExcludeRules = @(
        # Interactive console tool: coloured guidance and sign-in instructions must reach the console even when the
        # output stream is redirected. Every message is also written to the run log.
        'PSAvoidUsingWriteHost',
        # Calls to the script's own small helpers use positional arguments for readability; all public parameters are named.
        'PSAvoidUsingPositionalParameters'
    )
}
