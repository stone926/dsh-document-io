$ErrorActionPreference = 'Stop'
[Console]::InputEncoding = [Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)

function Get-CommentRanges($Tokens) {
    foreach ($token in $Tokens) {
        if ($token.Kind -eq [System.Management.Automation.Language.TokenKind]::Comment) {
            @{ start = $token.Extent.StartOffset; end = $token.Extent.EndOffset }
        }
        if ($token -is [System.Management.Automation.Language.StringExpandableToken]) {
            Get-CommentRanges $token.NestedTokens
        }
    }
}

$files = ConvertFrom-Json ([Console]::In.ReadToEnd())
$results = [Collections.Generic.List[object]]::new()
foreach ($entry in $files) {
    $tokens = $null
    $parseErrors = $null
    $null = [System.Management.Automation.Language.Parser]::ParseInput($entry.source, $entry.file, [ref]$tokens, [ref]$parseErrors)
    if ($parseErrors.Count) { throw ('{0}: {1}' -f $entry.file, $parseErrors[0].Message) }
    $results.Add(@($entry.file, @(Get-CommentRanges $tokens)))
}
ConvertTo-Json -InputObject $results.ToArray() -Depth 5 -Compress
