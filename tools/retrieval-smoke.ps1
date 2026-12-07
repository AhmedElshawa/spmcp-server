<#
.SYNOPSIS
    Retrieval diversity smoke test against the SPMCP.Server /debug/retrieve endpoint.

.DESCRIPTION
    Calls GET /debug/retrieve?q=<Question>&top=<Top> with a bearer token and prints a table of
    distinct files with their best score and passage count, so retrieval diversity (per-file
    chunk cap, distinct-file spread) can be eyeballed without a full MCP client round-trip.

.PARAMETER Question
    The natural-language question to send as the 'q' query parameter.

.PARAMETER Token
    Bearer access token for a user/app with the "McpUser" authorization policy.

.PARAMETER BaseUrl
    Base URL of the running SPMCP.Server instance. Defaults to https://localhost:5001.

.PARAMETER Top
    Number of passages to request (the 'top' query parameter). Defaults to 10.

.EXAMPLE
    .\retrieval-smoke.ps1 -Question "What are the company's AI services?" -Token $token

.EXAMPLE
    .\retrieval-smoke.ps1 -Question "اجازة سنوية" -Token $token -BaseUrl "https://spmcp.internal" -Top 10
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$Question,

    [Parameter(Mandatory = $true)]
    [string]$Token,

    [string]$BaseUrl = "https://localhost:5001",

    [int]$Top = 10
)

$ErrorActionPreference = "Stop"

$uri = "$($BaseUrl.TrimEnd('/'))/debug/retrieve?q=$([uri]::EscapeDataString($Question))&top=$Top"

$headers = @{ Authorization = "Bearer $Token" }

$response = Invoke-RestMethod -Uri $uri -Headers $headers -Method Get

if (-not $response -or $response.Count -eq 0) {
    Write-Host "No results returned for query: $Question"
    return
}

$response |
    Select-Object @{ Name = "File"; Expression = { $_.file } },
                  @{ Name = "Title"; Expression = { $_.title } },
                  @{ Name = "BestScore"; Expression = { [math]::Round([double]$_.bestScore, 3) } },
                  @{ Name = "PassageCount"; Expression = { $_.passageCount } } |
    Format-Table -AutoSize
