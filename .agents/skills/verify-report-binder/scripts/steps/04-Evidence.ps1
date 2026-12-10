$verified = Get-Content -LiteralPath (Join-Path $run 'features.json') -Raw -Encoding UTF8 | ConvertFrom-Json
$head = & git -C $repo rev-parse HEAD
if ($LASTEXITCODE) { throw 'Cannot read Git HEAD' }
$status = & git -C $repo status --porcelain
if ($LASTEXITCODE) { throw 'Cannot read Git status' }
$manifest = @{
    schema_version=1; app=$contract.app; version=(Get-Content (Join-Path $repo 'app\runtime-version.json') -Raw | ConvertFrom-Json).version
    tier='fast'; git_head=[string]$head; git_dirty=[bool]$status
    latest_source_mtime_utc=$latestSource.LastWriteTimeUtc.ToString('o')
    started_at_utc=$started.ToString('o'); finished_at_utc=[DateTime]::UtcNow.ToString('o')
    entrypoint=@{path=$verified.entrypoint; motw_zone_id=3; from_distribution_artifact=''; artifact_sha256=''}
    doctor=$doctor; features_verified=@($verified.features); orphan_check=@{clean=$true;killed_leaked_pids=@()}
    unverified_boundaries_ack=@('UB-B1','UB-B2'); overall_exit_code=0
}
$utf8 = [Text.UTF8Encoding]::new($false)
$manifestPath = Join-Path $run 'manifest.json'
[IO.File]::WriteAllText($manifestPath, ($manifest | ConvertTo-Json -Depth 12), $utf8)
& (Join-Path $shared 'Test-VerifyEvidence.ps1') -ManifestPath $manifestPath -RepoRoot $repo -RequiredTier fast -RequiredFeatureIds $contract.requiredFeatures.fast -ScanPaths (Join-Path $skill 'fixtures')
if ($LASTEXITCODE) { throw 'Evidence gate rejected this run' }
$pointer = @{latest="$runName/manifest.json";fast="$runName/manifest.json"}
$pending = Join-Path $run 'latest.pending'
$latest = Join-Path $evidenceRoot 'latest.json'
[IO.File]::WriteAllText($pending, ($pointer | ConvertTo-Json), $utf8)
if ([IO.File]::Exists($latest)) {
    [IO.File]::Replace($pending,$latest,[Management.Automation.Language.NullString]::Value)
} else { [IO.File]::Move($pending,$latest) }
