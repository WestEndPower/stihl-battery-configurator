[CmdletBinding()]
param(
    [string]$Repository = 'C:\NMWEPE\GitHub\stihl configurator\stihl-battery-configurator',
    [string]$MarketplaceRepository = 'C:\NMWEPE\GitHub\westendpower-marketplace-public',
    [switch]$RecoverMarketplace,
    [switch]$Preview,
    [switch]$NoPause
)

$ErrorActionPreference = 'Stop'
. (Join-Path $PSScriptRoot 'STIHL-Publish-Common.ps1')

$recoveryCommit = 'a4cb1b6a3e74e7777856110224147423d97ea008'
$recoveryBranch = 'archive/marketplace-before-stihl-recovery-a4cb1b6'

function Invoke-Git([string]$Path, [string[]]$Arguments) {
    & git -C $Path @Arguments
    if ($LASTEXITCODE -ne 0) { throw "Git $($Arguments[0]) failed in $Path." }
}

function Assert-GitRepository([string]$Path) {
    Invoke-Git $Path @('rev-parse', '--show-toplevel') | Out-Null
    Invoke-Git $Path @('symbolic-ref', '--quiet', '--short', 'HEAD') | Out-Null
    foreach ($operation in @('MERGE_HEAD', 'rebase-merge', 'rebase-apply', 'CHERRY_PICK_HEAD', 'REVERT_HEAD')) {
        $operationPath = Invoke-Git $Path @('rev-parse', '--path-format=absolute', '--git-path', $operation)
        if (Test-Path -LiteralPath $operationPath) { throw "Finish the existing Git operation in $Path before publishing." }
    }
}

function Get-MarketplaceUpstream {
    Invoke-Git $MarketplaceRepository @('fetch', 'origin', 'main') | Out-Host
    Invoke-Git $MarketplaceRepository @('rev-parse', 'refs/remotes/origin/main')
}

function Test-MarketplaceRecoverySaved {
    $saved = & git -C $MarketplaceRepository rev-parse --verify --quiet "refs/heads/$recoveryBranch"
    return ($LASTEXITCODE -eq 0 -and $saved -eq $recoveryCommit)
}

function Assert-MarketplaceState([string]$LocalHead, [string]$RemoteHead) {
    $branch = Invoke-Git $MarketplaceRepository @('symbolic-ref', '--short', 'HEAD')
    $upstream = Invoke-Git $MarketplaceRepository @('rev-parse', '--abbrev-ref', '--symbolic-full-name', '@{u}')
    if ($branch -ne 'main' -or $upstream -ne 'origin/main') {
        throw 'Marketplace must be on main and track origin/main.'
    }
    & git -C $MarketplaceRepository merge-base --is-ancestor $LocalHead $RemoteHead
    $ancestorStatus = $LASTEXITCODE
    if ($ancestorStatus -eq 0) { return }
    if ($ancestorStatus -ne 1) { throw 'Could not compare Marketplace main with GitHub.' }
    if ($LocalHead -ne $recoveryCommit -or (-not $RecoverMarketplace -and -not (Test-MarketplaceRecoverySaved))) {
        throw 'Marketplace main contains unpublished commits. Review them before publishing. For the December 14 mixed-brand commit, use -RecoverMarketplace.'
    }
}

function Save-MarketplaceRecovery([string]$LocalHead) {
    & git -C $MarketplaceRepository show-ref --verify --quiet "refs/heads/$recoveryBranch"
    $refStatus = $LASTEXITCODE
    if ($refStatus -eq 1) {
        Invoke-Git $MarketplaceRepository @('branch', $recoveryBranch, $LocalHead) | Out-Host
    } elseif ($refStatus -ne 0) {
        throw 'Could not inspect the Marketplace recovery branch.'
    }
    $saved = Invoke-Git $MarketplaceRepository @('rev-parse', "refs/heads/$recoveryBranch")
    if ($saved -ne $LocalHead) { throw 'The existing Marketplace recovery branch points to a different commit.' }
    Write-Host "Saved the mixed-brand commit locally as $recoveryBranch."
}

function Commit-StagedChanges([string]$Path, [string]$Message) {
    $staged = @(Invoke-Git $Path @('diff', '--cached', '--name-only'))
    if ($staged.Count -gt 0) { Invoke-Git $Path @('commit', '-m', $Message) | Out-Host }
}

function Sync-STIHLUpstream {
    $upstream = Invoke-Git $Repository @('rev-parse', '--abbrev-ref', '--symbolic-full-name', '@{u}')
    if ($upstream -notlike 'origin/*') { throw 'The STIHL configurator must track an origin branch.' }
    Invoke-Git $Repository @('fetch', 'origin') | Out-Host
    & git -C $Repository merge --no-edit $upstream | Out-Host
    if ($LASTEXITCODE -ne 0) {
        $mergePath = Invoke-Git $Repository @('rev-parse', '--path-format=absolute', '--git-path', 'MERGE_HEAD')
        if (Test-Path -LiteralPath $mergePath) { Invoke-Git $Repository @('merge', '--abort') | Out-Host }
        throw 'The STIHL configurator has an upstream conflict. Its local commits are saved.'
    }
    Invoke-Git $Repository @('rev-parse', '@{u}')
}

function Prepare-STIHLRepository {
    $alreadyStaged = @(Invoke-Git $Repository @('diff', '--cached', '--name-only'))
    if ($alreadyStaged.Count -gt 0) { throw 'Review the already staged STIHL configurator changes before using Commit and Push.' }

    $queueScript = Join-Path $Repository 'Build-STIHL-Webstore-Sync-Queue.ps1'
    if (Test-Path -LiteralPath $queueScript) {
        & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $queueScript -Repository $Repository
        if ($LASTEXITCODE -ne 0) { throw 'Webstore sync queue build failed.' }
    }

    $publishPaths = @('data', 'images', 'Commit-Push-STIHL.ps1')
    $publishPaths = @($publishPaths | Where-Object {
        (Test-Path -LiteralPath (Join-Path $Repository $_)) -or
            @(Invoke-Git $Repository @('ls-files', '--', $_)).Count -gt 0
    })
    try {
        Invoke-Git $Repository (@('add', '-A', '--') + $publishPaths) | Out-Host
        Assert-PublicStagedCsv $Repository $MarketplaceRepository
        Commit-StagedChanges $Repository ("Update STIHL configurator " + (Get-Date -Format 'yyyy-MM-dd HH:mm'))
    } catch {
        Invoke-Git $Repository (@('restore', '--staged', '--') + $publishPaths) | Out-Host
        throw
    }
    Sync-STIHLUpstream
}

function Assert-PublicStagedCsv([string]$Checkout, [string]$ParserRoot) {
    $parser = Join-Path $ParserRoot 'scripts\marketplace-sync.cjs'
    Push-Location -LiteralPath $Checkout
    try {
        $check = @'
const {execFileSync} = require("node:child_process");
const {parse, isPrivate} = require(process.argv[2]);
const git = (...args) => execFileSync("git", args, {encoding: "utf8", maxBuffer: 32 * 1024 * 1024});
const files = git("diff", "--cached", "--name-only", "--diff-filter=ACMR", "-z")
  .split("\0").filter(file => /\.csv$/i.test(file));
for (const file of files) {
  if (parse(git("show", ":" + file)).headers.some(isPrivate)) {
    console.error("Protected pricing header in " + file);
    process.exitCode = 1;
  }
}
if (!process.exitCode) console.log("SECURITY PASS: Staged CSVs contain no protected pricing headers.");
'@
        $check | & node.exe - $parser | Out-Host
        if ($LASTEXITCODE -ne 0) { throw 'Protected-pricing check failed.' }
    } finally { Pop-Location }
}

function New-MarketplaceCommit([string]$Worktree) {
    Sync-STIHLMarketplace -Repository $Repository -MarketplaceRepository $Worktree
    $changed = @(
        Invoke-Git $Worktree @('diff', '--name-only', 'HEAD')
        Invoke-Git $Worktree @('ls-files', '--others', '--exclude-standard')
    )
    $unexpected = @($changed | Where-Object {
        $_ -notmatch '^brands/stihl/(data/[^/]+\.csv|images/.+)$' -and
        $_ -notin @('data/marketplace-catalog.json', 'marketplace.html')
    })
    if ($unexpected.Count -gt 0) { throw "STIHL sync touched unexpected Marketplace files: $($unexpected -join ', ')." }
    if ($changed.Count -eq 0) { return }

    Invoke-Git $Worktree @('add', '-A', '--') | Out-Host
    Invoke-Git $Worktree @('diff', '--cached', '--check') | Out-Host
    Assert-PublicStagedCsv $Worktree $Worktree
    Invoke-Git $Worktree @('diff', '--cached', '--stat') | Out-Host
    if (-not $Preview) { Commit-StagedChanges $Worktree 'Update STIHL Marketplace catalog' }
}

function Update-LocalMarketplace([string]$OriginalHead, [string]$PublishedHead) {
    $currentHead = Invoke-Git $MarketplaceRepository @('rev-parse', 'HEAD')
    $trackedEdits = @(Invoke-Git $MarketplaceRepository @('status', '--porcelain', '--untracked-files=no'))
    if ($currentHead -ne $OriginalHead -or $trackedEdits.Count -gt 0) {
        Write-Warning 'Marketplace was published. The local checkout and its edits were left in place.'
        return
    }
    try {
        & git -C $MarketplaceRepository merge-base --is-ancestor $OriginalHead $PublishedHead
        $ancestorStatus = $LASTEXITCODE
        if ($ancestorStatus -eq 0) {
            Invoke-Git $MarketplaceRepository @('merge', '--ff-only', $PublishedHead) | Out-Host
        } elseif ($ancestorStatus -eq 1 -and $OriginalHead -eq $recoveryCommit -and (Test-MarketplaceRecoverySaved)) {
            # The mixed commit is archived. --keep protects untracked files from an overwrite.
            Invoke-Git $MarketplaceRepository @('reset', '--keep', $PublishedHead) | Out-Host
        } else {
            Write-Warning 'Marketplace was published. The local checkout could not be aligned automatically.'
        }
    } catch {
        Write-Warning "Marketplace was published. Local alignment stopped: $($_.Exception.Message)"
    }
}

try {
    $Repository = (Resolve-Path -LiteralPath $Repository).Path
    $MarketplaceRepository = (Resolve-Path -LiteralPath $MarketplaceRepository).Path
    Assert-GitRepository $Repository
    Assert-GitRepository $MarketplaceRepository
    Assert-MarketplaceReady $MarketplaceRepository
    $originalHead = Invoke-Git $MarketplaceRepository @('rev-parse', 'HEAD')
    $remoteHead = Get-MarketplaceUpstream
    Assert-MarketplaceState $originalHead $remoteHead
    if (@(Invoke-Git $MarketplaceRepository @('status', '--porcelain', '--untracked-files=no')).Count -gt 0) {
        Write-Host 'Local Marketplace edits are present. Publishing uses a separate checkout from GitHub main.'
    }

    if (-not $Preview) {
        if ($RecoverMarketplace -and $originalHead -eq $recoveryCommit -and -not (Test-MarketplaceRecoverySaved)) {
            Save-MarketplaceRecovery $originalHead
        }
        $sourceRemoteHead = Prepare-STIHLRepository
        $sourceHead = Invoke-Git $Repository @('rev-parse', 'HEAD')
    }

    $published = $false
    $sourcePushed = $false
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        $worktree = Join-Path ([IO.Path]::GetTempPath()) ("stihl-marketplace-" + [Guid]::NewGuid().ToString('N'))
        Invoke-Git $MarketplaceRepository @('worktree', 'add', '--detach', $worktree, $remoteHead) | Out-Host
        try {
            New-MarketplaceCommit $worktree
            if ($Preview) {
                Write-Host 'PREVIEW PASS: Marketplace catalog built from GitHub main. No commits were pushed.'
                break
            }

            if ((Invoke-Git $Repository @('rev-parse', 'HEAD')) -ne $sourceHead) {
                throw 'The STIHL configurator changed during the Marketplace build. Run Commit and Push again.'
            }
            if (-not $sourcePushed) {
                & git -C $Repository push
                if ($LASTEXITCODE -ne 0) {
                    Invoke-Git $Repository @('fetch', 'origin') | Out-Host
                    if ((Invoke-Git $Repository @('rev-parse', '@{u}')) -eq $sourceRemoteHead) {
                        throw 'STIHL configurator push failed. Check your GitHub sign-in and permissions.'
                    }
                    $sourceRemoteHead = Sync-STIHLUpstream
                    $sourceHead = Invoke-Git $Repository @('rev-parse', 'HEAD')
                    Write-Host 'The STIHL branch advanced. Rebuilding Marketplace from the updated export.' -ForegroundColor Yellow
                    continue
                }
                $sourcePushed = $true
            }

            $publishedHead = Invoke-Git $worktree @('rev-parse', 'HEAD')
            & git -C $worktree push origin 'HEAD:refs/heads/main'
            if ($LASTEXITCODE -eq 0) {
                $published = $true
                break
            }
            $newRemoteHead = Get-MarketplaceUpstream
            if ($newRemoteHead -eq $remoteHead) {
                throw 'Marketplace push failed. Check your GitHub sign-in and permissions.'
            }
            $remoteHead = $newRemoteHead
            Write-Host 'GitHub main advanced. Rebuilding the STIHL update on the newer Marketplace checkout.' -ForegroundColor Yellow
        } finally {
            & git -C $MarketplaceRepository worktree remove --force $worktree
            if ($LASTEXITCODE -ne 0) { Write-Warning "Could not remove temporary worktree: $worktree" }
        }
    }

    if (-not $Preview) {
        if (-not $published) { throw 'GitHub branches kept changing during publish. Run Commit and Push again.' }
        Update-LocalMarketplace $originalHead $publishedHead
        Write-Host "PASS: STIHL and Marketplace published. Marketplace commit $publishedHead."
    }
    if (-not $NoPause) { Read-Host 'Press Enter to close' | Out-Null }
    exit 0
} catch {
    Write-Host "`nFAILED: $($_.Exception.Message)" -ForegroundColor Red
    if (-not $NoPause) { Read-Host 'Press Enter to close' | Out-Null }
    exit 1
}
