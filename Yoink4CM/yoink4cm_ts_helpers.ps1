# Shared helpers for yoink4cm_application_cleanup.ps1 and yoink4cm_package_cleanup.ps1.
# Finds the task sequence steps that install an application or package, and removes them
# so the application or package can be deleted.
#
# Must be dot-sourced while the current location is the Config Mgr site drive.

$script:TSIndex = $null

# Every task sequence change made during this run, for the review list at the end
$script:TSChanges = @()

# Reads every task sequence once, along with its Install Application and Install Package steps.
function Initialize-TSIndex {
	if ($null -ne $script:TSIndex) { return }

	Write-Host "Reading task sequences (one time)..." -ForegroundColor DarkGray
	$script:TSIndex = @()
	foreach ($TS in @(Get-CMTaskSequence -ErrorAction Stop)) {
		$script:TSIndex += Get-TSIndexEntry -TaskSequence $TS
	}
}

function Get-TSIndexEntry {
	param($TaskSequence)

	$Id = $TaskSequence.PackageID
	[PSCustomObject]@{
		Id         = $Id
		Name       = $TaskSequence.Name
		References = @($TaskSequence.References | ForEach-Object { $_.Package })
		AppSteps   = @(Get-CMTSStepInstallApplication -TaskSequenceId $Id -ErrorAction SilentlyContinue)
		PkgSteps   = @(Get-CMTSStepInstallSoftware -TaskSequenceId $Id -ErrorAction SilentlyContinue)
	}
}

# Re-reads one task sequence after it has been changed.
function Update-TSIndex {
	param([string]$TaskSequenceId)

	$TS = Get-CMTaskSequence -TaskSequencePackageId $TaskSequenceId -ErrorAction Stop
	$Entry = Get-TSIndexEntry -TaskSequence $TS
	$script:TSIndex = @($script:TSIndex | Where-Object { $_.Id -ne $TaskSequenceId }) + $Entry
}

function Split-AppList {
	param([string]$ApplicationName)
	return @("$ApplicationName" -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
}

# Lists how task sequences use an application (by ModelName) or a package (by PackageID).
# Each result has an Action:
#   RemoveStep        - the step only installs this item; the step is removed
#   RemoveFromStep    - the step installs several applications; only this one is taken out
#   Manual            - referenced in a way this script won't change (it must be fixed in the console)
function Get-TSUsage {
	param(
		[string]$AppModelName,
		[string]$PackageId
	)

	Initialize-TSIndex
	$Usage = @()

	foreach ($Entry in $script:TSIndex) {
		$Found = $false

		if ($AppModelName) {
			$Steps = @($Entry.AppSteps | Where-Object { (Split-AppList $_.ApplicationName) -contains $AppModelName })
			$AllSteps = $Entry.AppSteps
		} else {
			$Steps = @($Entry.PkgSteps | Where-Object { $_.PackageID -eq $PackageId })
			$AllSteps = $Entry.PkgSteps
		}

		foreach ($Step in $Steps) {
			$Found = $true
			$Base = @{ TaskSequenceId = $Entry.Id; TaskSequenceName = $Entry.Name; StepName = $Step.Name }

			# Steps are changed by name, so a step name shared with an unrelated step isn't safe to touch
			$SameName = @($AllSteps | Where-Object { $_.Name -eq $Step.Name })
			if ($SameName.Count -gt 1) {
				$Usage += [PSCustomObject]($Base + @{ Action = 'Manual'; OtherApps = @(); Reason = "more than one step is named '$($Step.Name)'" })
				continue
			}

			if ($AppModelName) {
				$Others = @(Split-AppList $Step.ApplicationName | Where-Object { $_ -ne $AppModelName })
				if ($Others.Count -gt 0) {
					$Usage += [PSCustomObject]($Base + @{ Action = 'RemoveFromStep'; OtherApps = $Others; Reason = "step also installs $($Others.Count) other application(s)" })
					continue
				}
			}
			$Usage += [PSCustomObject]($Base + @{ Action = 'RemoveStep'; OtherApps = @(); Reason = '' })
		}

		# Referenced by the task sequence, but not through a step this script can change
		# (for example a Run Command Line step, or a step inside a disabled/unsupported action)
		if (-not $Found) {
			$Key = if ($AppModelName) { $AppModelName } else { $PackageId }
			if ($Entry.References | Where-Object { $_ -eq $Key -or $_ -like "$Key/*" }) {
				$Usage += [PSCustomObject]@{ TaskSequenceId = $Entry.Id; TaskSequenceName = $Entry.Name; StepName = '(a step type this script does not change)'; OtherApps = @(); Action = 'Manual'; Reason = 'for example a Run Command Line step' }
			}
		}
	}

	return ,$Usage
}

function Write-TSUsage {
	param($Usage)

	foreach ($U in $Usage) {
		switch ($U.Action) {
			'RemoveStep'     { $What = "step '$($U.StepName)' will be removed" }
			'RemoveFromStep' { $What = "will be taken out of step '$($U.StepName)' ($($U.Reason))" }
			default          { $What = "step '$($U.StepName)' must be changed in the console ($($U.Reason))" }
		}
		Write-Host "    - $($U.TaskSequenceName) ($($U.TaskSequenceId)): $What" -ForegroundColor Magenta
	}
}

# Applies the RemoveStep / RemoveFromStep changes. Throws on the first failure.
# Returns the number of steps changed.
function Remove-TSUsage {
	param(
		$Usage,
		[string]$AppModelName,
		[string]$ItemName
	)

	$Changed = 0
	foreach ($U in @($Usage | Where-Object { $_.Action -ne 'Manual' })) {
		if ($U.Action -eq 'RemoveFromStep') {
			$Change = "'$ItemName' was taken out of step '$($U.StepName)'"
			Write-Host "  - Taking it out of step '$($U.StepName)' in '$($U.TaskSequenceName)'"
			$RemainingApps = @()
			foreach ($ModelName in $U.OtherApps) {
				$OtherApp = Get-CMApplication -ModelName $ModelName -ErrorAction Stop
				if (-not $OtherApp) { throw "Could not find application '$ModelName' that is also in step '$($U.StepName)'." }
				$RemainingApps += $OtherApp
			}
			Set-CMTSStepInstallApplication -TaskSequenceId $U.TaskSequenceId -StepName $U.StepName -Application $RemainingApps -ErrorAction Stop
		} elseif ($AppModelName) {
			$Change = "step '$($U.StepName)' (installed '$ItemName') was removed"
			Write-Host "  - Removing step '$($U.StepName)' from '$($U.TaskSequenceName)'"
			Remove-CMTSStepInstallApplication -TaskSequenceId $U.TaskSequenceId -StepName $U.StepName -Force -ErrorAction Stop
		} else {
			$Change = "step '$($U.StepName)' (installed '$ItemName') was removed"
			Write-Host "  - Removing step '$($U.StepName)' from '$($U.TaskSequenceName)'"
			Remove-CMTSStepInstallSoftware -TaskSequenceId $U.TaskSequenceId -StepName $U.StepName -Force -ErrorAction Stop
		}
		$Changed++
		$script:TSChanges += [PSCustomObject]@{
			TaskSequenceId   = $U.TaskSequenceId
			TaskSequenceName = $U.TaskSequenceName
			Change           = $Change
		}
		Update-TSIndex -TaskSequenceId $U.TaskSequenceId
	}
	return $Changed
}

# Re-reads an application or package just before it is deleted. Remove-CMApplication refuses
# based on the deployment and task sequence counts stored on the object it is given, so the
# copy read when the script started is out of date once deployments or steps are removed.
function Get-YoinkCurrentApp {
	param($App)

	$Current = Get-CMApplication -ModelName $App.ModelName -ErrorAction Stop
	if (-not $Current) { throw "Application '$($App.LocalizedDisplayName)' could not be found (was it already deleted?)." }
	return $Current
}

function Get-YoinkCurrentPackage {
	param($Package)

	$Current = Get-CMPackage -Id $Package.PackageID -ErrorAction Stop
	if (-not $Current) { throw "Package '$($Package.Name)' could not be found (was it already deleted?)." }
	return $Current
}

# Lists the task sequences changed during this run, so the administrator can review them.
function Write-TSChangeReport {
	param([string]$ItemType)

	if ($script:TSChanges.Count -eq 0) { return }

	$Groups = @($script:TSChanges | Group-Object TaskSequenceId)
	Write-Host "`n--- Task Sequences to Review ---" -ForegroundColor Yellow
	Write-Host "To delete old $ItemType, $($script:TSChanges.Count) step(s) were changed in $($Groups.Count) task sequence(s)."
	Write-Host "Please review these task sequences in the console before they are next used:"
	foreach ($Group in $Groups) {
		Write-Host "`n  $($Group.Group[0].TaskSequenceName) ($($Group.Name))" -ForegroundColor Cyan
		foreach ($C in $Group.Group) {
			Write-Host "    - $($C.Change)"
		}
	}
}

# Waits up to $TimeoutSeconds for a lookup to return nothing (the site can take a moment to
# catch up after deployments are removed). Returns what is still left.
function Wait-UntilGone {
	param(
		[scriptblock]$Lookup,
		[int]$TimeoutSeconds = 30
	)

	$Deadline = (Get-Date).AddSeconds($TimeoutSeconds)
	while ($true) {
		$Left = @(& $Lookup)
		if ($Left.Count -eq 0 -or (Get-Date) -ge $Deadline) { return ,$Left }
		Start-Sleep -Seconds 5
	}
}
