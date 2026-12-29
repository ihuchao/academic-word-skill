param([string]$Destination = (Join-Path $HOME '.agents/skills/academic-word-skill'))
$ErrorActionPreference='Stop'
if(Test-Path -LiteralPath $Destination){throw "Already installed. Review and back up the existing skill first."}
$root=Split-Path -Parent $PSScriptRoot
$files=@('SKILL.md','agents/openai.yaml','profiles/academic-cn.json','references/workflow.md','scripts/academic.py','scripts/install.ps1','requirements.txt','LICENSE','README.md','README_CN.md')
foreach($file in $files){if(!(Test-Path -LiteralPath (Join-Path $root $file) -PathType Leaf)){throw "Missing $file"}}
New-Item -Type Directory -Path $Destination |Out-Null
foreach($file in $files){
 $path=Join-Path $Destination $file
 [void][IO.Directory]::CreateDirectory((Split-Path -Parent $path))
 [IO.File]::Copy((Join-Path $root $file),$path,$false)
}
Write-Output "Installed at $Destination"
