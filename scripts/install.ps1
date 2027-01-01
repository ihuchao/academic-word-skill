param([string]$Destination = (Join-Path $HOME '.agents/skills/academic-word-skill'))
$ErrorActionPreference='Stop'
if(Test-Path -LiteralPath $Destination){throw "Already installed. Review and back up the existing skill first."}
$root=Split-Path -Parent $PSScriptRoot
$files=@('CHANGELOG.md','LICENSE','README.md','README_CN.md','SKILL.md','agents/openai.yaml','assets/before-after-details.png','assets/before-after-overview.png','assets/math.png','assets/theses.png','assets/urls.png','examples/blocks.json','examples/features/math.docx','examples/features/urls.docx','examples/plan.json','examples/research-report-after.docx','examples/research-report-before.docx','examples/theses/CN_Course_Paper.docx','examples/theses/CN_Doctoral_Generic.docx','examples/theses/CN_Masters_Generic.docx','examples/theses/CN_Undergraduate_Generic.docx','examples/thesis.json','profiles/CN_Course_Paper.json','profiles/CN_Doctoral_Generic.json','profiles/CN_Masters_Generic.json','profiles/CN_Undergraduate_Generic.json','profiles/University_Custom.json','profiles/academic-cn.json','profiles/thesis-base.json','references/v02.md','references/workflow.md','requirements.txt','scripts/academic.py','scripts/examples.py','scripts/features.py','scripts/thesis.py','templates/CN_Course_Paper-template.docx','templates/CN_Doctoral_Generic-template.docx','templates/CN_Masters_Generic-template.docx','templates/CN_Undergraduate_Generic-template.docx','tests/test_features.py','tests/test_workflow.py','scripts/install.ps1')
foreach($file in $files){if(!(Test-Path -LiteralPath (Join-Path $root $file) -PathType Leaf)){throw "Missing $file"}}
New-Item -Type Directory -Path $Destination |Out-Null
foreach($file in $files){
 $path=Join-Path $Destination $file
 [void][IO.Directory]::CreateDirectory((Split-Path -Parent $path))
 [IO.File]::Copy((Join-Path $root $file),$path,$false)
}
Write-Output "Installed at $Destination"
