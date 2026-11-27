$ErrorActionPreference='Stop'
$root='D:\Projects\digital-agency'
$path=Join-Path $root 'operations\Agency_Business_Tracker.xlsx'
$versions=Join-Path $root 'operations\versions'
$excel=[Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
$wb=$null
foreach($item in $excel.Workbooks){if($item.FullName -ieq $path){$wb=$item;break}}
if($null -eq $wb){throw 'Tracker is not open in Excel; refusing to overwrite.'}
$ws=$wb.Worksheets.Item('Prospects')
$ws.Range('J15').Value2='Bounced - verify contact'
$ws.Range('H15').Value2='Initial email on 2026-11-27 bounced: Gmail 550 5.1.1 address not found for amdenlimited@gmail.com. Do not resend until a valid contact is independently verified.'
$wb.Save()
$version=Join-Path $versions 'Agency_Business_Tracker_2026-11-27-v3.xlsx'
$wb.SaveCopyAs($version)
"UPDATED=$path"
"VERSION=$version"
"STATUS=$($ws.Range('J15').Value2)"
"NOTE=$($ws.Range('H15').Value2)"
