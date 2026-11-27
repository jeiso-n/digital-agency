$ErrorActionPreference = 'Stop'
$root = 'D:\Projects\digital-agency'
$source = Join-Path $root 'operations\Agency_Business_Tracker.xlsx'
$versions = Join-Path $root 'operations\versions'
$temp = Join-Path $versions 'Agency_Business_Tracker_2026-11-27-working.xlsx'
$excel = [Runtime.InteropServices.Marshal]::GetActiveObject('Excel.Application')
$book = $null
foreach ($wb in $excel.Workbooks) { if ($wb.FullName -ieq $source) { $book = $wb; break } }
if ($null -eq $book) { throw 'Updated tracker is not open; refusing to proceed.' }
$sheet = $book.Worksheets.Item('Follow-up Plan')
$rows = @(
  @('FOLLOW-UP PLAN',''),
  @('Purpose','A disciplined reminder schedule. Check Gmail for a reply before sending any follow-up.'),
  @('Rule','Do not send a reminder if the prospect has replied, declined, unsubscribed, or asked not to be contacted.'),
  @('Business','Recipient'),
  @('Namirembe Parents'' School','info@namirembeparents.co.ug'),
  @('Kampala City Grammar School','kampalacitygrammar@outlook.com'),
  @('Amden Limited','amdenlimited@gmail.com'),
  @('Rigor Phased Builders Ltd','rigorbuilders@gmail.com'),
  @('First email sent','2026-11-27'),
  @('Follow-up 1 target','2026-12-01 (Tuesday)'),
  @('Follow-up 1 action','If no reply: one short, polite check-in referring to the original email.'),
  @('Follow-up 2 target','2026-12-04 (Friday)'),
  @('Follow-up 2 action','If still no reply: one final brief follow-up with a clear opt-out.'),
  @('After two unanswered follow-ups','Stop contacting that prospect for this campaign; mark No Response and focus on other prospects.'),
  @('Immediate parallel action','Qualify and prepare the next four prospects; do not wait for this batch.'),
  @('Owner approval','Approval for the first four emails applies only to those emails. Get approval before sending any new campaign or follow-up.')
)
for ($i=0; $i -lt $rows.Count; $i++) {
  $sheet.Cells.Item($i+1,1).Value2 = [string]$rows[$i][0]
  $sheet.Cells.Item($i+1,2).Value2 = [string]$rows[$i][1]
}
$sheet.Columns('A:A').ColumnWidth = 34
$sheet.Columns('B:B').ColumnWidth = 100
$sheet.Range('A1:B16').WrapText = $true
$sheet.Range('A1:B16').VerticalAlignment = -4160
$sheet.Range('A1:B1').Font.Bold = $true
$sheet.Range('A1:B1').Font.Size = 16
$sheet.Range('A4:B4').Font.Bold = $true
$sheet.Rows('1:16').EntireRow.AutoFit() | Out-Null
$book.Save()
$book.SaveCopyAs((Join-Path $versions 'Agency_Business_Tracker_2026-11-27-v2.xlsx'))
"FOLLOWUP_PLAN_UPDATED"
