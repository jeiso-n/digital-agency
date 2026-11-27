$ErrorActionPreference = 'Stop'
$root = 'D:\Projects\digital-agency'
$outDir = Join-Path $root 'operations'
$outFile = Join-Path $outDir 'Agency_Business_Tracker.xlsx'
New-Item -ItemType Directory -Force -Path $outDir | Out-Null
if (Test-Path $outFile) { throw "Refusing to overwrite existing tracker: $outFile" }

$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Add()
try {
  while ($wb.Worksheets.Count -gt 1) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
  $names = @('Dashboard','Prospects','Clients','Sales','Expenses','Monthly Reports')
  $ws = @{}
  $ws['Dashboard'] = $wb.Worksheets.Item(1)
  $ws['Dashboard'].Name = 'Dashboard'
  for ($i=1; $i -lt $names.Count; $i++) {
    $s = $wb.Worksheets.Add([Type]::Missing, $wb.Worksheets.Item($wb.Worksheets.Count))
    $s.Name = $names[$i]
    $ws[$names[$i]] = $s
  }

  $navy = 0x392817
  $blue = 0xC27A2C
  $light = 0xF4F0E9
  $white = 0xFFFFFF
  $gray = 0x666666

  function Set-Header($sheet, $title, $subtitle, $headers) {
    $sheet.Cells.Item(1,1).Value2 = $title
    $sheet.Cells.Item(1,1).Font.Size = 18
    $sheet.Cells.Item(1,1).Font.Bold = $true
    $sheet.Cells.Item(1,1).Font.Color = $navy
    $sheet.Cells.Item(2,1).Value2 = $subtitle
    $sheet.Cells.Item(2,1).Font.Italic = $true
    $sheet.Cells.Item(2,1).Font.Color = $gray
    for ($j=0; $j -lt $headers.Count; $j++) { $sheet.Cells.Item(4,$j+1).Value2 = $headers[$j] }
    $lastCol = $headers.Count
    $range = $sheet.Range($sheet.Cells.Item(4,1), $sheet.Cells.Item(4,$lastCol))
    $range.Font.Bold = $true
    $range.Font.Color = $white
    $range.Interior.Color = $navy
    $range.WrapText = $true
    $range.RowHeight = 32
    $sheet.Rows.Item(4).AutoFilter() | Out-Null
    $sheet.Application.ActiveWindow.SplitRow = 4
    $sheet.Application.ActiveWindow.FreezePanes = $true
    $sheet.Columns.AutoFit() | Out-Null
    $sheet.Rows.Item(1).RowHeight = 27
    $sheet.Rows.Item(2).RowHeight = 22
  }

  Set-Header $ws['Prospects'] 'Prospect Pipeline' 'Track potential customers, the problem noticed, outreach and follow-ups. Use public business contact channels.' @('Prospect ID','Business Name','Sector','Location','Website','Public Contact','Contact Channel','Observed Opportunity','Priority','Status','First Contact Date','Follow-up Date','Quoted Amount (UGX)','Notes')
  Set-Header $ws['Clients'] 'Client Register' 'Record confirmed customers and delivery commitments. Keep sensitive credentials and banking details out of this workbook.' @('Client ID','Business Name','Contact Person','Business Phone / Email','Service','Start Date','Due Date','Project Status','Deposit (UGX)','Balance (UGX)','Total (UGX)','Testimonial / Referral','Notes')
  Set-Header $ws['Sales'] 'Sales & Payments' 'Record invoices and actual payments received. Amount Received is cash collected, not merely invoiced.' @('Sale ID','Date','Client','Service','Invoice / Reference','Amount (UGX)','Amount Received (UGX)','Outstanding (UGX)','Payment Status','Notes')
  Set-Header $ws['Expenses'] 'Business Expenses' 'Record business costs only. Starting-capital rule: do not incur expenses without approval and available funds.' @('Expense ID','Date','Category','Description','Supplier','Amount (UGX)','Paid By','Receipt / Reference','Notes')
  Set-Header $ws['Monthly Reports'] 'Monthly Performance' 'Enter one row per month. Cash received and expenses determine the operating cash result.' @('Month','Revenue Invoiced (UGX)','Cash Received (UGX)','Expenses (UGX)','Net Cash (UGX)','New Prospects','Contacts Made','Clients Won','Notes')

  $tables = @(
    @('Prospects','tblProspects',14),
    @('Clients','tblClients',13),
    @('Sales','tblSales',10),
    @('Expenses','tblExpenses',9),
    @('Monthly Reports','tblMonthlyReports',9)
  )
  foreach ($item in $tables) {
    $sheet = $ws[$item[0]]
    $last = $item[2]
    $rng = $sheet.Range($sheet.Cells.Item(4,1), $sheet.Cells.Item(5,$last))
    $table = $sheet.ListObjects.Add(1,$rng,$null,1)
    $table.Name = $item[1]
    $table.TableStyle = 'TableStyleMedium2'
  }

  # Calculated columns
  $ws['Sales'].Cells.Item(5,8).Formula = '=IF([@[Amount (UGX)]]="","",MAX(0,[@[Amount (UGX)]]-[@[Amount Received (UGX)]]))'
  $ws['Clients'].Cells.Item(5,11).Formula = '=IF([@[Deposit (UGX)]]="","",[@[Deposit (UGX)]]+[@[Balance (UGX)]])'
  $ws['Monthly Reports'].Cells.Item(5,5).Formula = '=IF([@[Month]]="","",[@[Cash Received (UGX)]]-[@[Expenses (UGX)]])'

  # Dropdowns
  $validation = $ws['Prospects'].Range('I5:I1004').Validation
  $validation.Add(3,1,1,'High,Medium,Low')
  $validation = $ws['Prospects'].Range('J5:J1004').Validation
  $validation.Add(3,1,1,'Not Contacted,Contacted,Replied,Meeting,Proposal Sent,Won,Lost,Follow Up')
  $validation = $ws['Clients'].Range('H5:H1004').Validation
  $validation.Add(3,1,1,'Not Started,In Progress,Awaiting Client,Review,Completed,On Hold')
  $validation = $ws['Sales'].Range('I5:I1004').Validation
  $validation.Add(3,1,1,'Unpaid,Part Paid,Paid,Overdue')
  $validation = $ws['Expenses'].Range('C5:C1004').Validation
  $validation.Add(3,1,1,'Transport,Internet,Software,Printing,Hosting,Domain,Marketing,Other')

  # Date and currency formats
  foreach ($r in @(@('Prospects','K:L'),@('Clients','F:G'),@('Sales','B:B'),@('Expenses','B:B'))) {
    $ws[$r[0]].Range($r[1]).NumberFormat = 'dd-mmm-yyyy'
  }
  foreach ($r in @(@('Prospects','M:M'),@('Clients','I:K'),@('Sales','F:H'),@('Expenses','F:F'),@('Monthly Reports','B:E'))) {
    $ws[$r[0]].Range($r[1]).NumberFormat = '#,##0;[Red](#,##0);-'
  }
  $ws['Monthly Reports'].Range('A5:A1004').NumberFormat = 'mmm yyyy'

  # Dashboard layout
  $d = $ws['Dashboard']
  $d.Cells.Item(1,1).Value2 = 'DIGITAL AGENCY | BUSINESS DASHBOARD'
  $d.Cells.Item(1,1).Font.Size = 20
  $d.Cells.Item(1,1).Font.Bold = $true
  $d.Cells.Item(1,1).Font.Color = $navy
  $d.Cells.Item(2,1).Value2 = 'A simple operating view. Update the Prospects, Clients, Sales and Expenses tabs as work happens.'
  $d.Cells.Item(2,1).Font.Italic = $true
  $d.Cells.Item(4,1).Value2 = 'KEY METRIC'
  $d.Cells.Item(4,2).Value2 = 'CURRENT VALUE'
  $d.Range('A4:B4').Font.Bold = $true
  $d.Range('A4:B4').Font.Color = $white
  $d.Range('A4:B4').Interior.Color = $navy
  $metrics = @(
    @('Total prospects','=COUNTA(tblProspects[Business Name])'),
    @('Prospects contacted','=COUNTIF(tblProspects[Status],"Contacted")+COUNTIF(tblProspects[Status],"Replied")+COUNTIF(tblProspects[Status],"Meeting")+COUNTIF(tblProspects[Status],"Proposal Sent")+COUNTIF(tblProspects[Status],"Won")+COUNTIF(tblProspects[Status],"Lost")+COUNTIF(tblProspects[Status],"Follow Up")'),
    @('Proposals sent','=COUNTIF(tblProspects[Status],"Proposal Sent")'),
    @('Clients won','=COUNTIF(tblProspects[Status],"Won")+COUNTA(tblClients[Business Name])'),
    @('Active projects','=COUNTIF(tblClients[Project Status],"In Progress")+COUNTIF(tblClients[Project Status],"Not Started")+COUNTIF(tblClients[Project Status],"Review")+COUNTIF(tblClients[Project Status],"Awaiting Client")'),
    @('Cash received (UGX)','=SUM(tblSales[Amount Received (UGX)])'),
    @('Outstanding payments (UGX)','=SUM(tblSales[Outstanding (UGX)])'),
    @('Business expenses (UGX)','=SUM(tblExpenses[Amount (UGX)])'),
    @('Net cash after expenses (UGX)','=SUM(tblSales[Amount Received (UGX)])-SUM(tblExpenses[Amount (UGX)])')
  )
  for ($i=0; $i -lt $metrics.Count; $i++) {
    $row = 5 + $i
    $d.Cells.Item($row,1).Value2 = $metrics[$i][0]
    $d.Cells.Item($row,2).Formula = $metrics[$i][1]
  }
  $d.Range('A5:B13').Borders.LineStyle = 1
  $d.Range('B10:B13').NumberFormat = '#,##0;[Red](#,##0);-'
  $d.Range('A16').Value2 = 'OPERATING RULES'
  $d.Range('A16').Font.Bold = $true
  $d.Range('A16').Font.Color = $white
  $d.Range('A16:D16').Interior.Color = $navy
  $rules = @(
    '1. No paid tools, ads, domains or hosting from personal funds without explicit approval.',
    '2. Request a deposit before starting custom client work; agree scope and revisions in writing.',
    '3. Customer funds third-party costs such as domains and hosting.',
    '4. Record actual payments in Sales; do not count quotations as revenue.',
    '5. Never store passwords, PINs, OTPs, bank credentials or full card details here.',
    '6. Use public business contact details and obtain approval before sending outreach.'
  )
  for ($i=0; $i -lt $rules.Count; $i++) { $d.Cells.Item(17+$i,1).Value2 = $rules[$i] }
  $d.Range('A17:D22').MergeCells = $false
  $d.Columns.Item(1).ColumnWidth = 48
  $d.Columns.Item(2).ColumnWidth = 24
  $d.Columns.Item(3).ColumnWidth = 18
  $d.Columns.Item(4).ColumnWidth = 18
  $d.Range('A17:A22').WrapText = $true
  $d.Rows('17:22').RowHeight = 30
  $d.Range('A4:B13').Borders.LineStyle = 1
  $d.Activate()
  $d.Range('A1').Select()

  $wb.SaveAs($outFile,51)
  $wb.Close($true)
  Write-Output "CREATED: $outFile"
  Write-Output "SHEETS: $($names -join ', ')"
}
finally {
  $excel.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}
