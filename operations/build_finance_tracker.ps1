$ErrorActionPreference = 'Stop'
$root = 'D:\Projects\digital-agency\products\small-business-finance-tracker'
New-Item -ItemType Directory -Force -Path $root | Out-Null
$out = Join-Path $root 'Small_Business_Finance_Tracker.xlsx'
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
$wb = $excel.Workbooks.Add()
try {
  while ($wb.Worksheets.Count -gt 5) { $wb.Worksheets.Item($wb.Worksheets.Count).Delete() }
  while ($wb.Worksheets.Count -lt 5) { [void]$wb.Worksheets.Add() }
  $start = $wb.Worksheets.Item(1); $start.Name = 'START HERE'
  $dash = $wb.Worksheets.Item(2); $dash.Name = 'Dashboard'
  $tx = $wb.Worksheets.Item(3); $tx.Name = 'Transactions'
  $month = $wb.Worksheets.Item(4); $month.Name = 'Monthly Summary'
  $lists = $wb.Worksheets.Item(5); $lists.Name = 'Lists'
  $navy = 0x263746; $teal = 0x4F9D91; $white = 0xFFFFFF
  $start.Range('A1:F1').Merge() | Out-Null
  $start.Range('A1').Value2 = 'SMALL BUSINESS FINANCE TRACKER'
  $start.Range('A1').Font.Size = 20; $start.Range('A1').Font.Bold = $true; $start.Range('A1').Font.Color = $white; $start.Range('A1').Interior.Color = $navy
  $start.Range('A3').Value2 = 'A simple workbook to record income and expenses and monitor monthly performance.'
  $start.Range('A5').Value2 = 'GET STARTED'; $start.Range('A5').Font.Bold = $true; $start.Range('A5').Font.Color = $teal
  $steps = @(
    @('1','Go to Transactions and enter each sale or expense on a new row.'),
    @('2','Choose Income or Expense in the Type column.'),
    @('3','Select a category from the dropdown. Categories can be edited on the Lists sheet.'),
    @('4','Enter the transaction date, description, amount and payment method. Use positive amounts.'),
    @('5','Open Dashboard and Monthly Summary to see calculated totals and trends.'),
    @('6','Do not delete formula cells. Keep a separate backup before making major edits.')
  )
  for ($i=0; $i -lt $steps.Count; $i++) { $r=7+$i; $start.Cells.Item($r,1).Value2=$steps[$i][0]; $start.Cells.Item($r,2).Value2=$steps[$i][1] }
  $start.Range('A15').Value2 = 'IMPORTANT'; $start.Range('A15').Font.Bold=$true
  $start.Range('A16').Value2 = 'This workbook is a planning aid, not tax, accounting or legal advice. Verify records against statements and receipts.'
  $start.Range('A18').Value2 = 'Currency'; $start.Range('B18').Value2 = 'Enter all amounts in one currency consistently. Rename this label if needed.'
  $start.Columns('A').ColumnWidth=14; $start.Columns('B').ColumnWidth=105; $start.Rows('1:1').RowHeight=34; $start.Range('A3:B18').WrapText=$true

  $lists.Range('A1:B1').Value2 = @('Categories','Payment Methods')
  $cats = @('Sales','Services','Other Income','Rent','Utilities','Transport','Supplies','Inventory','Marketing','Internet & Phone','Salaries','Bank Fees','Repairs','Other Expense')
  for ($i=0; $i -lt $cats.Count; $i++) { $lists.Cells.Item($i+2,1).Value2=$cats[$i] }
  $methods = @('Cash','Mobile Money','Bank Transfer','Card','Other')
  for ($i=0; $i -lt $methods.Count; $i++) { $lists.Cells.Item($i+2,2).Value2=$methods[$i] }
  $lists.Range('D1').Value2='Edit the lists above to customize dropdown options.'
  $lists.Columns('A:B').ColumnWidth=24; $lists.Columns('D').ColumnWidth=60
  $wb.Names.Add('CategoryOptions', "='Lists'!" + '$A$2:$A$15') | Out-Null
  $wb.Names.Add('PaymentOptions', "='Lists'!" + '$B$2:$B$6') | Out-Null


  $headers = @('Date','Type','Description','Category','Payment Method','Amount','Notes','Month')
  for ($i=0; $i -lt $headers.Count; $i++) { $tx.Cells.Item(1,$i+1).Value2=$headers[$i] }
  $tx.Range('H2:H501').FormulaR1C1='=IF(RC[-7]="","",TEXT(RC[-7],"yyyy-mm"))'
  $tx.Range('A2:A501').NumberFormat='yyyy-mm-dd'; $tx.Range('F2:F501').NumberFormat='#,##0.00;[Red]-#,##0.00'
  $tx.Range('B2:B501').Validation.Delete(); $tx.Range('B2:B501').Validation.Add(3,1,1,'Income,Expense')
  $tx.Range('D2:D501').Validation.Delete(); $tx.Range('D2:D501').Validation.Add(3,1,1,'=CategoryOptions')
  $tx.Range('E2:E501').Validation.Delete(); $tx.Range('E2:E501').Validation.Add(3,1,1,'=PaymentOptions')
  $tx.Range('A1:H1').AutoFilter() | Out-Null
  $tx.Columns('A').ColumnWidth=14; $tx.Columns('B').ColumnWidth=14; $tx.Columns('C').ColumnWidth=32; $tx.Columns('D').ColumnWidth=22; $tx.Columns('E').ColumnWidth=20; $tx.Columns('F').ColumnWidth=16; $tx.Columns('G').ColumnWidth=32; $tx.Columns('H').ColumnWidth=14


  $month.Range('A1:D1').Value2=@('Month','Income','Expenses','Profit')
  for ($i=0; $i -lt 12; $i++) {
    $r=2+$i
    $month.Cells.Item($r,1).Formula='=TEXT(EDATE(DATE(YEAR(TODAY()),1,1),' + $i + '),"yyyy-mm")'
    $month.Cells.Item($r,2).Formula='=SUMIFS(Transactions!$F$2:$F$501,Transactions!$B$2:$B$501,"Income",Transactions!$H$2:$H$501,A' + $r + ')'
    $month.Cells.Item($r,3).Formula='=SUMIFS(Transactions!$F$2:$F$501,Transactions!$B$2:$B$501,"Expense",Transactions!$H$2:$H$501,A' + $r + ')'
    $month.Cells.Item($r,4).Formula='=B' + $r + '-C' + $r
  }
  $month.Range('A14').Value2='Annual Total'
  $month.Range('B14').Formula='=SUM(B2:B13)'; $month.Range('C14').Formula='=SUM(C2:C13)'; $month.Range('D14').Formula='=SUM(D2:D13)'
  $month.Range('A14:D14').Font.Bold=$true; $month.Range('B2:D14').NumberFormat='#,##0.00;[Red]-#,##0.00'; $month.Columns('A:D').ColumnWidth=18

  $dash.Range('A1:F1').Merge() | Out-Null
  $dash.Range('A1').Value2='BUSINESS FINANCE DASHBOARD'
  $dash.Range('A1').Font.Size=20; $dash.Range('A1').Font.Bold=$true; $dash.Range('A1').Font.Color=$white; $dash.Range('A1').Interior.Color=$navy
  $dash.Range('A3:B3').Value2=@('Metric','Amount')
  $dash.Range('A4').Value2='Total Income'; $dash.Range('B4').Formula='=SUMIFS(Transactions!F2:F501,Transactions!B2:B501,"Income")'
  $dash.Range('A5').Value2='Total Expenses'; $dash.Range('B5').Formula='=SUMIFS(Transactions!F2:F501,Transactions!B2:B501,"Expense")'
  $dash.Range('A6').Value2='Net Profit'; $dash.Range('B6').Formula='=B4-B5'
  $dash.Range('A7').Value2='Profit Margin'; $dash.Range('B7').Formula='=IFERROR(B6/B4,0)'
  $dash.Range('A8').Value2='Transactions Recorded'; $dash.Range('B8').Formula='=COUNT(Transactions!A2:A501)'
  $dash.Range('B4:B6').NumberFormat='#,##0.00;[Red]-#,##0.00'; $dash.Range('B7').NumberFormat='0.0%'
  $dash.Range('A9').Value2='Monthly performance'; $dash.Range('A9').Font.Bold=$true
  $chart = $dash.ChartObjects().Add(300,70,520,280).Chart
  $chart.SetSourceData($month.Range('A1:C13')); $chart.ChartType=51
  $chart.HasTitle=$true; $chart.ChartTitle.Text='Income and expenses by month'
  $dash.Columns('A').ColumnWidth=28; $dash.Columns('B').ColumnWidth=20

  foreach ($ws in @($tx,$month,$lists)) { $ws.Rows.Item(1).Font.Bold=$true; $ws.Rows.Item(1).Font.Color=$white; $ws.Rows.Item(1).Interior.Color=$navy }
  $dash.Range('A3:B3').Font.Bold=$true; $dash.Range('A3:B3').Interior.Color=$teal; $dash.Range('A3:B3').Font.Color=$white
  $start.Activate() | Out-Null
  $wb.SaveAs($out,51); $wb.Close($true)
  Write-Output "CREATED: $out"
  Write-Output 'CATEGORY VALIDATION: Transactions!D2:D501 -> CategoryOptions -> Lists!A2:A15'
  Write-Output 'PAYMENT VALIDATION: Transactions!E2:E501 -> PaymentOptions -> Lists!B2:B6'
}
finally {
  if ($wb) { try { $wb.Close($false) } catch {} }
  $excel.Quit()
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($excel) | Out-Null
}
