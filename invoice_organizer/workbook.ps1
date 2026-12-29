$ErrorActionPreference = 'Stop'
[Console]::InputEncoding = [Text.UTF8Encoding]::new($false)
[Console]::OutputEncoding = [Text.UTF8Encoding]::new($false)
$data = ConvertFrom-Json -InputObject ([Console]::In.ReadToEnd())

function Write-Cell($cell, $value) {
    if ($null -eq $value -or ($value -is [string] -and $value -eq '')) { return }
    if ($value -is [string]) {
        # 所有文件名、姓名和 OCR 派生文本均以字面量写入，发票号保留原始位数。
        $cell.Value2 = "'" + $value
    }
    else { $cell.Value2 = [double]$value }
}

function Write-Row($sheet, [int]$row, $items) {
    for ($column = 0; $column -lt $items.Count; $column++) {
        Write-Cell ($sheet.Cells.Item($row, $column + 1)) $items[$column]
    }
}

function Style-Header($range) {
    $range.Font.Bold = $true
    $range.Interior.Color = 15921906
    $range.VerticalAlignment = -4108
    $range.RowHeight = 25
}

function Set-Widths($sheet, $widths) {
    for ($column = 0; $column -lt $widths.Count; $column++) {
        $sheet.Columns.Item($column + 1).ColumnWidth = $widths[$column]
    }
}

function Share-Cents($pool, [int]$position) {
    # 平摊到分，余分按名单顺序发放，使个人合计与票据金额完全对齐。
    return ('(INT(ROUND({0}*100,0)/{1})+IF({2}<=MOD(ROUND({0}*100,0),{1}),1,0))/100' -f $pool,"'报销参数'!B8",$position)
}

try {
    $app = New-Object -ComObject ket.Application
}
catch {
    throw '当前 Windows 未注册 WPS 表格自动化组件，无法生成报销工作簿。请先安装可用的 WPS 表格。'
}
$book = $null
$originalAlerts = $app.DisplayAlerts
try {
    $app.DisplayAlerts = $false
    $book = $app.Workbooks.Add()
    $summary = $book.Worksheets.Item(1)
    $summary.Name = '报销汇总'
    while ($book.Worksheets.Count -lt 3) {
        $null = $book.Worksheets.Add([Type]::Missing, $book.Worksheets.Item($book.Worksheets.Count))
    }
    $details = $book.Worksheets.Item(2)
    $details.Name = '票据明细'
    $params = $book.Worksheets.Item(3)
    $params.Name = '报销参数'

    $last = $data.rows.Count + 1
    $details.Range("A1:M$last").Font.Name = '宋体'
    $details.Range("A1:M$last").Font.Size = 11
    Write-Row $details 1 $data.headers
    # WPS 的 Value2 COM 接口按单元格接收标量，保留金额数值和发票号文本类型。
    for ($row = 0; $row -lt $data.rows.Count; $row++) {
        Write-Row $details ($row + 2) $data.rows[$row]
    }
    Style-Header ($details.Range('A1:M1'))
    Set-Widths $details @(45,44,13,14,25,14,18,13,16,19,20,16,57)
    $details.Range("I2:J$last").NumberFormat = '#,##0.00'
    $details.Range("A2:B$last").WrapText = $true
    $details.Range("M2:M$last").WrapText = $true
    $null = $details.Range("A2:M$last").Rows.AutoFit()
    $null = $details.Range("A1:M$last").AutoFilter()
    $details.Activate()
    $app.ActiveWindow.SplitRow = 1
    $app.ActiveWindow.FreezePanes = $true

    $total = $data.people.Count + 3
    $personEnd = $total - 1
    $categories = "'票据明细'!" + ('$C$2:$C${0}' -f $last)
    $amounts = "'票据明细'!" + ('$J$2:$J${0}' -f $last)
    $owners = "'票据明细'!" + ('$H$2:$H${0}' -f $last)
    $states = "'票据明细'!" + ('$K$2:$K${0}' -f $last)

    $labels = @(
        '报销参数','出差地区','开始日期','结束日期','计餐天数','每人每日餐费标准','餐费计算方式',
        '出差人数','餐饮发票合计','全员餐费上限','个人餐费合计','业务招待','市内交通费',
        '说明','住宿费来源','指定业务招待餐次','每人餐标扣减','普通餐饮票额','未报销的超额餐费'
    )
    for ($i = 0; $i -lt $labels.Count; $i++) { Write-Cell ($params.Cells.Item($i + 1, 1)) $labels[$i] }
    Write-Cell ($params.Range('B2')) $data.city
    $params.Range('B3:B4').NumberFormat = 'yyyy-mm-dd'
    Write-Cell ($params.Range('B3')) ([datetime]::ParseExact($data.start, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture).ToOADate())
    Write-Cell ($params.Range('B4')) ([datetime]::ParseExact($data.end, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture).ToOADate())
    if ($data.auto_days) { $params.Range('B5').Formula = '=B4-B3+1' }
    else {
        Write-Cell ($params.Range('B5')) $data.meal_days
        if ($data.meal_days_note) { Write-Cell ($params.Range('C5')) $data.meal_days_note }
    }
    if ($data.auto_rate) { $params.Range('B6').Formula = '=IF(OR(LEFT(B2,2)="北京",LEFT(B2,2)="上海",LEFT(B2,2)="广州",LEFT(B2,2)="深圳"),150,100)' }
    else { Write-Cell ($params.Range('B6')) $data.meal_rate }
    Write-Cell ($params.Range('B7')) $data.meal_mode
    $params.Range('B8').Formula = "=COUNTA('报销汇总'!A3:A$personEnd)"
    $params.Range('B9').Formula = ('=SUMIFS({0},{1},"餐饮")' -f $amounts,$categories)
    # 指定招待时按票面计招待，减去每人等量餐次，普通餐饮超额留在明细供追溯。
    $params.Range('B10').Formula = '=ROUND(MAX(0,B5*B6-B17)*B8,2)'
    $params.Range('B11').Formula = '=IF(B7="按标准发放",B10,MIN(B18,B10))'
    $overflow = '0'
    if ($data.auto_entertainment) { $overflow = 'MAX(0,ROUND(B9-B10,2))' }
    $params.Range('B12').Formula = ('=IF(B16>0,SUMIFS({0},{1},"餐饮",{2},"业务招待"),{3})' -f $amounts,$categories,$states,$overflow)
    $params.Range('B13').Formula = ('=SUMIFS({0},{1},"行程")' -f $amounts,$categories)
    Write-Cell ($params.Range('B14')) '餐饮票以本项目收件为准。修改日期或人员后，请使用整理工具重跑。'
    if ($data.hotel.PSObject.Properties.Count -or $data.hotel_source) {
        Write-Cell ($params.Range('B15')) $data.hotel_source
    }
    $params.Range('B16').Formula = ('=COUNTIFS({0},"餐饮",{1},"业务招待")' -f $categories,$states)
    $params.Range('B17').Formula = '=ROUND(B6*B16/3,2)'
    $params.Range('B18').Formula = '=IF(B16>0,ROUND(B9-B12,2),B9)'
    $params.Range('B19').Formula = '=MAX(0,ROUND(B9-B11-B12,2))'
    Write-Row $params 21 @('姓名','手录住宿费')
    $params.Range('A1:B21').Font.Name = '宋体'
    $params.Range('A1:B21').Font.Size = 11
    Style-Header ($params.Range('A1:B1'))
    Style-Header ($params.Range('A21:B21'))
    Set-Widths $params @(25,61)
    if ($data.meal_days_note) { $params.Columns.Item(3).ColumnWidth = 52 }
    $params.Range('B6').NumberFormat = '#,##0.00'
    $params.Range('B9:B13').NumberFormat = '#,##0.00'
    $params.Range('B17:B19').NumberFormat = '#,##0.00'
    $params.Range('B14:B15').WrapText = $true
    $null = $params.Range('B14:B15').Rows.AutoFit()

    # 固定汇总模板到合计行，保留签名列以及业务招待、合计的纵向合并。
    $summary.Range("A1:I$total").Font.Name = '宋体'
    $summary.Range("A1:I$total").Font.Size = 11
    $summary.Range("A1:I$total").VerticalAlignment = -4108
    $summary.Range("A1:I$total").HorizontalAlignment = -4108
    $summary.Range("A1:I$total").Borders.LineStyle = 1
    $summary.Range("A1:I$total").RowHeight = 30
    $summary.Range('A1:I1').RowHeight = 40
    Set-Widths $summary @(11,13,12,13,13,13,12,13,14)
    $summary.Range('A1:I1').Merge()
    $summary.Range('A1').Font.Bold = $true
    $summary.Range('A1').Font.Size = 12
    $summary.Range('A1').WrapText = $true
    Write-Cell ($summary.Range('A1')) $data.title
    Write-Row $summary 2 @('姓名','长途交通费','市内交通费','住宿费','餐费','个人小计','业务招待','合计','签名')
    $summary.Range('A2:I2').Font.Bold = $true
    $summary.Range('A2:I2').WrapText = $true
    $summary.Range("B3:H$total").NumberFormat = '#,##0.00;[Red]-#,##0.00;"-"'
    for ($i = 0; $i -lt $data.people.Count; $i++) {
        $row = $i + 3
        $paramRow = $i + 22
        $person = $data.people[$i]
        Write-Cell ($params.Cells.Item($paramRow, 1)) $person
        $manual = $data.hotel.PSObject.Properties[$person]
        if ($null -ne $manual) { Write-Cell ($params.Cells.Item($paramRow, 2)) ($manual.Value / 100) }
        $summary.Range("A$row").Formula = "='报销参数'!A$paramRow"
        # SUMIFS 的姓名条件转义通配符，姓名按完整字面值匹配。
        $personCriterion = ('"="&SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(A{0},"~","~~"),"*","~*"),"?","~?")' -f $row)
        $summary.Range("B$row").Formula = ('=ROUND(SUMIFS({0},{1},"长途发票",{2},{3}),2)' -f $amounts,$categories,$owners,$personCriterion)
        $summary.Range("C$row").Formula = '=' + (Share-Cents "'报销参数'!B13" ($i + 1))
        $summary.Range("D$row").Formula = ('=ROUND(SUMIFS({0},{1},"住宿",{2},{3})+''报销参数''!B{4},2)' -f $amounts,$categories,$owners,$personCriterion,$paramRow)
        $summary.Range("E$row").Formula = '=' + (Share-Cents "'报销参数'!B11" ($i + 1))
        $summary.Range("F$row").Formula = "=ROUND(SUM(B${row}:E$row),2)"
    }
    $params.Range("B22:B$(21 + $data.people.Count)").NumberFormat = '#,##0.00'
    Write-Cell ($summary.Range("A$total")) '合计'
    foreach ($column in @('B','C','D','E','F')) {
        $summary.Range("$column$total").Formula = "=ROUND(SUM(${column}3:$column$personEnd),2)"
    }
    $summary.Range("A${total}:F$total").Font.Bold = $true
    $summary.Range("G3:G$total").Merge()
    $summary.Range("H3:H$total").Merge()
    $summary.Range('G3').Formula = "='报销参数'!B12"
    $summary.Range('H3').Formula = "=ROUND(F$total+G3,2)"
    $summary.Range('G3:H3').Font.Bold = $true
    $summary.PageSetup.PrintArea = "A1:I$total"
    $summary.Activate()
    $summary.Range('A1').Select()
    $null = $app.Calculate()
    $book.SaveAs($data.path, 51)
}
finally {
    if ($null -ne $book) { $book.Close($false) }
    $app.DisplayAlerts = $originalAlerts
    if ($app.Workbooks.Count -eq 0) { $app.Quit() }
}
