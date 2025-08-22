Attribute VB_Name = "Module1"
Sub CreateSalesSummary()

    Dim wsData As Worksheet
    Dim wsSummary As Worksheet
    Dim pc As PivotCache
    Dim pt As PivotTable
    Dim chartObj As ChartObject
    
    ' Set data sheet
    Set wsData = ThisWorkbook.Sheets("Sheet1") ' Change if your data is in another sheet
    
    ' Delete old summary sheet if exists
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("Sales_Summary").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    ' Add new summary sheet
    Set wsSummary = ThisWorkbook.Sheets.Add
    wsSummary.Name = "Sales_Summary"
    
    ' Create Pivot Cache
    Set pc = ThisWorkbook.PivotCaches.Create( _
        SourceType:=xlDatabase, _
        SourceData:=wsData.UsedRange)
    
    ' Create Pivot Table
    Set pt = pc.CreatePivotTable( _
        TableDestination:=wsSummary.Range("B5"), _
        TableName:="SalesPivot")
    
    ' Add fields
    With pt
        .PivotFields("Region").Orientation = xlRowField
        .PivotFields("Category").Orientation = xlColumnField
        .PivotFields("Total Amount").Orientation = xlDataField
        .PivotFields("Total Amount").Function = xlSum
        .PivotFields("Total Amount").NumberFormat = "#,##0"
    End With
    
    ' Insert PivotChart
    Set chartObj = wsSummary.ChartObjects.Add(Left:=300, Width:=500, Top:=50, Height:=300)
    chartObj.Chart.SetSourceData pt.TableRange2
    chartObj.Chart.ChartType = xlColumnClustered
    chartObj.Chart.HasTitle = True
    chartObj.Chart.ChartTitle.Text = "Sales by Region and Category"
    
    MsgBox "Sales Summary PivotTable and Chart created successfully!", vbInformation

End Sub
