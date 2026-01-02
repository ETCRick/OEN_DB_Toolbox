Option Strict Off
Imports System.IO
Imports System.Net
Imports System.Windows.Forms
Imports DocumentFormat.OpenXml
Imports DocumentFormat.OpenXml.Packaging
Imports DocumentFormat.OpenXml.Wordprocessing
Imports Microsoft.Office.Interop.Word

'Imports EPPLUS
Imports OfficeOpenXml
Imports OfficeOpenXml.LoadFunctions
Imports OfficeOpenXml.Style
Imports OpenXmlPowerTools
Imports A = DocumentFormat.OpenXml.Drawing
Imports DW = DocumentFormat.OpenXml.Drawing.Wordprocessing
Imports PIC = DocumentFormat.OpenXml.Drawing.Pictures
Imports W = DocumentFormat.OpenXml.Wordprocessing


Public Class Form2
    Public Shared MfilePath As String
    Public fileopen As Boolean = False
    Public sheetName As String = "Master"
    Public strToday As String = "REVISED " & Date.Now.ToString("MM/dd/yyy") & " CALLSIGN"
    Public dtALL As System.Data.DataTable
    Public dTemp As System.Data.DataTable
    Public dtOR As System.Data.DataTable
    Public dtABSC As System.Data.DataTable
    Public tblIdx As Integer = 0
    Public wtRows As Integer = 0
    Public pgRows As Integer = 62 ' number of table rows per column
    Public y As Integer = -1
    Public PaulsRosterLoc As String = "C:\\OEN\PaulsCondensedRoster.docx"
    Public dirty As Boolean = False


    Private Sub Form2_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        ' Do not run runtime-only initialization when Visual Studio designer instantiates the form
        If Me.DesignMode OrElse System.ComponentModel.LicenseManager.UsageMode = System.ComponentModel.LicenseUsageMode.Designtime Then
            Return
        End If

        ExcelPackage.License.SetNonCommercialPersonal("Richard Chism")
        If Form1.dTbl Is Nothing Then
            MessageBox.Show("Please select the .XLSM data input file.", "OEN Master Database Tool", MessageBoxButtons.OK, MessageBoxIcon.Information)
            If Not fileopen Then OpenFile()
        End If
    End Sub

    Public Sub OpenFile()
        Dim openFileDialog1 As New OpenFileDialog()

        ' Set filter for Excel files
        openFileDialog1.Filter = "Excel Files|*.xlsx;*.xlsm;*.xlsb"
        openFileDialog1.Title = "Select an Excel File"

        If openFileDialog1.ShowDialog() = DialogResult.OK Then
            MfilePath = openFileDialog1.FileName
            ' Now you have the file path, you can use EPPlus to work with it
            ' Call a function to process the Excel file using EPPlus
            'dtALL = SheetToDataTable("Master", True, True)
            openFileDialog1.Dispose()
            fileopen = True

            Try
                ' Load and populate dtALL and Form1.dTbl immediately
                ExcelSheetToDataTable("Master", True)
            Catch ex As Exception
                MessageBox.Show("Failed to load 'Master' sheet: " & ex.Message)
                fileopen = False
            End Try
        End If

    End Sub

    Public Sub ExcelSheetToDataTable(sheetName As String, Optional hasHeader As Boolean = True)
        ' CREATES dtALL AND Form1.dTbl
        'Dim dt As System.Data.DataTable()
        Dim fi As New FileInfo(MfilePath)
        Dim j As Integer
        Dim str1 As String
        Dim dr As System.Data.DataRow

        If Not fi.Exists Then
            Throw New Exception("File " & MfilePath & " Does Not Exist")
        End If

        Using package As New ExcelPackage(fi)
            Dim worksheet As ExcelWorksheet = package.Workbook.Worksheets(sheetName)
            Dim i As Integer
            Dim colName As String
            Dim clmn As ExcelRangeColumn
            If worksheet Is Nothing Then
                Throw New Exception("Worksheet " & sheetName & " Not Found")
            End If

            Form1.dTbl = New System.Data.DataTable("Callers")
            dtALL = New System.Data.DataTable("ALL")  ' 'holds all data, including sk and invalid callsigns

            ' step through the worksheet columns, unhide them, and write headers to datatables
            For colIndex As Integer = 1 To worksheet.Dimension.End.Column
                clmn = worksheet.Columns(colIndex)
                clmn.Hidden = False
                colName = Trim(worksheet.Cells(1, colIndex).Value)
                If colIndex = 3 Then
                    Form1.dTbl.Columns.Add(New DataColumn("Revised " & Today.ToString("M-dd-yy") & "Callsign", GetType(String)))
                    dtALL.Columns.Add(New DataColumn("Revised " & Today.ToString("M-dd-yy") & "Callsign", GetType(String)))
                ElseIf colIndex = 9 Then
                    Form1.dTbl.Columns.Add(New DataColumn("MEMBER NUMBER", GetType(Integer)))
                    dtALL.Columns.Add(New DataColumn("MEMBER NUMBER", GetType(Integer)))
                ElseIf colIndex = 10 Then
                    Form1.dTbl.Columns.Add(New DataColumn("MEMBER # DATE ISSUED", GetType(String)))
                    dtALL.Columns.Add(New DataColumn("MEMBER # DATE ISSUED", GetType(String)))
                Else
                    Form1.dTbl.Columns.Add(New DataColumn(colName, GetType(String)))
                    dtALL.Columns.Add(New DataColumn(colName, GetType(String)))
                End If
            Next
            Dim epochDate As DateTime = New DateTime(1899, 12, 30)

            For j = 2 To worksheet.Dimension.Rows
                ' if there is a blank callsign, quit
                If Len(worksheet.Cells(j, 3).Value) <> 0 Then
                    dtALL.Rows.Add() ' Add a new row to the datatable
                    If StrComp(worksheet.Cells(j, 11).Value, "SK") <> 0 And Len(worksheet.Cells(j, 2).Value) < 5 Then
                        Form1.dTbl.Rows.Add() ' Add a new row to the datatable
                    End If


                    For i = 1 To worksheet.Columns.Count
                        str1 = worksheet.Cells(j, i).Value ' Get the value from the cell, handle nulls
                        If str1 Is Nothing Then
                            str1 = "" ' Handle null values
                        Else
                            str1 = Trim(str1.ToString()) ' Convert to string and trim whitespace
                        End If
                        If i = 9 Then
                            If IsNumeric(str1) Then
                                dtALL.Rows(dtALL.Rows.Count - 1).Item(i - 1) = CInt(str1)  ' member # is integer
                                If StrComp(worksheet.Cells(j, 11).Value, "SK") <> 0 And Len(worksheet.Cells(j, 2).Value) < 5 Then Form1.dTbl.Rows(Form1.dTbl.Rows.Count - 1).Item(i - 1) = CInt(str1)
                            Else
                                dtALL.Rows(dtALL.Rows.Count - 1).Item(i - 1) = DBNull.Value ' If not numeric, set to DBNull
                                If StrComp(worksheet.Cells(j, 11).Value, "SK") <> 0 And Len(worksheet.Cells(j, 2).Value) < 5 Then Form1.dTbl.Rows(Form1.dTbl.Rows.Count - 1).Item(i - 1) = DBNull.Value ' If not numeric, set to DBNull
                            End If
                        ElseIf i = 10 Then
                            dtALL.Rows(dtALL.Rows.Count - 1).Item(i - 1) = str1
                            If StrComp(worksheet.Cells(j, 11).Value, "SK") <> 0 And Len(worksheet.Cells(j, 2).Value) < 5 Then Form1.dTbl.Rows(Form1.dTbl.Rows.Count - 1).Item(i - 1) = str1
                        ElseIf i = 15 Then
                            Dim dys As Integer = 0
                            Dim myDate As DateTime = Nothing
                            If Integer.TryParse(str1, dys) Then
                                myDate = DateTime.FromOADate(dys)
                                str1 = myDate.ToShortDateString()
                            End If
                            dtALL.Rows(dtALL.Rows.Count - 1).Item(i - 1) = str1
                            If StrComp(worksheet.Cells(j, 11).Value, "SK") <> 0 And Len(worksheet.Cells(j, 2).Value) < 5 Then Form1.dTbl.Rows(Form1.dTbl.Rows.Count - 1).Item(i - 1) = str1
                        Else
                            dtALL.Rows(dtALL.Rows.Count - 1).Item(i - 1) = str1  ' member # is integer
                            If StrComp(worksheet.Cells(j, 11).Value, "SK") <> 0 And Len(worksheet.Cells(j, 2).Value) < 5 Then Form1.dTbl.Rows(Form1.dTbl.Rows.Count - 1).Item(i - 1) = str1
                        End If
                    Next
                End If
            Next
            Form1.dTbl.Columns(2).ColumnName = strToday
            dtALL.Columns(2).ColumnName = strToday

            dr = Nothing

        End Using
    End Sub

    Private Sub btnLookup_Click(sender As Object, e As EventArgs) Handles btnLookup.Click
        Hide()
        NewAddForm.Show()
    End Sub

    Private Sub btnUpdate_ClickC(sender As Object, e As EventArgs) Handles btnUpdate.Click
        ' This will update the sheets in the Master database for distribution in the new month.
        ' Update date in callsign column to today
        ' Generate new subsheets (Master Sort Suffix, Active by City, Active by Suffix, SK, Members, etc.)
        If Not fileopen Then OpenFile()
        dtALL.Columns(2).ColumnName = strToday
        dtALL.AcceptChanges()
        Form1.SaveData(dtALL, "Master")
        Form1.SaveData(dtALL, "Master Sort Suffix")  ' Call the SaveData function to save the current data
        MSSC_Create()  ' Creates the "Master Sort State, City" sheet
        ABS_Create()  ' creates the "Active by Suffix" and "Active by State, City" sheets
        SK_Create()  '
        ImportExcelRowsToDataTable(MfilePath, "Master", "Member List") ' creates "Member List" sheet
        'MBR_Create()
        XVLookup_Create()  ' creates the "XVLookup Tool" sheet
        MessageBox.Show("Rosters Updated For Distribution.", "Update Complete", MessageBoxButtons.OK)
    End Sub

    Private Sub btnRosters_Click(sender As Object, e As EventArgs) Handles btnRosters.Click
        ' This will create the rosters in Word and PDF format for the new month.
        'MessageBox.Show("Not Implemented Yet. This will create the rosters In Word And PDF format For the New month.", "Create Rosters", MessageBoxButtons.OK)
        ' ***** check date in callsign column to ensure updated *****
        EricsNewRoster(sender, e)  ' CREATES ERIC'S ROSTER
        EricsNewRoster(sender, e, "PAULS", False) ' CREATES PAUL'S ROSTER, no colors
        ' PaulsCondensedRoster(sender, e)
    End Sub

    Public Sub MSSC_Create()
        'MASTER SORT STATE, CITY
        ' sort order:
        'OREGON ACTIVE BY CITY THEN BY SUFFIX
        '                                        > (SAME AS ACTIVE BY CITY)
        'OTHERS ACTIVE BY STATE THEN BY SUFFIX

        'THEN INACTIVE BY STATE, THEN BY SUFFIX
        'THEN SK BY STATE, THEN BY SUFFIX
        ' ------------------------

        Dim dtInact As System.Data.DataTable
        Dim dtSK As System.Data.DataTable
        Dim rw As System.Data.DataRow
        Dim dtNotOR As System.Data.DataTable
        Dim currentCity As String = ""
        Dim currentState As String = ""
        Dim dTemp As System.Data.DataTable = Form1.dTbl.Clone

        dTemp.Clear()
        dTemp = Form1.dTbl.Copy() ' Copy the data from dtALL to dTemp
        dTemp.Columns.Add("SH CITY", GetType(String)).SetOrdinal(2)
        'dTemp.Columns.RemoveAt(dTemp.Columns.Count - 1) ' Remove the last column (which is the empty one))
        dTemp.AcceptChanges()
        dtOR = dTemp.Clone()
        dtInact = dTemp.Clone() ' Clone the structure of the original datatable
        dtSK = dTemp.Clone() ' Clone the structure of the original datatable
        dtNotOR = dTemp.Clone()




        For z As Integer = 0 To dTemp.Rows.Count - 1
            rw = dTemp.Rows(z) ' Get the current row
            If rw.Item(9) Is Nothing Then rw.Item(9) = DBNull.Value
            If (Len(rw.Item(0).ToString) > 0) And (Len(rw.Item(0).ToString) < 5) Then
                If StrComp(Trim(rw.Item(11).ToString), "ACT") = 0 Then
                    If StrComp(rw.Item(7).ToString, "Or") = 0 Then
                        dtOR.ImportRow(rw)
                    Else
                        dtNotOR.ImportRow(rw)
                    End If
                ElseIf StrComp(Trim(rw.Item(11).ToString), "INACT") = 0 Then
                    rw.Item(1) = rw.Item(7) ' Copy the state to the new column
                    rw.Item(2) = rw.Item(6) ' Copy the city to the new column
                    dtInact.ImportRow(rw) ' Import the row if the status is "INACT"
                ElseIf StrComp(Trim(rw.Item(11).ToString), "SK") = 0 Then
                    rw.Item(1) = rw.Item(7) ' Copy the state to the new column
                    rw.Item(2) = rw.Item(6) ' Copy the city to the new column
                    dtSK.ImportRow(rw) ' Import the row if the status is "SK"
                End If
            End If
        Next
        dtOR.AcceptChanges()
        dtOR.DefaultView.Sort = "ST ASC, CITY ASC, SUF ASC"
        dtOR = dtOR.DefaultView.ToTable()

        'Do not repeat state and city
        RemoveDuplicates(dtOR)

        dtNotOR.AcceptChanges()
        dtNotOR.DefaultView.Sort = "ST ASC, SUF ASC"
        dtNotOR = dtNotOR.DefaultView.ToTable()

        currentCity = ""
        currentState = ""
        ' DO NOT REPEAT STATE AND CITY
        RemoveDuplicates(dtNotOR)

        dtNotOR.AcceptChanges()
        dtOR.Merge(dtNotOR) ' Merge the two datatables
        'Form3.DGV2.DataSource = dtABSC


        dtInact.DefaultView.Sort = "ST ASC, SUF ASC"
        dtInact = dtInact.DefaultView.ToTable()
        dtInact.AcceptChanges()


        Form1.SaveData(dtOR, "Master Sort State, City")  ' Call the SaveData function to save the current data
        Form1.SaveData(dtOR, "Active by State, City") ' Create the Active by State, City sheet


        dtSK.AcceptChanges()
        dtSK.DefaultView.Sort = "ST ASC, SUF ASC"
        dtSK = dtSK.DefaultView.ToTable()
        dtSK.AcceptChanges()
        dtInact.Merge(dtSK) ' Merge the two datatables
        RemoveDuplicates(dtInact)
        Form1.ExportDataTableToExcel(dtInact, MfilePath)


    End Sub

    Private Function Create_dtSC(Optional hasHeader As Boolean = True) As System.Data.DataTable
        Dim filteredDt As System.Data.DataTable
        Dim dtOther As System.Data.DataTable
        ' Dim filePath As String = "YourExcelFile.xlsx"
        ' Dim worksheetName As String = "Sheet1"
        Dim filterColumnIndex As Integer = 7 ' Column G (1-based index)
        Dim filterValue As String = "OR"
        Dim ch As Char

        filteredDt = New System.Data.DataTable()
        dtOther = filteredDt.Clone

        Using package As New ExcelPackage(New FileInfo("C:\\OEN\GOLDEN DATABASE\OEN MASTER.xlsm"))
            Dim worksheet As ExcelWorksheet = package.Workbook.Worksheets("Active By Suffix")
            Dim str1 As String
            Dim lastChar As Char
            If worksheet IsNot Nothing Then
                Dim startRow As Integer = 2 ' header is in row 1, start data from row 2
                ' Define columns in the filtered DataTable
                For col As Integer = 1 To 7
                    ' Copy headers
                    filteredDt.Columns.Add(worksheet.Cells(1, col).Text, GetType(String))
                    dtOther.Columns.Add(worksheet.Cells(1, col).Text, GetType(String))
                Next

                For rowNum As Integer = startRow To worksheet.Dimension.End.Row
                    Dim cellValue As Object = worksheet.Cells(rowNum, filterColumnIndex).Value
                    If cellValue IsNot Nothing AndAlso cellValue.ToString() = filterValue Then
                        Dim newRow As System.Data.DataRow = filteredDt.NewRow()
                        For colNum As Integer = 1 To 7
                            Dim val = worksheet.Cells(rowNum, colNum).Value
                            If val Is Nothing OrElse String.IsNullOrWhiteSpace(val.ToString()) Then
                                newRow(colNum - 1) = ""
                            Else
                                newRow(colNum - 1) = val.ToString().Trim()
                            End If
                        Next

                        ' remove trailing digit from suffix, if present
                        str1 = newRow(1).ToString  ' suffix column
                        If Len(str1) > 1 Then
                            lastChar = str1(str1.Length - 1)
                            If Char.IsDigit(lastChar) Then  ' the last character is a digit
                                ' If the last character is a digit, remove it
                                newRow(1) = str1.Substring(0, str1.Length - 1)
                                ' Otherwise, keep the original string
                            End If
                        End If

                        filteredDt.Rows.Add(newRow)

                    Else Dim cellVal As Object = worksheet.Cells(rowNum, filterColumnIndex).Value
                        If cellVal IsNot Nothing Then
                            Dim newRow2 As System.Data.DataRow = dtOther.NewRow()
                            For colNum As Integer = 1 To 7
                                Dim val2 = worksheet.Cells(rowNum, colNum).Value
                                If val2 Is Nothing OrElse String.IsNullOrWhiteSpace(val2.ToString()) Then
                                    newRow2(colNum - 1) = ""
                                Else
                                    newRow2(colNum - 1) = val2.ToString().Trim()
                                End If
                            Next

                            ' remove trailing digit from suffix, if present
                            str1 = newRow2(1).ToString  ' suffix column
                            If Len(str1) > 1 Then
                                lastChar = str1(str1.Length - 1)
                                If Char.IsDigit(lastChar) Then  ' the last character is a digit
                                    ' If the last character is a digit, remove it
                                    newRow2(1) = str1.Substring(0, str1.Length - 1)
                                    ' Otherwise, keep the original string
                                End If
                            End If

                            ' Split WA into 4 parts based on suffix
                            If StrComp(newRow2(6).ToString, "WA") = 0 Then
                                ch = newRow2(1).ToString(0)
                                If ch <= "F"c Then
                                    newRow2(6) = "WA A-F"
                                ElseIf ch > "F"c AndAlso ch <= "M"c Then
                                    newRow2(6) = "WA G-M"
                                ElseIf ch > "M"c AndAlso ch <= "T"c Then
                                    newRow2(6) = "WA N-T"
                                ElseIf ch > "T"c AndAlso ch <= "Z"c Then
                                    newRow2(6) = "WA U-Z"
                                End If
                            End If
                            dtOther.Rows.Add(newRow2)

                            'newRow2.Item(colNum - 1) = worksheet.Cells(rowNum, colNum).Value
                        End If
                    End If
                Next
            End If

        End Using

        filteredDt.AcceptChanges()
        dtOther.AcceptChanges()

        'For x As Integer = filteredDt.Rows.Count - 1 To 1 Step -1
        '    If StrComp(filteredDt.Rows(x).Item(6).ToString, "OR") <> 0 Then
        '        filteredDt.Rows(x).Delete()
        '    End If
        'Next

        'For x As Integer = dtOther.Rows.Count - 1 To 1 Step -1
        '    If StrComp(filteredDt.Rows(x).Item(6).ToString, "OR") = 0 Then
        '        dtOther.Rows(x).Delete()
        '    End If
        'Next


        Dim dv As DataView
        Dim dvw As DataView

        dv = New DataView(filteredDt)
        dv.Sort = "CITY ASC, SUF ASC"
        filteredDt = dv.ToTable
        filteredDt.AcceptChanges()

        dvw = New DataView(dtOther)
        dvw.Sort = "ST ASC, SUF ASC"
        dtOther = dvw.ToTable
        dtOther.AcceptChanges()

        ' ********* debugging
        'Dim tdebug As DataTable
        'tdebug = filteredDt.Clone

        'For x As Integer = 0 To 5
        '    ' Dim rdebug As DataRow = filteredDt.NewRow
        '    tdebug.ImportRow(filteredDt(x))
        'Next
        'tdebug.AcceptChanges()
        'tdebug.Merge(dtOther)
        'tdebug.AcceptChanges()

        'Form3
        '.DGV1.DataSource = tdebug
        'Form3.DGV1.Update()
        'Form3.Show()
        'Return tdebug
        '***************

        'Form3.DGV1.DataSource = filteredDt
        'Form3.DGV2.DataSource = dtOther
        'Form3.Show()

        filteredDt.Merge(dtOther)
        filteredDt.AcceptChanges()
        Return filteredDt
    End Function



    Private Sub RemoveDuplicates(dTbl As System.Data.DataTable)
        Dim rw As System.Data.DataRow
        Dim currentCity As String = ""
        Dim currentState As String = ""
        For z As Integer = 0 To dTbl.Rows.Count - 1
            rw = dTbl.Rows(z) ' Get the current row
            If StrComp(Trim(rw.Item(7).ToString), currentState) = 0 Then
                rw.Item(1) = ""
            Else
                rw.Item(1) = rw.Item(7) ' Copy the state to the new column
                currentState = Trim(rw.Item(7).ToString)
            End If
            If StrComp(Trim(rw.Item(6).ToString), currentCity) = 0 Then
                rw.Item(2) = ""
            Else
                rw.Item(2) = rw.Item(6) ' Copy the city to the new column
                currentCity = Trim(rw.Item(6).ToString)
            End If
        Next
    End Sub

    Private Sub ABS_Create()
        Dim dtABS As System.Data.DataTable
        Dim rw As System.Data.DataRow
        dtABS = Form1.dTbl.Clone() ' Clone the structure of the original datatable
        'dtABS.Clear()
        For z As Integer = 2 To Form1.dTbl.Rows.Count - 1
            rw = Form1.dTbl.Rows(z) ' Get the current row
            If StrComp(rw.Item(10).ToString, "ACT") = 0 Then
                dtABS.ImportRow(rw) ' Import the row if the status is "ACT"
            End If
        Next
        'MessageBox.Show(dtABS.Columns(2).ColumnName)
        Form1.SaveData(dtABS, "Active by Suffix")  ' Call the SaveData function to save the current data
        dtABS.Clear()
        dtABS = Nothing
    End Sub

    Private Sub SK_Create()
        Dim rw As System.Data.DataRow
        Dim dtSK As System.Data.DataTable

        dtSK = dtALL.Clone() ' Clone the structure of the original datatable
        'dtSK.Clear()
        For z As Integer = 2 To dtALL.Rows.Count - 1
            rw = dtALL.Rows(z) ' Get the current row
            Try
                If StrComp(Trim(rw.Item(10).ToString), "SK") = 0 Then
                    dtSK.ImportRow(rw) ' Import the row if the status is "SK"
                End If
            Catch
                MessageBox.Show(rw.Item(10))
            End Try

        Next
        dtSK.AcceptChanges()
        Form1.SaveData(dtSK, "Silent Key")  ' Call the SaveData function to save the current data
        dtSK.Clear()
        dtSK = Nothing
    End Sub


    ' Fix SaveData: ensure FileInfo, Save called
    Public Sub SaveData(dT As System.Data.DataTable, dSht As String)
        Dim fi = New FileInfo(Form1.Mfile)
        Using pck As New ExcelPackage(fi)
            Try
                If pck.Workbook.Worksheets(dSht) IsNot Nothing Then
                    pck.Workbook.Worksheets.Delete(dSht)
                End If
                Dim ws = pck.Workbook.Worksheets.Add(dSht)
                ws.Cells("A1").LoadFromDataTable(dT, True)
                ws.Cells.AutoFitColumns()
                pck.Save() ' <-- ensure changes are written
            Catch ex As Exception
                MessageBox.Show($"SaveData failed: {ex.Message}")
                Throw
            End Try
        End Using
    End Sub

    Public Shared Function SheetToDataTable(sheetName As String, Optional hasHeader As Boolean = True, Optional includeSK As Boolean = False) As System.Data.DataTable
        Dim dt As System.Data.DataTable = New System.Data.DataTable()
        Dim filePath As String = Form1.Mfile
        Dim fi = New FileInfo(filePath)
        If Not fi.Exists OrElse fi.Length = 0 Then
            Throw New FileNotFoundException($"Excel file missing or empty: {filePath}")
        End If

        Try
            Using package As New ExcelPackage(fi)
                If package.Workbook Is Nothing OrElse Not package.Workbook.Worksheets.Any() Then
                    Throw New InvalidDataException("Workbook is empty or not a valid OpenXML Excel file.")
                End If
                Dim worksheet = package.Workbook.Worksheets(sheetName)
                If worksheet Is Nothing Then Throw New ArgumentException($"Worksheet '{sheetName}' not found.")
                Dim xlstartRow As Integer = If(hasHeader, 2, 1) ' Start from row 2 if header exists, otherwise row 1
                Dim xlendRow As Integer = worksheet.Dimension.End.Row
                Dim xlstartCol As Integer = worksheet.Dimension.Start.Column
                Dim xlendCol As Integer = worksheet.Dimension.End.Column

                ' Create DataTable columns
                For col As Integer = xlstartCol - 1 To xlendCol - 1
                    Dim columnName As String
                    If hasHeader Then
                        ' Use header text from the first row
                        columnName = worksheet.Cells(1, col + 1).Text
                        If String.IsNullOrWhiteSpace(columnName) Then
                            columnName = $"Column{col + 1}" ' Provide a default if header is empty
                        End If
                    Else
                        columnName = $"Column{col + 1}"
                    End If
                    dt.Columns.Add(columnName)
                Next

                ' Populate DataTable rows
                For row As Integer = xlstartRow To xlendRow
                    Dim dr As System.Data.DataRow = dt.NewRow()
                    For col As Integer = xlstartCol To xlendCol
                        Dim cellValue As Object = worksheet.Cells(row, col).Value

                        ' Handle null/empty values
                        If cellValue Is Nothing OrElse String.IsNullOrWhiteSpace(cellValue.ToString()) Then
                            dr(col - 1) = DBNull.Value ' Assign DBNull for null or empty cells
                        Else
                            dr(col - 1) = cellValue
                        End If
                    Next
                    dt.Rows.Add(dr)
                Next
            End Using
        Catch ex As Xml.XmlException
            Throw New InvalidDataException("Excel file appears corrupted or not a valid .xlsx/.xlsm package.", ex)
        End Try

        Return dt
    End Function


    Public Sub ImportExcelRowsToDataTable(filePath As String, sheetName As String, outsheet As String)
        Dim val
        Dim memberNum As Integer
        Dim dt As System.Data.DataTable = New System.Data.DataTable()
        Using package As New ExcelPackage(New FileInfo(filePath))
            Dim worksheet As ExcelWorksheet = package.Workbook.Worksheets(sheetName)

            If worksheet Is Nothing Then
                Throw New Exception($"Worksheet '{sheetName}' not found.")
            End If

            ' Add columns to the DataTable based on the first selected row (assuming headers are in the first selected row)
            For col As Integer = 1 To worksheet.Dimension.End.Column
                dt.Columns.Add(worksheet.Cells(1, col).Text)
            Next
            dt.Columns(8).DataType = GetType(Integer) ' Set MEMBER NUMBER column to Integer type    

            ' Populate the DataTable with data from the selected rows
            For row As Integer = 2 To worksheet.Dimension.End.Row ' Start from the row after headers
                Dim dr As System.Data.DataRow = dt.NewRow()
                For col As Integer = 1 To worksheet.Dimension.End.Column
                    If col = 9 Then    ' Handle MEMBER NUMBER as Integer
                        val = worksheet.Cells(row, col).Value
                        If val IsNot Nothing AndAlso Integer.TryParse(val.ToString(), memberNum) AndAlso memberNum > 0 Then
                            dr(col - 1) = CInt(memberNum)
                        Else
                            dr(col - 1) = DBNull.Value ' or handle invalid MEMBER NUMBER as needed
                        End If
                    Else
                        dr(col - 1) = worksheet.Cells(row, col).Text
                    End If
                Next
                val = worksheet.Cells(row, 9).Value
                If val IsNot Nothing AndAlso Integer.TryParse(val.ToString(), memberNum) AndAlso Len(memberNum) > 0 Then
                    dr(8) = CInt(dr(8))
                    dt.Rows.Add(dr)
                End If
            Next

            Dim dv As New DataView(dt)

            dv.Sort = $"{"MEMBER NUMBER"} {"ASC"}" ' e.g., "ColumnName ASC" or "ColumnName DESC"
            dt = dv.ToTable()
        End Using

        Form1.SaveData(dt, outsheet)  ' Call the SaveData function to save the current data


    End Sub



    Private Sub XVLookup_Create()

        'Dim fname As String = Form1.newDistFile
        Dim package As ExcelPackage = New ExcelPackage(MfilePath)
        Dim r As Integer
        If WorksheetExists(MfilePath, "XVLookup Tool") Then
            package.Workbook.Worksheets.Delete("XVLookup Tool")
        End If


        If WorksheetExists(MfilePath, "Master Sort State, City") = False Then
            MessageBox.Show("Master Sort State, City worksheet does not exist in the workbook.", "Error", MessageBoxButtons.OK, MessageBoxIcon.Error)
            Exit Sub
        End If

        '   Using package
        Dim str As String = "Master Sort State, City"
        Dim sourceWs As ExcelWorksheet = package.Workbook.Worksheets(str)

        Dim destWs As ExcelWorksheet = package.Workbook.Worksheets.Add("XVLookup Tool")
        r = sourceWs.Dimension.End.Row
        ' Define the source range to copy (e.g., A1:B3 from SourceSheet)
        Dim sourceRange As ExcelRange = sourceWs.Cells("A1:Q" & r)

        ' Copy the source range to a destination in DestinationSheet (e.g., starting at C5)
        ' Only one cell is needed for the destination as the size of the source range determines the copied size.
        sourceRange.Copy(destWs.Cells("A1"))
        '  End Using


        'On Error Resume Next

        Dim worksheet As ExcelWorksheet = package.Workbook.Worksheets("XVLookup Tool")

        ' SET HEADER ROW
        worksheet.Cells("S1").Value = "D1"
        worksheet.Cells("T1").Value = "D2"
        worksheet.Cells("U1").Value = "D3"
        worksheet.Cells("V1").Value = "D4"
        worksheet.Cells("W1").Value = "D5"
        worksheet.Cells("X1").Value = "D6"
        worksheet.Cells("Y1").Value = "MONTH TOTAL"

        worksheet.Cells(1, 26).Value = "DATE 1 SUFFIX"
        worksheet.Cells(1, 37).Value = "DATE 2 SUFFIX"
        worksheet.Cells(1, 48).Value = "DATE 3 SUFFIX"
        worksheet.Cells(1, 59).Value = "DATE 4 SUFFIX"
        worksheet.Cells(1, 70).Value = "DATE 5 SUFFIX"
        worksheet.Cells(1, 81).Value = "DATE 6 SUFFIX"

        For i As Integer = 27 To 82 Step 11
            worksheet.Cells(1, i).Value = strToday
            worksheet.Cells(1, i + 1).Value = "NAME"
            worksheet.Cells(1, i + 2).Value = "CITY"
            worksheet.Cells(1, i + 3).Value = "STATE"
            worksheet.Cells(1, i + 4).Value = "LINKED"
            worksheet.Cells(1, i + 5).Value = "MEMBER NUMBER"
            worksheet.Cells(1, i + 6).Value = "ROSTER STATUS"
            worksheet.Cells(1, i + 7).Value = "LICENSE STATUS"
            worksheet.Cells(1, i + 8).Value = "NOTES"
        Next

        Dim rowRange As ExcelRange = worksheet.Cells(1, 19, 1, 25)
        worksheet.View.FreezePanes(2, 1)
        rowRange.Style.Fill.PatternType = ExcelFillStyle.Solid
        rowRange.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightGreen)
        ' rowRange.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.Goldenrod)

        ' Dim rowRange As ExcelRange = worksheet.Cells(rowNumber, startcol, rowNumber, endcol)
        rowRange.Style.Fill.PatternType = ExcelFillStyle.Solid
        rowRange.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.Goldenrod)

        For k As Integer = 26 To 81 Step 11
            rowRange = worksheet.Cells(1, k, 1, k)
            rowRange.Style.Fill.PatternType = ExcelFillStyle.Solid
            rowRange.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.LightBlue)
            rowRange = worksheet.Cells(1, k + 1, 1, k + 9)
            rowRange.Style.Fill.PatternType = ExcelFillStyle.Solid
            rowRange.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.Yellow)
            ' SetRowBackgroundColor(worksheet, 1, k, k, System.Drawing.Color.LightBlue)
            ' SetRowBackgroundColor(worksheet, 1, k + 1, k + 9, Color.Yellow)
        Next
        worksheet.Rows(1).Style.WrapText = True
        worksheet.Cells.Style.VerticalAlignment = Bottom
        worksheet.Cells.Style.HorizontalAlignment = HorizontalAlignment.Center
        'worksheet.Columns.AutoFit()
        worksheet.Columns(1).Width = 6
        worksheet.Columns(2).Width = 5
        worksheet.Columns(3).Width = 17
        worksheet.Columns(4).Width = 11
        worksheet.Columns(5).Width = 15
        worksheet.Columns(6).Width = 10
        worksheet.Columns(7).Width = 6
        worksheet.Columns(8).Width = 11
        worksheet.Columns(9).Width = 10
        worksheet.Columns(10).Width = 10 ' J

        worksheet.Columns(11).Width = 10
        worksheet.Columns(12).Width = 10 ' L
        worksheet.Columns(13).Width = 10 ' M
        worksheet.Columns(14).Width = 10
        worksheet.Columns(15).Width = 10
        worksheet.Columns(16).Width = 10
        worksheet.Columns(17).Width = 50 ' Q
        worksheet.Columns(18).Width = 5
        worksheet.Columns(19).Width = 4 ' D1
        worksheet.Columns(20).Width = 4
        worksheet.Columns(21).Width = 4
        worksheet.Columns(22).Width = 4
        worksheet.Columns(23).Width = 4
        worksheet.Columns(24).Width = 4 ' D6
        worksheet.Columns(25).Width = 9
        worksheet.Columns(26).Width = 10

        worksheet.Columns(27).Width = 17
        worksheet.Columns(28).Width = 14
        worksheet.Columns(29).Width = 18
        worksheet.Columns(30).Width = 8
        worksheet.Columns(31).Width = 11
        worksheet.Columns(32).Width = 10
        worksheet.Columns(33).Width = 10
        worksheet.Columns(34).Width = 10
        worksheet.Columns(35).Width = 50 ' AI
        worksheet.Columns(36).Width = 5

        worksheet.Columns(37).Width = 10
        worksheet.Columns(38).Width = 17
        worksheet.Columns(39).Width = 14  ' AM
        worksheet.Columns(40).Width = 18
        worksheet.Columns(41).Width = 8
        worksheet.Columns(42).Width = 11
        worksheet.Columns(43).Width = 10
        worksheet.Columns(44).Width = 10
        worksheet.Columns(45).Width = 10 ' AS
        worksheet.Columns(46).Width = 50
        worksheet.Columns(47).Width = 5  ' AU

        worksheet.Columns(48).Width = 10
        worksheet.Columns(49).Width = 17
        worksheet.Columns(50).Width = 14
        worksheet.Columns(51).Width = 18
        worksheet.Columns(52).Width = 8
        worksheet.Columns(53).Width = 11
        worksheet.Columns(54).Width = 10
        worksheet.Columns(55).Width = 10
        worksheet.Columns(56).Width = 10
        worksheet.Columns(57).Width = 50
        worksheet.Columns(58).Width = 5 ' BF

        worksheet.Columns(59).Width = 10
        worksheet.Columns(60).Width = 17
        worksheet.Columns(61).Width = 14
        worksheet.Columns(62).Width = 18
        worksheet.Columns(63).Width = 8
        worksheet.Columns(64).Width = 11
        worksheet.Columns(65).Width = 10
        worksheet.Columns(66).Width = 10
        worksheet.Columns(67).Width = 10
        worksheet.Columns(68).Width = 50
        worksheet.Columns(69).Width = 5 ' BQ

        worksheet.Columns(70).Width = 10
        worksheet.Columns(71).Width = 17
        worksheet.Columns(72).Width = 14
        worksheet.Columns(73).Width = 18
        worksheet.Columns(74).Width = 8
        worksheet.Columns(75).Width = 11
        worksheet.Columns(76).Width = 10
        worksheet.Columns(77).Width = 10
        worksheet.Columns(78).Width = 10
        worksheet.Columns(79).Width = 50
        worksheet.Columns(80).Width = 5 ' BQ

        worksheet.Columns(81).Width = 10
        worksheet.Columns(82).Width = 17
        worksheet.Columns(83).Width = 14
        worksheet.Columns(84).Width = 18
        worksheet.Columns(85).Width = 8
        worksheet.Columns(86).Width = 11
        worksheet.Columns(87).Width = 10
        worksheet.Columns(88).Width = 10
        worksheet.Columns(89).Width = 10
        worksheet.Columns(90).Width = 50
        worksheet.Columns(91).Width = 5 ' BQ

        r = worksheet.Dimension.End.Row
        For i As Integer = 2 To r
            worksheet.Cells(i, 27).Formula = "=IF(ISERROR(INDEX(D:D, MATCH(Z" & i & ", A:A, 0))), """", INDEX(D:D, MATCH(Z" & i & ", A:A, 0)))"
            worksheet.Cells(i, 28).Formula = "=IF(ISERROR(INDEX(E:E, MATCH(Z" & i & ", A:A, 0))), """", INDEX(E:E, MATCH(Z" & i & ", A:A, 0)))"
            Dim cell = worksheet.Cells(i, 29)
            cell.Formula = "=IF(ISERROR(INDEX(G:G, MATCH(Z" & i & ", A:A, 0))), """", INDEX(G:G, MATCH(Z" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 30)
            cell.Formula = "=IF(ISERROR(INDEX(H:H, MATCH(Z" & i & ", A:A, 0))), """", INDEX(H:H, MATCH(Z" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 31)
            cell.Formula = "=IF(ISERROR(INDEX(I:I, MATCH(Z" & i & ", A:A, 0))), """", INDEX(I:I, MATCH(Z" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 32)
            cell.Formula = "=IF(ISERROR(INDEX(J:J, MATCH(Z" & i & ", A:A, 0))), """", INDEX(J:J, MATCH(Z" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 33)
            cell.Formula = "=IF(ISERROR(INDEX(L:L, MATCH(Z" & i & ", A:A, 0))), """", INDEX(L:L, MATCH(Z" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 34)
            cell.Formula = "=IF(ISERROR(INDEX(M:M, MATCH(Z" & i & ", A:A, 0))), """", INDEX(M:M, MATCH(Z" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 35)
            cell.Formula = "=IF(ISERROR(INDEX(Q:Q, MATCH(Z" & i & ", A:A, 0))), """", INDEX(Q:Q, MATCH(Z" & i & ", A:A, 0)))"

            cell = worksheet.Cells(i, 38)
            cell.Formula = "=IF(ISERROR(INDEX(D:D, MATCH(AK" & i & ", A:A, 0))), """", INDEX(D:D, MATCH(AK" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 39)
            cell.Formula = "=IF(ISERROR(INDEX(E:E, MATCH(AK" & i & ", A:A, 0))), """", INDEX(E:E, MATCH(AK" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 40)
            cell.Formula = "=IF(ISERROR(INDEX(G:G, MATCH(AK" & i & ", A:A, 0))), """", INDEX(G:G, MATCH(AK" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 41)
            cell.Formula = "=IF(ISERROR(INDEX(H:H, MATCH(AK" & i & ", A:A, 0))), """", INDEX(H:H, MATCH(AK" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 42)
            cell.Formula = "=IF(ISERROR(INDEX(I:I, MATCH(AK" & i & ", A:A, 0))), """", INDEX(I:I, MATCH(AK" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 43)
            cell.Formula = "=IF(ISERROR(INDEX(J:J, MATCH(AK" & i & ", A:A, 0))), """", INDEX(J:J, MATCH(AK" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 44)
            cell.Formula = "=IF(ISERROR(INDEX(L:L, MATCH(AK" & i & ", A:A, 0))), """", INDEX(L:L, MATCH(AK" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 45)
            cell.Formula = "=IF(ISERROR(INDEX(M:M, MATCH(AK" & i & ", A:A, 0))), """", INDEX(M:M, MATCH(AK" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 46)
            cell.Formula = "=IF(ISERROR(INDEX(Q:Q, MATCH(AK" & i & ", A:A, 0))), """", INDEX(Q:Q, MATCH(AK" & i & ", A:A, 0)))"

            cell = worksheet.Cells(i, 49)
            cell.Formula = "=IF(ISERROR(INDEX(D:D, MATCH(AV" & i & ", A:A, 0))), """", INDEX(D:D, MATCH(AV" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 50)
            cell.Formula = "=IF(ISERROR(INDEX(E:E, MATCH(AV" & i & ", A:A, 0))), """", INDEX(E:E, MATCH(AV" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 51)
            cell.Formula = "=IF(ISERROR(INDEX(G:G, MATCH(AV" & i & ", A:A, 0))), """", INDEX(G:G, MATCH(AV" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 52)
            cell.Formula = "=IF(ISERROR(INDEX(H:H, MATCH(AV" & i & ", A:A, 0))), """", INDEX(H:H, MATCH(AV" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 53)
            cell.Formula = "=IF(ISERROR(INDEX(I:I, MATCH(AV" & i & ", A:A, 0))), """", INDEX(I:I, MATCH(AV" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 54)
            cell.Formula = "=IF(ISERROR(INDEX(J:J, MATCH(AV" & i & ", A:A, 0))), """", INDEX(J:J, MATCH(AV" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 55)
            cell.Formula = "=IF(ISERROR(INDEX(L:L, MATCH(AV" & i & ", A:A, 0))), """", INDEX(L:L, MATCH(AV" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 56)
            cell.Formula = "=IF(ISERROR(INDEX(M:M, MATCH(AV" & i & ", A:A, 0))), """", INDEX(M:M, MATCH(AV" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 57)
            cell.Formula = "=IF(ISERROR(INDEX(Q:Q, MATCH(AV" & i & ", A:A, 0))), """", INDEX(Q:Q, MATCH(AV" & i & ", A:A, 0)))"

            cell = worksheet.Cells(i, 60)
            cell.Formula = "=IF(ISERROR(INDEX(D:D, MATCH(BG" & i & ", A:A, 0))), """", INDEX(D:D, MATCH(BG" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 61)
            cell.Formula = "=IF(ISERROR(INDEX(E:E, MATCH(BG" & i & ", A:A, 0))), """", INDEX(E:E, MATCH(BG" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 62)
            cell.Formula = "=IF(ISERROR(INDEX(G:G, MATCH(BG" & i & ", A:A, 0))), """", INDEX(G:G, MATCH(BG" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 63)
            cell.Formula = "=IF(ISERROR(INDEX(H:H, MATCH(BG" & i & ", A:A, 0))), """", INDEX(H:H, MATCH(BG" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 64)
            cell.Formula = "=IF(ISERROR(INDEX(I:I, MATCH(BG" & i & ", A:A, 0))), """", INDEX(I:I, MATCH(BG" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 65)
            cell.Formula = "=IF(ISERROR(INDEX(J:J, MATCH(BG" & i & ", A:A, 0))), """", INDEX(J:J, MATCH(BG" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 66)
            cell.Formula = "=IF(ISERROR(INDEX(L:L, MATCH(BG" & i & ", A:A, 0))), """", INDEX(L:L, MATCH(BG" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 67)
            cell.Formula = "=IF(ISERROR(INDEX(M:M, MATCH(BG" & i & ", A:A, 0))), """", INDEX(M:M, MATCH(BG" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 68)
            cell.Formula = "=IF(ISERROR(INDEX(Q:Q, MATCH(BG" & i & ", A:A, 0))), """", INDEX(Q:Q, MATCH(BG" & i & ", A:A, 0)))"

            cell = worksheet.Cells(i, 71)
            cell.Formula = "=IF(ISERROR(INDEX(D:D, MATCH(BR" & i & ", A:A, 0))), """", INDEX(D:D, MATCH(BR" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 72)
            cell.Formula = "=IF(ISERROR(INDEX(E:E, MATCH(BR" & i & ", A:A, 0))), """", INDEX(E:E, MATCH(BR" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 73)
            cell.Formula = "=IF(ISERROR(INDEX(G:G, MATCH(BR" & i & ", A:A, 0))), """", INDEX(G:G, MATCH(BR" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 74)
            cell.Formula = "=IF(ISERROR(INDEX(H:H, MATCH(BR" & i & ", A:A, 0))), """", INDEX(H:H, MATCH(BR" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 75)
            cell.Formula = "=IF(ISERROR(INDEX(I:I, MATCH(BR" & i & ", A:A, 0))), """", INDEX(I:I, MATCH(BR" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 76)
            cell.Formula = "=IF(ISERROR(INDEX(J:J, MATCH(BR" & i & ", A:A, 0))), """", INDEX(J:J, MATCH(BR" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 77)
            cell.Formula = "=IF(ISERROR(INDEX(L:L, MATCH(BR" & i & ", A:A, 0))), """", INDEX(L:L, MATCH(BR" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 78)
            cell.Formula = "=IF(ISERROR(INDEX(M:M, MATCH(BR" & i & ", A:A, 0))), """", INDEX(M:M, MATCH(BR" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 79)
            cell.Formula = "=IF(ISERROR(INDEX(Q:Q, MATCH(BR" & i & ", A:A, 0))), """", INDEX(Q:Q, MATCH(BR" & i & ", A:A, 0)))"

            cell = worksheet.Cells(i, 82)
            cell.Formula = "=IF(ISERROR(INDEX(D:D, MATCH(CC" & i & ", A:A, 0))), """", INDEX(D:D, MATCH(CC" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 83)
            cell.Formula = "=IF(ISERROR(INDEX(E:E, MATCH(CC" & i & ", A:A, 0))), """", INDEX(E:E, MATCH(CC" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 84)
            cell.Formula = "=IF(ISERROR(INDEX(G:G, MATCH(CC" & i & ", A:A, 0))), """", INDEX(G:G, MATCH(CC" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 85)
            cell.Formula = "=IF(ISERROR(INDEX(H:H, MATCH(CC" & i & ", A:A, 0))), """", INDEX(H:H, MATCH(CC" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 86)
            cell.Formula = "=IF(ISERROR(INDEX(I:I, MATCH(CC" & i & ", A:A, 0))), """", INDEX(I:I, MATCH(CC" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 87)
            cell.Formula = "=IF(ISERROR(INDEX(J:J, MATCH(CC" & i & ", A:A, 0))), """", INDEX(J:J, MATCH(CC" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 88)
            cell.Formula = "=IF(ISERROR(INDEX(M:M, MATCH(CC" & i & ", A:A, 0))), """", INDEX(M:M, MATCH(CC" & i & ", A:A, 0)))"
            cell = worksheet.Cells(i, 90)
            cell.Formula = "=IF(ISERROR(INDEX(Q:Q, MATCH(CC" & i & ", A:A, 0))), """", INDEX(Q:Q, MATCH(CC" & i & ", A:A, 0)))"
        Next

        worksheet.Cells(r + 1, 19).Value = "D1"
        worksheet.Cells(r + 2, 19).Formula = "=SUM(S2:S" & r & ")"
        worksheet.Cells(r + 1, 20).Value = "D2"
        worksheet.Cells(r + 2, 20).Formula = "=SUM(T2:T" & r & ")"
        worksheet.Cells(r + 1, 21).Value = "D3"
        worksheet.Cells(r + 2, 21).Formula = "=SUM(U2:U" & r & ")"
        worksheet.Cells(r + 1, 22).Value = "D4"
        worksheet.Cells(r + 2, 22).Formula = "=SUM(V2:V" & r & ")"
        worksheet.Cells(r + 1, 23).Value = "D5"
        worksheet.Cells(r + 2, 23).Formula = "=SUM(W2:W" & r & ")"
        worksheet.Cells(r + 1, 24).Value = "D6"
        worksheet.Cells(r + 2, 24).Formula = "=SUM(X2:X" & r & ")"
        worksheet.Cells(r + 1, 25).Value = "MONTH TOTAL"
        worksheet.Cells(r + 2, 25).Formula = "=SUM(S" & r & ", T" & r & ", U" & r & ", V" & r & ", W" & r & ", X" & r & ")"
        worksheet.Cells(r + 1, 26).Value = "COLUMN TOTAL"
        worksheet.Cells(r + 2, 26).Formula = "=COUNTA(Z2: Z" & r & ")"
        worksheet.Cells(r + 2, 27).Value = "<<<COLUMN COUNT"

        worksheet.Cells(r + 4, 19).Value = "TOTAL DAYS + MANUAL ENTRIES>>>>"
        worksheet.Cells(r + 4, 26).Formula = "=SUM(Z" & r & ", AK" & r & ", AV" & r & ", BG" & r & ", BR" & r & ", CC" & r & ")"

        worksheet.Cells(r + 2, 48).Formula = "=COUNTA(AK2:AK" & r & ")"
        worksheet.Cells(r + 2, 49).Value = "<<<COLUMN COUNT"
        worksheet.Cells(r + 2, 59).Formula = "=COUNTA(BG2:BG" & r & ")"
        worksheet.Cells(r + 2, 60).Value = "<<<COLUMN COUNT"
        worksheet.Cells(r + 2, 70).Formula = "=COUNTA(BR2:BR" & r & ")"
        worksheet.Cells(r + 2, 71).Value = "<<<COLUMN COUNT"
        worksheet.Cells(r + 2, 81).Formula = "=COUNTA(CC2:CC" & r & ")"
        worksheet.Cells(r + 2, 82).Value = "<<<COLUMN COUNT"
        package.SaveAs(Form1.newDistFile)
        MessageBox.Show("Worksheet copied successfully")

    End Sub

    Private Function WorksheetExists(ByVal filePath As String, ByVal sheetName As String) As Boolean
        ' Check if the specified worksheet exists in the given Excel file
        Using package As New ExcelPackage(New FileInfo(filePath))
            Return package.Workbook.Worksheets.Any(Function(ws) ws.Name.Equals(sheetName, StringComparison.OrdinalIgnoreCase))
        End Using
    End Function

    Private Sub EricsNewRoster(sender As Object, e As EventArgs, Optional whoseRoster As String = "ERICS", Optional useColor As Boolean = True)
        'set up Word document using OpenXml
        Const pgRws As Integer = 36

        Const BreakCities As String = "EUGENE, KLAMATH FALLS, PORTLAND, WOLF CREEK"

        Dim savePath As String = "C:\\OEN\" & whoseRoster & "_OEN_Roster.docx"

        ' Create the Word document
        Using wordDoc As WordprocessingDocument = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document)
            ' Add main document part
            Dim mainPart As MainDocumentPart = wordDoc.AddMainDocumentPart()
            mainPart.Document = New W.Document()
            Dim body As W.Body = mainPart.Document.AppendChild(New W.Body())

            ' Get data
            Dim dtSC As System.Data.DataTable = Create_dtSC()
            dtSC.AcceptChanges()
            Dim TtlRws As Integer = dtSC.Rows.Count

            ' Set up page margins and layout
            Dim sectionProps As New W.SectionProperties()
            Dim pageSize As New W.PageSize() With {
                .Width = CUInt(12240),
                .Height = CUInt(15840)
            }
            Dim pageMargin As New W.PageMargin() With {
                .Top = 216,
                .Right = CType(216, UInt32Value),
                .Bottom = 216,
                .Left = CType(288, UInt32Value),
                .Header = CType(360, UInt32Value),
                .Footer = CType(0, UInt32Value),
                .Gutter = CType(0, UInt32Value)
            }

            ' Add columns
            Dim columns As New W.Columns() With {.ColumnCount = 2, .Space = "100"}

            sectionProps.Append(pageSize)
            sectionProps.Append(pageMargin)
            sectionProps.Append(columns)

            ' Add header
            Dim headerPart As HeaderPart = mainPart.AddNewPart(Of HeaderPart)()
            Dim header As New W.Header()

            Dim nowDate As Date = Now.Date
            Dim myDate As String = MonthName(nowDate.Month, True) & " " & nowDate.Year
            Dim nextDate As Date = nowDate.AddMonths(1)
            Dim stCompare As String = MonthName(nextDate.Month, True) & " " & nextDate.Year

            If MessageBox.Show("Yes to label as this month: " & myDate & " or No to label as next month.", "Select Header", MessageBoxButtons.YesNo) = DialogResult.No Then
                myDate = stCompare
            End If

            Dim headerPara As New W.Paragraph()
            Dim headerRun As New W.Run()
            Dim headerText As New W.Text(whoseRoster & " OEN Roster " & myDate)
            headerRun.Append(New W.RunProperties(New W.FontSize() With {.Val = 20}))
            headerRun.Append(headerText)
            headerPara.Append(headerRun)
            header.Append(headerPara)
            headerPart.Header = header

            ' Link header to document
            Dim headerReference As New W.HeaderReference() With {.Id = mainPart.GetIdOfPart(headerPart), .Type = W.HeaderFooterValues.Default}
            sectionProps.Append(headerReference)

            ' Create table
            Dim table As New W.Table()

            ' Set table properties
            Dim tblProps As New W.TableProperties()
            Dim tblWidth As New W.TableWidth() With {.Width = "5000", .Type = W.TableWidthUnitValues.Pct}

            ' Disable autofit - use fixed layout
            Dim tblLayout As New W.TableLayout() With {.Type = W.TableLayoutValues.Fixed}

            Dim tblBorders As New W.TableBorders()
            tblBorders.TopBorder = New W.TopBorder() With {.Val = W.BorderValues.Single, .Size = 12}
            tblBorders.BottomBorder = New W.BottomBorder() With {.Val = W.BorderValues.Single, .Size = 12}
            tblBorders.LeftBorder = New W.LeftBorder() With {.Val = W.BorderValues.Single, .Size = 12}
            tblBorders.RightBorder = New W.RightBorder() With {.Val = W.BorderValues.Single, .Size = 12}
            tblBorders.InsideHorizontalBorder = New W.InsideHorizontalBorder() With {.Val = W.BorderValues.Single, .Size = 6}
            tblBorders.InsideVerticalBorder = New W.InsideVerticalBorder() With {.Val = W.BorderValues.Single, .Size = 6}

            tblProps.Append(tblWidth)
            tblProps.Append(tblLayout)
            tblProps.Append(tblBorders)
            table.Append(tblProps)
            table.Append(New W.Justification() With {.Val = W.JustificationValues.Center})
            ' Create table grid where column widths are defined
            Dim tblGrid As New W.TableGrid()
            tblGrid.Append(New W.GridColumn() With {.Width = 350})  ' ST
            tblGrid.Append(New W.GridColumn() With {.Width = 1200}) ' CITY
            tblGrid.Append(New W.GridColumn() With {.Width = 400})  ' PRE
            tblGrid.Append(New W.GridColumn() With {.Width = 400})  ' SUF
            tblGrid.Append(New W.GridColumn() With {.Width = 1250}) ' D1-D5
            tblGrid.Append(New W.GridColumn() With {.Width = 1300}) ' NAME

            table.Append(tblGrid)

            Dim x As Integer = 0
            Dim currentCity As String = ""
            Dim currentState As String = ""
            Dim outofstate As Boolean = False
            Dim hardspaces As String = ChrW(160) & ChrW(160) & ChrW(160) & ChrW(160) & ChrW(160)
            Dim dnums As String = hardspaces & "D1 D2 D3 D4 D5"
            Const cbxes As String = "☐ ☐ ☐ ☐ ☐"

            ' Add header row
            AddTableHeaderRow(table, dnums, useColor)
            x += 1

            ' Process data rows
            For tblIdx = 0 To dtSC.Rows.Count - 1
                ' Check for new state or city
                Dim testSt As String = dtSC.Rows(tblIdx)(6).ToString()
                Dim testCty As String = dtSC.Rows(tblIdx)(5).ToString()
                Dim newST As Boolean = (StrComp(testSt, currentState) <> 0)
                Dim newCty As Boolean = (StrComp(testCty, currentCity) <> 0)


                ' Add header every pgRws rows
                If x Mod pgRws = 0 Then
                    AddTableHeaderRow(table, dnums, useColor)
                    x += 1
                End If

                ' Count callers in this location
                Dim numCallers As Integer = 0
                Dim callerIdx As Integer = tblIdx

                If StrComp(testSt, "OR") = 0 Then
                    While callerIdx < dtSC.Rows.Count AndAlso StrComp(dtSC.Rows(callerIdx)(5), testCty) = 0
                        numCallers += 1
                        callerIdx += 1
                    End While
                    newCty = True
                Else
                    If outofstate = False Then
                        outofstate = True
                        x += 1
                        AddOutOfStateRow(table, useColor)
                    End If
                    While callerIdx < dtSC.Rows.Count AndAlso StrComp(dtSC.Rows(callerIdx)(6), testSt) = 0
                        numCallers += 1
                        callerIdx += 1
                    End While
                    newST = True
                End If

                ' Check if we need page break
                If (x Mod pgRws + numCallers) > pgRws Then
                    While x Mod pgRws <> 0
                        AddEmptyRow(table)
                        x += 1
                    End While
                    AddTableHeaderRow(table, dnums, useColor)
                    x += 1
                End If

                ' Add caller rows
                For j As Integer = 1 To numCallers
                    Dim stateText As String = If(newST OrElse (x Mod pgRws) = 1, testSt, "")
                    Dim cityText As String = If(newCty OrElse (x Mod pgRws) = 1, testCty, "")
                    If outofstate Then cityText = dtSC.Rows(tblIdx)(5).ToString() ' Show state for out-of-state callers
                    AddTableDataRow(table, stateText, cityText,
                                  dtSC.Rows(tblIdx)(0).ToString(),
                                  dtSC.Rows(tblIdx)(1).ToString(),
                                  cbxes,
                                  dtSC.Rows(tblIdx)(3).ToString(),
                                  useColor)

                    newST = False
                    newCty = False
                    currentState = testSt
                    currentCity = testCty
                    tblIdx += 1
                    x += 1
                    If tblIdx >= dtSC.Rows.Count Then Exit For
                Next

                tblIdx -= 1

                ' Check for break cities
                If BreakCities.Contains(testCty.ToUpper()) Then
                    AddBreakRow(table, useColor)
                    x += 1
                End If
            Next

            body.Append(table)
            body.Append(sectionProps)

            mainPart.Document.Save()
        End Using

        MessageBox.Show("Eric's OEN Roster created successfully at: " & savePath, "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)
    End Sub

    'Private Sub PaulsCondensedRoster(sender As Object, e As EventArgs)
    '    Dim str As String

    '    ' Load data if not already loaded
    '    If Not fileopen Then OpenFile()

    '    ' Create dtABSC from Form1.dTbl - filter for active records only
    '    Dim dtABSC As System.Data.DataTable = Form1.dTbl.Clone()

    '    For rownum As Integer = 1 To Form1.dTbl.Rows.Count - 1
    '        str = Form1.dTbl.Rows(rownum).Item(10).ToString().Trim()
    '        If StrComp(str, "ACT") = 0 Then
    '            Dim newRow As System.Data.DataRow = dtABSC.NewRow()
    '            newRow.ItemArray = Form1.dTbl.Rows(rownum).ItemArray
    '            dtABSC.Rows.Add(newRow)
    '        End If
    '    Next
    '    dtABSC.AcceptChanges()

    '    ' Remove empty rows
    '    For rw As Integer = (dtABSC.Rows.Count - 1) To 0 Step -1
    '        If dtABSC.Rows.Count > rw AndAlso rw >= 0 Then
    '            Dim stateCol As Object = dtABSC.Rows(rw)(7)
    '            If stateCol Is Nothing OrElse IsDBNull(stateCol) OrElse String.IsNullOrEmpty(stateCol.ToString()) Then
    '                dtABSC.Rows(rw).Delete()
    '            End If
    '        End If
    '    Next
    '    dtABSC.AcceptChanges()

    '    If dtABSC.Rows.Count = 0 Then
    '        MessageBox.Show("No active records found to generate roster.", "No Data", MessageBoxButtons.OK, MessageBoxIcon.Information)
    '        Return
    '    End If

    '    Dim savePath As String = PaulsRosterLoc

    '    ' Create Word document using OpenXml
    '    Using wordDoc As WordprocessingDocument = WordprocessingDocument.Create(savePath, WordprocessingDocumentType.Document)
    '        ' Add main document part
    '        Dim mainPart As MainDocumentPart = wordDoc.AddMainDocumentPart()
    '        mainPart.Document = New W.Document()
    '        Dim body As W.Body = mainPart.Document.AppendChild(New W.Body())

    '        ' Set up page properties
    '        Dim sectionProps As New W.SectionProperties()
    '        Dim pageSize As New W.PageSize() With {
    '            .Width = CUInt(12240),
    '            .Height = CUInt(15840)
    '        }
    '        Dim pageMargin As New W.PageMargin() With {
    '            .Top = 720,
    '            .Right = CType(720, UInt32Value),
    '            .Bottom = 720,
    '            .Left = CType(720, UInt32Value),
    '            .Header = CType(720, UInt32Value),
    '            .Footer = CType(360, UInt32Value),
    '            .Gutter = CType(0, UInt32Value)
    '        }

    '        sectionProps.Append(pageSize)
    '        sectionProps.Append(pageMargin)

    '        ' Add footer
    '        Dim footerPart As FooterPart = mainPart.AddNewPart(Of FooterPart)()
    '        Dim footer As New W.Footer()
    '        Dim footerPara As New W.Paragraph()
    '        Dim footerRun As New W.Run()
    '        Dim footerText As New W.Text("OEN Roster - " & Date.Now.ToString("MMMM yyyy"))

    '        ' Center align footer
    '        Dim footerParaProps As New W.ParagraphProperties()
    '        footerParaProps.Append(New W.Justification() With {.Val = W.JustificationValues.Center})
    '        footerPara.Append(footerParaProps)

    '        footerRun.Append(footerText)
    '        footerPara.Append(footerRun)
    '        footer.Append(footerPara)
    '        footerPart.Footer = footer

    '        ' Link footer to document
    '        Dim footerReference As New W.FooterReference() With {.Id = mainPart.GetIdOfPart(footerPart), .Type = W.HeaderFooterValues.Default}
    '        sectionProps.Append(footerReference)

    '        ' Create table
    '        Dim table As New W.Table()

    '        ' Set table properties
    '        Dim tblProps As New W.TableProperties()
    '        Dim tblWidth As New W.TableWidth() With {.Width = "5000", .Type = W.TableWidthUnitValues.Pct}

    '        ' Disable autofit - use fixed layout
    '        Dim tblLayout As New W.TableLayout() With {.Type = W.TableLayoutValues.Fixed}

    '        Dim tblBorders As New W.TableBorders()
    '        tblBorders.TopBorder = New W.TopBorder() With {.Val = W.BorderValues.Single, .Size = 12}
    '        tblBorders.BottomBorder = New W.BottomBorder() With {.Val = W.BorderValues.Single, .Size = 12}
    '        tblBorders.LeftBorder = New W.LeftBorder() With {.Val = W.BorderValues.Single, .Size = 12}
    '        tblBorders.RightBorder = New W.RightBorder() With {.Val = W.BorderValues.Single, .Size = 12}
    '        tblBorders.InsideHorizontalBorder = New W.InsideHorizontalBorder() With {.Val = W.BorderValues.Single, .Size = 6}
    '        tblBorders.InsideVerticalBorder = New W.InsideVerticalBorder() With {.Val = W.BorderValues.Single, .Size = 6}

    '        tblProps.Append(tblWidth)
    '        tblProps.Append(tblLayout)
    '        tblProps.Append(tblBorders)
    '        table.Append(tblProps)

    '        ' Create table grid (6 columns)
    '        Dim tblGrid As New W.TableGrid()
    '        tblGrid.Append(New W.GridColumn() With {.Width = "500"})   ' ST
    '        tblGrid.Append(New W.GridColumn() With {.Width = "1500"})  ' CITY
    '        tblGrid.Append(New W.GridColumn() With {.Width = "500"})   ' PRE
    '        tblGrid.Append(New W.GridColumn() With {.Width = "500"})   ' SUF
    '        tblGrid.Append(New W.GridColumn() With {.Width = "1000"})  ' MEMBER NUMBER
    '        tblGrid.Append(New W.GridColumn() With {.Width = "2000"})  ' NAME
    '        table.Append(tblGrid)

    '        ' Add header row
    '        Dim headerRow As New W.TableRow()
    '        AddTableCell(headerRow, "ST", True, "FFFF00", 9, False, "Courier New")
    '        AddTableCell(headerRow, "CITY", True, "FFFF00", 9, False, "Courier New")
    '        AddTableCell(headerRow, "PRE", True, "FFFF00", 8, False, "Courier New")
    '        AddTableCell(headerRow, "SUF", True, "FFFF00", 8, False, "Courier New")
    '        AddTableCell(headerRow, "MEMBER NUMBER", True, "FFFF00", 9, False, "Courier New")
    '        AddTableCell(headerRow, "NAME", True, "FFFF00", 12, True)

    '        table.Append(headerRow)

    '        ' Add data rows
    '        For x As Integer = 0 To dtABSC.Rows.Count - 1
    '            Dim dataRow As New W.TableRow()

    '            ' Set row height
    '            Dim rowProps As New W.TableRowProperties()
    '            rowProps.Append(New W.TableRowHeight() With {.Val = CType(407, UInt32Value), .HeightType = W.HeightRuleValues.Exact})
    '            dataRow.Append(rowProps)

    '            ' Add cells
    '            AddTableCell(dataRow, dtABSC.Rows(x)(0).ToString(), True, Nothing, 8, True, "Courier New", "FF0000")
    '            AddTableCell(dataRow, dtABSC.Rows(x)(1).ToString(), True, Nothing, 8, True, "Courier New", "FF0000")
    '            AddTableCell(dataRow, dtABSC.Rows(x)(2).ToString(), True, Nothing, 9, True, "Courier New")
    '            AddTableCell(dataRow, dtABSC.Rows(x)(3).ToString(), True, Nothing, 9, True, "Courier New")
    '            AddTableCell(dataRow, dtABSC.Rows(x)(9).ToString(), True, Nothing, 11, True, "Cascadia Code")
    '            AddTableCell(dataRow, dtABSC.Rows(x)(11).ToString(), True, Nothing, 12, True, "Courier New")

    '            table.Append(dataRow)
    '        Next

    '        body.Append(table)
    '        body.Append(sectionProps)

    '        mainPart.Document.Save()
    '    End Using

    '    MessageBox.Show("Paul's Condensed Roster created successfully at: " & savePath, "Success", MessageBoxButtons.OK, MessageBoxIcon.Information)

    '    ' Clean up
    '    dtABSC.Clear()
    '    dtABSC = Nothing
    'End Sub

    Private Sub AddTableHeaderRow(table As W.Table, dnums As String, useColor As Boolean)
        Dim headerRow As New W.TableRow()

        ' Set row height - calculated to fit exactly 37 rows per column
        ' Page height: 15840 twips (11 inches)
        ' Top margin: 216 twips (0.15"), Bottom margin: 216 twips (0.15")
        ' Header: 360 twips (0.25")
        ' Available height: 15840 - 216 - 216 - 360 = 15048 twips
        ' Row height for 37 rows: 15048 / 37 = 406.7 ≈ 407 twips
        Dim rowProps As New W.TableRowProperties()
        rowProps.Append(New W.TableRowHeight() With {.Val = CType(407, UInt32Value), .HeightType = W.HeightRuleValues.Exact})
        headerRow.Append(rowProps)
        Dim strClr As String = "FFFF00"
        If useColor = False Then strClr = "E0E0E0"
        ' Add cells with yellow background
        AddTableCell(headerRow, "ST", True, strClr, 8, True)
        AddTableCell(headerRow, "CITY", True, strClr, 8, True)
        AddTableCell(headerRow, "PRE", True, strClr, 7, True)
        AddTableCell(headerRow, "SUF", True, strClr, 7, True)
        AddTableCell(headerRow, "  " & dnums, True, strClr, 7, False, "Courier New")
        AddTableCell(headerRow, "NAME", True, strClr, 12, True)

        table.Append(headerRow)
    End Sub

    Private Sub AddTableDataRow(table As W.Table, stateText As String, cityText As String,
                                preText As String, sufText As String, checkboxes As String, nameText As String, Optional useColor As Boolean = True)
        Dim dataRow As New W.TableRow()
        Dim fnt As Integer = 9
        ' Set row height - exactly 407 twips to fit 37 rows per column
        Dim rowProps As New W.TableRowProperties()
        rowProps.Append(New W.TableRowHeight() With {.Val = CType(407, UInt32Value), .HeightType = W.HeightRuleValues.Exact})
        dataRow.Append(rowProps)
        Dim fgColor As String = "FF0000"
        If useColor = False Then fgColor = "000000"
        ' Add cells
        AddTableCell(dataRow, stateText, True, Nothing, 8, True, Nothing, fgColor)
        If Len(cityText) > 11 Then
            fnt = 8
        Else
            fnt = 9
        End If
        AddTableCell(dataRow, cityText, True, Nothing, fnt, True, Nothing, fgColor)
        AddTableCell(dataRow, preText, True, Nothing, 10, True)
        AddTableCell(dataRow, sufText, True, Nothing, 10, True)
        AddTableCell(dataRow, checkboxes, True, Nothing, 9, True, "Cascadia Code")
        AddTableCell(dataRow, nameText, True, Nothing, 12, True)

        table.Append(dataRow)
    End Sub

    Private Sub AddBreakRow(table As W.Table, Optional useColor As Boolean = True)
        Dim breakRow As New W.TableRow()

        ' Set row height to exactly 407 twips to maintain 36 rows per column
        Dim rowProps As New W.TableRowProperties()
        rowProps.Append(New W.TableRowHeight() With {.Val = CType(407, UInt32Value), .HeightType = W.HeightRuleValues.Exact})
        breakRow.Append(rowProps)
        Dim fgColor As String = "0000FF"
        If useColor = False Then fgColor = "000000"
        AddTableCell(breakRow, "", False, Nothing, 8, False)
        AddTableCell(breakRow, "BREAK", True, Nothing, 14, True, Nothing, fgColor)
        AddTableCell(breakRow, "", False, Nothing, 8, False)
        AddTableCell(breakRow, "", False, Nothing, 8, False)
        AddTableCell(breakRow, "BREAK", True, Nothing, 14, True, Nothing, fgColor)
        AddTableCell(breakRow, "BREAK", True, Nothing, 14, True, Nothing, fgColor)

        table.Append(breakRow)
    End Sub

    Private Sub AddOutOfStateRow(table As W.Table, Optional clr As Boolean = True)
        Dim breakRow As New W.TableRow()
        Dim useColor As Boolean = clr
        ' Set row height to exactly 407 twips to maintain 36 rows per column
        Dim rowProps As New W.TableRowProperties()
        rowProps.Append(New W.TableRowHeight() With {.Val = CType(407, UInt32Value), .HeightType = W.HeightRuleValues.Exact})
        breakRow.Append(rowProps)
        Dim bgColor As String = "88FF88"
        Dim fgColor As String = "FF0000"
        If useColor = False Then
            bgColor = "FFFFFF"
            fgColor = "000000"
        End If
        AddTableCell(breakRow, "", False, bgColor, 8, False)
        AddTableCell(breakRow, "OUTSIDE", True, bgColor, 14, False, Nothing, fgColor)
        AddTableCell(breakRow, "of", True, bgColor, 12, False, Nothing, fgColor)
        AddTableCell(breakRow, "the", True, bgColor, 12, False, Nothing, fgColor)
        AddTableCell(breakRow, " STATE  of", True, bgColor, 14, False, Nothing, fgColor)
        AddTableCell(breakRow, " OREGON", True, bgColor, 14, False, Nothing, fgColor)

        table.Append(breakRow)
    End Sub


    Private Sub AddEmptyRow(table As W.Table)
        Dim emptyRow As New W.TableRow()

        ' Set row height to exactly 407 twips to maintain 37 rows per column
        Dim rowProps As New W.TableRowProperties()
        rowProps.Append(New W.TableRowHeight() With {.Val = CType(407, UInt32Value), .HeightType = W.HeightRuleValues.Exact})
        emptyRow.Append(rowProps)

        For i As Integer = 1 To 6
            AddTableCell(emptyRow, "", False, Nothing, 8, False)
        Next
        table.Append(emptyRow)
    End Sub

    Private Sub AddTableCell(row As W.TableRow, text As String, bold As Boolean,
                            Optional backgroundColor As String = Nothing,
                            Optional fontSize As Integer = 12,
                            Optional centerAlign As Boolean = False,
                            Optional fontName As String = "Courier New",
                            Optional textColor As String = Nothing,
                            Optional useColor As Boolean = True)

        Dim cell As New W.TableCell()
        Dim cellPara As New W.Paragraph()
        Dim cellRun As New W.Run()

        ' Set run properties
        Dim runProps As New W.RunProperties()
        runProps.Append(New W.RunFonts() With {.Ascii = fontName})
        runProps.Append(New W.FontSize() With {.Val = (fontSize * 2.0).ToString()})
        If bold Then runProps.Append(New W.Bold())
        If textColor IsNot Nothing Then
            runProps.Append(New W.Color() With {.Val = textColor})
        End If

        cellRun.Append(runProps)
        cellRun.Append(New W.Text(text))

        ' Set paragraph properties for alignment and vertical alignment
        Dim paraProps As New W.ParagraphProperties()

        ' Horizontal alignment (center or left)
        If centerAlign Then
            paraProps.Append(New W.Justification() With {.Val = W.JustificationValues.Center})
        End If

        ' Add paragraph properties to paragraph
        If paraProps.HasChildren Then
            cellPara.InsertAt(paraProps, 0)
        End If

        cellPara.Append(cellRun)
        cell.Append(cellPara)

        ' Set cell properties for shading and vertical alignment
        Dim cellProps As New W.TableCellProperties()

        ' Set cell shading
        If backgroundColor IsNot Nothing Then
            cellProps.Append(New W.Shading() With {
                .Val = W.ShadingPatternValues.Clear,
                .Fill = backgroundColor
            })
        End If

        ' Set vertical alignment to center (bottom is default)
        cellProps.Append(New W.TableCellVerticalAlignment() With {.Val = W.TableVerticalAlignmentValues.Center})

        If cellProps.HasChildren Then
            cell.Append(cellProps)
        End If

        row.Append(cell)
    End Sub
End Class