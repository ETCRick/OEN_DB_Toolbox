Imports System.IO
Imports DocumentFormat.OpenXml.Spreadsheet
'Imports EasyXLS.Excel
Imports OfficeOpenXml

Public Class NewAddForm
    Public dirtyFlag As Boolean = False
    Private Sub NewAddForm_Load(sender As Object, e As EventArgs) Handles MyBase.Load
        'Dim addform As New NewAddForm
        tbCallsign.Text = ""
        tbCallsign.Select()
    End Sub


    Private Sub tbCallsign_LostFocus(sender As Object, e As EventArgs)
        ' Look up the callsign in the database and auto-fill other fields if found
        ' If Not found, fill in prefix and suffix and clear the other fields
        Dim callsign = tbCallsign.Text.Trim.ToUpper
        tbCallsign.Text = callsign
        Dim prefix = ""
        Dim suffix = ""
        Dim isValid = False
        Dim idex = -1
        Dim atEntry = True

        If atEntry = False Then
            If callsign.Length >= 3 Then
                For i = 0 To callsign.Length - 1
                    If Char.IsDigit(callsign(i)) Then
                        idex = i
                        Exit For
                    End If
                Next
                prefix = callsign.Substring(0, idex + 1)
                suffix = callsign.Substring(idex + 1)
                ' If callsign.Length > 3 Then
                ' suffix = callsign.Substring(3)
                ' End If
                tbPrefix.Text = prefix
                tbSuffix.Text = suffix
                isValid = True
            Else
                If callsign.Length > 0 Then
                    MessageBox.Show("Call Sign must be at least 3 characters long.", "Invalid Call Sign", MessageBoxButtons.OK)
                    Exit Sub
                End If
                If Not isValid Then
                    If MessageBox.Show("Invalid North American Call Sign.  Add Anyway?", "Invalid Call Sign", MessageBoxButtons.YesNo) = DialogResult.Yes Then
                        '*** write the callsign as is
                    Else
                        tbCallsign.Clear
                        Exit Sub
                    End If
                    If Not isValid Then
                        If MessageBox.Show("Invalid North American Call Sign.  Add Anyway?", "Invalid Call Sign", MessageBoxButtons.YesNo) = DialogResult.Yes Then
                            '*** write the callsign as is
                        Else
                            tbCallsign.Clear
                            Exit Sub
                        End If
                    End If
                End If
            End If

            ' VB.NET - safe lookup that handles either string PK or an integer surrogate PK
            Dim dRw As DataRow = Nothing
            Dim pkCol = Form1.dTbl.PrimaryKey(0)

            If pkCol IsNot Nothing AndAlso pkCol.DataType Is GetType(Integer) Then
                dRw = Form1.dTbl.Rows.Cast(Of DataRow).
                    FirstOrDefault(Function(r) String.Equals(
                        Convert.ToString(r(Form1.pkHdr)).Trim,
                        callsign,
                        StringComparison.OrdinalIgnoreCase))
            Else
                dRw = Form1.dTbl.Rows.Find(callsign)
            End If

            Dim result = ""
            ' dRw = Form1.dTbl.Rows.Find(callsign)
            If dRw IsNot Nothing Then
                ' Callsign found in database, auto-fill fields
                With dRw
                    ' Auto-fill other fields from database
                    tbFirstName.Text = .Item(3).ToString
                    tbLastName.Text = .Item(4).ToString
                    tbNetStatus.Text = .Item(10).ToString
                    tbCity.Text = .Item(5).ToString
                    tbState.Text = .Item(6).ToString
                    tbLink.Text = .Item(7).ToString
                    tbMbrNum.Text = .Item(8).ToString
                    result = .Item(9).ToString
                    Dim words = result.Split(" "c) ' Split the string by space character
                    words(0) = words(0).Trim ' Trim any leading/trailing spaces from the first word
                    tbMbrDate.Text = words(0)
                    tbLicStat.Text = .Item(11).ToString
                    tbSKMonth.Text = .Item(12).ToString
                    tbSKYear.Text = .Item(13).ToString
                    result = .Item(14).ToString
                    words(0) = words(0).Trim ' Trim any leading/trailing spaces from the first word
                    tbLastUpdate.Text = words(0)
                    tbPriorComments.Text = .Item(15).ToString
                End With
            Else
                ' Clear other fields
                tbFirstName.Clear
                tbNetStatus.Clear
                tbCity.Clear
                tbState.Clear
                tbMbrNum.Clear
                tbMbrDate.Clear
                tbLicStat.Clear
                tbSKMonth.Clear
                tbSKYear.Clear
            End If
            atEntry = False
        End If
    End Sub
    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles BtnExitToMain.Click
        If dirtyFlag Then
            Dim result As DialogResult = MessageBox.Show("You have unsaved changes. Are you sure you want to exit?", "Unsaved Changes", MessageBoxButtons.YesNo, MessageBoxIcon.Warning)
            If result = DialogResult.No Then
                Return
            End If
        End If
        dirtyFlag = False
        btnClear.PerformClick()
        Me.Hide()
        Form2.Show()
    End Sub

    Private Sub tbCallsign_Leave(sender As Object, e As EventArgs) Handles tbCallsign.Leave
        Dim callsign = tbCallsign.Text.Trim.ToUpper
        tbCallsign.Text = callsign
        Dim prefix = ""
        Dim suffix = ""
        Dim isValid = False
        Dim idex = -1

        If callsign.Length >= 3 Then
            For i = 0 To callsign.Length - 1
                If Char.IsDigit(callsign(i)) Then
                    idex = i
                    Exit For
                End If
            Next
            prefix = callsign.Substring(0, idex + 1)
            suffix = callsign.Substring(idex + 1)
            ' If callsign.Length > 3 Then
            ' suffix = callsign.Substring(3)
            ' End If
            tbPrefix.Text = prefix
            tbSuffix.Text = suffix
            isValid = True
        End If
        If Len(tbCallsign.Text) > 0 And Not isValid Then
            If MessageBox.Show("Invalid North American Call Sign.  Add Anyway?", "Invalid Call Sign", MessageBoxButtons.YesNo) = DialogResult.Yes Then
                '*** write the callsign as is
            Else
                tbCallsign.Clear()
                Exit Sub
            End If
        End If

        ' VB.NET - safe lookup that handles either string PK or an integer surrogate PK
        Dim dRw As DataRow = Nothing
        Dim pkCol = Form1.dTbl.PrimaryKey(0)

        If pkCol IsNot Nothing AndAlso pkCol.DataType Is GetType(Integer) Then
            dRw = Form1.dTbl.Rows.Cast(Of DataRow).
                FirstOrDefault(Function(r) String.Equals(
                    Convert.ToString(r(Form1.pkHdr)).Trim,
                    callsign,
                    StringComparison.OrdinalIgnoreCase))
        Else
            dRw = Form1.dTbl.Rows.Find(callsign)
        End If

        Dim result = ""
        ' dRw = Form1.dTbl.Rows.Find(callsign)

        If dRw IsNot Nothing Then
            ' Callsign found in database, auto-fill fields
            With dRw
                ' Auto-fill other fields from database
                tbFirstName.Text = .Item(3).ToString
                tbLastName.Text = .Item(4).ToString
                tbNetStatus.Text = .Item(10).ToString
                tbCity.Text = .Item(5).ToString
                tbState.Text = .Item(6).ToString
                tbLink.Text = .Item(7).ToString
                tbMbrNum.Text = .Item(8).ToString
                result = .Item(9).ToString
                Dim words = result.Split(" "c) ' Split the string by space character
                words(0) = words(0).Trim ' Trim any leading/trailing spaces from the first word
                tbMbrDate.Text = words(0)
                tbLicStat.Text = .Item(11).ToString
                tbSKMonth.Text = .Item(12).ToString
                tbSKYear.Text = .Item(13).ToString
                result = .Item(14).ToString
                words(0) = words(0).Trim ' Trim any leading/trailing spaces from the first word
                tbLastUpdate.Text = words(0)
                tbPriorComments.Text = .Item(15).ToString
            End With

        Else
            ' Clear other fields
            tbFirstName.Clear()
            tbNetStatus.Clear()
            tbCity.Clear()
            tbState.Clear()
            tbMbrNum.Clear()
            tbMbrDate.Clear()
            tbLicStat.Clear()
            tbSKMonth.Clear()
            tbSKYear.Clear()
        End If

    End Sub


    Private Sub tbCallsign_KeyDown(sender As Object, e As KeyEventArgs) Handles tbCallsign.KeyDown
        If e.KeyCode = Keys.Enter Then
            e.SuppressKeyPress = True
            My.Computer.Keyboard.SendKeys("{Tab}")
        End If
    End Sub

    Private Sub Button3_Click(sender As Object, e As EventArgs) Handles btnClear.Click
        For Each tb In Controls.OfType(Of TextBox)
            If tb IsNot tbInfo Then tb.Clear()
        Next
        tbCallsign.Focus()
    End Sub

    Private Sub Button2_Click(sender As Object, e As EventArgs) Handles BtnSaveEntry.Click
        ' This sub will save the new or updated entry to the Master Excel file and update the DataTable in Form1
        Dim rNum As DataRow = Nothing ' THE UPDATED DATA ROW TO REPLACE AN EXISTING ROW OR TO ADD AS A NEW ROW
        Dim oldRow As DataRow = Nothing  ' THE EXISTING ROW FOR THE CALL SIGN, IF IT EXISTS
        Dim rIdx As Integer = -1  'THE INDEX Of THE ROW To BE UPDATED OR ADDED
        Dim NewComment As String = tbNewComment.Text.Trim.ToUpper & vbLf & tbLastUpdate.Text & " " & tbPriorComments.Text.Trim().ToUpper
        Dim myObjectList As New List(Of Object) From {
            tbPrefix.Text.Trim().ToUpper(),
            tbSuffix.Text.Trim().ToUpper(),
            tbCallsign.Text.Trim().ToUpper(),
            tbFirstName.Text.Trim().ToUpper(),
            tbLastName.Text.Trim().ToUpper(),
            tbCity.Text.Trim().ToUpper(),
            tbState.Text.Trim().ToUpper(),
            tbLink.Text.Trim().ToUpper(),
            tbMbrNum.Text.Trim(),
            tbMbrDate.Text.Trim(),
            tbNetStatus.Text.Trim().ToUpper(),
            tbLicStat.Text.Trim().ToUpper(),
            tbSKMonth.Text.Trim().ToUpper(),
            tbSKYear.Text.Trim(),
            CStr(DateTime.Today),
            NewComment
        }
        'rNum("NOTES") = tbLastUpdate.Text.Trim().ToUpper & vbLf & tbPriorComments.Text.Trim().ToUpper

        InsertRowIntoSortedSheet("Master", myObjectList, 2)
        ' Now update the DataTable in Form1
        Form1.CreateTable()
        btnClear.PerformClick()
        dirtyFlag = False
        MessageBox.Show("Entry Saved Successfully.", "Save Entry", MessageBoxButtons.OK)

    End Sub

    Public Sub InsertRowIntoSortedSheet(sheetName As String, newRowData As List(Of Object), sortColumnIndex As Integer)
        Form2.OpenFile()
        Using package As New ExcelPackage(New FileInfo(Form2.MfilePath))
            Dim worksheet As ExcelWorksheet = package.Workbook.Worksheets(sheetName)
            If worksheet Is Nothing Then
                Throw New Exception("Worksheet not found.")
            End If

            Dim insertRowIndex As Integer = -1
            Dim lastUsedRow As Integer = worksheet.Dimension.End.Row
            Dim position As Integer

            ' Find the insertion point
            For row As Integer = 2 To lastUsedRow ' Assuming header in row 1
                Dim cellValue As Object = worksheet.Cells(row, sortColumnIndex).Value
                If cellValue IsNot Nothing AndAlso TypeOf cellValue Is IComparable Then
                    Dim comparableCellValue As IComparable = CType(cellValue, IComparable)
                    position = comparableCellValue.CompareTo(newRowData(sortColumnIndex - 1)) ' Adjust sortColumnIndex for 0-based list
                    If position >= 0 Then
                        insertRowIndex = row
                        Exit For
                    End If
                End If
            Next

            ' If no suitable insertion point found (e.g., new data is largest), append at the end
            If insertRowIndex = -1 Then
                insertRowIndex = lastUsedRow + 1
            End If

            ' Insert the new row
            worksheet.InsertRow(insertRowIndex, 1) ' Insert 1 row at insertRowIndex
            If position = 0 Then worksheet.DeleteRow(insertRowIndex + 1, 1) ' Remove duplicate if exact match found
            ' Populate the new row with data
            For col As Integer = 1 To newRowData.Count
                worksheet.Cells(insertRowIndex, col).Value = newRowData(col - 1)
            Next

            package.Save()
        End Using
    End Sub

    Public Function FindRowInSortedColumn(package As ExcelPackage, worksheet As ExcelWorksheet, columnNum As Integer, searchValue As Object) As Integer
        ' Finds the row number of the first occurrence of searchValue in the specified column
        ' Returns -1 if not found (caller handles inserting/appending)
        ' NOTE: Do NOT dispose the passed-in package here.

        ' Find the column number by header if columnNum is invalid
        If columnNum <= 0 Then
            For col As Integer = 1 To If(worksheet.Dimension?.End.Column, 1)
                If worksheet.Cells(1, col).Value IsNot Nothing AndAlso
                   worksheet.Cells(1, col).Value.ToString().Equals(Form1.pkHdr, StringComparison.OrdinalIgnoreCase) Then
                    columnNum = col
                    Exit For
                End If
            Next
            If columnNum <= 0 Then Return -1
        End If

        If worksheet.Dimension Is Nothing Then Return -1

        For row As Integer = 2 To worksheet.Dimension.End.Row
            Dim cellValue = worksheet.Cells(row, columnNum).Value
            If cellValue IsNot Nothing AndAlso String.Equals(cellValue.ToString(), searchValue?.ToString(), StringComparison.OrdinalIgnoreCase) Then
                Return row
            End If
        Next

        Return -1
    End Function

    Private Sub Button1_Click_1(sender As Object, e As EventArgs) Handles Button1.Click
        ADDHELP.Show()
    End Sub

    Private Sub tbCallsign_TextChanged(sender As Object, e As EventArgs)
        dirtyFlag = True
    End Sub

    Private Sub tbFirstName_TextChanged(sender As Object, e As EventArgs) Handles tbFirstName.TextChanged
        dirtyFlag = True
    End Sub

    Private Sub tbLastName_TextChanged(sender As Object, e As EventArgs) Handles tbLastName.TextChanged
        dirtyFlag = True
    End Sub

    Private Sub tbCity_TextChanged(sender As Object, e As EventArgs) Handles tbCity.TextChanged
        dirtyFlag = True
    End Sub

    Private Sub tbState_TextChanged(sender As Object, e As EventArgs) Handles tbState.TextChanged
        dirtyFlag = True
    End Sub

    Private Sub tbLink_TextChanged(sender As Object, e As EventArgs) Handles tbLink.TextChanged
        dirtyFlag = True
    End Sub

    Private Sub tbNetStatus_TextChanged(sender As Object, e As EventArgs) Handles tbNetStatus.TextChanged
        dirtyFlag = True
    End Sub

    Private Sub tbMbrNum_TextChanged(sender As Object, e As EventArgs) Handles tbMbrNum.TextChanged
        dirtyFlag = True
    End Sub

    Private Sub tbMbrDate_TextChanged(sender As Object, e As EventArgs) Handles tbMbrDate.TextChanged
        dirtyFlag = True
    End Sub

    Private Sub tbLicStat_TextChanged(sender As Object, e As EventArgs) Handles tbLicStat.TextChanged
        dirtyFlag = True
    End Sub

    Private Sub tbSKMonth_TextChanged(sender As Object, e As EventArgs) Handles tbSKMonth.TextChanged
        dirtyFlag = True
    End Sub

    Private Sub tbSKYear_TextChanged(sender As Object, e As EventArgs) Handles tbSKYear.TextChanged
        dirtyFlag = True
    End Sub

    Private Sub tbNewComment_TextChanged(sender As Object, e As EventArgs) Handles tbNewComment.TextChanged
        dirtyFlag = True
    End Sub



End Class