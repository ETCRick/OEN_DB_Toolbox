Imports System.IO
Imports System.Linq
'Imports Microsoft.Office.Interop
'Imports Microsoft.Office.Interop.Excel
Imports OfficeOpenXml
Imports OfficeOpenXml.Style
Imports System.Windows.Forms

Public Class Form1
    Public dTbl = New System.Data.DataTable("Callers")
    Public modified As Boolean = False
    Public tblRow As Integer
    Public newDistFile As String = "C:\\OEN\TEST MASTER.xlsm"
    Public pkHdr As String
    Public ColCount As Integer
    Public CellData As DataGridViewCell
    Public Mfile As String = "C:\\OEN\Golden Database\OEN MASTER.xlsm"
    Public cellValue As String = ""


    Public Sub Main()

        ' This call is required by the designer.
        InitializeComponent()

        ' Add any initialization after the InitializeComponent() call.

    End Sub

    Private Sub Form1_Load(sender As Object, e As EventArgs) Handles Me.Load
        ExcelPackage.License.SetNonCommercialPersonal("Richard Chism") ' Set the license context for EPPlus
        frmWait.Show()
        CreateTable()
        frmWait.Hide()
        tbF1Callsign.Text = ""
    End Sub
    Private Sub Form1_Shown(sender As Object, e As EventArgs) Handles MyBase.Shown
        tbF1Callsign.Focus()
    End Sub
    ' Plan (pseudocode):
    ' 1. Open the Excel file at `Mfile` using EPPlus.
    ' 2. Get the "Master" worksheet and validate it.
    ' 3. Create/initialize the class-level `dTbl` (do NOT shadow it with a local variable).
    ' 4. Read headers from the first row and add columns to `dTbl`.
    ' 5. Iterate subsequent rows and populate `dTbl` rows, treating empty cells as empty strings.
    ' 6. After loading all rows, normalize WA state entries into ranges (A-F, G-M, N-T, U-Z).
    ' 7. Set `pkHdr` and the DataTable primary key to the column at index 2 (third column).
    ' 8. Leave the rest of the method behavior unchanged for the caller code to use `dTbl`.
    Public Sub CreateTable()
        ' Create new DataTable instances. Primary caller database is dTbl.
        ' dtLoc holds the ordered list of cities and states with breaks,
        ' dtOut holds the list of check-ins for writing to the Excel sheet

        ' Ensure we populate the class-level dTbl (don't shadow with a local variable)
        dTbl = New System.Data.DataTable("Callers")

        Dim fi As New FileInfo(Mfile)
        'Using fi
        Using xlPackage As New ExcelPackage(fi)
            Dim wksheet = xlPackage.Workbook.Worksheets("Master")

            If wksheet Is Nothing OrElse wksheet.Dimension Is Nothing Then
                Throw New ArgumentException("Worksheet not found or empty: " & "Master")
            End If

            Dim startRow As Integer = wksheet.Dimension.Start.Row
            Dim startCol As Integer = wksheet.Dimension.Start.Column
            Dim endRow As Integer = wksheet.Dimension.End.Row
            Dim endCol As Integer = 16

            ' Read header row and create columns
            For c As Integer = startCol To endCol
                Dim headerText As String = Convert.ToString(wksheet.Cells(startRow, c).Text)
                If String.IsNullOrWhiteSpace(headerText) Then
                    headerText = "Column" & (c - startCol + 1).ToString()
                End If
                dTbl.Columns.Add(headerText)
            Next

            ' Read data rows
            For r As Integer = startRow + 1 To endRow
                Dim row As System.Data.DataRow = dTbl.NewRow()
                For c As Integer = startCol To endCol
                    Dim val = wksheet.Cells(r, c).Value
                    If val Is Nothing OrElse IsDBNull(val) Then
                        row(c - startCol) = String.Empty
                    Else
                        row(c - startCol) = val
                    End If
                Next
                dTbl.Rows.Add(row)
            Next
        End Using
        'End Using

        ' Normalize "WA" state entries into ranges based on the first letter of column index 1
        Try
            ' Iterate every row and adjust if the state column (index 6) equals "WA"
            For rw As Integer = 0 To dTbl.Rows.Count - 1
                Try
                    Dim stateVal As String = Convert.ToString(dTbl.Rows(rw)(6)).Trim()
                    If String.Equals(stateVal, "WA", StringComparison.OrdinalIgnoreCase) Then
                        Dim nameField As String = Convert.ToString(dTbl.Rows(rw)(1)).Trim()
                        If nameField.Length > 0 Then
                            Dim firstChar As Char = Char.ToUpperInvariant(nameField(0))
                            If firstChar < "G"c Then
                                dTbl.Rows(rw)(6) = "WA A-F"
                            ElseIf firstChar < "N"c Then
                                dTbl.Rows(rw)(6) = "WA G-M"
                            ElseIf firstChar < "U"c Then
                                dTbl.Rows(rw)(6) = "WA N-T"
                            Else
                                dTbl.Rows(rw)(6) = "WA U-Z"
                            End If
                        End If
                    End If
                Catch
                    ' Ignore row-specific errors and continue
                End Try
            Next
        Catch ex As Exception
            ' Swallow any unexpected errors here to keep behavior consistent with previous implementation
        End Try

        ' Set primary key column based on the third column (index 2)
        If dTbl.Columns.Count > 2 Then
            pkHdr = dTbl.Columns(2).ColumnName
            ' wait until after normalization + uniqueness checks to set dTbl.PrimaryKey
        End If

        ' After populating dTbl.Rows
        Dim keyCol As System.Data.DataColumn = dTbl.Columns(2)

        ' Normalize values (trim + upper) and convert empty -> Nothing (DBNull)
        For Each dr As System.Data.DataRow In dTbl.Rows
            Dim v = If(dr(keyCol) Is Nothing OrElse IsDBNull(dr(keyCol)), String.Empty, dr(keyCol).ToString())
            v = v.Trim().ToUpperInvariant()
            If v = String.Empty Then
                dr(keyCol) = DBNull.Value
            Else
                dr(keyCol) = v
            End If
        Next

        ' Check uniqueness (ignore DBNull)
        Dim seen As New HashSet(Of String)(StringComparer.OrdinalIgnoreCase)
        Dim hasDuplicates As Boolean = False
        For Each dr As System.Data.DataRow In dTbl.Rows
            If dr.IsNull(keyCol) Then
                hasDuplicates = True : Exit For
            Else
                Dim s = dr(keyCol).ToString()
                If Not seen.Add(s) Then
                    hasDuplicates = True : Exit For
                End If
            End If
        Next

        If Not hasDuplicates Then
            pkHdr = keyCol.ColumnName
            dTbl.PrimaryKey = New System.Data.DataColumn() {keyCol}
        Else
            ' fallback: add surrogate integer primary key
            ' pick a unique column name (avoid collision with headers)
            Dim idName As String = "ID"
            Dim suffix As Integer = 1
            'While dTbl.Columns.Cast(Of System.Data.DataColumn)().Any(Function(c) String.Equals(c.ColumnName, idName, StringComparison.OrdinalIgnoreCase))
            While dTbl.Columns.Contains(idName)
                idName = "ID_" & suffix.ToString()
                suffix += 1
            End While

            ' create column and add it
            Dim idCol As New System.Data.DataColumn(idName, GetType(Integer))
            idCol.AutoIncrement = False        ' we'll populate existing rows explicitly
            dTbl.Columns.Add(idCol)

            ' populate values for existing rows (1-based)
            Dim i As Integer = 1
            For Each r As System.Data.DataRow In dTbl.Rows
                r(idCol) = i
                i += 1
            Next

            ' now enforce non-null and make it the PK
            idCol.AllowDBNull = False
            idCol.AutoIncrement = True         ' optional: enable for future new rows
            idCol.AutoIncrementSeed = i        ' continue after last assigned
            idCol.AutoIncrementStep = 1
            dTbl.PrimaryKey = New System.Data.DataColumn() {idCol}
        End If
    End Sub

    Public Sub SaveData(dT As System.Data.DataTable, dSht As String)
        Using pck As New ExcelPackage(New System.IO.FileInfo(Mfile))
            ' Delete the old worksheet (if exists)
            ' remove unnecessary columns 16 and up
            For x As Integer = dT.Columns.Count - 1 To 16 Step -1
                dT.Columns.RemoveAt(x)
            Next

            ' column widths for MASTER
            Dim width() As Integer = {6, 6, 14, 14, 23, 25, 5, 9, 11, 12, 12, 12, 9, 9, 10, 60}

            Try
                If pck.Workbook.Worksheets(dSht) IsNot Nothing Then
                    pck.Workbook.Worksheets.Delete(dSht)
                End If
            Catch
            End Try

            ' Use EPPlus worksheet type
            Dim ws = pck.Workbook.Worksheets.Add(dSht)
            ws.Cells("A1:P" & dT.Rows.Count).LoadFromDataTable(dT, True)
            ws.Rows.Height = 60
            ws.View.ShowGridLines = True
            ws.Cells.Style.Font.Name = "Times New Roman"
            ws.Cells.Style.WrapText = True
            ws.Cells.Style.Font.Size = 11
            'If StrComp(dSht, "Master") = 0 Then
            For clm As Integer = 1 To 16
                ws.Columns(clm).Width = width(clm - 1)
            Next
            'End If

            Dim headerRange As ExcelRange = ws.Cells("A1:P1")
            headerRange.Style.Fill.PatternType = ExcelFillStyle.Solid
            ' Set color using System.Drawing.Color
            headerRange.Style.Fill.BackgroundColor.SetColor(System.Drawing.Color.Gold)
            'headerRowRange.Style.WrapText = True
            headerRange.Style.Border.Top.Style = ExcelBorderStyle.Thin
            headerRange.Style.Border.Bottom.Style = ExcelBorderStyle.Thin
            headerRange.Style.Border.Left.Style = ExcelBorderStyle.Thin
            headerRange.Style.Border.Right.Style = ExcelBorderStyle.Thin
            pck.Save()
            MessageBox.Show(dSht & " exported successfully.")
        End Using
    End Sub


    'Append the data from the DataTable to the specified Excel sheet
    Public Sub ExportDataTableToExcel(ByVal dataTable As System.Data.DataTable, ByVal filePath As String)

        ' Create a new Excel package
        Dim fi = New FileInfo(Mfile)
        Dim dSht As String = "Master Sort State, City"
        Using pck As New ExcelPackage(fi)
            Try
                If pck.Workbook.Worksheets(dSht) IsNot Nothing Then
                    pck.Workbook.Worksheets.Delete(dSht)
                End If
                Dim ws = pck.Workbook.Worksheets.Add(dSht)
                ws.Cells("A1").LoadFromDataTable(dataTable, True)
                ws.Cells.AutoFitColumns()
                pck.Save() ' <-- ensure changes are written
            Catch ex As Exception
                MessageBox.Show($"SaveData failed: {ex.Message}")
                Throw
            End Try
        End Using

        'Using package As New ExcelPackage()
        '    ' Add a new worksheet to the workbook
        '    Dim worksheet As ExcelWorksheet = package.Workbook.Worksheets.Add("Master Sort State, City")

        '    ' Load the DataTable data into the worksheet starting at cell A1
        '    ' The second parameter (True) indicates that the first row of the DataTable contains column names (headers)
        '    Dim cellRange = worksheet.Cells("A1").LoadFromDataTable(dataTable, True)

        '    ' Optional: AutoFit columns for better presentation
        '    cellRange.AutoFitColumns()

        '    ' Save the Excel file
        '    Dim fileInfo As New FileInfo(filePath)
        '    package.SaveAs(fileInfo)
        'End Using
    End Sub

    Private Sub btnAddCall_Click(sender As Object, e As EventArgs) Handles btnAddCall.Click
        Me.Hide()
        Dim addForm As New NewAddForm()
        addForm.Show()
    End Sub

    Private Sub LoadMainForm_Click(sender As Object, e As EventArgs) Handles LoadMainForm.Click
        Me.Hide()
        Form2.Show()
    End Sub

    Private Sub BtnSaveChanges_Click(sender As Object, e As EventArgs) Handles BtnSaveChanges.Click
        ' tblRow = DataGridView1.Rows(0).Cells(15).Value
        If DataGridView1.DataSource Is Nothing Then Exit Sub
        ' Get pk column
        If dTbl.PrimaryKey Is Nothing OrElse dTbl.PrimaryKey.Length = 0 Then
            MessageBox.Show("No primary key set. Cannot save reliably.") : Return
        End If
        Dim pkCol As System.Data.DataColumn = dTbl.PrimaryKey(0)
        ' Use the DataRowView bound to the displayed row (safer than relying on an IDX cell)

        Dim rowView As DataRowView = Nothing
        Try

            rowView = TryCast(DataGridView1.Rows(0).DataBoundItem, DataRowView)

        Catch
            If rowView Is Nothing Then
                MessageBox.Show("Cannot determine bound row. Cancel save.")
                Return
            Else
                MessageBox.Show("Error, cannot save changes to record.")
            End If
        End Try
        Dim originalKey As String = Convert.ToString(rowView(pkCol.ColumnName)).Trim()
        Dim editedKey As String = Convert.ToString(DataGridView1.Rows(0).Cells(pkCol.Ordinal).Value).Trim()

        ' If PK changed, ensure no other row uses the new PK
        If Not String.Equals(originalKey, editedKey, StringComparison.OrdinalIgnoreCase) Then
            Dim existing As System.Data.DataRow = dTbl.Rows.Find(editedKey)
            If existing IsNot Nothing Then
                MessageBox.Show("A row with that callsign already exists. Choose a different callsign.")
                Return
            End If
        End If

        ' Find the actual target row in dTbl by original key
        Dim targetRow As System.Data.DataRow = dTbl.Rows.Find(originalKey)
        If targetRow Is Nothing Then
            MessageBox.Show("Target row not found in master table. Cancel save.")
            Return
        End If
        Dim words() As String
        targetRow.BeginEdit()

        For i As Integer = 0 To dTbl.Columns.Count - 1
            If i = 9 Or i = 14 Then
                words = DataGridView1.Rows(0).Cells(i).Value.ToString().Split(New Char() {" "c}, StringSplitOptions.RemoveEmptyEntries)
                words(0) = words(0).Trim() ' Trim any leading/trailing spaces from the first word
                targetRow(i) = words(0)
            Else
                targetRow(i) = DataGridView1.Rows(0).Cells(i).Value
            End If
            'targetRow(i) = DataGridView1.Rows(0).Cells(i).Value
        Next
        targetRow.EndEdit()

        MessageBox.Show("Changes saved to DataTable.")
    End Sub

    Private Sub BtnExit_Click(sender As Object, e As EventArgs) Handles BtnExit.Click
        If modified Then
            If MessageBox.Show("Save data to Master file?", "Exit Info", MessageBoxButtons.YesNo, MessageBoxIcon.Question) = DialogResult.No Then
                modified = False
            End If
        End If
        If Not modified Then Environment.Exit(0)
        BtnSaveChanges_Click(Nothing, Nothing)
        modified = False

        Dim myDate As String = DateTime.Now.ToString("MMM-dd-yy")
        Dim filePath As String = Mfile ' Specify your desired file path
        Dim fileInfo As New System.IO.FileInfo(filePath)
        'Dim worksheet As ExcelWorksheets

        Using package As New ExcelPackage(filePath)
            ' Add a worksheet to the workbook
            If package.Workbook.Worksheets("Master") IsNot Nothing Then
                Dim reply As MessageBoxOptions = MessageBox.Show("Do you want to write the changes to the Master file?", "Confirm Update", MessageBoxButtons.YesNo, MessageBoxIcon.Question)
                If reply = DialogResult.Yes Then
                    MakeBackupCopy(Mfile, Mfile & "_backup")
                    package.Workbook.Worksheets.Delete("Master")
                    ' it will be rewritten from dTbl below
                Else
                    MessageBox.Show("Update cancelled.")
                    Environment.Exit(0)
                    'Return
                End If
            End If
            If package.Workbook.VbaProject Is Nothing Then
                package.Workbook.CreateVBAProject()
            End If

            'package.Workbook.Worksheets.Add("Master")
            Dim worksheet = package.Workbook.Worksheets.Add("Master")

            ' Load data from the DataTable into the worksheet, including headers
            worksheet.Cells("A1").LoadFromDataTable(dTbl, True)
            worksheet.Cells("C1").Value = "Revised" & vbLf & myDate & vbLf & "Callsign" ' Ensure header is correct
            ' Optional: Autofit columns for better readability
            worksheet.Cells.AutoFitColumns()
            worksheet.Cells.Style.WrapText = True
            Dim Rng As ExcelRange = worksheet.Cells("A1:P1")
            Rng.Style.Fill.PatternType = ExcelFillStyle.Solid
            Rng.Style.Fill.BackgroundColor.SetColor(ColorTranslator.FromHtml("#FAC540"))
            ' Rng.Style.Font.Color.SetColor(Color.Goldenrod)
            ' Save the Excel file
            package.SaveAs(filePath)
            MessageBox.Show("Data exported to Excel successfully!")
        End Using

        Environment.Exit(0)
        'Close()

    End Sub


    Public Sub MakeBackupCopy(originalFilePath As String, backupFolderPath As String)

        ' Create a FileInfo object for the original file
        Dim originalFile As New FileInfo(originalFilePath)

        If Not originalFile.Exists Then
            Console.WriteLine("Original file not found.")
            Return
        End If

        ' Define the backup file name (e.g., adding a timestamp)
        Dim backupFileName As String = System.IO.Path.GetFileNameWithoutExtension(originalFile.Name) & "_Backup_" & DateTime.Now.ToString("yyyyMMddHHmm") & System.IO.Path.GetExtension(originalFile.Name)
        Dim backupFilePath As String = System.IO.Path.Combine(backupFolderPath, backupFileName)
        Dim backupFile As New FileInfo(backupFilePath)

        ' Ensure the backup directory exists
        Directory.CreateDirectory(backupFolderPath)

        ' Open the original workbook in a using block to ensure proper disposal
        Using package As New ExcelPackage(originalFile)
            ' Save the package to the new backup file path using SaveAs
            ' This creates a new file without modifying the original file in memory
            package.SaveAs(backupFile)
        End Using

        MessageBox.Show($"Backup copy created successfully: {backupFilePath}" & vbLf & "Reminder: Reduce clutter by deleting old backups periodically.")
    End Sub

    ' Example Usage:
    ' Call MakeBackupCopy("C:\Temp\MyOriginalFile.xlsx", "C:\Temp\Backups")


    Private Sub BtnClearCall_Click(sender As Object, e As EventArgs) Handles BtnClearCall.Click
        DataGridView1.DataSource = Nothing
        DataGridView1.Hide()
        tbF1Callsign.Text = ""
    End Sub

    Private Sub tbF1Callsign_KeyDown(sender As Object, e As KeyEventArgs) Handles tbF1Callsign.KeyDown
        If e.KeyCode <> Keys.Enter Then
            Exit Sub
        Else
            'MessageBox.Show("Enter key pressed")
            SendKeys.Send("{Tab}")
            ' Look up the callsign in the database and auto-fill other fields if found
            ' If Not found, fill in prefix and suffix and clear the other fields
            Dim callsign As String = tbF1Callsign.Text.Trim().ToUpper()
        End If

    End Sub

    Private Sub DataGridView1_CellValueChanged(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellValueChanged
        Dim selectedCell As DataGridViewCell = DataGridView1.Rows(e.RowIndex).Cells(e.ColumnIndex)
        If StrComp(cellValue, selectedCell.Value) <> 0 Then modified = True
        DataGridView1.ClearSelection()
        cellValue = ""
    End Sub

    Private Sub tbF1Callsign_Exit(sender As Object, e As EventArgs)
        Dim aTbl = dTbl.Clone
        DataGridView1.Columns(2).ReadOnly = True
        DataGridView1.DefaultCellStyle.SelectionBackColor = DataGridView1.DefaultCellStyle.BackColor
        ' Optionally, set the selection fore color to be the same as the regular fore color
        DataGridView1.DefaultCellStyle.SelectionForeColor = DataGridView1.DefaultCellStyle.ForeColor
        DataGridView1.Refresh()
        Dim SrchStr As String = tbF1Callsign.Text.Trim().ToUpperInvariant()
        If SrchStr = "" Then Exit Sub

        ' prefer using existing primary key when available
        Dim rw As System.Data.DataRow = Nothing
        If dTbl.PrimaryKey IsNot Nothing AndAlso dTbl.PrimaryKey.Length = 1 AndAlso dTbl.PrimaryKey(0).ColumnName = dTbl.Columns(2).ColumnName Then
            rw = dTbl.Rows.Find(SrchStr)
        Else
            ' safe LINQ lookup that doesn't require setting PrimaryKey
            rw = dTbl.Rows.Cast(Of System.Data.DataRow)().
                 FirstOrDefault(Function(r) String.Equals(Convert.ToString(r(2)).Trim().ToUpperInvariant(), SrchStr, StringComparison.OrdinalIgnoreCase))
        End If

        If rw IsNot Nothing Then
            Dim bTbl = dTbl.Clone()
            bTbl.ImportRow(rw)
            DataGridView1.DataSource = bTbl
            'DataGridView1_CellFormatting(Nothing, e)
        Else
            MessageBox.Show("Callsign not found.")
        End If


        DataGridView1.AutoResizeColumns()
        DataGridView1.ClearSelection()
        DataGridView1.Update()
        DataGridView1.Refresh()

    End Sub


    Private Sub tbF1Callsign_LostFocus(sender As Object, e As EventArgs) Handles tbF1Callsign.LostFocus
        If Len(tbF1Callsign.Text) = 0 Then Exit Sub
        Dim aTbl = dTbl.Clone()
        Dim str2lookup As String = tbF1Callsign.Text.Trim().ToUpper      'Invariant()
        'If str2lookup = "" Then Exit Sub

        DataGridView1.DefaultCellStyle.SelectionBackColor = DataGridView1.DefaultCellStyle.BackColor
        DataGridView1.DefaultCellStyle.SelectionForeColor = DataGridView1.DefaultCellStyle.ForeColor
        DataGridView1.Refresh()
        DataGridView1.Show()

        ' Safe lookup: only use Rows.Find when the PK is actually the expected column
        Dim rw As System.Data.DataRow = Nothing
        If dTbl.PrimaryKey IsNot Nothing AndAlso dTbl.PrimaryKey.Length = 1 AndAlso dTbl.PrimaryKey(0) Is dTbl.Columns(2) Then
            rw = dTbl.Rows.Find(str2lookup)
        Else
            rw = dTbl.Rows.Cast(Of System.Data.DataRow)().
             FirstOrDefault(Function(r) String.Equals(Convert.ToString(r(2)).Trim().ToUpperInvariant(), str2lookup, StringComparison.OrdinalIgnoreCase))
        End If

        If rw IsNot Nothing Then
            aTbl.ImportRow(rw)
            DataGridView1.DataSource = aTbl
        Else
            MessageBox.Show("Callsign not found.")
        End If

        DataGridView1.AutoResizeColumns()
        'DataGridView1.ClearSelection()
        DataGridView1.Update()
        DataGridView1.Refresh()
    End Sub

    Private Sub DataGridView1_CellEndEdit(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellEndEdit
        Dim activecell As DataGridViewCell = DataGridView1.CurrentCell
        If activecell.ColumnIndex <= 2 Then
            MessageBox.Show("Editing a call sign is not permitted.  You can make this call inactive and enter the new call.")
            DataGridView1.CancelEdit()
            DataGridView1.ClearSelection()
            DataGridView1.Refresh()
            tbF1Callsign.Select()
            SendKeys.Send("{Tab}")
        Else
            BtnSaveChanges.PerformClick()
        End If
    End Sub

    Private Sub DataGridView1_CellEnter(sender As Object, e As DataGridViewCellEventArgs) Handles DataGridView1.CellEnter
        Dim thisCell As DataGridViewCell = DataGridView1.Rows(e.RowIndex).Cells(e.ColumnIndex)
        cellValue = thisCell.Value
    End Sub
End Class