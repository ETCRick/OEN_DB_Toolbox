Public Class ADDHELP

    Private Sub Button1_Click(sender As Object, e As EventArgs) Handles Button1.Click
        Me.Close()
    End Sub

    Private Sub ADDHELP_Load(sender As Object, e As EventArgs) Handles MyBase.Load

    End Sub

    Private Sub ADDHELP_Activated(sender As Object, e As EventArgs) Handles Me.Activated
        ' Set the cursor to the start of the text and ensure no text is selected
        tbAddHelp.SelectionStart = 0
        tbAddHelp.SelectionLength = 0
        ' Ensure the TextBox still has focus if needed
        tbAddHelp.Select()
    End Sub

End Class