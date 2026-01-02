<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class frmWait
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()> _
    Protected Overrides Sub Dispose(ByVal disposing As Boolean)
        Try
            If disposing AndAlso components IsNot Nothing Then
                components.Dispose()
            End If
        Finally
            MyBase.Dispose(disposing)
        End Try
    End Sub

    'Required by the Windows Form Designer
    Private components As System.ComponentModel.IContainer

    'NOTE: The following procedure is required by the Windows Form Designer
    'It can be modified using the Windows Form Designer.  
    'Do not modify it using the code editor.
    <System.Diagnostics.DebuggerStepThrough()> _
    Private Sub InitializeComponent()
        tbInfo = New TextBox()
        SuspendLayout()
        ' 
        ' tbInfo
        ' 
        tbInfo.BackColor = Color.FromArgb(CByte(255), CByte(255), CByte(192))
        tbInfo.Location = New Point(46, 25)
        tbInfo.Margin = New Padding(4)
        tbInfo.Name = "tbInfo"
        tbInfo.Size = New Size(241, 29)
        tbInfo.TabIndex = 0
        tbInfo.Text = "Working...  Please Be Patient."
        ' 
        ' frmWait
        ' 
        AutoScaleDimensions = New SizeF(10F, 21F)
        AutoScaleMode = AutoScaleMode.Font
        BackColor = SystemColors.ActiveCaptionText
        ClientSize = New Size(334, 85)
        Controls.Add(tbInfo)
        Font = New Font("Segoe UI", 12F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        Location = New Point(400, 300)
        Margin = New Padding(4)
        Name = "frmWait"
        StartPosition = FormStartPosition.Manual
        Text = "INFO"
        ResumeLayout(False)
        PerformLayout()
    End Sub

    Friend WithEvents tbInfo As TextBox
End Class
