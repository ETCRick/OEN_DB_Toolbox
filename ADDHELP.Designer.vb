<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class ADDHELP
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()>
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
    <System.Diagnostics.DebuggerStepThrough()>
    Private Sub InitializeComponent(autoScaleMode As AutoScaleMode)
        Dim resources As System.ComponentModel.ComponentResourceManager = New System.ComponentModel.ComponentResourceManager(GetType(ADDHELP))
        tbAddHelp = New TextBox()
        LblAddCaller = New Label()
        Button1 = New Button()
        SuspendLayout()
        ' 
        ' tbAddHelp
        ' 
        tbAddHelp.BackColor = Color.FromArgb(CByte(64), CByte(64), CByte(64))
        tbAddHelp.Font = New Font("Times New Roman", 14.0F, FontStyle.Regular, GraphicsUnit.Point, CByte(0))
        tbAddHelp.ForeColor = Color.Yellow
        tbAddHelp.HideSelection = False
        tbAddHelp.Location = New Point(10, 31)
        tbAddHelp.MinimumSize = New Size(700, 300)
        tbAddHelp.Multiline = True
        tbAddHelp.Name = "tbAddHelp"
        tbAddHelp.ReadOnly = True
        tbAddHelp.Size = New Size(700, 300)
        tbAddHelp.TabIndex = 0
        tbAddHelp.Text = resources.GetString("tbAddHelp.Text")
        ' 
        ' LblAddCaller
        ' 
        LblAddCaller.AutoSize = True
        LblAddCaller.BackColor = Color.FromArgb(CByte(0), CByte(0), CByte(192))
        LblAddCaller.Font = New Font("Times New Roman", 14.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblAddCaller.ForeColor = Color.White
        LblAddCaller.Location = New Point(183, 5)
        LblAddCaller.Name = "LblAddCaller"
        LblAddCaller.Size = New Size(336, 22)
        LblAddCaller.TabIndex = 1
        LblAddCaller.Text = "HELP FOR ADD OR EDIT A CALLER"
        ' 
        ' Button1
        ' 
        Button1.BackColor = Color.Blue
        Button1.Font = New Font("Times New Roman", 18.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        Button1.ForeColor = Color.White
        Button1.Location = New Point(251, 337)
        Button1.Name = "Button1"
        Button1.Size = New Size(175, 38)
        Button1.TabIndex = 2
        Button1.Text = "CLOSE"
        Button1.UseVisualStyleBackColor = False
        ' 
        ' ADDHELP
        ' 
        AutoScaleDimensions = New SizeF(7.0F, 15.0F)
        autoScaleMode = AutoScaleMode.Font
        BackColor = Color.FromArgb(CByte(255), CByte(255), CByte(192))
        ClientSize = New Size(724, 381)
        Controls.Add(Button1)
        Controls.Add(LblAddCaller)
        Controls.Add(tbAddHelp)
        Name = "ADDHELP"
        Text = "ADDHELP"
        ResumeLayout(False)
        PerformLayout()
    End Sub

    Friend WithEvents tbAddHelp As TextBox
    Friend WithEvents LblAddCaller As Label
    Friend WithEvents Button1 As Button
    ' Public Property AutoScaleDimensions As SizeF
    ' Public Property BackColor As Color.White
End Class
