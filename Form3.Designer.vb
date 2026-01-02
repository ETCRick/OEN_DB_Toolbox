<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class Form3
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
        DGV1 = New DataGridView()
        DGV2 = New DataGridView()
        Button1 = New Button()
        CType(DGV1, ComponentModel.ISupportInitialize).BeginInit()
        CType(DGV2, ComponentModel.ISupportInitialize).BeginInit()
        SuspendLayout()
        ' 
        ' DGV1
        ' 
        DGV1.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize
        DGV1.Location = New Point(3, 6)
        DGV1.Name = "DGV1"
        DGV1.Size = New Size(1275, 340)
        DGV1.TabIndex = 0
        ' 
        ' DGV2
        ' 
        DGV2.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize
        DGV2.Location = New Point(12, 379)
        DGV2.Name = "DGV2"
        DGV2.Size = New Size(1275, 326)
        DGV2.TabIndex = 1
        ' 
        ' Button1
        ' 
        Button1.Location = New Point(512, 351)
        Button1.Name = "Button1"
        Button1.Size = New Size(211, 26)
        Button1.TabIndex = 2
        Button1.Text = "BACK TO MAIN FORM"
        Button1.UseVisualStyleBackColor = True
        ' 
        ' Form3
        ' 
        AutoScaleDimensions = New SizeF(7F, 15F)
        AutoScaleMode = AutoScaleMode.Font
        ClientSize = New Size(1290, 734)
        Controls.Add(Button1)
        Controls.Add(DGV2)
        Controls.Add(DGV1)
        Name = "Form3"
        Text = "Form3"
        CType(DGV1, ComponentModel.ISupportInitialize).EndInit()
        CType(DGV2, ComponentModel.ISupportInitialize).EndInit()
        ResumeLayout(False)
    End Sub

    Friend WithEvents DGV1 As DataGridView
    Friend WithEvents DGV2 As DataGridView
    Friend WithEvents Button1 As Button
End Class
