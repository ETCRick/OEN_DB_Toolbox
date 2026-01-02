<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class Form2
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
        btnLookup = New Button()
        lblControlPanel = New Label()
        btnUpdate = New Button()
        btnRosters = New Button()
        btneXIT = New Button()
        Button1 = New Button()
        PictureBox1 = New PictureBox()
        CType(PictureBox1, ComponentModel.ISupportInitialize).BeginInit()
        SuspendLayout()
        ' 
        ' btnLookup
        ' 
        btnLookup.BackColor = Color.FromArgb(CByte(192), CByte(255), CByte(192))
        btnLookup.Font = New Font("Times New Roman", 14.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        btnLookup.Location = New Point(518, 51)
        btnLookup.Name = "btnLookup"
        btnLookup.Size = New Size(161, 79)
        btnLookup.TabIndex = 0
        btnLookup.Text = "ADD OR EDIT CALLERS"
        btnLookup.UseVisualStyleBackColor = False
        ' 
        ' lblControlPanel
        ' 
        lblControlPanel.Font = New Font("Times New Roman", 18F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        lblControlPanel.ForeColor = Color.Cyan
        lblControlPanel.Location = New Point(160, 7)
        lblControlPanel.Name = "lblControlPanel"
        lblControlPanel.Size = New Size(400, 25)
        lblControlPanel.TabIndex = 1
        lblControlPanel.Text = "OEN Database Editor Control Panel"
        lblControlPanel.TextAlign = ContentAlignment.MiddleCenter
        ' 
        ' btnUpdate
        ' 
        btnUpdate.BackColor = Color.FromArgb(CByte(192), CByte(255), CByte(255))
        btnUpdate.Font = New Font("Times New Roman", 14.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        btnUpdate.Location = New Point(313, 51)
        btnUpdate.Name = "btnUpdate"
        btnUpdate.Size = New Size(160, 79)
        btnUpdate.TabIndex = 2
        btnUpdate.Text = "MONTHLY  WORKSHEET UPDATES"
        btnUpdate.UseVisualStyleBackColor = False
        ' 
        ' btnRosters
        ' 
        btnRosters.BackColor = Color.FromArgb(CByte(255), CByte(255), CByte(128))
        btnRosters.Font = New Font("Times New Roman", 14.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        btnRosters.Location = New Point(313, 136)
        btnRosters.Name = "btnRosters"
        btnRosters.Size = New Size(160, 79)
        btnRosters.TabIndex = 3
        btnRosters.Text = "GENERATE ROSTER SHEETS" & vbCrLf
        btnRosters.UseVisualStyleBackColor = False
        ' 
        ' btneXIT
        ' 
        btneXIT.BackColor = Color.Red
        btneXIT.Font = New Font("Times New Roman", 18F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        btneXIT.ForeColor = SystemColors.ButtonHighlight
        btneXIT.Location = New Point(412, 221)
        btneXIT.Name = "btneXIT"
        btneXIT.Size = New Size(160, 79)
        btneXIT.TabIndex = 4
        btneXIT.Text = " EXIT"
        btneXIT.UseVisualStyleBackColor = False
        ' 
        ' Button1
        ' 
        Button1.BackColor = Color.FromArgb(CByte(192), CByte(255), CByte(192))
        Button1.BackgroundImageLayout = ImageLayout.Center
        Button1.Font = New Font("Times New Roman", 14.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        Button1.Location = New Point(518, 136)
        Button1.Name = "Button1"
        Button1.Size = New Size(161, 79)
        Button1.TabIndex = 5
        Button1.Text = "FORM 3"
        Button1.UseVisualStyleBackColor = False
        ' 
        ' PictureBox1
        ' 
        '  PictureBox1.BackgroundImageLayout = ImageLayout.Center
        '  PictureBox1.Image = My.Resources.Resources.OEN_Logo25pct
        '  PictureBox1.InitialImage = Nothing
        '  PictureBox1.Location = New Point(17, 51)
        '  PictureBox1.Name = "PictureBox1"
        '  PictureBox1.Size = New Size(240, 180)
        ' PictureBox1.TabIndex = 6
        ' PictureBox1.TabStop = False
        ' 
        ' Form2
        ' 
        AutoScaleDimensions = New SizeF(7F, 15F)
        AutoScaleMode = AutoScaleMode.Font
        BackColor = Color.Black
        BackgroundImageLayout = ImageLayout.Zoom
        ClientSize = New Size(734, 311)
        Controls.Add(PictureBox1)
        Controls.Add(Button1)
        Controls.Add(btneXIT)
        Controls.Add(btnRosters)
        Controls.Add(btnUpdate)
        Controls.Add(lblControlPanel)
        Controls.Add(btnLookup)
        Name = "Form2"
        Text = "Form2"
        CType(PictureBox1, ComponentModel.ISupportInitialize).EndInit()
        ResumeLayout(False)
    End Sub

    Friend WithEvents btnLookup As Button
    Friend WithEvents lblControlPanel As Label
    Friend WithEvents btnUpdate As Button
    Friend WithEvents btnRosters As Button
    Friend WithEvents btneXIT As Button
    Friend WithEvents Button1 As Button
    Friend WithEvents PictureBox1 As PictureBox
End Class
