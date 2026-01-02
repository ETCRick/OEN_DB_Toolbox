<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Class Form1
    Inherits System.Windows.Forms.Form

    'Form overrides dispose to clean up the component list.
    <System.Diagnostics.DebuggerNonUserCode()>
    Protected Overrides Sub Dispose(disposing As Boolean)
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
    Private Sub InitializeComponent()
        Dim DataGridViewCellStyle1 As DataGridViewCellStyle = New DataGridViewCellStyle()
        Dim DataGridViewCellStyle2 As DataGridViewCellStyle = New DataGridViewCellStyle()
        btnAddCall = New Button()
        LoadMainForm = New Button()
        tbF1Callsign = New TextBox()
        lblCallSignEntry = New Label()
        DataGridView1 = New DataGridView()
        BtnSaveChanges = New Button()
        BtnExit = New Button()
        BtnClearCall = New Button()
        PictureBox1 = New PictureBox()
        btnHelp = New Button()
        CType(DataGridView1, ComponentModel.ISupportInitialize).BeginInit()
        CType(PictureBox1, ComponentModel.ISupportInitialize).BeginInit()
        SuspendLayout()
        ' 
        ' btnAddCall
        ' 
        btnAddCall.BackColor = Color.FromArgb(CByte(192), CByte(255), CByte(255))
        btnAddCall.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        btnAddCall.Location = New Point(324, 39)
        btnAddCall.Name = "btnAddCall"
        btnAddCall.Size = New Size(135, 55)
        btnAddCall.TabIndex = 1
        btnAddCall.Text = "ADD OR EDIT CALLER (Form)"
        btnAddCall.UseVisualStyleBackColor = False
        ' 
        ' LoadMainForm
        ' 
        LoadMainForm.BackColor = Color.FromArgb(CByte(255), CByte(128), CByte(255))
        LoadMainForm.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LoadMainForm.Location = New Point(517, 40)
        LoadMainForm.Name = "LoadMainForm"
        LoadMainForm.Size = New Size(125, 55)
        LoadMainForm.TabIndex = 4
        LoadMainForm.Text = "LOAD MAIN FORM"
        LoadMainForm.UseVisualStyleBackColor = False
        ' 
        ' tbF1Callsign
        ' 
        tbF1Callsign.BackColor = Color.FromArgb(CByte(255), CByte(255), CByte(128))
        tbF1Callsign.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbF1Callsign.Location = New Point(340, 159)
        tbF1Callsign.Name = "tbF1Callsign"
        tbF1Callsign.Size = New Size(95, 26)
        tbF1Callsign.TabIndex = 5
        ' 
        ' lblCallSignEntry
        ' 
        lblCallSignEntry.AutoSize = True
        lblCallSignEntry.Font = New Font("Times New Roman", 9.75F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        lblCallSignEntry.ForeColor = Color.Yellow
        lblCallSignEntry.Location = New Point(301, 124)
        lblCallSignEntry.Name = "lblCallSignEntry"
        lblCallSignEntry.Size = New Size(195, 30)
        lblCallSignEntry.TabIndex = 6
        lblCallSignEntry.Text = "For a quick lookup or edit, Enter a " & vbCrLf & "Full Calls Sign and Press Enter"
        ' 
        ' DataGridView1
        ' 
        DataGridView1.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.AllCells
        DataGridView1.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells
        DataGridView1.BackgroundColor = Color.Black
        DataGridView1.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize
        DataGridViewCellStyle1.Alignment = DataGridViewContentAlignment.MiddleCenter
        DataGridViewCellStyle1.BackColor = SystemColors.Window
        DataGridViewCellStyle1.Font = New Font("Segoe UI", 9.0F)
        DataGridViewCellStyle1.ForeColor = SystemColors.ControlText
        DataGridViewCellStyle1.SelectionBackColor = SystemColors.Highlight
        DataGridViewCellStyle1.SelectionForeColor = SystemColors.HighlightText
        DataGridViewCellStyle1.WrapMode = DataGridViewTriState.True
        DataGridView1.DefaultCellStyle = DataGridViewCellStyle1
        DataGridView1.Location = New Point(17, 218)
        DataGridView1.MultiSelect = False
        DataGridView1.Name = "DataGridView1"
        DataGridView1.RowHeadersWidthSizeMode = DataGridViewRowHeadersWidthSizeMode.AutoSizeToAllHeaders
        DataGridViewCellStyle2.BackColor = Color.FromArgb(CByte(192), CByte(255), CByte(192))
        DataGridViewCellStyle2.Font = New Font("Times New Roman", 11.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        DataGridView1.RowsDefaultCellStyle = DataGridViewCellStyle2
        DataGridView1.Size = New Size(1650, 110)
        DataGridView1.TabIndex = 7
        ' 
        ' BtnSaveChanges
        ' 
        BtnSaveChanges.BackColor = Color.FromArgb(CByte(192), CByte(255), CByte(192))
        BtnSaveChanges.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        BtnSaveChanges.Location = New Point(699, 39)
        BtnSaveChanges.Name = "BtnSaveChanges"
        BtnSaveChanges.Size = New Size(125, 55)
        BtnSaveChanges.TabIndex = 8
        BtnSaveChanges.Text = "Save Changes to DataTable"
        BtnSaveChanges.UseVisualStyleBackColor = False
        ' 
        ' BtnExit
        ' 
        BtnExit.BackColor = Color.FromArgb(CByte(255), CByte(128), CByte(128))
        BtnExit.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        BtnExit.Location = New Point(870, 24)
        BtnExit.Name = "BtnExit"
        BtnExit.Size = New Size(145, 80)
        BtnExit.TabIndex = 10
        BtnExit.Text = "Exit App &&" & vbLf & " (Optionally) Save to Master File"
        BtnExit.UseVisualStyleBackColor = False
        ' 
        ' BtnClearCall
        ' 
        BtnClearCall.BackColor = Color.FromArgb(CByte(192), CByte(255), CByte(255))
        BtnClearCall.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        BtnClearCall.Location = New Point(482, 156)
        BtnClearCall.Name = "BtnClearCall"
        BtnClearCall.Size = New Size(145, 30)
        BtnClearCall.TabIndex = 11
        BtnClearCall.Text = "<<  Clear Call Sign"
        BtnClearCall.UseVisualStyleBackColor = False
        ' 
        ' PictureBox1
        ' 
        'PictureBox1.Image = My.Resources.Resources.OEN_Logo25pct
        'PictureBox1.Location = New Point(12, 9)
        'PictureBox1.Name = "PictureBox1"
        'PictureBox1.Size = New Size(240, 180)
        'PictureBox1.TabIndex = 13
        'PictureBox1.TabStop = False
        '' 
        ' btnHelp
        ' 
        btnHelp.BackColor = Color.Yellow
        btnHelp.Font = New Font("Times New Roman", 18.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        btnHelp.Location = New Point(1069, 22)
        btnHelp.Name = "btnHelp"
        btnHelp.Size = New Size(145, 80)
        btnHelp.TabIndex = 14
        btnHelp.Text = "HELP"
        btnHelp.UseVisualStyleBackColor = False
        ' 
        ' Form1
        ' 
        AccessibleRole = AccessibleRole.None
        AutoScaleDimensions = New SizeF(7.0F, 15.0F)
        AutoScaleMode = AutoScaleMode.Font
        BackColor = Color.Black
        ClientSize = New Size(1684, 336)
        Controls.Add(btnHelp)
        Controls.Add(PictureBox1)
        Controls.Add(BtnClearCall)
        Controls.Add(BtnExit)
        Controls.Add(BtnSaveChanges)
        Controls.Add(DataGridView1)
        Controls.Add(lblCallSignEntry)
        Controls.Add(tbF1Callsign)
        Controls.Add(LoadMainForm)
        Controls.Add(btnAddCall)
        Name = "Form1"
        Text = "LOOK UP OR EDIT CALLER"
        CType(DataGridView1, ComponentModel.ISupportInitialize).EndInit()
        CType(PictureBox1, ComponentModel.ISupportInitialize).EndInit()
        ResumeLayout(False)
        PerformLayout()
    End Sub
    Friend WithEvents btnAddCall As Button
    Friend WithEvents LoadMainForm As Button
    Friend WithEvents tbF1Callsign As TextBox
    Friend WithEvents lblCallSignEntry As Label
    Friend WithEvents DataGridView1 As DataGridView
    Friend WithEvents BtnSaveChanges As Button
    Friend WithEvents BtnExit As Button
    Friend WithEvents BtnClearCall As Button
    Friend WithEvents PictureBox1 As PictureBox
    Friend WithEvents btnHelp As Button

End Class
