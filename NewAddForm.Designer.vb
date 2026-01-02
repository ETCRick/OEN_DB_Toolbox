Imports System.ComponentModel
Imports System.Drawing

<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()>
Partial Class NewAddForm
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
    Private Sub InitializeComponent()
        components = New System.ComponentModel.Container()
        LblAddCaller = New Label()
        tbPrefix = New TextBox()
        LblPrefix = New Label()
        LblSuffix = New Label()
        tbSuffix = New TextBox()
        LblInfo = New Label()
        tbFirstName = New TextBox()
        LblFirstName = New Label()
        tbLastName = New TextBox()
        LblLastName = New Label()
        tbCity = New TextBox()
        LblCity = New Label()
        LblState = New Label()
        tbState = New TextBox()
        tbNetStatus = New TextBox()
        LblNetStatus = New Label()
        LblLink = New Label()
        tbLink = New TextBox()
        tbMbrNum = New TextBox()
        LblMbrNum = New Label()
        tbMbrDate = New TextBox()
        LblMbrDate = New Label()
        LblLicense = New Label()
        tbLicStat = New TextBox()
        LblSK_DMo = New Label()
        tbSKMonth = New TextBox()
        LBL = New Label()
        tbLastUpdate = New TextBox()
        tbPriorComments = New TextBox()
        LblNewCmts = New Label()
        tbSKYear = New TextBox()
        LblSK_Yr = New Label()
        tbNewComment = New TextBox()
        Label7 = New Label()
        BtnExitToMain = New Button()
        BtnSaveEntry = New Button()
        btnClear = New Button()
        tbInfo = New TextBox()
        LblCmtNote = New Label()
        PictureBox1 = New PictureBox()
        ToolTip1 = New ToolTip(components)
        tbCallsign = New TextBox()
        Button1 = New Button()
        GroupBox1 = New GroupBox()
        LblCallsign = New Label()
        CType(PictureBox1, System.ComponentModel.ISupportInitialize).BeginInit()
        GroupBox1.SuspendLayout()
        SuspendLayout()
        ' 
        ' LblAddCaller
        ' 
        LblAddCaller.AutoSize = True
        LblAddCaller.BackColor = Color.FromArgb(CByte(0), CByte(0), CByte(192))
        LblAddCaller.Font = New Font("Times New Roman", 14.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblAddCaller.ForeColor = Color.White
        LblAddCaller.Location = New Point(271, 8)
        LblAddCaller.Name = "LblAddCaller"
        LblAddCaller.Size = New Size(236, 22)
        LblAddCaller.TabIndex = 0
        LblAddCaller.Text = "ADD OR EDIT A CALLER"
        ' 
        ' tbPrefix
        ' 
        tbPrefix.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbPrefix.Location = New Point(38, 109)
        tbPrefix.Name = "tbPrefix"
        tbPrefix.Size = New Size(50, 26)
        tbPrefix.TabIndex = 1
        ' 
        ' LblPrefix
        ' 
        LblPrefix.AutoSize = True
        LblPrefix.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblPrefix.ForeColor = Color.White
        LblPrefix.Location = New Point(38, 91)
        LblPrefix.Name = "LblPrefix"
        LblPrefix.Size = New Size(41, 15)
        LblPrefix.TabIndex = 2
        LblPrefix.Text = "Prefix"
        ' 
        ' LblSuffix
        ' 
        LblSuffix.AutoSize = True
        LblSuffix.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblSuffix.ForeColor = Color.White
        LblSuffix.Location = New Point(94, 92)
        LblSuffix.Name = "LblSuffix"
        LblSuffix.Size = New Size(41, 15)
        LblSuffix.TabIndex = 4
        LblSuffix.Text = "Suffix"
        ' 
        ' tbSuffix
        ' 
        tbSuffix.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbSuffix.Location = New Point(94, 109)
        tbSuffix.Name = "tbSuffix"
        tbSuffix.Size = New Size(55, 26)
        tbSuffix.TabIndex = 3
        ' 
        ' LblInfo
        ' 
        LblInfo.AutoSize = True
        LblInfo.BackColor = Color.Red
        LblInfo.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold Or FontStyle.Italic, GraphicsUnit.Point, CByte(0))
        LblInfo.ForeColor = Color.Yellow
        LblInfo.Location = New Point(55, 39)
        LblInfo.Name = "LblInfo"
        LblInfo.Size = New Size(657, 19)
        LblInfo.TabIndex = 7
        LblInfo.Text = "ENTER THE FULL CALL IN THE CALL SIGN TEXT BOX AND PRESS <Enter> TO BEGIN"
        ' 
        ' tbFirstName
        ' 
        tbFirstName.BackColor = Color.FromArgb(CByte(255), CByte(255), CByte(192))
        tbFirstName.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbFirstName.Location = New Point(274, 110)
        tbFirstName.Name = "tbFirstName"
        tbFirstName.Size = New Size(110, 26)
        tbFirstName.TabIndex = 8
        ' 
        ' LblFirstName
        ' 
        LblFirstName.AutoSize = True
        LblFirstName.Font = New Font("Segoe UI", 11.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblFirstName.ForeColor = Color.Red
        LblFirstName.Location = New Point(276, 90)
        LblFirstName.Name = "LblFirstName"
        LblFirstName.Size = New Size(86, 20)
        LblFirstName.TabIndex = 9
        LblFirstName.Text = "First Name"
        ' 
        ' tbLastName
        ' 
        tbLastName.BackColor = Color.White
        tbLastName.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbLastName.Location = New Point(402, 110)
        tbLastName.Name = "tbLastName"
        tbLastName.Size = New Size(110, 26)
        tbLastName.TabIndex = 10
        ' 
        ' LblLastName
        ' 
        LblLastName.AutoSize = True
        LblLastName.Font = New Font("Segoe UI", 11.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblLastName.ForeColor = Color.White
        LblLastName.Location = New Point(406, 90)
        LblLastName.Name = "LblLastName"
        LblLastName.Size = New Size(84, 20)
        LblLastName.TabIndex = 11
        LblLastName.Text = "Last Name"
        ' 
        ' tbCity
        ' 
        tbCity.BackColor = Color.FromArgb(CByte(255), CByte(255), CByte(192))
        tbCity.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbCity.Location = New Point(529, 110)
        tbCity.Name = "tbCity"
        tbCity.Size = New Size(130, 26)
        tbCity.TabIndex = 12
        ' 
        ' LblCity
        ' 
        LblCity.AutoSize = True
        LblCity.Font = New Font("Segoe UI", 11.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblCity.ForeColor = Color.Red
        LblCity.Location = New Point(529, 89)
        LblCity.Name = "LblCity"
        LblCity.Size = New Size(36, 20)
        LblCity.TabIndex = 13
        LblCity.Text = "City"
        ' 
        ' LblState
        ' 
        LblState.AutoSize = True
        LblState.Font = New Font("Segoe UI", 11.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblState.ForeColor = Color.Red
        LblState.Location = New Point(666, 90)
        LblState.Name = "LblState"
        LblState.Size = New Size(45, 20)
        LblState.TabIndex = 14
        LblState.Text = "State"
        ' 
        ' tbState
        ' 
        tbState.BackColor = Color.FromArgb(CByte(255), CByte(255), CByte(192))
        tbState.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbState.Location = New Point(666, 110)
        tbState.Name = "tbState"
        tbState.Size = New Size(65, 26)
        tbState.TabIndex = 15
        ' 
        ' tbNetStatus
        ' 
        tbNetStatus.BackColor = Color.FromArgb(CByte(255), CByte(255), CByte(192))
        tbNetStatus.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbNetStatus.Location = New Point(146, 166)
        tbNetStatus.Name = "tbNetStatus"
        tbNetStatus.Size = New Size(65, 26)
        tbNetStatus.TabIndex = 16
        tbNetStatus.TextAlign = HorizontalAlignment.Center
        ' 
        ' LblNetStatus
        ' 
        LblNetStatus.AutoSize = True
        LblNetStatus.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblNetStatus.ForeColor = Color.Red
        LblNetStatus.Location = New Point(148, 147)
        LblNetStatus.Name = "LblNetStatus"
        LblNetStatus.Size = New Size(66, 15)
        LblNetStatus.TabIndex = 17
        LblNetStatus.Text = "Net Status"
        ' 
        ' LblLink
        ' 
        LblLink.AutoSize = True
        LblLink.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblLink.ForeColor = Color.White
        LblLink.Location = New Point(42, 147)
        LblLink.Name = "LblLink"
        LblLink.Size = New Size(66, 15)
        LblLink.TabIndex = 18
        LblLink.Text = "Linked Call"
        ' 
        ' tbLink
        ' 
        tbLink.BackColor = Color.White
        tbLink.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbLink.Location = New Point(38, 166)
        tbLink.Name = "tbLink"
        tbLink.Size = New Size(90, 26)
        tbLink.TabIndex = 19
        ' 
        ' tbMbrNum
        ' 
        tbMbrNum.BackColor = Color.White
        tbMbrNum.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbMbrNum.Location = New Point(238, 165)
        tbMbrNum.Name = "tbMbrNum"
        tbMbrNum.Size = New Size(65, 26)
        tbMbrNum.TabIndex = 20
        tbMbrNum.TextAlign = HorizontalAlignment.Center
        ' 
        ' LblMbrNum
        ' 
        LblMbrNum.AutoSize = True
        LblMbrNum.BorderStyle = BorderStyle.Fixed3D
        LblMbrNum.FlatStyle = FlatStyle.Popup
        LblMbrNum.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblMbrNum.ForeColor = Color.White
        LblMbrNum.Location = New Point(240, 148)
        LblMbrNum.Name = "LblMbrNum"
        LblMbrNum.Size = New Size(67, 17)
        LblMbrNum.TabIndex = 21
        LblMbrNum.Text = "Member #"
        ' 
        ' tbMbrDate
        ' 
        tbMbrDate.BackColor = Color.White
        tbMbrDate.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbMbrDate.Location = New Point(324, 165)
        tbMbrDate.Name = "tbMbrDate"
        tbMbrDate.Size = New Size(90, 26)
        tbMbrDate.TabIndex = 22
        tbMbrDate.TextAlign = HorizontalAlignment.Center
        ' 
        ' LblMbrDate
        ' 
        LblMbrDate.AutoSize = True
        LblMbrDate.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblMbrDate.ForeColor = Color.White
        LblMbrDate.Location = New Point(329, 148)
        LblMbrDate.Name = "LblMbrDate"
        LblMbrDate.Size = New Size(85, 15)
        LblMbrDate.TabIndex = 23
        LblMbrDate.Text = "Member Date"
        ' 
        ' LblLicense
        ' 
        LblLicense.AutoSize = True
        LblLicense.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblLicense.ForeColor = Color.White
        LblLicense.Location = New Point(431, 147)
        LblLicense.Name = "LblLicense"
        LblLicense.Size = New Size(87, 15)
        LblLicense.TabIndex = 25
        LblLicense.Text = "Licence Status"
        ' 
        ' tbLicStat
        ' 
        tbLicStat.BackColor = Color.White
        tbLicStat.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbLicStat.Location = New Point(432, 165)
        tbLicStat.Name = "tbLicStat"
        tbLicStat.Size = New Size(90, 26)
        tbLicStat.TabIndex = 24
        tbLicStat.TextAlign = HorizontalAlignment.Center
        ' 
        ' LblSK_DMo
        ' 
        LblSK_DMo.AutoSize = True
        LblSK_DMo.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblSK_DMo.ForeColor = Color.White
        LblSK_DMo.Location = New Point(539, 147)
        LblSK_DMo.Name = "LblSK_DMo"
        LblSK_DMo.Size = New Size(62, 15)
        LblSK_DMo.TabIndex = 29
        LblSK_DMo.Text = "SK Month"
        ' 
        ' tbSKMonth
        ' 
        tbSKMonth.BackColor = Color.White
        tbSKMonth.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbSKMonth.Location = New Point(534, 164)
        tbSKMonth.Name = "tbSKMonth"
        tbSKMonth.Size = New Size(90, 26)
        tbSKMonth.TabIndex = 28
        tbSKMonth.TextAlign = HorizontalAlignment.Center
        ' 
        ' LBL
        ' 
        LBL.AutoSize = True
        LBL.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LBL.ForeColor = Color.White
        LBL.Location = New Point(10, 209)
        LBL.Name = "LBL"
        LBL.Size = New Size(73, 15)
        LBL.TabIndex = 31
        LBL.Text = "Last Update"
        ' 
        ' tbLastUpdate
        ' 
        tbLastUpdate.BackColor = Color.White
        tbLastUpdate.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbLastUpdate.Location = New Point(7, 228)
        tbLastUpdate.Name = "tbLastUpdate"
        tbLastUpdate.Size = New Size(90, 26)
        tbLastUpdate.TabIndex = 30
        tbLastUpdate.TextAlign = HorizontalAlignment.Center
        ' 
        ' tbPriorComments
        ' 
        tbPriorComments.Font = New Font("Times New Roman", 12.0F, FontStyle.Regular, GraphicsUnit.Point, CByte(0))
        tbPriorComments.Location = New Point(10, 295)
        tbPriorComments.MinimumSize = New Size(690, 52)
        tbPriorComments.Name = "tbPriorComments"
        tbPriorComments.Size = New Size(775, 52)
        tbPriorComments.TabIndex = 32
        ' 
        ' LblNewCmts
        ' 
        LblNewCmts.AutoSize = True
        LblNewCmts.Font = New Font("Segoe UI", 11.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblNewCmts.ForeColor = Color.Red
        LblNewCmts.Location = New Point(106, 201)
        LblNewCmts.Name = "LblNewCmts"
        LblNewCmts.Size = New Size(114, 20)
        LblNewCmts.TabIndex = 33
        LblNewCmts.Text = "New Comment"
        ' 
        ' tbSKYear
        ' 
        tbSKYear.BackColor = Color.White
        tbSKYear.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbSKYear.Location = New Point(634, 166)
        tbSKYear.Name = "tbSKYear"
        tbSKYear.Size = New Size(90, 26)
        tbSKYear.TabIndex = 34
        tbSKYear.TextAlign = HorizontalAlignment.Center
        ' 
        ' LblSK_Yr
        ' 
        LblSK_Yr.AutoSize = True
        LblSK_Yr.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblSK_Yr.ForeColor = Color.White
        LblSK_Yr.Location = New Point(643, 147)
        LblSK_Yr.Name = "LblSK_Yr"
        LblSK_Yr.Size = New Size(49, 15)
        LblSK_Yr.TabIndex = 35
        LblSK_Yr.Text = "SK Year"
        ' 
        ' tbNewComment
        ' 
        tbNewComment.BackColor = Color.FromArgb(CByte(255), CByte(255), CByte(192))
        tbNewComment.Font = New Font("Times New Roman", 12.0F, FontStyle.Regular, GraphicsUnit.Point, CByte(0))
        tbNewComment.HideSelection = False
        tbNewComment.Location = New Point(102, 222)
        tbNewComment.MinimumSize = New Size(680, 52)
        tbNewComment.Name = "tbNewComment"
        tbNewComment.Size = New Size(680, 52)
        tbNewComment.TabIndex = 36
        ' 
        ' Label7
        ' 
        Label7.AutoSize = True
        Label7.Font = New Font("Times New Roman", 11.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        Label7.ForeColor = Color.White
        Label7.Location = New Point(10, 272)
        Label7.Name = "Label7"
        Label7.Size = New Size(207, 17)
        Label7.TabIndex = 37
        Label7.Text = "Prior Comments (if applicable)"
        ' 
        ' BtnExitToMain
        ' 
        BtnExitToMain.BackColor = Color.Red
        BtnExitToMain.Font = New Font("Times New Roman", 11.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        BtnExitToMain.ForeColor = Color.White
        BtnExitToMain.Location = New Point(559, 382)
        BtnExitToMain.Name = "BtnExitToMain"
        BtnExitToMain.Size = New Size(230, 65)
        BtnExitToMain.TabIndex = 40
        BtnExitToMain.Text = "EXIT TO MAIN MENU (Unsaved Changes will be  Lost)"
        BtnExitToMain.UseVisualStyleBackColor = False
        ' 
        ' BtnSaveEntry
        ' 
        BtnSaveEntry.BackColor = Color.FromArgb(CByte(128), CByte(255), CByte(128))
        BtnSaveEntry.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        BtnSaveEntry.Location = New Point(273, 381)
        BtnSaveEntry.Name = "BtnSaveEntry"
        BtnSaveEntry.Size = New Size(120, 60)
        BtnSaveEntry.TabIndex = 38
        BtnSaveEntry.Text = "Save Entry to Master Sheet"
        BtnSaveEntry.UseVisualStyleBackColor = False
        ' 
        ' btnClear
        ' 
        btnClear.BackColor = Color.FromArgb(CByte(255), CByte(192), CByte(192))
        btnClear.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        btnClear.Location = New Point(415, 382)
        btnClear.Name = "btnClear"
        btnClear.Size = New Size(120, 60)
        btnClear.TabIndex = 39
        btnClear.Text = "Clear All Fields" & vbCrLf
        btnClear.UseVisualStyleBackColor = False
        ' 
        ' tbInfo
        ' 
        tbInfo.BackColor = Color.Black
        tbInfo.BorderStyle = BorderStyle.None
        tbInfo.Font = New Font("Times New Roman", 14.25F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbInfo.ForeColor = Color.OrangeRed
        tbInfo.Location = New Point(232, 61)
        tbInfo.Multiline = True
        tbInfo.Name = "tbInfo"
        tbInfo.Size = New Size(275, 30)
        tbInfo.TabIndex = 41
        tbInfo.Text = "Required fields have red labels"
        tbInfo.TextAlign = HorizontalAlignment.Center
        ' 
        ' LblCmtNote
        ' 
        LblCmtNote.AutoSize = True
        LblCmtNote.Font = New Font("Segoe UI", 9.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblCmtNote.ForeColor = Color.White
        LblCmtNote.Location = New Point(229, 205)
        LblCmtNote.Name = "LblCmtNote"
        LblCmtNote.Size = New Size(160, 15)
        LblCmtNote.TabIndex = 42
        LblCmtNote.Text = "(Description of this change)"
        ' 
        ' PictureBox1
        ' 
        PictureBox1.Location = New Point(11, 352)
        PictureBox1.Name = "PictureBox1"
        PictureBox1.Size = New Size(245, 175)
        PictureBox1.TabIndex = 43
        PictureBox1.TabStop = False
        ' 
        ' tbCallsign
        ' 
        tbCallsign.BackColor = Color.Yellow
        tbCallsign.CausesValidation = False
        tbCallsign.Font = New Font("Times New Roman", 12.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        tbCallsign.HideSelection = False
        tbCallsign.Location = New Point(11, 29)
        tbCallsign.Name = "tbCallsign"
        tbCallsign.Size = New Size(90, 26)
        tbCallsign.TabIndex = 7
        ToolTip1.SetToolTip(tbCallsign, "PRESS ENTER TO CONTINUE.")
        ' 
        ' Button1
        ' 
        Button1.BackColor = Color.Yellow
        Button1.Font = New Font("Times New Roman", 16.0F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        Button1.Location = New Point(415, 467)
        Button1.Name = "Button1"
        Button1.Size = New Size(120, 60)
        Button1.TabIndex = 44
        Button1.Text = "HELP"
        Button1.UseVisualStyleBackColor = False
        ' 
        ' GroupBox1
        ' 
        GroupBox1.BackColor = Color.Transparent
        GroupBox1.CausesValidation = False
        GroupBox1.Controls.Add(LblCallsign)
        GroupBox1.Controls.Add(tbCallsign)
        GroupBox1.Location = New Point(152, 82)
        GroupBox1.Name = "GroupBox1"
        GroupBox1.Size = New Size(110, 65)
        GroupBox1.TabIndex = 45
        GroupBox1.TabStop = False
        GroupBox1.Text = "GroupBox1"
        ' 
        ' LblCallsign
        ' 
        LblCallsign.AutoSize = True
        LblCallsign.BackColor = Color.Red
        LblCallsign.Font = New Font("Times New Roman", 9.75F, FontStyle.Bold, GraphicsUnit.Point, CByte(0))
        LblCallsign.ForeColor = Color.Yellow
        LblCallsign.Location = New Point(18, 11)
        LblCallsign.Name = "LblCallsign"
        LblCallsign.Size = New Size(73, 15)
        LblCallsign.TabIndex = 8
        LblCallsign.Text = "CALL SIGN"
        LblCallsign.TextAlign = ContentAlignment.MiddleCenter
        ' 
        ' NewAddForm
        ' 
        AutoScaleDimensions = New SizeF(7.0F, 15.0F)
        AutoScaleMode = AutoScaleMode.Font
        AutoValidate = AutoValidate.EnableAllowFocusChange
        BackColor = Color.Black
        BackgroundImageLayout = ImageLayout.Stretch
        ClientSize = New Size(800, 541)
        Controls.Add(GroupBox1)
        Controls.Add(Button1)
        Controls.Add(PictureBox1)
        Controls.Add(LblCmtNote)
        Controls.Add(tbInfo)
        Controls.Add(BtnExitToMain)
        Controls.Add(btnClear)
        Controls.Add(BtnSaveEntry)
        Controls.Add(Label7)
        Controls.Add(tbNewComment)
        Controls.Add(LblSK_Yr)
        Controls.Add(tbSKYear)
        Controls.Add(LblNewCmts)
        Controls.Add(tbPriorComments)
        Controls.Add(LBL)
        Controls.Add(tbLastUpdate)
        Controls.Add(LblSK_DMo)
        Controls.Add(tbSKMonth)
        Controls.Add(LblLicense)
        Controls.Add(tbLicStat)
        Controls.Add(LblMbrDate)
        Controls.Add(tbMbrDate)
        Controls.Add(LblMbrNum)
        Controls.Add(tbMbrNum)
        Controls.Add(tbLink)
        Controls.Add(LblLink)
        Controls.Add(LblNetStatus)
        Controls.Add(tbNetStatus)
        Controls.Add(tbState)
        Controls.Add(LblState)
        Controls.Add(LblCity)
        Controls.Add(tbCity)
        Controls.Add(LblLastName)
        Controls.Add(tbLastName)
        Controls.Add(LblFirstName)
        Controls.Add(tbFirstName)
        Controls.Add(LblInfo)
        Controls.Add(LblSuffix)
        Controls.Add(tbSuffix)
        Controls.Add(LblPrefix)
        Controls.Add(tbPrefix)
        Controls.Add(LblAddCaller)
        Me.Font = New Font("Segoe UI", 9.0F, FontStyle.Regular, GraphicsUnit.Point, CByte(0))
        KeyPreview = True
        Me.Name = "NewAddForm"
        Me.Text = "OEN New Additions or Changes"
        CType(PictureBox1, System.ComponentModel.ISupportInitialize).EndInit()
        GroupBox1.ResumeLayout(False)
        GroupBox1.PerformLayout()
        ResumeLayout(False)
        PerformLayout()
    End Sub


    Friend WithEvents LblAddCaller As Label
    Friend WithEvents tbPrefix As TextBox
    Friend WithEvents LblPrefix As Label
    Friend WithEvents LblSuffix As Label
    Friend WithEvents tbSuffix As TextBox
    Friend WithEvents LblInfo As Label
    Friend WithEvents tbFirstName As TextBox
    Friend WithEvents LblFirstName As Label
    Friend WithEvents tbLastName As TextBox
    Friend WithEvents LblLastName As Label
    Friend WithEvents tbCity As TextBox
    Friend WithEvents LblCity As Label
    Friend WithEvents LblState As Label
    Friend WithEvents tbState As TextBox
    Friend WithEvents tbNetStatus As TextBox
    Friend WithEvents LblNetStatus As Label
    Friend WithEvents LblLink As Label
    Friend WithEvents tbLink As TextBox
    Friend WithEvents tbMbrNum As TextBox
    Friend WithEvents LblMbrNum As Label
    Friend WithEvents tbMbrDate As TextBox
    Friend WithEvents LblMbrDate As Label
    Friend WithEvents LblLicense As Label
    Friend WithEvents tbLicStat As TextBox
    Friend WithEvents LblSK_DMo As Label
    Friend WithEvents tbSKMonth As TextBox
    Friend WithEvents LBL As Label
    Friend WithEvents tbLastUpdate As TextBox
    Friend WithEvents tbPriorComments As TextBox
    Friend WithEvents LblNewCmts As Label
    Friend WithEvents tbSKYear As TextBox
    Friend WithEvents LblSK_Yr As Label
    Friend WithEvents tbNewComment As TextBox
    Friend WithEvents Label7 As Label
    Friend WithEvents BtnExitToMain As Button
    Friend WithEvents BtnSaveEntry As Button
    Friend WithEvents btnClear As Button
    Friend WithEvents tbInfo As TextBox
    Friend WithEvents LblCmtNote As Label
    Friend WithEvents PictureBox1 As PictureBox
    Friend WithEvents ToolTip1 As ToolTip
    Friend WithEvents Button1 As Button
    Friend WithEvents GroupBox1 As GroupBox
    Friend WithEvents LblCallsign As Label
    Friend WithEvents tbCallsign As TextBox
End Class
