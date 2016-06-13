<Global.Microsoft.VisualBasic.CompilerServices.DesignerGenerated()> _
Partial Class Form1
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
        Me.Label1 = New System.Windows.Forms.Label()
        Me.Server = New System.Windows.Forms.TextBox()
        Me.License = New System.Windows.Forms.TextBox()
        Me.Label2 = New System.Windows.Forms.Label()
        Me.txtDBUser = New System.Windows.Forms.TextBox()
        Me.Label3 = New System.Windows.Forms.Label()
        Me.txtDBPassword = New System.Windows.Forms.TextBox()
        Me.Label4 = New System.Windows.Forms.Label()
        Me.DBName = New System.Windows.Forms.TextBox()
        Me.Label5 = New System.Windows.Forms.Label()
        Me.txtSAPUser = New System.Windows.Forms.TextBox()
        Me.Label6 = New System.Windows.Forms.Label()
        Me.txtSAPPassword = New System.Windows.Forms.TextBox()
        Me.Label7 = New System.Windows.Forms.Label()
        Me.txtSQLVersion = New System.Windows.Forms.TextBox()
        Me.Label8 = New System.Windows.Forms.Label()
        Me.Button1 = New System.Windows.Forms.Button()
        Me.SuspendLayout()
        '
        'Label1
        '
        Me.Label1.AutoSize = True
        Me.Label1.Location = New System.Drawing.Point(66, 29)
        Me.Label1.Name = "Label1"
        Me.Label1.Size = New System.Drawing.Size(38, 13)
        Me.Label1.TabIndex = 0
        Me.Label1.Text = "Server"
        '
        'Server
        '
        Me.Server.Location = New System.Drawing.Point(200, 29)
        Me.Server.Name = "Server"
        Me.Server.Size = New System.Drawing.Size(229, 20)
        Me.Server.TabIndex = 1
        Me.Server.Text = "192.1.1.43:30015"
        '
        'License
        '
        Me.License.Location = New System.Drawing.Point(200, 61)
        Me.License.Name = "License"
        Me.License.Size = New System.Drawing.Size(229, 20)
        Me.License.TabIndex = 3
        Me.License.Text = "192.1.1.58:40000"
        '
        'Label2
        '
        Me.Label2.AutoSize = True
        Me.Label2.Location = New System.Drawing.Point(66, 61)
        Me.Label2.Name = "Label2"
        Me.Label2.Size = New System.Drawing.Size(44, 13)
        Me.Label2.TabIndex = 2
        Me.Label2.Text = "License"
        '
        'txtDBUser
        '
        Me.txtDBUser.Location = New System.Drawing.Point(200, 93)
        Me.txtDBUser.Name = "txtDBUser"
        Me.txtDBUser.Size = New System.Drawing.Size(229, 20)
        Me.txtDBUser.TabIndex = 5
        Me.txtDBUser.Text = "CISCONNECT"
        '
        'Label3
        '
        Me.Label3.AutoSize = True
        Me.Label3.Location = New System.Drawing.Point(66, 93)
        Me.Label3.Name = "Label3"
        Me.Label3.Size = New System.Drawing.Size(47, 13)
        Me.Label3.TabIndex = 4
        Me.Label3.Tag = ""
        Me.Label3.Text = "DB User" & Global.Microsoft.VisualBasic.ChrW(13) & Global.Microsoft.VisualBasic.ChrW(10)
        '
        'txtDBPassword
        '
        Me.txtDBPassword.Location = New System.Drawing.Point(200, 126)
        Me.txtDBPassword.Name = "txtDBPassword"
        Me.txtDBPassword.Size = New System.Drawing.Size(229, 20)
        Me.txtDBPassword.TabIndex = 7
        Me.txtDBPassword.Text = "C1SS3Dc0nnect1"
        '
        'Label4
        '
        Me.Label4.AutoSize = True
        Me.Label4.Location = New System.Drawing.Point(66, 126)
        Me.Label4.Name = "Label4"
        Me.Label4.Size = New System.Drawing.Size(71, 13)
        Me.Label4.TabIndex = 6
        Me.Label4.Text = "DB Password"
        '
        'DBName
        '
        Me.DBName.Location = New System.Drawing.Point(200, 162)
        Me.DBName.Name = "DBName"
        Me.DBName.Size = New System.Drawing.Size(229, 20)
        Me.DBName.TabIndex = 9
        Me.DBName.Text = "SEDIESEL_COA"
        '
        'Label5
        '
        Me.Label5.AutoSize = True
        Me.Label5.Location = New System.Drawing.Point(66, 162)
        Me.Label5.Name = "Label5"
        Me.Label5.Size = New System.Drawing.Size(53, 13)
        Me.Label5.TabIndex = 8
        Me.Label5.Text = "DB Name"
        '
        'txtSAPUser
        '
        Me.txtSAPUser.Location = New System.Drawing.Point(200, 194)
        Me.txtSAPUser.Name = "txtSAPUser"
        Me.txtSAPUser.Size = New System.Drawing.Size(229, 20)
        Me.txtSAPUser.TabIndex = 11
        Me.txtSAPUser.Text = "manager"
        '
        'Label6
        '
        Me.Label6.AutoSize = True
        Me.Label6.Location = New System.Drawing.Point(66, 194)
        Me.Label6.Name = "Label6"
        Me.Label6.Size = New System.Drawing.Size(53, 13)
        Me.Label6.TabIndex = 10
        Me.Label6.Text = "SAP User"
        '
        'txtSAPPassword
        '
        Me.txtSAPPassword.Location = New System.Drawing.Point(200, 220)
        Me.txtSAPPassword.Name = "txtSAPPassword"
        Me.txtSAPPassword.Size = New System.Drawing.Size(229, 20)
        Me.txtSAPPassword.TabIndex = 13
        Me.txtSAPPassword.Text = "SED1ese1!"
        '
        'Label7
        '
        Me.Label7.AutoSize = True
        Me.Label7.Location = New System.Drawing.Point(66, 220)
        Me.Label7.Name = "Label7"
        Me.Label7.Size = New System.Drawing.Size(77, 13)
        Me.Label7.TabIndex = 12
        Me.Label7.Text = "SAP Password"
        '
        'txtSQLVersion
        '
        Me.txtSQLVersion.Location = New System.Drawing.Point(200, 259)
        Me.txtSQLVersion.Name = "txtSQLVersion"
        Me.txtSQLVersion.Size = New System.Drawing.Size(229, 20)
        Me.txtSQLVersion.TabIndex = 15
        Me.txtSQLVersion.Text = "HANADB"
        '
        'Label8
        '
        Me.Label8.AutoSize = True
        Me.Label8.Location = New System.Drawing.Point(66, 259)
        Me.Label8.Name = "Label8"
        Me.Label8.Size = New System.Drawing.Size(66, 13)
        Me.Label8.TabIndex = 14
        Me.Label8.Text = "SQL Version"
        '
        'Button1
        '
        Me.Button1.Location = New System.Drawing.Point(200, 345)
        Me.Button1.Name = "Button1"
        Me.Button1.Size = New System.Drawing.Size(75, 23)
        Me.Button1.TabIndex = 16
        Me.Button1.Text = "Connect"
        Me.Button1.UseVisualStyleBackColor = True
        '
        'Form1
        '
        Me.AutoScaleDimensions = New System.Drawing.SizeF(6.0!, 13.0!)
        Me.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font
        Me.ClientSize = New System.Drawing.Size(458, 470)
        Me.Controls.Add(Me.Button1)
        Me.Controls.Add(Me.txtSQLVersion)
        Me.Controls.Add(Me.Label8)
        Me.Controls.Add(Me.txtSAPPassword)
        Me.Controls.Add(Me.Label7)
        Me.Controls.Add(Me.txtSAPUser)
        Me.Controls.Add(Me.Label6)
        Me.Controls.Add(Me.DBName)
        Me.Controls.Add(Me.Label5)
        Me.Controls.Add(Me.txtDBPassword)
        Me.Controls.Add(Me.Label4)
        Me.Controls.Add(Me.txtDBUser)
        Me.Controls.Add(Me.Label3)
        Me.Controls.Add(Me.License)
        Me.Controls.Add(Me.Label2)
        Me.Controls.Add(Me.Server)
        Me.Controls.Add(Me.Label1)
        Me.Name = "Form1"
        Me.Text = "Test B1 Connection"
        Me.ResumeLayout(False)
        Me.PerformLayout()

    End Sub
    Friend WithEvents Label1 As System.Windows.Forms.Label
    Friend WithEvents Server As System.Windows.Forms.TextBox
    Friend WithEvents License As System.Windows.Forms.TextBox
    Friend WithEvents Label2 As System.Windows.Forms.Label
    Friend WithEvents txtDBUser As System.Windows.Forms.TextBox
    Friend WithEvents Label3 As System.Windows.Forms.Label
    Friend WithEvents txtDBPassword As System.Windows.Forms.TextBox
    Friend WithEvents Label4 As System.Windows.Forms.Label
    Friend WithEvents DBName As System.Windows.Forms.TextBox
    Friend WithEvents Label5 As System.Windows.Forms.Label
    Friend WithEvents txtSAPUser As System.Windows.Forms.TextBox
    Friend WithEvents Label6 As System.Windows.Forms.Label
    Friend WithEvents txtSAPPassword As System.Windows.Forms.TextBox
    Friend WithEvents Label7 As System.Windows.Forms.Label
    Friend WithEvents txtSQLVersion As System.Windows.Forms.TextBox
    Friend WithEvents Label8 As System.Windows.Forms.Label
    Friend WithEvents Button1 As System.Windows.Forms.Button

End Class
