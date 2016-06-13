Imports System.Configuration
Public Class Form1
    Private Function ConnectCompany(ByVal sServer As String, ByVal LicenseServer As String, ByVal SQLVersion As String, ByVal sDB As String, ByVal sDBUser As String, ByVal sDBPassword As String, ByVal sUser As String, ByVal sPassword As String, ByRef oCompany As SAPbobsCOM.Company) As Boolean
        Dim lRetCode As Long, lErrCode As Long, sErrMsg As String, bReturn As Boolean

        Try

            oCompany.Server = Trim$(sServer)
            If LicenseServer.Trim <> "" Then
                oCompany.LicenseServer = Trim$(LicenseServer)
            End If

            Select Case SQLVersion
                Case "2005"
                    oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2005
                Case "2008"
                    oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2008
                Case "2012"
                    oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2012
                Case "HANADB"
                    oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_HANADB
            End Select
            oCompany.CompanyDB = Trim$(sDB)
            oCompany.DbUserName = sDBUser
            oCompany.DbPassword = sDBPassword
            oCompany.UserName = Trim$(sUser)
            oCompany.Password = Trim$(sPassword)
            oCompany.language = SAPbobsCOM.BoSuppLangs.ln_English
            oCompany.UseTrusted = False

            lRetCode = oCompany.Connect


            If lRetCode <> 0 Then
                oCompany.GetLastError(lErrCode, sErrMsg)
                'Trace.WriteLine(sErrMsg)
                'MsgBox(sErrMsg)
                'WriteLogError(sErrMsg)

                Dim ex As New Exception(sErrMsg)
                Throw ex

                Return False

            Else
                Return True
            End If

        Catch ex As Exception
            'Trace.WriteLine(ex.Message)
            Throw ex
            Return False ' something went wrong with connecting to sap
        End Try



    End Function
    Private Function ConnectToB1() As Boolean

        Dim SAPUser, ServerName, LicenseServer, SQLVersion, DBUser, DBPassword, SAPDBName, SAPPassword As String
        Dim sbConnection As New System.Text.StringBuilder, oCompany As SAPbobsCOM.Company

        Try
            oCompany = New SAPbobsCOM.Company

            ServerName = Server.Text
            LicenseServer = License.Text
            DBUser = txtDBUser.Text
            DBPassword = txtDBPassword.Text
            SAPDBName = DBName.Text
            SAPUser = txtSAPUser.Text
            SAPPassword = txtSAPPassword.Text
            SQLVersion = txtSQLVersion.Text

            'ServerName = System.Configuration.ConfigurationManager.AppSettings("ServerName")
            'LicenseServer = System.Configuration.ConfigurationManager.AppSettings("LicenseServer")
            'SQLVersion = System.Configuration.ConfigurationManager.AppSettings("SQLVersion")
            'DBUser = System.Configuration.ConfigurationManager.AppSettings("DBUser")
            'DBPassword = System.Configuration.ConfigurationManager.AppSettings("DBPassword")
            'SAPDBName = System.Configuration.ConfigurationManager.AppSettings("SAPDBName")
            'SAPUser = System.Configuration.ConfigurationManager.AppSettings("SAPUser")
            'SAPPassword = System.Configuration.ConfigurationManager.AppSettings("SAPPassword")
            'Trace.WriteLine("Connecting B1")

            If Not ConnectCompany(ServerName, LicenseServer, SQLVersion, SAPDBName, DBUser, DBPassword, SAPUser, SAPPassword, oCompany) Then
                MsgBox("Not Connected!")
                Return False
            Else
                MsgBox("Connected!")
                Return True
            End If

            'CreateSCRLog()



            'Trace.WriteLine("B1 Connected")

            'oCompanyOut = oCompany

            Return True

        Catch ex As Exception
            'Trace.WriteLine(ex.Message)
            'Trace.WriteLine("Connection to  B1 failed")
            MsgBox(ex.Message)
            'Throw ex

        End Try


    End Function

    Private Sub Form1_Load(sender As System.Object, e As System.EventArgs) Handles MyBase.Load

    End Sub

    Private Sub Label1_Click(sender As System.Object, e As System.EventArgs) Handles Label1.Click

    End Sub

    Private Sub Label3_Click(sender As System.Object, e As System.EventArgs) Handles Label3.Click

    End Sub

    Private Sub Button1_Click(sender As System.Object, e As System.EventArgs) Handles Button1.Click
        ConnectToB1()
    End Sub
End Class
