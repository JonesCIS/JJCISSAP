Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports System.ServiceModel
Imports System.Text
Imports System.IO
Imports System.ComponentModel
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Collections
Imports System.Web.Services
Imports System.Web.Services.Protocols
Imports Jayrock
Imports Jayrock.Json
Imports Jayrock.Json.Conversion
Imports System.Diagnostics
Imports System.Data

<ServiceBehavior(ConcurrencyMode:=ConcurrencyMode.[Single], InstanceContextMode:=InstanceContextMode.[Single])> _
Public Class WCFService
    Implements IWCFService
    Private oCompany As SAPbobsCOM.Company
    Private Shared logfile As TextWriterTraceListener
    Private bEventLogTrace, bDetail As Boolean
    Public Sub New()
        Dim bOK As Boolean, sLogFilePath, sLogFileName, sFullPath, sEventLogTrace, sSkipCompany As String

        sLogFilePath = System.Configuration.ConfigurationManager.AppSettings("logfilepath")
        sLogFileName = "Log_" & Now.ToString("yyyyMMddhhmmss") & ".txt"
        sFullPath = sLogFilePath & sLogFileName

        Try
            sSkipCompany = System.Configuration.ConfigurationManager.AppSettings("SkipCompany")
        Catch ex As Exception
            sSkipCompany = "False"
        End Try


        Try
            logfile = New TextWriterTraceListener(sFullPath)
        Catch ex As Exception
            logfile = New TextWriterTraceListener()
        End Try

        Trace.Listeners.Add(logfile)
        Trace.AutoFlush = True

        Try

            Trace.WriteLine("Trace File 1 " & Now.ToString("yyyyMMdd:hh-mm:ss"))

            sEventLogTrace = System.Configuration.ConfigurationManager.AppSettings("EventLogTrace")
            If UCase(sEventLogTrace) = "TRUE" Then
                bEventLogTrace = True
            Else
                bEventLogTrace = False
            End If

            Trace.WriteLine("Trace File 2 " & Now.ToString("yyyyMMdd:hh-mm:ss"))

            '"DetailTrace"
            sEventLogTrace = System.Configuration.ConfigurationManager.AppSettings("DetailTrace")
            If UCase(sEventLogTrace) = "TRUE" Then
                bDetail = True
            Else
                bDetail = False
            End If


            Trace.WriteLine("Starting to Connect to B1 " & Now.ToString("yyyyMMdd-hh:mm:ss"))

            If sSkipCompany = "True" Then

                Trace.WriteLine("Windows Service Started without B1 Connection! " & Now.ToString("yyyyMMdd:hh-mm:ss"))
                Exit Sub

            Else
                Try
                    oCompany = New SAPbobsCOM.Company
                Catch ex As Exception
                    Trace.WriteLine(ex.Message & Now.ToString("yyyyMMdd-hh:mm:ss"))
                    Throw ex
                End Try

                Trace.WriteLine("Company instantiated " & Now.ToString("yyyyMMdd:hh-mm:ss"))

            End If


            bOK = ConnectToB1(oCompany)

            If bOK = True Then

                Trace.WriteLine("Connection to B1 Succeeded! " & Now.ToString("yyyyMMdd:hh-mm:ss"))


            Else 'bOK = False

                Trace.WriteLine("Connection to B1 Failed! " & Now.ToString("yyyyMMdd:hh-mm:ss"))
                Dim ex As New Exception("Connection to B1 Failed! ")
                Throw ex

            End If


        Catch ex As Exception
            Trace.WriteLine("Exception " & Now.ToString("yyyyMMdd:hh-mm:ss") & " " & ex.Message)

            Throw ex
        End Try



    End Sub
    Public Shared Function ConnectToB1(ByRef oCompanyOut As SAPbobsCOM.Company) As Boolean

        Dim SAPUser, ServerName, LicenseServer, SQLVersion, DBUser, DBPassword, SAPDBName, SAPPassword As String
        Dim sbConnection As New System.Text.StringBuilder, oCompany As SAPbobsCOM.Company

        Try
            oCompany = oCompanyOut

            ServerName = System.Configuration.ConfigurationManager.AppSettings("ServerName")
            LicenseServer = System.Configuration.ConfigurationManager.AppSettings("LicenseServer")
            SQLVersion = System.Configuration.ConfigurationManager.AppSettings("SQLVersion")
            DBPassword = System.Configuration.ConfigurationManager.AppSettings("DBPassword")
            DBUser = System.Configuration.ConfigurationManager.AppSettings("DBUser")
            SAPDBName = System.Configuration.ConfigurationManager.AppSettings("SAPDBName")
            SAPUser = System.Configuration.ConfigurationManager.AppSettings("SAPUser")
            SAPPassword = System.Configuration.ConfigurationManager.AppSettings("SAPPassword")
            Trace.WriteLine("Connecting B1")

            If Not ConnectCompany(ServerName, LicenseServer, SQLVersion, SAPDBName, DBUser, DBPassword, SAPUser, SAPPassword, oCompany) Then
                Return False
            End If

            'CreateSCRLog()



            Trace.WriteLine("B1 Connected")

            oCompanyOut = oCompany

            Return True

        Catch ex As Exception
            Trace.WriteLine(ex.Message)
            Trace.WriteLine("Connection to  B1 failed")

            Throw ex

        End Try


    End Function

    Private Shared Function ConnectCompany(ByVal sServer As String, ByVal LicenseServer As String, ByVal SQLVersion As String, ByVal sDB As String, ByVal sDBUser As String, ByVal sDBPassword As String, ByVal sUser As String, ByVal sPassword As String, ByRef oCompany As SAPbobsCOM.Company) As Boolean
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
                Trace.WriteLine(sErrMsg)
                'MsgBox(sErrMsg)
                'WriteLogError(sErrMsg)

                Dim ex As New Exception(sErrMsg)
                Throw ex

                Return False

            Else
                Return True
            End If

        Catch ex As Exception
            Trace.WriteLine(ex.Message)
            Throw ex
            Return False ' something went wrong with connecting to sap
        End Try



    End Function

    Public Function Perform(operation As String, data As String, source As String) As String Implements IWCFService.Perform
        Dim w As New JsonTextWriter, s As String


        Try

            s = "Try"
            Return s

        Catch ex As Exception


            Throw ex

        End Try
    End Function


    Public Function B1Available() As Boolean Implements IWCFService.B1Available


    End Function
  
End Class
