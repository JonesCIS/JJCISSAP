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
Imports CISDLL

<ServiceBehavior(ConcurrencyMode:=ConcurrencyMode.[Single], InstanceContextMode:=InstanceContextMode.[Single])> _
Public Class WCFService
    Implements IWCFService
    Private oCompany As SAPbobsCOM.Company
    Private oPerform As New clsPerform
    Private Shared logfile As TextWriterTraceListener
    Public Sub New()
        Dim bConnected As Boolean, sLogFilePath, sLogFileName, sFullPath, sEventLogTrace, sSkipCompany As String
        Dim B1ServiceLayer, sMsg As String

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

        B1ServiceLayer = System.Configuration.ConfigurationManager.AppSettings("B1ServiceLayer")
        If IsNothing(B1ServiceLayer) Then
            B1ServiceLayer = String.Empty
        End If

        oPerform.sExtKey = System.Configuration.ConfigurationManager.AppSettings("ExternalWebServiceKey")
        If IsNothing(oPerform.sExtKey) Then
            oPerform.sExtKey = String.Empty
        End If

        Try

            Trace.WriteLine("Trace File 1 " & Now.ToString("yyyyMMdd:hh-mm:ss"))

            sEventLogTrace = System.Configuration.ConfigurationManager.AppSettings("EventLogTrace")
            If UCase(sEventLogTrace) = "TRUE" Then
                oPerform.bEventlogTrace = True
            Else
                oPerform.bEventlogTrace = False
            End If

            Trace.WriteLine("Trace File 2 " & Now.ToString("yyyyMMdd:hh-mm:ss"))

            '"DetailTrace"
            sEventLogTrace = System.Configuration.ConfigurationManager.AppSettings("DetailTrace")
            If UCase(sEventLogTrace) = "TRUE" Then
                oPerform.bDetail = True
            Else
                oPerform.bDetail = False
            End If


            Trace.WriteLine("Starting to Connect to B1 " & Now.ToString("yyyyMMdd-hh:mm:ss"))

            If B1ServiceLayer.Trim <> "" Then
                'Connect to service Layer

                bConnected = clsPerform.ConnectToB1ServiceLayer(oPerform, True, sMsg)
                If bConnected = False Then
                    Trace.WriteLine("Error Connecting to Service Layer " & sMsg & " " & Now.ToString("yyyyMMdd:hh-mm:ss"))
                    End
                End If

                Trace.WriteLine("Service Layer Connected " & Now.ToString("yyyyMMdd:hh-mm:ss"))


            Else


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


                bConnected = clsPerform.ConnectToB1(oCompany)


            End If


            If bConnected = True Then

                If B1ServiceLayer.Trim <> "" Then

                Else
                    oPerform.InitConstants(oCompany)
                End If





            Else 'bConnected = False

                Trace.WriteLine("Connection to B1 Failed! " & Now.ToString("yyyyMMdd:hh-mm:ss"))
                Dim ex As New Exception("Connection to B1 Failed! ")
                Throw ex

            End If

            Trace.WriteLine("Constants Initialized " & Now.ToString("yyyyMMdd:hh-mm:ss"))

        Catch ex As Exception
            Trace.WriteLine("Exception " & Now.ToString("yyyyMMdd:hh-mm:ss") & " " & ex.Message & " " & ex.StackTrace)

            Throw ex
        End Try



    End Sub

    Public Function B1Available() As Boolean Implements IWCFService.B1Available

        Try


            If oCompany.Connected = True Then
                Return True
            Else
                Return clsPerform.ConnectToB1(oCompany)

            End If

        Catch ex As Exception
            Return False
        End Try

    End Function


    Public Function Perform(operation As String, data As String, source As String) As String Implements IWCFService.Perform
        Dim w As New JsonTextWriter, s As String, bOK As Boolean


        Try


            s = oPerform.HandleOneCall(operation, data, source, oCompany)
            Return s

        Catch ex As Exception

            s = "Perform - " & ex.Message

            oPerform.EmitErrorBlock(w, s)
            Return w.ToString

        End Try
    End Function
  
End Class
