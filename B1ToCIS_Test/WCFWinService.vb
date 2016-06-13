Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.Data
Imports System.Diagnostics
Imports System.Linq
Imports System.ServiceProcess
Imports System.Text
Imports System.ServiceModel

Public Partial Class WCFWinService
	Inherits ServiceBase
	Public serviceHost As ServiceHost = Nothing
    'Private Shared logfile As New TextWriterTraceListener("C:\Users\Mel\Documents\2013\CIS\CIS_VB\B1ToCIS_WCF\LogFile.txt")
	'please note that this log file will be created in the system32 os SysWoW64 directory of windows. You can change the path.
	Public Sub New()
		InitializeComponent()
	End Sub

	Protected Overrides Sub OnStart(args As String())



		If serviceHost IsNot Nothing Then
			serviceHost.Close()
		End If

        'Trace.Listeners.Add(logfile)
        'Trace.AutoFlush = True
        'Trace.WriteLine("Started WCF Service")

		serviceHost = New ServiceHost(GetType(WCFService))

		Trace.WriteLine("Flow control limit = " & serviceHost.ManualFlowControlLimit)

		' Open the ServiceHostBase to create listeners and start 
		' listening for messages.
		serviceHost.Open()
	End Sub

	Protected Overrides Sub OnStop()
		Try
			' TODO: Add code here to perform any tear-down necessary to stop your service.
			If serviceHost IsNot Nothing Then
				serviceHost.Close()
				serviceHost = Nothing
			End If
		Catch service_stop_error As Exception
			Trace.WriteLine(service_stop_error.Message)
		End Try
	End Sub
End Class
