Imports System.Collections.Generic
Imports System.Linq
Imports System.ServiceProcess
Imports System.Text

NotInheritable Class Program
	Private Sub New()
	End Sub
	''' <summary>
	''' The main entry point for the application.
	''' </summary>
	Friend Shared Sub Main()
		Dim ServicesToRun As ServiceBase()
        ServicesToRun = New ServiceBase() {New WCFWinService()}


		ServiceBase.Run(ServicesToRun)
	End Sub
End Class
