Imports System.Collections
Imports System.Collections.Generic
Imports System.ComponentModel
Imports System.Configuration.Install
Imports System.Linq
Imports System.ServiceProcess


<RunInstaller(True)> _
Public Partial Class WCFWinServiceInstaller
	Inherits System.Configuration.Install.Installer
	Private process As ServiceProcessInstaller
	Private service As ServiceInstaller

	Public Sub New()
        InitializeComponent()

        process = New ServiceProcessInstaller()
		process.Account = ServiceAccount.LocalSystem
		service = New ServiceInstaller()
        service.ServiceName = Util.ServiceName
        service.Description = "WCF Service for SAP B1 web service calls"
		service.StartType = ServiceStartMode.Automatic
		Installers.Add(process)
		Installers.Add(service)
	End Sub
End Class
