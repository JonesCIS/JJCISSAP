Option Strict Off
Option Explicit On 

Imports System
Imports System.Runtime.InteropServices
Module modInstall
    Public Sub Main()
        Dim oInstaller As New clsInstaller("CISAddon", "CISAddonInstall")

        oInstaller.Install()

    End Sub

End Module
