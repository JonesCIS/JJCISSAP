Option Strict Off
Option Explicit On

Module CISConnectorMain

    Public Sub main()
        Dim oOrd As clsORD


        oOrd = New clsORD


        System.Windows.Forms.Application.Run()

    End Sub
    Public Sub CloseApp()
        System.Windows.Forms.Application.Exit()
    End Sub

End Module
