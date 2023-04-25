Imports System.Management

Public Class clsFileDialog

    Private sFilter As String
    Private sInitialDir As String
    Private sCurrentPath As String
    Public OpenFileName As String
    Private oUtils As Object

    Public Sub New(ByVal sFilter_ As String, ByVal sInitialDir_ As String, ByVal sCurrentPath_ As String, oUtils_In As Object)
        sFilter = sFilter_
        sInitialDir = sInitialDir_
        sCurrentPath = sCurrentPath_
        oUtils = oUtils_In

    End Sub

    Public Sub ShowFolderBrowser()

        Dim MyProcs() As System.Diagnostics.Process, bFirst As Boolean, MyProcs2() As System.Diagnostics.Process
        Dim OneProc As System.Diagnostics.Process
        Dim UserName = Environment.UserName, aStr() As String, sFileName, strOriginalTitle As String, i, j As Integer
        Dim sDir As String, sProcess As String, IntPtr As System.IntPtr, iThisProcid As Integer


        Dim OpenFile As New OpenFileDialog
        Dim ThisProcess As System.Diagnostics.Process, s As String

        oUtils.OpenFileName = ""
        ThisProcess = System.Diagnostics.Process.GetCurrentProcess
        iThisProcid = ThisProcess.Id

        strOriginalTitle = oUtils.oApplication.Desktop.Title
        s = "SBO under " & oUtils.oApplication.Company.UserName & " " + iThisProcid.ToString
        oUtils.oApplication.Desktop.Title = s


        Try
            OpenFile.Multiselect = False
            sFileName = ""
            'OpenFile.InitialDirectory = "H:\SAP-Import\AP-I"
            If sCurrentPath <> "" Then
                aStr = sCurrentPath.Split("/")
                sFileName = aStr(aStr.Length - 1)
                sDir = ""
                For i = 0 To aStr.Length - 1
                    sDir = sDir + aStr(i) + "\"
                Next
                OpenFile.InitialDirectory = sDir
                OpenFile.FileName = sFileName
            Else
                OpenFile.InitialDirectory = sInitialDir
            End If

            OpenFile.Filter = sFilter
            Dim filterindex As Integer = 0
            Try
                filterindex = 0
            Catch ex As Exception
            End Try

            OpenFile.FilterIndex = filterindex

            OpenFile.RestoreDirectory = True

            'Get an array of processes
            ''j = 0
            MyProcs = System.Diagnostics.Process.GetProcessesByName("SAP Business One")


            For i = 0 To UBound(MyProcs)
                If MyProcs(i).MainWindowTitle = oUtils.oApplication.Desktop.Title Then
                    GoTo NEXT_STEP
                End If

            Next

            oUtils.oApplication.Desktop.Title = strOriginalTitle

            oUtils.oApplication.SetStatusBarMessage("Unable to determine SAP Client Process ID!", SAPbouiCOM.BoMessageTime.bmt_Short, True)
            OpenFileName = ""
            OpenFile.Dispose()
            GC.Collect()
            Exit Sub

NEXT_STEP:
            oUtils.oApplication.Desktop.Title = strOriginalTitle
            'If MyProcs.Length = 1 Then

            'Run the file dialog using the current B1 client as parent
            Dim MyWindow As New WindowWrapper(MyProcs(i).MainWindowHandle)
            Dim ret As DialogResult = OpenFile.ShowDialog(MyWindow)

            If ret = DialogResult.OK Then
                OpenFileName = OpenFile.FileName
                OpenFile.Dispose()
            Else
                System.Windows.Forms.Application.ExitThread()
            End If

        Catch ex As Exception
            oUtils.oApplication.StatusBar.SetText(ex.Message)
            OpenFileName = ""
        Finally
            OpenFile.Dispose()
            GC.Collect()
        End Try

    End Sub
    Public Function GetMainWindowHandle(ByVal sCompanyName As String, ByVal UserName As String) As System.IntPtr
        Dim MyProcs(), OneProc As System.Diagnostics.Process
        Dim i, iStart As Integer
        Dim sWindowTitle, sTitleCompany As String

        'Get an array of processes
        MyProcs = System.Diagnostics.Process.GetProcessesByName("SAP Business One")
        For i = 0 To UBound(MyProcs)
            'Find the first one for this user
            If GetProcessUserName(MyProcs(i)) = UserName Then
                OneProc = MyProcs(i)
                sWindowTitle = OneProc.MainWindowTitle
                iStart = sWindowTitle.Length - sCompanyName.Length
                sTitleCompany = sWindowTitle.Substring(iStart, sCompanyName.Length)
                If sTitleCompany = sCompanyName Then
                    Return OneProc.MainWindowHandle
                End If
            End If
        Next
        Return -1

    End Function

    Public Function GetProcessUserName(ByVal Process As Process) As String
        Dim sq As New ObjectQuery("Select * from Win32_Process Where ProcessID = '" & Process.Id & "'")
        Dim searcher As New ManagementObjectSearcher(sq)


        If searcher.Get.Count = 0 Then Return Nothing

        For Each oReturn As ManagementObject In searcher.Get
            Dim o As String() = New String(1) {}

            'Invoke the method and populate the o var with the user name and domain                         
            oReturn.InvokeMethod("GetOwner", DirectCast(o, Object()))

            Return o(0)
        Next
    End Function


End Class
