Option Strict Off
Option Explicit On 

Imports System
Imports System.Runtime.InteropServices
'Test command line
'"c:\TestInstaller|C:\Program Files\SAP\SAP Business One\AddOnInstallAPII_x64.dll"


Public Class clsInstaller
    ' Declaring the functions inside "AddOnInstallAPII_x64.dll"

    Declare Function EndInstall Lib "AddOnInstallAPI_x64.dll" () As Int32
    'SetAddOnFolder - Use it if you want to change the installation folder.
    Declare Function SetAddOnFolder Lib "AddOnInstallAPI_x64.dll" (ByVal srrPath As String) As Int32
    'RestartNeeded - Use it if your installation requires a restart, it will cause
    'the SBO application to close itself after the installation is complete.
    Declare Function RestartNeeded Lib "AddOnInstallAPI_x64.dll" () As Int32
    Declare Function EndUninstall Lib "AddOnInstallAPI_x64.dll" (ByVal strPath As String, ByVal isSucceed As Boolean) As Int32


    Private strDll As String ' The path of "AddOnInstallAPI.dll"
    Private strDest As String ' Installation target path
    Private strAppPath As String 'Application startup path
    Private strExecutableName As String 'This executable
    Private bFileCreated As Boolean ' True if the file was created
    Private WithEvents FileWatcher As New System.IO.FileSystemWatcher
    Private sAddonName As String
    Private sThisExeName As String '= "_EPAddonInstaller"
    Private sAddonExeName As String '= "_EnhPkgVB_main.exe"
    Private sAddonTmpName As String
    Private sAddonExePath As String
    Private sAddonTmpPath As String '= sAddonName + ".tmp"
    Private lExeCount As Long

    Public Sub Install()


        GetFilePaths()

        'MessageBox.Show(strDest, "strdest")

        'Environment.CurrentDirectory = strDll ' So Dll function calls will work

        If Not (IO.Directory.Exists(strDest)) Then
            Try
                IO.Directory.CreateDirectory(strDest) ' Create installation folder
            Catch ex As Exception
                MsgBox("Check file permisions to create: " & strDest)
                Throw ex
            End Try

        End If

        FileWatcher.Path = strDest
        FileWatcher.EnableRaisingEvents = True
        FileWatcher.NotifyFilter = IO.NotifyFilters.FileName
        FileWatcher.Filter = sAddonExeName
        AddHandler FileWatcher.Renamed, AddressOf FileWatcher_Renamed

        bFileCreated = False
        'CopyAddonFiles()
        ExtractFiles(strDest) ' Extract add-on to installation folder

        While bFileCreated = False
            Application.DoEvents()
            'Don't continue running until the file is copied...
        End While

        EndInstall() ' Inform SBO the installation ended
        'MessageBox.Show("Finished Installing", "Installation ended", MessageBoxButtons.OK, MessageBoxIcon.Information)
        Windows.Forms.Application.Exit() ' Exit the installer
    End Sub
    Private Sub UninstallAddOn()
        Dim dir As System.IO.Directory, aFileList() As String, sFile As String, oFile As String
        'aFileList = dir.GetFiles(strAppPath)
        'For Each sFile In aFileList
        '    MessageBox.Show(sFile)

        '    Try
        '        IO.File.Delete(sFile)
        '    Catch ex As Exception
        '        If Trim$(Application.ExecutablePath) = Trim$(sFile) Then
        '            'Just skip it - this same file - it will be locked
        '            Exit Try
        '        Else
        '            MessageBox.Show(ex.Message)
        '        End If

        '    End Try

        'Next


        EndInstall() ' Inform SBO the installation ended

    End Sub
    Private Sub CopyAddonFiles()
        'Loop through all the files in the directory and copy them
        'except for this file and the ard file
        Dim dir As System.IO.Directory, aFileList() As String, sFile As String, oFile As String

        lExeCount = 0
        aFileList = dir.GetFiles(strAppPath)
        For Each sFile In aFileList
            'MessageBox.Show(sFile)

            CopyOneFile(sFile)
        Next

        If lExeCount <> 1 Then
            MessageBox.Show("Multiple exe's - Add-on install failure!")
            End

        End If

        Try
            ' Change file extension to exe
            If IO.File.Exists(sAddonExePath) Then
                'bFileCreated = True
                'Exit Sub.
                IO.File.Delete(sAddonExePath)
            End If
            'Rename the EXEs here
            IO.File.Move(sAddonTmpPath, sAddonExePath)
        Catch ex As Exception
            MessageBox.Show(ex.Message.ToString, " Add-on install failure!")
            End
        End Try


    End Sub
    Private Sub GetFilePaths()

        ' The command line parameters, seperated by '|' will be broken to this array
        Dim strCmdLineElements(2) As String
        Dim delimStr As String = "|"
        Dim delimiter As Char() = delimStr.ToCharArray()
        Dim strCmdLine As String ' The whole command line
        Dim NumOfParams As Integer 'The number of parameters in the command line (should be 2)
        Dim ret As Int32
        Dim sFname, PathArray() As String


        strAppPath = Application.StartupPath()
        'MessageBox.Show(strAppPath, "Path")
        'End
        strExecutableName = Mid$(Application.ExecutablePath, Len(strAppPath) + 2)

        'strAppPath = "S:\AddOns\\_EnhPkg" 
        'strExecutableName = "_EPAddonInstaller.exe" 


        NumOfParams = Environment.GetCommandLineArgs.Length
        strCmdLine = Environment.GetCommandLineArgs.GetValue(1)
        If Trim$(strCmdLine) = Trim$("Uninstall") Then
            'this is an uninstallation - put uninstall code here
            'Dim sr As New System.IO.StreamWriter("install.txt", False)
            'sr.WriteLine(Environment.CurrentDirectory)
            'Environment.CurrentDirectory = "C:\Program Files\SAP\SAP Business One\"
            'sr.WriteLine("Begin")
            'UninstallAddOn()
            ret = EndUninstall("", True)
            'sr.WriteLine("End")
            'sr.Close()
            Windows.Forms.Application.Exit()
            End
        ElseIf NumOfParams = 2 Then
            strCmdLine = Environment.GetCommandLineArgs.GetValue(1)

            strCmdLineElements = strCmdLine.Split(delimiter)

            ' Get Install destination Folder
            strDest = strCmdLineElements.GetValue(0)


            ' Get the "AddOnInstallAPI.dll" path
            strDll = Trim$(strCmdLineElements.GetValue(1))

            PathArray = strDll.Split("\")
            sFname = PathArray(PathArray.Length - 1).Trim

            strDll = strDll.Remove((strDll.Length - sFname.Length), sFname.Length) ' Only the path is needed



        Else
            MessageBox.Show("This installer must be run from Sap Business One", _
                            "Incorrect installation", MessageBoxButtons.OK, MessageBoxIcon.Exclamation)
            End

        End If

    End Sub
    Private Sub ExtractFiles(ByVal path As String)
        Dim sInteropUI As String = "Interop.SAPbouiCOM.dll"
        Dim sInteropDI As String = "Interop.SAPbobsCOM.dll"

        WriteOutFile(path, sInteropUI, sInteropUI)
        WriteOutFile(path, sInteropDI, sInteropDI)
        WriteOutFile(path, sAddonExeName, sAddonTmpName)
        WriteOutFile(path, "CISDLL.dll", "CISDLL.dll")
        WriteOutFile(path, "CartonID.srf", "CartonID.srf")
        WriteOutFile(path, "PrintCustConf.srf", "PrintCustConf.srf")
        WriteOutFile(path, "Menus.xml", "Menus.xml")
        WriteOutFile(path, "License.xml", "License.xml")
        WriteOutFile(path, "LicenseText.txt", "LicenseText.txt")
        WriteOutFile(path, "SmartPart.srf", "SmartPart.srf")

        'WriteOutFile(path, "Menus.xml", "Menus.xml")
        'WriteOutFile(path, "CISAddon.exe.config", "CISAddon.exe.config")

        ' Change file extension to exe
        If IO.File.Exists(path & "\" + sAddonExeName) Then
            'bFileCreated = True
            'Exit Sub
            IO.File.Delete(path & "\" + sAddonExeName)
        End If
        'This will trigger FileWatcher_Renamed
        IO.File.Move(path & "\" + sAddonTmpName, path & "\" + sAddonExeName)

        'IO.File.Move(path & "\HelloWorld.tmp", path & "\HelloWorld.exe")
        'sExePath = path & "\" + sAddonExeName
        'MessageBox.Show(sExePath)

    End Sub
    Private Sub WriteOutFile(ByVal path As String, ByVal sInName As String, ByVal sOutName As String)
        Dim sMRS As String, sExePath As String
        Dim strmInput As System.IO.Stream
        Dim ThisAssembly As System.Reflection.Assembly
        Dim strmOutput As IO.FileStream
        Dim buffer() As Byte

        'what if it is already there
        'If IO.File.Exists(path & "\" + sOutName) Then
        '    'IO.File.Delete(path & "\" + sOutName)
        '    Exit Sub ' Just leave it
        'End If

        'get the resource stream
        ThisAssembly = System.Reflection.Assembly.GetExecutingAssembly()
        sMRS = sThisExeName + "." + sInName
        strmInput = ThisAssembly.GetManifestResourceStream(sMRS)

        'ThisAssembly.

        strmOutput = IO.File.Create(path & "\" + sOutName)
        ReDim buffer(strmInput.Length)

        strmInput.Read(buffer, 0, strmInput.Length)
        strmOutput.Write(buffer, 0, strmInput.Length)
        strmOutput.Close()


    End Sub
    Private Sub CopyOneFile(ByVal sInName As String)
        Dim sMRS As String, sExepath As String
        Dim strmInput As IO.FileStream
        Dim strmOutput As IO.FileStream
        Dim ThisAssembly As System.Reflection.Assembly
        Dim buffer() As Byte, outpath As String, sFileName As String
        Dim oFileInfo = New System.IO.FileInfo(sInName), sFileNameTmp, iLoc%


        'inpath = strAppPath + "\" + sInName
        sFileName = oFileInfo.Name()
        If UCase$(Right$(sFileName, 4)) = UCase$(".ard") Then
            'skip the .ard file
            Exit Sub
        ElseIf Trim$(sFileName) = strExecutableName Then
            'this installer file - just copy it 
            outpath = strDest + "\" + sFileName
        ElseIf UCase$(Right$(sFileName, 4)) = UCase$(".exe") Then
            'output the exe as .tmp
            iLoc = InStr(sFileName, ".exe", CompareMethod.Text)
            sFileNameTmp = Left$(sFileName, iLoc - 1) + ".tmp"
            outpath = strDest + "\" + sFileNameTmp
            sAddonTmpPath = outpath
            sAddonExePath = strDest + "\" + sFileName
            lExeCount = lExeCount + 1
        Else
            'just copy it if not an exe
            outpath = strDest + "\" + sFileName
        End If

        Try
            IO.File.Copy(sInName, outpath, True)

        Catch ex As Exception
            MessageBox.Show(ex.Message.ToString, " Add-on install failure!")
            End
        Finally
            'oFileInfo.Close()


        End Try



    End Sub
    Public Sub New(ByVal s1 As String, ByVal s2 As String)

        sAddonName = s1
        sAddonTmpName = sAddonName + ".tmp"
        sAddonExeName = sAddonName + ".exe"
        sThisExeName = s2 '+ ".exe"

    End Sub
    ' This event happens when the addon exe file is renamed to exe extention
    Private Sub FileWatcher_Renamed(ByVal sender As Object, ByVal e As System.IO.RenamedEventArgs) Handles FileWatcher.Renamed
        bFileCreated = True
        FileWatcher.EnableRaisingEvents = False
    End Sub

End Class
