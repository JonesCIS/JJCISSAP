Imports System.Data.OleDb
Imports System.Management
Imports Jayrock
Imports Jayrock.Json
Imports Jayrock.Json.Conversion

Public Class clsFileImport

#Region "Declarations"
    Dim objForm As SAPbouiCOM.Form
    Dim OpenFile As String
    Dim objStatic As SAPbouiCOM.StaticText
    Dim LastFileName, StringName, strSQL As String
    Dim oRecSet As SAPbobsCOM.Recordset
    Public oCompany As SAPbobsCOM.Company
    Public oApplication As SAPbouiCOM.Application
    Private oUtils As Object
    Public sTestCompany As String = "SBOTESTUS"
    Public sBomDfltPrcLst As String


#End Region

    Public Sub New(oCompany_In As SAPbobsCOM.Company, oApplication_In As SAPbouiCOM.Application, oUtils_In As Object)

        oCompany = oCompany_In
        oApplication = oApplication_In
        oUtils = oUtils_In

    End Sub

    Public Function InitPriceImport(oForm As SAPbouiCOM.Form, ByRef BubbleEvent As Boolean) As SAPbouiCOM.Form
        Dim oItem As SAPbouiCOM.Item, oEditText As SAPbouiCOM.EditText

        If oCompany.CompanyDB = sTestCompany Then

            oItem = oForm.Items.Item("txtFile")
            oEditText = oItem.Specific
            oEditText.Value = "C:\Users\mel\Google Drive\2022\Anderson Door\PriceData\Pricing Table Book 3.7.23 Clean.xlsx"
            'Pricing Table Book 3.7.23 Clean.xlsx

            oItem = oForm.Items.Item("txtItem")
            oEditText = oItem.Specific
            oEditText.Value = "CBM1000091"
        End If


    End Function


#Region "ShowFileDialog"
    Private Sub ShowFileDialog(ByVal objForm As SAPbouiCOM.Form)
        Dim oDialogBox As New OpenFileDialog
        Dim strMdbFilePath As String

        Dim oProcesses() As Process
        Try
            oProcesses = Process.GetProcessesByName("SAP Business One")
            If oProcesses.Length <> 0 Then
                For i As Integer = 0 To oProcesses.Length - 1
                    Dim MyWindow As New WindowWrapper(oProcesses(i).MainWindowHandle)
                    oDialogBox.InitialDirectory = System.Windows.Forms.Application.StartupPath
                    oDialogBox.Filter = "Excel (.xls)|*.xls|All files (*.*)|*.*"
                    oDialogBox.FilterIndex = 1
                    If oDialogBox.ShowDialog(MyWindow) = DialogResult.OK Then
                        strMdbFilePath = oDialogBox.FileName
                    End If
                Next
            End If
            objForm.Items.Item("4").Specific.String = strMdbFilePath
        Catch ex As Exception
            Throw ex
        Finally
            'System.Threading.Thread.CurrentThread.Abort()
        End Try
    End Sub
#End Region

    'Private Sub ShowFileDialog(ByVal Form As SAPbouiCOM.Form)
    '    Dim strFileName As String
    '    Dim oProcesses() As Process

    '    oProcesses = Process.GetProcessesByName("SAP Business One")
    '    If oProcesses.Length <> 0 Then
    '        For i As Integer = 0 To oProcesses.Length - 1
    '            Dim MyWindow As New WindowWrapper(oProcesses(i).MainWindowHandle)
    '            If oDialogBox.ShowDialog(MyWindow) = DialogResult.OK Then
    '                Dim objFileInfo As New System.IO.FileInfo(oDialogBox.FileName)
    '                strFileName = objFileInfo.Name
    '                strMdbFilePath = oDialogBox.FileName
    '            Else
    '                Exit Try
    '            End If
    '        Next
    '    End If
    'End Sub
    ' Dim oDialogBox As New OpenFileDialog


#Region "Open File Dialog"
    '******************************************************************
    'Type               : Procedure
    'Name               : OpenFileDialog
    'Parameter          : 
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 16th May 2007
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To open the file dialog and get the path.
    '*******************************************************************
    Private Sub OpenFileDialog()
        Try
            OpenFile = ""
            Dim DummyForm As New frmDialog
            Dim arrFile As Array
            DummyForm.Show()
            DummyForm.OpenFileDialog1.InitialDirectory = "C:/"
            'DummyForm.OpenFileDialog1.Filter = "All files (*.*)|*.*"
            'DummyForm.OpenFileDialog1.Filter = "Text Files (.txt)|*.txt|All files (*.*)|*.*"
            DummyForm.OpenFileDialog1.Filter = "Access Database (.xls)|*.xls|All files (*.*)|*.*"
            DummyForm.OpenFileDialog1.ShowDialog()
            OpenFile = DummyForm.OpenFileDialog1.FileName
            arrFile = OpenFile.Split(Convert.ToChar("\"))

            '//**********************************************************************************************
            '//***********The following loop is to get just the name of the file, ommiting the path.********
            '//**********************************************************************************************
            For i As Integer = 0 To arrFile.Length - 1
                LastFileName = arrFile.GetValue(i)
                If LastFileName.IndexOf(".xls") <> -1 Then
                    StringName = arrFile.GetValue(i)
                End If
            Next
            System.Threading.Thread.CurrentThread.Abort()

        Catch ex As Exception
            'ErrorHandler(ex, SBO_Application)
        End Try
    End Sub
#End Region

#Region "Display Dialog Box"
    '******************************************************************
    'Type               : Procedure
    'Name               : DisplayDialogBox
    'Parameter          : 
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 16th May 2007
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To display the file dialog box.
    '*******************************************************************
    Private Sub DisplayDialogBox()
        Try
            Dim myThread As New System.Threading.Thread(AddressOf OpenFileDialog)
            myThread.SetApartmentState(Threading.ApartmentState.STA)
            myThread.Start()
            myThread.Join()
        Catch ex As Exception
            'ErrorHandler(ex, oApplication)
        End Try
    End Sub
#End Region

#Region "Fill Combo"
    '******************************************************************
    'Type               : Procedure
    'Name               : FillCombo
    'Parameter          : objForm
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 16th May 2007
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To fill the values in combo in the form.
    '*******************************************************************
    Public Sub FillCombo(ByVal objForm As SAPbouiCOM.Form)
        Dim objCombo As SAPbouiCOM.ComboBox
        Dim objItem As SAPbouiCOM.Item
        objCombo = objForm.Items.Item("8").Specific
        objItem = objForm.Items.Item("8")
        objCombo.ValidValues.Add("", "")
        objCombo.ValidValues.Add("0", "Asset Master Data")
        objCombo.ValidValues.Add("1", "Asset Book")
        objCombo.Select("Asset Master Data", SAPbouiCOM.BoSearchKey.psk_ByDescription)
        objItem.DisplayDesc = True
    End Sub
#End Region



    Private Function GetValueString(iIndex As Integer, i As Integer, objDS As DataSet, ColumnName As String) As String
        Dim sReturn As String

        If iIndex = -1 Then
            Dim ex As New Exception("Missing Column " & ColumnName)
            Throw ex
        End If

        Try
            sReturn = Convert.ToString(objDS.Tables(0).Rows(i)(iIndex))
        Catch ex As Exception
            sReturn = ""
        End Try

        Return sReturn.Trim
    End Function
    Private Function ConvertStringToDate(sDate As String, sColumn As String, iRow As Integer) As Date
        Dim sTestDate, sMSG As String, dtNew As Date, ar() As String
        Dim enUS As System.Globalization.CultureInfo, sMonth, sDay, sYear As String

        enUS = New System.Globalization.CultureInfo("en-US")

        sTestDate = sDate.Trim
        If sTestDate.Contains("/") Then
            ar = sTestDate.Split("/")
            sMonth = ar(0).Trim
            If sMonth.Length = 1 Then
                sMonth = "0" & sMonth
            End If
            sDay = ar(1).Trim
            If sDay.Length = 1 Then
                sDay = "0" & sMonth
            End If
            sYear = ar(2).Trim
            sTestDate = sYear & "-" & sMonth & "-" & sDay

            Try
                dtNew = Convert.ToDateTime(sTestDate, enUS)
            Catch
                sMSG = "Invalid Date. Column: " & sColumn & " Row: " & (iRow + 1).ToString
                Dim ex As New Exception(sMSG)
                Throw ex
            End Try

        Else
            If sTestDate.Length <> 10 Then
                sMSG = "Invalid Date. Column: " & sColumn & " Row: " & (iRow + 1).ToString
                Dim ex As New Exception(sMSG)
                Throw ex
            End If

            If sTestDate.Substring(4, 1) <> "-" Then
                sMSG = "Invalid Date. Column: " & sColumn & " Row: " & (iRow + 1).ToString
                Dim ex As New Exception(sMSG)
                Throw ex
            End If

            If sTestDate.Substring(7, 1) <> "-" Then
                sMSG = "Invalid Date. Column: " & sColumn & " Row: " & (iRow + 1).ToString
                Dim ex As New Exception(sMSG)
                Throw ex
            End If

            Try
                dtNew = Convert.ToDateTime(sDate, enUS)
            Catch
                sMSG = "Invalid Date. Column: " & sColumn & " Row: " & (iRow + 1).ToString
                Dim ex As New Exception(sMSG)
                Throw ex
            End Try
        End If




        Return dtNew

    End Function

    Private Function CreateProgressBar(iRecords As Integer, ByRef oProgressBar As SAPbouiCOM.ProgressBar, ByRef iIncrement As Integer) As Boolean
        Dim bProgbar As Boolean, sYN, sValue As String, iMaxRecords As Integer

        ''Try
        ''    ClsSBO.GetOneConfigRec("PROGBAR", sYN, sValue, False)
        ''Catch ex As Exception
        ''    sYN = "Y"
        ''End Try

        ''If sYN = "" Or sYN = "Y" Then
        ''    bProgbar = True
        ''Else
        ''    bProgbar = False
        ''    ClsSBO.oApplication.SetStatusBarMessage("Importing......", SAPbouiCOM.BoMessageTime.bmt_Long, False)
        ''End If


        'If iRecords <= 100 Then
        '    iIncrement = 10
        'ElseIf iRecords <= 1000 Then
        '    iIncrement = 100
        'ElseIf iRecords <= 10000 Then
        '    iIncrement = 1000
        'Else 'If iRecords > 10000 Then
        '    iIncrement = 10000
        'End If

        'iMaxRecords = iRecords / iIncrement

        'bProgbar = False
        'ClsSBO.oApplication.SetStatusBarMessage("Importing......", SAPbouiCOM.BoMessageTime.bmt_Long, False)

        'Try
        '    If bProgbar = True Then
        '        Try
        '            'oProgressBar = ClsSBO.oApplication.StatusBar.CreateProgressBar("Importing...", iMaxRecords, True)
        '        Catch ex As Exception
        '            Return False
        '        End Try
        '        oProgressBar.Text = "Importing......"
        '        oProgressBar.Value = 0
        '    End If
        'Catch ex As Exception
        '    Throw ex
        'End Try

        'Return bProgbar


    End Function

#Region "Reading the Corresponding Excel files"



    '******************************************************************
    'Type               : Procedure
    'Name               : ReadXlDataFile
    'Parameter          : afilename,pVal
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 16th May 2007
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To read the Excel file 
    '*******************************************************************
    Public Sub ReadDataFile(ByVal afilename As String, pval As SAPbouiCOM.ItemEvent)
        Dim ConnstringAce As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + afilename + ";Extended Properties=""Excel 12.0;HDR=No;"""
        Dim ConnstringJet As String = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" + afilename + ";Extended Properties=""Excel 8.0;HDR=No;"""
        Dim Connstring As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + afilename + ";Extended Properties=""Excel 12.0;HDR=NO;"""
        'Dim dtTemp As SAPbouiCOM.able
        Dim strSql As String, iFirstDataRow, iFirstDataCol, iRow, iCol, iRecCount As Integer
        Dim sDate As String, obj As Object
        Dim sTemp, sFileExt As String
        Dim i As Integer
        Dim v
        Dim dtTemp As DateTime, sTemp2 As String
        Dim objCombo As SAPbouiCOM.ComboBox, StringName As String, aStr() As String
        Dim CostCode, PrjCode, OwnShip, UsageTyp, UsageSts, ItemCode, Available, CardCode, sMsg, sFilePath As String
        Dim rs As SAPbobsCOM.Recordset, sSQL, sColName As String
        Dim sOcrCode2, sOcrCode3, sOcrCode4, sOcrCode5, sMDUnified As String, iGroupBooks As Integer
        Dim DColumn As DataColumn, sYN, sValue As String, bTabDelimited As Boolean
        Dim dtaRow As DataRow, dtaColum As DataColumn, dtSchema As System.Data.DataTable
        Dim oProgressBar As SAPbouiCOM.ProgressBar, iIncrement, iInnerCount As Integer, sMeterTyp As String
        Dim iTable As Integer, ColName, ColType As String, iHeaderRow, iNameRow As Integer, dWidth, dHeight, dPrice As Double, sCode, sName As String
        Dim oPriceData As SAPbobsCOM.GeneralData, oGeneralService As SAPbobsCOM.GeneralService
        Dim bFound As Boolean, UDO_Name, sSheet As String
        Dim oHeader, oDetail As JsonObject, oDetails As JsonArray
        Dim sKeyField As String
        Dim companyService As SAPbobsCOM.CompanyService


        companyService = oCompany.GetCompanyService()
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        'If sJrnlID.Trim = "" Then
        '    sDate = ""
        'Else
        '    sDate = Microsoft.VisualBasic.Format(Now, "yyyy-MM-dd")
        'End If

        objForm = GetForm(pval.FormUID)
        Dim objDS As DataSet = New DataSet, bTestMode As Boolean
        Dim dt As System.Data.DataTable = New DataTable
        Dim objConexcel As OleDbConnection '= New OleDbConnection(Connstring)
        Dim enUS As System.Globalization.CultureInfo

        enUS = New System.Globalization.CultureInfo("en-US")

        ''Determine if Ace Database engine is needed
        'aStr = afilename.Split(".")
        'sFileExt = aStr(aStr.Length - 1)
        'If sFileExt = "xlsx" Then
        '    Connstring = ConnstringAce
        'ElseIf sFileExt = "xls" Then
        '    'ConnstringJet = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + afilename + ";Extended Properties=""Excel 8.0;HDR=Yes;"""
        '    Connstring = ConnstringJet
        'Else
        '    Dim ex As New Exception("Invalid File Type! ." + sFileExt)
        '    Throw ex
        'End If

        'sFilePath = Application.StartupPath & "\AccessDatabaseEngine.exe"



        'objCombo = objForm.Items.Item("8").Specific
        aStr = afilename.Split("\")
        'StringName = aStr(aStr.Length - 1)

        'Determine if Tab Delimited
        bTabDelimited = IsTabDelimited(afilename)

        '//***********************************************************************************
        '//***********Reading the corresponding file, in this case, Asset Master********
        '//***********************************************************************************
        bTestMode = True
        bTestMode = False


        oApplication.StatusBar.SetText("Price Import Processing", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success)


        If bTabDelimited = True Then
            'objDS = objFA.objSBOAPI.GetTabDelimitedData(afilename)
        Else
            dtSchema = GetExcelData(afilename, Connstring)
        End If

        For i = 1 To 3
            iRecCount = 0

            Select Case i

                Case 1
                    UDO_Name = "JC1_BASE_DOOR"
                    sKeyField = "Code"
                    iHeaderRow = 1
                    iNameRow = 0
                    iFirstDataRow = 2
                    iFirstDataCol = 2
                    sSheet = "Model$"


                Case 2
                    UDO_Name = "JC1_UPCHARGE"
                    sKeyField = "Code"
                    iHeaderRow = 1
                    iNameRow = 0
                    iFirstDataRow = 2
                    iFirstDataCol = 2
                    sSheet = "UpCharge$"
                Case 3
                    UDO_Name = "JC1_GLASS"
                    sKeyField = "Code"
                    iHeaderRow = 0
                    iNameRow = 0 'N/A
                    iFirstDataRow = 1
                    iFirstDataCol = 0
                    sSheet = "Glass$"
            End Select

            oGeneralService = companyService.GetGeneralService(UDO_Name)
            objDS = GetSheetData(dtSchema, sSheet, Connstring)

            oApplication.StatusBar.SetText("Deleting " & UDO_Name, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success)
            ClearUDOData(UDO_Name, "Code")

            oApplication.StatusBar.SetText("Importing " & UDO_Name, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success)

            Try

                Select Case sSheet


                    Case "Model$", "UpCharge$" 'Door and Upcharges

                        For iCol = iFirstDataCol To objDS.Tables(0).Columns.Count - 1
                            If IsNothing(objDS.Tables(0).Rows(iHeaderRow)(iCol)) Then
                                GoTo Next_Column 'first blank column header - go to next Column
                            ElseIf objDS.Tables(0).Rows(iHeaderRow)(iCol).ToString.Trim = "" Then
                                GoTo Next_Column  'first blank column header - go to next column
                            Else
                                sCode = objDS.Tables(0).Rows(iHeaderRow)(iCol)
                                sName = objDS.Tables(0).Rows(iNameRow)(iCol)
                                oHeader = New JsonObject
                                oHeader("Code") = sCode
                                oHeader("Name") = sName
                                oDetails = New JsonArray

                                For iRow = iFirstDataRow To objDS.Tables(0).Rows.Count - 1
                                    If IsNothing(objDS.Tables(0).Rows(iRow)(0)) Or Not IsNumeric(objDS.Tables(0).Rows(iRow)(0)) Then
                                        Exit For 'First Blank Row Width so Exit
                                    Else
                                        dWidth = objDS.Tables(0).Rows(iRow)(0)
                                        dHeight = objDS.Tables(0).Rows(iRow)(1)
                                        Try
                                            dPrice = objDS.Tables(0).Rows(iRow)(iCol)
                                        Catch ex As Exception
                                            dPrice = -1.0
                                            oApplication.StatusBar.SetText("Import Warning - invalid price! " & UDO_Name & " Row: " & iRow.ToString & " Code: " & sCode)
                                        End Try
                                        oDetail = New JsonObject
                                        oDetail("Width") = dWidth
                                        oDetail("Height") = dHeight
                                        oDetail("Price") = dPrice
                                        oDetails.Add(oDetail)
                                    End If

                                Next
                                oHeader("Details") = oDetails
                                InsertUDOData(oGeneralService, UDO_Name, oHeader)
                                iRecCount = iRecCount + 1
                            End If
Next_Column:
                        Next

                    Case "Glass$" 'Glass
                        For iRow = iFirstDataRow To objDS.Tables(0).Rows.Count - 1
                            Try
                                sCode = objDS.Tables(0).Rows(iRow)(1)
                            Catch ex As Exception
                                Exit For 'string conversion fails so must be passed last row
                            End Try
                            If sCode.Trim = "" Then
                                Exit For 'passed last row
                            End If
                            sName = objDS.Tables(0).Rows(iRow)(0)
                            Try
                                dPrice = objDS.Tables(0).Rows(iRow)(2)
                            Catch ex As Exception
                                dPrice = -1.0
                                oApplication.StatusBar.SetText("Import Warning - invalid price! " & UDO_Name & " Row: " & iRow.ToString & " Code: " & sCode)
                            End Try
                            oHeader = New JsonObject
                            oHeader("Code") = sCode
                            oHeader("Name") = sName
                            oHeader("U_Price") = dPrice
                            InsertUDOData(oGeneralService, UDO_Name, oHeader)
                            iRecCount = iRecCount + 1
                        Next

                End Select

                oApplication.StatusBar.SetText("Completed " & UDO_Name & " Records: " & iRecCount.ToString, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success)

            Catch ex As Exception
                Dim ex1 As New Exception("Import Error. " & UDO_Name & " Row: " & iRow.ToString & " Column: " & sCode & " or following!" & ex.Message)
                Throw ex1
            End Try

        Next 'next Sheet

        oApplication.StatusBar.SetText("Price Import Completed ", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success)

        'objStatic.Caption = "All records inserted successfully."
    End Sub


    Public Shared Function ConvertToDate(ByVal dateString) As Date
        Dim dt1, dtresult As Date, dDays As Double
        dt1 = "1899-12-31"

        Try

            If IsDate(dateString) Then
                dtresult = dateString
                Return dtresult
            Else
                'dDays = CDbl(dateString)
                'dtresult = DateAdd(DateInterval.Day, dDays, dt1)
                'Return dtresult

                Dim ex1 As New Exception("Invalid Date " & dateString)
                Throw ex1

            End If



        Catch ex As Exception
            Throw ex

        End Try
    End Function


#End Region

#Region "Item Events"
    '******************************************************************
    'Type               : Events
    'Name               : SBO_Appln_ItemEvent
    'Parameter          : FormUID,pVal,BubbleEvent,Form
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Item Event
    '*******************************************************************
    '    Public Sub SBO_Appln_ItemEvent(ByVal FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean, ByVal oform As SAPbouiCOM.Form)
    '        Dim oDialog As clsFileDialog, s As String ', oGetFileName As FileFunc.GetFileNameClass

    '        Try

    '            If pVal.Before_Action = True And pVal.EventType = SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED Then
    '                If pVal.ItemUID = "5" Then
    '                    objForm = GetForm("B1FAM_FA_Import", pVal.FormTypeCount)

    '                    'ClsSBO.OpenBrowser(objForm, "4")

    '                End If

    '            End If
    '            If pVal.Before_Action = False And pVal.EventType = SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED Then
    '                If pVal.ItemUID = "6" Then
    '                    objForm = GetForm("B1FAM_FA_Import", pVal.FormTypeCount)
    '                    Dim strVal As String, sJrnlID As String
    '                    strVal = objForm.Items.Item("4").Specific.String
    '                    sJrnlID = objForm.Items.Item("tJrnlId").Specific.String


    '                    If 1 = 2 Then
    '                        strVal = "C:\Users\Mel\Documents\2015\B1A\B1FixedAssets\ImportFiles\AssetBook.xlsx"

    '                    End If

    '                    If strVal.Trim = "" Then
    '                        'strVal = "C:\Users\Mel\Documents\2012\B1Advanced\FixedAssets8.8\FA_VB_8.2.5.02\FA_VB\ImportFiles\AssetMaster - TEST HIGH VOLUME.xls"
    '                        'strVal = "C:\Users\Mel\Documents\2012\B1Advanced\FixedAssets8.8\FA_VB_8.2.5.09\FA_VB\ImportFiles\AssetMaster.xls"
    '                        strVal = "C:\Download\Emerald\AssetBook.xls"
    '                        strVal = "C:\Users\Mel\Documents\2013\B1Advanced\FixedAssets8.8\ImportFiles\AssetMaster.xlsx"
    '                        strVal = "C:\Users\Mel\Documents\2013\B1Advanced\FixedAssets8.8\ImportFiles\AssetBook.xlsx"
    '                        strVal = "C:\Users\Mel\Documents\2013\B1Advanced\FixedAssets8.8\ImportFiles\AssetMaster.xls"
    '                        strVal = "C:\Users\Mel\Documents\2013\B1Advanced\FixedAssets8.8\ImportFiles\AssetBook.xls"
    '                        strVal = "C:\Download\Magnum\AssetBook.xls"
    '                        strVal = "C:\Users\Mel\Documents\Visual Studio 2010\Projects\FA_VB_8.2.7.16\FA_Install\Bin\AssetMaster.xlsx"
    '                        strVal = "C:\Download\GitLocal\fame\FA_VB\ImportFiles\AssetBook.xlsx"
    '                        strVal = "C:\Download\GitLocal\fame\FA_VB\ImportFiles\AssetBook - SLB DSPUR test.xlsx"
    '                        strVal = "C:\Download\B1FA\fame\FA_VB\ImportFiles\AssetBook - SLB DSPUR test.xlsx"



    '                        oApplication.MessageBox("File Name Blank!")

    '                        Exit Sub

    '                    End If



    '                    System.Threading.Thread.Sleep(2000)

    '                    If 1 = 2 Then
    '                        strVal = "C:\Download\GitLocal\fame\FA_VB\bin\AssetBook.txt"
    '                        strVal = "E:\Download\FAME\FA_VB\ImportFiles\AssetBook.xlsx"
    '                    End If

    '                    ReadDataFile(strVal, pVal, sJrnlID)


    '                End If
    '            End If
    'Exit_here:

    '        Catch ex As Exception
    '            s = ex.Message & " " & ex.StackTrace
    '            oApplication.MessageBox(s)

    '        End Try
    '    End Sub
    '    Public Function InitPriceImport(oForm As SAPbouiCOM.Form, BubbleEvent As Boolean)





    'End Function

    Public Sub SBO_Appln_ItemEvent(ByVal oForm As SAPbouiCOM.Form, ByVal pval As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim oItem As SAPbouiCOM.Item, oEditText As SAPbouiCOM.EditText, iRecCount As Integer


        If pval.Before_Action = True Then


        ElseIf pval.Before_Action = False Then

            If pval.EventType = SAPbouiCOM.BoEventTypes.et_FORM_LOAD Then



            End If

            If pval.EventType = SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST Then


            End If


            If pval.EventType = SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED Then

                Select Case pval.ItemUID

                    Case "btnOpen"
                        GetFileName(oForm, "txtFile")
                    Case "btnImport"
                        ImportData(oForm, pval, "txtFile")
                    Case "btnTest"
                        TestButton(oForm)
                    Case "btnUpdate"
                        UpdatePriceList(oForm, "")
                    Case "btnUpPrc"
                        UpdateOneItem(oForm)
                End Select

            End If

        End If

    End Sub
    Private Sub UpdateOneItem(ByVal oForm As SAPbouiCOM.Form)
        Dim sItem As String

        sItem = oForm.Items.Item("txtItem").Specific.value
        UpdatePriceList(oForm, sItem)


    End Sub
    Private Sub UpdatePriceList(ByVal oForm As SAPbouiCOM.Form, sItemCodeIn As String)
        Dim rs As SAPbobsCOM.Recordset, sSQL, sSQL2 As String, dPrice As Double, sItemCode As String
        Dim oOITM As SAPbobsCOM.Items, bFound, bUpdated As Boolean, i As Integer
        Dim iRet, iErr, iRecs, iRecsRs, iBlockLoops As Integer, sErr As String
        Dim sMsg As String, iBlock As Integer, sLastItemCode As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        Try



            sItemCode = ""
            'Process in blocks of 500
            sSQL = "SELECT top 500 T0.""ItemCode"" FROM OITM T0 WHERE T0.""U_JC1_RD_DoorWidth"" > 0"
            If sItemCodeIn <> "" Then

                iRet = oApplication.MessageBox("Update One Price?", 1, "Yes", "No")
                If iRet <> 1 Then
                    Exit Sub
                End If
                sSQL &= " and T0.""ItemCode"" = '" & sItemCodeIn & "'"
                iBlockLoops = 1

            Else

                iRet = oApplication.MessageBox("Recalc Prices?", 1, "Yes", "No")
                If iRet <> 1 Then
                    Exit Sub
                End If
                iBlockLoops = 10000

            End If

            oApplication.StatusBar.SetText("Retrieving Items", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success)

            For iBlock = 1 To iBlockLoops
                'Handle in blocks of 500
                If iBlock = 1 Then
                    sSQL2 = sSQL
                Else
                    sSQL2 = sSQL & " and T0.""ItemCode"" > '" & sItemCode & "' "
                End If

                sSQL2 = sSQL2 & " Order By T0.""ItemCode"""

                rs.DoQuery(sSQL2)

                iRecsRs = rs.RecordCount

                If iRecsRs = 0 Then
                    Exit For 'No more items to process
                End If

                oApplication.StatusBar.SetText("Updating Price Lists. Record: " & iRecs.ToString, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success)

                '
                oOITM = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems)
                    oOITM.Browser.Recordset = rs
                    sItemCode = ""
                Do While Not oOITM.Browser.EoF

                    sMsg = ""
                    sItemCode = oOITM.ItemCode
                    If sItemCode.Trim = "" Then
                        Exit Do
                    End If


                    dPrice = ReCalcItemPrice(oForm, oOITM)
                    'Update the Price List

                    'If iRecs = 0 Then
                    '    oApplication.StatusBar.SetText("Updating Price Lists. First Item: " & sItemCode & " Price: " & dPrice.ToString, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success)
                    'End If


                    bUpdated = False
                    For i = 0 To oOITM.PriceList.Count - 1
                        oOITM.PriceList.SetCurrentLine(i)
                        If oOITM.PriceList.BasePriceList = CInt(sBomDfltPrcLst) Then
                            oOITM.PriceList.Price = dPrice
                            bUpdated = True
                            Exit For
                        End If
                    Next

                    If bUpdated = False Then
                        sMsg = "UpdateItemPrice Error: Base Price List not Found to update. Item Skipped: " & sItemCode
                        oApplication.StatusBar.SetText(sMsg)
                        'Dim ex1 As New Exception("UpdateItemPrice Error: Base Price List not Found")
                        'Throw ex1
                    Else

                        oOITM.UserFields.Fields.Item("U_JC1_SAP_Price").Value = dPrice
                        iRet = oOITM.Update()
                        If iRet <> 0 Then
                            oCompany.GetLastError(iErr, sErr)
                            Dim ex1 As New Exception("UpdateItemPrice Error: " & sErr)
                            Throw ex1
                        End If

                        iRecs += 1


                    End If

                    oOITM.Browser.MoveNext()
                    If oOITM.Browser.EoF Then
                        Exit Do
                    End If

                Loop

            Next

            'Exit For
            oApplication.StatusBar.SetText("Price List Updated. Records: " & iRecs.ToString, SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Success)



        Catch ex As Exception

            sMsg = "UpdatePriceList Error! Code: " & sItemCode & "| Msg: " & ex.Message & "| Stacktrace: " & ex.StackTrace
            Dim ex1 As New Exception(sMsg)
            oForm.Freeze(False)
            oApplication.StatusBar.SetText(sMsg)
            Throw ex1
        End Try


    End Sub

    Private Sub TestButton(ByVal oForm As SAPbouiCOM.Form)
        Dim sItem As String, dPrice As Double, oOITM As SAPbobsCOM.Items, bFound As Boolean

        Try

            sItem = oForm.Items.Item("txtItem").Specific.value
            oOITM = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems)
            bFound = oOITM.GetByKey(sItem.Trim)
            If bFound = False Then
                'Should never happen because Item should already exist
                oApplication.StatusBar.SetText("Item Not Found!", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
            End If


            oApplication.StatusBar.SetText("Testing", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None)
            dPrice = ReCalcItemPrice(oForm, oOITM)
            oForm.Items.Item("txtPrice").Specific.value = dPrice.ToString
            oApplication.StatusBar.SetText("Test Complete", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_None)



        Catch ex As Exception
            Dim ex1 As New Exception("TestButton" & ex.Message & "| Stacktrace:" & ex.StackTrace)
        End Try

    End Sub
    Public Function ReCalcItemPrice(oForm As SAPbouiCOM.Form, oOITM As SAPbobsCOM.Items) As Double
        Dim dTotPrice, dPrice, dGlassPrice, dDiscount, dGlassQty, dGlassTotPrice As Double
        Dim i As Integer, sFieldID, sFieldName, sCode, sGlassCode, sMsg As String, sValue, sPrefix As String
        Dim bFound As Boolean, sItem As String
        Dim dRndWidth As Double, dRndHeight As Double, sLoc As String

        Try

            dTotPrice = 0
            sFieldName = ""

            ''Get the Item


            sLoc = "829"

            sItem = oOITM.ItemCode

            sFieldName = "U_JC1_RD_DoorWidth"
            dRndWidth = oOITM.UserFields.Fields.Item(sFieldName).Value
            sFieldName = "U_JC1_RD_DoorHeight"
            dRndHeight = oOITM.UserFields.Fields.Item(sFieldName).Value
            sFieldName = "U_JC1_DI_SODiscount"
            dDiscount = oOITM.UserFields.Fields.Item(sFieldName).Value
            dDiscount = Math.Round(((100 - dDiscount) / 100), 10)

            sLoc = "837"

            'Base Door
            sFieldName = "U_JC1_BD_BaseDoor"
            sCode = oOITM.UserFields.Fields.Item(sFieldName).Value
            dPrice = GetPriceFromTable("@JC1_BASE_DOOR_DET", sCode, dRndWidth, dRndHeight)
            dTotPrice = dTotPrice + dPrice
            'Glass

            sLoc = "845"

            'Look up glass price and extend, then add to totprice
            sFieldName = "U_JC1_UG_Glass"
            sGlassCode = oOITM.UserFields.Fields.Item(sFieldName).Value
            sCode = sGlassCode
            sFieldName = "U_JC1_UG_Glass_QTY"
            dGlassQty = oOITM.UserFields.Fields.Item(sFieldName).Value
            dGlassPrice = GetPriceFromTable("@JC1_GLASS", sGlassCode, 0, 0)
            dGlassTotPrice = dGlassQty * dGlassPrice
            'Glass price will be added after dicsount below

            ''Scan the Upcharges and add to the price
            sLoc = "855"
            Dim dQty As Double

            For i = 0 To oOITM.UserFields.Fields.Count - 1
                sFieldName = oOITM.UserFields.Fields.Item(i).Name
                If sFieldName.Length >= 11 Then
                    sPrefix = sFieldName.Substring(0, 9)
                    If sPrefix = "U_JC1_UC_" Then
                        If sFieldName = "U_JC1_UC_ExtraStrut_QTY" Then
                            'skip it - handlded with U_JC1_UC_ExtraStrut
                        Else
                            sCode = oOITM.UserFields.Fields.Item(i).Value
                            'get price from table
                            dPrice = GetPriceFromTable("@JC1_UPCHARGE_DET", sCode, dRndWidth, dRndHeight)
                            If sFieldName = "U_JC1_UC_ExtraStrut" Then
                                'handle the quantity
                                dQty = oOITM.UserFields.Fields.Item("U_JC1_UC_ExtraStrut_QTY").Value
                                dPrice = dQty * dPrice
                                dTotPrice = dTotPrice + dPrice
                            Else
                                dTotPrice = dTotPrice + dPrice
                            End If
                        End If
                    End If
                Else
                    ' Skip it and go to next - not an upcharge
                End If
                'If sPrefix.Length >= 9 Then
                '    Select Case sPrefix
                '        Case "U_JC1_UC_"
                '            sCode = sValue
                '            'get price from table
                '            dPrice = GetPriceFromTable("@JC1_UPCHARGE_DET", sCode, dRndWidth, dRndHeight)
                '            dTotPrice = dTotPrice + dPrice
                '    End Select
                'End If
            Next


            dTotPrice = Math.Round(dTotPrice * dDiscount)

            dTotPrice = Math.Round(dTotPrice + dGlassTotPrice, 2) 'Glass price is added after discount

            Return dTotPrice

        Catch ex As Exception
            sMsg = "ReCalcItemPrice Error! Loc: " & sLoc & " Item/Field/Code: " & sItem & "/" & sFieldName & "/" & sCode & "| " & ex.Message & "| Stacktrace: " & ex.StackTrace
            oApplication.StatusBar.SetText(sMsg)
            Dim ex1 As New Exception(sMsg)

            Throw ex1
        End Try


    End Function
    Public Function GetPriceFromTable(sTable As String, sCode As String, dRndWidth As Double, dRndHeight As Double) As Double
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, dPrice As Double
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        dPrice = 0

        If IsNothing(sCode) Then
            Return dPrice
        End If

        If sCode.Trim = "" Then
            Return dPrice
        End If

        'sSQL = "SELECT T0.""U_Price"" FROM ""@JC1_BASE_DOOR_DET""  T0 WHERE T0.""Code""  = 'BD_SWPAN' AND T0.""U_Width"" = 8.000 AND  T0.""U_Height"" = 7.000"
        sSQL = "SELECT T0.""U_Price"" FROM """ & sTable & """  T0 WHERE T0.""Code""  = '" & sCode & "'"
        '
        'GetPriceFromTable("@JC1_BASE_DOOR_DET", sCode, dRndWidth, dRndHeight)

        If sTable = "@JC1_BASE_DOOR_DET" Or sTable = "@JC1_UPCHARGE_DET" Then
            sSQL &= " AND T0.""U_Width"" = " & Math.Round(dRndWidth, 4).ToString & " AND " & " T0.""U_Height"" = " & Math.Round(dRndHeight, 4).ToString
        End If

        rs.DoQuery(sSQL)
        If rs.EoF Then
            'error
            Dim ex1 As New Exception("GetPriceFromTable - Price not found. " & strSQL)
            Throw ex1
        Else
            dPrice = rs.Fields.Item(0).Value
            Return dPrice
        End If

    End Function

    Public Sub GetFileName(ByVal oForm As SAPbouiCOM.Form, ByVal sItem As String)
        Dim sCurrentPath, sStr As String, astr As String()
        Dim oDialog As clsFileDialog

        sCurrentPath = oForm.Items.Item(sItem).Specific.value

        oDialog = New clsFileDialog("Excel (*.xlsx)|*.xlsx", "", sCurrentPath, oUtils)
        oDialog.ShowFolderBrowser()
        Try
            If oDialog.OpenFileName.Length > 0 Then
                astr = oDialog.OpenFileName.Split("\")
                sStr = astr(astr.Length - 1)
                Try
                    oForm.Items.Item(sItem).Specific.value = oDialog.OpenFileName
                Catch
                End Try
            End If
        Catch
        End Try

    End Sub
    Private Sub ImportData(ByVal oForm As SAPbouiCOM.Form, ByVal pval As SAPbouiCOM.ItemEvent, sItem As String)
        Dim sCurrentPath, sStr As String, astr As String(), iRet As Integer


        iRet = oApplication.MessageBox("Clear Current Prices and Import?", 1, "Yes", "No")
        If iRet = 1 Then
            sCurrentPath = oForm.Items.Item(sItem).Specific.Value
            ReadDataFile(sCurrentPath, pval)
        End If



    End Sub
    Public Function GetForm(ByVal FormUID As String) As SAPbouiCOM.Form
        Return oApplication.Forms.Item(FormUID)
    End Function
    Public Function GetForm(ByVal Type As String, ByVal Count As Integer) As SAPbouiCOM.Form
        Return oApplication.Forms.GetForm(Type, Count)
    End Function
    Public Shared Function IsTabDelimited(afilename As String) As Boolean
        Dim astr(), sFileExt As String, bTabDelimited As Boolean

        'Determine if Tab Delimited
        astr = afilename.Split(".")
        sFileExt = astr(astr.Length - 1)
        If UCase(sFileExt) = "TXT" Then
            bTabDelimited = True
        Else
            bTabDelimited = False
        End If

        Return bTabDelimited

    End Function
    Public Function GetExcelData(afilename As String, Connstring As String) As DataTable
        Dim aStr(), sFileExt As String
        'Dim Connstring As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + afilename + ";Extended Properties=""Excel 12.0;HDR=Yes;"""
        Dim sFilePath, sMsg As String, dtSchema As System.Data.DataTable, sSheetName As String, iCount As Integer
        Dim objDS As DataSet = New DataSet, bTestMode As Boolean, strSQL As String
        Dim dt As System.Data.DataTable = New DataTable
        Dim objConexcel As OleDbConnection '= New OleDbConnection(Connstring)
        Dim enUS As System.Globalization.CultureInfo, conn As OleDbConnection
        Dim objOleDbDataAdapter As OleDbDataAdapter, objOleDBConnection As OleDbConnection, dt1 As DataTable, obj As Object, oRow As System.Data.DataRow, s1 As String
        Dim Row As DataRow

        enUS = New System.Globalization.CultureInfo("en-US")

        'Determine if Ace Database engine is needed
        aStr = afilename.Split(".")
        sFileExt = aStr(aStr.Length - 1)
        If sFileExt = "xlsx" Then
            'No Problem
        Else
            Dim ex As New Exception("Invalid File Type - .xlsx required! ." + sFileExt)
            Throw ex
        End If

        'sFilePath = Application.StartupPath & "\AccessDatabaseEngine.exe or AccessDatabaseEngine_x64.exe (for 64 bit B1 client) "



        conn = New OleDbConnection(Connstring)
        conn.Open()


        dtSchema = conn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, New Object() {Nothing, Nothing, Nothing, "TABLE"})

        Return dtSchema

        iCount = dtSchema.Rows.Count

    End Function
    Private Function GetSheetData(dtSchema As DataTable, sSheet As String, Connstring As String) As DataSet
        Dim Row As DataRow, sSheetName, sMsg, sFileExt As String
        Dim objDS As DataSet = New DataSet, iCount, i As Integer, iSheet As Integer
        Dim objOleDbDataAdapter As OleDbDataAdapter, objOleDBConnection As OleDbConnection


        iSheet = -1
        iCount = dtSchema.Rows.Count
        For i = 0 To iCount - 1
            Row = dtSchema.Rows(i)
            sSheetName = Row("TABLE_NAME") 'dtSchema.Rows(iSheet).Field(Of String)("TABLE_NAME")
            If sSheet = sSheetName Then
                iSheet = i
                Exit For
            End If
        Next

        If iSheet = -1 Then
            Dim ex1 As New Exception("Sheet Is Invalid: " & sSheet)
        End If


        sSheetName = Row("TABLE_NAME") 'dtSchema.Rows(iSheet).Field(Of String)("TABLE_NAME")

        strSQL = "SELECT * FROM [" & sSheetName & "]"

        objOleDbDataAdapter = New OleDbDataAdapter(strSQL, Connstring)

        Try
            objOleDbDataAdapter.Fill(objDS)
        Catch ex As Exception
            sMsg = ex.Message
            'If sFileExt = "xlsx" Then
            '    sMsg = "Error opening spreadsheet. Note:Access Database Engine is needed if MS Office is not installed. Install from " & sFilePath & " . " & sMsg
            'End If
            oApplication.MessageBox(sMsg)
            Dim ex1 As New Exception(sMsg)
            Throw ex1

        End Try


        Return objDS


    End Function
    Public Function InsertUDOData(oGeneralService As SAPbobsCOM.GeneralService, sUDO As String, jsData As JsonObject) As Boolean
        Dim oDBDS, oDBDSHdr As SAPbouiCOM.DBDataSource
        Dim oMatrix As SAPbouiCOM.Matrix, dDfltAmt As Double
        Dim oGeneralData As SAPbobsCOM.GeneralData
        Dim sFreq As String, bFound As Boolean
        Dim sDate, dtLstBilDt, dtNxtBilDt, dtFrstBilDt, dtChrgLstBilDt As Date
        Dim arFields(), arField() As String, i As Integer
        Dim jsObject, jsHeader, jsDetail As JsonObject, jsDetails As JsonArray
        Dim companyService As SAPbobsCOM.CompanyService
        Dim sUDO_DET As String
        Dim oDetails As SAPbobsCOM.GeneralDataCollection
        Dim oDetail As SAPbobsCOM.GeneralData, dPrice, dWidth, dHeight As Double

        Try

            companyService = oCompany.GetCompanyService
            sUDO_DET = sUDO & "_DET"


            'Get a handle to the UDO
            'oGeneralService = companyService.GetGeneralService(sUDO)
            oGeneralData = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData)
            oGeneralData.SetProperty("Code", jsData("Code"))
            oGeneralData.SetProperty("Name", jsData("Name"))
            If Not IsNothing(jsData("U_Price")) Then
                oGeneralData.SetProperty("U_Price", jsData("U_Price"))
            End If


            jsDetails = jsData("Details")
            If IsNothing(jsDetails) Then
                'Do nothing
            Else
                If jsDetails.Count > 0 Then
                    oDetails = oGeneralData.Child(sUDO_DET)
                    For i = 0 To jsDetails.Count - 1
                        jsDetail = jsDetails(i)
                        oDetail = oDetails.Add()
                        dPrice = CDbl(jsDetail("Price")).ToString
                        dWidth = CDbl(jsDetail("Width")).ToString
                        dHeight = CDbl(jsDetail("Height")).ToString
                        oDetail.SetProperty("U_Price", dPrice)
                        oDetail.SetProperty("U_Width", dWidth)
                        oDetail.SetProperty("U_Height", dHeight)
                    Next

                End If
            End If

            Try
                oGeneralService.Add(oGeneralData)
            Catch ex As Exception
                Dim ex1 As New Exception("Error in InsertUDOData: " & ex.Message)
                Throw ex1
            End Try

            Return True

        Catch ex As Exception
            Throw ex
        End Try


    End Function
    Public Function GETUDOData(sUDO As String, sKeyField As String, sKey As String, ByRef oGeneralData As SAPbobsCOM.GeneralData, ByRef oGeneralService As SAPbobsCOM.GeneralService, Optional bDelete As Boolean = False) As Boolean
        Dim oGeneralParams As SAPbobsCOM.GeneralDataParams
        Dim s As String
        Dim oCmp As SAPbobsCOM.CompanyService

        Try

            oCmp = oCompany.GetCompanyService

            'Get a handle to the UDO
            oGeneralService = oCmp.GetGeneralService(sUDO)

            'Get UDO record
            oGeneralParams = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams)
            oGeneralParams.SetProperty(sKeyField, sKey)
            Try

                oGeneralData = oGeneralService.GetByParams(oGeneralParams)

            Catch ex As Exception
                s = ex.Message
                oGeneralService = oCmp.GetGeneralService(sUDO)
                oGeneralData = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData)
                Return False
            End Try

            Return True

        Catch ex As Exception
            s = ex.Message
            Throw ex
        End Try


    End Function
    Public Function ClearUDOData(sUDO As String, sKeyField As String) As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sTableName, sKey As String, bFound As Boolean

        sTableName = "@" & sUDO
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""Code"" FROM """ & sTableName & """ "
        rs.DoQuery(sSQL)
        Do While Not rs.EoF

            sKey = rs.Fields.Item(0).Value

            bFound = DELETE_UDOData(sUDO, sKeyField, sKey)

            rs.MoveNext()
        Loop



    End Function
    Public Function DELETE_UDOData(sUDO As String, sKeyField As String, sKey As String) As Boolean
        Dim oGeneralParams As SAPbobsCOM.GeneralDataParams
        Dim s As String
        Dim oCompanyService As SAPbobsCOM.CompanyService
        Dim oGeneralService As SAPbobsCOM.GeneralService

        Try

            oCompanyService = oCompany.GetCompanyService

            'Get a handle to the UDO
            oGeneralService = oCompanyService.GetGeneralService(sUDO)

            'Get UDO record
            oGeneralParams = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams)
            oGeneralParams.SetProperty(sKeyField, sKey)
            Try

                oGeneralService.Delete(oGeneralParams)

            Catch ex As Exception
                s = ex.Message
                oGeneralService = oCompanyService.GetGeneralService(sUDO)
                Return False
            End Try

            Return True

        Catch ex As Exception
            s = ex.Message
            Throw ex
        End Try


    End Function
#End Region


End Class
