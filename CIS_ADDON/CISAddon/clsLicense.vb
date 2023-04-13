Public Class clsLicense
    Public sMSGConfig As String = "CIS Connector Add-On Terminating - Incorrect License Configuration. Re-Import your license file or contact your SAP Partner to get a permanent License Key"
    Private sLoadMessage As String = " CIS Connector has been successfully loaded. Its use is subject to the terms and conditions of the CIS Connector License Agreement. "
    Private WithEvents oApplication As SAPbouiCOM.Application
    Private oCompany As New SAPbobsCOM.Company
    Private oUtils As Object
    Private oSecurity As clsScrSecurity
    Private Const LICENSE_FORM As String = "JC1_License"
    Private Const PRODUCT As String = "CIS"
#Region "User Defined Objects For Licensing"

    Public Sub New(oCompany_In As SAPbobsCOM.Company, oApplication_In As SAPbouiCOM.Application, oUtils_In As Object)

        oCompany = oCompany_In
        oApplication = oApplication_In
        oUtils = oUtils_In
        oSecurity = New clsScrSecurity(oUtils)


    End Sub

    Public Function FormLoad(Optional ByVal sMode As String = "Normal") As SAPbouiCOM.Form
        Dim oForm As SAPbouiCOM.Form, uds As SAPbouiCOM.UserDataSource, oEdit As SAPbouiCOM.EditText
        Dim oCombo As SAPbouiCOM.ComboBox, oCheck As SAPbouiCOM.CheckBox
        Dim bFormOpen As Boolean

        oForm = oUtils.LoadForm("License.xml", LICENSE_FORM)

        uds = oForm.DataSources.UserDataSources.Add("LiceChck", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 30)
        uds.Value = sMode


        uds = oForm.DataSources.UserDataSources.Add("Product", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 8)
        oCombo = oForm.Items.Item("cmbProduct").Specific
        oCombo.DataBind.SetBound(True, "", "Product")
        oCombo.ValidValues.Add(PRODUCT, PRODUCT)
        oCombo.Select(PRODUCT, SAPbouiCOM.BoSearchKey.psk_ByValue)
        'uds.Value = "FAM"
        oForm.Items.Item("6").Click(SAPbouiCOM.BoCellClickType.ct_Regular)
        oForm.Items.Item("cmbProduct").Enabled = False


        uds = oForm.DataSources.UserDataSources.Add("Licensee", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100)
        oEdit = oForm.Items.Item("6").Specific
        oEdit.DataBind.SetBound(True, "", "Licensee")

        uds = oForm.DataSources.UserDataSources.Add("SAPCusNo", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 10)
        oEdit = oForm.Items.Item("8").Specific
        oEdit.DataBind.SetBound(True, "", "SAPCusNo")

        uds = oForm.DataSources.UserDataSources.Add("SAPVersn", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 14)
        oEdit = oForm.Items.Item("12").Specific
        oEdit.DataBind.SetBound(True, "", "SAPVersn")

        uds = oForm.DataSources.UserDataSources.Add("FAMVersn", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 14)
        oEdit = oForm.Items.Item("14").Specific
        oEdit.DataBind.SetBound(True, "", "FAMVersn")

        uds = oForm.DataSources.UserDataSources.Add("SuprtEnd", SAPbouiCOM.BoDataType.dt_DATE, 12)
        oEdit = oForm.Items.Item("16").Specific
        oEdit.DataBind.SetBound(True, "", "SuprtEnd")

        uds = oForm.DataSources.UserDataSources.Add("KeyExpir", SAPbouiCOM.BoDataType.dt_DATE, 12)
        oEdit = oForm.Items.Item("18").Specific
        oEdit.DataBind.SetBound(True, "", "KeyExpir")

        uds = oForm.DataSources.UserDataSources.Add("FAMCntrl", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 10)
        oEdit = oForm.Items.Item("20").Specific
        oEdit.DataBind.SetBound(True, "", "FAMCntrl")

        uds = oForm.DataSources.UserDataSources.Add("SQLKey", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 100)
        oEdit = oForm.Items.Item("10").Specific
        oEdit.DataBind.SetBound(True, "", "SQLKey")

        uds = oForm.DataSources.UserDataSources.Add("FilePath", SAPbouiCOM.BoDataType.dt_LONG_TEXT, 2000)
        oEdit = oForm.Items.Item("28").Specific
        oEdit.DataBind.SetBound(True, "", "FilePath")

        uds = oForm.DataSources.UserDataSources.Add("LicPersn", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 200)
        oEdit = oForm.Items.Item("32").Specific
        oEdit.DataBind.SetBound(True, "", "LicPersn")

        uds = oForm.DataSources.UserDataSources.Add("Accept", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 1)
        oCheck = oForm.Items.Item("36").Specific
        oCheck.DataBind.SetBound(True, "", "Accept")
        oCheck.ValOn = "Y"
        oCheck.ValOff = "N"

        uds = oForm.DataSources.UserDataSources.Add("AcceptDt", SAPbouiCOM.BoDataType.dt_DATE, 12)
        oEdit = oForm.Items.Item("33").Specific
        oEdit.DataBind.SetBound(True, "", "AcceptDt")

        'Turn Accept License buttton invisible for now
        oForm.Items.Item("37").Visible = False


        PopulateForm(oForm, PRODUCT)

        Return oForm

    End Function
    Public Sub GetFileName(ByVal oForm As SAPbouiCOM.Form, ByVal sItem As String)
        Dim sCurrentPath, sStr As String, astr As String()
        Dim oDialog As clsFileDialog

        sCurrentPath = oForm.Items.Item(sItem).Specific.value

        oDialog = New clsFileDialog("Text files (*.txt)|*.txt", "", sCurrentPath, oUtils)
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
    Public Function CheckConfigFile(ByRef sSAPNum As String, ByRef sLicName As String) As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


        If oUtils.bHANA = True Then
            sSQL = "SELECT ""Code"", IFNULL(""U_Value"", '') FROM ""@JC1_CONFIG"" WHERE ""Code"" = '_SAPNum'"
        Else
            sSQL = "select Code, isnull(U_Value, '') from [@JC1_CONFIG] where Code = '_SAPNum'"
        End If

        rs.DoQuery(sSQL)
        If rs.RecordCount = 0 Then
            oApplication.SetStatusBarMessage(Me.sMSGConfig, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
            Return False
        End If
        sSAPNum = rs.Fields.Item(1).Value

        If oUtils.bHANA = True Then
            sSQL = "SELECT ""Code"", IFNULL(""U_Value"", '') FROM ""@JC1_CONFIG"" WHERE ""Code"" = '_LicName'"
        Else
            sSQL = "select Code, isnull(U_Value, '') from [@JC1_CONFIG] where Code = '_LicName'"
        End If


        rs.DoQuery(sSQL)
        If rs.RecordCount = 0 Then
            oApplication.SetStatusBarMessage(Me.sMSGConfig, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
            Return False
        End If
        sLicName = rs.Fields.Item(1).Value

        Return True


    End Function
    Public Function GenTempLicenseKey(ByVal dtExpire As Date, ByVal sLicensee As String, ByVal sSAPCusno As String, ByVal dtAccept As Date, ByVal sLicensePerson As String, ByVal iDays As Integer) As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sName, sMSG, sLicKey As String
        Dim sSAPNum As String, sLicName As String, bOK As Boolean

        Try

            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            'Check the config table
            bOK = CheckConfigFile(sSAPNum, sLicName)
            If bOK = False Then
                Return False
            End If


            sName = sLicName
            If sName.Trim = "" Then
                oCompany.StartTransaction()
                sMSG = "Generating Temporary License Key - please wait"
                oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Medium, False)
                'Update Config
                sSQL = "UPDATE ""@JC1_CONFIG"" SET ""U_Value"" = '" & sLicensee & "' WHERE ""Code"" = '_LicName'"
                rs.DoQuery(sSQL)
                sSQL = "UPDATE ""@JC1_CONFIG"" SET ""U_Value"" = '" & sSAPCusno & "' WHERE ""Code"" = '_SAPNum'"
                rs.DoQuery(sSQL)

                sLicKey = CreateTempLicenseKey(dtExpire, sLicensee, sSAPCusno, dtAccept, sLicensePerson, iDays)

                sSQL = "INSERT INTO ""@JC1_LICENSE"" (""Code"", ""Name"", ""U_LicenKey"") VALUES ('" & PRODUCT.Trim & "', '" & PRODUCT.Trim & "', '" & sLicKey & "')"
                rs.DoQuery(sSQL)

                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)

                sMSG = "CIS Connector - Demo License created.   Key will expire on " & dtExpire.ToShortDateString & ".  Contact your SAP Partner to get a Permanent License Key"
                oApplication.MessageBox(sMSG)
                oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Medium, False)

            Else
                'DEMO, Other type of license
                'Error?
                oApplication.MessageBox(sMSGConfig)
                oApplication.SetStatusBarMessage(sMSGConfig, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
                Return False
            End If


            oUtils.sVersion = "A" 'Advanced is default for demo version

            Return True

        Catch ex As Exception
            Try
                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
            Catch
            End Try
            sMSG = "CIS Connector Terminated. " & ex.Message
            oApplication.SetStatusBarMessage(sMSGConfig, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
            Return False

        End Try


    End Function
    Public Function CreateTempLicenseKey(ByRef dtExpire As Date, ByVal sLicensee As String, ByVal sSAPCusNo As String, ByVal dtAccept As Date, ByVal sLicensePerson As String, ByVal iDays As Integer) As String
        Dim oFormUser As SAPbouiCOM.Form, sb As New System.Text.StringBuilder
        Dim sTab As String, sKey, sEncryptedKey, sDecryptedKey As String
        Dim sControlNum, sSQLKey, sSAPVersion, sFAMVers As String
        Dim dtSupThru, dtKeyIssue, dtKeyExpire

        sControlNum = Microsoft.VisualBasic.Format(Now, "ssfff")
        '

        sSQLKey = oSecurity.GetSQLServerKey(oCompany)

        sSAPVersion = oSecurity.GetCompanyVersion(oCompany.Version)
        sFAMVers = "A "
        dtKeyIssue = Now
        dtSupThru = DateAdd(DateInterval.Day, iDays, dtKeyIssue)
        dtKeyExpire = dtSupThru
        dtExpire = dtKeyExpire

        sEncryptedKey = oSecurity.AssembleAndEncryptKey(PRODUCT, sLicensee, sSAPCusNo, sControlNum, sSQLKey, sSAPVersion, sFAMVers, dtSupThru, dtKeyIssue, dtKeyExpire, sLicensePerson, dtAccept, oCompany.UserName)

        sDecryptedKey = oSecurity.DecryptData(sEncryptedKey)

        Return sEncryptedKey

    End Function
    Public Sub SBO_Appln_ItemEvent(ByVal oForm As SAPbouiCOM.Form, ByVal pval As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim sVal, sDate As String, uds As SAPbouiCOM.UserDataSource

        Try
            oForm = oApplication.Forms.Item(pval.FormUID)
        Catch
            Exit Sub

        End Try

        If pval.Before_Action = False And pval.InnerEvent = False Then
            If pval.EventType = SAPbouiCOM.BoEventTypes.et_VALIDATE Then
                If pval.ItemUID = "6" Or pval.ItemUID = "8" Then
                    oForm.Items.Item("tKey").Specific.value = ""
                End If

            ElseIf pval.EventType = SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED Then
                If pval.ItemUID = "bGen" Then
                    If FormValidation(oForm, BubbleEvent) = False Then
                        Exit Sub
                    End If

                    CreateLicenseRequestKey(oForm)

                ElseIf pval.ItemUID = "bImport" Then
                    ImportLicense(oForm, oForm.Items.Item("28").Specific.value)
                ElseIf pval.ItemUID = "bFileLook" Then
                    GetFileName(oForm, "28")
                ElseIf pval.ItemUID = "36" Then 'Check box "Accept"
                    uds = oForm.DataSources.UserDataSources.Item("Accept")
                    sVal = uds.Value

                    If sVal = "Y" Then
                        sDate = Microsoft.VisualBasic.Format(Now, "yyyyMMdd")
                        oForm.DataSources.UserDataSources.Item("AcceptDt").Value = sDate
                    Else
                        oForm.DataSources.UserDataSources.Item("AcceptDt").Value = ""
                    End If

                ElseIf pval.ItemUID = "37" Then 'Accept License Button

                    If FormValidation(oForm, BubbleEvent) = False Then
                        Exit Sub
                    End If

                    'AcceptLicense(oForm)

                End If
            End If


        End If


        If pval.Before_Action = True Then

            If pval.EventType = SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD Then

                'if the form has been run due to a license failure then close the app if not licensed

                uds = oForm.DataSources.UserDataSources.Item("LiceChck")
                If uds.Value = "Normal" Then
                    'do nothing = just proceed
                ElseIf uds.Value = "LicenseAgreement" Then
                    'Shut Down - License not accepted
                    System.Windows.Forms.Application.Exit()
                ElseIf uds.Value = "LicenseCheck" Then
                    'Shut Down - License not valid or expired
                    System.Windows.Forms.Application.Exit()
                End If
                Dim Locale As String = System.Threading.Thread.CurrentThread.CurrentCulture.Name ' & Locale

                oApplication.SetStatusBarMessage(sLoadMessage & Locale, SAPbouiCOM.BoMessageTime.bmt_Short, False)


            End If


        End If


    End Sub
    Private Function FormValidation(ByVal oForm As SAPbouiCOM.Form, ByRef BubbleEvent As Boolean)
        Dim sval As String


        sval = oForm.DataSources.UserDataSources.Item("Accept").Value '"Accept"
        If sval.Trim = "" Or sval.Trim = "N" Then
            oApplication.SetStatusBarMessage("Please check 'Accept' to accept license agreement", SAPbouiCOM.BoMessageTime.bmt_Short, True)
            BubbleEvent = False
            Return False

        End If
        sval = oForm.DataSources.UserDataSources.Item("Licensee").Value '"Licensee"
        If sval.Trim = "" Then
            oApplication.SetStatusBarMessage("Licensee required!", SAPbouiCOM.BoMessageTime.bmt_Short, True)
            BubbleEvent = False
            oForm.Items.Item("6").Click(SAPbouiCOM.BoCellClickType.ct_Regular)
            Return False
        End If
        sval = oForm.DataSources.UserDataSources.Item("SAPCusNo").Value '"SAPCusNo"
        If sval.Trim = "" Then
            oApplication.SetStatusBarMessage("SAP Customer Number required!", SAPbouiCOM.BoMessageTime.bmt_Short, True)
            BubbleEvent = False
            oForm.Items.Item("8").Click(SAPbouiCOM.BoCellClickType.ct_Regular)
            Return False
        End If
        sval = oForm.DataSources.UserDataSources.Item("LicPersn").Value '"LicPersn"
        If sval.Trim = "" Then
            oApplication.SetStatusBarMessage("Licensee person's (your) name required!", SAPbouiCOM.BoMessageTime.bmt_Short, True)
            BubbleEvent = False
            oForm.Items.Item("32").Click(SAPbouiCOM.BoCellClickType.ct_Regular)
            Return False
        End If

        Return True

    End Function
    'Private Function AcceptLicense(ByVal oForm As SAPbouiCOM.Form)
    '    Dim uds As SAPbouiCOM.UserDataSource
    '    Dim sVal, sLicensee, sSAPCusNo, sLicPersn, sUser, sTname As String
    '    Dim dtAccept, dtExpire As Date, bOK As Boolean


    '    Try
    '        sLicensee = oForm.DataSources.UserDataSources.Item("Licensee").Value '"Licensee"
    '        sSAPCusNo = oForm.DataSources.UserDataSources.Item("SAPCusNo").Value '"SAPCusNo"
    '        sLicPersn = oForm.DataSources.UserDataSources.Item("LicPersn").Value '"LicPersn"
    '        dtAccept = oForm.DataSources.UserDataSources.Item("AcceptDt").Value
    '        dtExpire = DateAdd(DateInterval.Day, 30, dtAccept)

    '        GenTempLicenseKey(dtExpire, sLicensee, sSAPCusNo, dtAccept, sLicPersn, 30)

    '        bOK = objFA.FullInitialization
    '        If bOK Then

    '            uds = oForm.DataSources.UserDataSources.Item("LiceChck")
    '            uds.Value = "Normal"
    '            objFA.objSBOAPI.ConfigureMenu()
    '            objFA.objSBOAPI.objApplication.SetStatusBarMessage("Addon connected successfully", SAPbouiCOM.BoMessageTime.bmt_Short, False)
    '        Else
    '            objFA.objSBOAPI.objApplication.SetStatusBarMessage("License Failure - disconnecting CIS Connector.", SAPbouiCOM.BoMessageTime.bmt_Short, False)
    '            oForm.Close()
    '            System.Windows.Forms.Application.Exit()
    '        End If


    '    Catch ex As Exception
    '        objFA.objSBOAPI.objApplication.SetStatusBarMessage("License Failure - disconnecting CIS Connector.", SAPbouiCOM.BoMessageTime.bmt_Short, False)
    '        oForm.Close()
    '        System.Windows.Forms.Application.Exit()
    '    End Try



    'End Function
    Private Function GetLicenseText(ByVal oForm As SAPbouiCOM.Form)
        Dim oEdit As SAPbouiCOM.EditText
        Dim sr As System.IO.StreamReader, sFilePath, sText As String

        oEdit = oForm.Items.Item("34").Specific
        sFilePath = "LicenseText.txt"

        sr = New System.IO.StreamReader(sFilePath)
        sText = sr.ReadToEnd()

        oEdit.Value = sText

    End Function
    Private Function ImportLicense(ByVal oForm As SAPbouiCOM.Form, ByVal sFilePath As String) As Boolean
        Dim sr As System.IO.StreamReader, sEncryptedNewKey As String, sDecryptedNewKey As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        Dim sCurrentKey, sLicensee, sSAPCusNo As String, sMSG, sSAPNum, sLicenseName, sLicenseePerson As String
        Dim sDecryptedKey, sSAPUser As String
        Dim sProductField, sControlNum, sSQLKey, sSAPVersion, sFAMVers, sControlNum1, sSQLKey1 As String
        Dim dtSupThru, dtKeyIssue, dtKeyExpire, dtToday, dtAccept As Date, bOK As Boolean

        If sFilePath.Trim = "" Then
            Return False
        End If

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sr = New System.IO.StreamReader(sFilePath)
        sEncryptedNewKey = sr.ReadLine
        sr.Close()

        sSQLKey1 = oForm.Items.Item("10").Specific.value
        sControlNum1 = oForm.Items.Item("20").Specific.value

        sDecryptedNewKey = oSecurity.DecryptData(sEncryptedNewKey)

        oSecurity.BreakOutKeyFields(sDecryptedNewKey, sProductField, sLicensee, sSAPCusNo, sControlNum, sSQLKey, sSAPVersion, sFAMVers, dtSupThru, dtKeyIssue, dtKeyExpire, sLicenseePerson, dtAccept, sSAPUser)

        If sControlNum1 <> sControlNum Or sSQLKey1 <> sSQLKey Then
            sMSG = "New License Key does not match Control information.  Contact your SAP Business One Partner for resolution"
            oApplication.MessageBox(sMSG)
            oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            Return False

        Else
            bOK = CheckConfigFile(sSAPNum, sLicenseName)

            If bOK = False Then
                sMSG = "CIS Connector - missing configuration record for license import!"
                oApplication.MessageBox(sMSG)
                oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                Return False
            End If

            If sLicenseName <> sLicensee Then
                If sLicenseName.ToUpper = "DEMO" Then
                    'OK to proceed
                Else
                    sMSG = "CIS Connector New License Key does not match Licensee Name.  Contact your SAP Business One Partner for resolution"
                    oApplication.MessageBox(sMSG)
                    oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                    Return False
                End If

            End If

            If sSAPNum <> sSAPCusNo Then

                If sSAPNum = "999999" Then
                    'OK to proceed
                Else
                    sMSG = "CIS Connector New License Key does not match SAP Client Number.  Contact your SAP Business One Partner for resolution"
                    oApplication.MessageBox(sMSG)
                    oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                    Return False
                End If

            End If

        End If

        'Everything OK so Update
        Try

            oCompany.StartTransaction()



            'Update Config
            sSQL = "UPDATE ""@JC1_CONFIG"" SET ""U_Value"" = '" & sLicensee & "' WHERE ""Code"" = '_LicName'"
            rs.DoQuery(sSQL)

            sSQL = "UPDATE ""@JC1_CONFIG"" SET ""U_Value"" = '" & sSAPCusNo & "' WHERE ""Code"" = '_SAPNum'"
            rs.DoQuery(sSQL)

            'Update License
            sSQL = "UPDATE ""@JC1_LICENSE"" "
            sSQL &= " SET ""U_LicenKey"" = '" & sEncryptedNewKey & "'"
            sSQL &= " WHERE ""Code"" = '" & sProductField & "'"
            rs.DoQuery(sSQL)

            oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)
            PopulateForm(oForm, sProductField)

            'if the form has been run due to a license failure then configure the menu
            'Dim uds As SAPbouiCOM.UserDataSource
            'uds = oForm.DataSources.UserDataSources.Item("LiceChck")
            'If uds.Value = "Y" Then
            '    objFA.objSBOAPI.ConfigureMenu()
            '    uds.Value = "N"
            'End If

            sMSG = "License Imported Successfully."
            oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, False)
            oApplication.MessageBox(sMSG)



            Return True

        Catch ex As Exception
            Try
                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
            Catch
            End Try

            Throw ex


        End Try


    End Function
    Private Sub CreateLicenseRequestKey(ByVal oForm As SAPbouiCOM.Form)
        Dim sCurrentKey, sLicensee, sSAPCusNo As String, sMSG As String
        Dim sDecryptedKey, sDate As String
        Dim sProductField, sControlNum, sSQLKey, sSAPVersion, sFAMVers As String
        Dim dtSupThru, dtKeyIssue, dtKeyExpire, dtToday, dtAccept As Date
        Dim sEncryptedKey As String
        Dim sLicenseeNew, sSAPCusNoNew, sSAPVersionNew, sSQLKeyNew, sLicenseePerson, sSAPUser As String
        Dim dtYesterday As Date, oEdit As SAPbouiCOM.EditText

        'Create the requested as expired yesterday so that it cannot be used as a license key
        dtYesterday = DateAdd(DateInterval.Day, -1, Now)

        oEdit = oForm.Items.Item("tCurrKey").Specific
        sEncryptedKey = oEdit.Value
        sDecryptedKey = oSecurity.DecryptData(sEncryptedKey)

        sLicenseeNew = oForm.Items.Item("6").Specific.value
        sSAPCusNoNew = oForm.Items.Item("8").Specific.value
        sSAPVersionNew = oForm.Items.Item("12").Specific.value
        sSQLKeyNew = oForm.Items.Item("10").Specific.value

        If sLicenseeNew.Trim = "" Or sSAPCusNoNew.Trim = "" Then
            sMSG = "Error! Licensee and SAP Customer Nbr are required!"
            oApplication.MessageBox(sMSG)
            oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            Exit Sub

        End If

        oSecurity.BreakOutKeyFields(sDecryptedKey, sProductField, sLicensee, sSAPCusNo, sControlNum, sSQLKey, sSAPVersion, sFAMVers, dtSupThru, dtKeyIssue, dtKeyExpire, sLicenseePerson, dtAccept, sSAPUser)


        sLicenseePerson = oForm.Items.Item("32").Specific.value
        sDate = oForm.Items.Item("33").Specific.value
        sDate = oUtils.BOdate(sDate)
        dtAccept = sDate
        sEncryptedKey = oSecurity.AssembleAndEncryptKey(sProductField, sLicenseeNew, sSAPCusNoNew, sControlNum, sSQLKeyNew, sSAPVersionNew, sFAMVers, dtSupThru, dtKeyIssue, dtYesterday, sLicenseePerson, dtAccept, oCompany.UserName)

        sDecryptedKey = ""

        sDecryptedKey = oSecurity.DecryptData(sEncryptedKey)


        oForm.Items.Item("tKey").Specific.value = sEncryptedKey



    End Sub
    Private Sub PopulateForm(ByVal oForm As SAPbouiCOM.Form, ByVal sProduct As String)
        Dim sDecryptedKey As String
        Dim sProductField, sControlNum, sSQLKey, sSAPVersion, sFAMVers As String
        Dim sLicenseeName, sLicenseePerson As String, sSAPCusNo As String, oCheckbox As SAPbouiCOM.CheckBox
        Dim dtSupThru, dtKeyIssue, dtKeyExpire, dtToday, dtAccept As Date
        Dim sEncryptedKey, sMode, sSAPUser As String
        Dim uds As SAPbouiCOM.UserDataSource, sFAMVersionDescription As String


        Try

            oForm.Freeze(True)

            GetLicenseText(oForm)

            sMode = oForm.DataSources.UserDataSources.Item("LiceChck").Value
            oCheckbox = oForm.Items.Item("36").Specific
            oCheckbox.Checked = False

            If sMode = "LicenseAgreement" Then
                'prepare to get license acceptance.
                sLicenseeName = ""
                oForm.Items.Item("6").Enabled = True
                oForm.Items.Item("8").Enabled = True
                oForm.Items.Item("32").Enabled = True
                oForm.Items.Item("36").Enabled = True



            Else 'Populate form from stored key

                sEncryptedKey = GetLicenseKey(sProduct)
                sDecryptedKey = oSecurity.DecryptData(sEncryptedKey)

                oSecurity.BreakOutKeyFields(sDecryptedKey, sProductField, sLicenseeName, sSAPCusNo, sControlNum, sSQLKey, sSAPVersion, sFAMVers, dtSupThru, dtKeyIssue, dtKeyExpire, sLicenseePerson, dtAccept, sSAPUser)


                oForm.Items.Item("28").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

                If sLicenseeName = "DEMO" Then
                    sLicenseeName = ""
                    oForm.Items.Item("6").Enabled = True
                    oForm.Items.Item("8").Enabled = True
                    'oForm.Items.Item("32").Enabled = True
                    'oForm.Items.Item("36").Enabled = True
                    oCheckbox.Checked = False
                Else
                    oForm.Items.Item("6").Enabled = False
                    oForm.Items.Item("8").Enabled = False
                    'oForm.Items.Item("32").Enabled = False
                    'oForm.Items.Item("36").Enabled = False
                    oCheckbox.Checked = True
                End If

                If sSAPCusNo = "999999" Then
                    sSAPCusNo = ""
                End If

                Select Case sFAMVers
                    Case "A"
                        sFAMVersionDescription = "Advanced"
                    Case "S"
                        sFAMVersionDescription = "Standard"
                    Case "B"
                        sFAMVersionDescription = "Basic"
                End Select


                oForm.Items.Item("6").Specific.value = sLicenseeName
                oForm.Items.Item("8").Specific.value = sSAPCusNo
                oForm.Items.Item("12").Specific.value = oSecurity.GetCompanyVersion(oCompany.Version)
                oForm.Items.Item("14").Specific.value = sFAMVersionDescription
                oForm.Items.Item("16").Specific.value = Microsoft.VisualBasic.Format(dtSupThru, "yyyyMMdd")
                oForm.Items.Item("18").Specific.value = Microsoft.VisualBasic.Format(dtKeyExpire, "yyyyMMdd")
                oForm.Items.Item("tCurrKey").Specific.value = sEncryptedKey
                oForm.Items.Item("20").Specific.value = sControlNum
                oForm.Items.Item("10").Specific.value = oSecurity.GetSQLServerKey(oCompany)
                oForm.Items.Item("32").Specific.value = sLicenseePerson
                oForm.Items.Item("33").Specific.value = Microsoft.VisualBasic.Format(dtAccept, "yyyyMMdd")



                oForm.Items.Item("tKey").Specific.value = ""

            End If

            oCheckbox = oForm.Items.Item("36").Specific
            oCheckbox.Checked = False



        Catch ex As Exception
            Throw ex
        Finally
            oForm.Freeze(False)
        End Try


    End Sub
    Public Function LicenseCheck(Optional bWCF As Boolean = False) As Boolean


        Dim bOK As Boolean, sKey As String, dtExpire As Date

        sKey = GetLicenseKey(PRODUCT)


        If sKey = "" Then
            If bWCF = True Then
                'Do not generate key for the Windows Service - only the add-on
                bOK = False
                Return bOK

            Else
                'Generate Temp License Key for Add-ON
                bOK = Me.GenTempLicenseKey(dtExpire, "DEMO", "999999", Now, oUtils.oCompany.UserName, 30)
            End If

            '


        Else
            'Validate existing license key
            bOK = ValidateLicenseKey(PRODUCT, sKey, bWCF)

        End If


        Return bOK

        'If bOK = False Then
        '    System.Windows.Forms.Application.Exit()
        'End If


    End Function
    Private Function ValidateLicenseKey(ByVal sProduct As String, ByRef sKey As String, Optional bWCF As Boolean = False) As Boolean
        Dim sDecryptedKey As String, sLicenseFields() As String
        Dim sProductField, sControlNum, sSQLKey, sSAPVersion, sFAMVers As String
        Dim sLicenseeName, sLicenseePerson As String, sSAPCusNo As String
        Dim dtSupThru, dtKeyIssue, dtKeyExpire, dtToday, dtAccept As Date
        Dim rs As SAPbobsCOM.Recordset, sSQL, sMSG As String
        Dim bOK As Boolean
        Dim sProductField1, sControlNum1, sSQLKey1, sSAPVersion1, sFAMVers1 As String
        Dim sLicenseeName1 As String, sSAPCusNo1, sSAPUser As String, dtExpire As Date
        Dim dtSupThru1, dtKeyIssue1, dtKeyExpire1, iDays As Integer

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        'Get config data
        bOK = CheckConfigFile(sSAPCusNo1, sLicenseeName1)
        If bOK = False Then
            Return False
        End If

        'Get Server Key
        sSQLKey1 = oSecurity.GetSQLServerKey(oCompany)

        sSAPVersion1 = oSecurity.GetCompanyVersion(oCompany.Version)

        dtToday = Now

        If 1 = 2 Then
            dtToday = "3000-12-31"
            dtToday = "2099-12-31"
            dtToday = "2099-05-20"
        End If

        sDecryptedKey = oSecurity.DecryptData(sKey)

        oSecurity.BreakOutKeyFields(sDecryptedKey, sProductField, sLicenseeName, sSAPCusNo, sControlNum, sSQLKey, sSAPVersion, sFAMVers, dtSupThru, dtKeyIssue, dtKeyExpire, sLicenseePerson, dtAccept, sSAPUser)

        'If sFAMVers.Trim = "dv" Or sFAMVers.Trim = "Advanced" Then 'in some cases the value might be wrong in the license key
        oUtils.sVersion = "A"
        'Else
        'ClsSBO.sFAMVersion = sFAMVers.Trim
        'End If


        'Do license Checking
        If sLicenseeName <> sLicenseeName1 _
          Or sSAPCusNo <> sSAPCusNo1 _
          Or sSQLKey <> sSQLKey1 Then

            If sLicenseeName1 = "DEMO" Then
                sMSG = "CIS Connector Invalid License Key – Import Valid Key or Exit."
                PostMessage(sMSG, bWCF, True)
                Return False
            Else
                If bWCF Then
                    sMSG = "Invalid License Key - Run Addon in B1 Client!"
                    PostMessage(sMSG, bWCF, True)
                    Return False
                Else
                    sSQL = "DELETE FROM ""@JC1_LICENSE"""
                    rs.DoQuery(sSQL)
                    sSQL = "UPDATE ""@JC1_CONFIG"" SET ""U_Value"" = '' WHERE ""Code"" IN ('_LicName','_SAPNum')"
                    rs.DoQuery(sSQL)
                    dtExpire = DateAdd(DateInterval.Day, 5, Now)
                    bOK = GenTempLicenseKey(dtExpire, "DEMO", "999999", Now, oCompany.UserName, 5)
                    Return True
                End If


            End If

        ElseIf sSAPVersion <> sSAPVersion1 Then
            'sMSG = "Error! This version of CIS Connector is not compatible with your SAP Version.  Please contact your SAP Partner to obtain an updated version of CIS Connector and a new License Key.  Import Valid Key or Exit"
            'ClsSBO.objApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
            'ClsSBO.objApplication.MessageBox(sMSG)
            'Return False
        ElseIf dtKeyExpire < dtToday Then
            sMSG = "Your License Key for CIS Connector has expired. Please contact your SAP Partner to obtain a License Key. Import Valid Key or Exit"
            PostMessage(sMSG, bWCF, False)
        ElseIf dtKeyExpire >= dtToday Then
            If sLicenseeName1 = "DEMO" Then
                sMSG = "Warning! Your CIS Connector Demo License Key will expire on " & dtKeyExpire.ToString("dd-MMM-yyyy") & ".  The CIS Connector add-on will not load after the Demo Expiration date.  Contact your SAP Partner to get a permanent License Key"
                PostMessage(sMSG, bWCF, False)
            Else
                iDays = DateDiff(DateInterval.Day, dtToday, dtKeyExpire)
                If iDays <= 30 Then
                    sMSG = "Warning! Your License Key for CIS Connector will expire in " & iDays.ToString & " days.  The CIS Connector add-on will not load after the License Expiration Date. Please contact your SAP Partner to obtain a permanent License Key"
                    PostMessage(sMSG, bWCF, False)
                End If
            End If

        End If

        If dtSupThru < dtToday Then
            sMSG = "Warning! Your CIS Connector Maintenance Agreement has expired.  Not staying current with the CIS Connector application can cause improper functioning.  Contact your SAP Partner to renew your maintenance contract and to obtain a current License Key"
            PostMessage(sMSG, bWCF, False)
        ElseIf dtSupThru >= dtToday Then
            iDays = DateDiff(DateInterval.Day, dtToday, dtSupThru)
            If iDays <= 30 Then
                sMSG = "Warning Your CIS Connector Maintenance Agreement will expire in " & iDays.ToString & " days.  Not staying current with the CIS Connector application can cause improper functioning.  Contact your SAP Partner to renew your maintenance contract and to obtain a current License Key."
                PostMessage(sMSG, bWCF, False)
            End If
        End If

        'Select Case sFAMVers
        '    Case "Basic"

        '        DeleteBookSetup(1)
        '        DisableAdvancedOptions(sFAMVers)
        '    Case "Standard"

        '        DeleteBookSetup(2)
        '        DisableAdvancedOptions(sFAMVers)
        'End Select


        Return True

    End Function
    Private Function PostMessage(sMSG As String, bWCF As Boolean, bError As Boolean)

        If bWCF = False Then
            oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
            oApplication.MessageBox(sMSG)
        Else
            If bError Then
                Dim ex As New Exception(sMSG)
                Throw ex
            End If
        End If



    End Function
    Public Function GetLicenseKey(ByVal sProduct As String) As String

        Dim rs As SAPbobsCOM.Recordset, sSQL As String, bOK As Boolean, sKey As String
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""Code"" AS ""Product"", ""U_LicenKey"" AS ""License"" FROM ""@JC1_LICENSE"" WHERE ""Code"" = '" & sProduct & "'"
        rs.DoQuery(sSQL)

        If rs.RecordCount = 0 Then
            sKey = ""

        Else

            sKey = rs.Fields.Item(1).Value
        End If

        System.Runtime.InteropServices.Marshal.ReleaseComObject(rs)
        GC.Collect()


        Return sKey

    End Function

    Public Function UDOLicense(ByVal strUDO As String, _
                            ByVal strDesc As String, _
                                ByVal strTable As String, _
                                    ByVal intFind As Integer, _
                                        Optional ByVal strCode As String = "", _
                                            Optional ByVal strName As String = "") As Boolean

        Dim oUserObjects As SAPbobsCOM.UserObjectsMD
        Dim lngRet As Long

        Try
            oUserObjects = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserObjectsMD)

            If oUserObjects.GetByKey(strUDO) = 0 Then

                oUserObjects.CanCancel = SAPbobsCOM.BoYesNoEnum.tYES
                oUserObjects.CanClose = SAPbobsCOM.BoYesNoEnum.tYES
                oUserObjects.CanCreateDefaultForm = SAPbobsCOM.BoYesNoEnum.tNO
                oUserObjects.CanDelete = SAPbobsCOM.BoYesNoEnum.tYES
                oUserObjects.CanFind = SAPbobsCOM.BoYesNoEnum.tYES


                oUserObjects.CanLog = SAPbobsCOM.BoYesNoEnum.tNO
                oUserObjects.LogTableName = ""
                oUserObjects.CanYearTransfer = SAPbobsCOM.BoYesNoEnum.tNO
                oUserObjects.ExtensionName = ""

                oUserObjects.ManageSeries = SAPbobsCOM.BoYesNoEnum.tNO
                oUserObjects.Code = strUDO
                oUserObjects.Name = strDesc
                oUserObjects.ObjectType = SAPbobsCOM.BoUDOObjType.boud_MasterData
                oUserObjects.TableName = strTable



                If oUserObjects.CanFind = 1 Then
                    oUserObjects.FindColumns.ColumnAlias = "Code"
                    oUserObjects.FindColumns.ColumnDescription = "Product"
                    oUserObjects.FindColumns.Add()

                End If

                If oUserObjects.Add() <> 0 Then
                    MsgBox(oCompany.GetLastErrorDescription)
                    MsgBox("Error adding UDO License")
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oUserObjects)
                    oUserObjects = Nothing
                    Return False
                End If

                System.Runtime.InteropServices.Marshal.ReleaseComObject(oUserObjects)
                oUserObjects = Nothing

                Return True
            End If
        Catch ex As Exception
            Throw ex
        Finally
            oUserObjects = Nothing
            GC.Collect()
        End Try

    End Function
#End Region





End Class
