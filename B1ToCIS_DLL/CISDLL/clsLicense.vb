Public Class clsLicense

    Public sMSGConfig As String = "B1 Fixed Assets Terminating - Incorrect License Configuration. Re-Import your license file or contact your SAP Partner to get a permanent License Key"


#Region "User Defined Objects For Licensing"
    '***************************************************************************************
    'Type		            :   Function     
    'Name               	:	UDO
    'Parameter          	:   UDO as string, Description as string, Table as string, 
    '                           Find as integer, Code as string, Name as string
    'Return Value       	:	Boolean
    'Author             	:	Satish.B.
    'Created Date       	:	26/04/2006
    'Last Modified By	    :	
    'Modified Date        	:	
    'Purpose             	:	To incorporate the property of User Defined Objects.
    '****************************************************************************************

    Public Function FormLoad(Optional ByVal sMode As String = "Normal")
        Dim oForm As SAPbouiCOM.Form, uds As SAPbouiCOM.UserDataSource, oEdit As SAPbouiCOM.EditText
        Dim oCombo As SAPbouiCOM.ComboBox, oCheck As SAPbouiCOM.CheckBox
        Dim bLicenseCheck As Boolean
        Dim bFormOpen As Boolean

        oForm = ClsSBO.LoadForm("License.xml", "B1FAM_FA_License", bFormOpen)
        If bFormOpen Then Exit Function

        uds = oForm.DataSources.UserDataSources.Add("LiceChck", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 30)
        uds.Value = sMode


        uds = oForm.DataSources.UserDataSources.Add("Product", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 8)
        oCombo = oForm.Items.Item("cmbProduct").Specific
        oCombo.DataBind.SetBound(True, "", "Product")
        oCombo.ValidValues.Add("FAM", "FAM")
        oCombo.Select("FAM", SAPbouiCOM.BoSearchKey.psk_ByValue)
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


        PopulateForm(oForm, "FAM")

    End Function
    Private Sub GetFileName(ByVal oForm As SAPbouiCOM.Form, ByVal sItem As String)
        Dim sCurrentPath, sStr As String, astr As String()
        Dim oDialog As clsFileDialog

        sCurrentPath = oForm.Items.Item(sItem).Specific.value

        oDialog = New clsFileDialog("Text files (*.txt)|*.txt", "", sCurrentPath)
        oDialog.ShowFolderBrowser()
        Try
            If oDialog.OpenFileName.Length > 0 Then
                astr = oDialog.OpenFileName.Split("\")
                sStr = astr(astr.Length - 1)
                Dim sMsg As String
                Try
                    oForm.Items.Item(sItem).Specific.value = oDialog.OpenFileName
                Catch
                End Try
            End If
        Catch
        End Try

    End Sub
    Public Shared Function CheckConfigFile(ByRef sSAPNum As String, ByRef sLicName As String) As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


        If ClsSBO.bHANA = True Then
            sSQL = "SELECT ""Code"", IFNULL(""U_Value"", '') FROM ""@B1FAM_FA_CONFIG"" WHERE ""Code"" = '_SAPNum'"
        Else
            sSQL = "select Code, isnull(U_Value, '') from [@B1FAM_FA_CONFIG] where Code = '_SAPNum'"
        End If

        rs.DoQuery(sSQL)
        If rs.RecordCount = 0 Then
            ClsSBO.objApplication.SetStatusBarMessage(ClsSBO.objLicense.sMSGConfig, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
            Return False
        End If
        sSAPNum = rs.Fields.Item(1).Value

        If ClsSBO.bHANA = True Then
            sSQL = "SELECT ""Code"", IFNULL(""U_Value"", '') FROM ""@B1FAM_FA_CONFIG"" WHERE ""Code"" = '_LicName'"
        Else
            sSQL = "select Code, isnull(U_Value, '') from [@B1FAM_FA_CONFIG] where Code = '_LicName'"
        End If


        rs.DoQuery(sSQL)
        If rs.RecordCount = 0 Then
            ClsSBO.objApplication.SetStatusBarMessage(ClsSBO.objLicense.sMSGConfig, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
            Return False
        End If
        sLicName = rs.Fields.Item(1).Value

        Return True


    End Function
    Public Shared Function GenTempLicenseKey(ByVal dtExpire As Date, ByVal sLicensee As String, ByVal sSAPCusno As String, ByVal dtAccept As Date, ByVal sLicensePerson As String, ByVal iDays As Integer) As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sName, sMSG, sLicKey As String
        Dim sSAPNum As String, sLicName As String, bOK As Boolean

        Try

            rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            'Check the config table
            bOK = clsLicense.CheckConfigFile(sSAPNum, sLicName)
            If bOK = False Then
                Return False
            End If


            sName = sLicName
            If sName.Trim = "" Then
                ClsSBO.oCompany.StartTransaction()
                sMSG = "FAMe - Generating Temporary License Key - please wait"
                ClsSBO.objApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Medium, False)
                'Update Config
                sSQL = "UPDATE ""@B1FAM_FA_CONFIG"" SET ""U_Value"" = '" & sLicensee & "' WHERE ""Code"" = '_LicName'"
                rs.DoQuery(sSQL)
                sSQL = "UPDATE ""@B1FAM_FA_CONFIG"" SET ""U_Value"" = '" & sSAPCusno & "' WHERE ""Code"" = '_SAPNum'"
                rs.DoQuery(sSQL)

                sLicKey = CreateTempLicenseKey(dtExpire, sLicensee, sSAPCusno, dtAccept, sLicensePerson, iDays)

                sSQL = "INSERT INTO ""@B1FAM_FA_LICENSE"" (""Code"", ""Name"", ""U_LicenKey"") VALUES ('FAM', 'FAM', '" & sLicKey & "')"
                rs.DoQuery(sSQL)

                ClsSBO.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)

                sMSG = "B1 Fixed Assets - Demo License created.   Key will expire on " & dtExpire.ToShortDateString & ".  Contact your SAP Partner to get a Permanent License Key"
                ClsSBO.objApplication.MessageBox(sMSG)
                ClsSBO.objApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Medium, False)

            Else
                'DEMO, Other type of license
                'Error?
                ClsSBO.objApplication.MessageBox(ClsSBO.objLicense.sMSGConfig)
                ClsSBO.objApplication.SetStatusBarMessage(ClsSBO.objLicense.sMSGConfig, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
                Return False
            End If


            ClsSBO.sFAMVersion = "A" 'Advanced is default for demo version

            Return True

        Catch ex As Exception
            Try
                ClsSBO.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
            Catch
            End Try
            sMSG = "B1 Fixed Assets Terminated. " & ex.Message
            ClsSBO.objApplication.SetStatusBarMessage(ClsSBO.objLicense.sMSGConfig, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
            Return False

        End Try


    End Function
    Public Shared Function CreateTempLicenseKey(ByRef dtExpire As Date, ByVal sLicensee As String, ByVal sSAPCusNo As String, ByVal dtAccept As Date, ByVal sLicensePerson As String, ByVal iDays As Integer) As String
        Dim oFormUser As SAPbouiCOM.Form, sb As New System.Text.StringBuilder
        Dim sTab As String, sKey, sEncryptedKey, sDecryptedKey As String
        Dim sFAMCntrl, sSQLKey, sSAPVersion, sFAMVers As String
        Dim dtSupThru, dtKeyIssue, dtKeyExpire

        sFAMCntrl = Microsoft.VisualBasic.Format(Now, "ssfff")
        '

        sSQLKey = clsScrSecurity.GetSQLServerKey(ClsSBO.oCompany)

        sSAPVersion = clsScrSecurity.GetCompanyVersion(ClsSBO.oCompany.Version)
        sFAMVers = "A "
        dtKeyIssue = Now
        dtSupThru = DateAdd(DateInterval.Day, iDays, dtKeyIssue)
        dtKeyExpire = dtSupThru
        dtExpire = dtKeyExpire

        sEncryptedKey = clsScrSecurity.AssembleAndEncryptKey("FAM", sLicensee, sSAPCusNo, sFAMCntrl, sSQLKey, sSAPVersion, sFAMVers, dtSupThru, dtKeyIssue, dtKeyExpire, sLicensePerson, dtAccept, ClsSBO.oCompany.UserName)

        sDecryptedKey = clsScrSecurity.DecryptData(sEncryptedKey)

        Return sEncryptedKey

    End Function
    Public Sub SBO_Appln_ItemEvent(ByVal oForm As SAPbouiCOM.Form, ByVal pval As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim sVal, sDate As String, uds As SAPbouiCOM.UserDataSource

        Try
            oForm = ClsSBO.objApplication.Forms.Item(pval.FormUID)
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

                objFA.objSBOAPI.objApplication.SetStatusBarMessage(ClsSBO.sLoadMessage & Locale, SAPbouiCOM.BoMessageTime.bmt_Short, False)


            End If


        End If


    End Sub
    Private Function FormValidation(ByVal oForm As SAPbouiCOM.Form, ByRef BubbleEvent As Boolean)
        Dim sval As String


        sval = oForm.DataSources.UserDataSources.Item("Accept").Value '"Accept"
        If sval.Trim = "" Or sval.Trim = "N" Then
            ClsSBO.objApplication.SetStatusBarMessage("Please check 'Accept' to accept license agreement", SAPbouiCOM.BoMessageTime.bmt_Short, True)
            BubbleEvent = False
            Return False

        End If
        sval = oForm.DataSources.UserDataSources.Item("Licensee").Value '"Licensee"
        If sval.Trim = "" Then
            ClsSBO.objApplication.SetStatusBarMessage("Licensee required!", SAPbouiCOM.BoMessageTime.bmt_Short, True)
            BubbleEvent = False
            oForm.Items.Item("6").Click(SAPbouiCOM.BoCellClickType.ct_Regular)
            Return False
        End If
        sval = oForm.DataSources.UserDataSources.Item("SAPCusNo").Value '"SAPCusNo"
        If sval.Trim = "" Then
            ClsSBO.objApplication.SetStatusBarMessage("SAP Customer Number required!", SAPbouiCOM.BoMessageTime.bmt_Short, True)
            BubbleEvent = False
            oForm.Items.Item("8").Click(SAPbouiCOM.BoCellClickType.ct_Regular)
            Return False
        End If
        sval = oForm.DataSources.UserDataSources.Item("LicPersn").Value '"LicPersn"
        If sval.Trim = "" Then
            ClsSBO.objApplication.SetStatusBarMessage("Licensee person's (your) name required!", SAPbouiCOM.BoMessageTime.bmt_Short, True)
            BubbleEvent = False
            oForm.Items.Item("32").Click(SAPbouiCOM.BoCellClickType.ct_Regular)
            Return False
        End If

        Return True

    End Function
    Private Function AcceptLicense(ByVal oForm As SAPbouiCOM.Form)
        Dim uds As SAPbouiCOM.UserDataSource
        Dim sVal, sLicensee, sSAPCusNo, sLicPersn, sUser, sTname As String
        Dim dtAccept, dtExpire As Date, bOK As Boolean


        Try
            sLicensee = oForm.DataSources.UserDataSources.Item("Licensee").Value '"Licensee"
            sSAPCusNo = oForm.DataSources.UserDataSources.Item("SAPCusNo").Value '"SAPCusNo"
            sLicPersn = oForm.DataSources.UserDataSources.Item("LicPersn").Value '"LicPersn"
            dtAccept = oForm.DataSources.UserDataSources.Item("AcceptDt").Value
            dtExpire = DateAdd(DateInterval.Day, 30, dtAccept)

            GenTempLicenseKey(dtExpire, sLicensee, sSAPCusNo, dtAccept, sLicPersn, 30)

            bOK = objFA.FullInitialization
            If bOK Then

                uds = oForm.DataSources.UserDataSources.Item("LiceChck")
                uds.Value = "Normal"
                objFA.objSBOAPI.ConfigureMenu()
                objFA.objSBOAPI.objApplication.SetStatusBarMessage("Addon connected successfully", SAPbouiCOM.BoMessageTime.bmt_Short, False)
            Else
                objFA.objSBOAPI.objApplication.SetStatusBarMessage("License Failure - disconnecting B1 Fixed Assets.", SAPbouiCOM.BoMessageTime.bmt_Short, False)
                oForm.Close()
                System.Windows.Forms.Application.Exit()
            End If


        Catch ex As Exception
            objFA.objSBOAPI.objApplication.SetStatusBarMessage("License Failure - disconnecting B1 Fixed Assets.", SAPbouiCOM.BoMessageTime.bmt_Short, False)
            oForm.Close()
            System.Windows.Forms.Application.Exit()
        End Try






    End Function
    Private Function GetLicenseText(ByVal oForm As SAPbouiCOM.Form)
        Dim oEdit As SAPbouiCOM.EditText
        Dim sr As System.IO.StreamReader, sFilePath, sText As String

        oEdit = oForm.Items.Item("34").Specific
        sFilePath = "FAMLic.txt"

        sr = New System.IO.StreamReader(sFilePath)
        sText = sr.ReadToEnd()

        oEdit.Value = sText

    End Function
    Private Function ImportLicense(ByVal oForm As SAPbouiCOM.Form, ByVal sFilePath As String) As Boolean
        Dim sr As System.IO.StreamReader, sEncryptedNewKey As String, sDecryptedNewKey As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        Dim sCurrentKey, sLicensee, sSAPCusNo As String, sMSG, sSAPNum, sLicenseName, sLicenseePerson As String
        Dim sDecryptedKey, sSAPUser As String
        Dim sProductField, sFAMCntrl, sSQLKey, sSAPVersion, sFAMVers, sFAMCntrl1, sSQLKey1 As String
        Dim dtSupThru, dtKeyIssue, dtKeyExpire, dtToday, dtAccept As Date, bOK As Boolean

        If sFilePath.Trim = "" Then
            Return False
        End If

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sr = New System.IO.StreamReader(sFilePath)
        sEncryptedNewKey = sr.ReadLine
        sr.Close()

        sSQLKey1 = oForm.Items.Item("10").Specific.value
        sFAMCntrl1 = oForm.Items.Item("20").Specific.value

        sDecryptedNewKey = clsScrSecurity.DecryptData(sEncryptedNewKey)

        clsScrSecurity.BreakOutKeyFields(sDecryptedNewKey, sProductField, sLicensee, sSAPCusNo, sFAMCntrl, sSQLKey, sSAPVersion, sFAMVers, dtSupThru, dtKeyIssue, dtKeyExpire, sLicenseePerson, dtAccept, sSAPUser)

        If sFAMCntrl1 <> sFAMCntrl Or sSQLKey1 <> sSQLKey Then
            sMSG = "New License Key does not match B1 Fixed Assets Control information.  Contact your SAP Business One Partner for resolution"
            ClsSBO.objApplication.MessageBox(sMSG)
            ClsSBO.objApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            Return False

        Else
            bOK = clsLicense.CheckConfigFile(sSAPNum, sLicenseName)

            If bOK = False Then
                sMSG = "B1 Fixed Assets - missing configuration record for license import!"
                ClsSBO.objApplication.MessageBox(sMSG)
                ClsSBO.objApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                Return False
            End If

            If sLicenseName <> sLicensee Then
                If sLicenseName.ToUpper = "DEMO" Then
                    'OK to proceed
                Else
                    sMSG = "B1 Fixed Assets New License Key does not match Licensee Name.  Contact your SAP Business One Partner for resolution"
                    ClsSBO.objApplication.MessageBox(sMSG)
                    ClsSBO.objApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                    Return False
                End If

            End If

            If sSAPNum <> sSAPCusNo Then

                If sSAPNum = "999999" Then
                    'OK to proceed
                Else
                    sMSG = "B1 Fixed Assets New License Key does not match SAP Client Number.  Contact your SAP Business One Partner for resolution"
                    ClsSBO.objApplication.MessageBox(sMSG)
                    ClsSBO.objApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                    Return False
                End If

            End If

        End If

        'Everything OK so Update
        Try

            ClsSBO.oCompany.StartTransaction()



            'Update Config
            sSQL = "UPDATE ""@B1FAM_FA_CONFIG"" SET ""U_Value"" = '" & sLicensee & "' WHERE ""Code"" = '_LicName'"
            rs.DoQuery(sSQL)

            sSQL = "UPDATE ""@B1FAM_FA_CONFIG"" SET ""U_Value"" = '" & sSAPCusNo & "' WHERE ""Code"" = '_SAPNum'"
            rs.DoQuery(sSQL)

            'Update License
            sSQL = "UPDATE ""@B1FAM_FA_LICENSE"" "
            sSQL &= " SET ""U_LicenKey"" = '" & sEncryptedNewKey & "'"
            sSQL &= " WHERE ""Code"" = '" & sProductField & "'"
            rs.DoQuery(sSQL)

            ClsSBO.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)
            PopulateForm(oForm, sProductField)

            'if the form has been run due to a license failure then configure the menu
            Dim uds As SAPbouiCOM.UserDataSource
            uds = oForm.DataSources.UserDataSources.Item("LiceChck")
            If uds.Value = "Y" Then
                objFA.objSBOAPI.ConfigureMenu()
                uds.Value = "N"
            End If

            sMSG = "B1 Fixed Assets License Imported Successfully."
            ClsSBO.objApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, False)
            ClsSBO.objApplication.MessageBox(sMSG)



            Return True

        Catch ex As Exception
            Try
                ClsSBO.oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
            Catch
            End Try

            Throw ex


        End Try


    End Function
    Private Sub CreateLicenseRequestKey(ByVal oForm As SAPbouiCOM.Form)
        Dim sCurrentKey, sLicensee, sSAPCusNo As String, sMSG As String
        Dim sDecryptedKey, sDate As String
        Dim sProductField, sFAMCntrl, sSQLKey, sSAPVersion, sFAMVers As String
        Dim dtSupThru, dtKeyIssue, dtKeyExpire, dtToday, dtAccept As Date
        Dim sEncryptedKey As String
        Dim sLicenseeNew, sSAPCusNoNew, sSAPVersionNew, sSQLKeyNew, sLicenseePerson, sSAPUser As String
        Dim dtYesterday As Date, oEdit As SAPbouiCOM.EditText

        'Create the requested as expired yesterday so that it cannot be used as a license key
        dtYesterday = DateAdd(DateInterval.Day, -1, Now)

        oEdit = oForm.Items.Item("tCurrKey").Specific
        sEncryptedKey = oEdit.Value
        sDecryptedKey = clsScrSecurity.DecryptData(sEncryptedKey)

        sLicenseeNew = oForm.Items.Item("6").Specific.value
        sSAPCusNoNew = oForm.Items.Item("8").Specific.value
        sSAPVersionNew = oForm.Items.Item("12").Specific.value
        sSQLKeyNew = oForm.Items.Item("10").Specific.value

        If sLicenseeNew.Trim = "" Or sSAPCusNoNew.Trim = "" Then
            sMSG = "Error! Licensee and SAP Customer Nbr are required!"
            ClsSBO.objApplication.MessageBox(sMSG)
            ClsSBO.objApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            Exit Sub

        End If

        clsScrSecurity.BreakOutKeyFields(sDecryptedKey, sProductField, sLicensee, sSAPCusNo, sFAMCntrl, sSQLKey, sSAPVersion, sFAMVers, dtSupThru, dtKeyIssue, dtKeyExpire, sLicenseePerson, dtAccept, sSAPUser)


        sLicenseePerson = oForm.Items.Item("32").Specific.value
        sDate = oForm.Items.Item("33").Specific.value
        sDate = ClsSBO.BOdate(sDate)
        dtAccept = sDate
        sEncryptedKey = clsScrSecurity.AssembleAndEncryptKey(sProductField, sLicenseeNew, sSAPCusNoNew, sFAMCntrl, sSQLKeyNew, sSAPVersionNew, sFAMVers, dtSupThru, dtKeyIssue, dtYesterday, sLicenseePerson, dtAccept, ClsSBO.oCompany.UserName)

        sDecryptedKey = ""

        sDecryptedKey = clsScrSecurity.DecryptData(sEncryptedKey)


        oForm.Items.Item("tKey").Specific.value = sEncryptedKey



    End Sub
    Private Sub PopulateForm(ByVal oForm As SAPbouiCOM.Form, ByVal sProduct As String)
        Dim sDecryptedKey As String
        Dim sProductField, sFAMCntrl, sSQLKey, sSAPVersion, sFAMVers As String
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
                sDecryptedKey = clsScrSecurity.DecryptData(sEncryptedKey)

                clsScrSecurity.BreakOutKeyFields(sDecryptedKey, sProductField, sLicenseeName, sSAPCusNo, sFAMCntrl, sSQLKey, sSAPVersion, sFAMVers, dtSupThru, dtKeyIssue, dtKeyExpire, sLicenseePerson, dtAccept, sSAPUser)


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
                oForm.Items.Item("12").Specific.value = clsScrSecurity.GetCompanyVersion(ClsSBO.oCompany.Version)
                oForm.Items.Item("14").Specific.value = sFAMVersionDescription
                oForm.Items.Item("16").Specific.value = Microsoft.VisualBasic.Format(dtSupThru, "yyyyMMdd")
                oForm.Items.Item("18").Specific.value = Microsoft.VisualBasic.Format(dtKeyExpire, "yyyyMMdd")
                oForm.Items.Item("tCurrKey").Specific.value = sEncryptedKey
                oForm.Items.Item("20").Specific.value = sFAMCntrl
                oForm.Items.Item("10").Specific.value = clsScrSecurity.GetSQLServerKey(ClsSBO.oCompany)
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
    Public Function GetLicenseKey(ByVal sProduct As String) As String

        Dim rs As SAPbobsCOM.Recordset, sSQL As String, bOK As Boolean, sKey As String
        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""Code"" AS ""Product"", ""U_LicenKey"" AS ""License"" FROM ""@B1FAM_FA_LICENSE"" WHERE ""Code"" = '" & sProduct & "'"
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
            oUserObjects = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserObjectsMD)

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
                    MsgBox(ClsSBO.oCompany.GetLastErrorDescription)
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
