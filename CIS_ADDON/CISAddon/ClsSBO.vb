Imports System.Management
Imports System.Data.OleDb
Public Class ClsSBO


#Region "Declaration"
    Public Shared TmpThread As New Threading.Thread(AddressOf CloseApp)
    Public SboGuiApi As SAPbouiCOM.SboGuiApi
    Public Shared oCompany As SAPbobsCOM.Company
    Public Shared WithEvents objApplication As SAPbouiCOM.Application
    Private oDeletionList As clsDeletionList
    Public sSearchList As String
    Private objCompany As SAPbouiCOM.Application
    Private Shared iCount As Integer
    Public LastErrorDescription As String
    Public LastErrorCode As Integer
    Public Shared objAssetmaster As clsAssetMaster
    Public Shared objAssetBook As clsAssetBookMaintenance
    Private Shared objFisledger As clsFiscialLedgeSelection
    Private Shared objFisledgerInquiry As ClsFiscialLedgerInquiry
    Public Shared objTransfer As clsTransfer
    Public Shared objARQuote As clsARQuote
    Public Shared objSetBrz As clsSETBRZ
    Public Shared objRetirement As clsRetirement
    Private Shared objGeneralLedger As clsGeneralLedger
    Public Shared objphysicalLocationSetup As clsPhysicalLocationSetup
    Public Shared objBookSetup As clsBookSetup
    Public Shared objGroupSetup As clsGroupSetup
    Public Shared objCalendarSetup As clsCalendarSetup
    Public Shared objCalPeriodSetup As clsCalendarPeriodSetup
    Public Shared objLuxury As clsLuxuryAutoLimitSetup
    Public Shared objOrganization As clsOrganizationalSetup
    Public Shared objGLAccountDet As clsGLAccountDet
    Public Shared objTaxLocation As clsTaxLocationSetup
    Public Shared objBookGroupDefaults As clsBookGroupDefaultsSetup
    Public Shared objAssetProperties As clsAssetProperties
    Public Shared objChooseFromList As clsChooseFromList
    Private Shared objUtilities As New clsUtilities
    Private Shared objform As SAPbouiCOM.Form
    Private Shared objItem As SAPbouiCOM.Item
    Private Shared objEdit As SAPbouiCOM.EditText
    Private Shared objCombo As SAPbouiCOM.ComboBox
    Private Shared objMatrix As SAPbouiCOM.Matrix
    Private Shared objCheckBox As SAPbouiCOM.CheckBox
    Private Shared objButton As SAPbouiCOM.Button
    Public Shared objSelectOpenPurchase As clsSelectOpenPurchase
    Public Shared objSelectFromInventory As clsSelFrmInven
    Public Shared objSelSernumBat As clsSelSernumBat
    Private Shared objAssetClearingAccount As clsAssetClearingAccountSetup
    Public Shared objAPInvoice As clsAPInvoice
    Public Shared objAPGoodsReceipt As clsAPGoodsReceipt
    Public Shared objAPCredit As clsAPCredit
    Public Shared objJournal As clsJournal
    Public Shared objBookGroupAccountDetermination As clsBookGroupAccountDetermination
    Public Shared objViewOpenPurchase As clsViewOpenPurchase
    Public Shared objAssetDepreciation As clsAssetDepreciation
    Public Shared objCostAdjustments As clsCostAdjustments
    Public Shared objLedger As clsFinancialLed
    Public Shared objScan As clsScan
    Public Shared objCostAdjReason As clsCostAdjReason
    Public Shared objUSGTYP As clsUSGTYPSetup
    Public Shared objUSGSTS As clsUSGSTSSetup
    Public Shared objUOP As clsUOP
    Public Shared objUserLicense As clsUserLic
    Public Shared objCONTR_TEMP As clsContractTemplate
    Public Shared objMeterType As clsMeterType
    Public Shared objItemMaster As clsItemMaster
    Public Shared objMaintWO As clsMaintWO
    Public Shared objAssetList As clsAssetList
    Public Shared objAsset As clsAsset
    Public Shared objARInvoice As clsARInvoice
    Public Shared objReval As clsRevaluation
    Public Shared objARExChgSet As clsARExChgSet
    Public Shared objARExChgItem As clsARExChgItem
    Public Shared objRETRSN As clsRETRSNSetup
    Public Shared objRetirementType As clsRetirementType
    Public Shared strFormUID, strFormtype As String
    'Public Shared objReports As ClsReports
    Public Shared objImports As clsFileImport
    Public Shared objImpCalendar As clsImportCalendar
    Public Shared objContractMaster As clsContractMaster
    Public Shared objMaintReqMaster As clsMaintReqMaster
    Public Shared objMaintType As ClsMaintType
    Public Shared objPO As clsPO
    Public Shared objLease As clsLease
    Public Shared objCMVUpdt As ClsCMVUpdt
    Public Shared objARLeaseRent As clsARLeaseRent
    Public Shared objARRental As clsARRental
    Public Shared objARRentalReturn As clsARRentalReturn
    Public Shared objAssetSplit As clsAssetSplit
    Public Shared objARRentalBill As clsARRentalBill
    Public Shared objARLsLong As clsARLeaseLong
    Public Shared objRecurr As clsRecurr
    Public Shared objGenRecurr As clsGenRecurrAP
    Public Shared objGenMaintPmt As clsGenMaintPmt
    Public Shared objGenLeasePmt As clsGenLeasePmt
    Public Shared objARLeaseBill As clsARLeaseBill
    Public Shared objARBillLong As clsARLeaseBillLong
    Public Shared objARRenew As clsARRenew
    Public Shared objGenMaintReq As clsGenMaintReq
    Public Shared objGenMaintWO As clsGenMaintWO
    Public Shared objDLLook As clsDLLook
    Public Shared sDfltWhs As String
    Private Shared LastFormUID As String
    Private Shared objChoose As clsChooseFromList
    Public Shared OpenFileName As String
    Public Shared sTaxCode As String
    Public Shared bAsstLsAR As Boolean
    Public Shared bARQuote As Boolean
    Public Shared bAsLsARST As Boolean
    Public Shared bAsLsARPr As Boolean
    Public Shared bAPAsset As Boolean
    Public Shared bAPAssetAuto As Boolean
    Public Shared bAsLsARLT As Boolean
    Public Shared bARLeaseRent As Boolean
    Public Shared bRtnPhyLo As Boolean
    Public Shared sRtnPhyLo As String
    Public Shared bAsstLsAP As Boolean
    Public Shared bAsstMnt As Boolean
    Public Shared bDIG As Boolean
    Public Shared bICR As Boolean
    Public Shared bMashova As Boolean
    Public Shared bTanqia As Boolean
    Public Shared bPRM As Boolean
    Public Shared bAGS As Boolean
    Public Shared bVM As Boolean
    Public Shared bCM As Boolean
    Public Shared bInitialInstall As Boolean
    Public Shared bPILEDYN As Boolean
    Public Shared bCityParks As Boolean
    Public Shared bRenteco As Boolean
    Public Shared bCalcasieu As Boolean
    Public Shared bFAMe As Boolean
    Public Shared bMassTran As Boolean
    Public Shared sMassTran As String
    Public Shared bPhysInvt As Boolean
    Public Shared bRecurrAP As Boolean
    Public Shared bUnlBks As Boolean
    Public Shared bDLLookup As Boolean
    Public Shared bUOP As Boolean = True
    Public Shared sUOPValue As String
    Public Shared bUOPDep As Boolean = True
    Public Shared sUOPDep As String
    Public Shared bLicenseCheck As Boolean
    Public Shared objLicense As clsLicense
    Public Shared sLoadMessage As String
    Public Shared bSegmentedAcct As Boolean
    Public Shared sAcctSep As String
    Public Shared sVersion As String
    Public Shared sFAMVersion As String
    Public Shared sRelease As String
    Public Shared sBillFreq As String
    Public Shared iQCId As Integer
    Public Shared iQCIdARLeaseBill As Integer
    Public Shared iQCIdGenMaintWO As Integer
    Public Shared iQCidARRenew As Integer
    Public Shared sB1Version As String
    Public Shared sFormColor As String
    Public Shared sDecimalSep As String
    Public Shared sThousSep As String
    Public Shared sLocalCurrency As String
    Public Shared sSystemCurrency As String
    Public Shared sMDStyle As String
    Public Shared sUseMltDims As String
    Public Shared bVAT As Boolean
    Public Shared bINCLCSFL As Boolean
    Public Shared bINCLPRFL As Boolean
    Public Shared bMngCmpnt As Boolean
    Public Shared bUseInventory As Boolean
    Public Shared sInventoryWhse As String
    Public Shared bMultFrIn As Boolean
    'Rental Flags and Values
    Public Shared bRentCEC As Boolean
    Public Shared bRentInv As Boolean
    Public Shared bRentRnew As Boolean
    Public Shared bRShpAvSt As Boolean
    Public Shared bRShpAvQt As Boolean
    Public Shared bRShpPhLo As Boolean
    Public Shared bRShpUsTp As Boolean
    Public Shared bRShpUsSt As Boolean
    Public Shared bRShpWH As Boolean
    Public Shared bRtnAvSt As Boolean
    Public Shared bRtnAvQty As Boolean
    Public Shared bRtnUsgTp As Boolean
    Public Shared bRtnUsgSt As Boolean
    Public Shared bRtnWH As Boolean
    Public Shared bRtnDayOS As Boolean
    Public Shared bRMnIAvSt As Boolean
    Public Shared bRMnIAvQt As Boolean
    Public Shared bRMnIPhLo As Boolean
    Public Shared bRMnIUsTp As Boolean
    Public Shared bRMnIUsSt As Boolean
    Public Shared bRMnIWH As Boolean
    Public Shared bRMnOAvSt As Boolean
    Public Shared bRMnOAvQt As Boolean
    Public Shared bRMnOPhLo As Boolean
    Public Shared bRMnOUsTp As Boolean
    Public Shared bRMnOUsSt As Boolean
    Public Shared bRMnOWH As Boolean
    Public Shared bRMnAvQty As Boolean
    Public Shared bRnDelSts As Boolean
    Public Shared sRnDelSts As String
    Public Shared sRentRnew As String
    Public Shared sAsstMrkp As String
    Public Shared bAsstMrkp As Boolean
    Public Shared bMWOUseSN As Boolean
    Public Shared bRenProRt As Boolean
    Public Shared bRenSusRw As Boolean
    Public Shared bMWOBilSt As Boolean
    Public Shared sMWOBilSt As String
    Public Shared bMWHldAp As Boolean
    Public Shared bMWOReqTm As Boolean
    Public Shared sMWOReqTm As String
    Public Shared bMWOReqTN As Boolean
    Public Shared sMWOReqTN As String
    Public Shared bMWOReqNO As Boolean
    Public Shared sMWOReqNO As String
    Public Shared bRnShoDlv As Boolean
    Public Shared bRnShoDep As Boolean
    Public Shared bRnShoDmg As Boolean
    Public Shared bRnShoHEA As Boolean
    Public Shared bRnShoEnv As Boolean
    Public Shared sRnShoDlv As String
    Public Shared sRnShoDep As String
    Public Shared sRnShoDmg As String
    Public Shared sRnShoHEA As String
    Public Shared sRnShoEnv As String

    Public Shared sMWHldAp As String
    Public Shared sMWOUseSN As String
    Public Shared sRShpPhLo As String
    Public Shared sRShpUsTp As String
    Public Shared sRShpUsSt As String
    Public Shared sRShpWH As String
    Public Shared sRtnUsgTp As String
    Public Shared sRtnUsgSt As String
    Public Shared sRtnWH As String
    Public Shared sRtnDayOS As String
    Public Shared sRMnIPhLo As String
    Public Shared sRMnIUsTp As String
    Public Shared sRMnIUsSt As String
    Public Shared sRMnIWH As String
    Public Shared sRMnOPhLo As String
    Public Shared sRMnOUsTp As String
    Public Shared sRMnOUsSt As String
    Public Shared sRMnOWH As String
    Public Shared sAstSalIt As String
    Public Shared sRenewAdv As String
    Public Shared bAssetSplit As Boolean
    Public Shared sDfltSlsp As String
    Public Shared bRntUsUsg As Boolean
    Public Shared bRntUsSvc As Boolean
    Public Shared bMWOCmbin As Boolean
    Public Shared bMWOCmbMn As Boolean
    Public Shared bMWOUpdNx As Boolean
    Public Shared sMWOUpdNx As String
    Public Shared bRntUsTmp As Boolean
    Public Shared bRnScnIn, bRnScnOut As Boolean
    Public Shared bDftAstGr As Boolean
    Public Shared sDftAstGr As String
    Public Shared bUSEREVAL As Boolean
    Public Shared bAsstAddl As Boolean
    Public Shared bRcvPhyLo As Boolean
    Public Shared bRcvUsgSt As Boolean
    Public Shared sRcvPhyLo As String
    Public Shared sRcvUsgSt As String
    Public Shared bUseCust As Boolean
    Public Shared bWarnCont As Boolean
    Public Shared bAsstMWO As Boolean
    Public Shared bRnClArDc As Boolean
    Public Shared bRnAutoCl As Boolean
    Public Shared bRnUpdRtn As Boolean
    Public Shared bRnAutAst As Boolean
    Public Shared sRnAutAst As String
    Public Shared bRnOpnDL As Boolean
    Public Shared bRnOpnIN As Boolean
    Public Shared bRnOpnWO As Boolean
    Public Shared bValidateComponents As Boolean = False
    Public Shared bUseActivity As Boolean = False
    Public Shared sActivityUserCode As String
    Public Shared sActivityBP As String
    Public Shared sActivityType As String
    Public Shared sDefltPriceList As String = "1"
    Public Shared bUSESVCCL As Boolean
    Public Shared iSeg1
    Public Shared iSeg2
    Public Shared iSeg3
    Public Shared iSeg4
    Public Shared iSeg5
    Public Shared bArrears
    Public Shared bRmActSeg As Boolean
    Public Shared bMntCntPO As Boolean
    Public Shared bMntAttach As Boolean
    Public Shared bJCEstQty As Boolean
    Public Shared bJCActQty As Boolean
    Public Shared sDfltFreq As String
    Public Shared bRRsvUsSt As Boolean
    Public Shared sRRsvUsSt As String
    Public Shared bLseUsSt As Boolean
    Public Shared sLseUsSt As String
    Public Shared bCpyLabor As Boolean
    Public Shared bCpyInven As Boolean
    Public Shared bCpyParts As Boolean
    Public Shared sCpyLabor As String
    Public Shared sCpyInven As String
    Public Shared sCpyParts As String
    Public Shared bMktAttach As Boolean
    Public Shared bAsTrChgs As Boolean
    Public Shared bAsTrInvn As Boolean
    Public Shared bAsTrIC As Boolean
    Public Shared bAstSalIC As Boolean
    Public Shared sAstSalIC As String
    Public Shared bAsMsSlA As Boolean
    Public Shared bAsMsSlAI As Boolean
    Public Shared bMassXfer As Boolean
    Public Shared bAutoAdd As Boolean
    Public Shared sDfltDoc As String
    Public Shared bHandleBins As Boolean
    Public Shared bSignature As Boolean
    Public Shared bBoyum As Boolean
    Public Shared sSignaturePath As String
    Public Shared oPathAdmin As SAPbobsCOM.PathAdmin
    Public Shared bProjCost(5) As Boolean
    Public Shared bAsstIDPr As Boolean
    Public Shared bRnAstChk As Boolean
    Public Shared sRnAstChk As String
    Public Shared bARLsDnPy As Boolean
    Public Shared bARLsDep As Boolean
    Public Shared bARLsFin As Boolean
    Public Shared bMWODftSt As Boolean
    Public Shared sMWODftSt As String
    Public Shared bMWODftQu As Boolean
    Public Shared bMWODftQf As Boolean
    Public Shared sMWODftQu As String
    Public Shared sMWODftQf As String
    Public Shared sSAPLoc As String
    Public Shared bBrazil As Boolean
    Public Shared bUK As Boolean
    Public Shared sAssetFinancing As String
    Public Shared sEquipMaint As String
    Public Shared sEquipRental As String
    Public Shared sEquipLease As String
    Public Shared sQuote As String
    Public Shared sDfltMWOPriority As String
    Public Shared bARLsRsIn As Boolean
    Public Shared bARLsRsJE As Boolean
    Public Shared bHANA As Boolean
    Public Shared bReplaceQueries As Boolean = False
    Public Shared bMWOSchdDt As Boolean
    Public Shared bMWOOpnPO As Boolean
    Public Shared bMWOOpnGI As Boolean
    Public Shared bMWOOpnPR As Boolean
    Public Shared bMWOOpnSO As Boolean
    Public Shared bMWOOpnDL As Boolean
    Public Shared bMWOOpnIN As Boolean
    Public Shared bMWOGenRmk As Boolean
    Public Shared sMWOGenRmk As String
    Public Shared bMWOfrQt As Boolean
    Public Shared bMWOfrSO As Boolean
    Public Shared bMWOfrRnt As Boolean
    Public Shared bMWOAddAt As Boolean
    Public Shared bMWOSplit As Boolean
    Public Shared bMWOClose As Boolean
    Public Shared sMWOClose As String
    Public Shared bMWODftBn As Boolean
    Public Shared bJobCost As Boolean
    Public Shared bMWOCmbMD As Boolean
    Public Shared bMktRent As Boolean
    Public Shared bMktWOIt As Boolean
    Public Shared bRentQuot As Boolean
    Public Shared objB1Quote As clsB1Quote
    Public Shared DESKTOP As Integer = 0
    Public Shared ClientType As Integer
    Public Shared bBranchHandling As Boolean
    Public Shared sCurrentCulture
    '

#End Region

#Region "Application Initialization"
    '******************************************************************
    'Type               : Procedure
    'Name               : SetApplication
    'Parameter          : 
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Application Initialization
    '******************************************************************
    'Private Sub SetApplication()
    '    Dim sConnectionString As String
    '    Dim str() As String
    '    SboGuiApi = New SAPbouiCOM.SboGuiApi
    '    'sConnectionString = "0030002C0030002C00530041005000420044005F00440061007400650076002C0050004C006F006D0056004900490056"

    '    SboGuiApi.AddonIdentifier = "56455230354241534953303030303030353039323A4731303533373539353331F4BBC578113024D99B4B4127162372CD0DC65C1F"
    '    str = Environment.GetCommandLineArgs()
    '    sConnectionString = str.GetValue(1)

    '    'Dim sConnectionString As String = Environment.GetCommandLineArgs.GetValue(1)
    '    SboGuiApi.Connect(sConnectionString)
    '    objApplication = SboGuiApi.GetApplication()
    'End Sub
    Private Sub SetApplication()
        Dim sConnectionString As String
        Dim str() As String
        SboGuiApi = New SAPbouiCOM.SboGuiApi
        'sConnectionString = "0030002C0030002C00530041005000420044005F00440061007400650076002C0050004C006F006D0056004900490056"

        SboGuiApi.AddonIdentifier = "56455230354241534953303030303030353039323A4731303533373539353331F4BBC578113024D99B4B4127162372CD0DC65C1F"
        str = Environment.GetCommandLineArgs()
        sConnectionString = str.GetValue(1)

        'Dim sConnectionString As String = Environment.GetCommandLineArgs.GetValue(1)
        SboGuiApi.Connect(sConnectionString)
        objApplication = SboGuiApi.GetApplication()
    End Sub
#End Region

#Region "Connect The Company"
    '******************************************************************
    'Type               : Procedure
    'Name               : ConnectCompany
    'Parameter          : 
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Connect The Company
    '******************************************************************
    Private Sub ConnectCompany()
        Dim connectstr As String
        Dim lngConnect As Long
        Dim rsCompany As SAPbobsCOM.Recordset
        Dim sUsers As SAPbobsCOM.Users
        Dim usr1 As SAPbobsCOM.Users
        Dim conectstr2 As String
        Dim ocookies As String
        Dim ocookiecontext As String
        Dim ex As Exception
        Try
            oCompany = New SAPbobsCOM.Company
        

        oCompany = objApplication.Company.GetDICompany()


        ''ocookies = oCompany.GetContextCookie
        ''ocookiecontext = objApplication.Company.GetConnectionContext(ocookies)
        ''oCompany.SetSboLoginContext(ocookiecontext)
        'If oCompany.Connect <> 0 Then
        '    objApplication.StatusBar.SetText("Connection Error", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
        'Else
        'End If
            oCompany.XmlExportType = SAPbobsCOM.BoXmlExportTypes.xet_ExportImportMode


        Catch ex
            MsgBox(ex.Message & " " & ex.StackTrace)
            Throw ex
        End Try

    End Sub
#End Region

#Region "Field Vale For Given Table"
    Public Function GetLastCode(ByVal sTableName_ As String, ByVal sFieldname_ As String) As String
        Dim oRecSet As SAPbobsCOM.Recordset
        Dim sQuery As String, sDblQuote As String, sFieldname As String, sTableName As String

        sDblQuote = Chr(34)
        sFieldname = sDblQuote & sFieldname_.Trim & sDblQuote
        sTableName = sDblQuote & sTableName_ & sDblQuote

        oRecSet = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        'sQuery = "SELECT Top 1 Code FROM " & sTableName + " ORDER BY Convert(Int,Code) desc"
        sQuery = "SELECT TOP 1 " & sFieldname & "  FROM " & sTableName
        If sTableName = "OJDT" And sFieldname_ = "TransID" Then
            sQuery &= " WHERE ""TransType"" = '30' "
        End If
        sQuery &= " ORDER BY CAST(" & sFieldname & " AS integer) DESC"
        oRecSet.DoQuery(sQuery)
        If Not oRecSet.EoF Then
            Return Convert.ToInt32(oRecSet.Fields.Item(0).Value.ToString())
        Else
            Return "0"
        End If
    End Function

    Public Function GetCode(ByVal sTableName_ As String, ByVal sFieldname_ As String) As String
        Dim oRecSet As SAPbobsCOM.Recordset
        Dim sQuery As String, sFieldname As String, sDblQuote As String, sTableName As String

        sDblQuote = Chr(34)
        sFieldname = sDblQuote & sFieldname_.Trim & sDblQuote
        sTableName = sDblQuote & sTableName_ & sDblQuote


        oRecSet = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        'sQuery = "SELECT Top 1 Code FROM " & sTableName + " ORDER BY Convert(Int,Code) desc"
        sQuery = "SELECT TOP 1 " & sFieldname & "  FROM " & sTableName + "  ORDER BY CAST(" & sFieldname & " AS integer) DESC"
        oRecSet.DoQuery(sQuery)
        If Not oRecSet.EoF Then
            GetCode = Convert.ToInt32(oRecSet.Fields.Item(0).Value.ToString()) + 1
        Else
            GetCode = "1"
        End If
    End Function
    Public Shared Function GetMaintBillable(sCode As String, sItemCode As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sBillable As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        If ClsSBO.bHANA = True Then
            sSQL = " Select IFNULL(""U_Billable"", 'Y')  from ""@B1FAM_FA_MRTP_ITM"" "
        Else
            sSQL = " Select isnull(""U_Billable"", 'Y')  from ""@B1FAM_FA_MRTP_ITM"" "
        End If

        sSQL &= " Where ""Code"" = '" & sCode.Trim & "'"
        sSQL &= " and ""U_ItemCode"" = '" & sItemCode.Trim & "'"

        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sBillable = rs.Fields.Item(0).Value.ToString.Trim
            Return sBillable.Trim
        Else
            Return "Y"
        End If

    End Function
    Public Shared Function GetMaintName(sCode As String, ByRef sBillable As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "Select  ""Name"", ""U_Billable"" from ""@B1FAM_FA_MRTP"" Where ""Code"" = '" & sCode.Trim & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sBillable = rs.Fields.Item(1).Value.ToString.Trim
            Return rs.Fields.Item(0).Value.ToString.Trim
        Else
            sBillable = ""
            Return ""
        End If

    End Function
#End Region

#Region "GetCode"
    '*****************************************************************
    'Type               : Function    
    'Name               : GetCode
    'Parameter          : Tablename
    'Return Value       : Maximum Code value in String Format
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To Get Maximum Code field value for given Table
    '*****************************************************************
    Public Shared Function GetCode(ByVal sTableName_ As String) As String
        Dim oRecSet As SAPbobsCOM.Recordset
        Dim sQuery As String
        Dim sFieldname As String, sDblQuote As String, sTableName As String

        sDblQuote = Chr(34)
        sTableName = sDblQuote & sTableName_ & sDblQuote

        oRecSet = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sQuery = "SELECT TOP 1 ""DocEntry"" FROM " & sTableName + " ORDER BY CAST(""DocEntry"" AS integer) DESC"
        oRecSet.DoQuery(sQuery)
        If Not oRecSet.EoF Then
            GetCode = Convert.ToInt32(oRecSet.Fields.Item(0).Value.ToString()) + 1
        Else
            GetCode = "1"
        End If
    End Function
#End Region

#Region "Get Code"
    '*****************************************************************
    'Type               : Function    
    'Name               : GetCode
    'Parameter          : Tablename
    'Return Value       : Maximum Code value in String Format
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To Get Maximum Code field value for given Table
    '*****************************************************************
    Public Function GetCode1(ByVal sTableName_ As String) As String
        Dim oRecSet As SAPbobsCOM.Recordset
        Dim sQuery As String
        Dim sFieldname As String, sDblQuote As String, sTableName As String

        sDblQuote = Chr(34)
        sTableName = sDblQuote & sTableName_ & sDblQuote

        oRecSet = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sQuery = "SELECT TOP 1 ""Code"" FROM " & sTableName + "  ORDER BY CAST(""Code"" AS integer) DESC"
        oRecSet.DoQuery(sQuery)
        If Not oRecSet.EoF Then
            GetCode1 = Convert.ToInt32(oRecSet.Fields.Item(0).Value.ToString()) + 1
        Else
            GetCode1 = "1"
        End If
    End Function
#End Region

#Region "New"
    '*****************************************************************
    'Type               : Constructor
    'Name               : New
    'Parameter          : 
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create object for classes.
    '******************************************************************
    Public Sub New()
        objChoose = New clsChooseFromList
        oDeletionList = New clsDeletionList

        sLoadMessage = " Fixed Assets has been successfully loaded. Its use is subject to the terms and conditions of the Fixed Assets License Agreement. "

    End Sub
#End Region

#Region "Connect"
    '*****************************************************************
    'Type               : Function    
    'Name               : Connect
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Connect The Company
    '*****************************************************************
    Public Function Connect() As Boolean
        If (Not InitializeApplication()) Then
            Return False
        End If
        ConnectCompany()
        createobjects()
        Return True
    End Function
#End Region

#Region "Initialize Application"
    '*****************************************************************
    'Type               : Function    
    'Name               : InitializeApplication
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Initialize The Application
    '*****************************************************************
    'Public Function InitializeApplication() As Boolean
    '    Try
    '        Dim strConstr As String
    '        Dim str() As String
    '        Dim objGUI As SAPbouiCOM.SboGuiApiClass
    '        objGUI = New SAPbouiCOM.SboGuiApiClass

    '        'strConstr = "0030002C0030002C00530041005000420044005F00440061007400650076002C0050004C006F006D0056004900490056"


    '        objGUI.AddonIdentifier = "56455230354241534953303030303030353039323A4731303533373539353331F4BBC578113024D99B4B4127162372CD0DC65C1F"
    '        str = Environment.GetCommandLineArgs()
    '        strConstr = str.GetValue(1)
    '        objGUI.Connect(strConstr)
    '        objApplication = objGUI.GetApplication()
    '    Catch ex As Exception
    '        LastErrorCode = -100001
    '        LastErrorDescription = ex.Message
    '        Return False
    '    End Try
    '    Return True
    'End Function
    Public Function InitializeApplication() As Boolean
        Try
            Dim strConstr As String
            Dim str() As String
            Dim objGUI As SAPbouiCOM.SboGuiApiClass
            objGUI = New SAPbouiCOM.SboGuiApiClass

            strConstr = Environment.GetCommandLineArgs.GetValue(1)
            'strConstr = "0030002C0030002C00530041005000420044005F00440061007400650076002C0050004C006F006D0056004900490056"

            'objGUI.AddonIdentifier = "56455230354241534953303030303030353039323A4731303533373539353331F4BBC578113024D99B4B4127162372CD0DC65C1F"
            'str = Environment.GetCommandLineArgs()
            'strConstr = str.GetValue(1)
            objGUI.Connect(strConstr)
            objApplication = objGUI.GetApplication()


        Catch ex As Exception
            MsgBox(ex.Message & " " & ex.StackTrace)
            LastErrorCode = -100001
            LastErrorDescription = ex.Message
            Return False
        End Try
        Return True
    End Function
#End Region

#Region "Initialize Company"
    '*****************************************************************
    'Type               : Function    
    'Name               : InitializeCompany
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Initialize The Company
    '*****************************************************************
    Public Function InitializeCompany() As Boolean
        Dim strCookie As String
        Dim strConStr As String
        Dim intReturnCode As Integer
        objCompany = New SAPbobsCOM.Company
        strCookie = objCompany.GetContextCookie()
        strConStr = objApplication.Company.GetConnectionContext(strCookie)
        objCompany.SetSboLoginContext(strConStr)
        intReturnCode = objCompany.Connect()
        If (intReturnCode <> 0) Then
            updateLastErrorDetails(-102)
            Return False
        End If
        Return True
    End Function
#End Region

#Region "Last Error Description"
    '*****************************************************************
    'Type               : Procedure  
    'Name               : updateLastErrorDetails
    'Parameter          : ErrorCode
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Used To LastErrorDescription
    '*****************************************************************
    Private Sub updateLastErrorDetails(ByVal ErrorCode As Integer)
        LastErrorCode = ErrorCode
        LastErrorDescription = oCompany.GetLastErrorCode() & ":" & oCompany.GetLastErrorDescription()
        If ErrorCode <> -2035 Then
            ClsSBO.objApplication.SetStatusBarMessage(LastErrorDescription)
        End If
        'MsgBox(LastErrorDescription)
    End Sub
#End Region

#Region "Create The Objects"
    '*****************************************************************
    'Type               : Procedure    
    'Name               : createobjects
    'Parameter          : 
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The Objects For All Classes
    '******************************************************************
    Private Sub createobjects()
        Try


            objAssetmaster = New clsAssetMaster()
            objContractMaster = New clsContractMaster
            objMaintReqMaster = New clsMaintReqMaster
            objMaintType = New ClsMaintType
            objPO = New clsPO
            objFisledger = New clsFiscialLedgeSelection
            objTransfer = New clsTransfer(Me)
            objSetBrz = New clsSETBRZ
            objARQuote = New clsARQuote
            objRetirement = New clsRetirement
            objGeneralLedger = New clsGeneralLedger
            objphysicalLocationSetup = New clsPhysicalLocationSetup
            objBookSetup = New clsBookSetup
            objGroupSetup = New clsGroupSetup
            objCalendarSetup = New clsCalendarSetup
            objCalPeriodSetup = New clsCalendarPeriodSetup(Me)
            objLuxury = New clsLuxuryAutoLimitSetup
            objOrganization = New clsOrganizationalSetup
            objTaxLocation = New clsTaxLocationSetup
            objBookGroupDefaults = New clsBookGroupDefaultsSetup(Me)
            objChooseFromList = New clsChooseFromList
            objAssetBook = New clsAssetBookMaintenance
            objSelectOpenPurchase = New clsSelectOpenPurchase
            objSelectFromInventory = New clsSelFrmInven
            objSelSernumBat = New clsSelSernumBat
            objAssetProperties = New clsAssetProperties
            objAPInvoice = New clsAPInvoice
            objAPGoodsReceipt = New clsAPGoodsReceipt
            'clsAPGoodsReceipt
            objAPCredit = New clsAPCredit
            objB1Quote = New clsB1Quote
            objJournal = New clsJournal
            objAssetClearingAccount = New clsAssetClearingAccountSetup
            objBookGroupAccountDetermination = New clsBookGroupAccountDetermination
            objGLAccountDet = New clsGLAccountDet
            objViewOpenPurchase = New clsViewOpenPurchase
            objAssetDepreciation = New clsAssetDepreciation
            objCostAdjustments = New clsCostAdjustments
            objFisledgerInquiry = New ClsFiscialLedgerInquiry
            objLedger = New clsFinancialLed
            objScan = New clsScan
            objCostAdjReason = New clsCostAdjReason
            objUSGTYP = New clsUSGTYPSetup
            objUSGSTS = New clsUSGSTSSetup
            objUOP = New clsUOP
            objUserLicense = New clsUserLic
            objCONTR_TEMP = New clsContractTemplate
            objMeterType = New clsMeterType
            objItemMaster = New clsItemMaster
            objMaintWO = New clsMaintWO
            objARInvoice = New clsARInvoice
            objReval = New clsRevaluation
            objARExChgSet = New clsARExChgSet
            objARExChgItem = New clsARExChgItem
            objRETRSN = New clsRETRSNSetup
            objRetirementType = New clsRetirementType
            objAssetList = New clsAssetList
            objAsset = New clsAsset
            'objReports = New ClsReports
            objImports = New clsFileImport
            objImpCalendar = New clsImportCalendar
            objLease = New clsLease
            objCMVUpdt = New ClsCMVUpdt
            objARRental = New clsARRental
            objARRentalReturn = New clsARRentalReturn
            objAssetSplit = New clsAssetSplit
            objARRentalBill = New clsARRentalBill
            objARLsLong = New clsARLeaseLong
            objARLeaseRent = New clsARLeaseRent
            objRecurr = New clsRecurr
            objGenLeasePmt = New clsGenLeasePmt
            objARLeaseBill = New clsARLeaseBill
            objARBillLong = New clsARLeaseBillLong
            objARRenew = New clsARRenew
            objGenRecurr = New clsGenRecurrAP
            objGenMaintPmt = New clsGenMaintPmt
            objGenMaintWO = New clsGenMaintWO
            objGenMaintReq = New clsGenMaintReq
            objDLLook = New clsDLLook
            objLicense = New clsLicense

        Catch ex As Exception
            MsgBox(ex.Message & " " & ex.StackTrace)

        End Try

    End Sub
#End Region


#Region "Create The UDO For Table-B1FAM_FA_PYLOC"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDO
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_PYLOC
    '******************************************************************
    Public Function CreateUDO() As Boolean
        If (Not objphysicalLocationSetup.UDO("B1FAM_FA_UDO_08", "Physical_Location_Setup", "B1FAM_FA_PYLOC", "1", "U_PyLoCode", "U_PyLoDes")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_BKSET"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOBook
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_BKSET
    '******************************************************************
    Public Function CreateUDOBook() As Boolean
        If (Not objBookSetup.UDOBookSetup("B1FAM_FA_UDO_02", "Book_Setup", "B1FAM_FA_BKSET", "1", "U_BookCode", "U_BookDes")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_GRPER"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreatUDOGroup
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_GRPER
    '******************************************************************
    Public Function CreatUDOGroup() As Boolean
        If (Not objGroupSetup.UDOGroupSetup("B1FAM_FA_UDO_01", "Group_Setup", "B1FAM_FA_GRPER", "1", "U_GroupCod", "U_GroupDes")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_CLSET"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOCalendar
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_CLSET
    '******************************************************************
    Public Function CreateUDOCalendar() As Boolean
        If (Not objCalendarSetup.UDOCalendar("B1FAM_FA_UDO_04", "Calendar_Setup", "B1FAM_FA_CLSET", "1", "U_CalCode", "U_Des")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_CLPER"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOCalPeriod
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_CLPER
    '******************************************************************
    Public Function CreateUDOCalPeriod() As Boolean
        If (Not objCalPeriodSetup.UDOCalendarPeriod("B1FAM_FA_UDO_05", "Calendar_Period_Setup", "B1FAM_FA_CLPER", "1", "U_CalCode", "U_PrdType")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_LUXLT"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOLuxury
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_LUXLT
    '******************************************************************
    Public Function CreateUDOLuxury() As Boolean
        If (Not objLuxury.UDOLuxury("B1FAM_FA_UDO_06", "Luxury_Auto_Limit_Setup", "B1FAM_FA_LUXLT", "1", "U_VehType", "U_PISYr")) Then Return False
        Return True
    End Function
#End Region


#Region "Create The UDO For Table-B1FAM_FA_UserLic"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOUserLic
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_LUXLT
    '******************************************************************
    Public Function CreateUDOLic() As Boolean
        If (Not clsUserLic.UDOUserLic("B1FAM_FA_UDO_45", "User_License", "B1FAM_FA_UserLic", "1")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_ORGUT"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOOrganization
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_ORGUT
    '******************************************************************
    Public Function CreateUDOOrganization() As Boolean
        If (Not objOrganization.UDOOrganization("B1FAM_FA_UDO_07", "Organization_Setup", "B1FAM_FA_ORGUT", "1", "U_OrUnCode", "U_OrUnDes")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_TXLOC"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOTaxLocation
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_TXLOC
    '******************************************************************
    Public Function CreateUDOTaxLocation() As Boolean
        If (Not objTaxLocation.UDOTax("B1FAM_FA_UDO_09", "Tax_Location_Setup", "B1FAM_FA_TXLOC", "1", "U_TxLoCode", "U_TxLoDes")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_GRBK"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOBookGroupDefaults
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_GRBK
    '******************************************************************
    Public Function CreateUDOBookGroupDefaults() As Boolean
        If (Not objBookGroupDefaults.UDOBookGroup("B1FAM_FA_UDO_03", "Book_Group_Defaults_Setup", "B1FAM_FA_GRBK", "1", "U_GroupID", "U_BookID")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_ASMD"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOAssetMaster
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_ASMD
    '******************************************************************
    Public Function CreateUDOAssetMaster() As Boolean
        If (Not objAssetmaster.UDOAssetMaster("B1FAM_FA_UDO_10", "Asset_Master", "B1FAM_FA_ASMD", "1", "U_AssetID", "U_AIdSfix")) Then Return False
        Return True
    End Function
#End Region

#Region "Create the UDO for Table-B1FAM_FA_LICENSE"

    'Public Function CreateUDOLicense() As Boolean
    '    If (Not objLicense.UDOLicense("B1FAM_FA_UDO_27", "License", "B1FAM_FA_LICENSE", "1")) Then Return False
    '    Return True
    'End Function



#End Region

#Region "Create the UDO for Table-B1FAM_FA_MCMD"

    Public Function CreateUDOContractMaster() As Boolean
        If (Not objContractMaster.UDOContractMaster("B1FAM_FA_UDO_21", "Contract_Master", "B1FAM_FA_MCMD", "1")) Then Return False
        Return True
    End Function

    'objUSGTYP As clsUSGTYPSetup

#End Region


#Region "Create the UDO for Table-B1FAM_FA_MRMD"

    Public Function CreateUDOMaintReqMaster() As Boolean
        If (Not objMaintReqMaster.UDOMaintReqMaster("B1FAM_FA_UDO_22", "Maintenance_Request_Master", "B1FAM_FA_MRMD", "1")) Then
            Return False
        Else
            Return True
        End If
    End Function

    Public Function CreateUDOMaintType() As Boolean


        If (Not objMaintType.UDOMaintType("B1FAM_FA_UDO_23", "Maintenance_Request_Type", "B1FAM_FA_MRTP", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function

#End Region

#Region "Create the UDO for Table-B1FAM_FA_LEASE"
    Public Function CreateUDOLease() As Boolean

        If (Not objLease.UDOLease("B1FAM_FA_UDO_24", "Lease", "B1FAM_FA_LEASE", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function

#End Region

#Region "Create the UDO for Table-B1FAM_FA_LSERNT_MD"
    Public Function CreateUDOARLeaseRnt() As Boolean

        If (Not objARLeaseRent.UDOARLease("B1FAM_FA_UDO_31", "AR_Lease Rent", "B1FAM_FA_LSERNT_MD", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function

#End Region

#Region "Create the UDO for Table-B1FAM_FA_ARLEASE_MD"
    Public Function CreateUDOARLease() As Boolean

        If (Not objARLsLong.UDOARLease("B1FAM_FA_UDO_34", "AR_Lease", "B1FAM_FA_ARLEASE_MD", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function

#End Region


#Region "Create the UDO for Table-B1FAM_FA_ARRENT_MD"
    Public Function CreateUDOARRental() As Boolean

        If (Not objARRental.UDOARRental("B1FAM_FA_UDO_35", "AR_Rental", "B1FAM_FA_ARRENT_MD", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function

#End Region

#Region "Create the UDO for Table-B1FAM_FA_ARQUOTE_MD"
    Public Function CreateUDOARQuote() As Boolean

        If (Not objARQuote.UDOARQuote("B1FAM_FA_UDO_44", "AR_Quote", "B1FAM_FA_ARQUOTE_MD", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function

#End Region


#Region "Create the UDO for Table-B1FAM_FA_SETBRZ"
    Public Function CreateUDOSETBRZ() As Boolean

        If (Not objSetBrz.UDOSetBrz("B1FAM_FA_UDO_47", "Brazil_Setup", "B1FAM_FA_SETBRZ", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function

#End Region


#Region "Create the UDO for Table-B1FAM_FA_AssetSplit"
    Public Function CreateUDOAssetSplit() As Boolean


        If (Not objAssetSplit.UDOAssetSplit("B1FAM_FA_UDO_36", "Asset_Split", "B1FAM_FA_AsstSplit", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function

#End Region

#Region "Create the UDO for Table-B1FAM_ARRentRet"
    Public Function CreateUDORentalReturn() As Boolean


        If (Not objARRentalReturn.UDOARRentalReturn("B1FAM_FA_UDO_37", "Rental_Return", "B1FAM_FA_ARRtn_MD", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function

#End Region


#Region "Create the UDO for table B1FAM_FA_USGTYP"

    Public Function CreateUDOUSGTYP() As Boolean

        If (Not objUSGTYP.UDOCodeSetup("B1FAM_FA_UDO_27", "Asset_Usage_Types", "B1FAM_FA_USGTYP", "1", "U_Code", "U_Desc")) Then
            Return False
        Else
            Return True
        End If


    End Function
#End Region

#Region "Create the UDO for table B1FAM_FA_USGSTS"

    Public Function CreateUDOUSGSTS() As Boolean

        If (Not objUSGSTS.UDOCodeSetup("B1FAM_FA_UDO_28", "Asset_Usage_Status", "B1FAM_FA_USGSTS", "1", "U_Code", "U_Desc")) Then
            Return False
        Else
            Return True
        End If


    End Function
#End Region

#Region "Create the UDO for table B1FAM_FA_EXSET"

    Public Function CreateUDOEXSET() As Boolean

        If (Not ClsSBO.objARExChgSet.UDOARExChgSet("B1FAM_FA_UDO_32", "Lease_Extra_Charge_Codes", "B1FAM_FA_EXSET", "1", "Docentry", "U_Asset")) Then
            Return False
        Else
            Return True
        End If


    End Function
#End Region

#Region "Create the UDO for table B1FAM_FA_EXCHG"

    Public Function CreateUDOEXCHG() As Boolean

        If (Not ClsSBO.objARExChgItem.UDOARExChgItem("B1FAM_FA_UDO_33", "Lease_Extra_Charge_Item", "B1FAM_FA_EXCHG", "1", "Docentry", "U_Asset")) Then
            Return False
        Else
            Return True
        End If


    End Function
#End Region


    'UDOARExChgItem

#Region "Create the UDO for table B1FAM_FA_MTRR"

    Public Function CreateUDOUOP() As Boolean

        If (Not ClsSBO.objUOP.UDOCodeSetup("B1FAM_FA_UDO_38", "Meter_Reading_Detail", "B1FAM_FA_MTRRD", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function
#End Region

    'B1FAM_FA_CNTR_TEMPL

#Region "Create the UDO for table B1FAM_FA_CNTR_TEMPL"

    Public Function CreateCNTR_TEMPL() As Boolean

        'If (Not ClsSBO.objCONTR_TEMP.UDOContractTemplate("B1FAM_FA_UDO_39", "Contract_Template", "B1FAM_FA_CNTR_TEMPL", "1")) Then
        '    Return False
        'Else
        '    Return True
        'End If


    End Function
#End Region

#Region "Create the UDO for table B1FAM_FA_MTRTP"

    Public Function CreateMTRTP() As Boolean

        If (Not ClsSBO.objMeterType.UDOMeterType("B1FAM_FA_UDO_40", "Meter_Type", "B1FAM_FA_MTRTP", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function
#End Region

#Region "Create the UDO for table B1FAM_FA_ASLST_MD"

    Public Function CreateASLST_MD() As Boolean

        If (Not ClsSBO.objAssetList.UDOAssetList("B1FAM_FA_UDO_43", "Asset_List", "B1FAM_FA_ASLST_MD", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function
#End Region

#Region "Create the UDO for table B1FAM_FA_REVAL"

    Public Function CreateReval() As Boolean

        If (Not ClsSBO.objReval.UDORevaluation("B1FAM_FA_UDO_41", "Revaluation", "B1FAM_FA_REVAL", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function
#End Region


#Region "Create the UDO for table B1FAM_FA_REVAL"

    Public Function CreateMaintWO() As Boolean

        If (Not ClsSBO.objMaintWO.UDOMaintWO("B1FAM_FA_UDO_42", "Maintenance_WO", "B1FAM_FA_MWOMD", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function
#End Region


#Region "Create the UDO for table B1FAM_FA_RETRSN"

    Public Function CreateUDORETRSN() As Boolean

        If (Not objRETRSN.UDOCodeSetup("B1FAM_FA_UDO_29", "Asset_Return_Reason", "B1FAM_FA_RETRSN", "1", "U_Code", "U_Desc")) Then
            Return False
        Else
            Return True
        End If


    End Function
#End Region



#Region "Create the UDO for table B1FAM_FA_RECRHD"

    Public Function CreateUDORecurr() As Boolean

        If (Not objRecurr.UDORecurr("B1FAM_FA_UDO_26", "Recurring_Invoices", "B1FAM_FA_RECRHD", "1")) Then
            Return False
        Else
            Return True
        End If


    End Function

#End Region



#Region "Create The UDO For Table-B1FAM_FA_ASSBK"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOAssetBook
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_ASSBK
    '******************************************************************
    Public Function CreateUDOAssetBook() As Boolean
        If (Not objAssetBook.UDOAssetBook("B1FAM_FA_UDO_12", "Asset_Book_Maintenance", "B1FAM_FA_ASSBK", "1", "U_AssetID", "U_AIdSfix")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_ASPR"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOAssetProperties
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_ASPR
    '******************************************************************
    Public Function CreateUDOAssetProperties() As Boolean
        If (Not objAssetProperties.UDOAssetProperties("B1FAM_FA_UDO_13", "Asset_Properties", "B1FAM_FA_ASPR", "1", "U_AsProp", "DocEntry")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_ASCLR"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOAssetClearingAccount
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_ASCLR
    '******************************************************************
    Public Function CreateUDOAssetClearingAccount() As Boolean
        If (Not objAssetClearingAccount.UDOAssetClearingAccountSetup("B1FAM_FA_UDO_14", "Asset_Clearing_Account", "B1FAM_FA_ASCLR", "1", "U_AsClAc", "DocEntry")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_TRANS"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOAssetTrans
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-6
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_TRANS
    '******************************************************************
    Public Function CreateUDOAssetTrans() As Boolean
        If (Not objTransfer.UDOAssetTrans("B1FAM_FA_UDO_15", "Asset_Trans", "B1FAM_FA_TRANS", "1", "DocEntry", "U_AIdSfix")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_RETIR"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOAssetRetire
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-6
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_RETIR
    '******************************************************************
    Public Function CreateUDOAssetRetire() As Boolean
        If (Not objRetirement.UDOAssetRetirement("B1FAM_FA_UDO_16", "Asset_Retire", "B1FAM_FA_RETIR", "1", "U_AssetID", "U_AIdSfix")) Then Return False
        Return True
    End Function
#End Region


#Region "Create The UDO For Table-B1FAM_FA_CARCD"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOAssetRetire
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-6
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_RETIR
    '******************************************************************
    Public Function CreateUDOCostAdjReason() As Boolean
        If (Not objCostAdjReason.UDOCostAdjReason("B1FAM_FA_UDO_17", "Cost_Adj_Reason", "B1FAM_FA_CARCD", "1", "U_CsAdRC", "DocEntry")) Then Return False
        Return True
    End Function
#End Region

#Region "Create The UDO For Table-B1FAM_FA_RETTY"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateUDOAssetRetire
    'Parameter          : 
    'Return Value       : Boolean
    'Author             : DEV-6
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The UDO For Table-B1FAM_FA_RETIR
    '******************************************************************
    Public Function CreateUDORetirementType() As Boolean
        If (Not objRetirementType.UDORetireType("B1FAM_FA_UDO_20", "Retirement_Type", "B1FAM_FA_RETTY", "1", "U_RetTy", "DocEntry")) Then Return False
        Return True
    End Function
#End Region



#Region "Form Objects"
    '*****************************************************************
    'Type               : Function   
    'Name               : GetForm
    'Parameter          : FormUID
    'Return Value       : Form
    'Author             : DEV-6
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To Get SBOForm object for given FormUID
    '*****************************************************************
    Public Function GetForm(ByVal FormUID As String) As SAPbouiCOM.Form
        Return objApplication.Forms.Item(FormUID)
    End Function
    '************************************************************************
    'Type               : Function   
    'Name               : GetForm
    'Parameter          : FormType,Count
    'Return Value       : Form
    'Author             : DEV-6
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To Get SBOForm object for given FormType,FormTypecount
    '****************************************************************************
    Public Function GetForm(ByVal Type As String, ByVal Count As Integer) As SAPbouiCOM.Form
        Return objApplication.Forms.GetForm(Type, Count)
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
    Public Shared Function GetTabDelimitedData(afilename As String) As DataSet
        Dim objDS As DataSet = New DataSet, i As Integer, sColName As String
        Dim sr As New System.IO.StreamReader(afilename), sOneLine As String, sTab As String, ar() As String
        Dim oTable As System.Data.DataTable, oRow As System.Data.DataRow

        Try



            sTab = Chr(9)

            sOneLine = sr.ReadLine
            ar = sOneLine.Split(sTab)
            oTable = New System.Data.DataTable

            For i = 0 To ar.Length - 1
                sColName = ar(i)
                oTable.Columns.Add(sColName.Trim, GetType(String))
            Next

            Do While Not sr.EndOfStream
                sOneLine = sr.ReadLine
                ar = sOneLine.Split(sTab)
                oRow = oTable.Rows.Add
                For i = 0 To ar.Length - 1
                    oRow.Item(i) = ar(i)
                Next
            Loop

            objDS.Tables.Add(oTable)

            Return objDS

        Catch ex As Exception
            Throw ex
        Finally
            Try
                sr.Close()
            Catch ex As Exception
                Throw ex
            End Try
        End Try

    End Function
    Public Function GetExcelData(afilename As String, strSQL As String) As DataSet
        Dim aStr(), sFileExt As String
        Dim Connstring As String = "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" + afilename + ";Extended Properties=""Excel 12.0;HDR=Yes;"""
        Dim sFilePath, sMsg As String, dtSchema As System.Data.DataTable, sSheet1 As String, iCount As Integer


        Dim objDS As DataSet = New DataSet, bTestMode As Boolean
        Dim dt As System.Data.DataTable = New DataTable
        Dim objConexcel As OleDbConnection '= New OleDbConnection(Connstring)
        Dim enUS As System.Globalization.CultureInfo, conn As OleDbConnection
        Dim objOleDbDataAdapter As OleDbDataAdapter, objOleDBConnection As OleDbConnection, dt1 As DataTable, obj As Object, sSheetName As String, oRow As System.Data.DataRow, s1 As String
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

        sFilePath = Application.StartupPath & "\AccessDatabaseEngine.exe or AccessDatabaseEngine_x64.exe (for 64 bit B1 client) "



        conn = New OleDbConnection(Connstring)
        conn.Open()
        dtSchema = conn.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, New Object() {Nothing, Nothing, Nothing, "TABLE"})

        iCount = dtSchema.Rows.Count


        Row = dtSchema.Rows(0)


        sSheet1 = Row("TABLE_NAME") 'dtSchema.Rows(0).Field(Of String)("TABLE_NAME")



        objOleDbDataAdapter = New OleDbDataAdapter(strSQL, Connstring)




        Try
            objOleDbDataAdapter.Fill(objDS)
        Catch ex As Exception
            sMsg = ex.Message
            If sFileExt = "xlsx" Then
                sMsg = "Error opening spreadsheet. Note:Access Database Engine is needed if MS Office is not installed. Install from " & sFilePath & " . " & sMsg
            End If
            ClsSBO.objApplication.MessageBox(sMsg)
            Dim ex1 As New Exception(sMsg)
            Throw ex1

        End Try

        Try
            conn.Close()
            objOleDbDataAdapter.Dispose()
            conn.Close()
        Catch ex As Exception

        End Try


        Return objDS




    End Function

    Public Shared Function GetTextBoxValue(ByVal oForm As SAPbouiCOM.Form, ByVal sItem As String) As String
        Dim oEdit As SAPbouiCOM.EditText
        Dim oItem As SAPbouiCOM.Item, sValue As String
        sValue = ""
        oItem = oForm.Items.Item(sItem)
        oEdit = oItem.Specific
        sValue = oEdit.Value

        Return sValue

    End Function
    '************************************************************************
    'Type               : Function   
    'Name               : GetActiveForm
    'Parameter          : 
    'Return Value       : Form
    'Author             : DEV-6
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To Get SBOForm object for given FormType,FormTypecount
    '****************************************************************************
    Public Function GetActiveForm() As SAPbouiCOM.Form
        Return objApplication.Forms.ActiveForm
    End Function
#End Region

#Region "Database Function"
    '*****************************************************************
    'Type               : Function  
    'Name               : CreateTable
    'Parameter          : TableName, TableDescription,TableType
    'Return Value       : Boolean
    'Author             : DEV-6
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The Table
    '******************************************************************
    Public Function CreateTable(ByVal TableName As String, ByVal TableDescription As String, ByVal TableType As SAPbobsCOM.BoUTBTableType) As Boolean
        Dim intRetCode As Integer
        Dim nError As Integer, ierr As String, serr As String
        Dim strColname As String
        Dim objUserTableMD As SAPbobsCOM.UserTablesMD
        objUserTableMD = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserTables)
        Try
            If (Not objUserTableMD.GetByKey(TableName)) Then
                objUserTableMD.TableName = TableName
                objUserTableMD.TableDescription = TableDescription
                objUserTableMD.TableType = TableType
                intRetCode = objUserTableMD.Add()
                If (intRetCode = 0) Then
                    Return True
                Else
                    oCompany.GetLastError(ierr, serr)
                    Dim ex As New Exception("Addon Failure - Fixed Assets. CreateTable: " + serr)
                    Throw ex
                    Return False
                End If
            End If
        Catch ex As Exception
            objApplication.MessageBox(ex.Message)
        Finally
            System.Runtime.InteropServices.Marshal.ReleaseComObject(objUserTableMD)
            GC.Collect()
        End Try
    End Function
    Public Function GetDouble(ByVal sValue As String) As Double
        Dim d1 As Double, sDblQuote As String

        sDblQuote = Chr(34)

        sValue = sValue.Replace(ClsSBO.sThousSep, "")
        sValue = sValue.Replace(sDblQuote, "")

        Try
            d1 = CDbl(sValue)

        Catch

            d1 = 0.0

        End Try

        Return d1

    End Function

    Public Function TextBoxdate(ByVal DateString As String) As String
        Dim dtDate As Date, sDate As String


        dtDate = DateString

        sDate = Microsoft.VisualBasic.Format(dtDate, "yyyyMMdd")

        Return sDate

    End Function
    '*****************************************************************
    'Type               : Function   
    'Name               : GetSBODateString
    'Parameter          : DateTime
    'Return Value       : String
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To Convert given  dateTime Format into string format
    '*****************************************************************

    Public Shared Function FormatTextValue(ByVal sValue As Object, ByVal sType As String) As String
        Dim dDecimal As Double, sString As String

        sString = sValue

        If sType = "2" Then '2 decimals

            dDecimal = CDbl(sValue)
            sString = Microsoft.VisualBasic.Format(dDecimal, "#,##0.00")
        ElseIf sType = "0" Then

            dDecimal = CDbl(sValue)
            sString = Microsoft.VisualBasic.Format(dDecimal, "#,##0")

        End If

        Return sString



    End Function
    Public Shared Function ReplaceQuotes(ByVal sInput As String) As String
        Dim sSingle, sDouble, s As String

        sSingle = Chr(34)
        sDouble = Chr(34) & Chr(34) & Chr(34) & Chr(34)

        sInput.Replace("'", "''''")
        sInput.Replace(sSingle, sDouble)

        Return sInput.Trim

    End Function
    Public Shared Function IsSalesPersonActive(sSlpcode As String, ByRef dCommission As Double) As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL, sActive As String

        If sSlpcode.Trim = "" Then
            dCommission = 0
            Return False
        End If

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""Active"", ""Commission"" FROM ""OSLP"" Where ""SlpCode"" = " & sSlpcode.Trim
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sActive = rs.Fields.Item(0).Value
            If sActive.Trim = "Y" Then
                dCommission = rs.Fields.Item(1).Value
                Return True
            Else
                dCommission = 0
                Return False
            End If
        Else
            dCommission = 0
            Return False
        End If

    End Function
    Public Shared Function ReplaceQuotes2(ByVal sInput As String) As String
        Dim sSingle, sDouble, s As String

        Dim sb As New System.Text.StringBuilder(sInput.Trim)

        sSingle = Chr(34)
        sDouble = Chr(34) & Chr(34)

        sb.Replace("'", "''")
        sb.Replace(sSingle, sDouble)

        Return sb.ToString

    End Function
    Public Function GetSBODateString(ByVal DateVal As DateTime) As String
        Dim objBridge As SAPbobsCOM.SBObob
        objBridge = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoBridge)
        Return objBridge.Format_DateToString(DateVal).Fields.Item(0).Value
    End Function
    Public Shared Sub GetTypeAndKey(ByVal oForm As SAPbouiCOM.Form, ByVal sTypeItem As String, ByRef sType As String, ByVal KeyItem As String, ByRef sKey As String, ByVal iRow As String, ByVal sGrid As String)

        Dim oGrid As SAPbouiCOM.Grid
        Dim oDT As SAPbouiCOM.DataTable

        oGrid = oForm.Items.Item(sGrid).Specific
        oDT = oGrid.DataTable
        sType = oDT.GetValue(sTypeItem, iRow)
        sKey = oDT.GetValue(KeyItem, iRow)

    End Sub
    Public Shared Function OpenLinkedForm(ByVal sKey As String, ByVal sType As String) As SAPbouiCOM.Form

        Dim oMenuItem As SAPbouiCOM.MenuItem, oForm2 As SAPbouiCOM.Form

        If sKey = "" Then

            Exit Function
        End If


        Select Case sType.Trim
            Case "Invoice", "AP Invoice"
                oMenuItem = ClsSBO.objApplication.Menus.Item("2308")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("8").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "RC", "C"

                ClsSBO.objARRental.ActivateRentalForm(sKey)


            Case "Cr Memo", "Credit Memo"
                oMenuItem = ClsSBO.objApplication.Menus.Item("2309")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("8").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)


            Case "Jrnl Entry"
                oMenuItem = ClsSBO.objApplication.Menus.Item("1540")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("5").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "Goods Receipt"
                oMenuItem = ClsSBO.objApplication.Menus.Item("2306")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("8").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)


            Case "Goods Issue", "60", "GI"
                oMenuItem = ClsSBO.objApplication.Menus.Item("3079")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("7").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "PO", "AP PO", "22", "Purchase Order"
                oMenuItem = ClsSBO.objApplication.Menus.Item("2305")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("8").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)


            Case "AR Invoice", "13"
                oMenuItem = ClsSBO.objApplication.Menus.Item("2053")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("8").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "AR Credit Memo", "14"
                oMenuItem = ClsSBO.objApplication.Menus.Item("2055")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("8").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "Delivery", "15"
                oMenuItem = ClsSBO.objApplication.Menus.Item("2051")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("8").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "Sales Order", "17", "O", "S"
                oMenuItem = ClsSBO.objApplication.Menus.Item("2050")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("8").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "Q"
                oMenuItem = ClsSBO.objApplication.Menus.Item("2049")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("8").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "Service Call", "SC"
                oMenuItem = ClsSBO.objApplication.Menus.Item("3587")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("540000180").Specific.value = sKey
                oForm2.Items.Item("9").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "Return"
                oMenuItem = ClsSBO.objApplication.Menus.Item("2052")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("8").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "Purchase Request", "PRQ"
                oMenuItem = ClsSBO.objApplication.Menus.Item("39724")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("8").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "Inventory Transfer Request", "ITRQ"
                oMenuItem = ClsSBO.objApplication.Menus.Item("3088")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("11").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "FO", "WO", "WO Num"
                oForm2 = ClsSBO.objMaintWO.LoadForm("", sKey)

            Case "30", "Journal"

                oMenuItem = ClsSBO.objApplication.Menus.Item("1540")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("141").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)

            Case "OWTQ"
                oMenuItem = ClsSBO.objApplication.Menus.Item("3088")
                oMenuItem.Activate()
                oForm2 = ClsSBO.objApplication.Forms.ActiveForm
                oForm2.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm2.Items.Item("11").Specific.value = sKey
                oForm2.Items.Item("1").Click(SAPbouiCOM.BoCellClickType.ct_Regular)


        End Select

        Return oForm2

    End Function

    Public Shared Function BOdate(ByVal sstr As String) As String
        Dim sDt As String

        If sstr.Trim = "" Then
            Return sstr
        Else
            sDt = sstr.Substring(0, 4) & "-" & sstr.Substring(4, 2) & "-" & sstr.Substring(6, 2)
            Return sDt

        End If

    End Function
    Public Shared Function GetDIGRegion(ByVal sCostCenter As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String

        If ClsSBO.bDIG = False Then
            Exit Function
        End If

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "SELECT ""U_Region"" FROM ""@aiscsctr"" WHERE ""code"" = '" + sCostCenter + "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount <= 0 Then
            Dim ex As New Exception("Invalid Cost Center: " + sCostCenter)
            Throw ex
        Else
            Return rs.Fields.Item(0).Value
        End If

    End Function


#Region "Field Creations"
    '*****************************************************************
    'Type               : Procedure   
    'Name               : AddAlphaField
    'Parameter          : TableName,ColumnName,ColDescription,Size
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The AlphaFields
    '****************************************************************
    Public Sub AddAlphaField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal Size As Integer)
        Try
            addField(TableName, ColumnName, ColDescription, SAPbobsCOM.BoFieldTypes.db_Alpha, Size, SAPbobsCOM.BoFldSubTypes.st_None, "", "", "")
        Catch ex As Exception

            'MsgBox(ex.Message)
        End Try
    End Sub
    '*****************************************************************
    'Type               : Procedure   
    'Name               : AddAlphaMemoField
    'Parameter          : TableName,ColumnName,ColDescription,Size
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The AlphaMemoField
    '*****************************************************************
    Public Sub AddAlphaMemoField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal Size As Integer)
        Try
            addField(TableName, ColumnName, ColDescription, SAPbobsCOM.BoFieldTypes.db_Memo, Size, SAPbobsCOM.BoFldSubTypes.st_None, "", "", "")
        Catch ex As Exception

            'MsgBox(ex.Message)
        End Try
    End Sub
    '*****************************************************************
    'Type               : Procedure   
    'Name               : AddAlphaField
    'Parameter          : TableName,ColumnName,ColDescription,Size,
    '                     ValidValues,ValidDescriptions,SetValidValue
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The AlphaField
    '*****************************************************************
    Public Sub AddAlphaField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal Size As Integer, ByVal ValidValues As String, ByVal ValidDescriptions As String, ByVal SetValidValue As String)
        Try
            addField(TableName, ColumnName, ColDescription, SAPbobsCOM.BoFieldTypes.db_Alpha, Size, SAPbobsCOM.BoFldSubTypes.st_None, ValidValues, ValidDescriptions, SetValidValue)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    '*****************************************************************
    'Type               : Procedure   
    'Name               : addField
    'Parameter          : TableName,ColumnName,ColDescription,Size,
    '                     ValidValues,ValidDescriptions,SetValidValue
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The Field
    '*****************************************************************
    Public Sub addField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal FieldType As SAPbobsCOM.BoFieldTypes, ByVal Size As Integer, ByVal SubType As SAPbobsCOM.BoFldSubTypes, ByVal ValidValues As String, ByVal ValidDescriptions As String, ByVal SetValidValue As String)
        Dim intLoop, iCount, iRet, ierr As Integer, serr As String
        Dim strValue, strDesc As Array
        Dim objUserFieldMD As SAPbobsCOM.UserFieldsMD
        Try
            strValue = ValidValues.Split(Convert.ToChar(","))
            strDesc = ValidDescriptions.Split(Convert.ToChar(","))
            If (strValue.GetLength(0) <> strDesc.GetLength(0)) Then
                Throw New Exception("Invalid Valid Values")
            End If
            objUserFieldMD = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields)
            iCount = isColumnExist(TableName, ColumnName)
            If iCount = 0 Then
                objUserFieldMD.TableName = TableName
                objUserFieldMD.Name = ColumnName
                objUserFieldMD.Description = ColDescription
                objUserFieldMD.Type = FieldType
                If ColumnName = "CalCode" And TableName = "@B1FAM_FA_CLPER" Then
                    'objUserFieldMD.LinkedTable  = "B1FAM_FA_CLSET"
                End If
                If (FieldType <> SAPbobsCOM.BoFieldTypes.db_Numeric) Then
                    objUserFieldMD.Size = Size
                Else
                    objUserFieldMD.EditSize = Size
                End If
                objUserFieldMD.SubType = SubType

                For intLoop = 0 To strValue.GetLength(0) - 1
                    If intLoop > 0 Then
                        objUserFieldMD.ValidValues.Add()
                    End If
                    objUserFieldMD.ValidValues.Value = strValue(intLoop)
                    objUserFieldMD.ValidValues.Description = strDesc(intLoop)
                Next
                objUserFieldMD.DefaultValue = SetValidValue
                iRet = objUserFieldMD.Add()
                If (iRet <> 0) Then
                    If ClsSBO.bHANA = False Then
                        ClsSBO.oCompany.GetLastError(ierr, serr)
                        ClsSBO.objApplication.SetStatusBarMessage("addfield error - Table: " & TableName & " " & ColumnName & " " & serr)
                    End If
                    'updateLastErrorDetails(iRet)
                End If
            End If
        Catch ex As Exception
            MsgBox(ex.Message)
        Finally
            System.Runtime.InteropServices.Marshal.ReleaseComObject(objUserFieldMD)
            GC.Collect()
        End Try
    End Sub
    Public Sub AddValidValue(ByVal sTable As String, ByVal sColumn As String, ByVal sValue As String, ByVal sDesc As String)
        Dim objUserFieldMD As SAPbobsCOM.UserFieldsMD, bFound, bFoundKey As Boolean, i As Integer, sKey As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, iFieldId As String, iret, ierr As Integer, serr As String

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "SELECT ""FieldID"" FROM CUFD WHERE ""TableID"" = '" & sTable & "'"
        sSQL &= "  AND ""AliasID"" = '" & sColumn & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount <= 0 Then
            Exit Sub
        Else
            iFieldId = rs.Fields.Item(0).Value
        End If

        ReleaseMDObject(rs)

        objUserFieldMD = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields)
        bFound = objUserFieldMD.GetByKey(sTable, iFieldId)

        If bFound = True Then
            bFoundKey = False
            Try
                For i = 0 To objUserFieldMD.ValidValues.Count - 1
                    objUserFieldMD.ValidValues.SetCurrentLine(i)
                    sKey = objUserFieldMD.ValidValues.Value
                    If sKey = sValue Then
                        bFoundKey = True
                        Exit For
                    End If
                Next

                If bFoundKey = False Then
                    objUserFieldMD.ValidValues.Add()
                    objUserFieldMD.ValidValues.Value = sValue
                    objUserFieldMD.ValidValues.Description = sDesc
                    iret = objUserFieldMD.Update()
                    If iret <> 0 Then
                        ClsSBO.oCompany.GetLastError(ierr, serr)

                    End If
                End If

            Catch ex As Exception
                Throw ex
            End Try
        End If

    End Sub
    '*****************************************************************
    'Type               : Procedure   
    'Name               : AddNumericField
    'Parameter          : TableName,ColumnName,ColDescription,Size,
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The NumericField
    '*****************************************************************
    Public Sub AddNumericField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal Size As Integer)
        Try
            addField(TableName, ColumnName, ColDescription, SAPbobsCOM.BoFieldTypes.db_Numeric, Size, SAPbobsCOM.BoFldSubTypes.st_None, "", "", "")
        Catch ex As Exception
            'MsgBox(ex.Message)
        End Try
    End Sub
    '*****************************************************************
    'Type               : Procedure   
    'Name               : AddNumericField
    'Parameter          : TableName,ColumnName,ColDescription,Size,
    '                     ValidValues,ValidDescriptions,DefaultValue
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The NumericField
    '*****************************************************************
    Public Sub AddNumericField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal Size As Integer, ByVal ValidValues As String, ByVal ValidDescriptions As String, ByVal DefultValue As String)
        Try
            addField(TableName, ColumnName, ColDescription, SAPbobsCOM.BoFieldTypes.db_Numeric, Size, SAPbobsCOM.BoFldSubTypes.st_None, ValidValues, ValidDescriptions, DefultValue)
        Catch ex As Exception
            'MsgBox(ex.Message)
        End Try
    End Sub
    '*****************************************************************
    'Type               : Procedure   
    'Name               : AddFloatField
    'Parameter          : TableName,ColumnName,ColDescription,SubType,
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The FloatField
    '*****************************************************************
    Public Sub AddFloatField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal SubType As SAPbobsCOM.BoFldSubTypes)
        Try
            addField(TableName, ColumnName, ColDescription, SAPbobsCOM.BoFieldTypes.db_Float, 0, SubType, "", "", "")
        Catch ex As Exception
            'MsgBox(ex.Message)
        End Try
    End Sub
    '*****************************************************************
    'Type               : Procedure   
    'Name               : AddDateField
    'Parameter          : TableName,ColumnName,ColDescription,SubType,
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Create The DateField
    '*****************************************************************
    Public Sub AddDateField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal SubType As SAPbobsCOM.BoFldSubTypes)
        Try
            addField(TableName, ColumnName, ColDescription, SAPbobsCOM.BoFieldTypes.db_Date, 0, SubType, "", "", "")
        Catch ex As Exception
            'MsgBox(ex.Message)
        End Try
    End Sub
    '*****************************************************************
    'Type               : Function  
    'Name               : isColumnExist
    'Parameter          : TableName,ColumnName
    'Return Value       : Boolean
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Coloumn Exist
    '*****************************************************************
    Private Function isColumnExist(ByVal TableName As String, ByVal ColumnName As String) As Integer
        Dim objRecordSet As SAPbobsCOM.Recordset, sSQL As String, i As Integer

        objRecordSet = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        Try
            sSQL = "SELECT COUNT(*) FROM CUFD WHERE ""TableID"" = '" & TableName & "'  AND ""AliasID"" = '" & ColumnName & "'"
            objRecordSet.DoQuery(sSQL)
            i = objRecordSet.Fields.Item(0).Value
            Return i
        Catch ex As Exception
            Throw ex
        Finally
            System.Runtime.InteropServices.Marshal.ReleaseComObject(objRecordSet)
            GC.Collect()

        End Try
    End Function
#End Region

#End Region

#Region "GetEditTextValue"
    '*****************************************************************
    'Type               : Function   
    'Name               : GetEditText
    'Parameter          : Form,FormUID
    'Return Value       : String
    'Author             : Dev-6
    'Created Date       : 08-01-2007
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Return Edit Text Value
    '*****************************************************************
    Public Function GetEditText(ByVal aForm As SAPbouiCOM.Form, ByVal aUID As String) As String
        objEdit = aForm.Items.Item(aUID).Specific
        Return Convert.ToString(objEdit.Value)
    End Function
    Public Function GetEditText(ByVal aFormUID As String, ByVal aUID As String) As String
        objform = objApplication.Forms.Item(aFormUID)
        objEdit = objform.Items.Item(aUID).Specific
        Return Convert.ToString(objEdit.Value)
    End Function
#End Region

#Region "SetEditTextValue"
    '*****************************************************************
    'Type               : Procedure
    'Name               : SetEditText
    'Parameter          : Form,FormUID,value
    'Return Value       : 
    'Author             : Dev-6
    'Created Date       : 08-01-2007
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To set Value to Edit Text Box
    '*****************************************************************
    Public Sub SetEditText(ByVal aForm As SAPbouiCOM.Form, ByVal aUID As String, ByVal aVal As String)
        objEdit = aForm.Items.Item(aUID).Specific
        objEdit.Value = aVal
    End Sub
    Public Sub SetEditText(ByVal aFormUID As String, ByVal aUID As String, ByVal aVal As String)
        objform = objApplication.Forms.Item(aFormUID)
        objEdit = objform.Items.Item(aUID).Specific
        objEdit.Value = aVal
    End Sub
#End Region



#Region "Add Coloumns"
    '*****************************************************************
    'Type               : Procedure
    'Name               : Addcol
    'Parameter          : strTab,strCol,strDesc,nType,nEditSize,nSubType
    'Return Value       : 
    'Author             : Dev-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Add Coloumns
    '******************************************************************
    Private Sub AddCol(ByVal strTab As String, ByVal strCol As String, ByVal strDesc As String, ByVal nType As Integer, Optional ByVal nEditSize As Integer = 10, Optional ByVal nSubType As Integer = 0)
        Dim oUFields As SAPbobsCOM.UserFieldsMD
        Dim nError As Integer
        oUFields = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields)
        oUFields.TableName = strTab
        oUFields.Name = strCol
        oUFields.Type = nType
        oUFields.SubType = nSubType
        oUFields.Description = strDesc
        oUFields.EditSize = nEditSize
        nError = oUFields.Add()
        System.Runtime.InteropServices.Marshal.ReleaseComObject(oUFields)
        GC.Collect()
        GC.WaitForPendingFinalizers()
        If nError <> 0 Then
            'MsgBox(strCol & " table could not be added")
        End If
    End Sub
#End Region

#Region "Load XML"
    '*****************************************************************
    'Type               : Procedure  
    'Name               : LoadFromXML
    'Parameter          : FileName
    'Return Value       : 
    'Author             : Dev-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To Load XML file based on FileName
    '*****************************************************************
    Public Shared Sub LoadFromXML(ByRef FileName As String)
        Dim oXmlDoc As Xml.XmlDocument
        oXmlDoc = New Xml.XmlDocument
        Dim sPath As String
        Try
            oXmlDoc.Load(FileName)
            objApplication.LoadBatchActions(oXmlDoc.InnerXml)
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub
#End Region

#Region "Load Menu XML"
    '*****************************************************************
    'Type               : Procedure  
    'Name               : LoadMenu
    'Parameter          : XMLFile
    'Return Value       : 
    'Author             : Dev-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To Load XML file based on FileName
    '*****************************************************************
    Public Sub LoadMenu(ByVal XMLFile As String)
        Dim oXML As System.Xml.XmlDocument
        Dim strXML As String
        Try
            oXML = New System.Xml.XmlDocument
            oXML.Load(XMLFile)
            strXML = oXML.InnerXml()
            objApplication.LoadBatchActions(strXML)
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub
#End Region

#Region "Load Form"
    '*****************************************************************
    'Type               : Function   
    'Name               : LoadForm
    'Parameter          : XmlFile,FormType
    'Return Value       : SBO Form
    'Author             : Senthil Kumar B
    'Created Date       : 27-07-2006
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To Load XML file based on FormType
    '*****************************************************************
    Public Shared Function LoadForm(ByVal XMLFile As String, ByVal FormType As String, ByRef bFormOpen As Boolean, Optional bSuppressMessage As Boolean = False) As SAPbouiCOM.Form
        Dim oForm, oFormTest As SAPbouiCOM.Form, i, n, iMaxTop, iMaxLeft As Integer, s, sFormUID As String, bFound, bOK As Boolean, iUser As Integer

        s = System.Threading.Thread.CurrentThread.Name
        s = System.Threading.Thread.CurrentThread.CurrentCulture.Name


        Try

            ClsSBO.MinimizeMessages()

            'bFormOpen = False
            iMaxTop = 0
            iMaxLeft = 0

            If bFormOpen = False Then
                'Check to see if form is open
                For i = 0 To ClsSBO.objApplication.Forms.Count - 1
                    oForm = ClsSBO.objApplication.Forms.Item(i)
                    If oForm.TypeEx = FormType Then
                        oForm.Visible = True
                        bFormOpen = True
                        oForm.Select()
                        Return oForm
                    End If
                Next

            Else 'Open form even if one is already open

                'Find where the current copies are
                For i = 0 To ClsSBO.objApplication.Forms.Count - 1
                    oForm = ClsSBO.objApplication.Forms.Item(i)
                    If oForm.TypeEx = FormType Then
                        If oForm.Top > iMaxTop Then
                            iMaxTop = oForm.Top
                        End If
                        If oForm.Left > iMaxLeft Then
                            iMaxLeft = oForm.Left
                        End If
                    End If

                Next

            End If


            XMLFile = Application.StartupPath & "\" & XMLFile

            n = 1
            bFound = True
            Do While bFound = True
                sFormUID = FormType & "_" & objApplication.Forms.Count.ToString + n
                Try
                    oFormTest = ClsSBO.objApplication.Forms.Item(sFormUID)
                    n += 1
                Catch
                    bFound = False
                End Try
            Loop


            bFormOpen = False
            oForm = LoadForm(XMLFile, FormType, sFormUID, bSuppressMessage)
            If iMaxTop <> 0 Or iMaxLeft <> 0 Then
                iMaxTop = iMaxTop + 25
                iMaxLeft = iMaxLeft + 25
                oForm.Top = iMaxTop
                oForm.Left = iMaxLeft
            End If

            If bBoyum = True Then
                Boyum.BoyumExternalEventSender.InformEventToBoyumAddonLoad(ClsSBO.objApplication.AppId, oForm.UniqueID, ClsSBO.objApplication.Company.UserName, Environment.UserName)
            End If

            Return oForm

        Catch ex As Exception
            If bSuppressMessage = False Then
                MsgBox(ex.Message & " " & ex.StackTrace)
            End If
            Throw ex
        End Try


    End Function
    Public Shared Function CheckUserLicensePrivilege() As Boolean
        Dim bOK, bFound As Boolean
        Dim oUsers As SAPbobsCOM.Users, sYN As String

        Try

            oUsers = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUsers)

            bFound = oUsers.GetByKey(ClsSBO.oCompany.UserSignature)
            If bFound = False Then
                Dim ex As New Exception("User not found")
                Throw ex
            End If


            If oUsers.Superuser = SAPbobsCOM.BoYesNoEnum.tYES Then
                Return True
            End If


            sYN = ClsSBO.GetUserLicProperty("U_FAMeAdm")

            If IsNothing(sYN) Then
                Return False
            End If

            If sYN.Trim <> "Y" Then
                Return False
            Else
                Return True
            End If


        Catch ex As Exception
            Dim ex1 As New Exception("CheckUserLicensePrivilegeOK " & ex.Message)

        End Try


    End Function

    Public Shared Function LoadForm(ByVal XMLFile As String, ByVal FormType As String, ByVal FormUID As String, Optional bSuppressMessage As Boolean = False) As SAPbouiCOM.Form
        Dim oXML As System.Xml.XmlDocument, oForm As SAPbouiCOM.Form
        Dim objFormCreationParams As SAPbouiCOM.FormCreationParams
        Dim oNodeList As System.Xml.XmlNodeList
        Dim oNode As System.Xml.XmlNode, sXML As String
        Dim oAttribute As System.Xml.XmlAttribute

        Try
            oXML = New System.Xml.XmlDocument
            oXML.Load(XMLFile)
            'sXML = oXML.InnerXml
            'Set the color here
            oNodeList = oXML.GetElementsByTagName("form")
            oNode = oNodeList.Item(0)
            oAttribute = oNode.Attributes("color")
            oAttribute.Value = ClsSBO.sFormColor
            '
            AddDataSources(FormType, oXML)

            '
            objFormCreationParams = (objApplication.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams))
            objFormCreationParams.XmlData = oXML.InnerXml
            objFormCreationParams.FormType = FormType
            objFormCreationParams.UniqueID = FormUID
            oForm = objApplication.Forms.AddEx(objFormCreationParams)

            TranslateFormItems(oForm)

            Return oForm
        Catch ex As Exception
            If bSuppressMessage = False Then
                MsgBox(ex.Message & " " & ex.StackTrace)
            End If
            Throw ex
        End Try
    End Function
    Public Shared Function GetItemWhse(sItemCode As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sItemWH As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""DfltWH"" FROM OITM WHERE ""ItemCode"" = '" & sItemCode & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sItemWH = rs.Fields.Item(0).Value
        Else
            sItemWH = ""

        End If

        Return sItemWH

    End Function
    Public Shared Function IsTableEmpty(sTableName) As Boolean
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, iCount As Integer
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "Select count(*) from """ & sTableName.trim & """"
        rs.DoQuery(sSQL)
        iCount = rs.Fields.Item(0).Value
        If iCount = 0 Then
            Return True
        Else
            Return False
        End If

    End Function
    Public Shared Function GetItemName(sItemCode As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sItemName As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""ItemName"" FROM OITM WHERE ""ItemCode"" = '" & sItemCode & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sItemName = rs.Fields.Item(0).Value
        Else
            sItemName = ""

        End If

        Return sItemName

    End Function
    Public Shared Sub TranslateComboBoxes(oForm As SAPbouiCOM.Form)
        Dim i, j As Integer, oItem As SAPbouiCOM.Item, oCombo As SAPbouiCOM.ComboBox
        Dim sNewDescription As String, rs As SAPbobsCOM.Recordset, sSQL, sLangId, sFormTypeEX As String
        Dim oValidValue As SAPbouiCOM.ValidValue, iAL As ArrayList, sAr(), sValue, sDescription As String
        Dim oValidValues As SAPbouiCOM.ValidValues
        'Dim oBtnCombo As SAPbouiCOM.ButtonCombo

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sLangId = oCompany.language

        If sLangId = "3" Then
            Exit Sub
        End If

        For i = 0 To oForm.Items.Count - 1
            oItem = oForm.Items.Item(i)


            Select Case oItem.Type

                Case SAPbouiCOM.BoFormItemTypes.it_COMBO_BOX ', SAPbouiCOM.BoFormItemTypes.it_BUTTON_COMBO
                    If oItem.Type = SAPbouiCOM.BoFormItemTypes.it_COMBO_BOX Then
                        oCombo = oItem.Specific
                        oValidValues = oCombo.ValidValues
                        'ElseIf oItem.Type = SAPbouiCOM.BoFormItemTypes.it_BUTTON_COMBO Then
                        '    oBtnCombo = oItem.Specific
                        '    oValidValues = oBtnCombo.ValidValues
                    End If

                    iAL = New ArrayList
                    For j = 0 To oValidValues.Count - 1
                        'Translate the list
                        sNewDescription = ""
                        ReDim sAr(1)
                        oValidValue = oValidValues.Item(j)
                        sAr(0) = oValidValue.Value
                        sDescription = oValidValue.Description
                        sAr(1) = sDescription

                        sSQL = "SELECT ""U_TranText"" FROM ""@B1FAM_FA_SDIS"" WHERE ""U_Type"" = 'TextType' AND ""U_LangID"" = '" & sLangId & "'"
                        sSQL &= " AND ""U_EnglText"" = '" & sDescription & "'"
                        rs.DoQuery(sSQL)
                        If rs.RecordCount > 0 Then
                            sNewDescription = rs.Fields.Item(0).Value
                            sAr(1) = sNewDescription
                        End If

                        iAL.Add(sAr)

                    Next

                    'Clear the valid values
                    For Each sAr In iAL
                        oValidValues.Remove(sAr(0), SAPbouiCOM.BoSearchKey.psk_ByValue)
                    Next

                    'Put the translations back in
                    For Each sAr In iAL
                        oValidValues.Add(sAr(0), sAr(1))
                    Next

            End Select
next_item:

        Next

    End Sub
    Public Shared Sub CopyUserFieldsFromMaintType(iWODocentry As Integer, sMaintType As String, Optional bSkipFields As Boolean = False)
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, iMaintEntry As Integer

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        If sMaintType.Trim = "" Then
            Return
        Else
            sSQL = "Select ""DocEntry"" from ""@B1FAM_FA_MRTP"" Where ""Code"" = '" & sMaintType.Trim & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                iMaintEntry = rs.Fields.Item(0).Value
                ClsSBO.CopyUserFields("@B1FAM_FA_MRTP", iMaintEntry, "@B1FAM_FA_MWOMD", iWODocentry, ClsSBO.bBrazil)
            End If
        End If

    End Sub
    Public Shared Sub CopyUserFields(sSourceTable As String, iSourceEntry As Integer, sTargetTable As String, iTargetEntry As Integer, Optional bSkipFields As Boolean = False)
        Dim sSQL, sAliasID As String, rs As SAPbobsCOM.Recordset
        Dim sb As System.Text.StringBuilder, sFieldList As String, sFieldName As String
        Dim sDblQuote, CRLF As String, bFirst As Boolean

        Try

            sDblQuote = Chr(34)
            CRLF = Chr(13) & Chr(10)
            bFirst = True

            rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            '1. Get List of Shared User Fields

            sSQL = " Select T0.""AliasID""  from CUFD  t0"
            sSQL &= " inner join CUFD t1 "
            sSQL &= "    on t1.""TableID"" = '" & sSourceTable.Trim & "'"
            sSQL &= "    and T1.""AliasID"" = T0.""AliasID"""
            sSQL &= " where t0.""TableID"" = '" & sTargetTable.Trim & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sb = New System.Text.StringBuilder("Update ")
                sb.Append(sDblQuote)
                sb.Append(sTargetTable.Trim)
                sb.Append(sDblQuote)
                'sb.Append(" t0 ")
                sb.Append(CRLF)
                Do While Not rs.EoF
                    sFieldName = rs.Fields.Item(0).Value
                    sFieldName = "U_" & sFieldName.Trim
                    If bSkipFields Then
                        If (sFieldName = "U_Technic" Or sFieldName = "U_TechName" Or sFieldName = "U_ItemCode") Then
                            GoTo SkipIt
                        End If
                    End If
                    If bFirst Then
                        sb.Append("Set ")
                        bFirst = False
                    Else
                        sb.Append(" ,")
                    End If

                    'sb.Append(" t0.")
                    sb.Append(sDblQuote)
                    sb.Append(sFieldName.Trim)
                    sb.Append(sDblQuote)
                    sb.Append(" = t1.")
                    sb.Append(sDblQuote)
                    sb.Append(sFieldName.Trim)
                    sb.Append(sDblQuote)
                    sb.Append(CRLF)
SkipIt:
                    rs.MoveNext()
                Loop

                sb.Append("From ")
                sb.Append(sDblQuote)
                sb.Append(sTargetTable.Trim)
                sb.Append(sDblQuote)
                sb.Append(" t0 ")
                sb.Append(CRLF)
                sb.Append(" inner join ")
                sb.Append(sDblQuote)
                sb.Append(sSourceTable.Trim)
                sb.Append(sDblQuote)
                sb.Append(" t1 on t1.")
                sb.Append(sDblQuote)
                sb.Append("DocEntry")
                sb.Append(sDblQuote)
                sb.Append(" = ")
                sb.Append(iSourceEntry.ToString)
                sb.Append(CRLF)
                sb.Append("Where t0.")
                sb.Append(sDblQuote)
                sb.Append("DocEntry")
                sb.Append(sDblQuote)
                sb.Append(" = ")
                sb.Append(iTargetEntry.ToString)
                sb.Append(CRLF)

            End If

            If bFirst = False Then
                sSQL = sb.ToString
                rs.DoQuery(sSQL)

            End If

        Catch ex As Exception

            Throw ex

        End Try


    End Sub
    Public Shared Function CopyAttachmentsFromMRTP(iWoDocentry As Integer) As Boolean
        Dim sSQL As String, rs, rs2 As SAPbobsCOM.Recordset
        Dim sFullPath, sDescr, sDate As String, iATLine As Integer, bCopied As Boolean

        If ClsSBO.bMWOAddAt = False Then
            Exit Function
        End If

        bCopied = False
        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        rs2 = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


        'Get the list of attachments from @B1FAM_FA_MRTPAT
        sSQL = " Select t0.""U_FPath"", t0.""U_Descr"" from ""@B1FAM_FA_MRTPAT"" t0"
        sSQL &= " Where t0.""Code"" in (Select Distinct(""U_MntType"") from ""@B1FAM_FA_MWODD"" t1 Where t1.""DocEntry"" = " & iWoDocentry.ToString & " )"
        rs.DoQuery(sSQL)
        If rs.RecordCount < 1 Then
            Exit Function
        End If

        'Get the next LineId
        sSQL = "Select Max(""LineId"") from ""@B1FAM_FA_MWOAT"" Where ""DocEntry"" = " & iWoDocentry.ToString
        rs2.DoQuery(sSQL)
        If rs2.RecordCount < 1 Then
            iATLine = 0
        Else
            Try
                iATLine = rs2.Fields.Item(0).Value
            Catch ex As Exception
                iATLine = 0
            End Try
        End If

        Do While Not rs.EoF

            sFullPath = rs.Fields.Item(0).Value
            sDescr = rs.Fields.Item(0).Value

            'Does it exist already
            sSQL = " Select ""DocEntry"" from ""@B1FAM_FA_MWOAT"" Where ""DocEntry"" = " & iWoDocentry.ToString
            sSQL &= " and Cast(""U_FPath"" as Varchar) = '" & sFullPath.Trim & "'"
            rs2.DoQuery(sSQL)
            If rs2.RecordCount < 1 Then
                'If it doesn't exist then insert
                sDate = Now.ToString("yyyy-MM-dd")
                iATLine += 1
                ClsSBO.objGenMaintWO.InsertOneWOAttachment(iWoDocentry, sFullPath, sDate, sDescr, iATLine)
                bCopied = True
            End If


            rs.MoveNext()
        Loop

        Return bCopied

    End Function
    Public Shared Sub TranslateFormItems(oForm As SAPbouiCOM.Form)
        Dim i As Integer, oItem As SAPbouiCOM.Item, oBtn As SAPbouiCOM.Button
        Dim sCaption, sNewCaption As String, rs As SAPbobsCOM.Recordset, sSQL, sLangId, sFormTypeEX As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sLangId = oCompany.language

        If sLangId = "3" Then
            Exit Sub
        End If

        For i = 0 To oForm.Items.Count - 1
            oItem = oForm.Items.Item(i)

            sNewCaption = ""
            Select Case oItem.Type

                Case SAPbouiCOM.BoFormItemTypes.it_BUTTON
                    oBtn = oItem.Specific
                    sCaption = oBtn.Caption
                    If sCaption = "" Then
                        GoTo next_item
                    End If
                    sSQL = "SELECT ""U_TranText"" FROM ""@B1FAM_FA_SDIS"" WHERE ""U_Type"" = 'TextType' AND ""U_LangID"" = '" & sLangId & "'"
                    sSQL &= " AND ""U_EnglText"" = '" & sCaption & "'"
                    rs.DoQuery(sSQL)
                    If rs.RecordCount > 0 Then
                        sNewCaption = rs.Fields.Item(0).Value
                        oBtn.Caption = sNewCaption
                    End If
            End Select
next_item:

        Next


        sFormTypeEX = oForm.TypeEx
        sSQL = "SELECT ""U_TranText"" FROM ""@B1FAM_FA_SDIS""WHERE ""U_Type"" = 'Title' AND ""U_LangID"" = '" & sLangId & "'"
        sSQL &= " AND ""U_Value1"" = '" & sFormTypeEX & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sNewCaption = rs.Fields.Item(0).Value
            oForm.Title = sNewCaption
        End If

    End Sub
    Public Shared Sub AddDataSources(ByVal FormType As String, ByVal oXML As System.Xml.XmlDocument)
        Dim sXML As String
        Dim oNodeList As System.Xml.XmlNodeList
        Dim oNode As System.Xml.XmlNode
        Dim oAttribute As System.Xml.XmlAttribute

        'Type 0 is integer - size = 4
        'Type 6 is float - size = 8
        'Type 8 is String - any size
        'Type 9 is String - up to 254
        'Type 10 is date - size 4

        Select Case FormType
            Case "B1FAM_FA_ARRENT"

                AddDataSource(oXML, "LastMode", "9", "40")
                AddDataSource(oXML, "NewContrct", "9", "40")
                'AddDataSource(oXML, "Select", "9", "1")
                AddDataSource(oXML, "rStatus", "9", "20")
                AddDataSource(oXML, "rDoctype", "9", "20")
                AddDataSource(oXML, "rPostDt1", "10", "4")
                AddDataSource(oXML, "rPostDt2", "10", "4")
                AddDataSource(oXML, "Delete", "9", "254")
                AddDataSource(oXML, "Enabled", "8", "1800")

            Case "B1FAM_FA_AssetSplit"
                AddDataSource(oXML, "LastMode", "9", "40")
                AddDataSource(oXML, "NewContrct", "9", "40")

            Case "B1FAM_FA_ARLsLong"

                AddDataSource(oXML, "LastMode", "9", "40")
                AddDataSource(oXML, "NewContrct", "9", "40")
                AddDataSource(oXML, "rStatus", "9", "20")
                AddDataSource(oXML, "rDoctype", "9", "20")
                AddDataSource(oXML, "rPostDt1", "10", "4")
                AddDataSource(oXML, "rPostDt2", "10", "4")
                AddDataSource(oXML, "Delete", "9", "254")
                AddDataSource(oXML, "Enabled", "8", "1800")


            Case "B1FAM_FA_CntrctMstr"
                AddDataSource(oXML, "fStatus", "9", "20")
                AddDataSource(oXML, "fAssetID", "9", "30")
                AddDataSource(oXML, "fPostDt1", "10", "4")
                AddDataSource(oXML, "fPostDt2", "10", "4")
                AddDataSource(oXML, "rStatus", "9", "20")
                AddDataSource(oXML, "rDoctype", "9", "20")
                AddDataSource(oXML, "rPostDt1", "10", "4")
                AddDataSource(oXML, "rPostDt2", "10", "4")
                AddDataSource(oXML, "MReqs", "0", "4")
                AddDataSource(oXML, "TotCost", "6", "8")
                AddDataSource(oXML, "Enabled", "8", "1800")


            Case "B1FAM_FA_MntReqMstr"

                AddDataSource(oXML, "AssetID1", "9", "30")
                AddDataSource(oXML, "TypeCod1", "9", "8")
                AddDataSource(oXML, "Prior1", "9", "1")
                AddDataSource(oXML, "Status1", "9", "1")
                AddDataSource(oXML, "ReqrdDt1", "10", "4")
                AddDataSource(oXML, "ClsedDt1", "10", "4")
                AddDataSource(oXML, "Schedld1", "9", "1")
                AddDataSource(oXML, "ContrId1", "9", "12")
                AddDataSource(oXML, "CntrTyp1", "9", "1")
                AddDataSource(oXML, "RespHrs1", "0", "4")
                AddDataSource(oXML, "ResTime1", "0", "4")
                AddDataSource(oXML, "IncPrts1", "9", "1")
                AddDataSource(oXML, "IncLabr1", "9", "1")
                AddDataSource(oXML, "IncTrvl1", "9", "1")
                AddDataSource(oXML, "ItemCode", "9", "20")
                AddDataSource(oXML, "AcctCode", "9", "210")
                AddDataSource(oXML, "LineId1", "0", "4")
                AddDataSource(oXML, "MntDesc1", "9", "254")
                AddDataSource(oXML, "EstCost1", "6", "8")
                AddDataSource(oXML, "ActCost1", "6", "8")
                AddDataSource(oXML, "rStatus", "9", "1")
                AddDataSource(oXML, "rDoctype", "9", "10")
                AddDataSource(oXML, "rPostDt1", "10", "4")
                AddDataSource(oXML, "rPostDt2", "10", "4")

                'Set the mode to find
                'oNodeList = oXML.GetElementsByTagName("form")
                'oNode = oNodeList.Item(0)
                'oAttribute = oNode.Attributes("mode")
                'oAttribute.Value = "0"

            Case "B1FAM_FA_AssetMaster"

                AddDataSource(oXML, "cCStat", "9", "4")
                BindData(oXML, "cCStat", "cCStat")
                AddDataSource(oXML, "fStatus", "9", "20")
                AddDataSource(oXML, "fAssetID", "9", "30")
                AddDataSource(oXML, "fPostDt1", "10", "4")
                AddDataSource(oXML, "fPostDt2", "10", "4")
                AddDataSource(oXML, "GroupCode", "9", "40")
                AddDataSource(oXML, "Enabled", "8", "1800")
                AddDataSource(oXML, "Delete", "9", "254")
                AddDataSource(oXML, "Delete2", "9", "254")
                '
                AddDataSource(oXML, "OrgCost1", "6", "8")
                BindData(oXML, "75", "OrgCost1")
                AddDataSource(oXML, "OrgCost2", "6", "8")
                BindData(oXML, "175", "OrgCost2")
                AddDataSource(oXML, "OrgCost3", "6", "8")
                BindData(oXML, "180", "OrgCost3")
                '
                AddDataSource(oXML, "CosBas1", "6", "8")
                BindData(oXML, "77", "CosBas1")
                AddDataSource(oXML, "CosBas2", "6", "8")
                BindData(oXML, "176", "CosBas2")
                AddDataSource(oXML, "CosBas3", "6", "8")
                BindData(oXML, "181", "CosBas3")
                '
                AddDataSource(oXML, "SalvAmt1", "6", "8")
                BindData(oXML, "79", "SalvAmt1")
                AddDataSource(oXML, "SalvAmt2", "6", "8")
                BindData(oXML, "177", "SalvAmt2")
                AddDataSource(oXML, "SalvAmt3", "6", "8")
                BindData(oXML, "182", "SalvAmt3")

                AddDataSource(oXML, "DecBal1", "6", "8")
                BindData(oXML, "277", "DecBal1")
                AddDataSource(oXML, "DecBal2", "6", "8")
                BindData(oXML, "278", "DecBal2")
                AddDataSource(oXML, "DecBal3", "6", "8")
                BindData(oXML, "279", "DecBal3")
                '
                AddDataSource(oXML, "RemPer1", "6", "8")
                BindData(oXML, "144", "RemPer1")
                AddDataSource(oXML, "RemPer2", "6", "8")
                BindData(oXML, "146", "RemPer2")
                AddDataSource(oXML, "RemPer3", "6", "8")
                BindData(oXML, "148", "RemPer3")
                '
                AddDataSource(oXML, "BegDep1", "10", "4")
                BindData(oXML, "97", "BegDep1")
                AddDataSource(oXML, "BegDep2", "10", "4")
                BindData(oXML, "129", "BegDep2")
                AddDataSource(oXML, "BegDep3", "10", "4")
                BindData(oXML, "134", "BegDep3")
                '
                AddDataSource(oXML, "DepThru1", "10", "4")
                BindData(oXML, "99", "DepThru1")
                AddDataSource(oXML, "DepThru2", "10", "4")
                BindData(oXML, "130", "DepThru2")
                AddDataSource(oXML, "DepThru3", "10", "4")
                BindData(oXML, "135", "DepThru3")
                '
                AddDataSource(oXML, "LTDDep1", "6", "8")
                BindData(oXML, "101", "LTDDep1")
                AddDataSource(oXML, "LTDDep2", "6", "8")
                BindData(oXML, "131", "LTDDep2")
                AddDataSource(oXML, "LTDDep3", "6", "8")
                BindData(oXML, "136", "LTDDep3")
                '
                AddDataSource(oXML, "YTDDep1", "6", "8")
                BindData(oXML, "103", "YTDDep1")
                AddDataSource(oXML, "YTDDep2", "6", "8")
                BindData(oXML, "132", "YTDDep2")
                AddDataSource(oXML, "YTDDep3", "6", "8")
                BindData(oXML, "137", "YTDDep3")
                '
                AddDataSource(oXML, "NetBook1", "6", "8")
                BindData(oXML, "109", "NetBook1")
                AddDataSource(oXML, "NetBook2", "6", "8")
                BindData(oXML, "133", "NetBook2")
                AddDataSource(oXML, "NetBook3", "6", "8")
                BindData(oXML, "138", "NetBook3")
                '
                AddDataSource(oXML, "MeterType", "9", "8")
                BindData(oXML, "299", "MeterType")
                AddDataSource(oXML, "Level", "9", "8")
                BindData(oXML, "307", "Level")
                AddDataSource(oXML, "FromDate13", "10", "4")
                BindData(oXML, "301", "FromDate13")
                AddDataSource(oXML, "ToDate13", "10", "4")
                BindData(oXML, "303", "ToDate13")
                AddDataSource(oXML, "FA_MtrAdd", "9", "20")
                BindData(oXML, "309", "FA_MtrAdd")

        End Select


        sXML = oXML.InnerXml

    End Sub
    Public Shared Sub AddDataSource(ByVal oXML As System.Xml.XmlDocument, ByVal sUid As String, ByVal sType As String, ByVal sSize As String)
        Dim oNodeList As System.Xml.XmlNodeList
        Dim oNode, oActionAddNode, oNewNode As System.Xml.XmlNode
        Dim oAttribute As System.Xml.XmlAttribute
        Dim oNewElement As System.Xml.XmlElement, attr As System.Xml.XmlAttribute


        'Get the "userdatasources" node
        oNodeList = oXML.GetElementsByTagName("userdatasources")
        oNode = oNodeList.Item(0)
        'Get the Action Node
        oActionAddNode = oNode.ChildNodes.Item(0)
        'Create the new element and add the attributes
        oNewElement = oXML.CreateElement("datasource")
        '
        oAttribute = oXML.CreateAttribute("uid")
        oAttribute.Value = sUid
        oNewElement.Attributes.Append(oAttribute)
        '
        oAttribute = oXML.CreateAttribute("type")
        oAttribute.Value = sType
        oNewElement.Attributes.Append(oAttribute)
        '
        oAttribute = oXML.CreateAttribute("size")
        oAttribute.Value = sSize
        oNewElement.Attributes.Append(oAttribute)
        'Add the new element to the datasources/add collection
        oActionAddNode.AppendChild(oNewElement)


    End Sub
    Public Shared Sub ClearValidValues(oValidValues As SAPbouiCOM.ValidValues)
        Dim i As Integer, sValue As String, oCombo As SAPbouiCOM.ComboBox
        Dim al As New ArrayList


        For i = 0 To oValidValues.Count - 1

            al.Add(oValidValues.Item(i).Value)

        Next

        For i = 0 To al.Count - 1

            sValue = al(i).ToString

            Try
                oValidValues.Remove(sValue, SAPbouiCOM.BoSearchKey.psk_ByValue)
            Catch ex As Exception

            End Try


        Next


    End Sub
    Public Shared Sub ClearValidValues(ByVal oForm As SAPbouiCOM.Form, ByVal sItem As String)
        Dim i As Integer, sValue As String, oCombo As SAPbouiCOM.ComboBox
        Dim al As New ArrayList


        oCombo = oForm.Items.Item(sItem).Specific


        For i = 0 To oCombo.ValidValues.Count - 1

            al.Add(oCombo.ValidValues.Item(i).Value)

        Next

        For i = 0 To al.Count - 1

            sValue = al(i).ToString

            Try
                oCombo.ValidValues.Remove(sValue, SAPbouiCOM.BoSearchKey.psk_ByValue)
            Catch ex As Exception

            End Try


        Next
        oCombo.ValidValues.Add("", "")
        oCombo.Select("", SAPbouiCOM.BoSearchKey.psk_ByValue)


    End Sub
    Public Shared Sub BindData(ByVal oXML As System.Xml.XmlDocument, ByVal sUid As String, ByVal sDataSource As String)
        Dim oNodeList As System.Xml.XmlNodeList, sXPath As String
        Dim oNode, oSpecificNode, oDataBindNode, oNewNode As System.Xml.XmlNode
        Dim oVVNode, oActionNode As System.Xml.XmlNode
        Dim oAttribute As System.Xml.XmlAttribute, s As String
        Dim oNewElement As System.Xml.XmlElement, attr As System.Xml.XmlAttribute

        Try



            'Get the node for this item
            sXPath = "//item[@uid='" & sUid & "']"
            oNodeList = oXML.SelectNodes(sXPath)
            oNode = oNodeList.Item(0)

            oSpecificNode = GetNodeByName(oNode.ChildNodes, "specific")

            oDataBindNode = GetNodeByName(oSpecificNode.ChildNodes, "databind") 'Might not exist
            Try
                oDataBindNode.Attributes("databound").Value = "1"
                oDataBindNode.Attributes("alias").Value = sDataSource
            Catch 'if databind node does not exist then create it

                oDataBindNode = oXML.CreateNode("element", "databind", "")
                oSpecificNode.AppendChild(oDataBindNode)
                oAttribute = oXML.CreateAttribute("databound")
                oDataBindNode.Attributes.Append(oAttribute)
                oDataBindNode.Attributes("databound").Value = "1"
                oAttribute = oXML.CreateAttribute("alias")
                oDataBindNode.Attributes.Append(oAttribute)
                oDataBindNode.Attributes("alias").Value = sDataSource

            End Try





            ''Get the "Specific" Node
            'oSpecificNode = oNode.SelectSingleNode("specific")

            ' ''
            ''Get the ValidValues node
            'oVVNode = oNode.SelectSingleNode("ValidValues")


            ''Get the Add node
            'oActionNode = oVVNode.SelectSingleNode("action")


            ''Create the new element and add the attributes
            'oNewElement = oXML.CreateElement("ValidValue")
            ''
            'oAttribute = oXML.CreateAttribute("value")
            'oAttribute.Value = "O"
            'oAttribute = oXML.CreateAttribute("description")
            'oAttribute.Value = "Open"
            'oNewElement.Attributes.Append(oAttribute)
            ''
            'oActionNode.AppendChild(oNewElement)

        Catch ex As Exception
            s = ex.Message
            s = ex.StackTrace
            Throw ex
        End Try

    End Sub
    Public Shared Function GetNodeByName(ByVal oNodelist As System.Xml.XmlNodeList, ByVal sName As String) As System.Xml.XmlNode

        Dim i As Integer, oNode, oNode2 As System.Xml.XmlNode, sName2 As String


        For i = 0 To oNodelist.Count - 1


            oNode = oNodelist.Item(i)
            sName2 = oNode.Name
            If sName = sName2 Then
                oNode = oNodelist.Item(i)
                Return oNode

            End If

        Next

        Return oNode

    End Function
    Public Shared Sub AddValidValueXML(ByVal oXML As System.Xml.XmlDocument, ByVal sUid As String, ByVal sValue As String, ByVal sDescription As String)
        Dim oNodeList As System.Xml.XmlNodeList, sXPath, sXML As String
        Dim oNode, oSpecificNode, oVVNode, oActionNode As System.Xml.XmlNode
        Dim oAttribute As System.Xml.XmlAttribute
        Dim oNewElement As System.Xml.XmlElement, attr As System.Xml.XmlAttribute



        'Get the node for this item
        sXPath = "//item[@uid='" & sUid & "']"
        oNode = oXML.SelectSingleNode(sXPath)

        sXML = oXML.InnerXml

        oNodeList = oXML.SelectNodes(sXPath)
        oNode = oNodeList.Item(0)

        'Get the "Specific" Node
        oSpecificNode = oNode.SelectSingleNode("specific")

        oSpecificNode = GetNodeByName(oNode.ChildNodes, "specific")


        ''
        'Get the ValidValues node
        oVVNode = oNode.SelectSingleNode("ValidValues")

        'Get the Add node
        oActionNode = oVVNode.SelectSingleNode("action")


        'Create the new element and add the attributes
        oNewElement = oXML.CreateElement("ValidValue")
        '
        oAttribute = oXML.CreateAttribute("value")
        oAttribute.Value = sValue
        oAttribute = oXML.CreateAttribute("description")
        oAttribute.Value = sDescription
        oNewElement.Attributes.Append(oAttribute)
        '
        oActionNode.AppendChild(oNewElement)


    End Sub


#End Region

#Region "ToDate"
    '*****************************************************************
    'Type               : Function   
    'Name               : ToDate
    'Parameter          : sDate
    'Return Value       : DateTime
    'Author             : Dev-6
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Convert The String To DateTime 
    '*****************************************************************
#End Region

#Region "DateFormat"
    '*****************************************************************
    'Type               : Function   
    'Name               : ToDate
    'Parameter          : sDate
    'Return Value       : DateTime
    'Author             : Dev-6
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Convert The String To DateTime 
    '*****************************************************************

    Public Shared Function dateFormat(ByVal sDate As DateTime) As DateTime
        Dim ObjDtRecSet As SAPbobsCOM.Recordset
        Dim strFormat, strSqlDt As String
        ObjDtRecSet = objFA.objSBOAPI.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        strSqlDt = "SELECT ""DateFormat"" FROM OADM"
        ObjDtRecSet.DoQuery(strSqlDt)
        strFormat = ObjDtRecSet.Fields.Item("DateFormat").Value
        If strFormat = "0" Then
            sDate = sDate.ToString("dd/MM/yy")
        ElseIf strFormat = "1" Then
            sDate = sDate.ToString("dd/MM/yyyy")
        ElseIf strFormat = "2" Then
            sDate = sDate.ToString("MM/dd/yy")
        ElseIf strFormat = "3" Then
            sDate = sDate.ToString("MM/dd/yyyy")
        ElseIf strFormat = "4" Then
            sDate = sDate.ToString("yyyy/MM/dd")
        ElseIf strFormat = "5" Then
            sDate = sDate.ToString("dd/Month/yyyy")
        ElseIf strFormat = "6" Then
            sDate = sDate.ToString("yy/MM/dd")
        End If
        Return sDate.Parse(sDate)


    End Function
#End Region

#Region "Business Objects"
    '*****************************************************************
    'Type               : Function   
    'Name               : GetBusinessObject
    'Parameter          : BOobjectTypes
    'Return Value       : Object
    'Author             : DEV-3
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To Create instance to the give object
    '*****************************************************************
    Public Function GetBusinessObject(ByVal ObjectType As SAPbobsCOM.BoObjectTypes) As Object
        Return oCompany.GetBusinessObject(ObjectType)
    End Function
    '*****************************************************************
    'Type               : Function   
    'Name               : CreateUIObject
    'Parameter          : BOCreatableobjectType
    'Return Value       : Object
    'Author             : DEV-3
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To Create instance to the give UIObject
    '*****************************************************************
    Public Function CreateUIObject(ByVal Type As SAPbouiCOM.BoCreatableObjectType) As Object
        Return objApplication.CreateObject(Type)
    End Function
#End Region

#Region "Filters"
    '*****************************************************************
    'Type               : Procedure    
    'Name               : Filters
    'Parameter          : EventFilters
    'Return Value       : 
    'Author             : Dev 2
    'Created Date       : 14-09-2006
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To set Event Filters to the Application
    '******************************************************************
    Public Sub SetFilter(ByVal Filters As SAPbouiCOM.EventFilters)
        ClsSBO.objApplication.SetFilter(Filters)
    End Sub
    '*****************************************************************
    'Type               : Procedure    
    'Name               : Filters
    'Parameter          : 
    'Return Value       : 
    'Author             : Dev 2
    'Created Date       : 14-09-2006
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : To set Event Filters to the Application
    '*****************************************************************
    Public Sub SetFilter()
        Dim objFilters As SAPbouiCOM.EventFilters
        Dim objFilter As SAPbouiCOM.EventFilter
        Dim s As String

        Try

            objFilters = New SAPbouiCOM.EventFilters

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_LOAD) '
            '   
            objFilter.AddEx("B1FAM_FA_UDO_45")
            objFilter.AddEx("B1FAM_FA_SetBrz")
            objFilter.AddEx("B1FAM_FA_SerBatNum")
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("133") 'AR Invoice
            objFilter.AddEx("140") 'AR 
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_ASLST")
            objFilter.AddEx("B1FAM_FA_GENMWO")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_MaintType")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("150")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FA_FA_SpreadCosts")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_CMVUpdt")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ARAstLst")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_LMAINT")
            objFilter.AddEx("B1FAM_FA_BkUpdate")
            objFilter.AddEx("B1FAM_FA_FrmInven")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            objFilter.AddEx("142")
            objFilter.AddEx("720")
            objFilter.AddEx("1250000940")
            objFilter.AddEx("143")
            objFilter.AddEx("149")
            objFilter.AddEx("139")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_RQType")
            objFilter.AddEx("B1FAM_FA_GENREC")
            objFilter.AddEx("B1FAM_FA_DLLook")
            objFilter.AddEx("1470000200")


            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD)
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_UDO_01")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FA_FA_SpreadCosts")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_LMAINT")
            objFilter.AddEx("B1FAM_FA_BkUpdate")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            'objFilter.AddEx("133")
            objFilter.AddEx("143")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_RQType")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
            objFilter.AddEx("FA_Lic")
            objFilter.AddEx("B1FAM_FA_SetBrz")
            objFilter.AddEx("B1FAM_FA_ListForm")
            objFilter.AddEx("B1FAM_FA_SerBatNum")
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_ASLST")
            objFilter.AddEx("B1FAM_FA_ARRentalScan")
            objFilter.AddEx("133") 'AR Invoice
            objFilter.AddEx("140") 'Delivery
            objFilter.AddEx("B1FAM_FA_GENMWO")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_MaintType")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("150")
            objFilter.AddEx("149")
            objFilter.AddEx("139")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FA_FA_SpreadCosts")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_CMVUpdt")
            objFilter.AddEx("B1FAM_FA_ProjList")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ARAstLst")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_LMAINT")
            objFilter.AddEx("B1FAM_FA_BkUpdate")
            objFilter.AddEx("B1FAM_FA_FrmInven")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141") 'AP Invoice
            objFilter.AddEx("142") 'Purchse Order
            objFilter.AddEx("720")
            objFilter.AddEx("1250000940")
            objFilter.AddEx("143")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            objFilter.AddEx("B1FAM_FA_Deprec") 'Item Pressed
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_RQType")
            objFilter.AddEx("B1FAM_FA_Lease")
            objFilter.AddEx("B1FAM_FA_RECRHD")
            objFilter.AddEx("B1FAM_FA_GENREC")
            objFilter.AddEx("B1FAM_FA_DLLook")
            objFilter.AddEx("1470000200")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_CLICK)
            objFilter.AddEx("FA_Lic")
            objFilter.AddEx("B1FAM_FA_SetBrz")
            objFilter.AddEx("B1FAM_FA_ListForm")
            objFilter.AddEx("B1FAM_FA_SerBatNum")
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_ASLST")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_MaintType")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FA_FA_SpreadCosts")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ProjList")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_LMAINT")
            objFilter.AddEx("B1FAM_FA_BkUpdate")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            'objFilter.AddEx("133")
            objFilter.AddEx("143")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            'objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_Lease")
            objFilter.AddEx("B1FAM_FA_RECRHD")
            objFilter.AddEx("B1FAM_FA_GENREC")
            objFilter.AddEx("B1FAM_FA_DLLook")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST)
            objFilter.AddEx("B1FAM_FA_SetBrz")
            objFilter.AddEx("B1FAM_FA_SerBatNum")
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_ASLST")
            objFilter.AddEx("B1FAM_FA_GENMWO")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_MaintType")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("150")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FA_FA_SpreadCosts")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ProjList")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_LMAINT")
            objFilter.AddEx("B1FAM_FA_FrmInven")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            'objFilter.AddEx("133")
            objFilter.AddEx("143")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            objFilter.AddEx("B1FAM_FA_Deprec") 'Choose From
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            'objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_Lease")
            objFilter.AddEx("B1FAM_FA_RECRHD")
            objFilter.AddEx("B1FAM_FA_DLLook")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_COMBO_SELECT)
            objFilter.AddEx("B1FAM_FA_SetBrz")
            objFilter.AddEx("B1FAM_FA_SerBatNum")
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_ASLST")
            objFilter.AddEx("B1FAM_FA_GENMWO")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_MaintType")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FA_FA_SpreadCosts")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ProjList")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_LMAINT")
            objFilter.AddEx("B1FAM_FA_BkUpdate")
            objFilter.AddEx("B1FAM_FA_FrmInven")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            'objFilter.AddEx("133")
            objFilter.AddEx("143")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            'objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_Lease")
            objFilter.AddEx("B1FAM_FA_RECRHD")
            objFilter.AddEx("B1FAM_FA_GENREC")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_MENU_CLICK)
            objFilter.AddEx("FA_Lic")
            objFilter.AddEx("B1FAM_FA_SerBatNum")
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_ASLST")
            objFilter.AddEx("B1FAM_FA_GENMWO")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_MaintType")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FA_FA_SpreadCosts")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_FrmInven")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            objFilter.AddEx("143")
            'objFilter.AddEx("133")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            'objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_RQType")
            objFilter.AddEx("B1FAM_FA_Lease")
            objFilter.AddEx("B1FAM_FA_RECRHD")
            objFilter.AddEx("B1FAM_FA_DLLook")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_KEY_DOWN)
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_FrmInven")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            objFilter.AddEx("143")
            'objFilter.AddEx("133")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            'objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_RQType")
            objFilter.AddEx("B1FAM_FA_Lease")
            objFilter.AddEx("B1FAM_FA_RECRHD")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_GOT_FOCUS)
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_FrmInven")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            objFilter.AddEx("143")
            'objFilter.AddEx("133")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            'objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_VALIDATE)
            objFilter.AddEx("B1FAM_FA_SetBrz")
            objFilter.AddEx("B1FAM_FA_SerBatNum")
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_ASLST")
            objFilter.AddEx("B1FAM_FA_GENMWO")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_MaintType")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FA_FA_SpreadCosts")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ProjList")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_FrmInven")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            objFilter.AddEx("143")
            'objFilter.AddEx("133")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            'objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_RQType")
            objFilter.AddEx("B1FAM_FA_Lease")
            objFilter.AddEx("B1FAM_FA_RECRHD")


            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_RIGHT_CLICK)
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            objFilter.AddEx("143")
            'objFilter.AddEx("133")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            'objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_RESIZE)
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_LMAINT")
            objFilter.AddEx("B1FAM_FA_FrmInven")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            objFilter.AddEx("143")
            'objFilter.AddEx("133")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            'objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_LOST_FOCUS)
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            objFilter.AddEx("143")
            'objFilter.AddEx("133")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            'objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_DOUBLE_CLICK)
            objFilter.AddEx("B1FAM_FA_SerBatNum")
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_ASLST")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_MaintType")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ProjList")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("392")
            objFilter.AddEx("143")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_RQType")
            objFilter.AddEx("B1FAM_FA_Lease")
            objFilter.AddEx("B1FAM_FA_RECRHD")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_CLOSE)
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("392")
            objFilter.AddEx("143")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            'objFilter.AddEx("133")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            'objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")


            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_ACTIVATE)
            objFilter.AddEx("B1FAM_FA_UDO_45")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_DEACTIVATE)
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_BkUpdate")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_Book")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("141")
            objFilter.AddEx("143")
            'objFilter.AddEx("133")
            objFilter.AddEx("AssetAccountDet")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AsClear")
            'objFilter.AddEx("B1FAM_FA_Deprec")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Properties")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_BookGroup")
            objFilter.AddEx("B1FAM_FA_CalPeriod")
            objFilter.AddEx("B1FAM_FA_Calendar")
            objFilter.AddEx("B1FAM_FA_CFL")
            objFilter.AddEx("B1FAM_FA_CostAdjReas")
            objFilter.AddEx("B1FAM_FA_CostAdj")
            'objFilter.AddEx("B1FAM_FA_Import")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_GELedger")
            objFilter.AddEx("B1FAM_FA_Group")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_OrgUnit")
            objFilter.AddEx("Report")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_RETTY")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_TaxLocation")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_VOP")
            objFilter.AddEx("B1FAM_FA_Physical")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_MATRIX_LINK_PRESSED)
            objFilter.AddEx("B1FAM_FA_SerBatNum")
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_GENMWO")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_MaintType")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FA_FA_SpreadCosts")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ProjList")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("B1FAM_FA_LMAINT")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_BGAD")
            objFilter.AddEx("B1FAM_FA_License")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Ledger")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_Lease")
            objFilter.AddEx("B1FAM_FA_RECRHD")
            objFilter.AddEx("B1FAM_FA_GENREC")
            objFilter.AddEx("B1FAM_FA_DLLook")
            objFilter.AddEx("B1FAM_FA_SOPS")
            objFilter.AddEx("B1FAM_FA_VPURC")
            objFilter.AddEx("143")



            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_DATA_ADD)
            objFilter.AddEx("FA_Lic")
            objFilter.AddEx("B1FAM_FA_SetBrz")
            objFilter.AddEx("133") 'AR Invoice
            objFilter.AddEx("140") 'Delivery
            objFilter.AddEx("180") 'Return
            objFilter.AddEx("179") 'CM
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_ASLST")
            objFilter.AddEx("651")
            objFilter.AddEx("170")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_MaintType")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("150")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            'objFilter.AddEx("133")
            objFilter.AddEx("141") 'A/P Invoice
            objFilter.AddEx("142") 'Purchase Order
            objFilter.AddEx("720")
            objFilter.AddEx("1250000940")
            objFilter.AddEx("143") 'Purchase Order
            objFilter.AddEx("B1FAM_FA_Lease")
            objFilter.AddEx("B1FAM_FA_RECRHD")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_Retire")

            '
            'objFilter.AddEx("143")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_DATA_DELETE)
            objFilter.AddEx("B1FAM_FA_SetBrz")
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_ASLST")
            objFilter.AddEx("651")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("143")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_DATA_LOAD)
            objFilter.AddEx("FA_Lic")
            objFilter.AddEx("B1FAM_FA_SetBrz")
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_ASLST")
            objFilter.AddEx("651")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_MaintType")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("150")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBillLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("B1FAM_FA_Lease")
            objFilter.AddEx("B1FAM_FA_RECRHD")
            objFilter.AddEx("B1FAM_FA_DLLook")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("143")

            objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_DATA_UPDATE)
            objFilter.AddEx("FA_Lic")
            objFilter.AddEx("B1FAM_FA_SetBrz")
            objFilter.AddEx("133") 'AR Invoice
            objFilter.AddEx("140") 'Delivery
            objFilter.AddEx("180") 'Return
            objFilter.AddEx("179") 'CM
            objFilter.AddEx("B1FAM_FA_JRNLENT")
            objFilter.AddEx("B1FAM_FA_ARQuote")
            objFilter.AddEx("B1FAM_FA_ASLST")
            objFilter.AddEx("651")
            objFilter.AddEx("B1FAM_FA_MaintWO")
            objFilter.AddEx("B1FAM_FA_MaintType")
            objFilter.AddEx("B1FAM_FA_CNTR_TEMPL")
            objFilter.AddEx("B1FAM_FA_Reval")
            objFilter.AddEx("150")
            objFilter.AddEx("B1FAM_ARRentRet")
            objFilter.AddEx("B1FAM_FA_ARLsLong")
            objFilter.AddEx("B1FAM_FA_AssetSplit")
            objFilter.AddEx("B1FAM_FA_ARRENT")
            objFilter.AddEx("B1FAM_FA_ARRentBill")
            objFilter.AddEx("B1FAM_FA_ARBILL")
            objFilter.AddEx("B1FAM_FA_ARBIllLONG")
            objFilter.AddEx("B1FAM_FA_ARRENEW")
            objFilter.AddEx("B1FAM_FA_ARBillSHORT")
            objFilter.AddEx("B1FAM_FA_ItemDet")
            objFilter.AddEx("B1FAM_FA_ARLease")
            objFilter.AddEx("B1FAM_FA_EXSET")
            objFilter.AddEx("B1FAM_FA_EXItem")
            objFilter.AddEx("B1FAM_FA_UOP")
            objFilter.AddEx("B1FAM_FA_RETRSN")
            objFilter.AddEx("B1FAM_FA_USGSTS")
            objFilter.AddEx("B1FAM_FA_USGTYP")
            objFilter.AddEx("392")
            objFilter.AddEx("181")
            objFilter.AddEx("B1FAM_FA_ImpCal")
            objFilter.AddEx("B1FAM_FA_ImpLux")
            objFilter.AddEx("B1FAM_FA_GENREQ")
            objFilter.AddEx("B1FAM_FA_GMAINT")
            objFilter.AddEx("B1FAM_FA_CntrctMstr")
            objFilter.AddEx("B1FAM_FA_MntReqMstr")
            objFilter.AddEx("B1FAM_FA_Luxury")
            objFilter.AddEx("B1FAM_FA_Lease")
            objFilter.AddEx("B1FAM_FA_RECRHD")
            objFilter.AddEx("B1FAM_FA_AssetBook")
            objFilter.AddEx("B1FAM_FA_Retire")
            objFilter.AddEx("B1FAM_FA_AssetMaster")
            objFilter.AddEx("B1FAM_FA_Transfer")
            objFilter.AddEx("143")


            'objFilter = objFilters.Add(SAPbouiCOM.BoEventTypes.et_KEY_DOWN)
            'objFilter.AddEx("B1FAM_FA_ARRENT")
            'objFilter.AddEx("B1FAM_ARRentRet")


            SetFilter(objFilters)

        Catch ex As Exception
            s = ex.StackTrace
            Throw ex
        End Try
    End Sub
#End Region

#Region "Application Event"
    '******************************************************************
    'Type               : Events
    'Name               : objApplication_AppEvent
    'Parameter          : EventType
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Application Event
    '*******************************************************************
    Private Shared Sub objApplication_AppEvent(ByVal EventType As SAPbouiCOM.BoAppEventTypes) Handles objApplication.AppEvent
        If (EventType = SAPbouiCOM.BoAppEventTypes.aet_CompanyChanged Or EventType = SAPbouiCOM.BoAppEventTypes.aet_ServerTerminition Or EventType = SAPbouiCOM.BoAppEventTypes.aet_ShutDown) Then
            System.Windows.Forms.Application.Exit()
        ElseIf EventType = SAPbouiCOM.BoAppEventTypes.aet_LanguageChanged Then

            objFA.objSBOAPI.ConfigureMenu(True)
        End If
    End Sub
#End Region

#Region "Menu Event"
    '******************************************************************
    'Type               : Events
    'Name               : objApplication_MenuEvent
    'Parameter          : pVal,BubbleEvent
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Menu Event
    '*******************************************************************
    Private Shared Sub objApplication_MenuEvent(ByRef pVal As SAPbouiCOM.MenuEvent, ByRef BubbleEvent As Boolean) Handles objApplication.MenuEvent
        Dim oItem As SAPbouiCOM.Item, oCombo As SAPbouiCOM.ComboBox
        Dim oForm As SAPbouiCOM.Form, sFormUID, s As String
        Dim oMatrix As SAPbouiCOM.Matrix, uds As SAPbouiCOM.UserDataSource
        Dim oCheckBox As SAPbouiCOM.CheckBox, oEditText As SAPbouiCOM.EditText
        Dim oMenus As SAPbouiCOM.Menus, i As Integer, sTypex As String
        Dim bFormOpen, bOK As Boolean
        Dim strsQL As String, orec As SAPbobsCOM.Recordset

        orec = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


        'Dim sstr As String = pVal.ItemUID.ToString + " " + pVal.EventType.ToString + " " + pVal.Before_Action.ToString
        'Debug.WriteLine(sstr)

        Try



            oMenus = ClsSBO.objApplication.Menus
            sTypex = ""
            If pVal.BeforeAction = True Then
                Try
                    sTypex = objFA.objSBOAPI.GetActiveForm.TypeEx
                Catch ex As Exception
                    sTypex = ""
                End Try

                If UCase(Left(sTypex, 5)) = "B1FAM" Then
                    'prevent remove or close menu events from executing
                    If pVal.MenuUID = "1284" Or pVal.MenuUID = "1286" Then
                        BubbleEvent = False
                        Exit Sub
                    ElseIf pVal.MenuUID = "1283" Then 'This is the cancel event - use to only cancel an Asset
                        If sTypex = "B1FAM_FA_AssetMaster" Then
                            objAssetmaster.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                        End If
                        BubbleEvent = False
                        Exit Sub
                    End If
                End If
            End If

            'For i = 0 To oMenus.Count - 1
            '    Debug.WriteLine(oMenus.Item(i).UID.ToString + " " + oMenus.Item(i).String.ToString + " " + oMenus.Item(i).Type.ToString)
            'Next i


            If blnModal = True Or blnChoose = True Then  'Or blnVOP = True Then 'Or blnSFP = True Then
                BubbleEvent = False
                Exit Sub
            End If

            If ((pVal.MenuUID = "FA_Menu01") And (pVal.BeforeAction = False)) Then

                sFormUID = ClsSBO.objAssetmaster.LoadForm()
            End If


            '1281 = Find, 1282 = Add
            If pVal.MenuUID = "1282" Or pVal.MenuUID = "1288" Or pVal.MenuUID = "1289" Or pVal.MenuUID = "1290" Or pVal.MenuUID = "1291" Or pVal.MenuUID = "1281" Then

                If pVal.MenuUID = "1288" Or pVal.MenuUID = "1289" Or pVal.MenuUID = "1290" Or pVal.MenuUID = "1291" Then
                    If pVal.BeforeAction = True Then
                        oForm = objApplication.Forms.ActiveForm
                        LastFormUID = oForm.UniqueID

                    Else 'pVal.BeforeAction = False
                        oForm = objApplication.Forms.Item(LastFormUID)
                        If oForm.TypeEx = "B1FAM_FA_MntReqMstr" Then
                            objMaintReqMaster.RefreshOldStat(oForm.UniqueID)
                        End If

                    End If
                End If 'Navigation buttons

                'Blank out the Vendor name if needed
                If pVal.MenuUID = "1281" Or pVal.MenuUID = "1282" Then
                    If pVal.BeforeAction = True Then
                        oForm = objApplication.Forms.ActiveForm
                        LastFormUID = oForm.UniqueID
                        If oForm.TypeEx = "B1FAM_FA_CntrctMstr" Then
                            ClsSBO.objContractMaster.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                        End If
                    Else
                        oForm = objApplication.Forms.Item(LastFormUID)
                        If oForm.TypeEx = "B1FAM_FA_CntrctMstr" Or oForm.TypeEx = "B1FAM_FA_MntReqMstr" Then
                            objEdit = oForm.Items.Item("vName").Specific
                            objEdit.Value = ""

                            If oForm.TypeEx = "B1FAM_FA_CntrctMstr" Then
                                ClsSBO.objContractMaster.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                            End If

                            If pVal.MenuUID = "1282" Then
                                'Defaults for Add Mode
                                oCombo = oForm.Items.Item("cmbStatus").Specific
                                oCombo.Select("O", SAPbouiCOM.BoSearchKey.psk_ByValue)

                                If oForm.TypeEx = "B1FAM_FA_CntrctMstr" Then
                                ElseIf oForm.TypeEx = "B1FAM_FA_MntReqMstr" Then
                                    objMaintReqMaster.SBO_Appln_MenuEvent(oForm.UniqueID, pVal, BubbleEvent, oForm)
                                End If
                            ElseIf pVal.MenuUID = "1281" Then
                                If oForm.TypeEx = "B1FAM_FA_MntReqMstr" Then
                                    objMaintReqMaster.SBO_Appln_MenuEvent(oForm.UniqueID, pVal, BubbleEvent, oForm)
                                End If
                            End If

                        ElseIf oForm.TypeEx = "B1FAM_FA_RECRHD" Then
                            'ClsSBO.NumberGridRows(oForm.UniqueID, "mlines", "@B1FAM_FA_RECRDD", "V_2")
                            If pVal.MenuUID = "1281" Or pVal.MenuUID = "1282" Then
                                objRecurr.SBO_Appln_MenuEvent(pVal, BubbleEvent, oForm)

                            End If


                        ElseIf objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_Retire" Then
                            If pVal.MenuUID = "1281" Or pVal.MenuUID = "1282" Then
                                objRetirement.SBO_Appln_MenuEvent(pVal, BubbleEvent, oForm)


                            End If

                        ElseIf objFA.objSBOAPI.GetActiveForm.TypeEx = "150" Then
                            If pVal.MenuUID = "1281" Or pVal.MenuUID = "1282" Then
                                objItemMaster.SBO_Appln_MenuEvent(pVal, BubbleEvent, oForm)


                            End If
                        ElseIf objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_Reval" Then
                            If pVal.MenuUID = "1281" Or pVal.MenuUID = "1282" Then
                                objReval.SBO_Appln_MenuEvent(pVal, BubbleEvent, oForm)

                            End If
                        End If


                        '"B1FAM_FA_Reval"
                    End If
                End If

                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_AssetMaster" Then
                    objAssetmaster.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If
                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_AssetBook" Then
                    objAssetBook.SBO_Appln_MenuEvent(pVal, BubbleEvent, objFA.objSBOAPI.GetActiveForm)
                End If
                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_Transfer" Then
                    objTransfer.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If

                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_Lease" Then
                    objLease.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If

                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_ARLease" Then
                    objARLeaseRent.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If

                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_ARQuote" Then
                    objARQuote.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If

                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_ARRENT" Then
                    objARRental.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If

                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_MaintType" Then
                    objMaintType.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If

                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_MaintWO" Then
                    objMaintWO.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If

                '"B1FAM_FA_MaintWO"

                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_ARRentRet" Then
                    objARRentalReturn.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If


                '"B1FAM_ARRentRet"

                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_AssetSplit" Then
                    objAssetSplit.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If

                'B1FAM_FA_AssetSplit


                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_ARLsLong" Then

                    objARLsLong.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                    s = objFA.objSBOAPI.GetActiveForm.TypeEx
                End If

                'B1FAM_FA_ASLST
                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_ASLST" Then
                    objAssetList.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If

                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_UOP" Then
                    objUOP.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If


            End If

            If pVal.MenuUID = "2308" Then
                objAPInvoice.SBO_Appln_MenuEvent(pVal, BubbleEvent)
            End If

            If ((pVal.MenuUID = "FA_Menu02") And (pVal.BeforeAction = False)) Then
                sFormUID = ClsSBO.objContractMaster.LoadContractMaster()
            End If
            If ((pVal.MenuUID = "FA_Menu03") And (pVal.BeforeAction = False)) Then
                If ClsSBO.bDIG = True Then
                    sFormUID = ClsSBO.objMaintReqMaster.LoadForm()
                Else
                    ClsSBO.objMaintWO.LoadForm()
                End If


            End If

            If ((pVal.MenuUID = "FA_Menu32") And (pVal.BeforeAction = False)) Then

                ClsSBO.objMaintWO.LoadForm("", "", True)

            End If

            If ((pVal.MenuUID = "FA_Menu04") And (pVal.BeforeAction = False)) Then
                Dim oFormBook As SAPbouiCOM.Form
                s = ClsSBO.GetUserLicProperty("U_AsstActg").ToString.Trim
                If s <> "N" Then
                    oFormBook = LoadForm("AssetBookMaintenance.xml", "B1FAM_FA_AssetBook", bFormOpen)
                    If bFormOpen Then Exit Sub
                    objFA.objSBOAPI.objAssetBook.FillCombo(oFormBook)
                    oFormBook.DataBrowser.BrowseBy = "73"
                    'objform.DataBrowser.BrowseBy = "etAssetID" 'objform = oFormBook
                    objAssetBook.SBO_Appln_MenuEvent(pVal, BubbleEvent, oFormBook)
                    objAssetBook.DataBindingForTheFieldsInAssetBook(oFormBook)
                    oFormBook.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE
                    objFA.objSBOAPI.objAssetBook.SetYTDEnabled(oFormBook, True)
                    ClsSBO.SetUpListOfEnabledItems(oFormBook)
                End If

            End If
            'If ((pVal.MenuUID = "FA_Menu04") And (pVal.BeforeAction = False)) Then
            ' objFA.objSBOAPI.objApplication.StatusBar.SetText("This form is not included in the software package you have purchased.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
            ' End If
            If ((pVal.MenuUID = "FA_Menu05") And (pVal.BeforeAction = False)) Then

                objform = LoadForm("AssetDepreciation.xml", "B1FAM_FA_Deprec", bFormOpen)
                If bFormOpen Then Exit Sub
                objFA.objSBOAPI.objAssetDepreciation.FillCombovalues(objform)
                objFA.objSBOAPI.objAssetDepreciation.DataBindingForTheFieldsInAssetDepreciation(objform)
                objform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE


                strsQL = "SELECT ""U_BookCode"", ""U_BookDes"", ""U_IsCorprt"" FROM ""@B1FAM_FA_BKSET"""
                orec.DoQuery(strsQL)
                objCombo = objform.Items.Item("12").Specific
                If orec.RecordCount > 0 Then
                    objCombo.ValidValues.Add("", "")
                    For i = 0 To orec.RecordCount - 1
                        objCombo.ValidValues.Add(orec.Fields.Item(0).Value, orec.Fields.Item(1).Value)
                        If orec.Fields.Item(2).Value = "Y" Then
                            objCombo.Select(orec.Fields.Item(0).Value, SAPbouiCOM.BoSearchKey.psk_ByValue)
                        End If
                        orec.MoveNext()
                    Next
                End If
                objItem = objform.Items.Item("12")
                objItem.DisplayDesc = True

            End If
            If ((pVal.MenuUID = "FA_Menu06") And (pVal.BeforeAction = False)) Then
                'objform = LoadForm("AssetTranfer.xml", "B1FAM_FA_Transfer")
                objTransfer.FormLoad()

                ''objform.EnableMenu("1288", True)
                ''objform.EnableMenu("1289", True)
                ''objform.EnableMenu("1290", True)
                ''objform.EnableMenu("1291", True)
                ''objform.EnableMenu("1281", True)

                ''objTransfer.databind(objform)
                ''objItem = objform.Items.Item("52")
                ''objItem.Click(SAPbouiCOM.BoCellClickType.ct_Regular)
                ''objform.PaneLevel = 1

                ''objform.Visible = True
                ''objform.DataSources.UserDataSources.Add("etDes", SAPbouiCOM.BoDataType.dt_SHORT_TEXT)
                ''objEdit = objform.Items.Item("70").Specific
                ''objEdit.DataBind.SetBound(True, "", "etDes")
                ''objTransfer.BindTransferData(objform)
                ''objform.DataBrowser.BrowseBy = "cDocentry"
                ''Dim objcombo As SAPbouiCOM.ComboBox
                ''objcombo = objform.Items.Item("62").Specific()
                ''objcombo.Select("Full", SAPbouiCOM.BoSearchKey.psk_ByDescription)
                ''objform.Items.Item("etAssetID").Click(SAPbouiCOM.BoCellClickType.ct_Regular)
                ''objform.Items.Item("cDocentry").Enabled = False
                ''objform.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE
                ''objcombo.Select("Full", SAPbouiCOM.BoSearchKey.psk_ByDescription)
            End If

            If ((pVal.MenuUID = "FA_Menu07") And (pVal.BeforeAction = False)) Then

                objFA.objSBOAPI.objRetirement.LoadForm()

            End If

            If ((pVal.MenuUID = "FA_Menu08") And (pVal.BeforeAction = False)) Then
                objFA.objSBOAPI.objApplication.StatusBar.SetText("This form is not included in the software package you have purchased.", SAPbouiCOM.BoMessageTime.bmt_Short, SAPbouiCOM.BoStatusBarMessageType.smt_Error)
            End If

            If ((pVal.MenuUID = "FA_Menu10") And (pVal.BeforeAction = False)) Then
                'Financial Ledger
                objFA.objSBOAPI.objLedger.LoadFinLed()

            End If

            If ((pVal.MenuUID = "FA_Menu11") And (pVal.BeforeAction = False)) Then

                objform = LoadForm("GentralLedgerInterface.xml", "B1FAM_FA_GELedger", bFormOpen)
                If bFormOpen Then Exit Sub
                objGeneralLedger.databind(objform)
            End If

            'If ((pVal.MenuUID = "FA_Menu??") And (pVal.BeforeAction = False)) Then
            '    objReports.Initilize()
            'End If

            If ((pVal.MenuUID = "FA_Menu15") And (pVal.BeforeAction = False)) Then
                objLease.ActivateLeaseForm("-1")

                'objAssetProperties.BindData(objform)
                'objform.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
            End If

            If ((pVal.MenuUID = "FA_Menu21") And (pVal.BeforeAction = False)) Then
                objARLeaseRent.ActivateLeaseForm("0")

            End If

            If ((pVal.MenuUID = "FA_Menu24") And (pVal.BeforeAction = False)) Then
                objARLsLong.ActivateLeaseForm("0")

            End If

            If ((pVal.MenuUID = "FA_Menu25") And (pVal.BeforeAction = False)) Then
                objARRental.ActivateRentalForm("0")

            End If

            If ((pVal.MenuUID = "FA_Menu26") And (pVal.BeforeAction = False)) Then
                objARBillLong.LoadForm()
            End If

            'objARRenew
            If ((pVal.MenuUID = "FA_Menu31") And (pVal.BeforeAction = False)) Then
                objARRenew.LoadForm()
            End If

            If ((pVal.MenuUID = "FA_Menu27") And (pVal.BeforeAction = False)) Then
                objARRentalBill.LoadForm()

            End If

            If ((pVal.MenuUID = "FA_Menu28") And (pVal.BeforeAction = False)) Then
                objARRentalReturn.LoadForm()

            End If

            If ((pVal.MenuUID = "FA_Menu30") And (pVal.BeforeAction = False)) Then
                objARQuote.FormLoad(False)
            End If

            If ((pVal.MenuUID = "FA_Menu22") And (pVal.BeforeAction = False)) Then
                objARLeaseBill.LoadForm()

            End If


            If ((pVal.MenuUID = "FA_Menu23") And (pVal.BeforeAction = False)) Then
                objGenLeasePmt.LoadForm()

            End If


            If ((pVal.MenuUID = "FA_Menu16") And (pVal.BeforeAction = False)) Then

                objRecurr.LoadForm(objform)
                'objAssetProperties.BindData(objform)
                'objform.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
            End If

            If ((pVal.MenuUID = "FA_Menu17") And (pVal.BeforeAction = False)) Then
                'objform = LoadForm("GenRecurr.xml", "B1FAM_FA_GENREC")
                objGenRecurr.LoadForm(objform)
                'objAssetProperties.BindData(objform)
                'objform.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
            End If

            If ((pVal.MenuUID = "FA_Menu18") And (pVal.BeforeAction = False)) Then

                objUOP.LoadUOPForm()

            End If


            If ((pVal.MenuUID = "FA_Menu19") And (pVal.BeforeAction = False)) Then

                objReval.LoadForm()

            End If

            If ((pVal.MenuUID = "FA_Menu29") And (pVal.BeforeAction = False)) Then

                'objCONTR_TEMP.LoadForm()

            End If

            If ((pVal.MenuUID = "FA1_Menu20") And (pVal.BeforeAction = False)) Then

                objMeterType.LoadForm()

            End If

            If ((pVal.MenuUID = "FA2_Menu2G") And (pVal.BeforeAction = False)) Then

                objAssetList.LoadForm()

            End If

            If ((pVal.MenuUID = "FA2_Menu33") And (pVal.BeforeAction = False)) Then

                bOK = CheckUserLicensePrivilege()

                If bOK = True Then
                    oForm = ClsSBO.objUserLicense.LoadForm()
                End If



            End If


            If ((pVal.MenuUID = "FA_Menu12") And (pVal.BeforeAction = False)) Then
                'objform = LoadForm("GenRecurr.xml", "B1FAM_FA_GENREC")
                objGenMaintPmt.LoadForm(objform)
                'objAssetProperties.BindData(objform)
                'objform.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
            End If

            If ((pVal.MenuUID = "FA_Menu13") And (pVal.BeforeAction = False)) Then
                objGenMaintReq.LoadForm(objform)
            End If

            If ((pVal.MenuUID = "FA_Menu13a") And (pVal.BeforeAction = False)) Then
                objGenMaintWO.LoadForm(objform)
            End If

            If ((pVal.MenuUID = "FA_Menu14") And (pVal.BeforeAction = False)) Then
                objSelectOpenPurchase.SourceFormUid = ""
                objSelectOpenPurchase.Loadform()
            End If


            If ((pVal.MenuUID = "FA2_Menu2") And (pVal.BeforeAction = False)) Then

                objform = LoadForm("ImportFiles.xml", "B1FAM_FA_Import", bFormOpen)
                If bFormOpen Then Exit Sub
                objFA.objSBOAPI.objImports.FillCombo(objform)
            End If

            If ((pVal.MenuUID = "FA2_Menu2A") And (pVal.BeforeAction = False)) Then
                objLicense.FormLoad("Normal")

            End If

            If ((pVal.MenuUID = "FA2_Menu2B") And (pVal.BeforeAction = False)) Then
                objImpCalendar.FormLoad("Calendar")
            End If

            If ((pVal.MenuUID = "FA2_Menu2C") And (pVal.BeforeAction = False)) Then
                objImpCalendar.FormLoad("LuxAuto")
            End If

            If ((pVal.MenuUID = "FA2_Menu2D") And (pVal.BeforeAction = False)) Then
                'objRetirement.MassRetirement()
            End If

            '
            If ((pVal.MenuUID = "FA2_Menu2E") And (pVal.BeforeAction = False)) Then
                objCMVUpdt.LoadForm()
            End If
            '
            If ((pVal.MenuUID = "FA2_Menu2F") And (pVal.BeforeAction = False)) Then
                objAssetSplit.LoadForm()
            End If

            If ((pVal.MenuUID = "FA2_Menu2H") And (pVal.BeforeAction = False)) Then
                objImpCalendar.FormLoad("PhysInventory")
            End If

            If ((pVal.MenuUID = "FA2_Menu2I") And (pVal.BeforeAction = False)) Then
                objImpCalendar.FormLoad("MeterReading")
            End If

            If ((pVal.MenuUID = "FA2_Menu2K") And (pVal.BeforeAction = False)) Then
                objImpCalendar.FormLoad("OrgUnit")
            End If

            '
            If ((pVal.MenuUID = "FA1_Menu08") And (pVal.BeforeAction = False)) Then

                objform = LoadForm("PhysicalLocationSetup.xml", "B1FAM_FA_Physical", bFormOpen)
                If bFormOpen Then Exit Sub
                objphysicalLocationSetup.BindData(objform)
                objform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE
            End If

            If ((pVal.MenuUID = "FA1_Menu02") And (pVal.BeforeAction = False)) Then

                objform = LoadForm("BookSetup.xml", "B1FAM_FA_Book", bFormOpen)
                If bFormOpen Then Exit Sub
                objBookSetup.BindDataBook(objform)
                objform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE
            End If

            If ((pVal.MenuUID = "FA1_Menu01") And (pVal.BeforeAction = False)) Then

                objform = LoadForm("GroupSetup.xml", "B1FAM_FA_Group", bFormOpen)
                ClsSBO.objGroupSetup.BindData(objform)
                objform.Refresh()
                objform.Freeze(False)
                If bFormOpen Then Exit Sub
                'objGroupSetup.BindData(objform)
                'objform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE
            End If

            If ((pVal.MenuUID = "FA1_Menu04") And (pVal.BeforeAction = False)) Then

                objform = LoadForm("CalendarSetup.xml", "B1FAM_FA_Calendar", bFormOpen)

                If bFormOpen Then Exit Sub
                objCalendarSetup.BindData(objform)
                objform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE
            End If

            If ((pVal.MenuUID = "FA1_Menu05") And (pVal.BeforeAction = False)) Then

                objform = LoadForm("CalendarPeriodSetup.xml", "B1FAM_FA_CalPeriod", bFormOpen)
                If bFormOpen Then Exit Sub
                objCalPeriodSetup.BindData(objform)
                objform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE
            End If

            If ((pVal.MenuUID = "FA1_Menu06") And (pVal.BeforeAction = False)) Then

                objform = LoadForm("LuxuryAutoLimitSetup1.xml", "B1FAM_FA_Luxury", bFormOpen)
                If bFormOpen Then Exit Sub
                objLuxury.BindData(objform)
                objform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE
            End If

            If ((pVal.MenuUID = "FA1_Menu07") And (pVal.BeforeAction = False)) Then

                objform = LoadForm("OrganizationalUnitSetup.xml", "B1FAM_FA_OrgUnit", bFormOpen)
                If bFormOpen Then Exit Sub
                objOrganization.BindData(objform)
            End If

            If ((pVal.MenuUID = "FA1_Menu09") And (pVal.BeforeAction = False)) Then

                objform = LoadForm("TaxLocationSetup.xml", "B1FAM_FA_TaxLocation", bFormOpen)
                If bFormOpen Then Exit Sub
                objTaxLocation.BindData(objform)
                objTaxLocation.FillCombo(objform)

                'objform.DataSources.UserDataSources.Add("01", SAPbouiCOM.BoDataType.dt_LONG_TEXT)
                'objcombo = objform.Items.Item("4").Specific
                'objEdit.DataBind.SetBound(True, "", "01")

                objform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE
            End If

            If ((pVal.MenuUID = "FA1_Menu03") And (pVal.BeforeAction = False)) Then
                objBookGroupDefaults.LoadForm()
            End If

            If pVal.MenuUID = "1293" Then
                If objFA.objSBOAPI.GetActiveForm.TypeEx = "B1FAM_FA_BookGroup" Then
                    objBookGroupDefaults.SBO_Appln_MenuEvent(pVal, BubbleEvent)
                End If
            End If

            If ((pVal.MenuUID = "FA1_Menu10") And (pVal.BeforeAction = False)) Then
                objform = LoadForm("AssetProperties.xml", "B1FAM_FA_Properties", bFormOpen)
                If bFormOpen Then Exit Sub
                objAssetProperties.BindData(objform)
                objform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE
            End If

            If ((pVal.MenuUID = "FA1_Menu11") And (pVal.BeforeAction = False)) Then
                ClsSBO.objAssetClearingAccount.FormLoad()

            End If

            If ((pVal.MenuUID = "FA1_Menu12") And (pVal.BeforeAction = False)) Then
                objform = LoadForm("CostAdjReason.xml", "B1FAM_FA_CostAdjReas", bFormOpen)
                If bFormOpen Then Exit Sub
                objCostAdjReason.BindData(objform)
                objform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE
            End If

            If ((pVal.MenuUID = "FA1_Menu13") And (pVal.BeforeAction = False)) Then
                objform = LoadForm("RetType.xml", "B1FAM_FA_RETTY", bFormOpen)
                If bFormOpen Then Exit Sub
                objRetirementType.BindData(objform)
                objform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE
            End If


            If ((pVal.MenuUID = "FA1_Menu14") And (pVal.BeforeAction = False)) Then
                objform = ClsSBO.objMaintType.LoadForm()
                'objform = LoadForm("RQType.xml", "B1FAM_FA_RQType", bFormOpen)
                'If bFormOpen Then Exit Sub
                'objMaintReqMaster.MRTPBindData(objform)
                'objform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE
            End If

            If ((pVal.MenuUID = "FA1_Menu15") And (pVal.BeforeAction = False)) Then
                ClsSBO.objUSGTYP.LoadForm()
            End If

            If ((pVal.MenuUID = "FA1_Menu16") And (pVal.BeforeAction = False)) Then
                ClsSBO.objUSGSTS.LoadForm()
            End If

            If ((pVal.MenuUID = "FA1_Menu17") And (pVal.BeforeAction = False)) Then
                ClsSBO.objRETRSN.LoadForm()
            End If

            If ((pVal.MenuUID = "FA1_Menu18") And (pVal.BeforeAction = False)) Then
                ClsSBO.objARExChgSet.LoadForm()
            End If

            If ((pVal.MenuUID = "FA1_Menu19") And (pVal.BeforeAction = False)) Then
                ClsSBO.objARExChgItem.LoadForm()
            End If

            If ((pVal.MenuUID = "FA1_Menu21") And (pVal.BeforeAction = False)) Then
                ClsSBO.objSetBrz.LoadForm()
            End If


        Catch ex As Exception
            Dim smsg As String = ex.Message & " " & ex.StackTrace
            MsgBox(smsg)

        End Try

    End Sub
    Public Shared Function GetGridSQL(ByVal sKeyField As String, ByVal sQueryName As String) As String
        Dim sSQL As String, sParm1 As String
        sParm1 = "[%1]"
        sSQL = ClsSBO.GetUserQuery(sQueryName)
        sKeyField = "'" & sKeyField & "'"
        sSQL = sSQL.Replace(sParm1, sKeyField)
        Return sSQL

    End Function


    Public Shared Sub SetDocumentOptionButtons(ByVal oForm As SAPbouiCOM.Form)
        Dim oOpt As SAPbouiCOM.OptionBtn

        oOpt = oForm.Items.Item("optGR").Specific
        oOpt.ValOn = "1"
        oOpt = oForm.Items.Item("optAPIN").Specific
        oOpt.ValOn = "APIN"
        oOpt.GroupWith("optGR")


    End Sub
    Public Shared Sub LookUpAdmin(ByVal oForm As SAPbouiCOM.Form, ByVal sItem As String, ByRef BubbleEvent As Boolean)
        Dim strKey As String

        strKey = oForm.Items.Item(sItem).Specific.Value
        Dim objChooseForm As SAPbouiCOM.Form
        Dim bFormOpen As Boolean
        clsChooseFromList.ItemUID = sItem
        clsChooseFromList.SourceFormUID = oForm.UniqueID
        'clsChooseFromList.SourceLabel = ""
        clsChooseFromList.CFLChoice = "Adm"
        objChooseForm = objFA.objSBOAPI.LoadForm("CFL.xml", "B1FAM_FA_CFL", bFormOpen)
        objChoose.databound(objChooseForm)
        BubbleEvent = False
        If oForm.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE Then
            oForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
        End If

    End Sub

    Public Shared Function GetAcctName(ByVal sInstring As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sFormatCode As String

        sFormatCode = ClsSBO.RemoveFormatCodeSeparators(sInstring)

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""AcctName"" FROM OACT WHERE ""FormatCode"" = '" & sFormatCode & "'"
        rs.DoQuery(sSQL)

        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(0).Value
        Else
            Return ""
        End If

    End Function


#End Region

#Region "Item Event"
    '******************************************************************
    'Type               : Events
    'Name               : objApplication_ItemEvent
    'Parameter          : FormUID,pVal,BubbleEvent
    'Return Value       : 
    'Author             : DEV-6
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Item Event
    '*******************************************************************
    Private Shared Sub objApplication_ItemEvent(ByVal FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean) Handles objApplication.ItemEvent
        Dim oitem As SAPbouiCOM.Item, oForm As SAPbouiCOM.Form, oButton As SAPbouiCOM.Button
        Dim oMatrix As SAPbouiCOM.Matrix, sMSG, sXML As String, bOK As Boolean

        ClsSBO.SetCultureInfo()


        'Try
        '    Debug.WriteLine(pVal.Before_Action.ToString + " " + pVal.EventType.ToString + " " + pVal.ItemUID.ToString + " " + pVal.Action_Success.ToString + " " + oForm.Mode.ToString)

        'Catch

        'End Try

        'If pVal.EventType = SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.Before_Action = True Then
        '    oForm = ClsSBO.objApplication.Forms.Item(pVal.FormUID)
        '    sXML = oForm.GetAsXML
        'End If



        Try

            '  
            'If pVal.FormTypeEx = "B1FAM_FA_UDO_45" Then
            '    If pVal.EventType = SAPbouiCOM.BoEventTypes.et_FORM_LOAD And pVal.Before_Action = False Then

            '        oForm = ClsSBO.objApplication.Forms.Item(FormUID)
            '        sXML = oForm.GetAsXML

            '        bOK = CheckUserLicensePrivilege()

            '        If bOK = False Then



            '            BubbleEvent = False
            '            Exit Sub

            '            oForm = ClsSBO.objApplication.Forms.Item(FormUID)

            '            oForm.Items.Item("2").Click()


            '            'Try
            '            '    oForm.Close()
            '            'Catch ex As Exception

            '            '    Throw ex

            '            'End Try

            '            'ClsSBO.objApplication.MessageBox("User Not Authorized for User License Control!")

            '            'BubbleEvent = False
            '            'Exit Sub

            '        End If

            '    End If




            'End If

            If pVal.FormTypeEx = "133" Then
                objARInvoice.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent)
            End If

            If pVal.FormTypeEx = "140" Then
                objARInvoice.SBO_Appln_ItemEvent_140(pVal.FormUID, pVal, BubbleEvent)
            End If

            'Matrix row selection
            If pVal.FormTypeEx = "B1FAM_FA_CntrctMstr" Or pVal.FormTypeEx = "B1FAM_FA_MntReqMstr" Then
                If pVal.EventType = SAPbouiCOM.BoEventTypes.et_CLICK And pVal.Before_Action = False And pVal.InnerEvent = False Then
                    SelectOneRow(pVal.FormUID, pVal.ItemUID, pVal.Row)
                End If

            End If

            'Check for "Delete Row" button"
            If pVal.EventType = SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED And pVal.Before_Action = False Then
                'oForm = ClsSBO.objApplication.Forms.Item(pVal.FormUID)
                'oitem = oForm.Items.Item(pVal.ItemUID)
                'If oitem.Description = "Delete Row" Then
                '    DeleteOneRow(pVal.FormUID, "grdAttach")
                'End If
            End If

            If (pVal.FormTypeEx = "B1FAM_FA_AssetMaster") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_AssetMaster", pVal.FormTypeCount)
                    'Dim sstr As String = pVal.ItemUID.ToString + " " + pVal.EventType.ToString + " " + pVal.Before_Action.ToString
                    'Debug.WriteLine(sstr)
                    objAssetmaster.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If

            ElseIf (pVal.FormTypeEx = "FA_Lic") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then

                    objUserLicense.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
                '
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ProjList") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_ProjList", pVal.FormTypeCount)
                    objAssetmaster.SBO_Appln_ItemEvent_Proj(FormUID, pVal, BubbleEvent, objform)
                End If

                'End If

            ElseIf (pVal.FormTypeEx = "B1FAM_FA_CntrctMstr") Then
                'Try
                '    Debug.WriteLine(pVal.EventType.ToString + " " + pVal.FormUID.ToString + " " + pVal.ItemUID.ToString + " " + pVal.Before_Action.ToString)
                'Catch
                'End Try
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_CntrctMstr", pVal.FormTypeCount)
                    objContractMaster.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
                'The maint req opens and uses the PO Form
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_MntReqMstr") Then
                Dim S2, S3, S4, S5 As String
                S2 = pVal.FormTypeEx
                S3 = pVal.EventType.ToString
                S4 = pVal.Before_Action.ToString
                S5 = pVal.ItemUID

                'Debug.WriteLine(S2 & " " & S3 & " " & S4 & " " & S5)

                Try

                    If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then

                        objform = objApplication.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount)
                        objMaintReqMaster.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)

                    End If

                Catch ex As Exception
                    Dim S As String = ex.Message
                    Throw ex
                End Try

            ElseIf (pVal.FormTypeEx = "B1FAM_FA_MaintType") Then
                ClsSBO.objMaintType.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent)
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_SetBrz") Then
                ClsSBO.objSetBrz.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent)
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_MaintWO") Then

                ClsSBO.objMaintWO.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent)

            ElseIf (pVal.FormTypeEx = "142") Or (pVal.FormTypeEx = "1470000200") Or (pVal.FormTypeEx = "1250000940") Or (pVal.FormTypeEx = "720") Then

                objPO.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent)

                'ElseIf (pVal.FormTypeEx = "B1FAM_FA_Ledger") Then
                '    objform = objApplication.Forms.GetForm(pVal.FormType, pVal.FormTypeCount)
                '    objFisledger.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)


            ElseIf (pVal.FormTypeEx = "150") Then

                objItemMaster.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, oForm)

                'SBO_Appln_ItemEvent150
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_GELedger") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm(pVal.FormType, pVal.FormTypeCount)
                    objGeneralLedger.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
                'ElseIf (pVal.FormTypeEx = "B1FAM_FA_Ledger") Then
                '    If (pVal.ItemUID = "1") And pVal.Before_Action = True Then
                '        LoadFromXML("FinancialLedgerInquiry.xml")
                '    End If
            ElseIf (pVal.FormType = "806") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm(pVal.FormType, pVal.FormTypeCount)
                    objGLAccountDet.ItemEvent(FormUID, pVal, BubbleEvent)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_AssetBook") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD Then
                    'And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_AssetBook", pVal.FormTypeCount)
                    objAssetBook.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                    'End If
                End If

            ElseIf pVal.FormTypeEx = "B1FAM_FA_BkUpdate" Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD Then
                    oForm = objApplication.Forms.GetForm("B1FAM_FA_BkUpdate", pVal.FormTypeCount)
                    objAssetBook.SBO_Appln_ItemEvent_BkUpdate(FormUID, pVal, BubbleEvent, oForm)
                End If


            ElseIf pVal.FormTypeEx = "B1FAM_FA_Ledger" Then
                If (pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE) Then
                    'And (pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_ACTIVATE And pVal.BeforeAction <> True) Then
                    If pVal.EventType = SAPbouiCOM.BoEventTypes.et_FORM_RESIZE Then
                        objform = objApplication.Forms.ActiveForm()
                    Else
                        objform = objApplication.Forms.GetForm("B1FAM_FA_Ledger", pVal.FormTypeCount)
                    End If

                    objLedger.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_CFL" And (pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD)) Then
                Dim oaform As SAPbouiCOM.Form = objApplication.Forms.ActiveForm
                If oaform.UniqueID = pVal.FormUID Then
                    objform = objApplication.Forms.Item(pVal.FormUID)
                    'objform = objApplication.Forms.GetForm(pVal.FormType, pVal.FormTypeCount)
                    objChooseFromList.ItemEvent(FormUID, pVal, BubbleEvent)
                End If

            ElseIf pVal.FormTypeEx = "B1FAM_FA_Deprec" Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_Deprec", pVal.FormTypeCount)
                    objAssetDepreciation.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf pVal.FormTypeEx = "B1FAM_FA_Import" Then
                Dim s As String
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_Import", pVal.FormTypeCount)
                    Try
                        objImports.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                    Catch ex As Exception
                        s = ex.Message
                        Throw ex
                    End Try

                End If
                '

            ElseIf (pVal.FormTypeEx = "B1FAM_FA_Transfer") Then
                objTransfer.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                '"B1FAM_FA_ARQuote"
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ARQuote") Then
                objARQuote.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_Retire") Then
                objRetirement.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_Physical") Then
                objphysicalLocationSetup.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)

            ElseIf (pVal.FormTypeEx = "B1FAM_FA_Book") Then
                objBookSetup.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_Group") Then
                objGroupSetup.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_Calendar") Then
                objCalendarSetup.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_CalPeriod") Then
                objCalPeriodSetup.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_Luxury") Then
                objLuxury.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
            ElseIf pVal.FormTypeEx = "B1FAM_FA_BGAD" Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_BGAD", pVal.FormTypeCount)
                    objBookGroupAccountDetermination.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_TaxLocation") Then
                objTaxLocation.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_OrgUnit") Then
                objOrganization.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_BookGroup") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_BookGroup", pVal.FormTypeCount)
                    objBookGroupDefaults.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_Properties") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_Properties", pVal.FormTypeCount)
                    objAssetProperties.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_RETTY") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_RETTY", pVal.FormTypeCount)
                    objRetirementType.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_RQType") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_RQType", pVal.FormTypeCount)
                    objMaintReqMaster.SBO_Appln_ItemEventMRTP(FormUID, pVal, BubbleEvent, objform)
                End If
                '
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_RECRHD") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_RECRHD", pVal.FormTypeCount)
                    objRecurr.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_Lease") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_Lease", pVal.FormTypeCount)
                    objLease.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ARLease") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_ARLease", pVal.FormTypeCount)
                    objARLeaseRent.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ARLsLong") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_ARLsLong", pVal.FormTypeCount)
                    objARLsLong.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ARRENT") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_ARRENT", pVal.FormTypeCount)
                    objARRental.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ARRentalScan") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_ARRentalScan", pVal.FormTypeCount)
                    objScan.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
                '
            ElseIf (pVal.FormTypeEx = "B1FAM_ARRentRet") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_ARRentRet", pVal.FormTypeCount)
                    objARRentalReturn.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ASLST") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_ASLST", pVal.FormTypeCount)
                    objAssetList.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_AssetSplit") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_AssetSplit", pVal.FormTypeCount)
                    objAssetSplit.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_CNTR_TEMPL") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_CNTR_TEMPL", pVal.FormTypeCount)
                    'objCONTR_TEMP.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
                '
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ARRentBill") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_ARRentBill", pVal.FormTypeCount)
                    objARRentalBill.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_CMVUpdt") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then

                    objCMVUpdt.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent)
                End If

            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ARAstLst") Then

                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_ARAstLst", pVal.FormTypeCount)
                    objARLeaseRent.SBO_Appln_ItemEventAssetList(FormUID, pVal, BubbleEvent, objform)
                End If

                ' '
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ItemDet") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_ItemDet", pVal.FormTypeCount)
                    objARLeaseRent.SBO_Appln_ItemEventItemDetail(FormUID, pVal, BubbleEvent, objform)
                End If

                'B1FAM_FA_ItemDet
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_GENREC") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_GENREC", pVal.FormTypeCount)
                    objGenRecurr.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If

            ElseIf (pVal.FormTypeEx = "B1FAM_FA_GMAINT") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_GMAINT", pVal.FormTypeCount)
                    objGenMaintPmt.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
                '
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_GENREQ") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_GENREQ", pVal.FormTypeCount)
                    objGenMaintReq.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If

            ElseIf (pVal.FormTypeEx = "B1FAM_FA_GENMWO") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_GENMWO", pVal.FormTypeCount)
                    objGenMaintWO.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If

            ElseIf (pVal.FormTypeEx = "B1FAM_FA_CostAdjReas") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_CostAdjReas", pVal.FormTypeCount)
                    objCostAdjReason.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf pVal.FormTypeEx = "B1FAM_FA_CostAdj" Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD Then 'pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE And 
                    objform = objApplication.Forms.GetForm("B1FAM_FA_CostAdj", pVal.FormTypeCount)
                    objCostAdjustments.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_SOPS") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_SOPS", pVal.FormTypeCount)
                    objSelectOpenPurchase.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                    strFormtype = "B1FAM_FA_SOPS"
                    strFormUID = pVal.FormUID
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_FrmInven") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_FrmInven", pVal.FormTypeCount)
                    objSelectFromInventory.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent, objform)

                End If

                '"B1FAM_FA_SerBatNum"
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_SerBatNum") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_SerBatNum", pVal.FormTypeCount)
                    objSelSernumBat.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent, objform)

                End If

            ElseIf (pVal.FormTypeEx = "B1FAM_FA_VPURC") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_VPURC", pVal.FormTypeCount)
                    objSelectOpenPurchase.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                    strFormtype = "B1FAM_FA_VPURC"
                    strFormUID = pVal.FormUID
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_LMAINT") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objGenLeasePmt.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent, objform)
                    strFormtype = "B1FAM_FA_LMAINT"
                    strFormUID = pVal.FormUID
                End If

            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ARBILL") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objARLeaseBill.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent, objform)
                    strFormtype = "B1FAM_FA_ARBILL"
                    strFormUID = pVal.FormUID
                End If
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ARBIllLONG") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objARBillLong.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent, objform)
                    strFormtype = "B1FAM_FA_ARBIllLONG"
                    strFormUID = pVal.FormUID
                End If
                '"B1FAM_FA_ARRENEW"
            ElseIf (pVal.FormTypeEx = "B1FAM_FA_ARRENEW") Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objARRenew.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent, objform)
                    strFormtype = "B1FAM_FA_ARRENEW"
                    strFormUID = pVal.FormUID
                End If
            ElseIf pVal.FormTypeEx = "B1FAM_FA_AsClear" Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_AsClear", pVal.FormTypeCount)
                    objAssetClearingAccount.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf pVal.FormTypeEx = "B1FAM_FA_VOP" Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_VOP", pVal.FormTypeCount)
                    objViewOpenPurchase.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf pVal.FormType = "141" Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("141", pVal.FormTypeCount)
                    objAPInvoice.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf pVal.FormTypeEx = "149" Or pVal.FormTypeEx = "139" Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount)
                    objB1Quote.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent)
                End If
            ElseIf pVal.FormTypeEx = "B1FAM_FA_ListForm" Then
                objform = objApplication.Forms.GetForm(pVal.FormTypeEx, pVal.FormTypeCount)
                objB1Quote.SBO_Appln_ItemEvent_List(objform.UniqueID, pVal, BubbleEvent)
            ElseIf pVal.FormType = "143" Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("143", pVal.FormTypeCount)
                    objAPGoodsReceipt.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf pVal.FormTypeEx = "B1FA_FA_SpreadCosts" Then
                If pVal.EventType = SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED Then
                    Debug.WriteLine("")

                End If
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then

                    objform = objApplication.Forms.GetForm("B1FA_FA_SpreadCosts", pVal.FormTypeCount)
                    objAPInvoice.SBO_Appln_ItemEvent_SpreadCosts(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf pVal.FormType = "181" Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("181", pVal.FormTypeCount)
                    objAPCredit.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf pVal.FormType = "392" Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("392", pVal.FormTypeCount)
                    objJournal.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                    'objSelectOpenPurchase.SBO_Appln_ItemEvent392(FormUID, pVal, BubbleEvent, objform)
                End If
            ElseIf pVal.FormTypeEx = "B1FAM_FA_DLLook" Then
                If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                    objform = objApplication.Forms.GetForm("B1FAM_FA_DLLook", pVal.FormTypeCount)
                    objDLLook.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent, objform)
                End If

            ElseIf pVal.FormTypeEx = "B1FAM_FA_License" Then
                'If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_UNLOAD And pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_CLOSE Then
                'objform = objApplication.Forms.GetForm("B1FAM_FA_License", pVal.FormTypeCount)
                objLicense.SBO_Appln_ItemEvent(objform, pVal, BubbleEvent)
            ElseIf pVal.FormTypeEx = "B1FAM_FA_ImpCal" Then
                objImpCalendar.SBO_Appln_ItemEvent(pVal, BubbleEvent)
            ElseIf pVal.FormTypeEx = "B1FAM_FA_USGTYP" Then
                ClsSBO.objUSGTYP.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent)
            ElseIf pVal.FormTypeEx = "B1FAM_FA_USGSTS" Then
                ClsSBO.objUSGSTS.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent)
            ElseIf pVal.FormTypeEx = "B1FAM_FA_RETRSN" Then
                ClsSBO.objRETRSN.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent)
            ElseIf pVal.FormTypeEx = "B1FAM_FA_EXSET" Then
                ClsSBO.objARExChgSet.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent)
            ElseIf pVal.FormTypeEx = "B1FAM_FA_EXItem" Then
                ClsSBO.objARExChgItem.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent)
            ElseIf pVal.FormTypeEx = "B1FAM_FA_UOP" Then
                ClsSBO.objUOP.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent)
            ElseIf pVal.FormTypeEx = "B1FAM_FA_Reval" Then
                ClsSBO.objReval.SBO_Appln_ItemEvent(pVal.FormUID, pVal, BubbleEvent)
            End If

            If (pVal.FormTypeEx = "Report") Then
                'objReports.SBO_Appln_ItemEvent(FormUID, pVal, BubbleEvent)
            End If
        Catch ex As Exception
            sMSG = ex.Message & " " & ex.StackTrace
            ClsSBO.objApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            'MsgBox(ex.Message & " " & ex.StackTrace)
        End Try
    End Sub
#End Region

#Region "Finalize"
    '*****************************************************************
    'Type               : Procedure
    'Name               : New
    'Parameter          : 
    'Return Value       : 
    'Author             : DEV-2
    'Created Date       : 
    'Last Modified By   : 
    'Modified Date      : 
    'Purpose            : Finalize
    '******************************************************************
    Protected Overrides Sub Finalize()
        MyBase.Finalize()
    End Sub
#End Region

    Private Shared Sub objApplication_FormDataEvent(ByRef BusinessObjectInfo As SAPbouiCOM.BusinessObjectInfo, ByRef BubbleEvent As Boolean) Handles objApplication.FormDataEvent
        Dim oForm As SAPbouiCOM.Form, sKey As String, sKey2 As String, i As Integer

        Try

            SetCultureInfo()

            oForm = objApplication.Forms.Item(BusinessObjectInfo.FormUID)
            Select Case oForm.TypeEx
                Case "B1FAM_FA_MntReqMstr"
                    objMaintReqMaster.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_CntrctMstr"
                    objContractMaster.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "140", "133"
                    objARInvoice.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "180", "179"
                    objARInvoice.SBO_FormDataEvent180(BusinessObjectInfo, oForm, BubbleEvent)
                Case "141" '141 is the A/P Invoice
                    objAPInvoice.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "142" '142 is the Purchase Order
                    'objPO.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "143"
                    objAPGoodsReceipt.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "150"
                    objItemMaster.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "170"
                    ClsSBO.objARInvoice.SBO_FormDataEvent170(BusinessObjectInfo, oForm, BubbleEvent)
                Case "181" '181 is the A/P Cr Memo
                    objMaintReqMaster.SBO_FormDataEvent181(BusinessObjectInfo, oForm, BubbleEvent)
                Case "392"
                    'objSelectOpenPurchase.SBO_FormDataEvent392(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_AssetBook"
                    'If BusinessObjectInfo.BeforeAction = True And BusinessObjectInfo.EventType = SAPbouiCOM.BoEventTypes.et_FORM_DATA_ADD Then
                    'sKey = oForm.Items.Item("73").Specific.value
                    '    For i = 0 To oForm.DataSources.DBDataSources.Item(0).Fields.Count - 1
                    '        'Debug.WriteLine(oForm.DataSources.DBDataSources.Item(i).TableName.ToString)
                    '        'Debug.WriteLine(oForm.DataSources.DBDataSources.Item(0).Fields.Item(i).)
                    '    Next


                    '    'sKey2 = oForm.DataSources.DataTables.Item("")

                    'End If

                    'Debug.WriteLine(BusinessObjectInfo.ActionSuccess)
                    ClsSBO.objAssetBook.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)

                Case "B1FAM_FA_AssetMaster"
                    ClsSBO.objAssetmaster.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_Transfer"
                    ClsSBO.objTransfer.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)

                Case "B1FAM_FA_Luxury"
                    ClsSBO.objLuxury.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)

                Case "B1FAM_FA_Lease"
                    ClsSBO.objLease.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)

                Case "B1FAM_FA_ARLease"
                    ClsSBO.objARLeaseRent.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)

                Case "B1FAM_FA_ARRENT"
                    ClsSBO.objARRental.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_ASLST"
                    ClsSBO.objAssetList.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_MaintType"
                    ClsSBO.objMaintType.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "651"
                    ClsSBO.objMaintWO.SBO_FormDataEvent_651(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_MaintWO"
                    ClsSBO.objMaintWO.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_ARQuote"
                    ClsSBO.objARQuote.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_ARRentRet"
                    ClsSBO.objARRentalReturn.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_AssetSplit"
                    ClsSBO.objAssetSplit.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_ARLsLong"
                    ClsSBO.objARLsLong.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_ItemDet"
                    ClsSBO.objARLeaseRent.SBO_FormDataEventItemDetail(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_RECRHD"
                    ClsSBO.objRecurr.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_DLLook"
                    ClsSBO.objDLLook.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_Retire"
                    ClsSBO.objRetirement.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_UOP"
                    ClsSBO.objUOP.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_Reval"
                    ClsSBO.objReval.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "B1FAM_FA_MeterType"
                    ClsSBO.objMeterType.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
                Case "FA_Lic"
                    ClsSBO.objUserLicense.SBO_FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)
            End Select

        Catch ex As Exception
            BubbleEvent = False
            ClsSBO.objApplication.MessageBox(ex.Message & " " & ex.StackTrace)
            ClsSBO.objApplication.SetStatusBarMessage(ex.Message & " " & ex.StackTrace, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
        End Try

    End Sub
    Public Shared Function BatchNumberLookup(sItemCode As String, sWHS As String, sBatchNum As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sSysNumber As String
        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


        sSQL = "  SELECT t1.""DistNumber""  FROM OBTN t1"
        sSQL &= " inner join OBTQ t2 "
        sSQL &= " 	on t2.""ItemCode"" = t1.""ItemCode"""
        sSQL &= " 	and t2.""SysNumber"" = t1.""SysNumber"""
        sSQL &= " 	and t2.""WhsCode"" = '" & sWHS.Trim & "'"
        sSQL &= " Where t1.""ItemCode"" = '" & sItemCode.Trim & "'"
        sSQL &= " and t1.""DistNumber"" = '" & sBatchNum.Trim & "'"

        'sSQL &= " SELECT ""SysNumber"" FROM OBTN "
        'sSQL &= " WHERE ""ItemCode"" = '" & sItemCode.Trim & "'"
        'sSQL &= " And ""DistNumber"" = '" & sBatchNum.Trim & "'"

        rs.DoQuery(sSQL)

        If rs.RecordCount > 0 Then
            sSysNumber = rs.Fields.Item(0).Value
            Return sSysNumber.Trim
        Else
            Return ""
        End If


    End Function
    Public Shared Sub MinimizeMessages()
        Dim oForm, oFormLog, oFormBox As SAPbouiCOM.Form, i As Integer
        Dim al As New ArrayList, s As String

        For i = 0 To ClsSBO.objApplication.Forms.Count - 1

            Try

 
            oForm = ClsSBO.objApplication.Forms.Item(i)
            's = oForm.TypeEx & " " & oForm.Title & " " & oForm.State.ToString
            'Debug.Print(s)
            If oForm.TypeEx = "10000020L" Then
                oFormBox = oForm
                ElseIf oForm.TypeEx = "683" Then
                    oFormLog = oForm
                    s = oForm.TypeEx & " " & oForm.Title & " " & oForm.State.ToString
                    Debug.Print(s)
                    'If oForm.State = SAPbouiCOM.BoFormStateEnum.fs_Restore Then
                    '    oForm.Items.Item("10000022").Click()
                    'End If


                    'If oForm.Height > 18 Then
                    '    oForm.Resize(oForm.Width, 18)
                    'End If

            End If
            Catch ex As Exception
                s = ex.Message & " " & ex.StackTrace
            End Try
        Next

        If IsNothing(oFormBox) Or IsNothing(oFormLog) Then
            'do nothing
        Else
            Try
                oFormLog.Close()
            Catch ex As Exception

            End Try

        End If





    End Sub
    Public Shared Function SerialNbrLookUp(sItemCode As String, sWhs As String, sIntrSerial As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sSysSerial As String
        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)



        sSQL = " SELECT ""SysSerial"" FROM OSRI WHERE ""ItemCode"" = '" & sItemCode & "'"
        sSQL &= " AND ""IntrSerial"" = '" & sIntrSerial & "'"
        sSQL &= " AND ""WhsCode"" = '" & sWhs & "'"
        sSQL &= " AND ""Status"" = 0"
        rs.DoQuery(sSQL)

        If rs.RecordCount > 0 Then
            sSysSerial = rs.Fields.Item(0).Value
            Return sSysSerial.Trim
        Else
            Return ""
        End If


    End Function
    Public Shared Sub UpdateJDT1UserFields(ByVal oJELines As SAPbobsCOM.JournalEntries_Lines)
        'Update the DIG user fields in the journal entry based on the value in the Costing Code

        Dim sSQL, sCostingCode As String, rs As SAPbobsCOM.Recordset
        Dim sCompany, sDept, sCC, sReg As String
        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sCostingCode = oJELines.CostingCode.ToString
        sCompany = oJELines.CostingCode.ToString.Substring(0, 2)
        sDept = oJELines.CostingCode.ToString.Substring(2, 2)
        sCC = oJELines.CostingCode.ToString.Substring(4, 3)


        oJELines.UserFields.Fields.Item("U_CompanyCode").Value = sCompany
        oJELines.UserFields.Fields.Item("U_Department").Value = sDept
        oJELines.UserFields.Fields.Item("U_CostCenter").Value = sCC

        sSQL = "SELECT ""U_Region"" FROM ""@AISCSCTR"" WHERE ""Code"" = '" + sCC + "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount < 1 Then
            Dim ex As New Exception("Region Not Found!")
            Throw ex
        End If

        sReg = rs.Fields.Item(0).Value
        oJELines.UserFields.Fields.Item("U_Region").Value = sReg

    End Sub
    Public Shared Sub ReleaseMDObject(ByRef myobject As Object)
        Try
            System.Runtime.InteropServices.Marshal.ReleaseComObject(myobject)

        Catch ex As Exception

        End Try

        myobject = Nothing
        GC.Collect()


    End Sub
    Public Shared Sub AddOneRow(oForm As SAPbouiCOM.Form, sMatrix As String, sDBDS As String)
        Dim oMatrix As SAPbouiCOM.Matrix, oDBDS As SAPbouiCOM.DBDataSource
        Dim sCode As String, i, j As Integer


        oMatrix = oForm.Items.Item(sMatrix).Specific
        oMatrix.FlushToDataSource()
        oDBDS = oForm.DataSources.DBDataSources.Item(sDBDS) '@B1FAM_FA_ARQuote_AT

        i = oMatrix.RowCount
        j = oDBDS.Size

        oDBDS.InsertRecord(j)

        i = oMatrix.RowCount
        j = oDBDS.Size

        If i = 0 And j = 2 Then
            oDBDS.RemoveRecord(0)
        End If

        oMatrix.LoadFromDataSource()


        If oForm.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE Then
            oForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
        End If

    End Sub

    Public Shared Sub DeleteRow(oForm As SAPbouiCOM.Form, sMatrix As String, sDBDS As String)
        Dim oMatrix As SAPbouiCOM.Matrix, oDBDS As SAPbouiCOM.DBDataSource, iRow As Integer


        oMatrix = oForm.Items.Item(sMatrix).Specific
        iRow = oMatrix.GetNextSelectedRow
        If iRow < 1 Then
            Exit Sub
        End If


        oMatrix.FlushToDataSource()
        oDBDS = oForm.DataSources.DBDataSources.Item(sDBDS)

        oDBDS.RemoveRecord(iRow - 1)

        oMatrix.LoadFromDataSource()

        If oForm.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE Then
            oForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
        End If


    End Sub

    Public Shared Sub SetUpListOfEnabledItems(ByVal oForm As SAPbouiCOM.Form, Optional bAddUds As Boolean = True)
        Dim uds As SAPbouiCOM.UserDataSource, i As Integer, bFirst As Boolean, oItem As SAPbouiCOM.Item, sStr As String

        'set up list of enable/disable fields here

        Try


            If bAddUds Then
                uds = oForm.DataSources.UserDataSources.Add("Enabled", SAPbouiCOM.BoDataType.dt_LONG_TEXT, 1800)
            Else
                uds = oForm.DataSources.UserDataSources.Item("Enabled")
            End If


            bFirst = True
            For i = 0 To oForm.Items.Count - 1

                oItem = oForm.Items.Item(i)
                Select Case oItem.Type
                    Case SAPbouiCOM.BoFormItemTypes.it_CHECK_BOX, SAPbouiCOM.BoFormItemTypes.it_COMBO_BOX, SAPbouiCOM.BoFormItemTypes.it_EDIT, SAPbouiCOM.BoFormItemTypes.it_EXTEDIT, SAPbouiCOM.BoFormItemTypes.it_GRID, SAPbouiCOM.BoFormItemTypes.it_MATRIX, SAPbouiCOM.BoFormItemTypes.it_OPTION_BUTTON
                        If oItem.Enabled = True Then
                            If bFirst Then
                                uds.Value = oItem.UniqueID
                                bFirst = False
                            Else
                                uds.Value = uds.Value + "," + oItem.UniqueID
                            End If
                        End If
                End Select
            Next

            'For i = 0 To oForm.DataSources.UserDataSources.Count - 1
            '    Debug.WriteLine(oForm.DataSources.UserDataSources.Item(i).UID.ToString)


            'Next

            i = oForm.DataSources.UserDataSources.Count

            sStr = uds.Value

        Catch ex As Exception

            sStr = ex.Message
            Throw ex

        End Try


    End Sub
    Public Shared Sub GetYearsAndDays(dtBeg As Date, dtEnd As Date, ByRef iYears As Integer, ByRef iDays As Integer)
        Dim dtDate, dtLast, IntDate As Date, iYearCount As Integer





        '        Declare @FromDate date
        'Declare @ThruDate date
        'Declare @IntDate date 
        'Declare @Years integer
        'Declare @Days integer

        iYears = DatePart(DateInterval.Year, dtEnd) - DatePart(DateInterval.Year, dtBeg)

        If DatePart(DateInterval.Month, dtBeg) > DatePart(DateInterval.Month, dtEnd) Then

            iYears = iYears - 1
        ElseIf (DatePart(DateInterval.Month, dtBeg) = DatePart(DateInterval.Month, dtEnd)) And (DatePart(DateInterval.Day, dtBeg) > DatePart(DateInterval.Day, dtEnd)) Then
            iYears = iYears - 1
        End If

        dtDate = DateAdd(DateInterval.Year, iYears, dtBeg)
        iDays = DateDiff(DateInterval.Day, dtDate, dtEnd)


        'Set @Years = 
        'DatePart(yy,@ThruDate) - DatePart(YY,@FromDate) 
        '-
        'CASE 
        ' WHEN DatePart(MM,@FromDate) > DatePart(MM,@ThruDate) THEN 1 
        ' WHEN DatePart(MM,@FromDate) = DatePart(MM,@ThruDate) and DatePart(DD,@FromDate) > DatePart(DD,@ThruDate) THEN 1
        ' ELSE 0
        '        End

        'Set @IntDate = DateAdd(YY,@Years,@FromDate)
        'Set @Days = DateDiff(DD,@IntDate,@ThruDate)
        'Select @Years, @IntDate, @Days




        '        dtDate = DateAdd(DateInterval.Year, 1, dtBeg) 'End of first year
        '            'dtDate = DateAdd(DateInterval.Day, -1, dtDate)
        '        iYearCount = 0
        '        dtLast = dtBeg

        '        Do While dtDate <= dtEnd
        '            iYearCount += 1
        '            dtLast = dtDate
        '            dtDate = DateAdd(DateInterval.Year, iYearCount + 1, dtBeg)
        '                'dtDate = DateAdd(DateInterval.Day, -1, dtDate)
        '        Loop


        '        iYears = iYearCount
        '        iDays = DateDiff(DateInterval.Day, dtLast, dtEnd)

    End Sub
    Public Shared Sub SetItemsEnabled(ByVal oForm As SAPbouiCOM.Form, ByVal bEnabled As Boolean, ByVal sKeyField As String)
        Dim uds As SAPbouiCOM.UserDataSource, i As Integer, bFirst As Boolean, oItem As SAPbouiCOM.Item
        Dim aList(), sList As String, DS As SAPbouiCOM.UserDataSources
        'set the enabled property of all the items in the enabled list to the value of bEnabled.


        uds = oForm.DataSources.UserDataSources.Item("Enabled")
        sList = uds.Value
        aList = uds.Value.ToString.Split(",")

        oForm.Items.Item(sKeyField).Click(SAPbouiCOM.BoCellClickType.ct_Regular)
        Try

            For i = 0 To aList.Length - 1
                oItem = oForm.Items.Item(aList(i))
                If oItem.UniqueID <> sKeyField Then
                    Try
                        oItem.Enabled = bEnabled
                    Catch ex As Exception
                        Debug.WriteLine(ex.Message)
                    End Try
                Else
                    'Key Field always enabled for lookup
                    oItem.Enabled = True
                End If
            Next

        Catch ex As Exception
            Throw ex
        End Try


    End Sub
    Public Shared Sub HandleMatrixChooseFrom(ByRef pval As SAPbouiCOM.ItemEvent, ByVal sSql As String, ByVal sCFLChoice As String, ByVal sColuid2 As String, ByRef BubbleEvent As Boolean, ByVal objForm As SAPbouiCOM.Form, Optional ByVal sKey2 As String = "")
        'OBSOLETE?
        Dim oRecset As SAPbobsCOM.Recordset
        Dim sKey As String, strSql As String
        Dim objedittext As SAPbouiCOM.EditText
        Dim objMatrix As SAPbouiCOM.Matrix
        'Dim objSBOAPI As New ClsSBO
        'Dim objForm As SAPbouiCOM.Form

        'objForm = oApplication.Forms.Item(pval.FormUID)
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        objMatrix = objForm.Items.Item(pval.ItemUID).Specific
        objMatrix.GetLineData(pval.Row)
        sKey = objMatrix.Columns.Item(pval.ColUID).Cells.Item(pval.Row).Specific.value
        If sKey <> "" Then
            strSql = sSql + " '" + sKey + "%'"
            oRecset.DoQuery(strSql)
        End If
        If oRecset.RecordCount = 1 Then
            If sColuid2 <> "" Then
                objMatrix.Columns.Item(sColuid2).Cells.Item(pval.Row).Specific.value = oRecset.Fields.Item(1).Value
                'objMatrix.SetLineData(pval.Row)
            Else
                'If pval.FormTypeEx = "B1FAM_FA_MntReqMstr" And pval.ColUID = "V_11" Then
                '    objMaintReqMaster.HandleContractDefaults(objForm.UniqueID, pval.Row)
                'End If

            End If
        Else
            'If (sKey <> "") Then
            Dim objChooseForm As SAPbouiCOM.Form
            Dim bFormOpen As Boolean
            clsChooseFromList.ItemUID = pval.ItemUID
            clsChooseFromList.SourceFormUID = pval.FormUID
            clsChooseFromList.SourceLabel = pval.Row
            clsChooseFromList.CFLChoice = sCFLChoice
            clsChooseFromList.sKey = sKey2
            objChooseForm = LoadForm("CFL.xml", "B1FAM_FA_CFL", bFormOpen)
            objChoose.databound(objChooseForm)
            BubbleEvent = False
            'ElseIf (sKey = "") Then
            '    Dim objChooseForm As SAPbouiCOM.Form
            '    clsChooseFromList.ItemUID = pval.ItemUID
            '    clsChooseFromList.SourceFormUID = pval.FormUID
            '    clsChooseFromList.SourceLabel = pval.Row
            '    clsChooseFromList.CFLChoice = sCFLChoice
            '    objChooseForm = oApplication.LoadForm("CFL.xml", "B1FAM_FA_CFL")
            '    objChoose.databound(objChooseForm)
            '    BubbleEvent = False
            'End If


        End If

    End Sub
    Public Shared Function GetCashFlowInterest(ByVal arCashFlow() As Double, ByVal dPrincipal As Double, ByVal dGuessInterest As Double, ByVal dIncrement As Double, ByRef lLevel As Long) As Double

        Dim dCalcPrincipal As Double

        lLevel += 1

        dCalcPrincipal = Math.Round(Microsoft.VisualBasic.NPV(dGuessInterest, arCashFlow), 2)

        If dIncrement = 0.00000001 Then

            Return dGuessInterest

        End If

        Debug.WriteLine(dCalcPrincipal.ToString)

        If dCalcPrincipal > dPrincipal Then

            dGuessInterest = Math.Round(dGuessInterest + dIncrement, 8)
            Return GetCashFlowInterest(arCashFlow, dPrincipal, dGuessInterest, dIncrement, lLevel)

        Else

            dGuessInterest = Math.Round(dGuessInterest - dIncrement, 8)
            dIncrement = Math.Round(dIncrement * 0.1, 8)
            dGuessInterest = Math.Round(dGuessInterest + dIncrement, 8)
            Return GetCashFlowInterest(arCashFlow, dPrincipal, dGuessInterest, dIncrement, lLevel)

        End If


    End Function
    Public Shared Function GetPmtAmt(ByVal dAmt As Double, ByVal dExecutory As Double, ByRef dThisExecutory As Double) As Double
        Dim dPmtAmt As Double

        If dAmt = dExecutory Then
            dPmtAmt = 0 'Only executory gets paid not any P&I
            dThisExecutory = dExecutory
        ElseIf dAmt < dExecutory Then ' 
            dPmtAmt = dAmt 'Just P&I no executory
            dThisExecutory = 0
        ElseIf dAmt > dExecutory Then
            dPmtAmt = Math.Round((dAmt - dExecutory), 2)
            dThisExecutory = dExecutory
        End If

        Return dPmtAmt

    End Function
    Public Shared Function GetNumPmtsYr(ByVal sFreq As String) As Integer
        Dim ireturn As Integer

        Select Case sFreq
            Case "M"
                ireturn = 12
            Case "Q"
                ireturn = 4
            Case "S"
                ireturn = 2
            Case "Y"
                ireturn = 1
            Case Else
                ireturn = -1
        End Select

        Return ireturn

    End Function
    Public Shared Function GetItemPrice(ByVal cardCode As String, ByVal itemCode As String, ByVal amount As Double, ByVal refDate As Date) As Double
        Dim vObj As SAPbobsCOM.SBObob, dPrice As Double
        Dim rs As SAPbobsCOM.Recordset
        Dim strResult As String
        Dim errResult As String

        If itemCode.Trim = "" Then
            dPrice = 0
            Return dPrice
        End If

        Try

            vObj = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoBridge)
            rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            rs = vObj.GetItemPrice(cardCode, itemCode, amount, refDate)

            If rs.RecordCount > 0 Then
                dPrice = rs.Fields.Item(0).Value
            End If

            Return dPrice

        Catch ex As Exception
            Dim ex1 As New Exception("ClsSBO.GetItemPrice " & ex.Message)
            Throw ex1
        End Try


    End Function



    Public Shared Function GetIntVal(ByVal s As String) As Integer
        Dim iInt As Integer

        If s.Trim = "" Then
            iInt = 0
        Else
            iInt = CInt(s)
        End If

        Return iInt

    End Function
    Public Shared Function PutDoubleVal(ByVal dAmt As Double) As String
        Dim sStr As String, s1 As String

        sStr = dAmt.ToString


        Try
            s1 = sStr.Replace(ClsSBO.sThousSep, "")
        Catch ex As Exception
            s1 = sStr
        End Try

        s1 = s1.Replace(ClsSBO.sDecimalSep, ".")
        sStr = s1
        Return sStr

    End Function

    Public Shared Function GetDoubleVal(ByVal s1 As String) As Double
        Dim dDbl As Double, s As String

        s = s1

        If Left(s, 1) = "." Or Left(s, 1) = "," Then
            s = "0" & s
        End If

        If s.Trim = "" Then
            dDbl = 0
        Else
            If Not IsNumeric(s) Then ' might contain currency symbol
                Try
                    s = s1.Substring(3)
                Catch ex As Exception
                    s = "0"
                End Try
                If s.Trim = "" Then
                    s = "0"
                End If
            End If
            dDbl = CDbl(s.ToString.Replace(".", ClsSBO.sDecimalSep))
            End If
            Return dDbl

    End Function


    Public Shared Sub HandleMultiDims(ByVal oDBDS As SAPbouiCOM.DBDataSource)
        Dim sTemp, sArray() As String

        If ClsSBO.sUseMltDims = "Y" Then

            sTemp = oDBDS.GetValue("U_CostCode", 0).Trim & ";" & oDBDS.GetValue("U_OcrCode2", 0).Trim & ";" & oDBDS.GetValue("U_OcrCode3", 0).Trim & ";" & oDBDS.GetValue("U_OcrCode4", 0).Trim & ";" & oDBDS.GetValue("U_OcrCode5", 0).Trim
            oDBDS.SetValue("U_MDUnifid", 0, sTemp)

        End If

    End Sub
    Public Shared Sub SetConfigVariables()
        Dim sYN As String, sValue As String
        Dim rs As SAPbobsCOM.Recordset, sSQL, sVal, s As String
        Dim decimalSeparator, sMSG As String, Locale, sCulture As String
        Dim oCompanyService As SAPbobsCOM.CompanyService

        Try

            oCompanyService = ClsSBO.oCompany.GetCompanyService
            oPathAdmin = oCompanyService.GetPathAdmin

            rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            


            'FAMe Transaction Code
            sSQL = "SELECT ""TrnsCode"" FROM OTRC WHERE ""TrnsCode"" = 'FAMe'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                ClsSBO.bFAMe = True
            Else
                ClsSBO.bFAMe = False
            End If

            'Branch Handling
            sSQL = "SELECT top 1 ""BPLId"" from OBPL"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                ClsSBO.bBranchHandling = True
            Else
                ClsSBO.bBranchHandling = False
            End If

            GetOneConfigRec("_SAPLoc", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.sSAPLoc = sValue.Trim
            Else
                ClsSBO.sSAPLoc = ""
            End If


            If ClsSBO.sSAPLoc = "Brazil" Then
                ClsSBO.bBrazil = True
            Else
                bBrazil = False
            End If

            If ClsSBO.sSAPLoc = "UK" Then
                ClsSBO.bUK = True
            Else
                ClsSBO.bUK = False
            End If



            'Check for the windows decimal separator
            decimalSeparator = Globalization.CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator
            Locale = System.Threading.Thread.CurrentThread.CurrentCulture.Name ' & Locale

            System.Threading.Thread.CurrentThread.Name = "FAMe"
            s = System.Threading.Thread.CurrentThread.Name

            ClsSBO.sCurrentCulture = ""
            Dim oCultureInfo As System.Globalization.CultureInfo

            If decimalSeparator <> ClsSBO.sDecimalSep Then
                Select Case sSAPLoc.Trim

                    Case "Brazil"

                        ClsSBO.sCurrentCulture = "pt-BR"

                    Case "UK"

                        ClsSBO.sCurrentCulture = "en-GB"

                    Case Else

                        If ClsSBO.sDecimalSep = "." Then
                            ClsSBO.sCurrentCulture = "en-US"
                        Else
                            ClsSBO.sCurrentCulture = "nb-NO"
                        End If


                End Select

                s = Globalization.CultureInfo.CurrentCulture.ToString

                Dim sCultureName As String
                sCultureName = System.Threading.Thread.CurrentThread.CurrentCulture.Name
                ClsSBO.SetCultureInfo()
                sCultureName = System.Threading.Thread.CurrentThread.CurrentCulture.Name
                decimalSeparator = Globalization.CultureInfo.CurrentCulture.NumberFormat.NumberDecimalSeparator

            End If



            If decimalSeparator <> ClsSBO.sDecimalSep Then
                sMSG = "Windows Decimal Separator must match Business One Decimal Separator! Fixed Assets Terminated."
                ClsSBO.objApplication.MessageBox(sMSG)
                Dim ex As New Exception(sMSG)
                Throw ex
            End If





            'Are there any company specific customizations to Fixed Assets?
            ClsSBO.bDIG = False
            ClsSBO.bPRM = False
            ClsSBO.bAGS = False
            ClsSBO.bVM = False
            ClsSBO.bCM = False
            ClsSBO.bPILEDYN = False
            ClsSBO.bRenteco = False
            ClsSBO.bCalcasieu = False
            ClsSBO.bICR = False
            ClsSBO.bTanqia = False
            ClsSBO.bMashova = False
            GetOneConfigRec("Custom", sYN, sValue)

            System.Runtime.InteropServices.Marshal.ReleaseComObject(rs)
            GC.Collect()


            If sYN = "Y" Then
                If sValue = "DIG" Then
                    ClsSBO.bDIG = True
                    objFA.objSBOAPI.AddAlphaMemoField("OPCH", "DocScan1", "Scanned Document Path", 2400)
                    objFA.objSBOAPI.AddAlphaMemoField("OJDT", "DocScan1", "Scanned Document Path", 2400)
                ElseIf sValue = "PRM" Then
                    ClsSBO.bPRM = True
                    'Add Banner user field
                    objFA.objSBOAPI.AddAlphaField("OPCH", "Banner", "Banner", 3)
                    objFA.objSBOAPI.AddNumericField("OITM", "FA_NBRBT", "Number of Batteries", 4, "0,4,6", ",4,6", "0")
                ElseIf sValue = "AGS" Then
                    ClsSBO.bAGS = True
                ElseIf sValue = "VM" Then
                    ClsSBO.bVM = True
                ElseIf sValue = "CM" Then
                    ClsSBO.bCM = True
                ElseIf sValue = "PILEDYN" Then
                    ClsSBO.bPILEDYN = True
                ElseIf UCase(sValue) = "CITYPARKS" Then
                    ClsSBO.bCityParks = True
                ElseIf UCase(sValue) = "RENTECO" Then
                    ClsSBO.bRenteco = True
                ElseIf UCase(sValue) = "CALCASIEU" Then
                    ClsSBO.bCalcasieu = True
                ElseIf UCase(sValue) = "TANQIA" Then
                    ClsSBO.bTanqia = True
                ElseIf UCase(sValue) = "ICR" Then
                    ClsSBO.bICR = True
                ElseIf UCase(sValue) = "MASHOVA" Then
                    ClsSBO.bMashova = True
                End If

            End If

            rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


            ClsSBO.bARLeaseRent = False

            GetOneConfigRec("AsstLsAR", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bAsstLsAR = True
                ClsSBO.bARLeaseRent = True
            Else
                ClsSBO.bAsstLsAR = False
            End If



            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bAsstLsAR = True
                ClsSBO.bARLeaseRent = True
            Else
                ClsSBO.bAsstLsAR = False
            End If

            '


            GetOneConfigRec("ARQuote", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bARQuote = True
                ClsSBO.bARLeaseRent = True
            Else
                ClsSBO.bARQuote = False
            End If

            GetOneConfigRec("AsLsARLT", sYN, sValue)
            ClsSBO.bArrears = False
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bAsLsARLT = True
                ClsSBO.bARLeaseRent = True
                If sValue = "Arrears" Then
                    ClsSBO.bArrears = True
                End If
            Else
                ClsSBO.bAsLsARLT = False
            End If


            'RtnPhyLo
            GetOneConfigRec("RtnPhyLo", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bRtnPhyLo = True
                ClsSBO.sRtnPhyLo = sValue
            Else
                ClsSBO.bRtnPhyLo = False
                ClsSBO.sRtnPhyLo = ""
            End If


            GetOneConfigRec("AsLsARST", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bAsLsARST = True
                ClsSBO.bARLeaseRent = True

            Else
                ClsSBO.bAsLsARST = False
            End If

            GetOneConfigRec("AsLsARPr", sYN, sValue)
            If sYN = "N" Then
                ClsSBO.bAsLsARPr = False
            Else
                ClsSBO.bAsLsARPr = True
            End If


            'AsLsARPr

            ClsSBO.bAPAssetAuto = False
            GetOneConfigRec("APAsset", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bAPAsset = True
                If sValue = "AUTO" Then
                    ClsSBO.bAPAssetAuto = True
                End If
            Else
                ClsSBO.bAPAsset = False
            End If

            GetOneConfigRec("AsstLsAP", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bAsstLsAP = True
            Else
                ClsSBO.bAsstLsAP = False
            End If

            GetOneConfigRec("MngCmpnt", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bMngCmpnt = True
            Else
                ClsSBO.bMngCmpnt = False
            End If

            GetOneConfigRec("DLLook", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bDLLookup = True
            Else
                ClsSBO.bDLLookup = False
            End If

            'MntCntPO
            GetOneConfigRec("MntCntPO", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bMntCntPO = True
            Else
                ClsSBO.bMntCntPO = False
            End If

            'MntAttach
            GetOneConfigRec("MntAttach", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bMntAttach = True
            Else
                ClsSBO.bMntAttach = False
            End If

            'JCEstQty
            GetOneConfigRec("JCEstQty", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bJCEstQty = True
            Else
                ClsSBO.bJCEstQty = False
            End If


            'JCActQty 
            GetOneConfigRec("JCActQty", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bJCActQty = True
            Else
                ClsSBO.bJCActQty = False
            End If

            'DfltFreq
            GetOneConfigRec("DfltFreq", sYN, sValue)
            ClsSBO.sDfltFreq = sValue

            'MktAttach
            GetOneConfigRec("MktAttach", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bMktAttach = True
            Else
                ClsSBO.bMktAttach = False
            End If


            'RmActSeg
            GetOneConfigRec("RmActSeg", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bRmActSeg = True
            Else
                ClsSBO.bRmActSeg = False
            End If

            GetOneConfigRec("AsstMnt", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bAsstMnt = True
            Else
                ClsSBO.bAsstMnt = False
            End If


            GetOneConfigRec("USECUST", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bUseCust = True
            Else
                ClsSBO.bUseCust = False
            End If

            GetOneConfigRec("MassTran", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bMassTran = True
                ClsSBO.sMassTran = sValue
            Else
                ClsSBO.bMassTran = False
            End If

            GetOneConfigRec("AsstSplt", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bAssetSplit = True
            Else
                ClsSBO.bAssetSplit = False
            End If

            GetOneConfigRec("DfltSlsp", sYN, sValue)
            ClsSBO.sDfltSlsp = sValue

            GetOneConfigRec("WarnCont", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bWarnCont = True
            Else
                ClsSBO.bWarnCont = False
            End If


            GetOneConfigRec("PhysInvt", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bPhysInvt = True
            Else
                ClsSBO.bPhysInvt = False
            End If

            GetOneConfigRec("RecurrAP", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bRecurrAP = True
            Else
                ClsSBO.bRecurrAP = False
            End If

            GetOneConfigRec("UnlBks", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bUnlBks = True
            Else
                ClsSBO.bUnlBks = False
            End If


            sSQL = "SELECT TOP 1 ""EnbSgmnAct"" FROM CINF"
            rs.DoQuery(sSQL)
            If rs.Fields.Item(0).Value = "Y" Then
                ClsSBO.bSegmentedAcct = True
            Else
                ClsSBO.bSegmentedAcct = False
            End If

            GetOneConfigRec("UOP", sYN, sValue)
            If sYN = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bUOP = True
                ClsSBO.sUOPValue = sValue
            Else
                ClsSBO.bUOP = False
                ClsSBO.sUOPValue = ""
            End If

            'UOPDep
            GetOneConfigRec("UOPDep", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bUOPDep = True
                ClsSBO.sUOPDep = sValue.Trim
            Else
                ClsSBO.bUOPDep = False
                ClsSBO.sUOPDep = ""
            End If

            GetOneConfigRec("USEINVNT", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bUseInventory = True
                ClsSBO.sInventoryWhse = sValue
            Else
                ClsSBO.bUseInventory = False
                ClsSBO.sInventoryWhse = ""
            End If

            GetOneConfigRec("MultFrIn", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bMultFrIn = True
            Else
                ClsSBO.bMultFrIn = False
            End If

            GetOneConfigRec("INCLCSFL", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bINCLCSFL = True
            Else
                ClsSBO.bINCLCSFL = False
            End If

            GetOneConfigRec("INCLPRFL", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bINCLPRFL = True
            Else
                ClsSBO.bINCLPRFL = False
            End If


            GetOneConfigRec("RntUsUsg", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bRntUsUsg = True
            Else
                ClsSBO.bRntUsUsg = False
            End If


            GetOneConfigRec("RntUsSvc", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bRntUsSvc = True
            Else
                ClsSBO.bRntUsSvc = False
            End If


            GetOneConfigRec("RntUsTmp", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bRntUsTmp = True
            Else
                ClsSBO.bRntUsTmp = False
            End If


            GetOneConfigRec("RnScnIn", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bRnScnIn = True
            Else
                ClsSBO.bRnScnIn = False
            End If

            GetOneConfigRec("RnScnOut", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bRnScnOut = True
            Else
                ClsSBO.bRnScnOut = False
            End If

            GetOneConfigRec("MWOCmbin", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bMWOCmbin = True
            Else
                ClsSBO.bMWOCmbin = False
            End If

            'MWOCmbMn
            GetOneConfigRec("MWOCmbMn", sYN, sValue)
            If sYN = "Y" Then
                ClsSBO.bMWOCmbMn = True
            Else
                ClsSBO.bMWOCmbMn = False
            End If

            GetOneConfigRec("MWOUpdNx", sYN, sValue)
            ClsSBO.sMWOUpdNx = sYN
            If sYN = "Y" Then
                ClsSBO.bMWOUpdNx = True
            Else
                ClsSBO.bMWOUpdNx = False
            End If

            'Required Project and Cost Fields for Asset Master
            GetOneConfigRec("AsstProj", sYN, sValue)
            If sYN = "Y" Then
                bProjCost(0) = True
            End If
            GetOneConfigRec("AsstCC1", sYN, sValue)
            If sYN = "Y" Then
                bProjCost(1) = True
            End If
            GetOneConfigRec("AsstCC2", sYN, sValue)
            If sYN = "Y" Then
                bProjCost(2) = True
            End If
            GetOneConfigRec("AsstCC3", sYN, sValue)
            If sYN = "Y" Then
                bProjCost(3) = True
            End If
            GetOneConfigRec("AsstCC4", sYN, sValue)
            If sYN = "Y" Then
                bProjCost(4) = True
            End If
            GetOneConfigRec("AsstCC5", sYN, sValue)
            If sYN = "Y" Then
                bProjCost(5) = True
            End If


            'Protect Asset from entry/Update by user - Auto determined
            GetOneConfigRec("AsstIDPr", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bAsstIDPr = True
            Else
                ClsSBO.bAsstIDPr = False
            End If

            'RnAstChk.
            GetOneConfigRec("RnAstChk", sYN, sValue)
            ClsSBO.sRnAstChk = sValue
            If sYN.Trim = "Y" Then
                ClsSBO.bRnAstChk = True
            Else
                ClsSBO.bRnAstChk = False
            End If

            'RRsvUsSt.
            GetOneConfigRec("RRsvUsSt", sYN, sValue)
            ClsSBO.sRRsvUsSt = sValue
            If sYN.Trim = "Y" Then
                ClsSBO.bRRsvUsSt = True
                ClsSBO.sRRsvUsSt = sValue
            Else
                ClsSBO.bRRsvUsSt = False
                ClsSBO.sRRsvUsSt = ""
            End If

            'LseUsSt.
            GetOneConfigRec("LseUsSt", sYN, sValue)
            ClsSBO.sLseUsSt = sValue
            If sYN.Trim = "Y" Then
                ClsSBO.bLseUsSt = True
                ClsSBO.sLseUsSt = sValue
            Else
                ClsSBO.bLseUsSt = False
                ClsSBO.sLseUsSt = ""
            End If

            'CpyLabor
            GetOneConfigRec("CpyLabor", sYN, sValue)
            ClsSBO.sCpyLabor = sValue
            If sYN.Trim = "Y" Then
                ClsSBO.bCpyLabor = True
                ClsSBO.sCpyLabor = sValue
            Else
                ClsSBO.bCpyLabor = False
                ClsSBO.sCpyLabor = ""
            End If

            'CpyInven
            GetOneConfigRec("CpyInven", sYN, sValue)
            ClsSBO.sCpyInven = sValue
            If sYN.Trim = "Y" Then
                ClsSBO.bCpyInven = True
                ClsSBO.sCpyInven = sValue
            Else
                ClsSBO.bCpyInven = False
                ClsSBO.sCpyInven = ""
            End If

            'CpyParts
            GetOneConfigRec("CpyParts", sYN, sValue)
            ClsSBO.sCpyParts = sValue
            If sYN.Trim = "Y" Then
                ClsSBO.bCpyParts = True
                ClsSBO.sCpyParts = sValue
            Else
                ClsSBO.bCpyParts = False
                ClsSBO.sCpyParts = ""
            End If

            'ARLsDnPy.
            GetOneConfigRec("ARLsDnPy", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bARLsDnPy = True
            Else
                ClsSBO.bARLsDnPy = False
            End If

            'ARLsDep.
            GetOneConfigRec("ARLsDep", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bARLsDep = True
            Else
                ClsSBO.bARLsDep = False
            End If

            'ARLsFin.
            GetOneConfigRec("ARLsFin", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bARLsFin = True
            Else
                ClsSBO.bARLsFin = False
            End If

            GetOneConfigRec("ASTSALIT", sYN, sValue)
            ClsSBO.sAstSalIt = sValue

            GetOneConfigRec("DFTPRLST", sYN, sValue)
            If sValue.Trim = "" Then
                ClsSBO.sDefltPriceList = "1"
            Else
                ClsSBO.sDefltPriceList = sValue
            End If

            'DftAstGr
            GetOneConfigRec("DftAstGr", sYN, sValue)
            If sYN.Trim = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bDftAstGr = True
                ClsSBO.sDftAstGr = sValue
            Else
                ClsSBO.bDftAstGr = False
                ClsSBO.sDftAstGr = ""
            End If

            'RnAutAst
            GetOneConfigRec("RnAutAst", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bRnAutAst = True
                ClsSBO.sRnAutAst = sValue
            Else
                ClsSBO.bRnAutAst = False
                ClsSBO.sRnAutAst = ""
            End If

            'RnOpnDL
            ClsSBO.GetOneConfigRec("RnOpnDL", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bRnOpnDL = True
            Else
                ClsSBO.bRnOpnDL = False
            End If

            'RnOpnIN
            ClsSBO.GetOneConfigRec("RnOpnIN", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bRnOpnIN = True
            Else
                ClsSBO.bRnOpnIN = False
            End If

            'RnOpnWO
            ClsSBO.GetOneConfigRec("RnOpnWO", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bRnOpnWO = True
            Else
                ClsSBO.bRnOpnWO = False
            End If

            'RenewAdv
            GetOneConfigRec("RenewAdv", sYN, sValue)
            ClsSBO.sRenewAdv = sValue

            'USEREVAL
            GetOneConfigRec("USEREVAL", sYN, sValue)
            If sYN.Trim = "Y" And ClsSBO.sFAMVersion = "A" Then
                ClsSBO.bUSEREVAL = True
            Else
                ClsSBO.bUSEREVAL = False
            End If


            ClsSBO.GetOneConfigRec("USESVCCL", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bUSESVCCL = True
            Else
                ClsSBO.bUSESVCCL = False
            End If


            ClsSBO.GetOneConfigRec("AsstAddl", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bAsstAddl = True
            Else
                ClsSBO.bAsstAddl = False
            End If

            ClsSBO.GetOneConfigRec("AsstMWO", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bAsstMWO = True
            Else
                ClsSBO.bAsstMWO = False
            End If


            ClsSBO.GetOneConfigRec("RnClArDc", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bRnClArDc = True
            Else
                ClsSBO.bRnClArDc = False
            End If


            ClsSBO.GetOneConfigRec("RnAutoCl", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bRnAutoCl = True
            Else
                ClsSBO.bRnAutoCl = False
            End If

            ClsSBO.GetOneConfigRec("RnUpdRtn", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bRnUpdRtn = True
            Else
                ClsSBO.bRnUpdRtn = False
            End If




            ClsSBO.GetOneConfigRec("AsTrChgs", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bAsTrChgs = True
            Else
                ClsSBO.bAsTrChgs = False
            End If

            ClsSBO.GetOneConfigRec("AsTrInvn", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bAsTrInvn = True
            Else
                ClsSBO.bAsTrInvn = False
            End If


            ClsSBO.GetOneConfigRec("AsTrIC", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bAsTrIC = True
            Else
                ClsSBO.bAsTrIC = False
            End If


            ClsSBO.GetOneConfigRec("AstSalIC", sYN, sValue)
            sAstSalIC = sValue
            If sYN.Trim = "Y" Then
                ClsSBO.bAstSalIC = True
            Else
                ClsSBO.bAstSalIC = False
            End If

            ClsSBO.GetOneConfigRec("AsMsSlA", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bAsMsSlA = True
            Else
                ClsSBO.bAsMsSlA = False
            End If


            ClsSBO.GetOneConfigRec("AsMsSlAI", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bAsMsSlAI = True
            Else
                ClsSBO.bAsMsSlAI = False
            End If


            ClsSBO.GetOneConfigRec("MassXfer", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMassXfer = True
            Else
                ClsSBO.bMassXfer = False
            End If

            ClsSBO.GetOneConfigRec("AutoAdd", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bAutoAdd = True
            Else
                ClsSBO.bAutoAdd = False
            End If

            ClsSBO.GetOneConfigRec("DfltDoc", sYN, sValue)
            ClsSBO.sDfltDoc = sValue

            ClsSBO.GetOneConfigRec("SignCapt", sYN, sValue)
            ClsSBO.sSignaturePath = sValue
            If sYN.Trim = "Y" Then
                ClsSBO.bSignature = True
            Else
                ClsSBO.bSignature = False
            End If


            ClsSBO.GetOneConfigRec("UseBoyum", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bBoyum = True
            Else
                ClsSBO.bBoyum = False
            End If


            'bMWODftSt
            ClsSBO.GetOneConfigRec("MWODftSt", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWODftSt = True
                ClsSBO.sMWODftSt = sValue
            Else
                ClsSBO.bMWODftSt = False
                ClsSBO.sMWODftSt = ""
            End If

            'bMWODftQu
            ClsSBO.GetOneConfigRec("MWODftQu", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWODftQu = True
                ClsSBO.sMWODftQu = sValue
            Else
                ClsSBO.bMWODftQu = False
                ClsSBO.sMWODftQu = ""
            End If


            'bMWODftQf
            ClsSBO.GetOneConfigRec("MWODftQf", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWODftQf = True
                ClsSBO.sMWODftQf = sValue
            Else
                ClsSBO.bMWODftQf = False
                ClsSBO.sMWODftQf = ""
            End If

            'bARLsRsIn
            ClsSBO.GetOneConfigRec("ARLsRsIn", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bARLsRsIn = True
            Else
                ClsSBO.bARLsRsIn = False
            End If

            'RentQuot
            ClsSBO.GetOneConfigRec("RentQuot", sYN, sValue)
            If sYN.Trim = "Y" And ClsSBO.bAsLsARST = True Then
                ClsSBO.bRentQuot = True
            Else
                ClsSBO.bRentQuot = False
            End If

            'MWOfrQt
            ClsSBO.GetOneConfigRec("MWOfrQt", sYN, sValue)
            If sYN.Trim = "Y" And ClsSBO.bAsstMnt = True Then
                ClsSBO.bMWOfrQt = True
            Else
                ClsSBO.bMWOfrQt = False
            End If

            'MWOfrSO
            ClsSBO.GetOneConfigRec("MWOfrSO", sYN, sValue)
            If sYN.Trim = "Y" And ClsSBO.bAsstMnt = True Then
                ClsSBO.bMWOfrSO = True
            Else
                ClsSBO.bMWOfrSO = False
            End If

            'MWOfrRnt
            ClsSBO.GetOneConfigRec("MWOfrRnt", sYN, sValue)
            If sYN.Trim = "Y" And ClsSBO.bAsstMnt = True Then
                ClsSBO.bMWOfrRnt = True
            Else
                ClsSBO.bMWOfrRnt = False
            End If

            'MWOAddAt
            ClsSBO.GetOneConfigRec("MWOAddAt", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWOAddAt = True
            Else
                ClsSBO.bMWOAddAt = False
            End If

            'MWOSplit
            ClsSBO.GetOneConfigRec("MWOSplit", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWOSplit = True
            Else
                ClsSBO.bMWOSplit = False
            End If

            'MWOClose
            ClsSBO.GetOneConfigRec("MWOClose", sYN, ClsSBO.sMWOClose)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWOClose = True
            Else
                ClsSBO.bMWOClose = False
            End If

            'MWODftBn
            ClsSBO.GetOneConfigRec("MWODftBn", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWODftBn = True
            Else
                ClsSBO.bMWODftBn = False
            End If

            'JobCost
            ClsSBO.GetOneConfigRec("JobCost", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bJobCost = True
            Else
                ClsSBO.bJobCost = False
            End If



            'MWOCmbMD
            ClsSBO.GetOneConfigRec("MWOCmbMD", sYN, sValue)
            If sYN.Trim = "Y" And ClsSBO.bAsstMnt = True Then
                ClsSBO.bMWOCmbMD = True
            Else
                ClsSBO.bMWOCmbMD = False
            End If

            'MktRent
            ClsSBO.GetOneConfigRec("MktRent", sYN, sValue)
            If sYN.Trim = "Y" And ClsSBO.bAsstMnt = True Then
                ClsSBO.bMktRent = True
            Else
                ClsSBO.bMktRent = False
            End If

            'MktWOIt
            ClsSBO.GetOneConfigRec("MktWOIt", sYN, sValue)
            If sYN.Trim = "Y" And ClsSBO.bAsstMnt = True Then
                ClsSBO.bMktWOIt = True
            Else
                ClsSBO.bMktWOIt = False
            End If

            'bARLsRsJE
            ClsSBO.GetOneConfigRec("ARLsRsJE", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bARLsRsJE = True
            Else
                ClsSBO.bARLsRsJE = False
            End If

            'MWOSchdDt
            ClsSBO.GetOneConfigRec("MWOSchdDt", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWOSchdDt = True
            Else
                ClsSBO.bMWOSchdDt = False
            End If

            '
            ' MWOOpnPO
            ClsSBO.GetOneConfigRec("MWOOpnPO", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWOOpnPO = True
            Else
                ClsSBO.bMWOOpnPO = False
            End If

            'MWOOpnGI
            ClsSBO.GetOneConfigRec("MWOOpnGI", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWOOpnGI = True
            Else
                ClsSBO.bMWOOpnGI = False
            End If

            ' MWOOpnPR
            ClsSBO.GetOneConfigRec("MWOOpnPR", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWOOpnPR = True
            Else
                ClsSBO.bMWOOpnPR = False
            End If

            'MWOOpnSO
            ClsSBO.GetOneConfigRec("MWOOpnSO", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWOOpnSO = True
            Else
                ClsSBO.bMWOOpnSO = False
            End If

            'MWOOpnDL
            ClsSBO.GetOneConfigRec("MWOOpnDL", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWOOpnDL = True
            Else
                ClsSBO.bMWOOpnDL = False
            End If

            'MWOOpnIN
            ClsSBO.GetOneConfigRec("MWOOpnIN", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWOOpnIN = True
            Else
                ClsSBO.bMWOOpnIN = False
            End If

            'MWOGenRmk
            ClsSBO.GetOneConfigRec("MWOGenRmk", sYN, ClsSBO.sMWOGenRmk)
            If sYN.Trim = "Y" Then
                ClsSBO.bMWOGenRmk = True
            Else
                ClsSBO.bMWOGenRmk = False
            End If

            ClsSBO.GetOneConfigRec("VldCmpnt", sYN, sValue)
            If sYN.Trim = "Y" Then
                ClsSBO.bValidateComponents = True
            Else
                ClsSBO.bValidateComponents = False
            End If

            Dim ar() As String

            ClsSBO.GetOneConfigRec("USEACTIV", sYN, sValue)
            If sYN.Trim = "Y" Then
                Try
                    ar = sValue.Split(";")
                    sActivityUserCode = ar(0)
                    sActivityBP = ar(1)
                    sActivityType = ar(2)
                Catch ex As Exception
                    ClsSBO.objApplication.SetStatusBarMessage("Configuration error - Check 'USEACTIV'", SAPbouiCOM.BoMessageTime.bmt_Short, True)
                End Try
                ClsSBO.bUseActivity = True
            Else
                ClsSBO.bUseActivity = False
                sActivityUserCode = ""
                sActivityBP = ""
                sActivityType = ""
            End If

            'is this a VAT Tax localization?
            sSQL = "SELECT COUNT(*) FROM OVTG"
            rs.DoQuery(sSQL)
            If rs.Fields.Item(0).Value > 0 Then
                ClsSBO.bVAT = True
            Else
                ClsSBO.bVAT = False
            End If

            sSQL = "SELECT ""Size"" FROM OASG WHERE ""AbsId"" = 0"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                ClsSBO.iSeg1 = rs.Fields.Item(0).Value
            Else
                ClsSBO.iSeg1 = 0
            End If

            sSQL = "SELECT ""Size"" FROM OASG WHERE ""AbsId"" = 1"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                ClsSBO.iSeg2 = rs.Fields.Item(0).Value
            Else
                ClsSBO.iSeg2 = 0
            End If

            sSQL = "SELECT ""Size"" FROM OASG WHERE ""AbsId""= 2"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                ClsSBO.iSeg3 = rs.Fields.Item(0).Value
            Else
                ClsSBO.iSeg3 = 0
            End If

            sSQL = "SELECT ""Size"" FROM OASG WHERE ""AbsId"" = 3"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                ClsSBO.iSeg4 = rs.Fields.Item(0).Value
            Else
                ClsSBO.iSeg4 = 0
            End If

            sSQL = "SELECT ""Size"" FROM OASG WHERE ""AbsId"" = 4"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                ClsSBO.iSeg5 = rs.Fields.Item(0).Value
            Else
                ClsSBO.iSeg5 = 0
            End If


            'GetOneConfigRec("_LicName", sYN, sValue)
            'If sYN = "Y" Then
            '    ClsSBO.bLicenseCheck = True
            'Else
            '    ClsSBO.bLicenseCheck = False
            'End If

            sSQL = " Select ""U_AsstFin"", ""U_Maint"", ""U_Rental"", ""U_Lease"", ""U_Quote"" from ""@B1FAM_FA_USERLIC"" Where ""U_UserCode"" = '" & ClsSBO.oCompany.UserName & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                ClsSBO.sAssetFinancing = rs.Fields.Item(0).Value
                ClsSBO.sEquipMaint = rs.Fields.Item(1).Value
                ClsSBO.sEquipRental = rs.Fields.Item(2).Value
                ClsSBO.sEquipLease = rs.Fields.Item(3).Value
                ClsSBO.sQuote = rs.Fields.Item(4).Value
            Else
                ClsSBO.sAssetFinancing = "Y"
                ClsSBO.sEquipMaint = "Y"
                ClsSBO.sEquipRental = "Y"
                ClsSBO.sEquipLease = "Y"
                ClsSBO.sQuote = "Y"
            End If




            'sDfltMWOPriority
            sSQL = " select ""Dflt"" from ""CUFD"""
            sSQL &= "where ""TableID"" = '@B1FAM_FA_MWOMD'"
            sSQL &= "and ""AliasID"" = 'Priority'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sDfltMWOPriority = rs.Fields.Item(0).Value
            End If



            System.Runtime.InteropServices.Marshal.ReleaseComObject(rs)
            GC.Collect()


        Catch ex As Exception
            sValue = ex.Message & " " & ex.StackTrace
            Dim ex1 As New Exception(sValue)
            Throw ex1

        End Try


    End Sub
    Public Shared Sub SetCultureInfo()
        Dim oCultureInfo As Globalization.CultureInfo

        If IsNothing(ClsSBO.sCurrentCulture) Then
            Exit Sub
        End If

        If ClsSBO.sCurrentCulture.trim <> "" Then
            oCultureInfo = Globalization.CultureInfo.CreateSpecificCulture(ClsSBO.sCurrentCulture)
            System.Threading.Thread.CurrentThread.CurrentCulture = oCultureInfo
        End If

    End Sub



    Public Sub ConfigureMenu(Optional bLangChange As Boolean = False)


        Dim omenu, oNewMenu As SAPbouiCOM.MenuItem, oMenuItem As SAPbouiCOM.MenuItem, sXML As String
        Dim oNewItem As SAPbouiCOM.MenuCreationParams, oMenus As SAPbouiCOM.Menus, bOK As Boolean
        Dim sAsstActg, sQuote, sAsstMst As String

        Try


            LoadMenu("Menus.xml")



            omenu = objApplication.Menus.Item("FA")
            Try
                omenu.Image = Application.StartupPath & "\DRAWING.bmp"
            Catch ex As Exception
                ClsSBO.objApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            End Try



            '      <Menu Checked="0" Enabled="1" FatherUID="43520" Position="5" String="Asset Financing" Type="2" UniqueID="FA6"/>
            '      <Menu Checked="0" Enabled="1" FatherUID="FA6" Position="0" String="Asset Financing Contracts" Type="1"    UniqueID="FA_Menu15" />
            '      <Menu Checked="0" Enabled="1" FatherUID="FA6" Position="2" String="Gen Asset Financing Payments" Type="1"    UniqueID="FA_Menu23" />

            If ClsSBO.bAsstLsAP = True And ClsSBO.sAssetFinancing <> "N" Then
                '<Menu Checked="0" Enabled="1" FatherUID="43520" Position="5" String="Asset Financing" Type="2" UniqueID="FA6"/>
                omenu = objApplication.Menus.Item("43520")
                bOK = AddMenuItem(omenu, "FA6", True, 5, "Asset Financing", SAPbouiCOM.BoMenuType.mt_POPUP, oNewMenu)
                Try
                    omenu = objApplication.Menus.Item("FA6")
                    omenu.Image = Application.StartupPath & "\DRAWING.bmp"
                    AddMenuItem(omenu, "FA_Menu15", True, 0, "Asset Financing Contracts", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                    AddMenuItem(omenu, "FA_Menu23", True, 1, "Gen Asset Financing Payments", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)

                Catch ex As Exception
                    ClsSBO.objApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                End Try
            End If

            'omenu = objApplication.Menus.Item("FA6")
            'If ClsSBO.bAsstLsAP = True Then

            '    Try
            '        omenu.Image = Application.StartupPath & "\DRAWING.bmp"
            '    Catch ex As Exception
            '        ClsSBO.objApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            '    End Try
            '    omenu.Enabled = True
            'Else

            '    omenu.Enabled = False
            'End If


            'Hide AssetRevaluation
            If ClsSBO.bUSEREVAL = False Then
                Try
                    omenu = objApplication.Menus.Item("FA3")
                    oMenuItem = omenu.SubMenus.Item("FA_Menu19")
                    oMenuItem.Enabled = False
                Catch ex As Exception

                End Try

            End If

            If ClsSBO.bBrazil = False Then
                Try
                    omenu = objApplication.Menus.Item("FA1")
                    oMenuItem = omenu.SubMenus.Item("FA1_Menu21")
                    oMenuItem.Enabled = False
                Catch ex As Exception

                End Try

            End If


            If ClsSBO.sFAMVersion <> "A" Then
                'Hide Split Asset Option
                omenu = objApplication.Menus.Item("FA8")
                oMenuItem = omenu.SubMenus.Item("FA2_Menu2F")
                oMenuItem.Enabled = False
            End If

            omenu = objApplication.Menus.Item("FA8")

            Try
                oMenuItem = omenu.SubMenus.Item("FA2_Menu2D")
                oMenuItem.Enabled = False
                'If ClsSBO.bMassTran = True Then
                '    If ClsSBO.sMassTran = "B1ADV" Then
                '        oMenuItem.Enabled = True
                '    End If
                'End If
            Catch
                'menu doesn't exist so ignore
            End Try

            Try
                oMenuItem = omenu.SubMenus.Item("FA2_Menu2G")
                oMenuItem.Enabled = False
                If ClsSBO.bMassTran = True Then
                    oMenuItem.Enabled = True
                End If
            Catch
                'menu doesn't exist so ignore
            End Try

            If ClsSBO.bJobCost = True Then
                omenu = objApplication.Menus.Item("43520")
                bOK = AddMenuItem(omenu, "FA_JC", True, 11, "Job Costing", SAPbouiCOM.BoMenuType.mt_POPUP, oNewMenu)
                If bOK Then
                    omenu = oNewMenu
                    AddMenuItem(omenu, "FA_Menu32", True, 1, "Job Card", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                End If

                Try
                    omenu.Image = Application.StartupPath & "\DRAWING.bmp"
                Catch ex As Exception
                    MsgBox(ex.Message)
                End Try
            End If


            If ClsSBO.bAsstMnt = True And ClsSBO.sEquipMaint <> "N" Then
                omenu = objApplication.Menus.Item("43520")
                bOK = AddMenuItem(omenu, "FA_MN", True, 12, "Equipment Maintenance", SAPbouiCOM.BoMenuType.mt_POPUP, oNewMenu)
                If bOK Then
                    omenu = oNewMenu
                    AddMenuItem(omenu, "FA_Menu02", True, 0, "Maintenance Contracts", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)


                    If ClsSBO.bDIG = True Then
                        '        <Menu Checked="0" Enabled="1" FatherUID="FA_MN" Position="1" String="Maintenance Requests" Type="1"    UniqueID="FA_Menu03" />
                        AddMenuItem(omenu, "FA_Menu03", True, 1, "Maintenance Requests", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                        AddMenuItem(omenu, "FA_Menu13", True, 3, "Gen Scheduled Maint Requests", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                        AddMenuItem(omenu, "FA_Menu12", True, 2, "Gen Maint Contract Payments", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                    Else
                        AddMenuItem(omenu, "FA_Menu03", True, 1, "Work Order", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                        AddMenuItem(omenu, "FA_Menu13a", True, 4, "Gen Scheduled Maint Work Orders", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                        AddMenuItem(omenu, "FA_Menu12", True, 2, "Gen Maint Contract Payments", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                    End If

                    Try
                        omenu.Image = Application.StartupPath & "\DRAWING.bmp"
                    Catch ex As Exception
                        MsgBox(ex.Message)
                    End Try
                End If
            End If
            'If ClsSBO.bPhysInvt = False Then
            '    omenu = objApplication.Menus.Item("FA")
            '    oMenuItem = omenu.SubMenus.Item("FA5")
            '    oMenuItem.Enabled = False
            'End If

            If ClsSBO.bAsstLsAR = True Or ClsSBO.bAsLsARLT = True Or ClsSBO.bAsLsARST = True Then
                'Add the Rentals and Leases Menu
                omenu = objApplication.Menus.Item("43520")
                bOK = AddMenuItem(omenu, "FA_RL", True, 4, "Rentals and Leases", SAPbouiCOM.BoMenuType.mt_POPUP, oNewMenu)
                If bOK Then
                    omenu = oNewMenu
                    AddMenuItem(omenu, "FA_Menu30", True, 0, "Lease/Rental Quote", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                    AddMenuItem(omenu, "FA_Menu24", True, 1, "Equipment Lease Contract", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                    AddMenuItem(omenu, "FA_Menu26", True, 2, "Gen Lease Billings", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                    AddMenuItem(omenu, "FA_Menu25", True, 3, "Equipment Rental Contract", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                    AddMenuItem(omenu, "FA_Menu28", True, 4, "Equipment Rental Returns", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                    AddMenuItem(omenu, "FA_Menu27", True, 5, "Gen Rental Billings", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                    AddMenuItem(omenu, "FA_Menu21", True, 6, "Equipment Scheduled Contract", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                    AddMenuItem(omenu, "FA_Menu22", True, 7, "Gen Scheduled Billings", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                    AddMenuItem(omenu, "FA_Menu31", True, 7, "Renew Rental Contracts", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)

                    If bRntUsTmp = True Then
                        'AddMenuItem(omenu, "FA_Menu29", True, 7, "Contract Template", SAPbouiCOM.BoMenuType.mt_STRING, oNewMenu)
                    End If

                    Try
                        omenu.Image = Application.StartupPath & "\DRAWING.bmp"
                    Catch ex As Exception
                        ClsSBO.objApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                    End Try
                End If

                'Turn on the enabled Ar Lease Forms

                'Lease Rent
                oMenuItem = omenu.SubMenus.Item("FA_Menu30")
                oMenuItem.Enabled = ClsSBO.bARQuote
                oMenuItem = omenu.SubMenus.Item("FA_Menu21")
                oMenuItem.Enabled = ClsSBO.bAsstLsAR
                oMenuItem = omenu.SubMenus.Item("FA_Menu22")
                oMenuItem.Enabled = ClsSBO.bAsstLsAR
                'Long Term
                oMenuItem = omenu.SubMenus.Item("FA_Menu24")
                oMenuItem.Enabled = ClsSBO.bAsLsARLT
                oMenuItem = omenu.SubMenus.Item("FA_Menu26")
                oMenuItem.Enabled = ClsSBO.bAsLsARLT
                'Short Term
                oMenuItem = omenu.SubMenus.Item("FA_Menu25")
                oMenuItem.Enabled = ClsSBO.bAsLsARST
                oMenuItem = omenu.SubMenus.Item("FA_Menu27")
                oMenuItem.Enabled = ClsSBO.bAsLsARST
                oMenuItem = omenu.SubMenus.Item("FA_Menu28")
                oMenuItem.Enabled = ClsSBO.bAsLsARST

                sQuote = ClsSBO.GetUserLicProperty("U_Quote").ToString.Trim
                If sQuote = "N" Then
                    Try
                        omenu = objApplication.Menus.Item("FA_RL")
                        oMenuItem = omenu.SubMenus.Item("FA_Menu30")
                        oMenuItem.Enabled = False
                    Catch ex As Exception

                    End Try

                End If

            End If

            If ClsSBO.bRecurrAP = False Then
                omenu = objApplication.Menus.Item("2304")
                oMenuItem = omenu.SubMenus.Item("FA_Menu16")
                oMenuItem.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA_Menu17")
                oMenuItem.Enabled = False
            End If

            If ClsSBO.bUOP = False Then
                omenu = objApplication.Menus.Item("FA3")
                oMenuItem = omenu.SubMenus.Item("FA_Menu18")
                oMenuItem.Enabled = False
            Else
                omenu = objApplication.Menus.Item("FA3")
                oMenuItem = omenu.SubMenus.Item("FA_Menu18")
                oMenuItem.Enabled = True
            End If



            omenu = objApplication.Menus.Item("FA8")
            oMenuItem = omenu.SubMenus.Item("FA2_Menu2E")
            If ClsSBO.bPRM = False Then
                oMenuItem.Enabled = False
            Else
                oMenuItem.Enabled = True
            End If

            'omenu = objApplication.Menus.Item("FA3")
            'oMenuItem = omenu.SubMenus.Item("FA_Menu11") '
            'If ClsSBO.bPILEDYN = True Then
            '    oMenuItem.Enabled = False
            'Else
            '    oMenuItem.Enabled = True
            'End If


            sAsstActg = ClsSBO.GetUserLicProperty("U_AsstActg").ToString.Trim
            If sAsstActg = "N" Then
                omenu = objApplication.Menus.Item("FA")
                oMenuItem = omenu.SubMenus.Item("FA_Menu04")
                oMenuItem.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA_Menu10")
                oMenuItem.Enabled = False
                'oMenuItem = omenu.SubMenus.Item("FA3")
                'oMenuItem.Enabled = False

                omenu = omenu.SubMenus.Item("FA3")
                oMenuItem = omenu.SubMenus.Item("FA_Menu05") 'Depreciation
                oMenuItem.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA_Menu07") 'retirement
                oMenuItem.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA_Menu11") 'General Ledger
                oMenuItem.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA_Menu14") 'Asset Clearing
                oMenuItem.Enabled = False

                omenu = objApplication.Menus.Item("FA")
                omenu = omenu.SubMenus.Item("FA8")
                oMenuItem = omenu.SubMenus.Item("FA2_Menu2") 'Import Fixed Assets
                oMenuItem.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA2_Menu2A") 'License File
                oMenuItem.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA2_Menu2B") ' Calendar
                oMenuItem.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA2_Menu2C") ' Luxury Auto
                oMenuItem.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA2_Menu2D") 'Mass Retirement
                oMenuItem.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA2_Menu2E") 'Market Value
                oMenuItem.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA2_Menu2F") 'Asset Split
                oMenuItem.Enabled = False

            End If

            'sAsstMst
            sAsstMst = ClsSBO.GetUserLicProperty("U_AsstMst").ToString.Trim
            If sAsstMst = "N" Then
                omenu = objApplication.Menus.Item("FA")
                omenu.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA_Menu01") 'Asset Master
                oMenuItem.Enabled = False

                oMenuItem = omenu.SubMenus.Item("FA3") 'Transactions
                oMenuItem.Enabled = False
                oMenuItem = omenu.SubMenus.Item("FA8") 'Utilities
                oMenuItem.Enabled = False
            End If





            'Handle Language Translation Here
            HandleNonSDIS_MENU(bLangChange)

        Catch ex As Exception

            Dim s As String = ex.Message & " " & ex.StackTrace
            Throw ex

        End Try
    End Sub
    Private Function AddMenuItem(ByVal omenu As SAPbouiCOM.MenuItem, sUniqueID As String, bEnabled As Boolean, iPosition As Integer, sString As String, mType As SAPbouiCOM.BoMenuType, ByRef oNewMenu As SAPbouiCOM.MenuItem) As Boolean
        Dim oMenuItem As SAPbouiCOM.MenuItem, sXML As String
        Dim oNewItem As SAPbouiCOM.MenuCreationParams, oMenus As SAPbouiCOM.Menus

        oNewItem = ClsSBO.objApplication.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_MenuCreationParams)
        oNewItem.Type = mType
        oNewItem.UniqueID = sUniqueID
        oNewItem.Enabled = bEnabled
        oNewItem.Position = iPosition
        oNewItem.String = sString
        oNewItem.Checked = 0

        oMenus = omenu.SubMenus
        Try
            oNewMenu = oMenus.AddEx(oNewItem)
        Catch
            'will error if it already exists
            Return False
        End Try

        Return True

    End Function

    Private Sub HandleNonSDIS_MENU(Optional bLangChange As Boolean = False)
        Dim oMenuItem As SAPbouiCOM.MenuItem, omenu As SAPbouiCOM.MenuItem
        Dim sUniqueID, sParent, sLangID, sLangIDNew, sTranText As String



        If bLangChange = False Then
            If oCompany.language = SAPbobsCOM.BoSuppLangs.ln_English Then
                'No need to translate

                Exit Sub
            End If
            sLangIDNew = oCompany.language
        Else
            sLangIDNew = objApplication.Language
        End If


        Dim sSQL, sResult As String, rs As SAPbobsCOM.Recordset
        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""U_Value1"", ""U_Value2"", ""U_TranText"" FROM ""@B1FAM_FA_SDIS"" WHERE ""U_Type"" = 'Menu' AND ""U_LangID"" = '" & sLangIDNew.Trim & "'"
        rs.DoQuery(sSQL)
        Do While Not rs.EoF

            sParent = rs.Fields.Item(0).Value
            sUniqueID = rs.Fields.Item(1).Value
            sTranText = rs.Fields.Item(2).Value

            Try
                omenu = objApplication.Menus.Item(sParent)
                oMenuItem = omenu.SubMenus.Item(sUniqueID)
                oMenuItem.String = sTranText
            Catch ex As Exception
                objApplication.SetStatusBarMessage("Problem translating menu: " & sParent & " - " & sUniqueID & " " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            End Try

            rs.MoveNext()
        Loop



    End Sub
    Public Shared Sub SetDocumentSeriesJE(ByRef oDoc As SAPbobsCOM.JournalEntries, ByVal sSeriesName As String)
        Dim sYN As String, sSeries As String, rs As SAPbobsCOM.Recordset, sSQL As String

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        ClsSBO.GetOneConfigRec(sSeriesName, sYN, sSeries, False)


        If sYN = "Y" And sSeries <> "" Then
            sSQL = "SELECT ""Series"" FROM NNM1 WHERE ""SeriesName"" = '" & sSeries & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                oDoc.Series = rs.Fields.Item(0).Value
            End If
        End If


    End Sub
    Public Shared Sub SetDocumentSeries(ByRef oDoc As SAPbobsCOM.Documents, ByVal sSeriesName As String)
        Dim sYN As String, sSeries As String


        ClsSBO.GetOneConfigRec(sSeriesName, sYN, sSeries, False)
        If sYN = "Y" And sSeries <> "" Then
            oDoc.Series = sSeries
        End If


    End Sub

    Public Shared Sub GetOneConfigRec(ByVal sCode As String, ByRef sYN As String, ByRef sValue As String, Optional ByVal bMustExist As Boolean = True)
        Dim sSQL As String, rs As SAPbobsCOM.Recordset


        sYN = ""
        sValue = ""

        ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""U_OnOff"", ""U_Value"" FROM ""@B1FAM_FA_CONFIG"" WHERE ""Code"" = '" + sCode + "'"
        Try
            rs.DoQuery(sSQL)
        Catch ex As Exception
            System.Runtime.InteropServices.Marshal.ReleaseComObject(rs)
            GC.Collect()
            Throw ex
        End Try


        If rs.RecordCount <= 0 Then
            If bMustExist = True Then
                Dim ex As New Exception("Missing @B1FAM_FA_CONFIG record: " & sCode)
                Throw ex
            Else
                sYN = ""
                sValue = ""
            End If
        Else
            sYN = rs.Fields.Item(0).Value
            sValue = rs.Fields.Item(1).Value
        End If

        System.Runtime.InteropServices.Marshal.ReleaseComObject(rs)
        GC.Collect()

    End Sub
    Public Shared Function GetAssetProfitCenter(ByVal sAssetID As String, ByRef sProject As String, ByRef sOcrCode2 As String, ByRef sOcrCode3 As String, ByRef sOcrCode4 As String, ByRef sOcrCode5 As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset
        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""U_CostCode"", ""U_PrjCode"", ""U_OcrCode2"", ""U_OcrCode3"", ""U_OcrCode4"", ""U_OcrCode5"" FROM ""@B1FAM_FA_ASMD"" WHERE ""U_AssetID"" = '" & sAssetID.Trim + "'"
        rs.DoQuery(sSQL)

        If rs.RecordCount <= 0 Then
            Dim ex As New Exception("Asset not found: " & sAssetID.Trim)
            Throw ex
        End If

        sProject = rs.Fields.Item(1).Value.ToString
        sOcrCode2 = rs.Fields.Item(2).Value.ToString
        sOcrCode3 = rs.Fields.Item(3).Value.ToString
        sOcrCode4 = rs.Fields.Item(4).Value.ToString
        sOcrCode5 = rs.Fields.Item(5).Value.ToString

        Return rs.Fields.Item(0).Value.ToString

    End Function
    Public Shared Function GetAssetProfitCenter(ByVal sAssetID As String, ByRef sProject As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset
        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""U_CostCode"", ""U_PrjCode"" FROM ""@B1FAM_FA_ASMD"" WHERE ""U_AssetID"" = '" & sAssetID.Trim + "'"
        rs.DoQuery(sSQL)

        If rs.RecordCount <= 0 Then
            Dim ex As New Exception("Asset not found: " & sAssetID.Trim)
            Throw ex
        End If

        sProject = rs.Fields.Item(1).Value.ToString

        Return rs.Fields.Item(0).Value.ToString

    End Function
    Public Shared Function GetCostBasis(sAssetID As String, sBookCode As String) As Double
        Dim sSQL As String, dCostBasis As Double
        Dim oRec As SAPbobsCOM.Recordset
        oRec = objFA.objSBOAPI.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = " Select ""U_CosBasis"" from ""@B1FAM_FA_ASSBK"" WHERE ""U_AssetID""  = '" & sAssetID.Trim & "'"
        sSQL &= " AND ""U_BookCode"" = '" & sBookCode.Trim & "'"

        oRec.DoQuery(sSQL)
        If oRec.RecordCount > 0 Then
            dCostBasis = oRec.Fields.Item(0).Value
            Return dCostBasis
        Else
            Dim ex As New Exception("Asset/Book not found: " & sAssetID.Trim & " " & sBookCode.Trim)
            Throw ex
        End If

    End Function
    Public Shared Function GetCorporateBook() As String
        Dim sBookCode As String

        Dim strSQL As String
        Dim oRec As SAPbobsCOM.Recordset
        oRec = objFA.objSBOAPI.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        strSQL = "SELECT ""U_BookCode"" FROM ""@B1FAM_FA_BKSET"" WHERE ""U_IsCorprt"" = 'Y'"
        oRec.DoQuery(strSQL)
        If oRec.RecordCount > 0 Then
            sBookCode = oRec.Fields.Item(0).Value
            Return sBookCode.Trim
        Else
            Dim ex As New Exception("Corporate Book Not Set Up!")
            Throw ex
        End If

    End Function
    Public Shared Sub GetVendor(ByRef FormUID As String, ByRef BubbleEvent As Boolean, ByVal c1 As String, ByVal c2 As String)
        Dim sSQL As String
        sSQL = "SELECT ""CardCode"", ""CardName"" FROM OCRD WHERE ""CardType"" = 'S' AND ""CardCode"" = '"
        GetDescription(FormUID, BubbleEvent, c1, c2, sSQL)

    End Sub
    Public Shared Function GetAcctCode(ByVal FormatCode_ As String, Optional bThrowError As Boolean = True) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sFormatCode As String

        If FormatCode_ Is Nothing Then
            Exit Function
        End If

        If FormatCode_.Trim = "" Then
            Exit Function
        End If

        sFormatCode = ClsSBO.RemoveFormatCodeSeparators(FormatCode_)

        If sFormatCode.Trim = "" Then

        End If

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "SELECT ""AcctCode"" FROM OACT WHERE ""FormatCode"" = '" & sFormatCode & "'"
        rs.DoQuery(sSQL)

        If rs.RecordCount <= 0 Then
            If bThrowError = True Then
                Dim ex As New Exception("Account not found: " + sFormatCode)
                ex.Source = "Clssbo.GetAcctCode"
                Throw ex
            Else
                Return ""
            End If

        Else
            Return rs.Fields.Item(0).Value
        End If



    End Function
    Public Shared Function RemoveFormatCodeSeparators(sFormatCode_ As String) As String
        Dim sFormatCode As String

        Try

            If ClsSBO.bRmActSeg = True Then
                sFormatCode = sFormatCode_.Replace(ClsSBO.sAcctSep, "")
            Else
                sFormatCode = sFormatCode_
            End If

            Return sFormatCode

        Catch ex As Exception

            Throw ex

        End Try

    End Function

    Public Shared Function GetAcctCode(ByVal FormatCode_ As String, ByRef sAcctName As String, Optional bThrowError As Boolean = True) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sFormatCode As String

        sFormatCode = ClsSBO.RemoveFormatCodeSeparators(FormatCode_)

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "SELECT ""AcctCode"", ""AcctName"" FROM OACT WHERE ""FormatCode"" = '" & sFormatCode.Trim & "'"
        rs.DoQuery(sSQL)

        If rs.RecordCount <= 0 Then
            If bThrowError = True Then
                Dim ex As New Exception("Account not found: " + sFormatCode)
                ex.Source = "Clssbo.GetAcctCode"
                Throw ex
            Else
                sAcctName = ""
                Return ""
            End If

        Else
            sAcctName = rs.Fields.Item(1).Value.ToString.Trim
            Return rs.Fields.Item(0).Value.ToString.Trim
        End If

    End Function
    Public Shared Function GetFormatCode(ByVal sInstring As String) As String
        Dim sAcctName, sFormatCode As String, sReturn As String

        sFormatCode = GetFormatCode(sInstring, sAcctName)

        Try
            Return sFormatCode.Trim
        Catch ex As Exception
            Return ""
        End Try


    End Function

    Public Shared Function GetStringForSQL(ByVal oDBDS As SAPbouiCOM.DBDataSource, ByVal sFieldName As String, ByVal i As Integer) As String
        Dim sValue As String, dt As Date, sMSG As String

        'Format DB Datasource values for SQL

        sValue = oDBDS.GetValue(sFieldName, i)

        sMSG = oDBDS.Fields.Item(i).Type.ToString

        Select Case oDBDS.Fields.Item(i).Type
            Case SAPbouiCOM.BoFieldsType.ft_Float
                'If this has a decimal convert the Decimal separator to a standard period 
                sValue = ClsSBO.PutDoubleVal(sValue)

            Case SAPbouiCOM.BoFieldsType.ft_Date

                Try
                    dt = sValue
                Catch ex As Exception
                    sMSG = "Invalid date value clssbo.GetStringForSQL " & ex.Message
                    Dim ex1 As New Exception(sMSG)
                    Throw ex1
                End Try
                sValue = dt.ToString("yyyy-MM-dd")

        End Select

        Return sValue

    End Function
    Public Shared Function GetAcctFromName(ByVal sAcctName As String, ByRef sFormatCode As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sAcct As String

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        If sAcctName.Trim = "" Then
            sFormatCode = "????"
            Return ""
        End If

        sSQL = "SELECT ""AcctCode"""
        sSQL &= ", ""FormatCode"" FROM OACT WHERE ""AcctName"" = '" & sAcctName.Trim & "'"


        rs.DoQuery(sSQL)

        If rs.RecordCount <= 0 Then
            sFormatCode = "????"
            Return ""

        Else
            sFormatCode = rs.Fields.Item(1).Value
            sAcct = rs.Fields.Item(0).Value
            Return sAcct.Trim
        End If


    End Function
    Public Shared Function GetFormatCode(ByVal sInstring As String, ByRef sAcctName As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sFormatCode As String

        If sInstring.Trim = "" Then
            Exit Function
        End If


        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        If ClsSBO.bSegmentedAcct = False Then
            'strSQL = "Select AcctCode,AcctName,CurrTotal from OACT order by AcctCode"
            sSQL = "SELECT ""AcctCode"""
            sSQL &= ", ""AcctName"" FROM OACT WHERE ""AcctCode"" = '" & sInstring & "'"
        Else
            sSQL = "SELECT ""FormatCode"""
            sSQL &= " , ""AcctName"" FROM OACT WHERE ""AcctCode"" = '" & sInstring & "'"

            'sSQL = "SELECT Segment_0 + (CASE ISNULL(Segment_1,'') WHEN '' THEN '' ELSE ('-' + Segment_1) END)" + " + (CASE ISNULL(Segment_2,'') WHEN '' THEN '' ELSE ('-' + Segment_2) END)" + " + (CASE ISNULL(Segment_3,'') WHEN '' THEN '' ELSE ('-' + Segment_3) END)" + " + (CASE ISNULL(Segment_4,'') WHEN '' THEN '' ELSE ('-' + Segment_4) END)" + " + (CASE ISNULL(Segment_5,'') WHEN '' THEN '' ELSE ('-' + Segment_5) END)" + " + (CASE ISNULL(Segment_6,'') WHEN '' THEN '' ELSE ('-' + Segment_6) END)" + " + (CASE ISNULL(Segment_7,'') WHEN '' THEN '' ELSE ('-' + Segment_7) END)" + " + (CASE ISNULL(Segment_8,'') WHEN '' THEN '' ELSE ('-' + Segment_8) END)" + " + (CASE ISNULL(Segment_9,'') WHEN '' THEN '' ELSE ('-' + Segment_9) END)" + " AS [Account Code], AcctName, CurrTotal "
            'sSQL &= " FROM OACT  WHERE NOT FormatCode IS NULL AND Postable='Y' and AcctCode = '" & sInstring & "'"
        End If

        rs.DoQuery(sSQL)

        If rs.RecordCount <= 0 Then
            Dim ex As New Exception("Account not found: " + sInstring)
            ex.Source = "Clssbo.GetFormatCode"
            Throw ex
        Else
            sAcctName = rs.Fields.Item(1).Value
            If IsNothing(sAcctName) Then
                Dim ex As New Exception("Missing Account - Check Account Determination." + sInstring)
                ex.Source = "Clssbo.GetFormatCode"
                Throw ex
            End If

            Return rs.Fields.Item(0).Value
        End If



    End Function
    Public Shared Function GetEmpName(sEmpid As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        If ClsSBO.bHANA = True Then
            sSQL = "SELECT ""empID"", IFNULL(""firstName"" || ' ', '') || IFNULL(""middleName"" || ' ', '') || IFNULL(""lastName"", '') FROM OHEM WHERE ""empID"" = '" & sEmpid.Trim & "'"
        Else
            sSQL = "SELECT ""empID"", ISNULL(""firstName"" + ' ', '') + ISNULL(""middleName"" + ' ', '') + ISNULL(""lastName"", '') FROM OHEM WHERE ""empID"" = '" & sEmpid.Trim & "'"
        End If

        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(1).Value.ToString.Trim
        Else
            Return ""
        End If



    End Function
    Public Shared Sub GetAdmin(ByRef FormUID As String, ByRef BubbleEvent As Boolean, ByVal c1 As String, ByVal c2 As String)
        Dim sSQL As String
        If ClsSBO.bHANA = True Then
            sSQL = "SELECT ""empID"", IFNULL(""firstName"" || ' ', '') || IFNULL(""middleName"" || ' ', '') || IFNULL(""lastName"", '') FROM OHEM WHERE ""empID"" = '"
        Else
            sSQL = "SELECT ""empID"", ISNULL(""firstName"" + ' ', '') + ISNULL(""middleName"" + ' ', '') + ISNULL(""lastName"", '') FROM OHEM WHERE ""empID"" = '"
        End If


        GetDescription(FormUID, BubbleEvent, c1, c2, sSQL)

    End Sub

    Public Shared Function DeleteOneRow(ByVal sFormUID As String, ByVal sMatrixID As String, Optional bPrompt As Boolean = True) As Boolean
        Dim oForm As SAPbouiCOM.Form, iRow As Integer, iRet As Integer, oMatrix As SAPbouiCOM.Matrix
        Dim oMatrixItem As SAPbouiCOM.Item, sMatrix As String, sKeyItem As String, sKey As String

        oForm = ClsSBO.objApplication.Forms.Item(sFormUID)

        oMatrix = oForm.Items.Item(sMatrixID).Specific

        Try
            iRow = oMatrix.GetNextSelectedRow()
            'oMatrix.GetLineData(iRow)
        Catch
            ClsSBO.objApplication.MessageBox("No Row Selected")
            Return False
        End Try

        If iRow = -1 Then

            ClsSBO.objApplication.MessageBox("No Row Selected")
            Return False

        End If

        If bPrompt = True Then
            iRet = ClsSBO.objApplication.MessageBox("Delete Row?", 1, "Yes", "No")
            If iRet <> 1 Then
                Return False
            End If
        End If

        oMatrix.DeleteRow(iRow)
        oMatrix.FlushToDataSource()

        If oForm.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE Then

            oForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
        End If

        Return True


    End Function
    Public Shared Function ValidateDimensionCode(ByVal sPrcCode As String, iDim As Integer) As Boolean
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        ssql = "SELECT ""PrcCode"" FROM OPRC WHERE ""PrcCode"" = '" + sPrcCode + "'"
        ssql &= "  AND ""DimCode"" = " & iDim.ToString
        oRecset.DoQuery(ssql)
        If oRecset.RecordCount > 0 Then
            Return True
        Else
            Return False
        End If
    End Function
    Public Shared Function ValidateProjectCode(ByVal sPrjCode As String) As Boolean
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        ssql = "SELECT ""PrjCode"" FROM OPRJ WHERE ""PrjCode"" = '" + sPrjCode + "'"
        oRecset.DoQuery(ssql)
        If oRecset.RecordCount > 0 Then
            Return True
        Else
            Return False
        End If
    End Function
    Public Shared Function ValidateItemCode(ByVal sItemCode As String) As Boolean
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        ssql = "SELECT ""ItemCode"" FROM OITM WHERE ""ItemCode"" = '" & sItemCode & "'"
        oRecset.DoQuery(ssql)
        If oRecset.RecordCount > 0 Then
            Return True
        Else
            Return False
        End If
    End Function
    Public Shared Function ValidateCustomer(ByVal sCardCode As String) As Boolean
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sCardCode = sCardCode.Trim
        sCardCode = sCardCode.Replace("'", "''")
        ssql = "SELECT ""CardCode"", ""CardName"" FROM OCRD WHERE ""CardType"" = 'C' AND ""CardCode"" = '" + sCardCode + "'"
        oRecset.DoQuery(ssql)
        If oRecset.RecordCount > 0 Then
            Return True
        Else
            Return False
        End If

    End Function


    Public Shared Function ValidateVendor(ByVal sCardCode As String) As Boolean
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String
        sCardCode = sCardCode.Trim
        sCardCode = sCardCode.Replace("'", "''")
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        ssql = "SELECT ""CardCode"", ""CardName"" FROM OCRD WHERE ""CardType"" = 'S' AND ""CardCode"" = '" + sCardCode + "'"
        oRecset.DoQuery(ssql)
        If oRecset.RecordCount > 0 Then
            Return True
        Else
            Return False
        End If

    End Function
    Public Shared Function ValidateFormatCode(ByVal sFormatCode As String) As Boolean
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        ssql = "SELECT ""FormatCode"" FROM OACT WHERE ""FormatCode"" = '" + sFormatCode + "'"
        oRecset.DoQuery(ssql)
        If oRecset.RecordCount > 0 Then
            Return True
        Else
            Return False
        End If

    End Function
    Public Shared Function GetMeterUOM(sMeterType As String) As String
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        ssql = "SELECT ""U_MtrUOM"" FROM ""@B1FAM_FA_MTRTP"" WHERE ""Code"" = '" & sMeterType.Trim & "'"
        oRecset.DoQuery(ssql)
        If oRecset.RecordCount > 0 Then
            Return oRecset.Fields.Item(0).Value.ToString.Trim
        Else
            Return ""
        End If

    End Function
    Public Shared Function ValidateAssetMeter(ByVal sAssetID As String, sMeterType As String) As Boolean
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        ssql = "SELECT ""Code"" FROM ""@B1FAM_FA_ASMD_MTR"" WHERE ""U_AssetId"" = '" & sAssetID.Trim & "'"
        ssql &= " AND ""U_MtrTyp"" = '" & sMeterType.Trim & "'"
        oRecset.DoQuery(ssql)
        If oRecset.RecordCount > 0 Then
            Return True
        Else
            Return False
        End If

    End Function
    Public Shared Function GetLastDayOfMonth(dtIn As Date) As Date
        Dim dtEndOfMonth As Date

        dtEndOfMonth = DateAdd(DateInterval.Month, 1, dtIn)
        dtEndOfMonth = CDate(dtEndOfMonth.ToString("yyyy-MM-") & "01")
        dtEndOfMonth = DateAdd(DateInterval.Day, -1, dtEndOfMonth)

        Return dtEndOfMonth


    End Function
    Public Shared Function ValidateAsset(ByVal sAssetID As String) As Boolean
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        ssql = "SELECT ""U_AssetID"" FROM ""@B1FAM_FA_ASMD"" WHERE ""U_AssetID"" = '" & sAssetID.Trim & "'"
        oRecset.DoQuery(ssql)
        If oRecset.RecordCount > 0 Then
            Return True
        Else
            Return False
        End If

    End Function
    Public Shared Function GetAssetQty(ByVal sAssetID As String, ByRef dRetirQty As Double) As Double
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String, dQty As Double
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        ssql = "SELECT ""U_Qty"", ""U_RetirQty"" FROM ""@B1FAM_FA_ASMD"" WHERE ""U_AssetID"" = '" & sAssetID.Trim & "'"
        oRecset.DoQuery(ssql)
        If oRecset.RecordCount > 0 Then
            dQty = oRecset.Fields.Item(0).Value
            dRetirQty = oRecset.Fields.Item(1).Value
            Return dQty
        Else
            dRetirQty = 0
            Return 0
        End If

    End Function

    Public Shared Function GetAssetDescription(ByVal sAssetID As String) As String
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        ssql = "SELECT ""U_AssetDes"" FROM ""@B1FAM_FA_ASMD"" WHERE ""U_AssetID"" = '" & sAssetID.Trim & "'"
        oRecset.DoQuery(ssql)
        If oRecset.RecordCount > 0 Then
            Return oRecset.Fields.Item(0).Value.ToString
        Else
            Return ""
        End If

    End Function
    Private Shared Sub GetDescription(ByRef FormUID As String, ByRef BubbleEvent As Boolean, ByVal c1 As String, ByVal c2 As String, ByVal sSQL As String)
        Dim strNew As String, strCode As String, oRecset As SAPbobsCOM.Recordset, strSQL As String
        Dim oForm As SAPbouiCOM.Form

        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        oForm = objApplication.Forms.Item(FormUID)

        objEdit = oForm.Items.Item(c1).Specific
        strCode = objEdit.Value
        strCode = strCode.Trim
        strCode = strCode.Replace("'", "''")
        If strCode <> "" Then
            strSQL = sSQL + strCode + "'"
            oRecset.DoQuery(strSQL)
            If oRecset.RecordCount > 0 Then
                objEdit = oForm.Items.Item(c1).Specific
                objEdit.Value = oRecset.Fields.Item(0).Value
                objEdit = oForm.Items.Item(c2).Specific
                objEdit.Value = oRecset.Fields.Item(1).Value
            Else
                objEdit = oForm.Items.Item(c1).Specific
                objEdit.Value = ""
                objEdit = oForm.Items.Item(c2).Specific
                objEdit.Value = ""
                ClsSBO.objApplication.SetStatusBarMessage("Invalid Business Partner!", SAPbouiCOM.BoMessageTime.bmt_Short, True)
                'oform.Items.Item("vCode").Click(SAPbouiCOM.BoCellClickType.ct_Regular)
                BubbleEvent = False
            End If
        Else
            objEdit = oForm.Items.Item(c2).Specific
            objEdit.Value = ""

        End If

    End Sub

    Public Shared Function GetNextMatrixLineID(ByVal FormUID As String, ByVal ItemUID As String, ByVal sCol As String) As Integer
        Dim oForm As SAPbouiCOM.Form, oMatrix As SAPbouiCOM.Matrix, i As Integer, iNextLineID As Integer, iColVal As Integer
        Dim sTemp As String
        'Find the highest Line ID and add 1 to get the next unique line ID

        oForm = objApplication.Forms.Item(FormUID)
        oMatrix = oForm.Items.Item(ItemUID).Specific

        iNextLineID = 1
        If oMatrix.RowCount = 0 Then
            Return iNextLineID
        Else
            For i = 1 To oMatrix.RowCount - 1 'skip the last row - that is the one we are creating
                sTemp = oMatrix.Columns.Item(sCol).Cells.Item(i).Specific.value
                If sTemp.Trim = "" Then
                    iColVal = 0
                Else
                    iColVal = CInt(sTemp)
                End If

                If iColVal >= iNextLineID Then
                    iNextLineID = iColVal + 1
                End If
            Next

            Return iNextLineID
        End If

    End Function
    Public Shared Sub SelectOneGridRow(ByVal sFormUID As String, ByVal sGridItem As String, ByVal iRow As Integer, Optional ByVal bClick As Boolean = False)
        Dim oGrid As SAPbouiCOM.Grid, i As Integer, oCol As SAPbouiCOM.Column, oEditText As SAPbouiCOM.EditText, oCell As SAPbouiCOM.Cell
        Dim oGridItem As SAPbouiCOM.Item, oForm As SAPbouiCOM.Form, oRows As SAPbouiCOM.GridRows
        If iRow < 1 Then
            Exit Sub
        End If

        Try

            oForm = objApplication.Forms.Item(sFormUID)
            oGridItem = oForm.Items.Item(sGridItem)
            If oGridItem.Type <> SAPbouiCOM.BoFormItemTypes.it_GRID Then
                Exit Sub
            End If
            If oGridItem.Type = SAPbouiCOM.BoFormItemTypes.it_GRID Then
                oGrid = oGridItem.Specific
                oGrid.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Single
                oRows = oGrid.Rows
                oRows.SelectedRows.Clear()
                oRows.SelectedRows.Add(iRow)
                'oGrid.(iRow, True, False)
            Else
                Exit Sub
            End If


        Catch ex As Exception
            Throw ex
        End Try

    End Sub
    Public Shared Sub SelectOneRow(ByVal sFormUID As String, ByVal sMatrixItem As String, ByVal iRow As Integer, Optional ByVal bClick As Boolean = False)
        Dim oMatrix As SAPbouiCOM.Matrix, i As Integer, oCol As SAPbouiCOM.Column, oEditText As SAPbouiCOM.EditText, oCell As SAPbouiCOM.Cell
        Dim oMatrixItem As SAPbouiCOM.Item, oForm As SAPbouiCOM.Form
        If iRow < 1 Then
            Exit Sub
        End If


        Try

            oForm = objApplication.Forms.Item(sFormUID)
            oMatrixItem = oForm.Items.Item(sMatrixItem)
            If oMatrixItem.Type <> SAPbouiCOM.BoFormItemTypes.it_MATRIX Then
                Exit Sub
            End If
            If oMatrixItem.Type = SAPbouiCOM.BoFormItemTypes.it_MATRIX Then
                oMatrix = oMatrixItem.Specific
                oMatrix.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Single
                oMatrix.SelectRow(iRow, True, False)
            Else
                Exit Sub
            End If


        Catch ex As Exception
            Throw ex
        End Try

    End Sub
    Public Shared Sub NumberGridRows(ByVal sFormUID As String, ByVal sGridItem As String, ByVal sDataSource As String, ByVal sColClick As String)
        Dim oForm As SAPbouiCOM.Form
        Dim objMatrix As SAPbouiCOM.Matrix, i As Integer
        'Number the grid rows

        Try
            oForm = ClsSBO.objApplication.Forms.Item(sFormUID)
            objMatrix = oForm.Items.Item(sGridItem).Specific

            'AddOneGridRow(sFormUID, sGridItem, sDataSource, sColClick)

            For i = 1 To objMatrix.RowCount
                objMatrix.Columns.Item("V_-1").Cells.Item(i).Specific.value = i.ToString

            Next



        Catch ex As Exception
            MsgBox(ex.Message)
        End Try


    End Sub
    Public Shared Sub AddOneCFL(ByVal sFormUID As String, ByVal sObjectType As String, ByVal sCFLUID As String, ByVal sCondAlias As String, ByVal sCondVal As String, ByVal sItem As String, ByVal sAlias As String, Optional ByVal sMatrix As String = "")
        Dim i As Integer, ChooseFromList As SAPbouiCOM.ChooseFromList
        Dim CFLParams As SAPbouiCOM.ChooseFromListCreationParams
        Dim CFLConditions As SAPbouiCOM.Conditions
        Dim CFLCondition As SAPbouiCOM.Condition
        Dim oEditText As SAPbouiCOM.EditText, oMatrix As SAPbouiCOM.Matrix, oCol As SAPbouiCOM.Column
        Dim DBDataSources As SAPbouiCOM.DBDataSources, oForm As SAPbouiCOM.Form

        Try



            oForm = objApplication.Forms.Item(sFormUID)

            CFLParams = ClsSBO.objApplication.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_ChooseFromListCreationParams)
            CFLParams.ObjectType = sObjectType
            CFLParams.UniqueID = sCFLUID
            ChooseFromList = oForm.ChooseFromLists.Add(CFLParams)

            If sCondAlias <> "" Then
                CFLConditions = ClsSBO.objApplication.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_Conditions)
                CFLCondition = CFLConditions.Add()
                CFLCondition.Alias = sCondAlias
                CFLCondition.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL
                CFLCondition.CondVal = sCondVal
                ChooseFromList.SetConditions(CFLConditions)
            End If

            If sMatrix <> "" Then
                oMatrix = oForm.Items.Item(sMatrix).Specific
                oCol = oMatrix.Columns.Item(sItem)
                oCol.ChooseFromListUID = sCFLUID
                oCol.ChooseFromListAlias = sAlias

            Else
                oEditText = oForm.Items.Item(sItem).Specific
                oEditText.ChooseFromListUID = sCFLUID
                oEditText.ChooseFromListAlias = sAlias

            End If
        Catch ex As Exception
            Throw ex

        End Try


    End Sub
    Public Shared Sub ReturnChooseFromList(ByRef pVal As SAPbouiCOM.ItemEvent, ByRef oMatrix As SAPbouiCOM.Matrix, ByRef BubbleEvent As Boolean, ByVal oform As SAPbouiCOM.Form, ByVal sCol1 As String, _
                                           Optional ByVal sCol2 As String = "", Optional ByVal sItem2 As String = "", Optional ByVal sCol3 As String = "", Optional ByVal sItem3 As String = "", _
                                           Optional ByVal sCol4 As String = "", Optional ByVal sItem4 As String = "", Optional ByVal sCol5 As String = "", Optional ByVal sItem5 As String = "", _
                                           Optional ByVal sCol6 As String = "", Optional ByVal sItem6 As String = "")
        Dim oCFLEvent As SAPbouiCOM.IChooseFromListEvent, sCFL_ID As String, oDataTable As SAPbouiCOM.DataTable
        Dim sVal As String, oCFL As SAPbouiCOM.ChooseFromList, oEditText As SAPbouiCOM.EditText, o As Object, iRow As Integer
        Dim oCombo As SAPbouiCOM.ComboBox

        'Debug.WriteLine(pVal.Before_Action.ToString + " " + pVal.EventType.ToString + " " + pVal.ItemUID.ToString + " " + pVal.ColUID + " " + pVal.InnerEvent.ToString)
        ' = oform.ChooseFromLists.Item("CFLVendor")
        oCFLEvent = pVal
        sCFL_ID = oCFLEvent.ChooseFromListUID
        oCFL = oform.ChooseFromLists.Item(sCFL_ID)
        oDataTable = oCFLEvent.SelectedObjects

        Try
            o = oDataTable.GetValue(sCol1, 0)
            sVal = o.ToString
        Catch
            sVal = ""
        End Try

        iRow = pVal.Row
        'If iRow = 0 Then
        '    iRow = 1
        'End If



        oEditText = oMatrix.Columns.Item(pVal.ColUID).Cells.Item(iRow).Specific

        Try
            oEditText.Value = sVal
        Catch ex As Exception

        End Try

        If sCol2 <> "" Then
            Try
                o = oDataTable.GetValue(sCol2, 0)
                sVal = o.ToString
            Catch
                sVal = ""
            End Try
            Try
                oEditText = oMatrix.Columns.Item(sItem2).Cells.Item(pVal.Row).Specific
                Try
                    oEditText.Value = sVal
                Catch ex As Exception

                End Try
            Catch ex As Exception
                Try
                    oCombo = oMatrix.Columns.Item(sItem2).Cells.Item(pVal.Row).Specific
                    oCombo.Select(sVal, SAPbouiCOM.BoSearchKey.psk_ByValue)
                Catch ex1 As Exception

                End Try
            End Try


        End If

        If sCol3 <> "" Then
            Try
                o = oDataTable.GetValue(sCol3, 0)
                sVal = o.ToString
            Catch
                sVal = ""
            End Try
            oEditText = oMatrix.Columns.Item(sItem3).Cells.Item(pVal.Row).Specific
            Try
                oEditText.Value = sVal
            Catch ex As Exception
                oEditText.Value = sVal

            End Try
        End If

        If sCol4 <> "" Then
            Try
                o = oDataTable.GetValue(sCol4, 0)
                sVal = o.ToString
            Catch
                sVal = ""
            End Try
            oEditText = oMatrix.Columns.Item(sItem4).Cells.Item(pVal.Row).Specific
            Try
                oEditText.Value = sVal
            Catch ex As Exception

            End Try
        End If

        If sCol5 <> "" Then
            Try
                o = oDataTable.GetValue(sCol5, 0)
                sVal = o.ToString
            Catch
                sVal = ""
            End Try
            Try
                oEditText = oMatrix.Columns.Item(sItem5).Cells.Item(pVal.Row).Specific
                Try
                    oEditText.Value = sVal
                Catch ex As Exception

                End Try
            Catch ex As Exception
                Try
                    oCombo = oMatrix.Columns.Item(sItem5).Cells.Item(pVal.Row).Specific
                    oCombo.Select(sVal, SAPbouiCOM.BoSearchKey.psk_ByValue)
                Catch ex1 As Exception

                End Try
            End Try
           
        End If

        If sCol6 <> "" Then
            Try
                o = oDataTable.GetValue(sCol6, 0)
                sVal = o.ToString
            Catch
                sVal = ""
            End Try

            Try
                oEditText = oMatrix.Columns.Item(sItem6).Cells.Item(pVal.Row).Specific
                oEditText.Value = sVal
            Catch ex As Exception
                Try
                    oCombo = oMatrix.Columns.Item(sItem6).Cells.Item(pVal.Row).Specific
                    oCombo.Select(sVal, SAPbouiCOM.BoSearchKey.psk_ByValue)
                Catch ex1 As Exception

                End Try
            End Try
        End If

        'Try
        '    oEditText = oMatrix.Columns.Item(sItem2).Cells.Item(pVal.Row).Specific
        '    Try
        '        oEditText.Value = sVal
        '    Catch ex As Exception

        '    End Try
        'Catch ex As Exception
        '    Try
        '        oCombo = oMatrix.Columns.Item(sItem2).Cells.Item(pVal.Row).Specific
        '        oCombo.Select(sVal, SAPbouiCOM.BoSearchKey.psk_ByValue)
        '    Catch ex1 As Exception

        '    End Try
        'End Try



        If oform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE Then
            oform.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
        End If


    End Sub
    Public Shared Sub ReturnChooseFromList(ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean, ByVal oform As SAPbouiCOM.Form, ByVal sCol1 As String, Optional ByVal sCol2 As String = "", Optional ByVal sItem2 As String = "", Optional ByVal sCol3 As String = "", Optional ByVal sItem3 As String = "", Optional ByVal sCol4 As String = "", Optional ByVal sItem4 As String = "", Optional ByVal sCol5 As String = "", Optional ByVal sItem5 As String = "")
        Dim oCFLEvent As SAPbouiCOM.IChooseFromListEvent, sCFL_ID As String, oDataTable As SAPbouiCOM.DataTable
        Dim sVal As String, oCFL As SAPbouiCOM.ChooseFromList, oEditText As SAPbouiCOM.EditText, o As Object
        Dim oItem As SAPbouiCOM.Item, sID As String, sFormatCode As String

        oCFLEvent = pVal
        sCFL_ID = oCFLEvent.ChooseFromListUID

        oCFL = oform.ChooseFromLists.Item(sCFL_ID)
        oDataTable = oCFLEvent.SelectedObjects

        sID = oform.TypeEx

        'If sCol1 = "FormatCode" And ClsSBO.bSegmentedAcct = True And sID = "B1FAM_FA_AssetMaster" Then
        '    'special handling for segmented accounts
        '    o = oDataTable.GetValue(sCol3, 0)
        '    sVal = o.ToString
        '    sFormatCode = ClsSBO.GetFormatCode(sVal)
        '    sVal = sFormatCode

        'Else

        Try
            o = oDataTable.GetValue(sCol1, 0)
            sVal = o.ToString
        Catch
            sVal = ""
        End Try
        If sVal = "" Then
            Exit Sub
        End If


        'End If

        oEditText = oform.Items.Item(pVal.ItemUID).Specific


        Try
            oEditText.Value = sVal
        Catch ex As Exception
            Dim sTemp = ex.Message
            'If sID = "B1FAM_FA_AssetMaster" Then
            '    Try
            '        oEditText.Value = sVal
            '    Catch ex1 As Exception
            '        Throw ex1
            '    End Try
            'End If
            'Throw ex
        End Try

        If sCol2 <> "" Then
            Try
                o = oDataTable.GetValue(sCol2, 0)
                sVal = o.ToString
            Catch
                sVal = ""
            End Try
            oEditText = oform.Items.Item(sItem2).Specific
            Try
                oEditText.Value = sVal
            Catch ex As Exception
                'Throw ex
            End Try
        End If

        If sCol3 <> "" Then
            Try
                o = oDataTable.GetValue(sCol3, 0)
                sVal = o.ToString
            Catch
                sVal = ""
            End Try
            oEditText = oform.Items.Item(sItem3).Specific
            Try
                oEditText.Value = sVal
            Catch ex As Exception
                'Throw ex
            End Try
        End If



        If sCol4 <> "" Then
            Try
                o = oDataTable.GetValue(sCol4, 0)
                sVal = o.ToString
            Catch
                sVal = ""
            End Try
            oEditText = oform.Items.Item(sItem4).Specific
            Try
                oEditText.Value = sVal
            Catch ex As Exception
                'Throw ex
            End Try
        End If

        If sCol5 <> "" Then
            Try
                o = oDataTable.GetValue(sCol5, 0)
                sVal = o.ToString
            Catch
                sVal = ""
            End Try
            oEditText = oform.Items.Item(sItem5).Specific
            Try
                oEditText.Value = sVal
            Catch ex As Exception
                'Throw ex
            End Try
        End If

        If oform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE And oform.TypeEx <> "B1FAM_FA_Ledger" Then
            oform.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
        End If


    End Sub
    Public Shared Function GetBPLName(iBPLId As Integer, ByRef sBranch As String) As Boolean
        Dim sSQL As String, rs As SAPbobsCOM.Recordset

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "Select  ""BPLName"" from OBPL where ""BPLId"" = '" & iBPLId.ToString & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount < 1 Then
            sBranch = ""
            Return False
        Else
            Try
                sBranch = rs.Fields.Item(0).Value.ToString.Trim
            Catch ex As Exception
                sBranch = ""
                Return False
            End Try
            Return True
        End If

    End Function
    Public Shared Function GetBPLId(sBranch As String, ByRef iBPLId As Integer) As Boolean
        Dim sSQL As String, rs As SAPbobsCOM.Recordset

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "Select ""BPLId"" from OBPL where ""BPLName"" = '" & sBranch.Trim & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount < 1 Then
            iBPLId = 0
            Return False
        Else
            Try
                iBPLId = rs.Fields.Item(0).Value
            Catch ex As Exception
                iBPLId = 0
                Return False
            End Try
            Return True
        End If

    End Function
    Public Shared Function GetBranchCode(sAssetId As String) As Integer
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, iBPLId As Integer

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "SELECT ""U_BPLId"" FROM ""@B1FAM_FA_ASMD"" WHERE ""U_AssetID"" = '" & sAssetId & "'"
        rs.DoQuery(sSQL)
        Try
            iBPLId = rs.Fields.Item(0).Value
        Catch ex As Exception
            iBPLId = 0
        End Try

        Return iBPLId
    End Function
    Public Shared Function GetAssetBySerial(sItemCode As String, sIntrSerial As String, sSuppSerial As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sAssetID As String

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = " SELECT ""U_AssetId"" FROM ""@B1FAM_FA_ASMD"" "
        sSQL &= " WHERE ""U_ItemCode"" = '" & sItemCode.Trim & "'"
        sSQL &= " AND (""U_SerNum"" = '" & sIntrSerial & "'"
        sSQL &= " OR ""U_MnSerNum"" = '" & sSuppSerial & "')"
        sSQL &= " AND  ""U_Status"" = 'A'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(0).Value.ToString.Trim
        Else
            Return ""
        End If

    End Function
    Public Shared Function GetBranchWarehouse(iBLPId As Integer) As String
        Dim sSQL, sUser As String, oForm As SAPbouiCOM.Form, oCombo As SAPbouiCOM.ComboBox, sBranch, s As String
        Dim rs As SAPbobsCOM.Recordset

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "Select ""DflWhs"" from ""OBPL""  Where ""BPLId"" = " & iBLPId.ToString
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(0).Value.ToString.Trim
        Else
            Return ""
        End If

    End Function
    Public Shared Sub PopulateBranchCombo(ByVal sFormUID As String, Optional sCombo As String = "cmbBranch", Optional sLabel As String = "lblBranch", Optional ByVal sMatrix As String = "")
        Dim sSQL, sUser As String, oForm As SAPbouiCOM.Form, oCombo As SAPbouiCOM.ComboBox, sBranch, s As String

        oForm = ClsSBO.objApplication.Forms.Item(sFormUID)

        If ClsSBO.bBranchHandling = False Then
            oForm.Items.Item(sCombo).Visible = False
            oForm.Items.Item(sLabel).Visible = False
        Else
            oForm.Items.Item(sCombo).Visible = True
            oForm.Items.Item(sLabel).Visible = True
            sUser = ClsSBO.oCompany.UserName.Trim

            sSQL = "Select t1.""BPLId"", t1.""BPLName"" from ""USR6"" t0 "
            sSQL &= " inner join OBPL t1 on t1.""BPLId"" = t0.""BPLId""  and t1.""Disabled"" = 'N'"
            sSQL &= " where ""UserCode"" = '" & sUser & "'"

            PopulateComboBox(sFormUID, sCombo, sSQL, sMatrix)
        End If


    End Sub

    Public Shared Sub SetBranchDefault(oForm As SAPbouiCOM.Form, Optional iBBLId As Integer = 0)
        Dim oCombo As SAPbouiCOM.ComboBox, sBranch, s As String

        oCombo = oForm.Items.Item("cmbBranch").Specific
        If iBBLId = 0 Then
            sBranch = ClsSBO.GetUserBranchID()
            
        Else
            sBranch = iBBLId.ToString
        End If


        Try
            oCombo.Select(sBranch, SAPbouiCOM.BoSearchKey.psk_ByValue)
        Catch ex As Exception
            s = ex.Message
        End Try

    End Sub
    Public Shared Sub UpdateDefaultBranch(oForm As SAPbouiCOM.Form)
        Dim oCombo As SAPbouiCOM.ComboBox, sBranch, s As String, sNewBranch As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sBranch = ClsSBO.GetUserBranchID()

        oCombo = oForm.Items.Item("cmbBranch").Specific
        Try
            sNewBranch = oCombo.Selected.Value
        Catch ex As Exception
            sNewBranch = ""
        End Try

        If sNewBranch.Trim <> "" And sNewBranch.Trim <> sBranch.Trim Then

            sSQL = "Update OUSR  Set ""U_FA_Branch"" = '" & sNewBranch.Trim & "'"
            sSQL &= "  Where ""USERID"" = " & ClsSBO.oCompany.UserSignature.ToString
            rs.DoQuery(sSQL)

        End If



    End Sub


    Public Shared Function GetUserBranchID() As String
        Dim S As String

        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sAssetID As String

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "Select ""U_FA_Branch"" from OUSR  Where ""USERID"" = " & ClsSBO.oCompany.UserSignature

        rs.DoQuery(sSQL)

        If rs.RecordCount > 0 Then
            S = rs.Fields.Item(0).Value
        Else
            S = ""
        End If

        If S Is Nothing Then
            S = ""
        End If

        Return S

    End Function
    Public Shared Function CheckBranchHandling(oForm As SAPbouiCOM.Form, sTable As String) As Boolean
        Dim sMSG As String, oDBDS As SAPbouiCOM.DBDataSource
        Dim sBranch As String

        If ClsSBO.bBranchHandling = False Then
            Return True
        Else
            oDBDS = oForm.DataSources.DBDataSources.Item(sTable)
            sBranch = oDBDS.GetValue("U_BPLId", 0)
            If sBranch.Trim = "" Or sBranch.Trim = "0" Then
                sMSG = "Please Enter Branch!"
                ClsSBO.objApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                Return False
            Else
                Return True
            End If

        End If

    End Function
    Public Shared Sub PopulateComboBox(ByVal sFormUID As String, ByVal sCombo As String, ByVal sSQL As String, Optional ByVal sMatrix As String = "", Optional bAddBlank As Boolean = False)
        Dim rs As SAPbobsCOM.Recordset, oCombo As SAPbouiCOM.ComboBox, oForm As SAPbouiCOM.Form
        Dim oMatrix As SAPbouiCOM.Matrix, oVV As SAPbouiCOM.ValidValues, oCol As SAPbouiCOM.Column, v1 As String, v2 As String

        oForm = ClsSBO.objApplication.Forms.Item(sFormUID)


        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = sSQL
        rs.DoQuery(sSQL)

        If sMatrix = "" Then
            oCombo = oForm.Items.Item(sCombo).Specific
            If bAddBlank = True Then
                oCombo.ValidValues.Add("", "")
            End If
            Do While Not rs.EoF
                v1 = rs.Fields.Item(0).Value
                v2 = rs.Fields.Item(1).Value
                Try
                    oCombo.ValidValues.Add(v1, v2)
                Catch ex As Exception
                End Try

                rs.MoveNext()
            Loop
        Else
            oMatrix = oForm.Items.Item(sMatrix).Specific
            oCol = oMatrix.Columns.Item(sCombo)
            oVV = oCol.ValidValues
            If bAddBlank = True Then
                oVV.Add("", "")
            End If
            Do While Not rs.EoF
                oVV.Add(rs.Fields.Item(0).Value, rs.Fields.Item(1).Value)
                rs.MoveNext()
            Loop

        End If


    End Sub
    Public Shared Sub AddOneGridRow(ByVal sFormUID As String, ByVal sGridItem As String, ByVal sDataSource As String, ByVal sColClick As String)

        Dim oDBDSource As SAPbouiCOM.DBDataSource, oForm As SAPbouiCOM.Form
        Dim objMatrix As SAPbouiCOM.Matrix

        Try
            oForm = ClsSBO.objApplication.Forms.Item(sFormUID)
            oDBDSource = oForm.DataSources.DBDataSources.Item(sDataSource)
            objMatrix = oForm.Items.Item(sGridItem).Specific

            oDBDSource.Clear()
            objMatrix.AddRow()
            objMatrix.Columns.Item("V_-1").Cells.Item(objMatrix.RowCount).Specific.value = objMatrix.RowCount.ToString
            objMatrix.Columns.Item(sColClick).Cells.Item(objMatrix.RowCount).Click(SAPbouiCOM.BoCellClickType.ct_Regular)

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try

    End Sub
    Public Shared Sub CreateActivity(ByRef sFormUID As String)
        Dim oMenuItem As SAPbouiCOM.MenuItem, oForm As SAPbouiCOM.Form

        oMenuItem = objApplication.Menus.Item("2563")

        oMenuItem.Activate()


        oForm = objApplication.Forms.ActiveForm
        sFormUID = oForm.UniqueID

    End Sub


    Public Shared Sub CreateServiceCall(ByRef sFormUID As String)
        Dim oMenuItem As SAPbouiCOM.MenuItem, oForm As SAPbouiCOM.Form

        oMenuItem = objApplication.Menus.Item("3587")

        oMenuItem.Activate()


        oForm = objApplication.Forms.ActiveForm
        sFormUID = oForm.UniqueID

    End Sub
    Public Shared Sub CreateMktDoc(ByRef sFormUID As String, sSAPType As String)
        Dim oMenuItem As SAPbouiCOM.MenuItem, oForm As SAPbouiCOM.Form
        Dim sMenu As String

        Select Case sSAPType.Trim

            Case "13"

                sMenu = "2053"

            Case "15"

                sMenu = "2051"

            Case "17"

                sMenu = "2050"

        End Select

        oMenuItem = objApplication.Menus.Item(sMenu)

        oMenuItem.Activate()


        oForm = objApplication.Forms.ActiveForm
        sFormUID = oForm.UniqueID

    End Sub

    Public Shared Sub CreatePO(ByRef sFormUID As String)
        Dim oMenuItem As SAPbouiCOM.MenuItem, oForm As SAPbouiCOM.Form



        oMenuItem = objApplication.Menus.Item("2305")

        oMenuItem.Activate()


        oForm = objApplication.Forms.ActiveForm
        sFormUID = oForm.UniqueID

    End Sub
    Public Shared Sub CreateTranReq(ByRef sFormUID As String)
        Dim oMenuItem As SAPbouiCOM.MenuItem, oForm As SAPbouiCOM.Form

        oMenuItem = objApplication.Menus.Item("3088")

        oMenuItem.Activate()


        oForm = objApplication.Forms.ActiveForm
        sFormUID = oForm.UniqueID
    End Sub
    Public Shared Sub CreatePR(ByRef sFormUID As String)
        Dim oMenuItem As SAPbouiCOM.MenuItem, oForm As SAPbouiCOM.Form



        oMenuItem = objApplication.Menus.Item("39724")

        oMenuItem.Activate()


        oForm = objApplication.Forms.ActiveForm
        sFormUID = oForm.UniqueID

    End Sub
    Public Shared Function TabRest(oForm As SAPbouiCOM.Form)
        Try
            oForm.Items.Item("TabRest").Enabled = True
            oForm.Items.Item("TabRest").Click()
        Catch
        End Try
    End Function
    Public Shared Function GetUserLicProperty(sProperty As String) As Object
        Dim oDBDS As SAPbouiCOM.DBDataSource, rs As SAPbobsCOM.Recordset, sSQL As String
        Dim oGeneralServiceData_DD_Data As SAPbobsCOM.GeneralDataCollection, sUserCode, sUserName As String, o As Object
        Dim oGeneralService As SAPbobsCOM.GeneralService, oGeneralServiceData As SAPbobsCOM.GeneralData


        Try
            sUserName = ClsSBO.oCompany.UserName
            sUserCode = ClsSBO.oCompany.UserSignature

            ClsSBO.GETUDOData("B1FAM_FA_UDO_45", "Code", sUserName, oGeneralServiceData, oGeneralService)

            If oGeneralServiceData Is Nothing Then
                o = ""
            Else
                o = oGeneralServiceData.GetProperty(sProperty)
            End If



            Return o

        Catch ex As Exception
            Dim ex1 As New Exception("GetUserLicProperty " & ex.Message)
            Throw ex1

        End Try

    End Function
    Public Shared Function GETUDOData(sUDO As String, sKeyField As String, sKey As String, ByRef oGeneralData As SAPbobsCOM.GeneralData, ByRef oGeneralService As SAPbobsCOM.GeneralService) As Boolean

        Dim oGeneralParams As SAPbobsCOM.GeneralDataParams
        Dim s, sName, sValue, sSQL As String, rs As SAPbobsCOM.Recordset
        Dim sCmp As SAPbobsCOM.CompanyService

        Try

            If Left(sKeyField, 2) = "U_" Then
                rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
                sSQL = "select ""Code"" from ""@B1FAM_FA_USERLIC"" where """ & sKeyField
                sSQL &= """ = '" & sKey & "'"
                rs.DoQuery(sSQL)
                If rs.RecordCount < 1 Then
                    oGeneralData = Nothing
                    'Dim ex As New Exception("Not found. UDO: " & sUDO & "Field: " & sKeyField & " Key: " & sKey)
                    'Throw ex.
                    Exit Function
                End If
                sName = "Code"
                sValue = rs.Fields.Item(0).Value
            Else
                sName = sKeyField
                sValue = sKey
            End If

            'Get a handle to the UDO
            sCmp = ClsSBO.oCompany.GetCompanyService


            oGeneralService = sCmp.GetGeneralService(sUDO)


            'Get UDO record
            oGeneralParams = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams)
            oGeneralParams.SetProperty(sName, sValue)
            'oGeneralParams.SetProperty("Code", "100000")

            Try
                oGeneralData = oGeneralService.GetByParams(oGeneralParams)
            Catch ex As Exception
                oGeneralService = sCmp.GetGeneralService(sUDO)
                oGeneralData = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData)
                Return False
            End Try

            Return True
        Catch ex As Exception
            s = ex.Message
            Dim ex1 As New Exception("GETUDOData - " & ex.Message)
            Throw ex1
        End Try


    End Function
    Public Shared Sub AttachmentDoubleClick(ByVal oForm As SAPbouiCOM.Form, ByVal pval As SAPbouiCOM.ItemEvent, ByVal sCol As String, ByVal sCol2 As String)
        Dim oMatrix As SAPbouiCOM.Matrix, sCurrentPath As String, bOK As Boolean


        oMatrix = oForm.Items.Item(pval.ItemUID).Specific
        sCurrentPath = oMatrix.Columns.Item(sCol).Cells.Item(pval.Row).Specific.value

        If ClsSBO.ClientType = ClsSBO.DESKTOP Then 'SAPbouiCOM.BoClientType.ct_Desktop


            If pval.Modifiers = SAPbouiCOM.BoModifiersEnum.mt_CTRL Then
                ClsSBO.OpenBrowser(oForm, pval, pval.Row, sCol, sCol2)
            ElseIf pval.Modifiers = SAPbouiCOM.BoModifiersEnum.mt_ALT Then
                oMatrix.Columns.Item(sCol).Cells.Item(pval.Row).Specific.value = ""
                ClsSBO.OpenBrowser(oForm, pval, pval.Row, sCol, sCol2)
            Else
                If sCurrentPath.Trim = "" Then
                    ClsSBO.OpenBrowser(oForm, pval, pval.Row, sCol, sCol2)
                Else
                    ClsSBO.OpenFile(sCurrentPath)
                End If

            End If
        Else

            Try
                bOK = ClsSBO.objApplication.SendFileToBrowser(sCurrentPath)
            Catch ex As Exception
                Dim ex1 As New Exception("AttachmentDoubleClick: " & ex.Message)
                Throw ex1
            End Try


        End If




    End Sub
    Public Shared Sub OpenBrowser(ByVal oForm As SAPbouiCOM.Form, ByVal sItem As String)
        Dim sPath, s As String

        Dim sCurrentPath As String, oDialog As clsFileDialog, sStr As String, aStr As String()
        Dim oEdit As SAPbouiCOM.EditText
        oEdit = oForm.Items.Item(sItem).Specific
        sCurrentPath = oEdit.String


        If ClsSBO.ClientType = ClsSBO.DESKTOP Then 'Desktop

            oDialog = New clsFileDialog("Excel files (*.xls)|*.xls|Excel Files (*.xlsx)|*.xlsx|Tab Delimited (*.txt)|*.txt", sCurrentPath, sCurrentPath)
            oDialog.ShowFolderBrowser()
            Try
                If oDialog.OpenFileName.Length > 0 Then
                    'aStr = oDialog.OpenFileName.Split("\")
                    'sStr = aStr(aStr.Length - 1)
                    Dim sMsg As String
                    'ClsSBO.objApplication.MessageBox("")
                    'oMatrix.Columns.Item("V_1").Cells.Item(iRow).Specific.value = sStr
                    oEdit.Value = oDialog.OpenFileName
                End If
            Catch ex As Exception
                s = ex.Message & " " & ex.StackTrace
                Debug.Write(s)
                ClsSBO.objApplication.SetStatusBarMessage(s, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            End Try
        Else 'Browser

            Try
                sPath = ClsSBO.objApplication.GetFileFromBrowser()
                oEdit.Value = sPath


            Catch ex As Exception
                s = ex.Message & " " & ex.StackTrace
                Debug.Write(s)
                ClsSBO.objApplication.SetStatusBarMessage(s, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            End Try


        End If




    End Sub
    Public Shared Sub AddOneAttachmentRow(ByVal oForm As SAPbouiCOM.Form, ByVal pval As SAPbouiCOM.ItemEvent, Optional sNewFilePath As String = "")
        Dim oMatrix As SAPbouiCOM.Matrix, i As Integer, oDBDS As SAPbouiCOM.DBDataSource

        oMatrix = oForm.Items.Item("mAttach").Specific
        'oForm.DataSources.DBDataSources.Item("@B1FAM_FA_LMAT").Clear()
        'i = oMatrix.RowCount
        'If i = 1 Then
        '    oDBDS = oForm.DataSources.DBDataSources.Item("@B1FAM_FA_LMAT")
        '    oDBDS.RemoveRecord(0)
        '    oMatrix.LoadFromDataSource()
        'End If
        oMatrix.AddRow(1)
        oMatrix.Columns.Item("V_-1").Cells.Item(oMatrix.RowCount).Specific.value = ""
        oMatrix.Columns.Item("V_4").Cells.Item(oMatrix.RowCount).Specific.value = ClsSBO.GetNextMatrixLineID(oForm.UniqueID, "mAttach", "V_4")
        oMatrix.Columns.Item("V_2").Cells.Item(oMatrix.RowCount).Specific.value = ""
        oMatrix.Columns.Item("V_1").Cells.Item(oMatrix.RowCount).Specific.value = ""
        oMatrix.Columns.Item("V_0").Cells.Item(oMatrix.RowCount).Specific.value = ""
        ClsSBO.SelectOneRow(oForm.UniqueID, "mAttach", oMatrix.RowCount)

        If sNewFilePath = "" Then
            ClsSBO.OpenBrowser(oForm, pval, oMatrix.RowCount, "V_2", "V_0")
        Else
            oMatrix.Columns.Item("V_2").Cells.Item(oMatrix.RowCount).Specific.value = sNewFilePath
            oMatrix.Columns.Item("V_0").Cells.Item(oMatrix.RowCount).Specific.value = Now.ToString("yyyyMMdd")
        End If

        If oForm.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE Then
            oForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
        End If



    End Sub
    Public Shared Sub DeleteFirstAssetRow(ByVal oForm As SAPbouiCOM.Form, ByVal sTable As String)
        Dim oMatrix As SAPbouiCOM.Matrix, i As Integer, oDBDS As SAPbouiCOM.DBDataSource, sVal, sVal2 As String

        oMatrix = oForm.Items.Item("mAssets").Specific


        oDBDS = oForm.DataSources.DBDataSources.Item(sTable)

        If oDBDS.Size = 1 Then
            sVal = oDBDS.GetValue("U_AssetID", 0)
            sVal2 = oDBDS.GetValue("U_ItemCode", 0)
            If sVal.Trim = "" And sVal2.Trim = "" Then
                oDBDS.Clear()
                oMatrix.LoadFromDataSource()

            End If
        End If


    End Sub
    Public Shared Sub DeleteFirstRow(ByVal oForm As SAPbouiCOM.Form, ByVal sTable As String, Optional sMatrix As String = "mAttach", Optional sField As String = "U_FPath")
        Dim oMatrix As SAPbouiCOM.Matrix, i As Integer, oDBDS As SAPbouiCOM.DBDataSource, sVal As String



        oMatrix = oForm.Items.Item(sMatrix).Specific
        'oMatrix.FlushToDataSource()

        oDBDS = oForm.DataSources.DBDataSources.Item(sTable)


        If oDBDS.Size = 1 Then
            sVal = oDBDS.GetValue(sField, 0)
            If sVal.Trim = "" Then
                oDBDS.Clear()
                oMatrix.LoadFromDataSource()

            End If
        End If


    End Sub
    Public Shared Function GetColumnIndex(oMatrix As SAPbouiCOM.Matrix, sColUID As String) As Long
        Dim i As Integer, oCol As SAPbouiCOM.Column

        For i = 0 To oMatrix.Columns.Count - 1

            oCol = oMatrix.Columns.Item(i)
            If oCol.UniqueID = sColUID.Trim Then
                Return i
            End If
        Next

        Return -1
    End Function

    Public Shared Sub OpenBrowser(ByVal oForm As SAPbouiCOM.Form, ByVal pval As SAPbouiCOM.ItemEvent, ByVal iRow As Integer, ByVal sCol As String, ByVal sCol2 As String)

        Dim oMatrix As SAPbouiCOM.Matrix, sCurrentPath As String, oDialog As clsFileDialog, sStr As String, aStr As String(), sPath As String

        oMatrix = oForm.Items.Item("mAttach").Specific
        sCurrentPath = oMatrix.Columns.Item(sCol).Cells.Item(iRow).Specific.value

        If ClsSBO.ClientType = ClsSBO.DESKTOP Then 'Desktop
            oDialog = New clsFileDialog("All files (*.*)|*.*", "", sCurrentPath)
            oDialog.ShowFolderBrowser()
            Try
                If oDialog.OpenFileName.Length > 0 Then
                    'aStr = oDialog.OpenFileName.Split("\")
                    'sStr = aStr(aStr.Length - 1)
                    Dim sMsg As String
                    'ClsSBO.objApplication.MessageBox("")
                    'oMatrix.Columns.Item("V_1").Cells.Item(iRow).Specific.value = sStr

                    oMatrix.Columns.Item(sCol).Cells.Item(iRow).Specific.value = oDialog.OpenFileName
                    Try
                        oMatrix.Columns.Item(sCol2).Cells.Item(iRow).Specific.value = Now.ToString("yyyyMMdd")
                    Catch
                    End Try
                End If
            Catch ex As Exception
                Debug.Write(ex.Message)
                'ClsSBO.objApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            End Try


        Else 'Browser

            Try
                sPath = ClsSBO.objApplication.GetFileFromBrowser()

                oMatrix.Columns.Item(sCol).Cells.Item(iRow).Specific.value = sPath
                Try
                    oMatrix.Columns.Item(sCol2).Cells.Item(iRow).Specific.value = Now.ToString("yyyyMMdd")
                Catch
                End Try


            Catch ex As Exception
                Debug.Write(ex.Message)
                ClsSBO.objApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            End Try



        End If




    End Sub
    Public Shared Function OpenFile(ByVal FileName As String) As Boolean
        'IntPtr ptr = GetForegroundWindow();
        'WindowWrapper oWindow = new WindowWrapper(ptr);
        If FileName.ToUpper().StartsWith("WWW") OrElse FileName.ToUpper().StartsWith("HTTP") Then
            Try
                System.Diagnostics.Process.Start("IExplore.exe", FileName)
                Return (True)
            Catch ex As Exception

                ClsSBO.objApplication.MessageBox("Please check the URL")
            End Try
        End If

        Dim oProcess As New System.Diagnostics.Process()
        Try
            'oProcess.ProcessorAffinity(oWindow);
            oProcess.StartInfo.FileName = FileName
            oProcess.StartInfo.WindowStyle = System.Diagnostics.ProcessWindowStyle.Normal
            oProcess.Start()
            Return (True)
        Catch e As System.ComponentModel.Win32Exception
            If e.NativeErrorCode = 2 Then
                ClsSBO.objApplication.MessageBox("Check the file path.")
                Return (False)

            ElseIf e.NativeErrorCode = 5 Then
                ClsSBO.objApplication.MessageBox("You do not have permission to access this file.")
                Return (False)
            Else
                oProcess.StartInfo.UseShellExecute = True
                Try
                    oProcess.Start()
                    Return (True)
                Catch ex As Exception
                    ClsSBO.objApplication.MessageBox(ex.Message)
                    'SAPMessages.SAPErrorMessageBox(lGlobals, ex)
                    'Try
                    '    System.Diagnostics.Process.Start(FileName)
                    '    Return (True)
                    'Catch ex3 As Exception
                    '    SAPMessages.SAPErrorMessageBox(lGlobals, ex3)
                    '    Try
                    '        System.Diagnostics.Process.Start("IExplore.exe", FileName)
                    '        Return (True)
                    '    Catch ex4 As Exception
                    '        SAPMessages.SAPErrorMessageBox(lGlobals, ex4)
                    '        SAPMessages.SAPMessageBox(lGlobals, ex4.Message)
                    '        Return (False)
                    '    End Try
                    'End Try
                End Try
            End If
        End Try
    End Function
    Public Shared Function GetFormUIDByTypeExAndCount(ByVal sTypeEx As String, ByVal iTypeCount As Integer) As String
        Dim oForm As SAPbouiCOM.Form, sFormUID As String
        Dim iInt As Integer


        sFormUID = ""
        For iInt = 0 To ClsSBO.objApplication.Forms.Count - 1
            oForm = ClsSBO.objApplication.Forms.Item(iInt)
            'Debug.WriteLine(CStr(oForm3.TypeEx) + " " + CStr(oForm3.TypeCount) + " " + CStr(oForm3.UniqueID))
            If oForm.TypeEx = sTypeEx And oForm.TypeCount = iTypeCount Then

                sFormUID = oForm.UniqueID
                Exit For
            End If
        Next

        Return sFormUID
    End Function
    Public Shared Function DisplayListName(oForm As SAPbouiCOM.Form, sDataSource As String)
        Dim oDBDS As SAPbouiCOM.DBDataSource, rs As SAPbobsCOM.Recordset, sSQL As String, sDocnum, sListName As String

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        oDBDS = oForm.DataSources.DBDataSources.Item(sDataSource)


        sDocnum = oDBDS.GetValue("U_AsLstDoc", 0)
        If sDocnum.Trim = "" Then
            sListName = ""
        Else
            If ClsSBO.bHANA = True Then
                sSQL = "SELECT IFNULL(""U_LstName"", '') FROM ""@B1FAM_FA_ASLST_MD"" WHERE ""DocNum"" = '" & sDocnum & "'"
            Else
                sSQL = "SELECT ISNULL(""U_LstName"", '') FROM ""@B1FAM_FA_ASLST_MD"" WHERE ""DocNum"" = '" & sDocnum & "'"
            End If

            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sListName = rs.Fields.Item(0).Value
            Else
                sListName = ""
            End If
        End If


        oDBDS.SetValue("U_AsLstNam", 0, sListName)


    End Function
    Public Shared Function GetUserQuery(ByVal sQname As String, Optional ByVal sQtype As String = "") As String
        Dim oUQ As SAPbobsCOM.UserQueries, iRet As Integer, lQueryId As Long, sSQL, sQuery As String
        Dim rs As SAPbobsCOM.Recordset, sQCId As String

        oUQ = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserQueries)

        rs = ClsSBO.oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        If sQtype = "" Then
            sQCId = ClsSBO.iQCId.ToString
        ElseIf sQtype = "ARLeaseBill" Then
            sQCId = ClsSBO.iQCIdARLeaseBill
        ElseIf sQtype = "GenMaintWO" Then
            sQCId = ClsSBO.iQCIdGenMaintWO
        ElseIf sQtype = "ARRenew" Then
            sQCId = ClsSBO.iQCidARRenew
        Else
            ClsSBO.objApplication.SetStatusBarMessage("Query not found: " & sQname, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            'Dim ex As New Exception("Query not found: " & sQname)
            'Throw ex
        End If

        sSQL = "SELECT ""QString"" FROM OUQR WHERE ""QName"" = '" + sQname + "'  AND ""QCategory"" = " + sQCId
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sQuery = rs.Fields.Item(0).Value
            Return sQuery
        Else

            ClsSBO.objApplication.SetStatusBarMessage("Query not found: " & sQname, SAPbouiCOM.BoMessageTime.bmt_Short, True)


            'Dim ex As New Exception("Query not found: " & sQname)
            'Throw ex
        End If



    End Function

    Private Shared Sub objApplication_PrintEvent(ByRef eventInfo As SAPbouiCOM.PrintEventInfo, ByRef BubbleEvent As Boolean) Handles objApplication.PrintEvent

    End Sub
End Class
