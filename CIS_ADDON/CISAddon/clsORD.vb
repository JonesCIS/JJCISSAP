Option Strict Off
Option Explicit On
Imports System.IO
Imports System.Management
Imports SAPbouiCOM.BoEventTypes
Imports SAPbouiCOM.BoFormItemTypes
Imports SAPbouiCOM.BoDataType
Imports SAPbouiCOM.BoFormMode
Imports SAPbobsCOM.BoObjectTypes
Imports SAPbobsCOM.BoUTBTableType
Imports SAPbobsCOM.BoFieldTypes
Imports SAPbobsCOM.BoFldSubTypes
Imports SAPbouiCOM.BoAutoFormMode
Imports SAPbobsCOM.BoDocumentTypes
Imports System.Xml
Imports System.Security.Cryptography
Imports System.Data.OleDb
Imports System.Diagnostics
Imports System.Text
Imports System.Threading
Imports System.Web
Imports Jayrock
Imports Jayrock.Json
Imports CISDLL2
Public Class clsORD
    Public WithEvents oApplication As SAPbouiCOM.Application
    Public oCompany As New SAPbobsCOM.Company
    Public bHandleBins As Boolean
    Public OpenFileName As String
    Private sServerPath As String
    Private sBrowser As String
    Private sDBConnectionStr As String
    Private sConfiguratorString As String
    Private iLastRow As Integer
    Private sCISConnectStr As String
    'Private oDB_WebServ As CISAddon.com.decisiondesign.cisb1uat_dbserv.Db_Webserv
    Private CISKey, CISUser, CISPwd, CISUrl, CISAPIUrl As String
    Private bCISWebServ As Boolean
    Private CISUserEncrypted, CISPwdEncrypted As String
    Private sExtKey As String
    Private sStr As String
    'Private WebResponse As CISAddon.com.decisiondesign.cisb1uat_dbserv.clsConnectResponse
    'Private oCIS_API As CISAddon.com.decisiondesign.cisb1uat_qb.CIS_API
    Private sStdBOM As String
    Public sItemGroup As String
    Public sBomWhse, sValue As String
    Public sPriceLst As String
    Public bPriceLst As Boolean
    Public bPriceAlt As Boolean
    Private bSalesOrder, bQuote, bInvoice As Boolean
    Private bShipToCreate As Boolean
    Private bBomDebug As Boolean
    Private bBomAnsDesc As Boolean
    Private bProdWO As Boolean
    Private bBOMConf As Boolean
    Private bIntegration As Boolean
    Private sIntegration, sTname As String
    Private sBomType As String
    Public ManageSerial As SAPbobsCOM.BoYesNoEnum
    Public ManageBatch As SAPbobsCOM.BoYesNoEnum
    Public sPlanningSystem As String
    Public sBOMPriceList As String
    Public sBOMCostList As String
    Public sBtnConfig As String
    Public sBtnGetConfig As String
    Public sBtnConCp As String
    Public sBtnGetCp As String
    Public bIncludeQuestion As Boolean
    Public bAltPrLst As Boolean
    Public sAltPrLst As String
    Public bSlsRepCk As Boolean
    Public bCISSynCn As Boolean
    Public bInclAnQu As Boolean
    Public sAnswerSeparator As String
    Public sQASeparator As String
    Public bVndSmtPt As Boolean
    Public bVndMkBuy As Boolean
    Public sVndSmtPt As String
    Public bCISGetQt As Boolean
    Public sCISGetQt As String
    Public bCISGetAt As Boolean
    Public sCISGetAt As String
    Public sCompanyCustomized As String
    Public sCustomDet As String
    Private oCIS_API As CIS_API.CIS_API5
    Private objCarton As clsCarton
    Private objSmartPart As clsSmartPart
    Private objFileImport As clsFileImport
    Private objFileDialog As clsFileDialog
    Private objPrintConf As clsPrintConf
    Public Shared oOrd As clsORD
    Public bResources As Boolean
    Public bLinkBP As Boolean
    Public sLinkBP As String
    Public sDollarCurrency As String
    Public bBOMSlsPr As Boolean
    Public bTreePricOn As Boolean
    Private Const Category_Resource = "B1_Resources"
    Private Const Category_Stage = "B1_Stages"
    Public Const B1EXPAND = "@B1EXPAND"
    Public bHANA As Boolean
    Private bLeads As Boolean
    Public sVersion As String
    Public objLicense As clsLicense
    Private oCISDLL2 As clsCISDLL2
    Private bVat As Boolean
    Public sTempFld As String
    Public bPyTermsKey As Boolean
    Public bCISIncQtyBr As Boolean
    Public bCancelQt As Boolean
    Public bCustItemDesc As Boolean
    Public bOrdrDraft As Boolean
    Public CISAPIEncr As CISAPIEncrType
    Public CADCode As String
    Public EURLocale As String
    Public bCISSyncd As String
    Public bDealer1Price As Boolean
    Public bValidateCfg As Boolean
    Public bBtnCpyCnfg As Boolean
    Public sBtnCpyCnfg As String
    Public bBOMForceNew As Boolean
    Public bBOMForceSL As Boolean
    Public sBomDfltPrc As String
    Public bBOMSmtPt As Boolean
    Public sBOMSmtPt As String
    Public sBomUOM As String
    Public sUOMArray() As String
    Public bFrtCostZn As Boolean
    Public sTestCompany As String = "SBOTESTUS"
    Public bCreditCheck As Boolean
    Public sCreditCheck As String
    Public bCreateSerNbrs As Boolean
    Public bUnapproved As Boolean
    Public bSlsRepRef As Boolean
    Private suppressEvents As Boolean = False
    Private iQCId As Long
    Public Enum CISAPIEncrType
        NONE
        AES
        DES
    End Enum
    Public Enum PPSTranType
        Material
        Operation
        Header
        Skip
    End Enum
    'Private sImportForm As String = "2000985643"
    'Public Shared TmpThread As New Threading.Thread(AddressOf CloseApp)
    Public Sub New()
        MyBase.New()
        Dim Msg As String = "", sDBVersion As String, dStart As Date, iret As Integer
        Dim sYN, sValue, sExtUrl As String, response 'As com.decisiondesign.cisb1uat_dbserv.clsDataSetResponse
        'Dim NQResponse As com.decisiondesign.cisb1uat_dbserv.clsNonQueryResponse
        'Dim nqresult As com.decisiondesign.cisb1uat_dbserv.clsNonQueryResponse
        Dim ds As DataSet, sSQL, sVersion As String
        Dim oPPSOne As clsPPSOne
        Dim bOK As Boolean
        Dim oVersionResponse As CISDLL2.CIS_API.clsGetVersionResponse
        Dim arBytes As Byte(), sLastUpdate As String, i As Integer
        Dim oMenu, oMenuItem As SAPbouiCOM.MenuItem, oUTMD As SAPbobsCOM.UserTablesMD, oUT As SAPbobsCOM.UserTable
        Dim al As New ArrayList, sTemp As String, iResult As Microsoft.VisualBasic.MsgBoxResult
        Dim sTname As String, o As Object, dVendCost As Double
        Dim ierr As Integer, serr As String, sPath, sCurrentVersion As String
        Dim ar(), s, s2 As String, bUpdate As Boolean, j As Integer
        Dim VendorSmartPart As String, ErrMsg, sItemCode As String, dQty As Double
        Dim a As String = "xyz"
        Dim sQuery As String
        '*************************************************************
        ' set oApplication with an initialized application object
        '*************************************************************
        Try

            Msg$ = "Class_New.0.1 UI Application"
            '// set SBO_Application with an initialized application object
            Call SetApplication()
            oApplication.SetStatusBarMessage("CIS Connector Initializing ", SAPbouiCOM.BoMessageTime.bmt_Long, False)

            If oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_HANADB Then
                bHANA = True
            Else
                bHANA = False
            End If

            sDollarCurrency = GetCurrency()

            oCISDLL2 = New clsCISDLL2("")
            oCISDLL2.oCompany = oCompany
            oCISDLL2.bVAT = CheckVat()
            sVersion = oCISDLL2.sVersion

            Msg$ = "Class_New.0.1.1"

            'Dim oOITM As SAPbobsCOM.Items
            'oOITM = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems)
            'oOITM.GetByKey("001")
            'Dim jsUDFArray As Jayrock.Json.JsonArray
            'jsUDFArray = Jayrock.Json.Conversion.JsonConvert.Import("[{""Value"":""BD_AM138"",""Quantity"":""1"",""UDFName"":""U_JC1_BD_BaseDoor""},{""UDFName"":""U_JC1_RD_DoorWidth"",""Value"":""8""},{""UDFName"":""U_JC1_RD_DoorHeight"",""Value"":""7""}]")
            'oCISDLL2.UpdateAndersonItemUDF(oOITM, jsUDFArray)
            'oOITM.Update()

            Try
                GetOneConfigRec("ExtKey", sYN, sExtKey)
                oCISDLL2.sExtKey = sExtKey
                'oCISDLL2.sExtKey = sExtKeylead
            Catch ex As Exception
                oCISDLL2.sExtKey = ""
            End Try


            Msg$ = "Class_New.0.1.2"

            objPrintConf = New clsPrintConf(oCompany, oApplication, oCISDLL2)
            objCarton = New clsCarton(oCompany, oApplication)
            objSmartPart = New clsSmartPart(oCompany, oApplication)
            objFileImport = New clsFileImport(oCompany, oApplication, Me)
            'sBomDfltPrc
            Try
                GetOneConfigRec("BomDfltPrc", sYN, sBomDfltPrc)
                objFileImport.sBomDfltPrcLst = sBomDfltPrc
            Catch ex As Exception
            End Try

            Msg$ = "Class_New.0.2 - Event Filters"

            '  Set Event Filters
            al.Add("139")
            al.Add("-139")
            al.Add("149")
            al.Add("-149")
            al.Add("JC1Config")
            al.Add("2000956789")
            al.Add("65211")
            al.Add("672")
            al.Add("150")
            al.Add("134")
            al.Add("JC1_CARTON")
            al.Add("JC1_PrintCConf")
            al.Add("90000")
            al.Add("234000100")
            al.Add("JC1_License")
            al.Add("JC1_VENDOR_ID_MAST")
            al.Add("JC1_IMPORTFILES")
            al.Add("JC1_CIS_20")
            al.Add("JC1_CIS_21")
            al.Add("Engineering Smartparts")
            '
            SetEventFilters(al)

            Try
                GetOneConfigRec("_Version", sYN, sCurrentVersion)
            Catch ex As Exception
                sCurrentVersion = ""
            End Try

            If sCurrentVersion.Trim <> "" Then
                Msg$ = "Class_New.0.2.2 - Product Integration"
                GetOneConfigRec("ProdIntg", sYN, sIntegration)
                If sYN = "Y" Then
                    bIntegration = True
                Else
                    bIntegration = False
                End If
                If bIntegration = True Then

                    If sIntegration = "PPSOne" Then
                        oPPSOne = New clsPPSOne(Me.oCompany, sItemGroup, ManageSerial, ManageBatch, sBomWhse)
                        oPPSOne.PPSOneSetup()
                    ElseIf sIntegration = "BXP" Then
                        AddAlphaField("OITM", "BXPMTOPl", "BX MTO Item", 1, "Y, N", "Yes, No", "N")
                    ElseIf UCase(sIntegration) = "PROCESSFORCE" Then
                        'VALID
                    ElseIf sIntegration = "ProductionOne" Then
                        'VALID
                    Else
                        Dim Ex As New Exception("Invalid Integration - Uncheck ProdIntg in CIS Configuration")
                        Throw Ex
                    End If

                End If
            End If

            If sCurrentVersion.Trim <> sVersion Then
                bUpdate = True
                'Do The upgrade
                oApplication.SetStatusBarMessage("CIS Connector Upgrading ", SAPbouiCOM.BoMessageTime.bmt_Long, False)

                sTname = "JC1_LICENSE"
                'oProgressBar.Text = sTname
                CreateTable(sTname, "JC1 License", SAPbobsCOM.BoUTBTableType.bott_NoObject)
                sTname = "@" + sTname
                addField(sTname, "LicenKey", "LicenKey", db_Memo, 50000, st_None, "", "", "")

                Msg$ = "Class_New.0.3 Create Log"
                sTname = "JC1_LOG"
                CreateTable(sTname, "JC1 Log", SAPbobsCOM.BoUTBTableType.bott_NoObject)
                sTname = "@JC1_LOG"
                addField(sTname, "Created", "Created Date", db_Date, 14, st_None, "", "", "")
                AddAlphaField(sTname, "Oper", "Operation", 254)
                addField(sTname, "Message", "Message", db_Memo, 50000, st_None, "", "", "")
                addField(sTname, "Data", "Data", db_Memo, 50000, st_None, "", "", "")

                Msg$ = "Class_New.0.4 - Config Table"

                'Configuration
                sTname = "JC1_CONFIG"
                CreateJC1_Config()
                '
                ReleaseMDObject(oUTMD)
                oUTMD = Nothing
                GC.Collect()

                Try

                    Msg$ = "Class_New.0.42 - Config Table"

                    'Configuration Records
                    AddOneConfigRecord("_LicName", "Licensee Name", "Y", sTname)
                    AddOneConfigRecord("_SAPNum", "SAP Customer Number", "Y", sTname)
                    AddOneConfigRecord("_Version", "CIs Connector Addon Version", "N", sTname)
                    AddOneConfigRecord("_VersionUpdt", "CIS Connector Version Last Update", "N", sTname)
                    AddOneConfigRecord("Custom", "Company Customizations ", "N", sTname)
                    AddOneConfigRecord("CustomDet", "Company Customization Details ", "N", sTname)
                    AddOneConfigRecord("CustCISItm", "Custom CIS Item ", "N", sTname)
                    AddOneConfigRecord("CustItemDesc", "Custom Item Description", "N", sTname)
                    'AddOneConfigRecord("Connect", "CIs Server Connection", "N", sTname)
                    AddOneConfigRecord("Browser", "Browser", "N", sTname, "msedge.exe")
                    AddOneConfigRecord("ConfgStr", "Configurator String", "N", sTname, "<CISConfiguratorUrl>")
                    AddOneConfigRecord("CISSynch", "Synch Items to CIS", "N", sTname)
                    AddOneConfigRecord("CISSyncz", "Synch Items To CIS from Form", "Y", sTname)
                    AddOneConfigRecord("CISSynBP", "Synch BPs To CIS", "N", sTname)
                    AddOneConfigRecord("CISSynBz", "Synch BPs To CIS from Form", "Y", sTname)
                    AddOneConfigRecord("CISSynST", "Synch ShipTo's To CIS", "Y", sTname)
                    AddOneConfigRecord("CISSynLd", "Synch Leads To CIS", "N", sTname)
                    AddOneConfigRecord("CISSynCn", "Synch BP Contacts To CIS", "N", sTname)
                    AddOneConfigRecord("CISSyncd", "Create CIS Dealer Customers", "N", sTname)
                    AddOneConfigRecord("CISUrl", "CIS Web Service Url", "N", sTname)
                    AddOneConfigRecord("CISUser", "CIS user", "N", sTname)
                    AddOneConfigRecord("CISPwd", "CIS Password", "N", sTname)
                    AddOneConfigRecord("CISAPIKeyAuth", "CIS API AES Auth Key", "N", sTname)
                    AddOneConfigRecord("CISAPIKeyCrypt", "CIS API AES Crypt Key", "N", sTname)
                    AddOneConfigRecord("CISKey", "CIS Key", "N", sTname)
                    AddOneConfigRecord("CISGetForSL", "Get Attachments for Service Layer", "Y", sTname)
                    AddOneConfigRecord("CISGetQt", "Get Quote Report PDF", "N", sTname, "CUSTOMERQUOTE")
                    AddOneConfigRecord("CISGetAt", "Get Attachments PDFs", "N", sTname, "PO")
                    AddOneConfigRecord("PyTermsKey", "Use Payterms Internal Key", "Y", sTname)
                    AddOneConfigRecord("CISQtCnMd", "CIS Quote Cancel Mode - Standard, Alternate", "N", sTname, "Standard")
                    AddOneConfigRecord("CISIncQtyBr", "CIS Include Quantity Breaks", "N", sTname)
                    AddOneConfigRecord("CancelQt", "Cancel Quote if Order Cancelled", "N", sTname)
                    AddOneConfigRecord("ExtUrl", "External Web Service url", "N", sTname)
                    AddOneConfigRecord("ExtKey", "ExternalWebServiceKey", "N", sTname)
                    AddOneConfigRecord("ExtKeyAuth", "External AES Auth Key", "N", sTname)
                    AddOneConfigRecord("ExtKeyCrypt", "External AES Crypt Key", "N", sTname)
                    AddOneConfigRecord("ExtHsk", "External Web Handshake", "N", sTname)
                    AddOneConfigRecord("B1Sych", "Synch Data to B1", "N", sTname)
                    AddOneConfigRecord("SalesOrd", "Enable Sales Order", "N", sTname)
                    AddOneConfigRecord("Quote", "Enable Quote", "N", sTname)
                    AddOneConfigRecord("Invoice", "Enable AR Invoice", "N", sTname)
                    AddOneConfigRecord("ProdWO", "Enable Production Order", "N", sTname)

                    'BOMConf                    '
                    AddOneConfigRecord("BOMWhse", "Default BOM Warehouse", "N", sTname)
                    AddOneConfigRecord("BOMType", "Production,Assembly,Sales,None,SmartPart,SPOrder", "Y", sTname, "Production")
                    AddOneConfigRecord("BOMSlsPr", "Update Sales BOM Price", "Y", sTname)
                    AddOneConfigRecord("BomDescr", "Rebuild Bom Descriptor Index", "N", sTname, "")
                    AddOneConfigRecord("BomUpdPr", "Update BOM Price List", "N", sTname, "")
                    AddOneConfigRecord("BomPrList", "BOM Price from List", "N", sTname, "")
                    AddOneConfigRecord("BomUpdCs", "Update BOM Cost List", "N", sTname, "")
                    AddOneConfigRecord("BomTaxbl", "Create BOM as taxable", "N", sTname, "")
                    AddOneConfigRecord("BomDfltPrc", "BOM Default Price List", "N", sTname, "")
                    AddOneConfigRecord("BomUOM", "BOM UOM", "N", sTname, "")

                    AddOneConfigRecord("BomPlan", "Planning System MRP=0 None=1", "Y", "JC1_CONFIG", "1")
                    AddOneConfigRecord("ItmGrp", "BOM Item Group", "N", sTname)
                    AddOneConfigRecord("BOMForceNew", "BOM Force New BOM ID", "N", sTname)
                    AddOneConfigRecord("BOMForceSL", "BOM Force Service Layer", "N", sTname)
                    AddOneConfigRecord("BOMSmtPt", "BOM UseSmartPart", "N", sTname)
                    AddOneConfigRecord("VndSmtPt", "Vendor SmartPart", "N", sTname)
                    AddOneConfigRecord("VndMkBuy", "Vendor Handle Make/Buy", "N", sTname)
                    AddOneConfigRecord("BomAnDsc", "Use Name Answer for Description", "N", sTname, "")
                    AddOneConfigRecord("BOMConf", "Enable BOM Configuration", "N", sTname)
                    AddOneConfigRecord("OrdrDraft", "Create Order as Draft", "N", sTname)
                    AddOneConfigRecord("ShipToCreate", "Create ShipTo from CIS", "N", sTname)
                    AddOneConfigRecord("BomDebug", "", "N", sTname)

                    AddOneConfigRecord("CISAPIEncr", "CIS Encryption  0=NONE,1=AES,2=DES", "N", sTname, "1")
                    AddOneConfigRecord("CISAPIKey", "CIS API Key", "N", sTname)
                    AddOneConfigRecord("CISAPIUser", "CIS API User", "N", sTname)
                    AddOneConfigRecord("CISAPIPwd", "CIS API Password", "N", sTname)
                    AddOneConfigRecord("CISAPIUrl", "CIS API Url", "N", sTname, "https: //<quoteBuilderUrl>/webservices/cis_api5.asmx")
                    AddOneConfigRecord("CISAPITO", "CIS API Time Out", "N", sTname, "300000")
                    AddOneConfigRecord("ProdIntg", "Production Integration", "N", sTname)
                    AddOneConfigRecord("MngSerBt", "Manage Serial,Batch,None", "Y", sTname, "Serial")
                    '
                    AddOneConfigRecord("PriceLst", "Price List", "N", sTname)
                    AddOneConfigRecord("PriceAlt", "Alternate Price", "N", sTname)
                    AddOneConfigRecord("PriceWH", "PriceWH", "N", sTname)
                    AddOneConfigRecord("CostList", "Standard Cost Price List", "N", sTname)
                    AddOneConfigRecord("CostWH", "Cost Warehouse", "N", sTname)
                    AddOneConfigRecord("CostType", "AvgPrice, LastEval, Price List", "N", sTname, "LastEval")
                    AddOneConfigRecord("BtnConfg", "Configuration Button L,T,W,H", "N", sTname, "")
                    AddOneConfigRecord("BtnGetCn", "GetConfig Button L,T,W,H", "N", sTname, "")
                    AddOneConfigRecord("BtnConCp", "Configuration Button Caption", "N", sTname, "")
                    AddOneConfigRecord("BtnGetCp", "GetConfig Button Caption", "N", sTname, "")
                    AddOneConfigRecord("BtnCpyCnfg", "Copy Configuration Btn L,T,W,H", "N", sTname, "")


                    AddOneConfigRecord("LinkBP", "Link BP by ID, Nbr, CardCode", "Y", sTname, "CardCode")
                    AddOneConfigRecord("TaxExCde", "Tax Exempt Code", "Y", sTname, "EX")
                    AddOneConfigRecord("TextLine", "Add Text Lines from Config", "N", sTname, "")
                    AddOneConfigRecord("InclQues", "Include Question with Answers", "Y", sTname, "?")
                    AddOneConfigRecord("InclAnQu", "Include All Expanded Questions", "Y", sTname, "N")
                    AddOneConfigRecord("CCustPth", "Customer Confirmation PDF", "N", sTname, "")
                    AddOneConfigRecord("CVendPth", "Vendor Confirmation PDF", "N", sTname, "")
                    AddOneConfigRecord("DfltPrtr", "Default Printer", "N", sTname, "")
                    AddOneConfigRecord("DfltBrch", "Default Branch", "N", sTname, "")
                    AddOneConfigRecord("LstPrtJb", "Last Print Job", "N", sTname, "1000")
                    AddOneConfigRecord("GnItmGrp", "Generic Item Group", "Y", sTname, "Generic Customs")
                    AddOneConfigRecord("AltPrLst", "Alternate Price Lists", "N", sTname, "")
                    AddOneConfigRecord("SpeclPrc", "Special Pricing", "N", sTname, "")
                    AddOneConfigRecord("SlsRepCk", "Validate Default Sales Rep in CIS", "N", sTname, "")
                    AddOneConfigRecord("MsrpPriceList", "Msrp Price List", "N", sTname, "")
                    AddOneConfigRecord("mPlaceOr", "PLACEORDER method", "Y", sTname, "")
                    AddOneConfigRecord("mUpdtOrd", "UPDATEORDER method", "N", sTname, "")
                    AddOneConfigRecord("mSUBQuot", "SUBMITQUOTE method", "N", sTname, "")
                    AddOneConfigRecord("mUpdQuot", "UPDATESUBMITTED method", "N", sTname, "")
                    AddOneConfigRecord("TempFld", "Temporary Folder", "N", sTname, "C:\Temp\")
                    AddOneConfigRecord("CADCode", "CAD Code Mapping", "N", sTname, "")
                    AddOneConfigRecord("EURLocale", "EUR Locale for CIS", "N", sTname, "de")
                    AddOneConfigRecord("SkipShipTo", "Skip ShipTo Validation", "N", sTname, "")
                    AddOneConfigRecord("PreTaxLineAdj", "Mark up line with Adjusment ", "N", sTname, "")
                    AddOneConfigRecord("Dealer1Price", "Customer Price for Dealer 1", "N", sTname, "")
                    AddOneConfigRecord("Updt_CIS_BP", "Update BP by Web", "N", sTname, "")
                    AddOneConfigRecord("ValidateCfg", "Validate Item Configuration", "N", sTname, "")
                    AddOneConfigRecord("FrtCostZn", "Freight Cost Zone Table", "N", sTname, "")
                    AddOneConfigRecord("CreditCheck", "Check B1 Credit Placing Order", "N", sTname, "")
                    AddOneConfigRecord("CreateSerNbrs", "Create Serial Numbers", "N", sTname, "")
                    AddOneConfigRecord("Unapproved", "Create Order Unapproved", "N", sTname, "")
                    AddOneConfigRecord("SlsRepRef", "CIS Sales Rep by Reference", "N", sTname, "")
                    AddOneConfigRecord("CISUFields", "Transfer CIS Item User fields", "N", sTname, "")

                    Msg$ = "Class_New.0.5 User Field Data"
                    'oApplication.StatusBar.SetText("SC1 Addon Initializing ", SAPbouiCOM.BoMessageTime.bmt_Long, SAPbouiCOM.BoStatusBarMessageType.smt_None)
                    AddAlphaField("OITM", "JC1Synch", "CIS Sync", 1, "Y,N", "Yes, No", "Y")
                    AddAlphaField("OITM", "JC1_ActiveModel", "Active Model", 1, "Y,N", "Yes, No", "N")
                    AddAlphaField("OITM", "JC1_ModelID", "CIS Model ID", 254)
                    AddAlphaField("OITM", "JC1_B1Price", "Use B1 Pricing in CIS", 1, "Y,N", "Yes, No", "Y")
                    AddAlphaField("OITM", "JC1_ReportHide", "Hide Item in Report", 100)
                    AddAlphaField("OITM", "JC1_ConfigHide", "Hide Item in Configurator", 1, "0,1", "False, True", "0")
                    'addField("OITM", "JC1BOM", "BOM Descriptor", db_Memo, 100000000, st_None)
                    addField("OITM", "JC1BOM", "BOM Descriptor", db_Memo, 100000000, st_None, "", "", "")
                    addField("OITM", "JC1SMTPT", "CIS Smart Part Number", db_Memo, 100000000, st_None, "", "", "")
                    addField("OITM", "JC1SMTPTDESC", "CIS Smartpart Description", db_Memo, 100000000, st_None, "", "", "")
                    addField("OITM", "JC1MDLDSC", "CIS Model Description", db_Memo, 100000000, st_None, "", "", "")
                    AddAlphaField("OITM", "JC1MDLNAME", "CIS Model Name", 200)
                    addField("OITM", "JC1Answr", "Configuration Answers", db_Memo, 100000000, st_None, "", "", "")
                    AddAlphaField("OITM", "JC1ConfigID", "Configuration ID", 100)
                    AddAlphaField("OITM", "JC1_ItemType", "Item or Segment", 1, "1,2", "Item,Segment", "1")
                    AddAlphaField("OITM", "JC1_CISCatg", "CIS Category", 50)
                    AddAlphaField("OITM", "JC1_SPSegment", "CIS Smartpart Segment", 50)
                    AddAlphaField("OITM", "JC1_SPSegDesc", "CIS Smartpart Seg Descr", 50)
                    AddAlphaField("OITM", "JC1_Standalone", "CIS Standalone", 1, "Y,N", "Yes, No", "Y")
                    AddAlphaField("OITM", "JC1_DsblCons", "CIS Disable Consolidation", 1, "Y,N", "Yes, No", "N")
                    AddAlphaField("OITM", "JC1_Inserted", "CIS Inserted", 1, "Y,N", "Yes, No", "N")
                    AddAlphaField("OITM", "JC1_Replacement", "Replacement", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_CanBeAdj", "CIS Can-Be-Adjusted", 1, "Y,N", "Yes, No", "Y")
                    addField("OITM", "JC1_BOMItmGrp", "Bom Item Group if first item", db_Numeric, 10, st_None, "", "", "")
                    AddAlphaField("OITM", "JC1_CISNotInBOM", "Exclude from BOM", 1, "Y,N", "Yes, No", "N")
                    AddAlphaField("OITM", "JC1_ZeroPriceFlag", "Zero Price Flag", 1, "Y,N", "Yes, No", "N")
                    AddAlphaField("OITM", "JC1_FreightCode", "Freight Code", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_UseExternalData", "CIS Use External Data", 1, "Y,N", "Yes, No", "Y")
                    AddAlphaField("OITM", "JC1_AltWH", "Alternate WH for Standalone Items", 50)
                    addField("OITM", "JC1CfgID", "Configuration ID", db_Alpha, 254, st_None, "", "", "")
                    '
                    AddAlphaField("OPLN", "JC1_AutoPrice", "Auto-Update Price List", 1, "Y,N", "Yes, No", "N")

                    addField("OCRD", "JC1_CIS_Id", "CIS Customer ID", db_Alpha, 30, st_None, "", "", "")
                    addField("OCRD", "JC1_CIS_Num", "CIS Customer Number", db_Alpha, 30, st_None, "", "", "")
                    AddAlphaField("OCRD", "JC1_EmailConf", "Email Confirmation", 1, "Y,N", "Yes, No", "N")
                    AddAlphaField("OCRD", "JC1_HidePrice", "Hide Prices", 1, "Y,N", "Yes, No", "N")
                    AddAlphaField("OCRD", "JC1_CreateDraft", "CIS Create Draft Order", 1, "Y,N", "Yes, No", "N")
                    AddAlphaField("OCRD", "JC1_CISSynch", "CIS Synchronization", 1, "N,C,D", "Not Synched, Customer, Dealer", "C")
                    AddAlphaField("OCRD", "JC1_FrtStatus", "Freight Status", 1, "S,E", "Standard, Exempt", "S")
                    AddAlphaField("OCRD", "JC1_AltPriceLst", "Alternate Price List", 50, "", "", "")
                    AddAlphaField("OCRD", "JC1_SkipCreditCheck", "Skip Credit Check", 1, "Y,N", "Yes, No", "N")
                    AddAlphaField("OCRD", "JC1_AllowMultipleBillTos", "Allow Multiple BillTos", 1, "Y,N", "Yes, No", "N")
                    '
                    addField("CRD1", "JC1_CIS_ID", "CIS Shipto ID", db_Alpha, 30, st_None, "", "", "")
                    addField("CRD1", "JC1_CIS_ZN", "Shipping Zone", db_Alpha, 254, st_None, "", "", "")
                    '
                    addField("ORDR", "JC1_CIS_Id", "CIS Quote ID", db_Alpha, 30, st_None, "", "", "")
                    addField("ORDR", "JC1_CIS_Num", "CIS Quote Number", db_Alpha, 30, st_None, "", "", "")
                    addField("ORDR", "JC1_CIS_RevNbr", "CIS Revision Number", db_Alpha, 30, st_None, "", "", "")
                    AddAlphaField("ORDR", "JC1_CIS_RevStat", "CIS Revision Status", 1, "S,R", "Submitted, Revision", "S")
                    'AddAlphaField("ORDR", "JC1_PrintDt", "Customer Confirmation Prnt Dt", 20)
                    addField("ORDR", "JC1_ShortDesc", "CIS ShortDescription", db_Alpha, 254, st_None, "", "", "")
                    addField("ORDR", "JC1_QNOTES", "Quote Order Notes", db_Memo, 100000000, st_None, "", "", "")
                    addField("ORDR", "JC1_QNOTES2", "Quote Order Notes 2", db_Memo, 100000000, st_None, "", "", "")
                    addField("ORDR", "JC1_CCustPth", "Customer Confirmation Path", db_Alpha, 254, st_None, "", "", "")
                    addField("ORDR", "JC1_CVendPth", "Vendor Confirmation Path", db_Alpha, 254, st_None, "", "", "")
                    AddAlphaField("ORDR", "JC1_CConfPrt", "Customer Confirmation Printed", 1, "Y,N", "Yes, No", "Y")
                    'AddAlphaField("ORDR", "JC1_PrintDt", "Customer Confirmation Prnt Dt", 20)
                    addField("ORDR", "JC1_PrintDt", "Customer Confirmation Prnt Dt", db_Date, 14, st_None, "", "", "")
                    AddAlphaField("ORDR", "JC1_FConfPrt", "Factory Confirmation Printed", 1, "Y,N", "Yes, No", "Y")
                    'AddAlphaField("ORDR", "JC1_FPrintDt", "Factory Confirmation Prnt Dt", 20)
                    addField("ORDR", "JC1_FPrintDt", "Factory Confirmation Prnt Dt", db_Date, 14, st_None, "", "", "")
                    addField("ORDR", "JC1_RcvdDt", "Received Date", db_Date, 14, st_None, "", "", "")
                    addField("ORDR", "JC1_PrintJob", "Print Job Number", db_Numeric, 10, st_None, "", "", "")
                    addField("ORDR", "JC1_PrintJbF", "Factory Print Job Number", db_Numeric, 10, st_None, "", "", "")
                    addField("ORDR", "JC1_Comm", "Commission", db_Float, 15, st_Sum, "", "", "")
                    AddAlphaField("ORDR", "JC1_QuotUptd", "CIS Quote Updated", 1, "Y,N", "Yes, No", "N")
                    addField("ORDR", "JC1_StartUp", "Start Up", db_Float, 15, st_Sum, "", "", "")
                    addField("ORDR", "JC1_SerNbr", "CIS Serial Nbr", db_Alpha, 30, st_None, "", "", "")
                    addField("ORDR", "JC1_ReqBy", "Requested By", db_Alpha, 100, st_None, "", "", "")
                    addField("ORDR", "JC1_GroupOrder", "Group Order", db_Alpha, 30, st_None, "", "", "")

                    addField("RDR1", "JC1SMTPT", "Smart Part Number", db_Memo, 100000000, st_None, "", "", "")
                    addField("RDR1", "JC1SMTPTDESC", "Smartpart Description", db_Memo, 100000000, st_None, "", "", "")
                    AddAlphaField("RDR1", "JC1Model", "CIS Model Name", 200)
                    addField("RDR1", "JC1VNDSP", "Vendor Smart Part", db_Memo, 100000000, st_None, "", "", "")
                    addField("RDR1", "JC1VndId", "Vendor ID", db_Alpha, 50, st_None, "", "", "")
                    addField("RDR1", "JC1VndCst", "Vendor Cost", db_Float, 15, st_Sum, "", "", "")
                    addField("RDR1", "JC1CfgID", "Configuration ID", db_Alpha, 254, st_None, "", "", "")
                    addField("RDR1", "JC1Answr", "Configuration Answers", db_Memo, 100000000, st_None, "", "", "")
                    addField("RDR1", "JC1CISItm", "CIS Item Code", db_Alpha, 50, st_None, "", "", "")
                    addField("RDR1", "JC1_SerNbr", "CIS Serial Nbr", db_Alpha, 30, st_None, "", "", "")
                    AddAlphaField("RDR1", "JC1_SINGLEITEM", "CIS SINGLE ITEM", 1, "Y,N", "Yes, No", "N")
                    addField("RDR1", "JC1_CISComment", "CIS Item Comment", db_Memo, 100000000, st_None, "", "", "")
                    addField("RDR1", "JC1_ProductSpecs", "Product Specifications", db_Memo, 100000000, st_None, "", "", "")
                    'addField("RDR1", "JC1_CIS_MSRP", "CIS Line ID", db_Alpha, 30, st_None, "", "", "")
                    'addField("RDR1", "JC1CfgOK", "Configuration OK", db_Alpha, 254, st_None, "", "", "")
                    'addField("RDR1", "JC1CfgXM", "Configuration XML", db_Memo, 100000000, st_None, "", "", "")
                    addField("RDR1", "JC1_CIS_Id", "CIS Quote ID", db_Alpha, 30, st_None, "", "", "")
                    addField("RDR12", "JC1_CIS_IDS", "CIS ShipTo ID", db_Alpha, 100, st_None, "", "", "")
                    addField("RDR12", "JC1_CIS_ZNS", "CIS ShipTo Zone", db_Alpha, 30, st_None, "", "", "")
                    'addField("RDR12", "JC1_CIS_IDB", "CIS BillTo ID", db_Alpha, 30, st_None, "", "", "")
                    'addField("RDR12", "JC1_CIS_ZNB", "CIS BillTo Zone", db_Alpha, 30, st_None, "", "", "")

                    addField("OWOR", "JC1CfgXM", "Configuration XML", db_Memo, 100000000, st_None, "", "", "")
                    addField("OWOR", "JC1CfgID", "Configuration ID", db_Alpha, 254, st_None, "", "", "")
                    addField("OWOR", "JC1Answr", "Configuration Answers", db_Memo, 100000000, st_None, "", "", "")
                    addField("OITT", "JC1CfgXM", "Configuration XML", db_Memo, 100000000, st_None, "", "", "")
                    addField("OITT", "JC1CfgID", "Configuration ID", db_Alpha, 254, st_None, "", "", "")
                    addField("OITT", "JC1Answr", "Configuration Answers", db_Memo, 100000000, st_None, "", "", "")
                    addField("OITT", "JC1Hash", "Configuration Hash", db_Alpha, 254, st_None, "", "", "")
                    addField("ITT1", "JC1_Comments", "CIS Comments", db_Memo, 100000000, st_None, "", "", "")
                    addField("ITT1", "JC1_CISPrice", "CIS Price", db_Alpha, 50, st_None, "", "", "")
                    addField("OCRN", "JC1_CIS_Curr", "CIS Currency Locale", db_Alpha, 30, st_None, "", "", "")

                    addField("OSCN", "FormatString", "Vendor Smart Part Map", db_Alpha, 200, st_None, "", "", "")


                Catch ex As Exception
                    s = ex.Message
                    s2 = ex.StackTrace
                    Dim ex1 As New Exception(s & " " & s2)
                    Throw ex1
                End Try
            Else
                bUpdate = False
            End If



            Msg$ = "Class_New.0.5.9 - Check License"

            objLicense = New clsLicense(oCompany, oApplication, Me)
            If System.IO.File.Exists("TD16FOX.TXT") Then 'Developement file exists
                bOK = True
            Else
                bOK = objLicense.LicenseCheck()
            End If

            If bOK = False Then
                Msg$ = "License Check Failed!"
                oApplication.SetStatusBarMessage(Msg$, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                oApplication.MessageBox(Msg$)
                End 'exit application
            End If

            Msg$ = "Class_New.0.6 - Get Configuration Values"

            SetOADMFlags()

            'CISKey, CISUser, CISPwd, CISUrl
            GetOneConfigRec("CISKey", sYN, CISKey)
            GetOneConfigRec("CISUser", sYN, CISUser)
            GetOneConfigRec("CISPwd", sYN, CISPwd)
            GetOneConfigRec("CISUrl", sYN, CISUrl)
            If sYN = "Y" Then
                bCISWebServ = True
            Else
                bCISWebServ = False
            End If
            'GetOneConfigRec("CISAPIUrl", sYN, CISAPIUrl)
            GetOneConfigRec("ExtUrl", sYN, sExtUrl)
            GetOneConfigRec("ExtKey", sYN, sExtKey)
            GetOneConfigRec("ItmGrp", sYN, sItemGroup)
            GetOneConfigRec("BOMWhse", sYN, sBomWhse)
            GetOneConfigRec("BOMType", sYN, sBomType)

            GetOneConfigRec("Browser", sYN, sBrowser)
            GetOneConfigRec("ConfgStr", sYN, sConfiguratorString)
            GetOneConfigRec("BtnConfg", sYN, sBtnConfig)
            GetOneConfigRec("BtnGetCn", sYN, sBtnGetConfig)
            GetOneConfigRec("BtnConCp", sYN, sBtnConCp)
            GetOneConfigRec("BtnGetCp", sYN, sBtnGetCp)
            GetOneConfigRec("BomPlan", sYN, sPlanningSystem)

            GetOneConfigRec("Custom", sYN, sCompanyCustomized)
            oCISDLL2.sCompanyCustomized = sCompanyCustomized
            GetOneConfigRec("CustomDet", sYN, sCustomDet)
            oCISDLL2.sCustomDet = sCustomDet

            '
            GetOneConfigRec("BomUpdPr", sYN, sValue)
            If sYN = "Y" Then
                sBOMPriceList = sValue
            Else
                sBOMPriceList = ""
            End If


            'BomPrList

            Msg$ = "Class_New.0.6.1"

            Try
                GetOneConfigRec("BomDfltPrc", sYN, sBomDfltPrc)
                objFileImport.sBomDfltPrcLst = sBomDfltPrc
            Catch ex As Exception
            End Try

            Msg$ = "Class_New.0.6.2"
            '
            GetOneConfigRec("BomUpdCs", sYN, sValue)
            If sYN = "Y" Then
                sBOMCostList = sValue
            Else
                sBOMCostList = ""
            End If

            'BomAnsDesc
            GetOneConfigRec("BomAnDsc", sYN, sValue)
            If sYN = "Y" Then
                bBomAnsDesc = True
            Else
                bBomAnsDesc = False
            End If

            '
            GetOneConfigRec("SalesOrd", sYN, sValue)
            If sYN = "Y" Then
                bSalesOrder = True
            Else
                bSalesOrder = False
            End If
            '
            GetOneConfigRec("ShipToCreate", sYN, sValue)
            If sYN = "Y" Then
                bShipToCreate = True
            Else
                bShipToCreate = False
            End If
            '
            GetOneConfigRec("BomDebug", sYN, sValue)
            If sYN = "Y" Then
                bBomDebug = True
            Else
                bBomDebug = False
            End If
            '
            GetOneConfigRec("Quote", sYN, sValue)
            If sYN = "Y" Then
                bQuote = True
            Else
                bQuote = False
            End If
            '
            GetOneConfigRec("CISSynLd", sYN, sValue)
            If sYN = "Y" Then
                bLeads = True
            Else
                bLeads = False
            End If



            'PyTermsKey
            GetOneConfigRec("PyTermsKey", sYN, sValue)
            If sYN = "Y" Then
                bPyTermsKey = True
            Else
                bPyTermsKey = False
            End If
            oCISDLL2.bPyTermsKey = bPyTermsKey

            'CISIncQtyBr
            GetOneConfigRec("CISIncQtyBr", sYN, sValue)
            If sYN = "Y" Then
                bCISIncQtyBr = True
            Else
                bCISIncQtyBr = False
            End If
            oCISDLL2.bCISIncQtyBr = bCISIncQtyBr

            'CISAPIEncr
            GetOneConfigRec("CISAPIEncr", sYN, sValue)
            CISAPIEncr = sValue
            oCISDLL2.CISAPIEncr = CISAPIEncr

            'CADCode
            GetOneConfigRec("CADCode", sYN, sValue)
            If sValue.Trim <> "" Then
                CADCode = sValue
                oCISDLL2.CADCode = CADCode
            End If

            'EURLocale
            GetOneConfigRec("EURLocale", sYN, sValue)
            If sValue.Trim <> "" Then
                EURLocale = sValue
                oCISDLL2.EURLocale = EURLocale
            End If

            'sBOMSmtPt 
            GetOneConfigRec("BOMSmtPt", sYN, sBOMSmtPt)
            If sYN = "Y" Then
                bBOMSmtPt = True
            Else
                bBOMSmtPt = False
            End If
            oCISDLL2.bBOMSmtPt = bBOMSmtPt
            oCISDLL2.sBOMSmtPt = sBOMSmtPt

            'BomUOM
            GetOneConfigRec("BomUOM", sYN, sBomUOM)
            oCISDLL2.sBomUOM = sBomUOM
            Try
                sUOMArray = sBomUOM.Split(",")
            Catch ex As Exception
            End Try
            oCISDLL2.sBomUOM = sBomUOM
            oCISDLL2.sUOMArray = sUOMArray

            'Dealer1Price
            GetOneConfigRec("Dealer1Price", sYN, sValue)
            If sYN = "Y" Then
                bDealer1Price = True
            Else
                bDealer1Price = False
            End If
            oCISDLL2.bDealer1Price = bDealer1Price

            'Validate Config
            GetOneConfigRec("ValidateCfg", sYN, sValue)
            If sYN = "Y" Then
                bValidateCfg = True
            Else
                bValidateCfg = False
            End If
            oCISDLL2.bValidateCfg = bValidateCfg



            'BtnCpyCnfg
            GetOneConfigRec("BtnCpyCnfg", sYN, sBtnCpyCnfg)
            If sYN = "Y" Then
                bBtnCpyCnfg = True
            Else
                bBtnCpyCnfg = False
            End If

            'CancelQt
            GetOneConfigRec("CancelQt", sYN, sValue)
            If sYN = "Y" Then
                bCancelQt = True
            Else
                bCancelQt = False
            End If
            oCISDLL2.bCancelQt = bCancelQt


            'FrtCostZn
            GetOneConfigRec("FrtCostZn", sYN, sValue)
            If sYN = "Y" Then
                bFrtCostZn = True
            Else
                bFrtCostZn = False
            End If
            oCISDLL2.bFrtCostZn = bFrtCostZn

            'CreditCheck
            GetOneConfigRec("CreditCheck", sYN, sCreditCheck)
            If sYN = "Y" Then
                bCreditCheck = True
            Else
                bCreditCheck = False
            End If
            oCISDLL2.bCreditCheck = bCreditCheck

            'Unapproved
            GetOneConfigRec("Unapproved", sYN, sValue)
            If sYN = "Y" Then
                bUnapproved = True
            Else
                bUnapproved = False
            End If
            oCISDLL2.bUnapproved = bUnapproved

            'SlsRepRef 
            GetOneConfigRec("SlsRepRef", sYN, sValue)
            If sYN = "Y" Then
                bSlsRepRef = True
            Else
                bSlsRepRef = False
            End If
            oCISDLL2.bSlsRepRef = bSlsRepRef

            'CreateSerNbrs
            GetOneConfigRec("CreateSerNbrs", sYN, sValue)
            If sYN = "Y" Then
                bCreateSerNbrs = True
                'Create Sernbr Table
                CreateJC1_SERIALNBR()
                If sValue = "" Then
                    sValue = "200001"
                End If
                AddOneConfigRecord("ORDER", "Order Next Serial Number", "N", "JC1_SERIALNBR", sValue)

            Else
                bCreateSerNbrs = False
            End If
            oCISDLL2.bCreateSerNbrs = bCreateSerNbrs

            'CustItemDesc
            GetOneConfigRec("CustItemDesc", sYN, sValue)
            If sYN = "Y" Then
                bCustItemDesc = True
                oCISDLL2.SCustItemDesc = sValue
            Else
                bCustItemDesc = False
                oCISDLL2.SCustItemDesc = ""
            End If
            oCISDLL2.bCustItemDesc = bCustItemDesc

            'OrdrDraft
            GetOneConfigRec("OrdrDraft", sYN, sValue)
            If sYN = "Y" Then
                bOrdrDraft = True
            Else
                bOrdrDraft = False
            End If
            oCISDLL2.bOrdrDraft = bOrdrDraft

            GetOneConfigRec("CISSynCn", sYN, sValue)
            If sYN = "Y" Then
                bCISSynCn = True
            Else
                bCISSynCn = False
            End If


            GetOneConfigRec("CISSyncd", sYN, sValue)
            If sYN = "Y" Then
                bCISSyncd = True
            Else
                bCISSyncd = False
            End If
            oCISDLL2.bCISSyncd = bCISSyncd

            '
            GetOneConfigRec("Invoice", sYN, sValue)
            If sYN = "Y" Then
                bInvoice = True
            Else
                bInvoice = False
            End If

            GetOneConfigRec("ProdWO", sYN, sValue)
            If sYN = "Y" Then
                bProdWO = True
            Else
                bProdWO = False
            End If

            GetOneConfigRec("BOMConf", sYN, sValue)
            If sYN = "Y" Then
                bBOMConf = True
            Else
                bBOMConf = False
            End If
            '
            GetOneConfigRec("BOMForceNew", sYN, sValue)
            If sYN = "Y" Then
                bBOMForceNew = True
            Else
                bBOMForceNew = False
            End If
            oCISDLL2.bBOMForceNew = bBOMForceNew

            GetOneConfigRec("BOMForceSL", sYN, sValue)
            If sYN = "Y" Then
                bBOMForceSL = True
            Else
                bBOMForceSL = False
            End If
            oCISDLL2.bBOMForceSL = bBOMForceSL

            'bBOMForceSL

            GetOneConfigRec("PriceLst", sYN, sValue)
            If sYN = "Y" Then
                bPriceLst = True
            Else
                bPriceLst = False
            End If
            sPriceLst = sValue

            GetOneConfigRec("PriceAlt", sYN, sValue)
            If sYN = "Y" Then
                bPriceAlt = True
            Else
                bPriceAlt = False
            End If
            oCISDLL2.bPriceAlt = bPriceAlt

            'VndSmtPt
            GetOneConfigRec("VndSmtPt", sYN, sVndSmtPt)
            If sYN = "Y" Then
                'bVndSmtPt = True
                'obsolete always false
                bVndSmtPt = False
            Else
                bVndSmtPt = False
            End If


            'VndMkBuy
            GetOneConfigRec("VndMkBuy", sYN, sValue)
            If sYN = "Y" Then
                bVndMkBuy = True
            Else
                bVndMkBuy = False
            End If
            oCISDLL2.bVndMkBuy = bVndMkBuy


            'CISGetQt
            GetOneConfigRec("CISGetQt", sYN, sCISGetQt)
            If sYN = "Y" Then
                bCISGetQt = True
            Else
                bCISGetQt = False
            End If
            oCISDLL2.bCISGetQt = bCISGetQt
            oCISDLL2.sCISGetQt = sCISGetQt

            'CISGetAt
            GetOneConfigRec("CISGetAt", sYN, sCISGetAt)
            If sYN = "Y" Then
                bCISGetAt = True
            Else
                bCISGetAt = False
            End If
            oCISDLL2.bCISGetAt = bCISGetAt
            oCISDLL2.sCISGetAt = sCISGetAt

            GetOneConfigRec("TempFld", sYN, sTempFld)
            oCISDLL2.sTempFld = sTempFld

            'AltPrLst
            GetOneConfigRec("AltPrLst", sYN, sAltPrLst)
            If sYN = "Y" Then
                bAltPrLst = True
            Else
                bAltPrLst = False
            End If

            'SlsRepCk
            GetOneConfigRec("SlsRepCk", sYN, sValue)
            If sYN = "Y" Then
                bSlsRepCk = True
            Else
                bSlsRepCk = False
            End If

            If bUpdate = True Then
                If bVndMkBuy = True Then
                    CreateVendorSmartPartTable()
                End If
                If bAltPrLst = True Then
                    'add the user fields
                    addField("RDR1", "JC1_Price5", "Price 5% Commission", db_Float, 14, st_Sum, "", "", "")
                    addField("RDR1", "JC1_Price10", "Price 10% Commission", db_Float, 14, st_Sum, "", "", "")
                    addField("RDR1", "JC1_Price15", "Price 15% Commission", db_Float, 14, st_Sum, "", "", "")
                End If
            End If


            GetOneConfigRec("InclQues", sYN, sAnswerSeparator)
            If sYN = "Y" Then
                bIncludeQuestion = True
            Else
                bIncludeQuestion = False
            End If
            oCISDLL2.SetQASeparator(sAnswerSeparator)


            GetOneConfigRec("InclAnQu", sYN, sValue)
            If sYN = "Y" Then
                bInclAnQu = True
            Else
                bInclAnQu = False
            End If

            GetOneConfigRec("LinkBP", sYN, sLinkBP)
            oCISDLL2.sLinkBP = sLinkBP
            If sYN = "Y" Then
                bLinkBP = True
            Else
                bLinkBP = False
            End If

            'BOMSlsPr
            GetOneConfigRec("BOMSlsPr", sYN, sValue)
            If sYN = "Y" Then
                bBOMSlsPr = True
            Else
                bBOMSlsPr = False
            End If



            If bUpdate = True Then

                If bFrtCostZn Then
                    sTname = "JC1_FRTCSTZN"
                    CreateTable(sTname, "Freight Zones", SAPbobsCOM.BoUTBTableType.bott_MasterData)
                    sTname = "@" & sTname
                    sTname = "JC1_FRTCSTZN_Det"
                    CreateTable(sTname, "Freight Zone Detail", SAPbobsCOM.BoUTBTableType.bott_MasterDataLines)
                    AddAlphaField(sTname, "Size", "Size", 30)
                    addField(sTname, "Rate", "Rate", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Rate, "", "", "")
                    RegisterObject("JC1_FRTCSTZN", "JC1_FRTCSTZN", "JC1_FRTCSTZN", bott_MasterData, "JC1_FRTCSTZN_Det", "Name, Name", SAPbobsCOM.BoYesNoEnum.tYES, SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO, "", "", "", 0)

                End If

                If UCase(sCompanyCustomized) = "ONRITE" Then
                    Msg$ = "Class_New.6.5 Onrite Custom"

                    For i = 0 To 1
                        If i = 0 Then
                            sTname = "CON_CIS_CARTON"
                        Else
                            sTname = "CON_CIS_CARTON2"
                        End If

                        CreateTable(sTname, "CARTON ID", SAPbobsCOM.BoUTBTableType.bott_NoObject)
                        sTname = "@" & sTname
                        addField(sTname, "CON_DATE", "Date", db_Date, 14, st_None, "", "", "")
                        AddAlphaField(sTname, "CON_Factory", "Factory", 5)
                        addField(sTname, "CON_Year", "Year", db_Numeric, 4, st_None, "", "", "")
                        addField(sTname, "CON_Week", "Week", db_Numeric, 4, st_None, "", "", "")
                        addField(sTname, "CON_Number", "Number", db_Numeric, 8, st_None, "", "", "")
                        addField(sTname, "CON_Notes", "Notes", db_Alpha, 254, st_None, "", "", "")
                        addField(sTname, "CON_Orders", "Orders", db_Numeric, 3, st_None, "", "", "")
                        addField(sTname, "CON_Units", "Units", db_Numeric, 3, st_None, "", "", "")

                        'CON_CartonShipdat

                    Next

                    addField("ORDR", "JC1_Carton", "Carton ID", db_Alpha, 30, st_None, "", "", "")
                    addField("ORDR", "JC1_OrdType", "Order Type", db_Alpha, 30, st_None, "", "", "")
                    addField("ORDR", "JC1_EndCust", "End Customer", db_Alpha, 30, st_None, "", "", "")
                    addField("ORDR", "JC1_Factory", "Factory", db_Alpha, 30, st_None, "", "", "")
                    addField("ORDR", "JC1_UniqID", "Unique ID", db_Alpha, 30, st_None, "", "", "")
                    addField("ORDR", "CON_CartonShipdat", "Carton Ship Date", db_Date, 14, st_None, "", "", "")
                    AddAlphaField("ORDR", "JC1_IntlDirect", "International Direct", 1, "Y, N", "Yes, No", "Y")
                    AddAlphaField("ORDR", "CON_OrdKeyer", "Order Keyer", 20)
                    addField("ORDR", "CON_ShippingNt", "Shipping Note", db_Memo, 9000, st_None, "", "", "")
                    AddAlphaField("ORDR", "CON_Stock", "Stock Order", 1, "Y, N", "Yes, No", "Y")

                    addField("RDR1", "JC1_UniqID", "Unique ID", db_Alpha, 30, st_None, "", "", "")
                    addField("RDR1", "JC1_Carton", "Carton ID", db_Alpha, 30, st_None, "", "", "")
                    addField("RDR1", "JC1_EndCust", "End Customer", db_Alpha, 30, st_None, "", "", "")

                    addField("OITM", "JC1_Density", "Density String", db_Alpha, 254, st_None, "", "", "")
                    AddAlphaField("OCRD", "CON_Cusreptm", "Customer Rep Team", 30)

                    Msg$ = "Class_New.6.6 Onrite Confirmation Number(Unique Id)"
                    sTname = "CON_CIS_Confirm"
                    CreateTable(sTname, "Confirmation Number", SAPbobsCOM.BoUTBTableType.bott_NoObject)
                    sTname = "@" & sTname
                    addField(sTname, "Seq_Nbr", "Sequence Number", db_Alpha, 30, st_None, "", "", "")


                    Msg$ = "Class_New.6.6 Onrite CUST REP TEAM"
                    sTname = "CON_CUSTREPTEAM"
                    CreateTable(sTname, "CUST REP TEAM", SAPbobsCOM.BoUTBTableType.bott_NoObject)
                    sTname = "@" & sTname
                    addField(sTname, "Con_Teamphone", "Customer Rep Phone", db_Alpha, 10, st_None, "", "", "")

                ElseIf UCase(sCompanyCustomized.Trim) = "BOGEN" Then


                    sTname = "ORDR"
                    addField(sTname, "V33_CUST_REF", "Customer Reference", db_Alpha, 254, st_None, "", "", "")

                    addField(sTname, "V33_ORDR_TAKER", "Order Taker", db_Alpha, 254, st_None, "", "", "")
                    AddAlphaField(sTname, "V33_CSR_HOLD2", "Hold2", 10, "Y,N", "Yes, No", "Y")
                    AddAlphaField(sTname, "V33_SO_TYPE", "Hold2", 254, "", "", "") '"Finished Goods"
                    AddAlphaField(sTname, "V33_GrantID", "Grant ID", 50, "", "", "")
                    AddAlphaField(sTname, "BGN_SO_CNTCT_TYPE", "Hold2", 30, "", "", "") '"CIs"
                    AddAlphaField(sTname, "BGN_ORD_SCH_CONTACT", "School Contact", 254, "", "", "") '"CIs"
                    addField(sTname, "BGN_ORD_SCH_ID", "School ID", db_Alpha, 50, st_None, "", "", "")
                    addField(sTname, "BGN_ORD_SCH_NM", "School Name", db_Alpha, 50, st_None, "", "", "")
                    addField(sTname, "BGN_ORD_SCH_STID", "State School ID", db_Alpha, 50, st_None, "", "", "")
                    addField(sTname, "BGN_ORD_SCH_ADDR1", "School Address 1", db_Alpha, 100, st_None, "", "", "")
                    addField(sTname, "BGN_ORD_SCH_ADDR2", "School Address 2", db_Alpha, 100, st_None, "", "", "")
                    addField(sTname, "BGN_ORD_SCH_CTY", "School City", db_Alpha, 50, st_None, "", "", "")
                    addField(sTname, "BGN_ORD_SCH_ST", "School State", db_Alpha, 50, st_None, "", "", "")
                    addField(sTname, "BGN_ORD_SCH_ZIPCD", "School ZipCode", db_Alpha, 10, st_None, "", "", "")
                    addField(sTname, "BGN_ORD_SCH_CTY", "School City", db_Alpha, 50, st_None, "", "", "")
                    addField(sTname, "BGN_ORD_SCH_CNTY", "School County", db_Alpha, 50, st_None, "", "", "")
                    addField(sTname, "BGN_ORD_SCH_CNTRY", "School Country", db_Alpha, 50, st_None, "", "", "")
                    addField(sTname, "BGN_ORD_SCH_PHN_NUM", "School Phone Number", db_Alpha, 50, st_None, "", "", "")
                    addField(sTname, "BGN_ORD_SCH_DIST_NM", "School District Name", db_Alpha, 50, st_None, "", "", "")
                    '
                    AddAlphaField("OCRD", "JC1_PORequired", "PO Required In QB", 1, "Y,N", "Yes, No", "Y")
                ElseIf UCase(sCompanyCustomized.Trim) = "LECO" Then

                    AddAlphaField("OITM", "ReplacedBy", "Replaced By", 50, "", "", "")
                ElseIf UCase(sCompanyCustomized.Trim) = "METALMAX" Then

                    addField("RDR1", "Inches", "Inches", db_Float, 15, st_Sum, "", "", "")
                    addField("RDR1", "Feet", "Feet", db_Float, 15, st_Sum, "", "", "")
                    addField("RDR1", "Pieces", "Pieces", db_Float, 15, st_Sum, "", "", "")
                    addField("ITT1", "Inches", "Inches", db_Float, 15, st_Sum, "", "", "")
                    addField("ITT1", "Feet", "Feet", db_Float, 15, st_Sum, "", "", "")
                    addField("ITT1", "Pieces", "Pieces", db_Float, 15, st_Sum, "", "", "")

                ElseIf UCase(sCompanyCustomized.Trim) = "ANDERSON" Then
                    'User Fields
                    addField("OITM", "JC1_RD_DoorWidth", "Rounded Width", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Quantity, "", "", "")
                    addField("OITM", "JC1_RD_DoorHeight", "Rounded Height", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Quantity, "", "", "")
                    AddAlphaField("OITM", "JC1_BD_BaseDoor", "Base Door Model", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_UC_3Trk", "3"" Track Up-Charge", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_UC_Panel", "Panel Up-Charge", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_UC_DEH", "DEH Charge", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_UC_ExtraStrut", "Extra Struts", 50, "", "", "")
                    addField("OITM", "JC1_UC_ExtraStrut_QTY", "Extra Struts Quantity", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Quantity, "", "", "")
                    AddAlphaField("OITM", "JC1_UC_Lift", "Lift Up-Charge", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_UC_AngleMount", "Angle Mount Charge", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_UC_OddWidth", "Odd Width Charge", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_UC_SolidShaft", "Solid Shaft Charge", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_UC_Spring", "Spring Cycle Upgrade", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_UC_Color", "Color Up-Charge", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_UG_Glass", "Glass Charge", 50, "", "", "")
                    addField("OITM", "JC1_UG_Glass_QTY", "Glass Quantity", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Quantity, "", "", "")
                    addField("OITM", "JC1_DI_SODiscount", "Sections Only Discount", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Percentage, "", "", "")
                    addField("OITM", "JC1_SAP_Price", "SAP Price Standalone", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Price, "", "", "")

                    'User Objects and Tables

                    sTname = "JC1_BASE_DOOR"
                    CreateTable(sTname, "Door Charges", SAPbobsCOM.BoUTBTableType.bott_MasterData)
                    sTname = "@" & sTname
                    sTname = "JC1_BASE_DOOR_Det"
                    CreateTable(sTname, "Door Charges Detail", SAPbobsCOM.BoUTBTableType.bott_MasterDataLines)
                    addField(sTname, "Price", "Price", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Price, "", "", "")
                    addField(sTname, "Width", "Width", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Quantity, "", "", "")
                    addField(sTname, "Height", "Height", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Quantity, "", "", "")

                    RegisterObject("JC1_BASE_DOOR", "JC1_BASE_DOOR", "JC1_BASE_DOOR", bott_MasterData, "JC1_BASE_DOOR_Det", "Name,Name", SAPbobsCOM.BoYesNoEnum.tYES, SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO, "", "", "", 0)
                    '
                    sTname = "JC1_UPCHARGE"
                    CreateTable(sTname, "Up Charges", SAPbobsCOM.BoUTBTableType.bott_MasterData)
                    sTname = "@" & sTname
                    sTname = "JC1_UPCHARGE_Det"
                    addField(sTname, "Price", "Price", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Price, "", "", "")
                    addField(sTname, "Width", "Width", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Quantity, "", "", "")
                    addField(sTname, "Height", "Height", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Quantity, "", "", "")
                    CreateTable(sTname, "Up Charges Detail", SAPbobsCOM.BoUTBTableType.bott_MasterDataLines)
                    sTname = "@" & sTname
                    RegisterObject("JC1_UPCHARGE", "JC1_UPCHARGE", "JC1_UPCHARGE", bott_MasterData, "JC1_UPCHARGE_Det", "Name,Name", SAPbobsCOM.BoYesNoEnum.tYES, SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO, "", "", "", 0)
                    '
                    sTname = "JC1_GLASS"
                    CreateTable(sTname, "Glass Charges", SAPbobsCOM.BoUTBTableType.bott_MasterData)
                    addField(sTname, "Price", "Price", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Price, "", "", "")
                    RegisterObject("JC1_GLASS", "JC1_GLASS", "JC1_GLASS", bott_MasterData, "", "Name,Name", SAPbobsCOM.BoYesNoEnum.tYES, SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO, "", "", "", 0)
                ElseIf sCompanyCustomized = "USTC" Then
                    addField("OITM", "SII_Width", "Width", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Quantity, "", "", "")
                    AddAlphaField("OITM", "SII_Pitch", "Pitch", 50, "", "", "")
                    addField("OITM", "SII_Length", "Length", db_Float, 15, SAPbobsCOM.BoFldSubTypes.st_Quantity, "", "", "")
                    AddAlphaField("OITM", "SII_DrawingNo", "Drawing", 50, "", "", "")
                    AddAlphaField("OITM", "SII_BackCover", "Back Cover", 50, "", "", "")
                    AddAlphaField("OITM", "SII_ToothCover", "Tooth Cover", 50, "", "", "")
                    AddAlphaField("OITM", "SII_Cord", "Cord", 50, "", "", "")
                    AddAlphaField("OITM", "SII_Material", "Material", 50, "", "", "")
                    AddAlphaField("OITM", "SII_BeltType", "Belt Type", 50, "", "", "")
                    AddAlphaField("OITM", "SII_SpecConfiguration", "Special Configuration", 50, "", "", "")
                ElseIf sCompanyCustomized = "RAZ" Then
                    AddAlphaField("OCRD", "JC1_SAPrice", "Price Standalone", 50, "", "", "")
                    AddAlphaField("OCRD", "JC1_MSRP", "MSRP", 50, "", "", "")
                    AddAlphaField("OCRD", "JC1_SAMSRP", "MSRP Standalone", 50, "", "", "")
                    AddAlphaField("OCRD", "JC1_Base", "Base", 50, "", "", "")
                    AddAlphaField("OCRD", "JC1_SABase", "Base Standalone", 50, "", "", "")
                    AddAlphaField("OCRD", "JC1_Custom", "Price Custom ", 50, "", "", "")
                    AddAlphaField("OCRD", "JC1_SACustom", "Price Custom Standalone", 50, "", "", "")
                    AddAlphaField("OITM", "JC1_CustomPrice", "Use Custom Price List?", 1, "Y,N", "Yes, No", "N")
                    AddAlphaField("RDR1", "ClientName", "Client Name", 50, "", "", "")
                    AddAlphaField("OWOR", "JC1_SmartPart", "Smart Part", 254, "", "", "")

                    sTname = "JC1_ENGINEER1"
                    CreateTable(sTname, "Engineering", SAPbobsCOM.BoUTBTableType.bott_Document)
                    AddAlphaField(sTname, "SmartPart", "Smart Part", 254, "", "", "")
                    RegisterObject("JC1_ENGINEER1", "JC1_ENGINEER1", "JC1_ENGINEER1", bott_Document, "", "U_SmartPart,SmartPart", SAPbobsCOM.BoYesNoEnum.tYES, SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO, "", "", "", 0)


                ElseIf sCompanyCustomized = "REMAX" Then
                    addField("OITM", "REM_MtrSqr", "", db_Float, 15, st_Rate, "", "", "")
                    AddAlphaField("OITM", "REM_GLGroup", "GL Group", 50, "", "", "")
                    addField("ITT1", "REM_CutQty", "Cut Qty", db_Numeric, 10, SAPbobsCOM.BoFldSubTypes.st_None, "", "", "")
                    addField("ITT1", "REM_CutLength", "Cut Length", db_Float, 10, SAPbobsCOM.BoFldSubTypes.st_None, "", "", "")
                    addField("ITT1", "REM_CutHeight", "Cut Height", db_Float, 10, SAPbobsCOM.BoFldSubTypes.st_None, "", "", "")
                    addField("ITT1", "REM_CutWidth", "Cut Width", db_Float, 10, SAPbobsCOM.BoFldSubTypes.st_None, "", "", "")
                    AddAlphaField("ITT1", "REM_HideProdOrder", "Hide Production Order", 1, "Y,N", "Yes, No", "N")
                    AddAlphaField("ITT1", "REM_ShowLoadMan", "Show on Load Manifest", 128, "", "", "")
                ElseIf sCompanyCustomized = "LUXWALL" Then
                    addField("RDR1", "JC1_Width", "Width", db_Float, 10, SAPbobsCOM.BoFldSubTypes.st_Measurement, "", "", "")
                    addField("RDR1", "JC1_Height", "Height", db_Float, 10, SAPbobsCOM.BoFldSubTypes.st_Measurement, "", "", "")
                    AddAlphaField("RDR1", "JC1_HT", "Heat Treat", 10, "HS,FT", "HS,FT", "")
                    AddAlphaField("RDR1", "JC1_HS", "Heat Soak", 10, "HS,FT", "HS,NoHS", "")
                    addField("RDR1", "JC1_SQFT", "Square Feet", db_Float, 10, SAPbobsCOM.BoFldSubTypes.st_Measurement, "", "", "")
                    addField("RDR1", "JC1_LF", "Linear Feet", db_Float, 10, SAPbobsCOM.BoFldSubTypes.st_Measurement, "", "", "")
                    addField("RDR1", "JC1_Aspect", "Aspect", db_Float, 10, SAPbobsCOM.BoFldSubTypes.st_Measurement, "", "", "")
                    AddAlphaField("RDR1", "JC1_DPRating", "DP Rating", 10, "DP30,DP40,DP50,DP60,DPundef", "DP30,DP40,DP50,DP60,DPundef", "")
                    addField("RDR1", "JC1_Thickness", "Thickness", db_Float, 10, SAPbobsCOM.BoFldSubTypes.st_Sum, "", "", "")
                    AddAlphaField("RDR1", "JC1_Symmetry", "Symmetry", 10, "Sym,Asym", "Sym,Asym", "")
                    AddAlphaField("RDR1", "JC1_CapLoc", "Cap Location", 10, "UL,UR,LL,LR", "UL,UR,LL,LR", "")
                    AddAlphaField("RDR1", "JC1_LogoC", "Logo Location (Customer)", 10, "UL,UR,LL,LR,NA", "UL,UR,LL,LR,NA", "")
                    AddAlphaField("RDR1", "JC1_LogoL", "Logo Location (Luxwall)", 10, "UL,UR,LL,LR,NA", "UL,UR,LL,LR,NA", "")
                    AddAlphaField("RDR1", "JC1_Tag", "Tag(Elevation-Location text)", 254, "", "", "")
                    AddAlphaField("RDR1", "JC1_CapType", "CapType", 254, "", "", "")
                End If

                UpdateOneConfigRec("_Version", sVersion, "Y")
                s = Today.ToString("yyyy-MM-dd hh:mm")
                UpdateOneConfigRec("_VersionUpdt", Today.ToString("yyyy-MM-dd hh:mm"), "Y")

                oApplication.SetStatusBarMessage("CIS Connector Upgrade Complete ", SAPbouiCOM.BoMessageTime.bmt_Long, False)

            End If

            LoadMenu("Menus.xml")


            Msg$ = "Class_New.0.6a"
            If UCase(sCompanyCustomized) = "ONRITE" Then
                'Do nothing
            Else
                'Turn off OnRite Menus
                Try

                    oMenu = oApplication.Menus.Item("43525")
                    oMenuItem = oMenu.SubMenus.Item("JC1_CIS_02")
                    oMenuItem.Enabled = False
                    oMenuItem = oMenu.SubMenus.Item("JC1_CIS_03")
                    oMenuItem.Enabled = False
                    oMenuItem = oMenu.SubMenus.Item("JC1_CIS_04")
                    oMenuItem.Enabled = False
                Catch ex As Exception

                End Try
            End If

            If UCase(sCompanyCustomized) = "ANDERSON" Then
                'Do nothing
            Else
                'Turn off ANDERSON Menus
                Try
                    oMenu = oApplication.Menus.Item("43525")
                    oMenuItem = oMenu.SubMenus.Item("JC1_CIS_11")
                    oMenuItem.Enabled = False
                Catch ex As Exception

                End Try

            End If

            If UCase(sIntegration) = "PROCESSFORCE" Then
                'Set up named query                
                iQCId = AddQueryCategory("z_PF_MFO")
                sQuery = GetMFO_SQL()
                AddQuery("Create Manufacturing Work Orders", sQuery, iQCId, False)

            Else
                'Turn off PROCESSFORCE Menus
                Try
                Catch ex As Exception
                    oMenu = oApplication.Menus.Item("4352")
                    oMenuItem = oMenu.SubMenus.Item("JC1_CIS_20")
                    oMenuItem.Enabled = False
                End Try
            End If

            If UCase(sIntegration) = "RAZ" Then
                'Do nothing
            Else
                'Turn off RAZ Menus
                Try
                Catch ex As Exception
                    oMenu = oApplication.Menus.Item("4352")
                    oMenuItem = oMenu.SubMenus.Item("JC1_CIS_21")
                    oMenuItem.Enabled = False
                End Try
            End If



            If bVndSmtPt = False Then
                'Turn Off Vendor Smart Part
                Try
                    oMenu = oApplication.Menus.Item("2048")
                    oMenuItem = oMenu.SubMenus.Item("JC1_CIS_08")
                    oMenuItem.Enabled = False
                Catch ex As Exception

                End Try
            End If

            '
            GetOneConfigRec("MngSerBt", sYN, sValue)
            ManageSerial = SAPbobsCOM.BoYesNoEnum.tNO
            ManageBatch = SAPbobsCOM.BoYesNoEnum.tNO
            If UCase(sValue.Trim) = "NONE" Then
                'Do nothing - neither serial or batch
            ElseIf UCase(sValue.Trim) = "SERIAL" Or sValue.Trim = "" Then
                ManageSerial = SAPbobsCOM.BoYesNoEnum.tYES
            ElseIf UCase(sValue.Trim) = "BATCH" Then
                ManageBatch = SAPbobsCOM.BoYesNoEnum.tYES
            End If

            Msg$ = "Class_New.0.7"

            clsORD.oOrd = Me


            Msg$ = "Class_New.0.8 - Testing CIS_API"
            oCIS_API = oCISDLL2.Init_CIS_API(oCompany)
            oCISDLL2.bSlsRepCk = bSlsRepCk


            oCISDLL2.CreateDiCurrency()


            oVersionResponse = oCIS_API.GetVersion()

            If oVersionResponse.success = False Then
                Dim ex As New Exception("CIS_API Connection failure. " & oVersionResponse.message)
                Throw ex
            End If

            If 1 = 2 Then
                Dim bFound As Boolean, nLength As Integer, reports As CIS_API.clsReportNameList, optionlist() As String

                reports = oCIS_API.GetReportNames(optionlist)

                bFound = oCISDLL2.GetQuoteReport(10002, "CUSTOMERQUOTE", arBytes)
                nLength = arBytes.Length

            End If

            'oApplication.SetStatusBarMessage("CIS Connector Configuration Complete ", SAPbouiCOM.BoMessageTime.bmt_Long, False)

            Msg$ = "Class_New.0.9 - Sync Inventory"
            GetOneConfigRec("CISSynch", sYN, sLastUpdate)
            If sLastUpdate = "PROCESSING" Then
                'Skip - already in Process
            ElseIf sYN = "Y" Then
                oApplication.SetStatusBarMessage("CIS Connector Synchronizing Items", SAPbouiCOM.BoMessageTime.bmt_Long, False)
                UpdateOneConfigRec("CISSynch", "PROCESSING", "N")
                SyncItemMaster(sLastUpdate)
                SyncResources(sLastUpdate)
                SyncStages(sLastUpdate)

                If sLastUpdate.Trim = "" Or UCase(sLastUpdate.Trim) = "ALL" Then
                    sYN = "N"
                Else
                    sYN = "N"
                End If
                UpdateOneConfigRec("CISSynch", Now.ToString("yyyy-MM-dd"), sYN)
            End If

            Msg$ = "Class_New.0.10 - Configure Menu"
            '
            'ConfigureMenu()



            Msg$ = "Class_New.0.11 - Sync BP's"
            GetOneConfigRec("CISSynBP", sYN, sLastUpdate)
            If sYN = "Y" Then
                UpdateOneConfigRec("CISSynBP", "PROCESSING", "N")

                GetOneConfigRec("CISSynST", sYN, sValue)

                Msg$ = "Class_New.0.11.1 - Sync Dealers's"
                oApplication.SetStatusBarMessage("CIS Connector Synchronizing Dealers", SAPbouiCOM.BoMessageTime.bmt_Long, False)
                SyncDealers(sLastUpdate, sYN)


                oApplication.SetStatusBarMessage("CIS Connector Synchronizing Customers", SAPbouiCOM.BoMessageTime.bmt_Long, False)
                SyncBP(sLastUpdate, sYN)

                'If sLastUpdate.Trim = "" Or UCase(sLastUpdate.Trim) = "ALL" Then
                '    sYN = "N"
                'Else
                '    sYN = ""
                'End If
                sYN = "N"
                UpdateOneConfigRec("CISSynBP", Now.ToString("yyyy-MM-dd"), sYN)
            End If

            Msg$ = "Class_New.0.12"

            B1Synch()


            oApplication.SetStatusBarMessage("CIS Connector Initialized ", SAPbouiCOM.BoMessageTime.bmt_Medium, False)

        Catch ex As Exception
            s = ex.StackTrace
            oApplication.SetStatusBarMessage("CIS Initialization Error. " & Msg$ & " " & ex.Message & " " & s, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            End

        End Try

    End Sub
    Private Function AddQueryCategory(ByVal sCategoryName As String) As Integer
        Dim oQ As SAPbobsCOM.QueryCategories, ID As Integer
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sCode As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        oQ = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oQueryCategories)


        sSQL = "SELECT ""CategoryId"" FROM OQCN WHERE ""CatName"" = " & EnQuote(sCategoryName)
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            oQ.Browser.Recordset = rs
            oQ.Browser.MoveFirst()
            sCode = oQ.Code
            ReleaseMDObject(oQ)
            ReleaseMDObject(rs)
            Return sCode

        Else

            oQ.Name = sCategoryName
            Try
                oQ.Add()
                ID = oCompany.GetNewObjectKey
                ReleaseMDObject(oQ)
                Return ID
            Catch
                Dim ex As New Exception("AddQueryCategory Failed")
                Throw ex
            End Try

        End If

        ReleaseMDObject(oQ)
        ReleaseMDObject(rs)


    End Function
    Private Function AddQuery(ByVal sQname As String, ByVal sQuery As String, ByVal iQCId As Integer, ByVal bReplace As Boolean) As Long

        Dim oUQ As SAPbobsCOM.UserQueries, iRet As Integer, lQueryId As Long
        Dim oFS As SAPbobsCOM.FormattedSearches, arS() As String, ierr As Integer, serr As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        ReDim arS(1)

        oUQ = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserQueries)
        oFS = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oFormattedSearches)

        sSQL = "Select ""IntrnalKey"" FROM OUQR WHERE ""QName"" = " + EnQuote(sQname) + " And ""QCategory"" = " + EnNumber(iQCId)
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            If bReplace Then
                'overwrite the query
                lQueryId = rs.Fields.Item(0).Value
                oUQ.Browser.Recordset = rs
                oUQ.Query = sQuery
                iRet = oUQ.Update()
                If iRet <> 0 Then
                    oCompany.GetLastError(ierr, serr)
                    Dim ex As New Exception("Query Update Failed: " + sQname + " " + serr)
                    Throw ex
                End If
            Else
                'Just leave the query - do not overwrite
            End If

        Else
            'Create query
            oUQ.QueryDescription = sQname
            oUQ.QueryCategory = iQCId
            oUQ.Query = sQuery
            iRet = oUQ.Add()
            If iRet <> 0 Then
                oCompany.GetLastError(ierr, serr)
                Dim ex As New Exception("Query Add Failed: " + sQname + " " + serr)
                Throw ex
            Else
                Dim s As String = oCompany.GetNewObjectKey
                arS = s.Split(Chr(9))
                lQueryId = CLng(arS(0))


            End If
        End If



        ReleaseMDObject(oUQ)
        ReleaseMDObject(rs)



        Return lQueryId


    End Function


    Function EnQuote(ByVal s As String) As String

        Dim strTemp As String

        strTemp = Chr(39) + Trim$(s) + Chr(39)

        EnQuote = strTemp

    End Function
    Function EnNumber(ByVal InNumber) As String

        If Not IsNumeric(InNumber) Then
            Call Err.Raise(vbObjectError, "EnNumber", "Error")
        End If


        EnNumber = Microsoft.VisualBasic.Format(InNumber, "")
    End Function

    Private Function GetMFO_SQL() As String
        Dim sSQL

        sSQL = "SELECT 'Y' ""Select"", T0.""DocNum"" ""Order"", T0.""DocEntry"" ""ID"", T0.""CardCode"" ""Customer"", T0.""CardName"" ""Name"", T0.""DocDate"" ""Date"", T0.""DocDueDate"" "
        sSQL &= " FROM ORDR T0 Where T0.""DocStatus"" = 'O' and T0.""Confirmed"" = 'Y'"
        sSQL &= " and Exists "
        sSQL &= " ( "
        sSQL &= " Select T1.""DocEntry"" "
        sSQL &= " from RDR1 T1  "
        sSQL &= " LEFT OUTER JOIN ""@CT_PF_MOR6""  T2  "
        sSQL &= " ON T2.""U_DocEntry"" = T1.""DocEntry""  AND T1.""LineNum"" = T2.""U_LineNo"" "
        sSQL &= " Where T1.""DocEntry"" = T0.""DocEntry"" and T1.""U_JC1CfgID""  <> '' and IFNULL(T2.""U_DocEntry"",0) = 0 "
        sSQL &= " ) "


        Return sSQL


    End Function

    Private Function CheckVat() As Boolean
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, bVat As Boolean

        rs = oCompany.GetBusinessObject(BoRecordset)

        'is this a VAT Tax localization?
        sSQL = "SELECT COUNT(*) FROM OVTG"
        rs.DoQuery(sSQL)
        If rs.Fields.Item(0).Value > 0 Then
            bVat = True
        Else
            bVat = False
        End If

        Return bVat
    End Function
    Private Sub ReTypeJC1Config()
        Dim Msg As String, oUT As SAPbobsCOM.UserTable, ierr, iret As Integer
        Dim serr As String, sCode, sName, sOnOff, sValue As String
        Dim oMainData As List(Of KeyValuePair(Of String, String)), arChildData1() As List(Of KeyValuePair(Of String, String)), sChild2 As String, arChildData2() As List(Of KeyValuePair(Of String, String))
        Dim OnePair As KeyValuePair(Of String, String), rs As SAPbobsCOM.Recordset, sSQL As String
        Dim OneConfig As OneConfig, bGotIt As Boolean, sOneLine, sTab, sPath, s As String
        Dim oUTMD As SAPbobsCOM.UserTablesMD, sr As StreamWriter

        Try

            Msg = "Class_New.0.4 - Upgrade Config Table"
            oCompany.StartTransaction()

            ExportJc1Config()

            'Drop Table
            oUTMD = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserTables)
            bGotIt = oUTMD.GetByKey("JC1_CONFIG")
            If bGotIt Then
                iret = oUTMD.Remove()
                If iret <> 0 Then
                    oCompany.GetLastError(ierr, serr)
                    Dim ex As New Exception("Error in ReTypeJC1Config - Removing JC1_CONFIG. " & serr)
                    Throw ex
                End If
            Else
                Dim ex As New Exception("Error in ReTypeJC1Config - Removing JC1_CONFIG - Not Found. ")
                Throw ex
            End If
            ReleaseMDObject(oUTMD)

            oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)

            oCompany.StartTransaction()

            'Add Table and Object
            CreateJC1_Config()

            RegisterObject("UDO_JC1_CONFIG", "JC1_CONFIG", "CIS Configuration", bott_MasterData, "", "U_OnOff, U_Value", SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tYES, SAPbobsCOM.BoYesNoEnum.tNO, "", "", "", 0)

            ImportJc1Config()

            oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)

        Catch ex As Exception
            Try
                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
            Catch
            End Try
            s = ex.Message & ex.StackTrace
            Dim ex1 As New Exception()
            Throw ex1

        End Try

    End Sub
    Private Sub ImportJc1Config(Optional sPath As String = "CISConfigValues.Txt")
        Dim sTab, sOneLine As String, sr As StreamReader, OneConfig As OneConfig
        Dim ar() As String
        Dim oMainData As List(Of KeyValuePair(Of String, String)), arChildData1() As List(Of KeyValuePair(Of String, String)), sChild2 As String, arChildData2() As List(Of KeyValuePair(Of String, String))


        sTab = Chr(9)
        sr = New StreamReader(sPath)

        Do Until sr.EndOfStream = True
            sOneLine = sr.ReadLine
            ar = sOneLine.Split(sTab)
            OneConfig = New OneConfig
            OneConfig.Code = ar(0).Trim
            OneConfig.Name = ar(1).Trim
            OneConfig.U_OnOff = ar(2).Trim
            OneConfig.U_Value = ar(3).Trim

            oMainData = New List(Of KeyValuePair(Of String, String))
            oMainData.Add(New KeyValuePair(Of String, String)("Code", OneConfig.Code))
            oMainData.Add(New KeyValuePair(Of String, String)("Name", OneConfig.Name))
            oMainData.Add(New KeyValuePair(Of String, String)("U_OnOff", OneConfig.U_OnOff))
            oMainData.Add(New KeyValuePair(Of String, String)("U_Value", OneConfig.U_Value))
            AddUDOData("UDO_JC1_CONFIG", oMainData, "", arChildData1, "", arChildData2)
        Loop

    End Sub


    Private Sub ExportJc1Config(Optional sPath As String = "CISConfigValues.Txt")
        Dim sTab, sOneLine, sSQL As String, OneConfig As OneConfig
        Dim swr As StreamWriter, rs As SAPbobsCOM.Recordset

        Try

            sTab = Chr(9)
            swr = New StreamWriter(sPath)

            'Save the values
            rs = oCompany.GetBusinessObject(BoRecordset)
            sSQL = "Select ""Code"", ""Name"", ""U_OnOff"",""U_Value"" from ""@JC1_CONFIG"""
            rs.DoQuery(sSQL)
            Do While Not rs.EoF

                OneConfig = New OneConfig
                OneConfig.Code = rs.Fields.Item(0).Value.ToString.Trim
                OneConfig.Name = rs.Fields.Item(1).Value.ToString.Trim
                OneConfig.U_OnOff = rs.Fields.Item(2).Value.ToString.Trim
                OneConfig.U_Value = rs.Fields.Item(3).Value.ToString.Trim

                sOneLine = OneConfig.Code.Trim & sTab & OneConfig.Name & sTab & OneConfig.U_OnOff & sTab & OneConfig.U_Value
                swr.WriteLine(sOneLine)

                rs.MoveNext()
            Loop



        Catch ex As Exception
            Dim ex1 As New Exception(ex.Message & " " & ex.StackTrace)
            Throw ex1
        Finally
            ReleaseMDObject(rs)
            Try
                swr.Close()
            Catch
            End Try

        End Try

    End Sub
    Private Sub CreateJC1_Config()

        sTname = "JC1_CONFIG"

        CreateTable(sTname, "B1 Configurator Setup", SAPbobsCOM.BoUTBTableType.bott_NoObject)


        AddAlphaField("@" + sTname, "OnOff", "On/Off", 1, "Y,N", "Yes, No", "N")
        AddAlphaField("@" + sTname, "Value", "Value", 254)


    End Sub

    Private Sub CreateJC1_SERIALNBR()

        sTname = "JC1_SERIALNBR"

        CreateTable(sTname, "CIS Serial Numbers", SAPbobsCOM.BoUTBTableType.bott_NoObject)
        AddAlphaField("@" + sTname, "OnOff", "On/Off", 1, "Y,N", "Yes, No", "N")
        AddAlphaField("@" + sTname, "Value", "Value", 254)


    End Sub
    Private Sub SyncDealers(sUpdateDate As String, sUpdateShipTo As String)
        Dim rs As SAPbobsCOM.Recordset, sSQL, sCardCode, sMSG As String
        Dim Command1 As New System.Data.SqlClient.SqlCommand
        Dim l As Long
        Try


            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            'Insert or update the Business Partners in CIS
            sSQL = "  Select ""CardCode"" from OCRD Where ""CardType"" = 'C' and ""U_JC1_CISSynch"" = 'D'"

            If IsDate(sUpdateDate.Trim) Then
                sSQL &= " and ((""UpdateDate"" >= '" & sUpdateDate & "') or (""UpdateDate"" is null and ""CreateDate"" >= '" & sUpdateDate & "'))"

            ElseIf UCase(sUpdateDate).Trim = "ALL_DEALER" Then
                Exit Sub
            End If
            rs.DoQuery(sSQL)

            Do While Not rs.EoF
                l += 1
                If l Mod 1000 = 0 Then
                    sMSG = "CIS SyncDealers Processed: " & l.ToString
                    oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                End If
                sCardCode = rs.Fields.Item(0).Value
                Try
                    oCISDLL2.HandleOneDealer(sCardCode, sUpdateShipTo, oCompany)
                Catch ex As Exception
                    sMSG = "Error in HandleOneDealer " & sCardCode & " " & l.ToString & " " & ex.Message & " " & Now.ToString("yyy-MM-dd HH:mm:ss")
                    oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                End Try

                rs.MoveNext()
            Loop



        Catch ex As Exception
            sMSG = "Error in SyncDealers " & ex.Message & " " & Now.ToString("yyy-MM-dd HH:mm:ss") & " CardCode: " & sCardCode
            Dim ex1 As New Exception(sMSG)
            Throw ex1
        End Try

    End Sub
    Private Sub SyncBP(sUpdateDate As String, sUpdateShipTo As String)
        Dim rs As SAPbobsCOM.Recordset, sSQL, sCardCode, sMSG, sErrMsg As String
        Dim Command1 As New System.Data.SqlClient.SqlCommand
        Dim l As Long, bAll, bAllDealer, bAllBlank As Boolean, sSynchFlag As String, oOCRD As SAPbobsCOM.BusinessPartners
        Dim iRet, iErr As Integer, sErr As String, bFound As String

        Try

            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


            If UCase(sUpdateDate).Trim = "ALL" Then
                sUpdateDate = ""
                bAll = True
            ElseIf UCase(sUpdateDate).Trim = "ALLBLANK" Then
                bAll = True
                bAllBlank = True
            End If

            If UCase(sUpdateDate).Trim = "ALL_DEALER" Then
                sUpdateDate = ""
                bAllDealer = True
            Else
                bAllDealer = False
            End If

            'Insert or update the Business Partners in CIS
            sSQL = "  Select ""CardCode"", ""U_JC1_CISSynch"" from OCRD  "

            If bLeads = False Then
                sSQL &= " Where ""CardType"" = 'C'"
            Else
                sSQL &= " Where (""CardType"" = 'C' or ""CardType"" = 'L') "
            End If

            sSQL &= " and ""validFor"" = 'Y' "
            '"CISSynLd"
            If bAll Then
                'All Customers that have blank U_JC1_CISSynch
                If bAllBlank Then
                    If bHANA Then
                        sSQL &= " and IFNULL(""U_JC1_CISSynch"",'') = ''"
                    Else
                        sSQL &= " and ISNULL(""U_JC1_CISSynch"",'') = ''"
                    End If
                Else
                    'All Customers that are not explicitly exlcuded
                    If bHANA Then
                        sSQL &= " and (IFNULL(""U_JC1_CISSynch"",'') <> 'N'  and IFNULL(""U_JC1_CISSynch"",'') <> 'D') "
                    Else
                        sSQL &= " and (ISNULL(""U_JC1_CISSynch"",'') <> 'N'  and ISNULL(""U_JC1_CISSynch"",'') <> 'D') "
                    End If
                End If
            ElseIf bAllDealer Then
                'Set them all to "D"
                sSQL &= "  ORDER BY ""CardCode"" desc"
            Else
                'Only Customers that are explicitly marked as CIS Customers
                sSQL &= " and ""U_JC1_CISSynch"" = 'C'"
            End If


            If IsDate(sUpdateDate) Then
                sSQL &= " and ((""UpdateDate"" >= '" & sUpdateDate & "') or (""UpdateDate"" is null and ""CreateDate"" >= '" & sUpdateDate & "'))"
            End If
            rs.DoQuery(sSQL)
            Do While Not rs.EoF
                sCardCode = rs.Fields.Item(0).Value
                sSynchFlag = rs.Fields.Item(1).Value
                l += 1
                If l Mod 1000 = 0 Then
                    sMSG = "CIS SyncBP Processed: " & l.ToString
                    oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                End If
                Try
                    If bAllDealer = False Then

                        oCISDLL2.HandleOneBP(sCardCode, sUpdateShipTo, oCompany, "0", sErrMsg)
                        If sErrMsg.Trim <> "" Then
                            oApplication.SetStatusBarMessage(sErrMsg, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                        End If
                    End If
                Catch ex As Exception
                    sMSG = "Error in HandleOneBP " & sCardCode & " " & l.ToString & " " & ex.Message & " " & Now.ToString("yyy-MM-dd HH:mm:ss")
                    oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                    GoTo MoveNext
                End Try

                If bAll Then
                    If sSynchFlag.Trim = "C" Then
                        'do nothing
                    Else
                        oOCRD = oCompany.GetBusinessObject(oBusinessPartners)
                        bFound = oOCRD.GetByKey(sCardCode)
                        If bFound = False Then
                            oApplication.SetStatusBarMessage("Error in SyncBP Not Found. " & sCardCode, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                        End If

                        oOCRD.UserFields.Fields.Item("U_JC1_CISSynch").Value = "C"
                        iRet = oOCRD.Update()
                        If iRet <> 0 Then
                            oCompany.GetLastError(iErr, sErr)
                            oApplication.SetStatusBarMessage("Error in SyncBP. " & sCardCode & " " & sErr, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                        End If
                    End If
                ElseIf bAllDealer Then
                    oOCRD = oCompany.GetBusinessObject(oBusinessPartners)
                    bFound = oOCRD.GetByKey(sCardCode)
                    If bFound = False Then
                        oApplication.SetStatusBarMessage("Error in SyncBP Not Found. " & sCardCode, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                    End If

                    oOCRD.UserFields.Fields.Item("U_JC1_CISSynch").Value = "D"
                    iRet = oOCRD.Update()
                    If iRet <> 0 Then
                        oCompany.GetLastError(iErr, sErr)
                        oApplication.SetStatusBarMessage("Error in SyncBP. " & sCardCode & " " & sErr, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                    End If

                End If
MoveNext:

                rs.MoveNext()
            Loop



        Catch ex As Exception
            sMSG = "Error in SyncBP " & ex.Message & " " & Now.ToString("yyy-MM-dd HH:mm:ss") & " CardCode: " & sCardCode
            Dim ex1 As New Exception(sMSG)
            Throw ex1
        End Try

    End Sub
    Private Function CISItemQuery(oCIS_API As CIS_API.CIS_API5, sKey As String, ByRef oAggregates() As CIS_API.clsAggregate, ByRef IDList() As CIS_API.clsAggIdentifier, Optional FilterType As CIS_API.AggFilterType = CIS_API.AggFilterType.Name, Optional sColumn As String = "NAME") As Boolean
        Dim qryInput As New CIS_API.clsAggQueryInput
        Dim FilterList(0) As CIS_API.clsAggFilter
        Dim oqryResponse As CIS_API.clsAggQueryResponse
        Dim oAggregate As New CIS_API.clsAggregate

        ReDim oAggregates(0)
        oAggregates(0) = oAggregate

        FilterList(0) = New CIS_API.clsAggFilter
        FilterList(0).FilterType = FilterType
        FilterList(0).Oper = CIS_API.AggQueryOp.EQ
        FilterList(0).Column = sColumn
        FilterList(0).Value = sKey
        qryInput.FilterList = FilterList


        oqryResponse = oCIS_API.QueryAggregates(qryInput, Nothing)

        If oqryResponse.success = False Then
            Dim ex As New Exception("Error in CISItemQuery. " & oqryResponse.message, Nothing)
            Throw ex
        Else
            If oqryResponse.Count = 0 Then
                Return False
            Else
                IDList = oqryResponse.IDList
                oAggregates = oqryResponse.AggregateList
                Return True
            End If
        End If

    End Function
    Private Function CISCustomerQuery(oCIS_API As CIS_API.CIS_API5, sCustID As String, ByRef oCustomer As CIS_API.clsCustomer) As Boolean
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CIS_API.clsLocationFilter
        Dim s As String
        Dim oqryResponse As CIS_API.clsCustomerQueryResponse


        Try


            FilterList(0) = New CIS_API.clsLocationFilter
            FilterList(0).Field = CIS_API.LocationField.CUSTNUMBER
            FilterList(0).PredValue = sCustID
            FilterList(0).Relation = CIS_API.QueryRelation.EQ
            qryInput.FilterList = FilterList
            oqryResponse = oCIS_API.QueryCustomers(qryInput, Nothing)
            If oqryResponse.success = True Then
                If oqryResponse.NumberFound > 0 Then
                    oCustomer = oqryResponse.Customers(0)
                    s = oCustomer.Name
                    s = oCustomer.CustomerNumber
                Else
                    Return False
                End If
                Return True
            Else
                Return False
            End If


        Catch ex As Exception
            s = "CISCustomerQuery " & ex.Message
            Dim ex1 As New Exception(s)
            Throw ex1

        End Try

    End Function
    Private Sub HandleShipToRecordSet(oDBDS As SAPbouiCOM.DBDataSource, oDBDS2 As SAPbouiCOM.DBDataSource, sCardCode As String, sCISCustid As String)
        Dim i As Integer, oShipTo As CIS_API.clsShipTo
        Dim oCreateShipToResponse As CIS_API.clsCreateShipToResponse
        Dim oGetShipToResponse As CIS_API.clsGetShipToResponse
        Dim sShipToID As String, oUpdateShipToResponse As CIS_API.clsUpdateShipToResponse
        Dim iErr, iRet As Integer, sErr, s, sAdresType
        Dim sSQL, sAddressName As String

        Try



            For i = 0 To oDBDS2.Size - 1

                sAdresType = oDBDS2.GetValue("AdresType", i)
                If sAdresType.trim = "S" Then

                    sAddressName = oDBDS2.GetValue("Address", i)

                    sShipToID = CISShipToQuery(oCIS_API, sCISCustid, sAddressName)

                    If sShipToID.Trim <> "" Then

                        'Update Existing
                        oGetShipToResponse = oCIS_API.GetShipTo(sShipToID, Nothing)
                        oShipTo = oGetShipToResponse.ShipTo
                        CISShipToFieldsRecordset(oShipTo, oDBDS, oDBDS2, sCISCustid, i)
                        oUpdateShipToResponse = oCIS_API.UpdateShipTo(oShipTo, Nothing)
                        If oUpdateShipToResponse.success = True Then
                            'OK - Do Nothing
                        Else
                            Dim ex As New Exception("HandleShipToRecordSet: Failed to update ShipTo for Customer" & sCardCode & " " & oUpdateShipToResponse.message)
                            Throw ex
                        End If


                    Else

                        'AddNew
                        oShipTo = New CIS_API.clsShipTo
                        CISShipToFieldsRecordset(oShipTo, oDBDS, oDBDS2, sCISCustid, i)
                        oCreateShipToResponse = oCIS_API.CreateShipTo(oShipTo, Nothing)
                        If oCreateShipToResponse.success = True Then
                            sShipToID = oCreateShipToResponse.ShipToId
                            'oBP.Addresses.UserFields.Fields.Item("U_JC1_CIS_ID").Value = sShipToID
                            'iRet = oBP.Update()
                            'If iRet <> 0 Then
                            ' oCompany.GetLastError(iErr, sErr)
                            ' Dim ex As New Exception(sErr)
                            ' Throw ex
                            'End If
                            '
                        Else

                            Dim ex As New Exception("HandleShipToRecordSet: Failed to add ShipTo for Customer" & sCardCode & " " & oCreateShipToResponse.message)
                            Throw ex
                        End If


                    End If

                End If
            Next


            'Do While Not rs.EoF
            '    sAddressName = rs.Fields.Item("Address").Value
            '    sShipToID = CISShipToQuery(oCIS_API, sCISCustid, sAddressName)

            '    If sShipToID.Trim <> "" Then

            '        'Update Existing
            '        oGetShipToResponse = oCIS_API.GetShipTo(sShipToID)
            '        oShipTo = oGetShipToResponse.ShipTo
            '        CISShipToFieldsRecordset(oShipTo, oDBDS, oDBDS2, sCISCustid, i)
            '        oUpdateShipToResponse = oCIS_API.UpdateShipTo(oShipTo)
            '        If oUpdateShipToResponse.success = True Then
            '            'OK - Do Nothing
            '        Else
            '            Dim ex As New Exception("HandleShipToRecordSet: Failed to update ShipTo for Customer" & sCardCode & " " & oUpdateShipToResponse.message)
            '            Throw ex
            '        End If

            '    Else
            '        'AddNew
            '        oShipTo = New CIS_API.clsShipTo
            '        CISShipToFieldsRecordset(oShipTo, rs, rsBP, sCISCustid)
            '        oCreateShipToResponse = oCIS_API.CreateShipTo(oShipTo)
            '        If oCreateShipToResponse.success = True Then
            '            sShipToID = oCreateShipToResponse.ShipToId
            '            'oBP.Addresses.UserFields.Fields.Item("U_JC1_CIS_ID").Value = sShipToID
            '            'iRet = oBP.Update()
            '            'If iRet <> 0 Then
            '            ' oCompany.GetLastError(iErr, sErr)
            '            ' Dim ex As New Exception(sErr)
            '            ' Throw ex
            '            'End If
            '            '
            '        Else

            '            Dim ex As New Exception("HandleShipToRecordSet: Failed to add ShipTo for Customer" & sCardCode & " " & oCreateShipToResponse.message)
            '            Throw ex
            '        End If

            '    End If


            '    rs.MoveNext()
            'Loop


        Catch ex As Exception
            Dim ex1 As New Exception("Error in HandleShipto. " & ex.Message)
            Throw ex1
        End Try

    End Sub
    Private Sub HandleShipTo(oBP As SAPbobsCOM.BusinessPartners, sCISCustId As String)
        Dim i As Integer, oShipTo As CIS_API.clsShipTo
        Dim oCreateShipToResponse As CIS_API.clsCreateShipToResponse
        Dim oGetShipToResponse As CIS_API.clsGetShipToResponse
        Dim sShipToID As String, oUpdateShipToResponse As CIS_API.clsUpdateShipToResponse
        Dim iErr, iRet As Integer, sErr, s, sMSG As String

        Try

            For i = 0 To oBP.Addresses.Count - 1
                oBP.Addresses.SetCurrentLine(i)
                If oBP.Addresses.AddressType = SAPbobsCOM.BoAddressType.bo_ShipTo Then

                    s = oBP.Addresses.AddressName
                    If s.Trim = "" Or IsNothing(oBP.Addresses.AddressName) Then
                        GoTo Next_For
                    End If

                    sShipToID = CISShipToQuery(oCIS_API, sCISCustId, oBP.Addresses.AddressName)

                    If sShipToID.Trim <> "" Then

                        'Update Existing
                        oGetShipToResponse = oCIS_API.GetShipTo(sShipToID, Nothing)
                        oShipTo = oGetShipToResponse.ShipTo
                        CISShipToFields(oShipTo, oBP, sCISCustId)
                        oUpdateShipToResponse = oCIS_API.UpdateShipTo(oShipTo, Nothing)
                        If oUpdateShipToResponse.success = True Then
                            'OK - Do Nothing
                        Else
                            sMSG = "Failed to update ShipTo for Customer" & oBP.CardCode & " " & oUpdateShipToResponse.message & " ShipToName: " & oShipTo.ShipName
                            oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                            'Dim ex As New Exception(sMSG)
                            'Throw ex
                        End If

                    Else
                        'AddNew
                        oShipTo = New CIS_API.clsShipTo
                        CISShipToFields(oShipTo, oBP, sCISCustId)
                        oCreateShipToResponse = oCIS_API.CreateShipTo(oShipTo, Nothing)
                        If oCreateShipToResponse.success = True Then
                            sShipToID = oCreateShipToResponse.ShipToId
                            'oBP.Addresses.UserFields.Fields.Item("U_JC1_CIS_ID").Value = sShipToID
                            'iRet = oBP.Update()
                            'If iRet <> 0 Then
                            '    oCompany.GetLastError(iErr, sErr)
                            '    Dim ex As New Exception(sErr)
                            '    Throw ex
                            'End If

                        Else
                            sMSG = "Failed to add ShipTo for Customer" & oBP.CardCode & " " & oCreateShipToResponse.message & " ShipToName: " & oShipTo.ShipName
                            oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                            'Dim ex As New Exception(sMSG)
                            'Throw ex
                        End If

                    End If

                End If
Next_For:

            Next

        Catch ex As Exception
            Dim ex1 As New Exception("Error in HandleShipto. " & ex.Message)
            Throw ex1
        End Try

    End Sub

    Private Function CISShipToQuery(oCIS_API As CIS_API.CIS_API5, sCISCustId As String, sShipTo As String) As String
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(1) As CIS_API.clsLocationFilter
        Dim s As String
        Dim oqryResponse As CIS_API.clsShipToQueryResponse, oShipTo As CIS_API.clsShipTo

        FilterList(0) = New CIS_API.clsLocationFilter

        FilterList(0).Field = CIS_API.LocationField.ENTITYID
        FilterList(0).PredValue = sCISCustId
        FilterList(0).Relation = CIS_API.QueryRelation.EQ

        FilterList(1) = New CIS_API.clsLocationFilter
        FilterList(1).Field = CIS_API.LocationField.NAME
        FilterList(1).PredValue = sShipTo
        FilterList(1).Relation = CIS_API.QueryRelation.EQ

        qryInput.FilterList = FilterList
        oqryResponse = oCIS_API.QueryShipTos(qryInput, Nothing)
        If oqryResponse.success = True Then
            If oqryResponse.NumberFound > 0 Then
                oShipTo = oqryResponse.ShipTos(0)
                s = oShipTo.ShipToId
            Else
                s = ""
            End If
        Else
            s = ""
        End If

        Return s
    End Function
    Private Sub CISShipToFieldsRecordset(oShipTo As CIS_API.clsShipTo, oDBDSBP As SAPbouiCOM.DBDataSource, oDBDS2 As SAPbouiCOM.DBDataSource, sCISCustId As String, i As Integer)

        oShipTo.EntityId = sCISCustId
        oShipTo.IsActive = True
        'oShipTo.IsDealer = False 

        If oDBDS2.GetValue("Address", 0) = oDBDSBP.GetValue("ShipToDef", 0) Then
            oShipTo.IsDefault = True
        Else
            oShipTo.IsDefault = False
        End If
        oShipTo.ShipAddress1 = oDBDS2.GetValue("Street", i)
        oShipTo.ShipAddress2 = oDBDS2.GetValue("Address2", i)
        'oShipTo.ShipAddress3 
        oShipTo.ShipCity = oDBDS2.GetValue("City", i)
        'oShipTo.ShipComment 
        oShipTo.ShipCompany = oDBDSBP.GetValue("CardName", 0)
        oShipTo.ShipContact = oDBDSBP.GetValue("CntctPrsn", 0)
        'oShipTo.ShipCountry = oBP.Addresses.Country
        'oShipTo.ShipEmail
        'oShipTo.ShipFax 
        oShipTo.ShipName = oDBDS2.GetValue("Address", i)
        'oShipTo.ShipPhone 
        oShipTo.ShipState = oDBDS2.GetValue("State", i)
        'oShipTo.ShipToId
        oShipTo.ShipZip = oDBDS2.GetValue("ZipCode", i)
        'oShipTo.TaxCode =oBP.Addresses.TaxCode()


    End Sub
    Private Sub CISShipToFields(oShipTo As CIS_API.clsShipTo, oBP As SAPbobsCOM.BusinessPartners, sCISCustId As String)

        oShipTo.EntityId = sCISCustId
        oShipTo.IsActive = True
        'oShipTo.IsDealer = False 
        If oBP.Addresses.AddressName = oBP.ShipToDefault Then
            oShipTo.IsDefault = True
        Else
            oShipTo.IsDefault = False
        End If
        oShipTo.ShipAddress1 = Left(ReplaceNull(oBP.Addresses.Street), 100)
        oShipTo.ShipAddress2 = Left(ReplaceNull(oBP.Addresses.Block), 100)
        'oShipTo.ShipAddress3 
        oShipTo.ShipCity = Left(ReplaceNull(oBP.Addresses.City), 50)
        'oShipTo.ShipComment 
        oShipTo.ShipCompany = Left(ReplaceNull(oBP.CardName), 100)
        oShipTo.ShipContact = Left(ReplaceNull(oBP.ContactPerson), 100)
        oShipTo.ShipCountry = oBP.Addresses.Country
        'oShipTo.ShipEmail
        'oShipTo.ShipFax 
        oShipTo.ShipName = Left(ReplaceNull(oBP.Addresses.AddressName), 100)
        'oShipTo.ShipPhone 
        oShipTo.ShipState = Left(ReplaceNull(oBP.Addresses.State), 50)
        'oShipTo.ShipToId
        oShipTo.ShipZip = Left(ReplaceNull(oBP.Addresses.ZipCode), 10)
        'oShipTo.TaxCode =oBP.Addresses.TaxCode()
        'lookup tax rate here.




    End Sub
    Private Function ReplaceNull(s As String) As String
        If IsNothing(s) Then
            Return ""
        Else : Return s.Trim
        End If

    End Function
    'Private Sub CISCustomerFieldsForm(ByRef oCustomer As CIS_API.clsCustomer, oForm As SAPbouiCOM.Form)
    '    Dim s As String, Frozen As SAPbobsCOM.BoYesNoEnum, bFirstBillTo As Boolean
    '    Dim Address As String, BillToBuildingFloorRoom As String, City As String, BillToState As String, MailZipCode As String, Country As String, FreeText As String, _
    '                                 ContactPerson As String, DiscountPercent As Double, EmailAddress As String, Fax As String, sFrozen As String, CardName As String, _
    '                                 Phone1 As String, ReferenceDetails As String, SalesPersonCode As Integer, ShippingType As Integer, ExternalReference2, ExternalReference3 As String
    '    Dim oMatrix As SAPbouiCOM.Matrix, i, j As Integer, oCel As SAPbouiCOM.Cell, qType As System.Type, sCurrency As String

    '    If UCase(sCompanyCustomized) = "ONRITE" Then

    '        Try
    '            ExternalReference2 = oForm.Items.Item("UF_021_3").Specific.Value.ToString.Trim
    '        Catch ex As Exception
    '            oApplication.SetStatusBarMessage("External Reference Not Found: " & "UF_021_3")
    '            ExternalReference2 = ""
    '        End Try


    '        Try
    '            ExternalReference2 = oForm.Items.Item("UF_021_3").Specific.Value.ToString.Trim
    '        Catch ex As Exception
    '            oApplication.SetStatusBarMessage("External Reference Not Found: " & "UF_021_3")
    '            ExternalReference2 = ""
    '        End Try

    '    Else

    '        ExternalReference2 = ""
    '        ExternalReference3 = ""

    '    End If


    '    oMatrix = oForm.Items.Item("69").Specific
    '    oMatrix.FlushToDataSource()


    '    i = oMatrix.Columns.Count
    '    For i = 1 To oMatrix.Columns.Count
    '        s = oMatrix.Columns.Item(i).UniqueID & " | " & oMatrix.Columns.Item(i).Title
    '        Debug.WriteLine(s)

    '    Next


    '    For i = 0 To oMatrix.RowCount - 1

    '        oCel = oMatrix.GetCellSpecific("2004", i)
    '        qType = oCel.GetType()
    '        s = qType.ToString()


    '        Select Case qType





    '        End Select

    '        For j = 1 To oMatrix.Columns.Count

    '            oCel = oMatrix.GetCellSpecific(0, i)



    '        Next

    '        oCel = oMatrix.GetCellSpecific(0, i)
    '        qType = oCel.GetType()

    '        ' oCel.Specific




    '    Next


    '    'Address = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("Address").Value
    '    'BillToBuildingFloorRoom = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("Building").Value
    '    'City = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("City").Value
    '    'BillToState = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("State1").Value
    '    'MailZipCode = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("MailZipCod").Value
    '    'Country = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("Country").Value
    '    'FreeText = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("Free_Text").Value.ToString.Trim
    '    'ContactPerson = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("CntctPrsn").Value
    '    'DiscountPercent = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("Discount").Value
    '    'EmailAddress = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("E_Mail").Value
    '    'Fax = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("Fax").Value
    '    'sFrozen = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("FrozenFor").Value
    '    'CardName = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("CardName").Value
    '    'Phone1 = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("Phone1").Value
    '    'ReferenceDetails = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("RefDetails").Value
    '    'SalesPersonCode = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("SlpCode").Value
    '    'ShippingType = oForm.Items.Item("").Specific.Value.ToString.Trim 'rs.Fields.Item("ShipType").Value

    '    If sFrozen = "Y" Then
    '        Frozen = SAPbobsCOM.BoYesNoEnum.tYES
    '    Else
    '        Frozen = SAPbobsCOM.BoYesNoEnum.tNO
    '    End If





    '    CISCustomerFieldsUpdate(oCustomer, Address, BillToBuildingFloorRoom, City, BillToState, MailZipCode, _
    '                            Country, FreeText, ContactPerson, DiscountPercent, EmailAddress, Fax, _
    '                            Frozen, CardName, Phone1, ReferenceDetails, SalesPersonCode, ShippingType, ExternalReference2, ExternalReference3)




    'End Sub
    'Private Sub CISCustomerFieldsRecordSet(ByRef oCustomer As CIS_API.clsCustomer, oDBDS As SAPbouiCOM.DBDataSource)
    '    Dim s As String, Frozen As SAPbobsCOM.BoYesNoEnum
    '    Dim Address As String, BillToBuildingFloorRoom As String, City As String, BillToState As String, MailZipCode As String, Country As String, FreeText As String, _
    '                                 ContactPerson As String, DiscountPercent As Double, EmailAddress As String, Fax As String, sFrozen As String, CardName As String, _
    '                                 Phone1 As String, ReferenceDetails As String, SalesPersonCode As Integer, ShippingType As Integer, ExternalReference2, ExternalReference3 As String, sCurrency As String

    '    If UCase(sCompanyCustomized) = "ONRITE" Then

    '        ExternalReference2 = oDBDS.GetValue("U_CON_SHPNOTE", 0)
    '        ExternalReference3 = oDBDS.GetValue("U_JC1_HidePrice", 0)
    '    Else

    '        ExternalReference2 = ""
    '        ExternalReference3 = ""
    '    End If



    '    Address = oDBDS.GetValue("Address", 0) 'rs.Fields.Item("Address").Value
    '    BillToBuildingFloorRoom = oDBDS.GetValue("Building", 0) 'rs.Fields.Item("Building").Value
    '    City = oDBDS.GetValue("City", 0) 'rs.Fields.Item("City").Value
    '    BillToState = oDBDS.GetValue("State1", 0) 'rs.Fields.Item("State1").Value
    '    MailZipCode = oDBDS.GetValue("MailZipCod", 0) 'rs.Fields.Item("MailZipCod").Value
    '    Country = oDBDS.GetValue("Country", 0) 'rs.Fields.Item("Country").Value
    '    FreeText = oDBDS.GetValue("Free_Text", 0) 'rs.Fields.Item("Free_Text").Value.ToString.Trim
    '    ContactPerson = oDBDS.GetValue("CntctPrsn", 0) 'rs.Fields.Item("CntctPrsn").Value
    '    DiscountPercent = oDBDS.GetValue("Discount", 0) 'rs.Fields.Item("Discount").Value
    '    EmailAddress = oDBDS.GetValue("E_Mail", 0) 'rs.Fields.Item("E_Mail").Value
    '    Fax = oDBDS.GetValue("Fax", 0) 'rs.Fields.Item("Fax").Value
    '    sFrozen = oDBDS.GetValue("FrozenFor", 0) 'rs.Fields.Item("FrozenFor").Value
    '    CardName = oDBDS.GetValue("CardName", 0) 'rs.Fields.Item("CardName").Value
    '    Phone1 = oDBDS.GetValue("Phone1", 0) 'rs.Fields.Item("Phone1").Value
    '    ReferenceDetails = oDBDS.GetValue("RefDetails", 0) 'rs.Fields.Item("RefDetails").Value
    '    SalesPersonCode = oDBDS.GetValue("SlpCode", 0) 'rs.Fields.Item("SlpCode").Value
    '    sCurrency = oDBDS.GetValue("Currency", 0)

    '    Try
    '        'ignore if blank
    '        ShippingType = oDBDS.GetValue("ShipType", 0) 'rs.Fields.Item("ShipType").Value
    '    Catch
    '        ShippingType = 0
    '    End Try


    '    If sFrozen = "Y" Then
    '        Frozen = SAPbobsCOM.BoYesNoEnum.tYES
    '    Else
    '        Frozen = SAPbobsCOM.BoYesNoEnum.tNO
    '    End If





    '    CISCustomerFieldsUpdate(oCustomer, Address, BillToBuildingFloorRoom, City, BillToState, MailZipCode, _
    '                            Country, FreeText, ContactPerson, DiscountPercent, EmailAddress, Fax, _
    '                            Frozen, CardName, Phone1, ReferenceDetails, SalesPersonCode, ShippingType, ExternalReference2, ExternalReference3, sCurrency)




    'End Sub
    'Private Sub CISCustomerFields(ByRef oCustomer As CIS_API.clsCustomer, oBP As SAPbobsCOM.BusinessPartners)
    '    Dim s As String
    '    Dim Address As String, BillToBuildingFloorRoom As String, City As String, BillToState As String, MailZipCode As String, Country As String, FreeText As String, _
    '                                 ContactPerson As String, DiscountPercent As Double, EmailAddress As String, Fax As String, Frozen As SAPbobsCOM.BoYesNoEnum, CardName As String, _
    '                                 Phone1 As String, ReferenceDetails As String, ShippingType As Integer, ExternalReference2, ExternalReference3, sCurrency As String

    '    If UCase(sCompanyCustomized) = "ONRITE" Then

    '        ExternalReference2 = oBP.UserFields.Fields.Item("U_CON_SHPNOTE").Value
    '        ExternalReference3 = oBP.UserFields.Fields.Item("U_JC1_HidePrice").Value
    '    Else

    '        ExternalReference2 = "" 'oBP.GroupCode 
    '        ExternalReference3 = ""
    '    End If


    '    oCustomer.Address1 = oBP.Address
    '    oCustomer.Address2 = oBP.BillToBuildingFloorRoom
    '    oCustomer.City = oBP.City
    '    oCustomer.State = oBP.BillToState
    '    oCustomer.Zip = oBP.MailZipCode
    '    oCustomer.Country = oBP.Country

    '    'oCustomer.Comment = oBP.FreeText

    '    oCustomer.Contact = oBP.ContactPerson
    '    'oCustomer.CSRId = OwnerIDNumber 
    '    'oCustomer.CustomerId 'Not Editable
    '    'oCustomer.CustomerNumber 'Not Editable
    '    'oCustomer.DealerId '?
    '    'oCustomer.DefaultLineItemAdjustment '?
    '    oCustomer.DiscountPct = oBP.DiscountPercent
    '    oCustomer.Email = oBP.EmailAddress
    '    'oCustomer.ExternalReference2 = '??
    '    oCustomer.Fax = oBP.Fax
    '    If oBP.Frozen = SAPbobsCOM.BoYesNoEnum.tYES Then
    '        oCustomer.IsActive = False
    '    Else
    '        oCustomer.IsActive = True
    '    End If
    '    oCustomer.Name = oBP.CardName
    '    oCustomer.Phone = oBP.Phone1
    '    oCustomer.Reference = oBP.ReferenceDetails '?
    '    oCustomer.SalesRepId = oBP.SalesPersonCode
    '    oCustomer.ExternalReference1 = oCISDLL2.GetShipName(oCompany, ShippingType)
    '    If sCurrency = "$" Then
    '        sCurrency = sDollarCurrency.Trim
    '    End If
    '    oCustomer.CurrencyLocale = sCurrency

    '    oCustomer.ExternalReference2 = ExternalReference2
    '    oCustomer.ExternalReference3 = ExternalReference3

    '    'CISCustomerFieldsUpdate(oCustomer, oBP.Address, oBP.BillToBuildingFloorRoom, oBP.City, oBP.BillToState, oBP.MailZipCode, oBP.Country, oBP.FreeText, oBP.ContactPerson, oBP.DiscountPercent, oBP.EmailAddress, oBP.Fax, oBP.Frozen, oBP.CardName, oBP.Phone1, oBP.ReferenceDetails, oBP.SalesPersonCode, oBP.ShippingType, ExternalReference2, ExternalReference3, oBP.Currency)

    'End Sub
    'Private Sub CISCustomerFieldsUpdate(ByRef oCustomer As CIS_API.clsCustomer, Address As String, BillToBuildingFloorRoom As String, City As String, BillToState As String, MailZipCode As String, Country As String, FreeText As String, _
    '                                 ContactPerson As String, DiscountPercent As Double, EmailAddress As String, Fax As String, Frozen As SAPbobsCOM.BoYesNoEnum, CardName As String, Phone1 As String, ReferenceDetails As String, _
    '                                 SalesPersonCode As Integer, ShippingType As Integer, ExternalReference2 As String, ExternalReference3 As String, sCurrency As String)
    '    Dim s As String

    '    oCustomer.Address1 = Address
    '    oCustomer.Address2 = BillToBuildingFloorRoom
    '    oCustomer.City = City
    '    oCustomer.State = BillToState
    '    oCustomer.Zip = MailZipCode
    '    oCustomer.Country = Country

    '    'oCustomer.Comment = FreeText

    '    oCustomer.Contact = ContactPerson
    '    'oCustomer.CSRId = OwnerIDNumber 
    '    'oCustomer.CustomerId 'Not Editable
    '    'oCustomer.CustomerNumber 'Not Editable
    '    'oCustomer.DealerId '?
    '    'oCustomer.DefaultLineItemAdjustment '?
    '    oCustomer.DiscountPct = DiscountPercent
    '    oCustomer.Email = EmailAddress
    '    'oCustomer.ExternalReference2 = '??
    '    oCustomer.Fax = Fax
    '    If Frozen = SAPbobsCOM.BoYesNoEnum.tYES Then
    '        oCustomer.IsActive = False
    '    Else
    '        oCustomer.IsActive = True
    '    End If
    '    oCustomer.Name = CardName
    '    oCustomer.Phone = Phone1
    '    oCustomer.Reference = ReferenceDetails '?
    '    oCustomer.SalesRepId = SalesPersonCode
    '    oCustomer.ExternalReference1 = oCISDLL2.GetShipName(oCompany, ShippingType)
    '    If sCurrency = "$" Then
    '        sCurrency = sDollarCurrency.Trim
    '    End If
    '    oCustomer.CurrencyLocale = sCurrency

    '    If UCase(sCompanyCustomized) = "ONRITE" Then

    '        oCustomer.ExternalReference2 = ExternalReference2
    '        oCustomer.ExternalReference3 = ExternalReference3


    '    End If

    'End Sub
    Private Function GetCurrency() As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sCurrency As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = " Select  "
        sSQL &= " Case "
        sSQL &= " when Substring(""CurrName"", 1, 2) = 'Ca' then 'CAD' "
        sSQL &= " when Substring(""CurrName"", 1, 2) = 'US' then 'USD' "
        sSQL &= " when Substring(""CurrName"", 1, 2) = 'AU' then 'AUD'"
        sSQL &= " when Substring(""CurrName"", 1, 2) = 'Ne' then 'NZD'"
        sSQL &= " else ""CurrCode"" "
        sSQL &= " End"
        sSQL &= " from OCRN "
        sSQL &= " Where ""CurrCode"" = '$'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sCurrency = rs.Fields.Item(0).Value
        Else
            sCurrency = "$"
        End If

        Return sCurrency

    End Function

    'Public Function GETUDOData(sUDO As String, sKeyField As String, sKey As String, ByRef oGeneralData As SAPbobsCOM.GeneralData, ByRef oGeneralService As SAPbobsCOM.GeneralService) As Boolean
    '    Dim oGeneralParams As SAPbobsCOM.GeneralDataParams
    '    Dim s As String
    '    Dim sCmp As SAPbobsCOM.CompanyService


    '    Try

    '        sCmp = oCompany.GetCompanyService

    '        'Get a handle to the UDO
    '        oGeneralService = sCmp.GetGeneralService(sUDO)

    '        'Get UDO record
    '        oGeneralParams = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams)
    '        oGeneralParams.SetProperty(sKeyField, sKey)
    '        Try

    '             oGeneralData = oGeneralService.

    '            oGeneralData = oGeneralService.GetByParams(oGeneralParams)
    '        Catch
    '            oGeneralService = sCmp.GetGeneralService(sUDO)
    '            oGeneralData = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData)
    '            Return False
    '        End Try




    '        Return True

    '    Catch ex As Exception
    '        s = ex.Message
    '        Throw ex
    '    End Try


    'End Function

    Private Sub AddUDOData(sMainUDO As String, oMainData As List(Of KeyValuePair(Of String, String)), sChild1 As String, arChildData1() As List(Of KeyValuePair(Of String, String)), sChild2 As String, arChildData2() As List(Of KeyValuePair(Of String, String)))


        Dim oGeneralService As SAPbobsCOM.GeneralService
        Dim oGeneralData As SAPbobsCOM.GeneralData
        Dim oChild As SAPbobsCOM.GeneralData
        Dim oChildren As SAPbobsCOM.GeneralDataCollection
        Dim List1 As List(Of KeyValuePair(Of String, String))
        Dim oGeneralParams As SAPbobsCOM.GeneralDataParams
        Dim oCompanyService As SAPbobsCOM.CompanyService

        Try



            'Get GeneralService (oCmpSrv is the CompanyService)
            oCompanyService = oCompany.GetCompanyService

            oGeneralService = oCompanyService.GetGeneralService(sMainUDO)

            'Create data for new row in main UDO
            oGeneralData = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData)



            For Each pair As KeyValuePair(Of String, String) In oMainData
                oGeneralData.SetProperty(pair.Key.ToString, pair.Value.ToString)
            Next

            'Handle Child Tables
            If sChild1.Trim <> "" Then
                oChildren = oGeneralData.Child(sChild1.Trim)


                'Create data for a row in the child table
                For Each List1 In arChildData1
                    oChild = oChildren.Add
                    For Each pair As KeyValuePair(Of String, String) In List1
                        oChild.SetProperty(pair.Key.ToString, pair.Value.ToString)

                    Next

                Next

            End If

            'Handle Child Tables
            If sChild2.Trim <> "" Then
                oChildren = oGeneralData.Child(sChild2.Trim)


                'Create data for a row in the child table
                For Each List1 In arChildData2
                    oChild = oChildren.Add
                    For Each pair As KeyValuePair(Of String, String) In List1
                        oChild.SetProperty(pair.Key.ToString, pair.Value.ToString)

                    Next

                Next

            End If

            'Add the new row, including children, to database
            oGeneralParams = oGeneralService.Add(oGeneralData)

        Catch ex As Exception
            Dim s As String = ex.Message
            Dim ex1 As New Exception("Error in AddUDOData: " & s)
            Throw ex1

        End Try


    End Sub
    Private Sub B1Synch()
        Dim sSQL, sItemCode, sDescr As String, dt As DataTable
        Dim response 'As com.decisiondesign.cisb1uat_dbserv.clsDataTableResponse
        Dim oRow As DataRow, bfound As Boolean, iRet, iErr As Integer, sErr As String
        Dim oItem As SAPbobsCOM.Items, sYN, sValue As String, dprice As Double, i As Integer

        Try

            GetOneConfigRec("B1Sych", sYN, sValue)

            If sYN <> "Y" Then
                Exit Sub
            End If

            oApplication.SetStatusBarMessage("CIS Connector CIS Items to B1", SAPbouiCOM.BoMessageTime.bmt_Long, False)

            'If sValue.Trim <> "" Then 'Must blank out date to get it to run again - prevents it from getting run inadvertently over and over
            '    'Exit Sub
            'Else
            If sValue.Trim = "Customers" Then 'To Force Customer synch then put "Customers" in value.
                oApplication.SetStatusBarMessage("CIS Connector CIS Customers to B1", SAPbouiCOM.BoMessageTime.bmt_Long, False)
                CISSynchCustomers()
            Else
                oApplication.SetStatusBarMessage("CIS Connector CIS Items to B1", SAPbouiCOM.BoMessageTime.bmt_Long, False)
                SynchAllItems()
            End If


            'UpdateOneConfigRec("B1Sych", Now.ToString("yyyy-MM-dd"), "N")

            oApplication.SetStatusBarMessage("Synchronizing CIS Data B1 Complete", SAPbouiCOM.BoMessageTime.bmt_Short, False)

        Catch ex As Exception

            oApplication.SetStatusBarMessage("Error in B1Synch. " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)

        End Try

    End Sub
    Private Sub CISSynchCustomers()
        Dim bFound As Boolean
        Dim sCardCode, sCardName, sErr, sCategory As String, i, iRet, iErr As Integer, oOCRD As SAPbobsCOM.BusinessPartners
        Dim IDList(), IDList2() As Integer, sKey As String
        Dim oCustomer As CIS_API.clsCustomer


        Try

            i = 0
            oApplication.SetStatusBarMessage("Synchronizing CIS Customers to B1", SAPbouiCOM.BoMessageTime.bmt_Medium, False)
            'bFound = CISItemQuery(oCIS_API, "0", oAggregates, IDList, CIS_API.AggFilterType.Type, "Type")

            bFound = oCISDLL2.CISCustomerQuery(oCIS_API, sKey, oCustomer, IDList, CIS_API.LocationField.ISACTIVE)

            If bFound = True Then


                For i = 0 To IDList.Length - 1

                    bFound = oCISDLL2.CISCustomerQuery(oCIS_API, IDList(i), oCustomer, IDList2, CIS_API.LocationField.ID)
                    If bFound = False Then
                        Dim ex As New Exception("Customer Not Found in CIS: " & IDList(i).ToString)
                        Throw ex
                    End If

                    sCardCode = oCustomer.CustomerNumber
                    If sCardCode.Trim = "" Then
                        GoTo Next_i
                    End If
                    sCardName = oCustomer.Name
                    oOCRD = oCompany.GetBusinessObject(oBusinessPartners)
                    bFound = oOCRD.GetByKey(sCardCode)
                    CISSyncShipTos(oOCRD, IDList(i))
                    If bFound = False Then
                        'Add New
                        oOCRD.CardCode = sCardCode
                        oOCRD.CardName = sCardName
                        iRet = oOCRD.Add()
                        If iRet <> 0 Then
                            oCompany.GetLastError(iErr, sErr)
                            Dim ex As New Exception(sErr)
                            Throw ex
                        End If
                        bFound = oOCRD.GetByKey(sCardCode)
                    Else
                        'Update
                        oOCRD.CardName = sCardName
                        iRet = oOCRD.Update()
                        If iRet <> 0 Then
                            oCompany.GetLastError(iErr, sErr)
                            Dim ex As New Exception(sErr)
                            Throw ex
                        End If
                    End If



Next_i:
                Next


            End If
            oApplication.SetStatusBarMessage("Synchronizing CIS Customers to B1 Complete. Count: " & i.ToString, SAPbouiCOM.BoMessageTime.bmt_Short, False)



        Catch ex As Exception
            Dim ex1 As New Exception("CISSynchCustomers: " & ex.Message & " Customer: " & sCardCode & " Count: " & i.ToString)
            Throw ex1

        End Try




    End Sub
    Private Sub CISSyncShipTos(oOCRD As SAPbobsCOM.BusinessPartners, iCustId As Integer)

        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CIS_API.clsLocationFilter
        Dim s, sShipToName As String, i, j As Integer
        Dim oqryResponse As CIS_API.clsShipToQueryResponse
        Dim oShipTo As CIS_API.clsShipTo, bFound As Boolean

        Try
            FilterList(0) = New CIS_API.clsLocationFilter
            FilterList(0).Field = CIS_API.LocationField.ENTITYID
            FilterList(0).PredValue = iCustId.ToString
            FilterList(0).Relation = CIS_API.QueryRelation.EQ
            qryInput.FilterList = FilterList
            oqryResponse = oCIS_API.QueryShipTos(qryInput, Nothing)
            If oqryResponse.success = True Then
                For i = 0 To oqryResponse.ShipTos.Length - 1

                    oShipTo = oqryResponse.ShipTos(i)
                    sShipToName = oShipTo.ShipName

                    'Does it exist on the BP Record now
                    bFound = CheckShipToExists(oOCRD, sShipToName)
                    'If not then set up a new line
                    If bFound = False Then
                        oOCRD.Addresses.SetCurrentLine(oOCRD.Addresses.Count - 1)
                        If oOCRD.Addresses.AddressName.Trim = "" Then
                            'Do nothing - this is the initial blank record
                            s = s
                        Else
                            'Add Another line for another one if needed
                            oOCRD.Addresses.Add()
                            oOCRD.Addresses.SetCurrentLine(oOCRD.Addresses.Count - 1)
                        End If
                        oOCRD.Addresses.AddressType = SAPbobsCOM.BoAddressType.bo_ShipTo
                    End If

                    oOCRD.Addresses.AddressName = sShipToName
                    oOCRD.Addresses.Street = oShipTo.ShipAddress1
                    oOCRD.Addresses.Block = oShipTo.ShipAddress2
                    oOCRD.Addresses.City = oShipTo.ShipCity
                    oOCRD.Addresses.State = oShipTo.ShipState
                    oOCRD.Addresses.ZipCode = oShipTo.ShipZip
                    oOCRD.Addresses.Country = oShipTo.ShipCountry
                Next


            Else
                Dim ex As New Exception(oqryResponse.message)
                Throw ex

            End If






        Catch ex As Exception
            s = "CISSyncShipTos: " & ex.Message
            Dim ex1 As New Exception(s)
            Throw ex1

        End Try



    End Sub
    Private Function CheckShipToExists(oOCRD As SAPbobsCOM.BusinessPartners, sShipToName As String)
        Dim bFound As Boolean, i As Integer

        bFound = False
        For i = 0 To oOCRD.Addresses.Count - 1

            oOCRD.Addresses.SetCurrentLine(i)
            If oOCRD.Addresses.AddressName.Trim = sShipToName.Trim And oOCRD.Addresses.AddressType = SAPbobsCOM.BoAddressType.bo_ShipTo Then
                bFound = True
                Exit For
            End If

        Next

        Return bFound

    End Function
    Private Sub CISSyncOneShipTo(oShipTo As CIS_API.clsShipTo)
        Dim sCardCode, sShipToID As String
        Dim oCustomer As CIS_API.clsCustomer

        'CIS_API.



        sCardCode = oCustomer.CustomerNumber





    End Sub
    Private Sub SynchAllItems()
        Dim oAggregates() As CIS_API.clsAggregate, oAggregate As CIS_API.clsAggregate, bFound As Boolean
        Dim sItemCode, sDescr, sErr, sCategory As String, i, iRet, iErr As Integer, oItem As SAPbobsCOM.Items, IDList() As CIS_API.clsAggIdentifier

        oApplication.SetStatusBarMessage("Synchronizing CIS Items to B1", SAPbouiCOM.BoMessageTime.bmt_Medium, False)

        bFound = CISItemQuery(oCIS_API, "0", oAggregates, IDList, CIS_API.AggFilterType.Type, "Type")
        If bFound = True Then
            CISSynchItems(IDList, oAggregates)
        End If

        bFound = CISItemQuery(oCIS_API, "1", oAggregates, IDList, CIS_API.AggFilterType.Type, "Type")
        If bFound = True Then
            CISSynchItems(IDList, oAggregates)
        End If

    End Sub
    Private Sub CISSynchItems(ByRef IDList() As CIS_API.clsAggIdentifier, ByRef oAggregates() As CIS_API.clsAggregate)
        Dim oAggregate As CIS_API.clsAggregate, bFound As Boolean
        Dim sItemCode, sDescr, sErr, sCategory As String, i, iRet, iErr As Integer, oItem As SAPbobsCOM.Items, IDList2() As CIS_API.clsAggIdentifier


        'oAggregate.Type = 

        Try

            i = 0

            oApplication.SetStatusBarMessage("Synchronizing CIS Items to B1", SAPbouiCOM.BoMessageTime.bmt_Medium, False)
            bFound = CISItemQuery(oCIS_API, "0", oAggregates, IDList, CIS_API.AggFilterType.Type, "Type")

            If bFound = True Then


                For i = 0 To IDList.Length - 1

                    bFound = CISItemQuery(oCIS_API, IDList(i).AggregateId, oAggregates, IDList2, CIS_API.AggFilterType.AggregateId, "AggregateId")
                    If bFound = False Then
                        Dim ex As New Exception("Item Not Found in CIS: " & IDList(i).AggregateId.ToString)
                        Throw ex
                    End If

                    sItemCode = oAggregates(0).ID
                    sDescr = oAggregates(0).Description
                    sCategory = oAggregates(0).Category
                    oItem = oCompany.GetBusinessObject(oItems)
                    bFound = oItem.GetByKey(sItemCode)
                    If bFound = False Then
                        If sCategory.Trim = Category_Resource Then
                            'Resource - Handle here if ever needed
                        Else

                            'Item
                            oItem.ItemCode = sItemCode
                            oItem.ItemName = Left(sDescr, 100) 'sDescr.Substring(1, 100)
                            oItem.SalesItem = SAPbobsCOM.BoYesNoEnum.tYES
                            oItem.PurchaseItem = SAPbobsCOM.BoYesNoEnum.tYES
                            oItem.InventoryItem = SAPbobsCOM.BoYesNoEnum.tNO
                            oItem.CostAccountingMethod = SAPbobsCOM.BoInventorySystem.bis_Standard
                            oItem.UserFields.Fields.Item("U_JC1Synch").Value = "N"
                            oItem.UserFields.Fields.Item("U_JC1_ItemType").Value = "1"
                            iRet = oItem.Add()
                            If iRet <> 0 Then
                                oCompany.GetLastError(iErr, sErr)
                                Dim ex As New Exception(sErr)
                                oApplication.SetStatusBarMessage("Synchronizing CIS Items Error. Item: " & " " & sItemCode.Trim & " " & sErr, SAPbouiCOM.BoMessageTime.bmt_Short, False)
                                'Throw ex
                            End If
                        End If


                    Else
                        'If sCategory.Trim = Category_Resource Then
                        '    'Resource - Handle here if ever needed
                        'Else
                        '    'Item
                        '    oItem.ItemName = sDescr
                        '    iRet = oItem.Update()
                        '    If iRet <> 0 Then
                        '        oCompany.GetLastError(iErr, sErr)
                        '        Dim ex As New Exception(sErr)
                        '        Throw ex
                        '    End If
                        'End If


                    End If
                Next


            End If
            oApplication.SetStatusBarMessage("Synchronizing CIS Items to B1 Complete. Count: " & i.ToString, SAPbouiCOM.BoMessageTime.bmt_Short, False)



        Catch ex As Exception
            Dim ex1 As New Exception("CISSynchItems: " & ex.Message & " Item: " & sItemCode & " Count: " & i.ToString)
            Throw ex1

        End Try




    End Sub
    Public Function Encrypt(ByVal sKey As String, ByVal pstrText As String) As String
        Dim pstrEncrKey As String = Left(sKey & "********", 8)
        Dim byKey() As Byte = {}
        Dim IV() As Byte = {18, 52, 86, 120, 144, 171, 205, 239}
        byKey = System.Text.Encoding.UTF8.GetBytes(pstrEncrKey.Substring(0, 8))
        Dim des As New DESCryptoServiceProvider()
        Dim inputByteArray() As Byte = Encoding.UTF8.GetBytes(pstrText)
        Dim ms As New MemoryStream()
        Dim cs As New CryptoStream(ms, des.CreateEncryptor(byKey, IV), CryptoStreamMode.Write)
        cs.Write(inputByteArray, 0, inputByteArray.Length)
        cs.FlushFinalBlock()
        Return Convert.ToBase64String(ms.ToArray())
    End Function
    Public Function Decrypt(ByVal sKey As String, ByVal pstrText As String) As String
        pstrText = pstrText.Replace(" ", "+")
        Dim pstrDecrKey As String = Left(sKey & "********", 8)
        Dim byKey() As Byte = {}
        Dim IV() As Byte = {18, 52, 86, 120, 144, 171, 205, 239}
        Dim inputByteArray(pstrText.Length) As Byte
        byKey = System.Text.Encoding.UTF8.GetBytes(pstrDecrKey.Substring(0, 8))
        Dim des As New DESCryptoServiceProvider()
        inputByteArray = Convert.FromBase64String(pstrText)
        Dim ms As New MemoryStream()
        Dim cs As New CryptoStream(ms, des.CreateDecryptor(byKey, IV), CryptoStreamMode.Write)
        cs.Write(inputByteArray, 0, inputByteArray.Length)
        cs.FlushFinalBlock()
        Dim encoding As New System.Text.UTF8Encoding
        Return encoding.GetString(ms.ToArray())
    End Function
    Private Function GetConnectionString() As String
        Dim sb As System.Text.StringBuilder, sTemp As String, sValue As String
        Dim sYN As String, strArray() As String, sMSG As String

        Try



            sMSG = "CIS Configuration needs setup! Use Setup Menu then restart addon."
            sb = New System.Text.StringBuilder

            GetOneConfigRec("Connect", sYN, sValue)
            sValue = PasswordDecription(sValue)
            If sValue.Trim = "" Then

                oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                oApplication.MessageBox(sMSG)
                Return ""
            End If


            strArray = sValue.Split(";")

            sb.Append("Data Source=")
            sTemp = strArray(0)
            sb.Append(sTemp)

            sb.Append(";Initial Catalog=")
            sTemp = strArray(1)
            sb.Append(sTemp)

            sb.Append(";User ID=")
            sTemp = strArray(2)
            sb.Append(sTemp)

            sb.Append(";Password=")
            sTemp = strArray(3)
            sb.Append(sTemp)


            Return sb.ToString


        Catch ex1 As Exception
            oApplication.SetStatusBarMessage(sMSG & " " & ex1.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            oApplication.MessageBox(sMSG)
            Return ""


        End Try

    End Function
    Private Sub UpdateItemMaster(Optional sUpdateDate As String = "")
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, iRet, iErr As Integer, sErr As String
        Dim Command1 As New System.Data.SqlClient.SqlCommand
        Dim oOITM As SAPbobsCOM.Items, sItemCode, sMSG As String

        Try



            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            oOITM = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems)
            sItemCode = ""

            'Insert the Items
            sSQL = "select * "
            sSQL &= " from OITM t1 "
            rs.DoQuery(sSQL)
            oOITM.Browser.Recordset = rs
            If rs.RecordCount > 0 Then
                Do While Not oOITM.Browser.EoF

                    sItemCode = oOITM.ItemCode
                    If oOITM.SalesItem <> SAPbobsCOM.BoYesNoEnum.tYES Then
                        oOITM.SalesItem = SAPbobsCOM.BoYesNoEnum.tYES
                        iRet = oOITM.Update()
                        If iRet <> 0 Then
                            oCompany.GetLastError(iErr, sErr)
                            Dim ex As New Exception(sErr)
                            'Throw ex
                        End If
                    End If


                    oOITM.Browser.MoveNext()
                Loop
            End If


        Catch ex As Exception
            Dim ex1 As New Exception("Error in UpdateItemMaster. " & sItemCode & " " & ex.Message)
            Throw ex1

        End Try


        'RefreshPriceList()

    End Sub
    Private Sub SyncItemMaster(Optional sUpdateDate As String = "")
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        Dim Command1 As New System.Data.SqlClient.SqlCommand
        Dim oOITM As SAPbobsCOM.Items, sItemCode, sMSG As String
        Dim FieldList As CIS_API.clsGetAggregateFieldsResponse
        Dim bAll As Boolean, iRet, iErr As Integer, sErr As String
        Dim iLimit As Integer, ar(), s As String, bNotInBom As Boolean
        Dim l As Long

        iLimit = 0
        Try

            Try
                ar = sUpdateDate.Split(";")
                If ar.Length > 1 Then
                    If IsNumeric(ar(1)) Then
                        iLimit = CInt(ar(1))
                    End If
                End If

            Catch
                'just continue with iLimit = 0
            End Try


            s = Left(sUpdateDate, 3)
            bAll = False
            bNotInBom = False
            If UCase(s) = "ALL" Then
                sUpdateDate = ""
                bAll = True
            ElseIf s = "NIB" Then
                bNotInBom = True
                sUpdateDate = ""
            End If


            FieldList = oCIS_API.GetAggregateFieldList()

            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            oOITM = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems)
            sItemCode = ""

            'Insert the Items

            sSQL &= "Select * from OITM  "
            If bNotInBom = True Then
                sSQL &= " where (""U_JC1_CISNotInBOM"" = 'Y')" '(IFNULL(""U_JC1_Inserted"",'N') = 'N')
            ElseIf bAll = False Then
                sSQL &= " where (""U_JC1Synch"" = 'Y')" ' or ""U_JC1Synch"" is null)"
                sSQL &= " and (""UpdateDate"" >= '" & sUpdateDate & "' or (""UpdateDate"" is null and ""CreateDate"" >= '" & sUpdateDate & "'))"
            ElseIf iLimit > 0 Then 'bAll = true
                If bHANA Then
                    sSQL &= " where  (IFNULL(""U_JC1_Inserted"",'N') = 'N') "
                Else
                    sSQL &= " where  (ISNULL(""U_JC1_Inserted"",'N') = 'N') "
                End If

            End If
            sSQL &= " Order By ""ItemCode"""
            'This syntax could be implemented in HANA if we ever needed to start over after a partial update.
            'Select * from ocrd ORDER BY "CardName" LIMIT 1000000 OFFSET 1000

            rs.DoQuery(sSQL)
            oOITM.Browser.Recordset = rs
            If rs.RecordCount > 0 Then
                Do While Not oOITM.Browser.EoF
                    l += 1
                    If l Mod 1000 = 0 Then
                        sMSG = "CIS SyncItemMaster Processed: " & l.ToString
                        oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, False)
                    End If

                    sItemCode = oOITM.ItemCode

                    Try
                        HandleOneItem(oOITM, FieldList)
                    Catch ex As Exception
                        sMSG = "Error in SyncItemMaster. Item: " & sItemCode & ex.Message
                        oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                    End Try

                    If bAll Then
                        If oOITM.UserFields.Fields.Item("U_JC1Synch").Value = "Y" And oOITM.UserFields.Fields.Item("U_JC1_Inserted").Value = "Y" Then
                            'do nothing
                        Else
                            oOITM.UserFields.Fields.Item("U_JC1Synch").Value = "Y"
                            oOITM.UserFields.Fields.Item("U_JC1_Inserted").Value = "Y"
                            iRet = oOITM.Update()
                            If iRet <> 0 Then
                                oCompany.GetLastError(iErr, sErr)
                                oApplication.SetStatusBarMessage("Error in SyncItemMaster. " & sItemCode & " " & sErr, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                            End If
                        End If
                    End If

next_Item:

                    oOITM.Browser.MoveNext()
                Loop
            End If


        Catch ex As Exception
            Dim ex1 As New Exception("Error in SyncItemMaster. " & sItemCode & " " & ex.Message & " " & ex.StackTrace)
            Throw ex1

        End Try


        'RefreshPriceList()

    End Sub
    Private Sub SyncStages(sUpdateDate As String)
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        Dim Command1 As New System.Data.SqlClient.SqlCommand
        Dim sMSG As String
        Dim sItemCode As String, sItemName As String

        Try


            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            sItemCode = ""


            If UCase(sUpdateDate).Trim = "ALL" Then
                sUpdateDate = ""
            End If

            'Insert the Items

            sSQL = "  Select ""Code"", ""Desc"" from ""ORST"" "
            'sSQL &= " Where (""UpdateDate"" >= '" & sUpdateDate & "' or (""UpdateDate"" is null and ""CreateDate"" >= '" & sUpdateDate & "'))"

            Try
                rs.DoQuery(sSQL)
            Catch
                Exit Sub 'will fail for earlier versions with no resource table
            End Try

            If rs.RecordCount > 0 Then
                Do While Not rs.EoF

                    sItemCode = rs.Fields.Item(0).Value
                    sItemName = rs.Fields.Item(1).Value

                    Try
                        HandleOneResourceStage(sItemCode, sItemName, CIS_API.AggregateType.Stage)
                    Catch ex As Exception
                        sMSG = "Error in SyncStages. " & sItemCode & ex.Message
                        oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                    End Try

                    rs.MoveNext()
                Loop
            End If


        Catch ex As Exception
            Dim ex1 As New Exception("Error in SyncStages. " & sItemCode & " " & ex.Message)
            Throw ex1

        End Try


        'RefreshPriceList()

    End Sub
    Private Sub SyncResources(Optional sUpdateDate As String = "")
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        Dim Command1 As New System.Data.SqlClient.SqlCommand
        Dim sMSG As String
        Dim sItemCode As String, sItemName As String

        Try


            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            sItemCode = ""


            If UCase(sUpdateDate).Trim = "ALL" Then
                sUpdateDate = ""
            End If

            'Insert the Items

            sSQL = "  Select ""ResCode"", ""VisResCode"" from ""ORSC"" "
            sSQL &= " Where (""UpdateDate"" >= '" & sUpdateDate & "' or (""UpdateDate"" is null and ""CreateDate"" >= '" & sUpdateDate & "'))"

            Try
                rs.DoQuery(sSQL)
            Catch
                Exit Sub 'will fail for earlier versions with no resource table
            End Try

            If rs.RecordCount > 0 Then
                Do While Not rs.EoF

                    sItemCode = rs.Fields.Item(0).Value
                    sItemName = rs.Fields.Item(1).Value

                    Try
                        HandleOneResourceStage(sItemCode, sItemName, CIS_API.AggregateType.Resource)
                    Catch ex As Exception
                        sMSG = "Error in SyncResources. " & sItemCode & ex.Message
                        oApplication.SetStatusBarMessage(sMSG, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                    End Try

                    rs.MoveNext()
                Loop
            End If


        Catch ex As Exception
            Dim ex1 As New Exception("Error in SyncResources. " & sItemCode & " " & ex.Message)
            Throw ex1

        End Try


        'RefreshPriceList()

    End Sub

    Private Function HandleOneItem(oItemSAP As SAPbobsCOM.Items, FieldList As CIS_API.clsGetAggregateFieldsResponse) As Boolean
        Dim bFound As Boolean
        Dim oAggregate, oAggregates() As CIS_API.clsAggregate
        Dim oCreateAggregateResponse As CIS_API.clsCreateAggregateResponse
        Dim oUpdateAggregateResponse As CIS_API.clsUpdateAggregateResponse
        Dim oUpdateAggregateInput As CIS_API.clsUpdateAggregateInput
        Dim IDList(0) As CIS_API.clsAggIdentifier, sMsg As String = ""

        Try

            'If oItemSAP.Valid = SAPbobsCOM.BoYesNoEnum.tNO Then
            '    'skip but return true
            '    Exit Function

            'End If


            sMsg = "1.0"

            bFound = CISItemQuery(oCIS_API, oItemSAP.ItemCode, oAggregates, IDList, CIS_API.AggFilterType.Name, "NAME")

            sMsg = "1.1"


            If bFound = True Then
                sMsg = "2.1"
                'Update
                oAggregate = oAggregates(0)
                If oAggregate.Type = CIS_API.AggregateType.Item Or oAggregate.Type = CIS_API.AggregateType.Segment Then
                    'No Problem
                Else
                    Dim ex As New Exception("Error Aggregate - Not Item or Segment in CIS! " & oItemSAP.ItemCode)
                    Throw ex
                End If
                CISItemFields(oAggregate, oItemSAP, FieldList, False)
                oUpdateAggregateInput = New CIS_API.clsUpdateAggregateInput
                oUpdateAggregateInput.Agg = oAggregate
                'oUpdateAggregateInput.ReplaceAll = False
                oUpdateAggregateResponse = oCIS_API.UpdateAggregate(oUpdateAggregateInput, Nothing)
                If oUpdateAggregateResponse.success = True Then
                    Return True
                Else
                    Dim ex As New Exception("Error Updating Aggregate " & oItemSAP.ItemCode & " " & oUpdateAggregateResponse.message)
                    Throw ex
                End If
            Else
                sMsg = "2.2"
                'Add
                oAggregate = New CIS_API.clsAggregate
                CISItemFields(oAggregate, oItemSAP, FieldList, True)
                'oAggregate.Type = CIS_API.AggregateType.Item

                oCreateAggregateResponse = oCIS_API.CreateAggregate(oAggregate, Nothing)
                sMsg = "2.3"
                If oCreateAggregateResponse.success = True Then
                    sMsg = "2.4"
                    Return True
                Else
                    sMsg = "2.5"
                    Dim ex As New Exception("Error Creating Aggregate " & oItemSAP.ItemCode & " " & oCreateAggregateResponse.message)
                    Throw ex
                End If

            End If


        Catch ex As Exception

            Dim ex1 As New Exception("Error in HandleOneItem. " & oItemSAP.ItemCode & " " & ex.Message & " " & sMsg)
            Throw ex1

        End Try

    End Function
    Private Sub CISItemFields(oAggregate As CIS_API.clsAggregate, oItemSAP As SAPbobsCOM.Items, FieldList As CIS_API.clsGetAggregateFieldsResponse, bAdd As Boolean) '
        Dim oItemsGroup As SAPbobsCOM.ItemGroups, ierr, iRet As Integer, serr As String, bFound As Boolean
        Dim sYN, sFieldName, sFieldNameB1, sValue As String
        Dim OneAggField As CIS_API.clsAggField
        Dim oFIELDDATA() As CIS_API.T_FIELDDATA
        Dim OneExtraField As CIS_API.T_FIELDDATA, iItemType As Integer, sStandAlone As String
        Dim bFrozenOrInvalid, bCanBeAdjusted As Boolean
        Dim sUseExternalData As String

        Try

            oItemsGroup = oCompany.GetBusinessObject(oItemGroups)
            bFound = oItemsGroup.GetByKey(oItemSAP.ItemsGroupCode)
            If bFound = False Then
                Dim ex As New Exception("CISItemFields Item Group not found for Code:" & oItemSAP.ItemsGroupCode.ToString)
                Throw ex
            End If

            oAggregate.ID = oItemSAP.ItemCode
            If oItemSAP.ItemName.Trim = "" Then
                oAggregate.Description = oItemSAP.ItemCode
            Else
                oAggregate.Description = oItemSAP.ItemName
            End If
            oAggregate.Type = CIS_API.AggregateType.Item

            If bVndMkBuy Then
                'This is for Evenlite/H3 only for now.
                Try
                    oAggregate.Details = oItemSAP.ItemName
                Catch ex As Exception

                End Try
            Else
                Try
                    oAggregate.Details = oItemSAP.UserFields.Fields.Item("U_JC1_SPSegDesc").Value
                Catch ex As Exception
                    'no problem just skip
                End Try
            End If

            'Handle Item Type - Always 1 unless 2 (segment)
            Try
                iItemType = oItemSAP.UserFields.Fields.Item("U_JC1_ItemType").Value
            Catch ex As Exception
                iItemType = 1
            End Try
            If iItemType = 2 Then
                oAggregate.Type = CIS_API.AggregateType.Segment
            Else
                oAggregate.Type = CIS_API.AggregateType.Item
            End If

            Try
                'oAggregate.??? = oItemSAP.LeadTime
            Catch ex As Exception

            End Try

            'Handle Stand Alone Flag 
            Try
                sStandAlone = oItemSAP.UserFields.Fields.Item("U_JC1_Standalone").Value
            Catch ex As Exception
                sStandAlone = "Y"
            End Try
            If sStandAlone = "N" Then
                oAggregate.CanBeStandAlone = False
            Else
                oAggregate.CanBeStandAlone = True
            End If

            'Handle ExternalPricing Flag 
            Try
                sUseExternalData = oItemSAP.UserFields.Fields.Item("U_JC1_UseExternalData").Value.ToString
            Catch ex As Exception
                sUseExternalData = "Y"
            End Try
            If sUseExternalData = "Y" Then
                oAggregate.UseExternalData = True
            Else
                oAggregate.UseExternalData = False
            End If

            'Handle Disable Consolidation
            Dim sDisableCons As String
            Try
                sDisableCons = oItemSAP.UserFields.Fields.Item("U_JC1_DsblCons").Value
            Catch ex As Exception
                sDisableCons = "N"
            End Try
            If sDisableCons = "Y" Then
                oAggregate.DisableConsolidation = True
            Else
                oAggregate.DisableConsolidation = False
            End If


            oAggregate.Replacement = oItemSAP.UserFields.Fields.Item("U_JC1_Replacement").Value.ToString.Trim

            'oAggregate.Type = CIS_API.AggregateType.Item
            oAggregate.Hidden = CIS_API.HideType.HideNever

            'If oItemSAP.UserFields.Fields.Item("U_JC1_Replacement").Value.ToString.Trim



            If oItemSAP.Frozen = SAPbobsCOM.BoYesNoEnum.tYES Or oItemSAP.Valid = SAPbobsCOM.BoYesNoEnum.tNO Then

                bFrozenOrInvalid = True
                oAggregate.Obsolete = True
            Else
                bFrozenOrInvalid = False
                oAggregate.Obsolete = False
            End If

            If sCompanyCustomized = "LECO" Then
                If bFrozenOrInvalid = True Then
                    If oItemSAP.SalesItem = SAPbobsCOM.BoYesNoEnum.tYES Then
                        oAggregate.Obsolete = True
                    Else
                        oAggregate.Obsolete = True
                    End If
                Else  'If bFrozenOrInvalid = False
                    If oItemSAP.SalesItem = SAPbobsCOM.BoYesNoEnum.tYES Then
                        oAggregate.Obsolete = False
                    Else
                        oAggregate.Obsolete = True
                    End If
                End If
                oAggregate.Replacement = oItemSAP.UserFields.Fields.Item("U_ReplacedBy").Value.ToString.Trim
            Else

            End If

            bCanBeAdjusted = True
            Try
                If oItemSAP.UserFields.Fields.Item("U_JC1_CanBeAdj").Value.ToString.Trim = "N" Then
                    bCanBeAdjusted = False
                End If
            Catch ex As Exception
            End Try
            Try
                oAggregate.CanBeAdjusted = bCanBeAdjusted
            Catch ex As Exception
            End Try

            oAggregate.QBHidden = CIS_API.HideType.HideNever

            Dim sCISCatg As String

            sCISCatg = oItemSAP.UserFields.Fields.Item("U_JC1_CISCatg").Value.ToString.Trim
            If sCISCatg = "" Then
                oAggregate.Category = oItemsGroup.GroupName
            Else
                oAggregate.Category = sCISCatg
            End If

            oAggregate.TaxCode = oItemSAP.VatLiable

            If UCase(sCompanyCustomized) = "ONRITE" Then
                If oItemSAP.UserFields.Fields.Item("U_JC1_Density").Value.ToString.Trim <> "" Then
                    oAggregate.ConfigCrossRef = oItemSAP.UserFields.Fields.Item("U_JC1_Density").Value
                End If
            End If


            If UCase(sCompanyCustomized) = "LECO" Then



            End If

            'If any added user fields in CIS match by name and "U_" they will be populated to CIS from B1
            'E.g. "U_ExtraField"  >> CIS field "ExtraField"
            For Each OneAggField In FieldList.Fields


                sValue = ""
                sFieldName = OneAggField.Name


                If sFieldName = "ReportHide" Then
                    sFieldNameB1 = "U_JC1_ReportHide"
                Else
                    sFieldNameB1 = "U_" & sFieldName.Trim  '
                End If

                Try
                    sValue = oItemSAP.UserFields.Fields.Item(sFieldNameB1).Value.ToString
                Catch
                    'No Field in B1
                    sValue = ""
                    GoTo Next_Field
                End Try

                If sFieldName = "JC1_CISNotInBOM" Or sFieldName = "JC1_ZeroPriceFlag" Then
                    If sValue = "Y" Then
                        sValue = "1"
                    Else
                        sValue = "0"
                    End If

                End If

                OneExtraField = New CIS_API.T_FIELDDATA
                OneExtraField.Name = sFieldName
                OneExtraField.Value = sValue

                If oFIELDDATA Is Nothing Then
                    ReDim oFIELDDATA(0)
                Else
                    ReDim Preserve oFIELDDATA(oFIELDDATA.Length)
                End If

                oFIELDDATA(oFIELDDATA.Length - 1) = OneExtraField

Next_Field:
            Next



            oAggregate.Values = oFIELDDATA


        Catch ex As Exception
            Dim ex1 As New Exception("CISItemFields " & ex.Message & " - Field: " & sFieldName & " - Stack: " & ex.StackTrace)
            Throw ex1
        End Try

    End Sub
    Private Function HandleOneResourceStage(sItemCode As String, sItemName As String, AggType As CIS_API.AggregateType) As Boolean
        Dim bFound As Boolean, sGroup As String
        Dim oAggregate, oAggregates() As CIS_API.clsAggregate
        Dim oCreateAggregateResponse As CIS_API.clsCreateAggregateResponse
        Dim oUpdateAggregateResponse As CIS_API.clsUpdateAggregateResponse
        Dim oUpdateAggregateInput As CIS_API.clsUpdateAggregateInput
        Dim IDList() As CIS_API.clsAggIdentifier

        Try

            If AggType = CIS_API.AggregateType.Resource Then
                sGroup = Category_Resource
            Else
                sGroup = Category_Stage
            End If

            bFound = CISItemQuery(oCIS_API, sItemCode, oAggregates, IDList)

            If bFound = True Then
                'Update
                oAggregate = oAggregates(0)
                If AggType <> oAggregate.Type Then
                    Dim ex As New Exception("Error Updating Aggregate - Mismatched Resource or Stage Type in CIS! " & sItemCode)
                    Throw ex
                End If
                CISResourceStageFields(oAggregate, sItemCode, sItemName, sGroup, AggType)
                oUpdateAggregateInput = New CIS_API.clsUpdateAggregateInput
                oUpdateAggregateInput.Agg = oAggregate
                oUpdateAggregateResponse = oCIS_API.UpdateAggregate(oUpdateAggregateInput, Nothing)
                If oUpdateAggregateResponse.success = True Then
                    Return True
                Else
                    Dim ex As New Exception("Error Updating Aggregate " & sItemCode & " " & oUpdateAggregateResponse.message)
                    Throw ex
                End If
            Else
                'Add
                oAggregate = New CIS_API.clsAggregate
                CISResourceStageFields(oAggregate, sItemCode, sItemName, sGroup, AggType)
                oCreateAggregateResponse = oCIS_API.CreateAggregate(oAggregate, Nothing)
                If oCreateAggregateResponse.success = True Then
                    Return True
                Else
                    Dim ex As New Exception("Error Creating Aggregate " & sItemCode & " " & oCreateAggregateResponse.message)
                    Throw ex
                End If

            End If


        Catch ex As Exception

            Dim ex1 As New Exception("Error in HandleOneResourceStage. " & sItemCode & " " & ex.Message)
            Throw ex1

        End Try

    End Function
    Private Sub CISResourceStageFields(oAggregate As CIS_API.clsAggregate, sItemCode As String, sItemName As String, sGroup As String, AggType As CIS_API.AggregateType) '
        Dim oItemsGroup As SAPbobsCOM.ItemGroups, ierr, iRet As Integer, serr As String, bFound As Boolean
        Dim oFIELDDATA(0) As CIS_API.T_FIELDDATA, sYN As String

        oAggregate.ID = sItemCode
        oAggregate.Description = sItemName
        oAggregate.Type = AggType
        oAggregate.Hidden = CIS_API.HideType.HideNever
        'oAggregate.Active = 
        oAggregate.UseExternalData = False
        oAggregate.QBHidden = CIS_API.HideType.HideNever
        oAggregate.Category = sGroup

    End Sub
    Private Function GetItemSQL(sItemCode As String, sDescr As String, sGroup As String, sTaxable As String) As String
        Dim sSQL As String


        sDescr = sDescr.Replace("'", "''")

        sSQL = "Declare @ID integer"
        sSQL &= " Declare @Now as datetime"
        sSQL &= " select @Now = GetDate()"
        sSQL &= " Declare @ItemCode as nvarchar(30)"
        sSQL &= " Declare @CategoryName as nvarchar(50)"
        sSQL &= " Declare @Descr as nvarchar(100)"
        sSQL &= " Declare @TaxCode as nvarchar(30)"
        sSQL &= " set @ItemCode = '" & sItemCode & "'"
        sSQL &= " set @Descr = '" & sDescr & "'"
        sSQL &= " set @CategoryName = '" & sGroup & "'"
        sSQL &= " set @TaxCode = '" & sTaxable & "'"
        sSQL &= " select @ID = AggregateId from agg_aggregate where Name = @ItemCode"
        sSQL &= " if isnull(@ID,-1) = -1 "
        sSQL &= " begin"
        sSQL &= " 	insert into agg_aggregate  (Name, [Description], AggregateListId, [Type], HideType,  Active, CreatedBy, CreatedDate, LastUpdatedBy, LastUpdate,  ExternalData, QBHideType, CategoryName, TaxCode) "
        sSQL &= " 	Values(@ItemCode,@Descr,'1',0,20,1,0,@Now,0,@Now,1, 20, @CategoryName, @TaxCode)"
        sSQL &= " end"
        sSQL &= " else"
        sSQL &= " begin"
        sSQL &= " 	Update agg_aggregate set Description = @Descr, AggregateListId = 1, Type = 0, HideType = 20, QBHideType = 20, LastUpdate = @Now, LastUpdatedBy = 0, Active = 1,  ExternalData = 1, CategoryName= @CategoryName, TaxCode = @TaxCode Where AggregateId = @ID"
        sSQL &= " end"


        Return sSQL
    End Function

    Private Function HandleOneItemOld(ByVal oItem As SAPbobsCOM.Items) As Boolean
        Dim SQLReader As System.Data.SqlClient.SqlDataReader, sb As New System.Text.StringBuilder
        Dim Command1 As New System.Data.SqlClient.SqlCommand, DBConnection As System.Data.SqlClient.SqlConnection
        Dim sSQL As String, iret As Integer, sDate, sValue, ItemId As String
        Dim DBConnection2 As System.Data.SqlClient.SqlConnection, sPrice As String
        Dim sRemarks, sDescr, sCategory, sItem As String

        'See if the item exists
        'if it does then update it
        'Else insert it

        'sPrice = GetBasePrice(oItem.ItemCode)
        sRemarks = oItem.User_Text
        If sRemarks.Length > 500 Then
            sRemarks = sRemarks.Substring(0, 500)
        End If

        sDescr = HandleSingleQuotes(oItem.ItemName)
        sCategory = oItem.ItemsGroupCode
        sItem = oItem.ItemCode

        If sItem.Trim = "" Then Exit Function


        Try

            DBConnection = New System.Data.SqlClient.SqlConnection(sCISConnectStr)
            DBConnection2 = New System.Data.SqlClient.SqlConnection(sCISConnectStr)

            sDate = Microsoft.VisualBasic.Format(Now, "yyyy-MM-dd")

            DBConnection.Open()
            'sSQL = "select ItemId from ItemMaster where ItemNumber = '" & oItem.ItemCode & "'"
            sSQL = "select AggregateId from  agg_aggregate where Name =  '" & oItem.ItemCode & "'"
            Command1.Connection = DBConnection
            Command1.CommandType = System.Data.CommandType.Text
            Command1.CommandText = sSQL
            SQLReader = Command1.ExecuteReader()
            If SQLReader.HasRows Then
                'Item Exists so update
                SQLReader.Read()
                ItemId = SQLReader.GetValue(0)
                sSQL = "Update agg_aggregate"
                sSQL &= " set Description = '" & sDescr & "'"
                sSQL &= ", AggregateListId = 1"
                sSQL &= ", Type = 0"
                sSQL &= ", HideType = 20"
                sSQL &= ", LastUpdate = '" & sDate & "'"
                sSQL &= ", LastUpdatedBy = 0"
                'sSQL &= ", ShowInQB = 1"
                sSQL &= ", Active = 1"
                'sSQL &= ", CategoryName = '" & sCategory & "'"
                sSQL &= " Where AggregateId = " & ItemId
            Else

                'Does not exist so insert
                sb.Append("'")
                sb.Append(oItem.ItemCode)
                sb.Append("','")
                sb.Append(sDescr)
                sb.Append("','")
                sb.Append("1") 'AggregateListId
                sb.Append("',")
                sb.Append("0") 'Type
                sb.Append(",")
                sb.Append("20") 'HideType
                'sb.Append(",")
                'sb.Append("1") 'ShowInQB
                sb.Append(",")
                sb.Append("1") 'Active
                sb.Append(",")
                sb.Append("0") 'Created by
                sb.Append(",'")
                sb.Append(sDate)
                sb.Append("',")
                sb.Append("0") 'Updated by
                sb.Append(",'")
                sb.Append(sDate)
                'sb.Append("','")
                'sb.Append(sCategory)
                sb.Append("',1") 'External Data
                sValue = sb.ToString

                'sSQL = "insert into ItemMaster (ItemNumber, ItemName, ItemDescription, IsActive, Price, CreatedBy, DateCreated) "
                'sSQL = "insert into agg_aggregate  (Name, [Description], AggregateListId, [Type], HideType, ShowInQB, Active, CreatedBy, CreatedDate, LastUpdatedBy, LastUpdate, CategoryName, ExternalData) "
                sSQL = "insert into agg_aggregate  (Name, [Description], AggregateListId, [Type], HideType,  Active, CreatedBy, CreatedDate, LastUpdatedBy, LastUpdate,  ExternalData) "
                sSQL &= "Values("
                sSQL &= sValue
                sSQL &= ")"

            End If


            DBConnection.Close()

            Command1.Connection = DBConnection2
            Command1.CommandType = System.Data.CommandType.Text
            Command1.CommandText = sSQL
            DBConnection2.Open()
            iret = Command1.ExecuteNonQuery()
            If iret <> 1 Then
                Dim ex1 As New Exception("Problem Updating/Inserting ItemMaster. Item: " & oItem.ItemCode.ToString)
                Throw ex1
            End If

            DBConnection2.Close()

            'UpdateItemPrice(sCISConnectStr, oItem.ItemCode)


        Catch ex As Exception
            oApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)

        Finally
            Try
                DBConnection.Close()
            Catch
            End Try
            Try
                DBConnection2.Close()
            Catch
            End Try

        End Try



    End Function
    Private Function HandleSingleQuotes(ByVal sInstr As String) As String
        Dim strReturn As String

        strReturn = sInstr.Replace("'", "''")

        Return strReturn

    End Function
    Private Sub GetOneConfigRec(ByVal sCode As String, ByRef sYN As String, ByRef sValue As String, oCompany As SAPbobsCOM.Company)


        Try

        Catch ex As Exception

        End Try

        oCISDLL2.GetOneConfigRec(sCode, sYN, sValue, oCompany)


    End Sub
    Private Sub GetOneConfigRec(ByVal sCode As String, ByRef sYN As String, ByRef sValue As String)

        oCISDLL2.GetOneConfigRec(sCode, sYN, sValue, oCompany)


    End Sub

    Public Function PasswordDecription(ByRef Data As String) As String


        Dim Data1 As String = ""

        Dim sData As String = ""



        While Data.Length > 0


            Data1 = System.Convert.ToChar(System.Convert.ToUInt32(Data.Substring(0, 2), 16)).ToString()

            sData = sData + Data1


            Data = Data.Substring(2, Data.Length - 2)
        End While


        Return sData
    End Function
    Public Function PasswordEncription(ByRef Data As String) As String


        Dim sValue As String

        Dim sHex As String = ""

        While Data.Length > 0


            sValue = Microsoft.VisualBasic.Conversion.Hex(Strings.Asc(Data.Substring(0, 1).ToString()))

            Data = Data.Substring(1, Data.Length - 1)


            sHex = sHex + sValue
        End While


        Return sHex
    End Function

    Private Sub ConfigureMenu()


        'Dim omenu As SAPbouiCOM.MenuItem, oMenuItem, oMenuItem2 As SAPbouiCOM.MenuItem, sYN, sVAlue As String

        'omenu = oApplication.Menus.Item("43525")
        'Try
        '    oMenuItem = omenu.SubMenus.Add("JC1_CIS", "CIS Configuration", SAPbouiCOM.BoMenuType.mt_POPUP, 999)
        'Catch
        '    Exit Sub
        'End Try
        'Try
        '    oMenuItem2 = oMenuItem.SubMenus.Add("JC1_CIS_01", "Configure Server Connection", SAPbouiCOM.BoMenuType.mt_STRING, 10)
        'Catch
        'End Try



    End Sub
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
                    Dim ex As New Exception("Addon Failure. CreateTable: " + serr)
                    Throw ex
                    Return False
                End If
            End If
        Catch ex As Exception
            oApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            oApplication.MessageBox(ex.Message)
        Finally
            ReleaseMDObject(objUserTableMD)
            'System.Runtime.InteropServices.Marshal.ReleaseComObject(objUserTableMD)
            objUserTableMD = Nothing
            GC.Collect()
        End Try
    End Function
    Private Sub AddOneConfigRecord(ByVal sCode As String, ByVal sName As String, ByVal sYN As String, ByVal sTable As String, Optional ByVal sValue As String = "")
        Dim oUT As SAPbobsCOM.UserTable, bFound As Boolean, iRet As Integer, ierr As Integer, serr As String

        Try

            oUT = oCompany.UserTables.Item(sTable)


            bFound = oUT.GetByKey(sCode)

            If bFound = False Then

                Debug.WriteLine(bFound.ToString)
            Else
                Debug.WriteLine(bFound.ToString)
            End If



            If bFound = False Then
                oUT.Code = sCode
                oUT.Name = sName
                oUT.UserFields.Fields.Item("U_OnOff").Value = sYN
                oUT.UserFields.Fields.Item("U_Value").Value = sValue
                iRet = oUT.Add()
                If iRet <> 0 Then
                    oCompany.GetLastError(ierr, serr)
                    Dim ex As New Exception(serr)
                    Throw ex
                End If

            End If

        Catch ex As Exception
            Throw ex

        End Try


    End Sub
    Public Sub AddOneCFL(oForm As SAPbouiCOM.Form, ByVal sObjectType As String, ByVal sCFLUID As String, ByVal sCondAlias As String, ByVal sCondVal As String, ByVal sItem As String, ByVal sAlias As String, Optional ByVal sMatrix As String = "")
        Dim i As Integer, ChooseFromList As SAPbouiCOM.ChooseFromList
        Dim CFLParams As SAPbouiCOM.ChooseFromListCreationParams
        Dim CFLConditions As SAPbouiCOM.Conditions
        Dim CFLCondition As SAPbouiCOM.Condition
        Dim oEditText As SAPbouiCOM.EditText, oMatrix As SAPbouiCOM.Matrix, oCol As SAPbouiCOM.Column
        Dim DBDataSources As SAPbouiCOM.DBDataSources

        CFLParams = oApplication.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_ChooseFromListCreationParams)
        CFLParams.ObjectType = sObjectType
        CFLParams.UniqueID = sCFLUID
        ChooseFromList = oForm.ChooseFromLists.Add(CFLParams)

        If sCondAlias <> "" Then
            CFLConditions = oApplication.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_Conditions)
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



    End Sub

    Public Sub ReturnChooseFromList(ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean, ByVal oform As SAPbouiCOM.Form, ByVal sCol1 As String, Optional ByVal sCol2 As String = "", Optional ByVal sItem2 As String = "", Optional ByVal sCol3 As String = "", Optional ByVal sItem3 As String = "", Optional ByVal sCol4 As String = "", Optional ByVal sItem4 As String = "", Optional ByVal sCol5 As String = "", Optional ByVal sItem5 As String = "")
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

        If oform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE Then

            oform.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
        End If


    End Sub
    Public Sub ReturnChooseFromList(ByRef pVal As SAPbouiCOM.ItemEvent, sMatrix As String, ByRef BubbleEvent As Boolean, ByVal oform As SAPbouiCOM.Form, ByVal sCol1 As String, Optional ByVal sCol2 As String = "", Optional ByVal sItem2 As String = "", Optional ByVal sCol3 As String = "", Optional ByVal sItem3 As String = "", Optional ByVal sCol4 As String = "", Optional ByVal sItem4 As String = "")
        Dim oCFLEvent As SAPbouiCOM.IChooseFromListEvent, sCFL_ID As String, oDataTable As SAPbouiCOM.DataTable
        Dim sVal As String, oCFL As SAPbouiCOM.ChooseFromList, oEditText As SAPbouiCOM.EditText, o As Object, iRow As Integer
        Dim oCombo As SAPbouiCOM.ComboBox, oMatrix As SAPbouiCOM.Matrix


        oMatrix = oform.Items.Item(sMatrix).Specific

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


        If oform.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE Then
            oform.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
        End If


    End Sub

    Private Sub SetApplication()

        '*******************************************************************
        ' Use an SboGuiApi object to establish connection
        ' with the SAP Business One application and return an
        ' initialized appliction object
        '*******************************************************************

        Dim SboGuiApi As SAPbouiCOM.SboGuiApi
        Dim sConnectionString As String

        SboGuiApi = New SAPbouiCOM.SboGuiApi

        ' by following the steps specified above, the following
        ' statment should be suficient for either development or run mode

        sConnectionString = Environment.GetCommandLineArgs.GetValue(1)

        ' connect to a running SBO Application

        'SboGuiApi.AddonIdentifier = "5645523035446576656C6F706D656E743A4A31343439313831353335BAD0485DE5FE438EC8B053C6C90ED7AE7F7C2A41"


        SboGuiApi.Connect(sConnectionString)

        ' get an initialized application object

        oApplication = SboGuiApi.GetApplication()


        oCompany = oApplication.Company.GetDICompany

        'Debug.WriteLine(oCompany.Connected)




    End Sub


    Private Sub SetEventFilters(ByVal al As ArrayList)
        Dim sForm As String

        '// Create a new EventFilters object
        Dim oFilters As SAPbouiCOM.EventFilters
        Dim oFilter As SAPbouiCOM.EventFilter

        oFilters = New SAPbouiCOM.EventFilters

        '// filter in menu clicks
        oFilter = oFilters.Add(et_MENU_CLICK)
        oFilter.AddEx("169") '169 is the menu form itself

        '// filter in object clicks
        oFilter = oFilters.Add(et_CLICK)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next


        'oFilter.AddEx(sSaleFormType)  'Sale OrderForm

        '// filter in Button Press
        oFilter = oFilters.Add(et_ITEM_PRESSED)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next

        '// filter in Key Down
        oFilter = oFilters.Add(et_KEY_DOWN)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next


        '// filter in form load
        oFilter = oFilters.Add(et_FORM_LOAD)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next

        '// filter in form Activate
        oFilter = oFilters.Add(et_FORM_ACTIVATE)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next


        '// filter in form close
        oFilter = oFilters.Add(et_FORM_CLOSE)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next

        '// filter in item validate
        oFilter = oFilters.Add(et_VALIDATE)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next

        '// filter in COMBO_SELECT
        oFilter = oFilters.Add(et_COMBO_SELECT)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next

        '// filter in CHOOSE_FROM_LIST
        oFilter = oFilters.Add(et_CHOOSE_FROM_LIST)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next

        '// filter in object clicks
        oFilter = oFilters.Add(et_DOUBLE_CLICK)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next

        '// filter in Form Data Events
        oFilter = oFilters.Add(et_FORM_DATA_LOAD)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next
        oFilter = oFilters.Add(et_FORM_DATA_ADD)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next
        oFilter = oFilters.Add(et_FORM_DATA_UPDATE)
        For Each sForm In al
            oFilter.AddEx(sForm)
        Next



        '// set the new filter object to the application object
        oApplication.SetFilter(oFilters)

        System.Runtime.InteropServices.Marshal.ReleaseComObject(oFilters)
        oFilters = Nothing
        System.Runtime.InteropServices.Marshal.ReleaseComObject(oFilter)
        oFilter = Nothing
        GC.Collect()


    End Sub
    Private Sub oApplication_AppEvent(ByVal EventType As SAPbouiCOM.BoAppEventTypes) Handles oApplication.AppEvent
        If (EventType = SAPbouiCOM.BoAppEventTypes.aet_CompanyChanged Or EventType = SAPbouiCOM.BoAppEventTypes.aet_ServerTerminition Or EventType = SAPbouiCOM.BoAppEventTypes.aet_ShutDown) Then
            'LoadFromXML("Remove Menus.xml")
            oApplication.SetStatusBarMessage("Addon Disconnected successfully", SAPbouiCOM.BoMessageTime.bmt_Short, False)
            System.Windows.Forms.Application.Exit()
            'TmpThread.Start()
        End If

    End Sub
    Private Sub oApplication_FormDataEvent(ByRef BusinessObjectInfo As SAPbouiCOM.BusinessObjectInfo, ByRef BubbleEvent As Boolean) Handles oApplication.FormDataEvent
        Dim oForm As SAPbouiCOM.Form

        Try


            oForm = oApplication.Forms.Item(BusinessObjectInfo.FormUID)

            FormDataEvent(BusinessObjectInfo, oForm, BubbleEvent)

        Catch ex As Exception
            oApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, True)

        End Try

    End Sub

    Private Sub oApplication_ItemEvent(ByVal FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean) Handles oApplication.ItemEvent
        Dim oForm As SAPbouiCOM.Form

        Try
            EventHandler(FormUID, pVal, BubbleEvent)

        Catch ex As Exception
            Try
                oForm = oApplication.Forms.Item(FormUID)
                oForm.Freeze(False)
            Catch ex1 As Exception

            End Try

            oApplication.MessageBox(ex.Message)
            oApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
        End Try

    End Sub
    Private Sub MenuHandler(ByRef pVal As SAPbouiCOM.MenuEvent, ByRef BubbleEvent As Boolean)
        Dim oFormUser, oForm As SAPbouiCOM.Form, sUserName, sCCOK, sSuperUser As String
        Dim dtDate As Date, sDate As String, oFormSettings As SAPbouiCOM.FormSettings

        If pVal.BeforeAction = True Then

        ElseIf pVal.BeforeAction = False Then

            Select Case pVal.MenuUID
                Case "JC1_CIS_02"
                    oForm = LoadForm("CartonID.srf", "JC1_CARTON")
                    objCarton.InitJC1Carton(oForm)
                Case "JC1_CIS_03"
                    oForm = LoadForm("PrintCustConf.srf", "JC1_PrintCConf")
                    objPrintConf.InitJC1PrintCConf(oForm, pVal.MenuUID)

                Case "JC1_CIS_04"
                    oForm = LoadForm("PrintCustConf.srf", "JC1_PrintCConf")
                    objPrintConf.InitJC1PrintCConf(oForm, pVal.MenuUID)

                Case "JC1_CIS_06"
                    objLicense.FormLoad()

                Case "JC1_CIS_07"
                    LoadConfig()
                    oForm = LoadForm("Config.srf", "JC1_Config")

                Case "JC1_CIS_08"
                    oForm = LoadForm("SmartPart.srf", "JC1_VENDOR_ID_MAST")
                    objSmartPart.InitSmartPart(oForm, BubbleEvent)

                Case "JC1_CIS_11"
                    oForm = LoadForm("ImportDataFiles.xml", "JC1_IMPORTFILES")
                    objFileImport.InitPriceImport(oForm, BubbleEvent)

                Case "JC1_CIS_20"
                    oForm = Load_MFO_Form()
                    'objFileImport.InitPriceImport(oForm, BubbleEvent)

                Case "JC1_CIS_21"
                    oForm = LoadForm("Engineer1.xml", "Engineering Smartparts")
                    oForm.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE

                Case "1281", "1282" 'Find and Add Buttons

                    oForm = oApplication.Forms.ActiveForm

                    Select Case oForm.TypeEx
                        Case "Engineering Smartparts"
                            B1_MenuEvent(pVal, BubbleEvent)

                    End Select

            End Select


        End If 'before/after



    End Sub
    Public Sub B1_MenuEvent(ByRef pVal As SAPbouiCOM.MenuEvent, ByRef BubbleEvent As Boolean)
        Dim oForm As SAPbouiCOM.Form

        oForm = oApplication.Forms.ActiveForm

        If pVal.BeforeAction = True Then

        Else

            If pVal.MenuUID = "1282" Then 'Add Mode

                InitAddMode(oForm)


            ElseIf pVal.MenuUID = "1281" Then 'Find Mode

                InitFindMode(oForm)

            End If

        End If

    End Sub
    Private Sub InitAddMode(oForm As SAPbouiCOM.Form)
        oForm.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE


    End Sub
    Private Sub InitFindMode(oForm As SAPbouiCOM.Form)

        oForm.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE

    End Sub
    Private Sub LoadConfig()



    End Sub
    Private Sub EventHandler(ByVal FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim oForm As SAPbouiCOM.Form

        oForm = oApplication.Forms.Item(FormUID)

        If pVal.EventType = et_ITEM_PRESSED Then
            oForm = oForm
        End If

        Try

            If oForm.TypeEx = "JC1_PrintCConf" Then
                objPrintConf.SBO_ItemEvent(oForm, pVal, BubbleEvent)
            End If


            If oForm.TypeEx = "JC1_CIS_20" Then
                MFO_ItemEvent(oForm, pVal, BubbleEvent)
            End If


            If oForm.TypeEx = "Engineering Smartparts" Then

                Engineering_ItemEvent(oForm, pVal, BubbleEvent)

            End If



            If oForm.TypeEx = "Engineering Smartparts" Then
                Engineering_ItemEvent(oForm, pVal, BubbleEvent)
            End If

            Select Case UCase(oForm.TypeEx)


                Case "65211" ' Production Order
                    EventHandler65211(oForm, pVal, BubbleEvent)

                Case "672" ' BOM
                    EventHandler672(oForm, pVal, BubbleEvent)

                Case "139", "149", "133"
                    EventHandlerMarketingDocs(oForm, pVal, BubbleEvent)


                Case "-139", "-149", "-133"
                    Try
                        EventHandlerMarketingDocsUFields(oForm, pVal, BubbleEvent)
                    Catch
                        'just skip if user field form not open
                    End Try

                Case "JC1_CARTON"

                    objCarton.SBO_ItemEvent(oForm, pVal, BubbleEvent)

                Case "JC1_LICENSE"

                    objLicense.SBO_Appln_ItemEvent(oForm, pVal, BubbleEvent)

                Case "JC1_VENDOR_ID_MAST"
                    objSmartPart.SBO_Appln_ItemEvent(oForm, pVal, BubbleEvent)


                Case "JC1_IMPORTFILES"

                    objFileImport.SBO_Appln_ItemEvent(oForm, pVal, BubbleEvent)

                    'Case "134"
                    '    EventHandlerBP(oForm, pVal, BubbleEvent)
            End Select

        Catch ex As Exception
            oForm.Freeze(False)
            oApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
        End Try


    End Sub
    Private Sub EventHandlerBP(ByVal oForm As SAPbouiCOM.Form, ByVal pval As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)

        If pval.BeforeAction = True Then
            'If pval.EventType = et_ITEM_PRESSED Then
            '    If pval.ItemUID = "1" And oForm.Mode = fm_UPDATE_MODE Then
            '        UpdateConfig(oForm, pval, BubbleEvent)
            '    End If
            'End If
        Else

        End If

    End Sub

    Private Sub EventHandlerJC1Config(ByVal oForm As SAPbouiCOM.Form, ByVal pval As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)

        If pval.BeforeAction = True Then
            If pval.EventType = et_ITEM_PRESSED Then
                If pval.ItemUID = "1" And oForm.Mode = fm_UPDATE_MODE Then
                    UpdateConfig(oForm, pval, BubbleEvent)
                End If
            End If
        Else

        End If

    End Sub
    Private Sub UpdateConfig(ByVal oForm As SAPbouiCOM.Form, ByVal pval As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)


        Dim DBConnection As System.Data.SqlClient.SqlConnection, sb As New System.Text.StringBuilder, sTemp As String
        Dim sDBPwd, sEncrypted As String

        Try


            sServerPath = oForm.DataSources.UserDataSources.Item("tServPth").Value.ToString
            UpdateOneConfigRec("ServPath", sServerPath)

            sb.Append("Data Source=")
            sTemp = oForm.DataSources.UserDataSources.Item("tServNm").Value.ToString
            sb.Append(sTemp)
            sb.Append(";Initial Catalog=")
            sTemp = oForm.DataSources.UserDataSources.Item("tDB").Value.ToString
            sb.Append(sTemp)
            sb.Append(";User ID=")
            sTemp = oForm.DataSources.UserDataSources.Item("tUser").Value.ToString
            sb.Append(sTemp)
            sb.Append(";Password=")

            'if the password window shows ***** then use the stored password
            'If oForm.DataSources.UserDataSources.Item("tPasswd1").Value.ToString = "*****" Then
            'sDBPwd = oForm.DataSources.UserDataSources.Item("tPasswd").Value.ToString
            'Else
            sDBPwd = oForm.DataSources.UserDataSources.Item("tPasswd1").Value.ToString
            'oForm.DataSources.UserDataSources.Item("tPasswd").Value = oForm.DataSources.UserDataSources.Item("tPasswd1").Value.ToString
            'oForm.DataSources.UserDataSources.Item("tPasswd1").Value = "*****"
            'End If
            sb.Append(sDBPwd)


            sDBConnectionStr = sb.ToString
            'DBConnection = New System.Data.SqlClient.SqlConnection(sDBConnectionStr)


            sb = New System.Text.StringBuilder(oForm.DataSources.UserDataSources.Item("tServNm").Value.ToString)
            sb.Append(";")
            sb.Append(oForm.DataSources.UserDataSources.Item("tDB").Value.ToString)
            sb.Append(";")
            sb.Append(oForm.DataSources.UserDataSources.Item("tUser").Value.ToString)
            sb.Append(";")
            sb.Append(oForm.DataSources.UserDataSources.Item("tPasswd1").Value.ToString)


            sCISConnectStr = sb.ToString
            UpdateOneConfigRec("Connect", PasswordEncription(sCISConnectStr))

        Catch ex As Exception
            BubbleEvent = False
            Throw ex

        End Try



    End Sub
    Public Sub UpdateOneConfigRec(ByVal sCode As String, ByVal sValue As String, Optional sYN As String = "N")
        'Dim sSQL As String, rs As SAPbobsCOM.Recordset
        Dim oUserTables As SAPbobsCOM.UserTables
        Dim oUserTable As SAPbobsCOM.UserTable
        Dim bFound As Boolean, sMSG, s As String
        Dim iRet, iErr, i As Integer, sErr As String

        Try


            oUserTables = oCompany.UserTables
            oUserTable = oUserTables.Item("JC1_CONFIG")

            bFound = oUserTable.GetByKey(sCode)
            If bFound = False Then
                sMSG = "CIS Configuration Record not found @JC1_CONFIG"
                Dim ex As New Exception(sMSG)
                Throw ex
            End If

            oUserTable.UserFields.Fields.Item("U_Value").Value = sValue
            If sYN <> "" Then
                oUserTable.UserFields.Fields.Item("U_OnOff").Value = sYN
            Else
                'No Change to U_OnOff
            End If


            iRet = oUserTable.Update
            If iRet <> 0 Then
                oCompany.GetLastError(iErr, sErr)
                Dim ex1 As New Exception(sErr)
                Throw ex1
            End If


            'oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            'rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            'sSQL = "Update [@JC1_CONFIG] "
            'sSQL = sSQL + "set"
            'sSQL = sSQL + " u_Value = '" & sValue & "'"
            'If sYN.Trim <> "" Then
            '    sSQL = sSQL + ",  U_OnOff = '" & sYN & "'"
            'End If
            'sSQL = sSQL + " where code = '" & sCode & "'"

            'rs.DoQuery(sSQL)


        Catch ex As Exception
            Dim ex1 As New Exception("Error in UpdateOneConfigRec " & ex.Message)
            Throw ex1

        End Try

    End Sub
    Private Sub InitServerForm(ByVal oForm As SAPbouiCOM.Form)
        Dim uds As SAPbouiCOM.UserDataSource, oEdit As SAPbouiCOM.EditText
        Dim sYN As String = "", sValue As String = "", strArray() As String



        oEdit = oForm.Items.Item("tServPth").Specific
        uds = oForm.DataSources.UserDataSources.Add("tServPth", dt_SHORT_TEXT)
        oEdit.DataBind.SetBound(True, "", "tServPth")

        oEdit = oForm.Items.Item("tServNm").Specific
        uds = oForm.DataSources.UserDataSources.Add("tServNm", dt_SHORT_TEXT)
        oEdit.DataBind.SetBound(True, "", "tServNm")

        oEdit = oForm.Items.Item("tDB").Specific
        uds = oForm.DataSources.UserDataSources.Add("tDB", dt_SHORT_TEXT)
        oEdit.DataBind.SetBound(True, "", "tDB")

        oEdit = oForm.Items.Item("tUser").Specific
        uds = oForm.DataSources.UserDataSources.Add("tUser", dt_SHORT_TEXT)
        oEdit.DataBind.SetBound(True, "", "tUser")

        oEdit = oForm.Items.Item("tPasswd1").Specific
        uds = oForm.DataSources.UserDataSources.Add("tPasswd1", dt_SHORT_TEXT)
        oEdit.DataBind.SetBound(True, "", "tPasswd1")
        oEdit.IsPassword = True
        'uds = oForm.DataSources.UserDataSources.Add("tPasswd", dt_SHORT_TEXT)

        GetOneConfigRec("Connect", sYN, sValue)
        sValue = PasswordDecription(sValue)

        strArray = sValue.Split(";")

        If strArray.Length < 4 Then
            Exit Sub
        End If

        GetOneConfigRec("ServPath", sYN, sValue)
        uds = oForm.DataSources.UserDataSources.Item("tServPth")
        uds.Value = sValue

        uds = oForm.DataSources.UserDataSources.Item("tServNm")
        uds.Value = strArray(0)

        uds = oForm.DataSources.UserDataSources.Item("tDB")
        uds.Value = strArray(1)


        uds = oForm.DataSources.UserDataSources.Item("tUser")
        uds.Value = strArray(2)

        uds = oForm.DataSources.UserDataSources.Item("tPasswd1")
        uds.Value = strArray(3)
        'uds = oForm.DataSources.UserDataSources.Item("tPasswd")
        'uds.Value = strArray(3)


    End Sub
    Public Sub FormDataEvent(ByRef BusinessObjectInfo As SAPbouiCOM.BusinessObjectInfo, ByVal oForm As SAPbouiCOM.Form, ByRef BubbleEvent As Boolean)
        Dim sUserName As String, sCCOK As String, oItem As SAPbouiCOM.Item, sSuperUser As String
        Dim oFormUser As SAPbouiCOM.Form, sRecordManager As String, iret, ierr As Integer, serr As String
        Dim sCardCode, sCode As String, oBP As SAPbobsCOM.BusinessPartners, sDate As String, dtDate As Date
        Dim sItemCode As String, oItemObject As SAPbobsCOM.Items, s As String


        Try

            Select Case oForm.TypeEx

                Case "139" 'Sales Order

                    If BusinessObjectInfo.BeforeAction = False Then

                        If BusinessObjectInfo.ActionSuccess = True Then

                            If BusinessObjectInfo.EventType = et_FORM_DATA_ADD Then

                                If BusinessObjectInfo.BeforeAction = False Then
                                    If bOrdrDraft Then
                                        UpdateCISQuoteFromNewOrder(oForm, True)
                                    Else
                                        UpdateCISQuote(oForm, False)
                                    End If



                                End If
                            End If


                            If BusinessObjectInfo.EventType = et_FORM_DATA_UPDATE Then

                                If bCancelQt Then
                                    'Cancel the quote in CIS.

                                    CancelCISQuote(oForm, True)

                                End If


                            End If

                        End If

                    Else ' BusinessObjectInfo.BeforeAction = True



                    End If


                Case "150" 'Inventory



                    If BusinessObjectInfo.BeforeAction = False And BusinessObjectInfo.EventType = et_FORM_DATA_LOAD And BusinessObjectInfo.ActionSuccess = True Then


                    ElseIf BusinessObjectInfo.EventType = et_FORM_DATA_ADD Then

                        If BusinessObjectInfo.BeforeAction = False Then
                            SyncOneItem(oForm)

                        End If

                    ElseIf BusinessObjectInfo.EventType = et_FORM_DATA_UPDATE Then


                        If BusinessObjectInfo.BeforeAction = False Then
                            SyncOneItem(oForm)
                        End If

                    End If

                Case "134" 'BP

                    If BusinessObjectInfo.BeforeAction = False And BusinessObjectInfo.ActionSuccess = True Then


                        If BusinessObjectInfo.EventType = et_FORM_DATA_ADD Then

                            If BusinessObjectInfo.BeforeAction = False Then
                                SyncOneBP(oForm)

                            End If

                        ElseIf BusinessObjectInfo.EventType = et_FORM_DATA_UPDATE Then


                            If BusinessObjectInfo.BeforeAction = False Then
                                SyncOneBP(oForm)
                            End If

                        ElseIf BusinessObjectInfo.EventType = et_FORM_DATA_DELETE Then


                            If BusinessObjectInfo.BeforeAction = False Then
                                SyncOneBP(oForm)
                            End If
                        End If




                    End If


                Case "90000" 'Resource

                    If BusinessObjectInfo.BeforeAction = False And BusinessObjectInfo.EventType = et_FORM_DATA_LOAD And BusinessObjectInfo.ActionSuccess = True Then


                    ElseIf BusinessObjectInfo.EventType = et_FORM_DATA_ADD Then

                        If BusinessObjectInfo.BeforeAction = False Then
                            SyncOneResource(oForm)

                        End If

                    ElseIf BusinessObjectInfo.EventType = et_FORM_DATA_UPDATE Then


                        If BusinessObjectInfo.BeforeAction = False Then
                            SyncOneResource(oForm)
                        End If

                    End If



                Case "234000100" 'Stages

                    If BusinessObjectInfo.BeforeAction = False And BusinessObjectInfo.EventType = et_FORM_DATA_LOAD And BusinessObjectInfo.ActionSuccess = True Then


                    ElseIf BusinessObjectInfo.EventType = et_FORM_DATA_ADD Then

                        If BusinessObjectInfo.BeforeAction = False Then
                            SyncStages(Now.ToString("yyyy-MM-dd"))

                        End If

                    ElseIf BusinessObjectInfo.EventType = et_FORM_DATA_UPDATE Then


                        If BusinessObjectInfo.BeforeAction = False Then
                            SyncStages(Now.ToString("yyyy-MM-dd"))
                        End If

                    End If


                Case "Engineering Smartparts" 'Stages

                    If BusinessObjectInfo.EventType = et_FORM_DATA_ADD Then
                        If BusinessObjectInfo.BeforeAction = True Then
                            'if dupe smartpart exists - give error
                            BubbleEvent = IsSmartPartOK(oForm)
                            Return
                        End If

                    End If




            End Select

        Catch ex As Exception

            oApplication.SetStatusBarMessage("Error in FormDataEvent. " & ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            s = ex.Message
            oApplication.MessageBox("Error in FormDataEvent: " & s)
            BubbleEvent = False
            Exit Sub

        End Try

    End Sub
    Private Function IsSmartPartOK(oForm As SAPbouiCOM.Form) As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL, sSmartPart, sMsg As String
        Dim oDBDS As SAPbouiCOM.DBDataSource

        rs = oCompany.GetBusinessObject(BoRecordset)
        oDBDS = oForm.DataSources.DBDataSources.Item("@JC1_ENGINEER1")
        sSmartPart = oDBDS.GetValue("U_SmartPart", 0)

        sSQL = "SELECT T0.""DocNum"", T0.""U_SmartPart"" FROM ""@JC1_ENGINEER1""  T0 WHERE T0.""U_SmartPart"" = '" & sSmartPart & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sMsg = "Error! SmartPart already exists!"
            oApplication.SetStatusBarMessage(sMsg)
            oApplication.MessageBox(sMsg)
            Return False
        Else
            Return True
        End If


    End Function
    Private Sub UpdateCISQuoteFromNewOrder(oForm As SAPbouiCOM.Form, bUpdate As Boolean)
        Dim oDBDS, oDBDS2 As SAPbouiCOM.DBDataSource, sDocEntry, sQuoteID, sDocNum, sYN, sValue As String
        Dim oQuotePlaceOrderUpdates As CIS_API.clsQuotePlaceOrderInputs, sOptions(0), sOrderDate, sQuotUptd As String, dOrderDate As Date
        Dim oResponse As CIS_API.clsUpdateQuoteStatusResponse, oORDR As SAPbobsCOM.Documents, bFound As Boolean, iRet, iErr As Integer, sErr As String
        Dim oFormUser As SAPbouiCOM.Form, oCombo As SAPbouiCOM.ComboBox, iUserForm As Integer, sStatus As String
        Try


            If bOrdrDraft = False Then
                Exit Sub
            End If

            oDBDS = oForm.DataSources.DBDataSources.Item("ORDR")
            sQuotUptd = oDBDS.GetValue("U_JC1_QuotUptd", 0)

            If sQuotUptd = "Y" Then
                Exit Sub ' already updated
            End If

            oCombo = oForm.Items.Item("81").Specific



            sStatus = oCombo.Selected.Value
            If sStatus <> "6" Then
                Exit Sub
            End If


            sDocEntry = oDBDS.GetValue("DocEntry", 0)
            sDocNum = oDBDS.GetValue("DocNum", 0)
            sOrderDate = oDBDS.GetValue("DocDate", 0)
            dOrderDate = CDate(sOrderDate.Substring(0, 4) & "-" & sOrderDate.Substring(4, 2) & "-" & sOrderDate.Substring(6, 2))

            'JC1_QuotUptd

            Try
                sQuoteID = oDBDS.GetValue("U_JC1_CIS_ID", 0)
            Catch ex As Exception
                'If Not QuotId then exit
                Exit Sub
            End Try

            If Not IsNumeric(sQuoteID) Then
                Exit Sub 'not a valid quote
            End If

            If CInt(sQuoteID) <= 0 Then
                Exit Sub 'not a valid quote
            End If

            sOptions(0) = "suppressexternalwebserviceupdates"

            Dim oQuoteUpdates As CIS_API.clsQuoteUpdateDataInputs, oResponse1 As CIS_API.clsUpdateQuoteDataResponse
            oQuoteUpdates = New CIS_API.clsQuoteUpdateDataInputs
            oQuoteUpdates.updateOrderDate = True
            oQuoteUpdates.updateOrderNumber = True
            oQuoteUpdates.orderDate = dOrderDate
            oQuoteUpdates.orderNumber = sDocNum
            oResponse1 = oCIS_API.UpdateQuoteData(sQuoteID, oQuoteUpdates, sOptions)
            If oResponse1.success = False Then
                Dim ex As New Exception("UpdateQuoteData " & oResponse.message)
                Throw ex
            End If

            oResponse = oCIS_API.UpdateQuoteStatus(sQuoteID, CIS_API.QuoteStatus.COMPLETE, Nothing, sOptions)

            If oResponse.success = False Then
                Dim ex As New Exception("UpdateQuoteStatus " & oResponse.message)
                Throw ex
            Else
                'Update in the DB?
                'OrdrQuotUptd(sDocEntry, sDocNum)
                If bUpdate Then

                End If
            End If

        Catch ex As Exception
            Dim ex1 As New Exception("UpdateCISQuoteFromNewOrder " & ex.Message)
            Throw ex1
        End Try


    End Sub
    Private Sub CancelCISQuote(oForm As SAPbouiCOM.Form, bUpdate As Boolean)
        Dim oDBDS, oDBDS2 As SAPbouiCOM.DBDataSource, sDocEntry, sQuoteID, sDocNum, sYN, sValue As String
        Dim oQuoteUpdates As CIS_API.clsQuotePlaceOrderInputs, sOptions(0), sOrderDate, sQuotUptd As String, dOrderDate As Date
        Dim oResponse As CIS_API.clsUpdateQuoteStatusResponse, oORDR As SAPbobsCOM.Documents, bFound As Boolean, iRet, iErr As Integer, sErr As String
        Dim oFormUser As SAPbouiCOM.Form, oCombo As SAPbouiCOM.ComboBox, iUserForm As Integer

        Try

            If bCancelQt = False Then
                Exit Sub
            End If

            oDBDS = oForm.DataSources.DBDataSources.Item("ORDR")
            sQuotUptd = oDBDS.GetValue("U_JC1_QuotUptd", 0)

            If sQuotUptd = "Y" Then
                Exit Sub ' already updated
            End If


            sDocEntry = oDBDS.GetValue("DocEntry", 0)
            sDocNum = oDBDS.GetValue("DocNum", 0)
            sOrderDate = oDBDS.GetValue("DocDate", 0)
            dOrderDate = CDate(sOrderDate.Substring(0, 4) & "-" & sOrderDate.Substring(4, 2) & "-" & sOrderDate.Substring(6, 2))

            'JC1_QuotUptd

            Try
                sQuoteID = oDBDS.GetValue("U_JC1_CIS_ID", 0)
            Catch ex As Exception
                'If Not QuotId then exit
                Exit Sub
            End Try

            If Not IsNumeric(sQuoteID) Then
                Exit Sub 'not a valid quote
            End If

            If CInt(sQuoteID) <= 0 Then
                Exit Sub 'not a valid quote
            End If

            oQuoteUpdates = New CIS_API.clsQuotePlaceOrderInputs

            sOptions(0) = "suppressexternalwebserviceupdates"

            oResponse = oCIS_API.UpdateQuoteStatus(sQuoteID, CIS_API.QuoteStatus.CANCEL, oQuoteUpdates, sOptions)

            If oResponse.success = False Then
                Dim ex As New Exception(oResponse.message)
                Throw ex
            Else
                If bUpdate = True Then
                    'not used - if any are not updated they will be handled by  CheckQuoteUpdt() the next time an order is added


                Else

                    'Update in the DB
                    'OrdrQuotUptd(sDocEntry, sDocNum)

                    'Check to update any sales orders that still need to be updated in CIS.
                    'CheckQuoteUpdt()

                End If

            End If

        Catch ex As Exception
            Dim ex1 As New Exception("UpdateCISQuote " & ex.Message)
            Throw ex1
        End Try


    End Sub
    Private Sub UpdateCISQuote(oForm As SAPbouiCOM.Form, bUpdate As Boolean)
        Dim oDBDS, oDBDS2 As SAPbouiCOM.DBDataSource, sDocEntry, sQuoteID, sDocNum, sYN, sValue As String
        Dim oQuoteUpdates As CIS_API.clsQuotePlaceOrderInputs, sOptions(0), sOrderDate, sQuotUptd As String, dOrderDate As Date
        Dim oResponse As CIS_API.clsUpdateQuoteStatusResponse, oORDR As SAPbobsCOM.Documents, bFound As Boolean, iRet, iErr As Integer, sErr As String
        Dim oFormUser As SAPbouiCOM.Form, oCombo As SAPbouiCOM.ComboBox, iUserForm As Integer

        Try

            GetOneConfigRec("mSUBQuot", sYN, sValue)

            If sYN = "N" Then
                Exit Sub
            End If

            oDBDS = oForm.DataSources.DBDataSources.Item("ORDR")
            sQuotUptd = oDBDS.GetValue("U_JC1_QuotUptd", 0)

            If sQuotUptd = "Y" Then
                Exit Sub ' already updated
            End If


            sDocEntry = oDBDS.GetValue("DocEntry", 0)
            sDocNum = oDBDS.GetValue("DocNum", 0)
            sOrderDate = oDBDS.GetValue("DocDate", 0)
            dOrderDate = CDate(sOrderDate.Substring(0, 4) & "-" & sOrderDate.Substring(4, 2) & "-" & sOrderDate.Substring(6, 2))

            'JC1_QuotUptd

            Try
                sQuoteID = oDBDS.GetValue("U_JC1_CIS_ID", 0)
            Catch ex As Exception
                'If Not QuotId then exit
                Exit Sub
            End Try

            If Not IsNumeric(sQuoteID) Then
                Exit Sub 'not a valid quote
            End If

            If CInt(sQuoteID) <= 0 Then
                Exit Sub 'not a valid quote
            End If

            oQuoteUpdates = New CIS_API.clsQuotePlaceOrderInputs
            oQuoteUpdates.orderDate = dOrderDate
            oQuoteUpdates.orderNumber = sDocNum

            sOptions(0) = "suppressexternalwebserviceupdates"
            oResponse = oCIS_API.UpdateQuoteStatus(sQuoteID, CIS_API.QuoteStatus.ORDER, oQuoteUpdates, sOptions)

            If oResponse.success = False Then
                Dim ex As New Exception(oResponse.message)
                Throw ex
            Else
                If bUpdate = True Then
                    'not used - if any are not updated they will be handled by  CheckQuoteUpdt() the next time an order is added


                Else

                    'Update in the DB
                    OrdrQuotUptd(sDocEntry, sDocNum)

                    'Check to update any sales orders that still need to be updated in CIS.
                    CheckQuoteUpdt()

                End If

            End If

        Catch ex As Exception
            Dim ex1 As New Exception("UpdateCISQuote " & ex.Message)
            Throw ex1
        End Try


    End Sub
    Private Sub CheckQuoteUpdt()
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, iDocentry As Integer, iDocNum As Integer
        'If any sales orders failed to be updated in CIS this will correct it. 

        Try

            rs = oCompany.GetBusinessObject(BoRecordset)

            sSQL = "SELECT T0.""DocEntry"", T0.""DocNum"" FROM ORDR T0 "
            If bHANA Then
                sSQL &= " WHERE IFNULL(T0.""U_JC1_CIS_Id"",'0') > 0 and  IFNULL(T0.""U_JC1_QuotUptd"" , 'N') <> 'Y'"
            Else
                sSQL &= " WHERE ISNULL(T0.""U_JC1_CIS_Id"",'0') > 0 and  ISNULL(T0.""U_JC1_QuotUptd"" , 'N') <> 'Y'"
            End If


            rs.DoQuery(sSQL)

            Do While Not rs.EoF


                iDocentry = rs.Fields.Item(0).Value
                iDocNum = rs.Fields.Item(1).Value
                OrdrQuotUptd(iDocentry, iDocNum)

                rs.MoveNext()
            Loop

        Catch ex As Exception

            Dim ex1 As New Exception("CheckQuoteUpdt Error: " & ex.Message)
            Throw ex1

        End Try

    End Sub
    Private Sub OrdrQuotUptd(sDocEntry As String, sDocNum As String)
        Dim oORDR As SAPbobsCOM.Documents, bFound As Boolean, iRet, iErr As Integer, sErr As String

        oORDR = oCompany.GetBusinessObject(oOrders)
        bFound = oORDR.GetByKey(sDocEntry)
        If bFound = False Then

            Dim ex As New Exception("Order Not Found! DocEntry:" & sDocEntry & " Docnum: " & sDocNum)
            Throw ex
        Else
            oORDR.UserFields.Fields.Item("U_JC1_QuotUptd").Value = "Y"
            iErr = oORDR.Update
            If iErr <> 0 Then
                oCompany.GetLastError(iErr, sErr)
                Dim ex As New Exception(sErr)
                Throw ex

            End If

        End If

    End Sub
    Private Sub SyncOneBP(oForm As SAPbouiCOM.Form)
        Dim sCardCode As String, oBP As SAPbobsCOM.BusinessPartners, sYN, sShipTo, sCardType As String
        Dim oDBDS, oDBDS2 As SAPbouiCOM.DBDataSource
        Dim bOK As Boolean, rs As SAPbobsCOM.Recordset, sSQL, s, sErrMsg As String
        Dim sExtUrl, sExtKey, sParameters, sParametersEncrypted, sData, sHandshake, sResult, sJSON As String, oB1ToCIS_WS As B1ToCIS_WS
        Dim sb As StringBuilder, sSynch As String, bSkip As Boolean
        Dim sSource, sUpdt_CIS_BP As String

        Try

            GetOneConfigRec("CISSynBz", sYN, sValue)
            If sYN = "Y" Then

                GetOneConfigRec("CISSynST", sShipTo, sValue)

            Else 'If sYN = "N" Then

                Exit Sub

            End If

            oDBDS = oForm.DataSources.DBDataSources.Item("OCRD")
            oDBDS2 = oForm.DataSources.DBDataSources.Item("CRD1")

            sCardType = oDBDS.GetValue("CardType", 0)

            bSkip = True
            If sCardType.Trim = "C" Then
                bSkip = False
            End If
            If sCardType.Trim = "L" And bLeads = True Then
                bSkip = False
            End If
            If bSkip = True Then Exit Sub

            sCardCode = oDBDS.GetValue("CardCode", 0)
            sSynch = oDBDS.GetValue("U_JC1_CISSynch", 0)
            If sSynch = "N" Then
                'Do Nothing - not in CIS
                Exit Sub
            End If

            GetOneConfigRec("Updt_CIS_BP", sYN, sUpdt_CIS_BP, oCompany)


            If sUpdt_CIS_BP = "Y" Then
                'Use the web service to update the customer
                GetOneConfigRec("ExtUrl", sYN, sExtUrl)
                GetOneConfigRec("ExtKey", sYN, sExtKey)
                GetOneConfigRec("ExtHsk", sYN, sHandshake)


                'oDBDS = oForm.DataSources.DBDataSources.Item("OCRD")
                'sCardCode = oDBDS.GetValue("CardCode", 0)
                'sCardType = oDBDS.GetValue("CardType", 0)



                '"{""parameters"":{""customdata"":""ONRITE_TEST_09""} ,""cardcode"":""1130641""}"
                sParameters = "{""customdata"":""" & oCompany.CompanyDB & """}"
                If sExtKey.Trim = "" Then
                    sData = "{""parameters"":" & sParameters & " ,""cardcode"":""" & sCardCode & """}"
                Else
                    sParametersEncrypted = oCISDLL2.Encrypt(sExtKey, sParameters)
                    sData = "{""parameters"":""" & sParametersEncrypted & """ ,""cardcode"":""" & sCardCode & """}"
                End If


                oB1ToCIS_WS = New B1ToCIS_WS(sExtUrl)

                'If oCISDLL2.sTestCompany = "" Then
                'sSource = "DEBUG"
                ' Else
                sSource = "OCRD"
                'End If
                Try
                    sResult = oB1ToCIS_WS.Perform(sHandshake, sSource, "UPDATECUSTOMER", sData)
                Catch ex As Exception
                    Dim ex1 As New Exception("oB1ToCIS_WS.Perform " & ex.Message & " Url: " & sExtUrl)
                    Throw ex1
                End Try
                If sResult.Substring(0, 16) = "{""success"":false" Then
                    Dim ex1 As New Exception("oB1ToCIS_WS.Perform Result: " & sResult)
                    Throw ex1
                End If



            Else
                'Use the DIAPI

                rs = oCompany.GetBusinessObject(BoRecordset)
                If bLeads = True Then
                    sSQL = "SELECT * FROM OCRD WHERE (""CardType"" = 'C' or ""CardType"" = 'L')  AND ""CardCode"" = '" & sCardCode.Trim & "'"
                Else
                    sSQL = "SELECT * FROM OCRD WHERE ""CardType"" = 'C' AND ""CardCode"" = '" & sCardCode.Trim & "'"
                End If

                rs.DoQuery(sSQL)
                If rs.RecordCount < 1 Then
                    Dim ex As New Exception("SyncOneBP. BP not found: " & sCardCode)
                    Throw ex
                End If


                If sSynch = "D" Then
                    oCISDLL2.HandleOneDealer(sCardCode, sShipTo, oCompany)
                Else
                    oCISDLL2.HandleOneBP(sCardCode, sShipTo, oCompany, "0", sErrMsg, True)
                    If sErrMsg.Trim <> "" Then
                        oApplication.SetStatusBarMessage(sErrMsg, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
                        oApplication.MessageBox(sErrMsg)
                    End If
                End If

            End If

        Catch ex As Exception
            Dim ex1 As New Exception("SyncOneBP " & ex.Message)
            Throw ex1

        End Try


    End Sub
    'Private Sub HandleOneBPForm(oDBDS As SAPbouiCOM.DBDataSource, oDBDS2 As SAPbouiCOM.DBDataSource, sUpdateShipTo As String)
    '    Dim qryInput As New CIS_API.clsLocationQueryInput
    '    Dim FilterList(0) As CIS_API.clsLocationFilter
    '    Dim oqryResponse As CIS_API.clsCustomerQueryResponse
    '    Dim oCreateCustomerResponse As CIS_API.clsCreateCustomerResponse
    '    Dim oUpdateCustomerResponse As CIS_API.clsUpdateCustomerResponse
    '    Dim oResponse As CIS_API.clsGetCustomerResponse
    '    Dim oCustomer As CIS_API.clsCustomer, iErr, iRet As Integer, sCISCustId, sCISEntityID, sErr, sMSG As String
    '    Dim bfound As Boolean, sCardCode, sCardType As String, oCombo As SAPbouiCOM.ComboBox


    '    Try


    '        sCardCode = oDBDS.GetValue("CardCode", 0)
    '        sCardType = oDBDS.GetValue("CardType", 0)
    '        If sCardType.Trim <> "C" Then
    '            Exit Sub
    '        End If

    '        bfound = CISCustomerQuery(oCIS_API, sCardCode, oCustomer)

    '        If bfound = True Then
    '            'Update Existing
    '            sCISCustId = oCustomer.CustomerId
    '            '
    '            '
    '            CISCustomerFieldsRecordSet(oCustomer, oDBDS)
    '            'CISCustomerFieldsRecordSet(oCustomer, oDBDS)
    '            oUpdateCustomerResponse = oCIS_API.UpdateCustomer(oCustomer, Nothing)
    '            If oUpdateCustomerResponse.success = True Then
    '                'OK - Do Nothing
    '            Else
    '                Dim ex As New Exception("Failed to update Customer " & sCardCode & " " & oUpdateCustomerResponse.message)
    '                Throw ex
    '            End If

    '            'If oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value.ToString.Trim = sCISCustId.ToString.Trim _
    '            '    And oBP.UserFields.Fields.Item("U_JC1_CIS_Num").Value.ToString.Trim = oCustomer.CustomerNumber.Trim Then
    '            '    'Do nothing
    '            'Else
    '            '    'This causes a multi user conflict if called by the form - modified by another user - not needed most of the time, however.
    '            ' oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value = sCISCustId.ToString.Trim
    '            '    oBP.UserFields.Fields.Item("U_JC1_CIS_Num").Value = oCustomer.CustomerNumber.Trim
    '            '    iRet = oBP.Update
    '            '    If iRet <> 0 Then
    '            '        oCompany.GetLastError(iErr, sErr)
    '            '        Dim ex As New Exception(" Error updating BP " & oBP.CardCode & " " & sErr)
    '            '        'Throw ex
    '            '    End If

    '            'End If

    '        Else

    '            'Create New
    '            oCustomer = New CIS_API.clsCustomer
    '            'CISCustomerFieldsForm(oCustomer, oForm)
    '            CISCustomerFieldsRecordSet(oCustomer, oDBDS)
    '            oCustomer.CustomerNumber = sCardCode
    '            '
    '            oCreateCustomerResponse = oCIS_API.CreateCustomer(oCustomer, Nothing)
    '            If oCreateCustomerResponse.success = True Then
    '                sCISCustId = oCreateCustomerResponse.CustomerId.ToString
    '                '    rs.Fields.Item("U_JC1_CIS_Id").Value = sCISCustId
    '                '    oResponse = oCIS_API.GetCustomer(sCISCustId)
    '                '    oCustomer = oResponse.Customer
    '                '    rs.Fields.Item("U_JC1_CIS_Num").Value = oCustomer.CustomerNumber.Trim
    '                '    iRet = oBP.Update
    '                '    If iRet <> 0 Then
    '                '        oCompany.GetLastError(iErr, sErr)
    '                '        Dim ex As New Exception(sErr)
    '                '        Throw ex
    '                '    End If
    '            Else
    '                Dim ex As New Exception("Failed to create Customer" & sCardCode & " " & oCreateCustomerResponse.message)
    '                Throw ex
    '            End If

    '        End If



    '        If sUpdateShipTo = "Y" Then



    '            HandleShipToRecordSet(oDBDS, oDBDS2, sCardCode, sCISCustId)


    '        End If

    '    Catch ex As Exception

    '        sMSG = "Error in HandleOneBPRecordset: " & ex.Message
    '        Dim ex1 As New Exception(sMSG)
    '        Throw ex1

    '    End Try

    'End Sub
    'Private Sub HandleOneBPRecordset(oForm As SAPbouiCOM.Form, sUpdateShipTo As String)
    '    Dim qryInput As New CIS_API.clsLocationQueryInput
    '    Dim FilterList(0) As CIS_API.clsLocationFilter
    '    Dim oqryResponse As CIS_API.clsCustomerQueryResponse
    '    Dim oCreateCustomerResponse As CIS_API.clsCreateCustomerResponse
    '    Dim oUpdateCustomerResponse As CIS_API.clsUpdateCustomerResponse
    '    Dim oResponse As CIS_API.clsGetCustomerResponse
    '    Dim oCustomer As CIS_API.clsCustomer, iErr, iRet As Integer, sCISCustId, sCISEntityID, sErr, sMSG As String
    '    Dim bfound As Boolean, oDBDS, oDBDS2 As SAPbouiCOM.DBDataSource, sCardCode As String

    '    Try

    '        oDBDS = oForm.DataSources.DBDataSources.Item("OCRD")
    '        oDBDS2 = oForm.DataSources.DBDataSources.Item("CRD1")
    '        sCardCode = oDBDS.GetValue("CardCode", 0)


    '        bfound = CISCustomerQuery(oCIS_API, sCardCode, oCustomer)

    '        If bfound = True Then
    '            'Update Existing
    '            sCISCustId = oCustomer.CustomerId
    '            '
    '            CISCustomerFieldsRecordSet(oCustomer, oDBDS)
    '            oUpdateCustomerResponse = oCIS_API.UpdateCustomer(oCustomer, Nothing)
    '            If oUpdateCustomerResponse.success = True Then
    '                'OK - Do Nothing
    '            Else
    '                Dim ex As New Exception("Failed to update Customer " & sCardCode & " " & oUpdateCustomerResponse.message)
    '                Throw ex
    '            End If

    '            'If oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value.ToString.Trim = sCISCustId.ToString.Trim _
    '            '    And oBP.UserFields.Fields.Item("U_JC1_CIS_Num").Value.ToString.Trim = oCustomer.CustomerNumber.Trim Then
    '            '    'Do nothing
    '            'Else
    '            '    'This causes a multi user conflict if called by the form - modified by another user - not needed most of the time, however.
    '            ' oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value = sCISCustId.ToString.Trim
    '            '    oBP.UserFields.Fields.Item("U_JC1_CIS_Num").Value = oCustomer.CustomerNumber.Trim
    '            '    iRet = oBP.Update
    '            '    If iRet <> 0 Then
    '            '        oCompany.GetLastError(iErr, sErr)
    '            '        Dim ex As New Exception(" Error updating BP " & oBP.CardCode & " " & sErr)
    '            '        'Throw ex
    '            '    End If

    '            'End If

    '        Else

    '            'Create New
    '            oCustomer = New CIS_API.clsCustomer
    '            CISCustomerFieldsRecordSet(oCustomer, oDBDS)
    '            oCustomer.CustomerNumber = sCardCode
    '            '
    '            oCreateCustomerResponse = oCIS_API.CreateCustomer(oCustomer, Nothing)
    '            If oCreateCustomerResponse.success = True Then
    '                sCISCustId = oCreateCustomerResponse.CustomerId.ToString
    '                '    rs.Fields.Item("U_JC1_CIS_Id").Value = sCISCustId
    '                '    oResponse = oCIS_API.GetCustomer(sCISCustId)
    '                '    oCustomer = oResponse.Customer
    '                '    rs.Fields.Item("U_JC1_CIS_Num").Value = oCustomer.CustomerNumber.Trim
    '                '    iRet = oBP.Update
    '                '    If iRet <> 0 Then
    '                '        oCompany.GetLastError(iErr, sErr)
    '                '        Dim ex As New Exception(sErr)
    '                '        Throw ex
    '                '    End If
    '            Else
    '                Dim ex As New Exception("Failed to create Customer" & sCardCode & " " & oCreateCustomerResponse.message)
    '                Throw ex
    '            End If

    '        End If



    '        If sUpdateShipTo = "Y" Then

    '            HandleShipToRecordSet(oDBDS, oDBDS2, sCardCode, sCISCustId)


    '        End If

    '    Catch ex As Exception

    '        sMSG = "Error in HandleOneBPRecordset: " & ex.Message
    '        Dim ex1 As New Exception(sMSG)
    '        Throw ex1

    '    End Try

    'End Sub
    Private Sub SyncOneItem(oForm As SAPbouiCOM.Form)
        Dim sItemCode As String, oItemObject As SAPbobsCOM.Items
        Dim bOK As Boolean, sYN As String
        Dim FieldList As CIS_API.clsGetAggregateFieldsResponse
        Dim sSync As String, oDBDS As SAPbouiCOM.DBDataSource


        oDBDS = oForm.DataSources.DBDataSources.Item("OITM")
        sSync = oDBDS.GetValue("U_JC1Synch", 0)

        If sSync <> "Y" Then
            Exit Sub
        End If

        FieldList = oCIS_API.GetAggregateFieldList()

        sItemCode = oForm.Items.Item("5").Specific.Value
        oItemObject = oCompany.GetBusinessObject(oItems)
        bOK = oItemObject.GetByKey(sItemCode)
        If bOK = False Then
            Dim ex As New Exception("SyncOneItem. Item not found: " & sItemCode)
            Throw ex
        End If

        GetOneConfigRec("CISSyncz", sYN, sValue)
        If sYN = "Y" Then
            HandleOneItem(oItemObject, FieldList)
        End If

    End Sub
    Private Sub SyncOneResource(oForm As SAPbouiCOM.Form)
        Dim sItemCode As String, sItemName As String
        Dim bOK As Boolean, sYN, sSQL As String, rs As SAPbobsCOM.Recordset

        sItemCode = oForm.Items.Item("1470000013").Specific.Value
        sItemName = oForm.Items.Item("1470000015").Specific.Value

        If sItemCode.Trim = "" Or sItemName.Trim = "" Then

            Exit Sub
        End If

        GetOneConfigRec("CISSyncz", sYN, sValue)
        If sYN = "Y" Then
            HandleOneResourceStage(sItemCode, sItemName, CIS_API.AggregateType.Resource)
        End If

    End Sub
    Private Sub EventHandler672(ByVal oForm As SAPbouiCOM.Form, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)

        Dim oItem, oItem1, oItem2, oItem3 As SAPbouiCOM.Item
        Dim oBtn As SAPbouiCOM.Button, ar() As String
        Dim oCombo As SAPbouiCOM.ComboBox

        If pVal.Before_Action = True Then

        Else 'pVal.Before_Action = False

            If pVal.EventType = et_FORM_LOAD Then

                If bBOMConf Then

                    'Add Buttons Here
                    oItem1 = oForm.Items.Item("5")
                    '
                    oItem = oForm.Items.Add("btnConfig", it_BUTTON)
                    oBtn = oItem.Specific
                    oBtn.Caption = "Configure"
                    oItem.Top = oItem1.Top
                    oItem.Left = oItem1.Left + oItem1.Width + 4
                    oItem.Width = 100
                    oItem.Height = oItem1.Height

                    oItem2 = oForm.Items.Add("btnGetCfg", it_BUTTON)
                    oBtn = oItem2.Specific
                    oBtn.Caption = "Get Configuration"
                    oItem2.Top = oItem.Top + 28
                    oItem2.Left = oItem.Left
                    oItem2.Width = oItem.Width
                    oItem2.Height = oItem.Height

                    If bValidateCfg Then
                        oItem3 = oForm.Items.Add("btnVldtCfg", it_BUTTON)
                        oBtn = oItem3.Specific
                        oBtn.Caption = "Validate Item"
                        oItem3.Top = oItem2.Top + oItem2.Height + 2
                        oItem3.Left = oItem2.Left
                        oItem3.Width = oItem2.Width
                        If sBtnCpyCnfg.Trim <> "" Then
                            ar = sBtnGetConfig.Split(",")
                            oItem3.Left = ar(0)
                            oItem3.Top = ar(1)
                            oItem3.Width = ar(2)
                            oItem3.Height = ar(3)
                        End If

                    End If

                End If


            End If


            If pVal.EventType = et_ITEM_PRESSED Then
                If pVal.ItemUID = "btnConfig" Then

                    ConfiguratorButtonBOM(oForm)

                ElseIf pVal.ItemUID = "btnGetCfg" Then

                    GetCurrentConfigurationBOM(oForm)

                ElseIf pVal.ItemUID = "btnVldtCfg" Then

                    ValidateConfigurationBOM(oForm)

                ElseIf pVal.ItemUID = "1" Then

                End If

            End If


        End If

    End Sub
    Private Sub EventHandler65211(ByVal oForm As SAPbouiCOM.Form, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim oItem, oItem1, oItem2 As SAPbouiCOM.Item
        Dim oBtn As SAPbouiCOM.Button

        If pVal.Before_Action = True Then

        Else 'pVal.Before_Action = False

            If pVal.EventType = et_FORM_LOAD Then

                If bProdWO Then

                    'Add Buttons Here
                    oItem1 = oForm.Items.Item("20")
                    '
                    oItem = oForm.Items.Add("btnConfig", it_BUTTON)
                    oBtn = oItem.Specific
                    oBtn.Caption = "Configure"
                    oItem.Top = oItem1.Top
                    oItem.Left = oItem1.Left + oItem1.Width + 4
                    oItem.Width = 100
                    oItem.Height = oItem1.Height

                    oItem2 = oForm.Items.Add("btnGetCfg", it_BUTTON)
                    oBtn = oItem2.Specific
                    oBtn.Caption = "Get Configuration"
                    oItem2.Top = oItem.Top + oItem.Height + 2
                    oItem2.Left = oItem.Left
                    oItem2.Width = oItem.Width
                    oItem2.Height = oItem.Height

                End If
            End If


            If pVal.EventType = et_ITEM_PRESSED Then
                If pVal.ItemUID = "btnConfig" Then

                    ConfiguratorButtonWO(oForm)

                ElseIf pVal.ItemUID = "btnGetCfg" Then

                    GetCurrentConfigurationBOM(oForm, True)

                ElseIf pVal.ItemUID = "1" Then

                End If

            End If


        End If

    End Sub
    Private Sub EventHandlerMarketingDocs(ByVal oForm As SAPbouiCOM.Form, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim sUserName As String, sCCOK As String, oItem As SAPbouiCOM.Item, sSuperUser As String, oFormUser As SAPbouiCOM.Form
        Dim oBtn As SAPbouiCOM.Button, oItem1, oItem2, oItem3 As SAPbouiCOM.Item, sOrder, sDate, sFileName As String
        Dim sMID, sCID As String, oEdit As SAPbouiCOM.EditText, sCaption As String
        Dim oMatrix As SAPbouiCOM.Matrix, iRow, iid As Integer, oCol As SAPbouiCOM.Column, ar() As String
        Dim bConfigButtons As Boolean, oDBDS As SAPbouiCOM.DBDataSource, sCustPath, sVendPath As String
        Dim s As String, oCombo As SAPbouiCOM.ComboBox, oStatic As SAPbouiCOM.StaticText
        Dim sCardCode, sPriceLst As String

        Try

            ' Suppress marketing documents that are not enabled
            bConfigButtons = True

            Select Case oForm.TypeEx
                Case "139"
                    oDBDS = oForm.DataSources.DBDataSources.Item("ORDR")
                    If bSalesOrder = False Then bConfigButtons = False
                Case "149"
                    oDBDS = oForm.DataSources.DBDataSources.Item("OQUT")
                    If bQuote = False Then bConfigButtons = False
                Case "133"
                    oDBDS = oForm.DataSources.DBDataSources.Item("OINV")
                    If bInvoice = False Then bConfigButtons = False
            End Select

            sCCOK = ""
            sSuperUser = ""
            If pVal.Before_Action = True Then
                If pVal.EventType = et_ITEM_PRESSED Then
                    If pVal.ItemUID = "1" Then
                        oForm.DataSources.UserDataSources.Item("LastMode").Value = oForm.Mode.ToString
                    End If
                End If

                'If pVal.EventType = et_DOUBLE_CLICK Then
                '    If pVal.Modifiers = SAPbouiCOM.BoModifiersEnum.mt_CTRL Then
                '        ReOpenConfiguration(oForm, pVal.Row, iid)
                '        oMatrix = oForm.Items.Item("38").Specific
                '        oMatrix.SetCellFocus(pVal.Row, "1")
                '        If Not oMatrix.IsRowSelected(pVal.Row) Then
                '            oCol = oMatrix.Columns.Item("0")
                '            oCol.Cells.Item(pVal.Row).Click()
                '        End If
                '        oMatrix.SetCellFocus(pVal.Row, "1")
                '        BubbleEvent = False
                '        Exit Sub
                '    End If

                'End If


                If pVal.EventType = et_FORM_LOAD Then

                    AddUserDataSources(oForm)
                End If

            ElseIf pVal.Before_Action = False Then

                If pVal.EventType = et_FORM_LOAD Then

                    oItem1 = oForm.Items.Item("30")

                    'Add Buttons Here
                    If bConfigButtons = True Then
                        '
                        oItem = oForm.Items.Add("btnConfig", it_BUTTON)
                        oBtn = oItem.Specific
                        If sBtnConCp.Trim <> "" Then
                            oBtn.Caption = sBtnConCp.Trim
                        Else
                            oBtn.Caption = "Configure"
                        End If
                        oItem.Top = oItem1.Top + 28
                        oItem.Left = oItem1.Left
                        'oItem1 = oForm.Items.Item("10000330")
                        oItem.Width = oItem1.Width
                        If sBtnConfig.Trim <> "" Then
                            ar = sBtnConfig.Split(",")
                            oItem.Left = ar(0)
                            oItem.Top = ar(1)
                            oItem.Width = ar(2)
                            oItem.Height = ar(3)
                        End If
                        oItem.Visible = True
                        '
                        oItem2 = oForm.Items.Add("btnGetCfg", it_BUTTON)
                        oBtn = oItem2.Specific
                        If sBtnGetCp.Trim <> "" Then
                            oBtn.Caption = sBtnGetCp.Trim
                        Else
                            oBtn.Caption = "Get Configuration"
                        End If
                        oItem2.Top = oItem.Top
                        oItem2.Left = oItem.Left + oItem.Width + 6
                        oItem2.Width = oItem.Width
                        If sBtnGetConfig.Trim <> "" Then
                            ar = sBtnGetConfig.Split(",")
                            oItem2.Left = ar(0)
                            oItem2.Top = ar(1)
                            oItem2.Width = ar(2)
                            oItem2.Height = ar(3)
                        End If
                        oItem2.Visible = True


                        If UCase(sIntegration) = "PROCESSFORCE" Then
                            oItem3 = oForm.Items.Add("btnCrtMfo", it_BUTTON)
                            oBtn = oItem3.Specific
                            oBtn.Caption = "Create Mfg Orders"
                            oItem3.Top = oItem.Top + oItem.Height + 2
                            oItem3.Left = oItem.Left + oItem.Width + 6
                            oItem3.Width = oItem.Width
                        End If

                        If bBtnCpyCnfg And bValidateCfg = False Then
                            'Cannot be both bBtnCpyCnfg And bValidateCfg 
                            oItem3 = oForm.Items.Add("btnCpyCfg", it_BUTTON)
                            oBtn = oItem3.Specific
                            oBtn.Caption = "Copy Configuration"
                            oItem3.Top = oItem.Top + oItem.Height + 2
                            oItem3.Left = oItem.Left
                            oItem3.Width = oItem.Width
                            If sBtnCpyCnfg.Trim <> "" Then
                                ar = sBtnGetConfig.Split(",")
                                If ar.Length < 4 Then
                                    'overwrite the caption
                                    oBtn.Caption = sBtnCpyCnfg
                                Else
                                    'or change the button location
                                    oItem3.Left = ar(0)
                                    oItem3.Top = ar(1)
                                    oItem3.Width = ar(2)
                                    oItem3.Height = ar(3)
                                End If
                            End If

                        End If

                        If bValidateCfg Then
                            oItem3 = oForm.Items.Add("btnVldtCfg", it_BUTTON)
                            oBtn = oItem3.Specific
                            oBtn.Caption = "Validate Item"
                            oItem3.Top = oItem.Top + oItem.Height + 2
                            oItem3.Left = oItem.Left
                            oItem3.Width = oItem.Width
                            If sBtnCpyCnfg.Trim <> "" Then
                                ar = sBtnGetConfig.Split(",")
                                oItem3.Left = ar(0)
                                oItem3.Top = ar(1)
                                oItem3.Width = ar(2)
                                oItem3.Height = ar(3)
                            End If

                        End If

                    End If

                    If bPriceLst = True Then
                        'Add label
                        oItem3 = oForm.Items.Add("JC1LPrcLs1", it_STATIC)
                        If bBtnCpyCnfg Or bValidateCfg Then
                            oItem3.Top = oItem.Top + 44
                        Else
                            oItem3.Top = oItem.Top + 22
                        End If
                        oItem3.Left = oItem.Left
                        oItem3.Width = oItem.Width
                        oItem3.Height = oItem.Height
                        oStatic = oItem3.Specific
                        oStatic.Caption = "Price List:"
                        'Add Combo Box and populate
                        oItem3 = oForm.Items.Add("JC1CPrcLst", it_COMBO_BOX)
                        If bBtnCpyCnfg Or bValidateCfg Then
                            oItem3.Top = oItem2.Top + 44
                        Else
                            oItem3.Top = oItem2.Top + 22
                        End If
                        oItem3.Left = oItem2.Left
                        oItem3.Width = oForm.Items.Item("29").Width
                        oItem3.Height = oItem2.Height
                        oCombo = oItem3.Specific
                        oItem3.DisplayDesc = True
                        PopulateComboBox(oForm.UniqueID, "JC1CPrcLst", "Select ""ListNum"", ""ListName"" from OPLN")
                    End If

                    If oCISDLL2.sCustomerConfirmation.Trim = "Y" Then

                        oItem = oForm.Items.Add("btnCustCnf", it_BUTTON)
                        oBtn = oItem.Specific
                        oBtn.Caption = "Customer Confirmation"
                        oItem.Top = oItem1.Top + 28 + 20
                        oItem.Left = oItem1.Left
                        'oItem1 = oForm.Items.Item("10000330")
                        oItem.Width = oItem1.Width
                        'If sBtnConfig.Trim <> "" Then
                        '    ar = sBtnConfig.Split(",")
                        '    oItem.Left = ar(0)
                        '    oItem.Top = ar(1)
                        '    oItem.Width = ar(2)
                        '    oItem.Height = ar(3)
                        'End If
                        oItem.Visible = True
                    End If

                    If oCISDLL2.sVendorConfirmation.Trim = "Y" Then
                        oItem = oForm.Items.Add("btnVendCnf", it_BUTTON)
                        oBtn = oItem.Specific
                        oBtn.Caption = "Vendor Confirmation"
                        oItem.Top = oItem1.Top + 28 + 20
                        oItem.Left = oItem1.Left + oItem1.Width + 6
                        'oItem1 = oForm.Items.Item("10000330")
                        oItem.Width = oItem1.Width
                        'If sBtnConfig.Trim <> "" Then
                        '    ar = sBtnConfig.Split(",")
                        '    oItem.Left = ar(0)
                        '    oItem.Top = ar(1)
                        '    oItem.Width = ar(2)
                        '    oItem.Height = ar(3)
                        'End If
                        oItem.Visible = True
                    End If


                ElseIf pVal.EventType = et_FORM_CLOSE Then

                ElseIf pVal.EventType = et_VALIDATE Then

                    If pVal.ItemUID = "4" Then
                        If pVal.InnerEvent = False Then
                            SetDefaultPriceList(oForm)
                        End If
                    End If

                    If pVal.ItemUID = "38" Then
                        If pVal.ColUID = "U_JC1VndId" Then
                            If pVal.InnerEvent = False Then
                                GetVendorSmtPartForDoc(oForm, pVal.Row)
                            End If
                        End If

                    End If

                ElseIf pVal.EventType = et_CHOOSE_FROM_LIST Then

                    If pVal.InnerEvent = True And pVal.ItemUID = "4" Then

                        Dim sCFL_ID As String, oCFLEvent As SAPbouiCOM.IChooseFromListEvent, o As Object
                        Dim oDataTable As SAPbouiCOM.DataTable, oCFL As SAPbouiCOM.ChooseFromList, sCust As String

                        oCFLEvent = pVal

                        sCFL_ID = oCFLEvent.ChooseFromListUID

                        oCFL = oForm.ChooseFromLists.Item(sCFL_ID)
                        oDataTable = pVal.SelectedObjects
                        If IsNothing(oDataTable) Then
                            sCust = ""
                        Else
                            If IsNothing(oDataTable.GetValue("CardCode", 0)) Then
                                sCust = ""
                            Else
                                Try
                                    o = oDataTable.GetValue("CardCode", 0)
                                    sCust = o.ToString
                                Catch
                                    sCust = ""
                                End Try
                            End If
                        End If
                        SetDefaultPriceList(oForm, sCust)
                    End If

                ElseIf pVal.EventType = et_ITEM_PRESSED Then
                    If pVal.ItemUID = "btnConfig" Then

                        ConfiguratorButton(oForm)

                    ElseIf pVal.ItemUID = "btnGetCfg" Then

                        oMatrix = oForm.Items.Item("38").Specific
                        iRow = oMatrix.GetNextSelectedRow(0)
                        If iRow < 1 Then
                            oApplication.SetStatusBarMessage("Highight row to Get Configuration", SAPbouiCOM.BoMessageTime.bmt_Short, True)
                            Exit Sub
                        End If

                        GetCurrentConfiguration(oForm, iRow)
                        HandleAlternatePrices(oForm, iRow)

                    ElseIf pVal.ItemUID = "btnCrtMfo" Then

                        If oForm.Mode <> SAPbouiCOM.BoFormMode.fm_OK_MODE Then
                            oApplication.SetStatusBarMessage("Add or Update to Create Mfg Order", SAPbouiCOM.BoMessageTime.bmt_Short, True)
                            Exit Sub
                        End If

                        CreateProcessForceMFO(oForm, 0)


                    ElseIf pVal.ItemUID = "btnCpyCfg" Then

                        oMatrix = oForm.Items.Item("38").Specific
                        iRow = oMatrix.GetNextSelectedRow(0)
                        If iRow < 1 Then
                            oApplication.SetStatusBarMessage("Highight row to Copy Configuration", SAPbouiCOM.BoMessageTime.bmt_Short, True)
                            Exit Sub
                        End If

                        CopyConfiguration(oForm, iRow)

                    ElseIf pVal.ItemUID = "btnVldtCfg" Then

                        oMatrix = oForm.Items.Item("38").Specific
                        iRow = oMatrix.GetNextSelectedRow(0)


                        If iRow < 1 Then
                            oApplication.SetStatusBarMessage("Highight row to Validate Configuration", SAPbouiCOM.BoMessageTime.bmt_Short, True)
                            Exit Sub
                        End If


                        ValidateConfiguration(oForm, iRow)


                    ElseIf pVal.ItemUID = "btnCustCnf" Then

                        GetCISDocument(oForm, "CUSTOMERCONFIRMATION")
                        'sCustPath = oDBDS.GetValue("U_JC1_CCustPth", 0)
                        'OpenFile(sCustPath, oApplication)

                    ElseIf pVal.ItemUID = "btnVendCnf" Then

                        GetCISDocument(oForm, "FACTORYCONFIRMATION")
                        'sVendPath = oDBDS.GetValue("U_JC1_CVendPth", 0)
                        'OpenFile(sVendPath, oApplication)

                    ElseIf pVal.ItemUID = "1" Then
                        If oForm.DataSources.UserDataSources.Item("LastMode").Value = SAPbouiCOM.BoFormMode.fm_FIND_MODE.ToString And pVal.Action_Success = True Then
                            '
                        End If

                    End If

                End If

            End If 'pVal.Before_Action = False

        Catch ex As Exception

            s = ex.StackTrace & " | " & ex.Message
            Throw ex
        End Try


    End Sub

    Private Sub HandleAlternatePrices(oForm As SAPbouiCOM.Form, iRow As Integer)
        Dim sItemCode, sItemList, ErrMsg As String
        Dim dTotal1 As Double, dTotal2 As Double, dTotal3 As Double
        Dim oMatrix As SAPbouiCOM.Matrix, oCol As SAPbouiCOM.Column, bOK As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        rs = oCompany.GetBusinessObject(BoRecordset)

        Try

            If bAltPrLst = False Then
                Exit Sub
            End If

            oMatrix = oForm.Items.Item("38").Specific
            oCol = oMatrix.Columns.Item("1")
            sItemCode = oCol.Cells.Item(iRow).Specific.Value
            If sItemCode.Trim = "" Then
                Exit Sub
            End If

            sSQL = " Select ""U_JC1BOM"" from OITM Where ""ItemCode"" = '" & sItemCode.Trim & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount < 1 Then
                oApplication.MessageBox("Missing Item: " & sItemCode.Trim)
                Exit Sub
            End If

            sItemList = rs.Fields.Item(0).Value

            If 1 = 2 Then
                sItemList = ";ItemId:ITEM: RL_SERIES;Quantity:1;ItemId:ITEM: RL_OP_USA-US;Quantity:1"
            End If

            bOK = oCISDLL2.GetAlternatePriceTotals(oCompany, sItemList, dTotal1, dTotal2, dTotal3, ErrMsg)
            If bOK = False Then
                Dim ex1 As New Exception("GetAlternatePriceTotals: " & ErrMsg)
                Throw ex1
            End If


            oCol = oMatrix.Columns.Item("U_JC1_Price5")
            oCol.Cells.Item(iRow).Specific.Value = dTotal1.ToString

            oCol = oMatrix.Columns.Item("U_JC1_Price10")
            oCol.Cells.Item(iRow).Specific.Value = dTotal2.ToString

            oCol = oMatrix.Columns.Item("U_JC1_Price15")
            oCol.Cells.Item(iRow).Specific.Value = dTotal3.ToString



        Catch ex As Exception

            Dim ex1 As New Exception("HandleAlternatePrices: " & ex.Message & " " & ex.StackTrace)
            Throw ex1

        End Try

    End Sub
    Private Sub GetVendorSmtPartForDoc(oForm As SAPbouiCOM.Form, iRow As Integer)
        Dim sVendor, sItemCode, sSmtPart, sVndSmtPart, sErr, sItemList, sModel As String, dVendCost As Double
        Dim oMatrix As SAPbouiCOM.Matrix, oCol As SAPbouiCOM.Column, bOK As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL As String

        rs = oCompany.GetBusinessObject(BoRecordset)

        If bVndSmtPt = False Then
            Exit Sub
        End If

        oMatrix = oForm.Items.Item("38").Specific
        oCol = oMatrix.Columns.Item("U_JC1VndId")
        sVendor = oCol.Cells.Item(iRow).Specific.Value
        If sVendor.Trim = "" Then
            Exit Sub
        End If

        oCol = oMatrix.Columns.Item("1")
        sItemCode = oCol.Cells.Item(iRow).Specific.Value
        If sItemCode.Trim = "" Then
            Exit Sub
        End If

        oCol = oMatrix.Columns.Item("U_JC1SMTPT")
        sSmtPart = oCol.Cells.Item(iRow).Specific.Value
        If sSmtPart.Trim = "" Then
            Exit Sub
        End If

        sModel = ""
        oCol = oMatrix.Columns.Item("U_JC1Model")
        sModel = oCol.Cells.Item(iRow).Specific.Value
        If sModel.Trim = "" Then
            Exit Sub
        End If

        sSQL = " Select ""U_JC1BOM"" from OITM Where ""ItemCode"" = '" & sItemCode.Trim & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount < 1 Then
            oApplication.MessageBox("Missing Item: " & sItemCode.Trim)
            Exit Sub
        End If
        sItemList = rs.Fields.Item(0).Value
        '";SIG110 X630,1;SIG201 X630,2;TL0725 X630,3"

        bOK = oCISDLL2.GetVendorSmartPart(oCompany, sVendor, sModel, sSmtPart, sItemList.Trim, sVndSmtPart, dVendCost, sErr)

        If bOK = False Then
            oApplication.MessageBox(sErr)
        End If


        oCol = oMatrix.Columns.Item("U_JC1VNDSP")
        oCol.Cells.Item(iRow).Specific.Value = sVndSmtPart

        oCol = oMatrix.Columns.Item("U_JC1VndCst")
        oCol.Cells.Item(iRow).Specific.Value = dVendCost.ToString


    End Sub
    Private Sub SetDefaultPriceList(oForm As SAPbouiCOM.Form, Optional sCardCode As String = "")
        Dim sSQL, sPriceLst As String, rs As SAPbobsCOM.Recordset
        Dim oCombo As SAPbouiCOM.ComboBox, oEdit As SAPbouiCOM.EditText


        If bPriceLst Then

            rs = oCompany.GetBusinessObject(BoRecordset)
            oCombo = oForm.Items.Item("JC1CPrcLst").Specific
            If sCardCode = "" Then
                sCardCode = oForm.Items.Item("4").Specific.Value
            End If

            '
            sSQL = "Select ""ListNum"" from OCRD Where ""CardCode"" = '" & sCardCode.Trim & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sPriceLst = rs.Fields.Item(0).Value
                Try
                    oCombo.Select(sPriceLst, SAPbouiCOM.BoSearchKey.psk_ByValue)
                Catch ex As Exception
                    sCardCode = sCardCode
                End Try
            End If
        End If


    End Sub
    Private Sub PopulateComboBox(ByVal sFormUID As String, ByVal sCombo As String, ByVal sSQL As String, Optional ByVal sMatrix As String = "", Optional bDesc As Boolean = False)
        Dim rs As SAPbobsCOM.Recordset, oCombo As SAPbouiCOM.ComboBox, oForm As SAPbouiCOM.Form
        Dim oMatrix As SAPbouiCOM.Matrix, oVV As SAPbouiCOM.ValidValues, oCol As SAPbouiCOM.Column, v1 As String, v2 As String

        oForm = oApplication.Forms.Item(sFormUID)


        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = sSQL
        rs.DoQuery(sSQL)

        If sMatrix = "" Then
            oCombo = oForm.Items.Item(sCombo).Specific
            Do While Not rs.EoF
                If bDesc Then
                    v1 = rs.Fields.Item(1).Value
                    v2 = rs.Fields.Item(0).Value
                Else
                    v1 = rs.Fields.Item(0).Value
                    v2 = rs.Fields.Item(1).Value
                End If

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
            Do While Not rs.EoF
                oVV.Add(rs.Fields.Item(0).Value, rs.Fields.Item(1).Value)
                rs.MoveNext()
            Loop

        End If


    End Sub
    Private Sub RefreshSalesForm(oForm As SAPbouiCOM.Form, sDocNum As String)
        Dim oEditText As SAPbouiCOM.EditText, oItem As SAPbouiCOM.Item


        If oForm.Mode <> SAPbouiCOM.BoFormMode.fm_OK_MODE Then
            oApplication.SetStatusBarMessage("Refresh Form Manually!")
            Exit Sub
        End If

        oForm.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE

        oEditText = oForm.Items.Item("8").Specific

        oEditText.Value = sDocNum

        oItem = oForm.Items.Item("1")

        oItem.Click()


    End Sub


    Private Sub GetCISDocument(oForm As SAPbouiCOM.Form, sType As String)
        Dim oDBDS As SAPbouiCOM.DBDataSource, iQuoteId As Integer

        oDBDS = oForm.DataSources.DBDataSources.Item("ORDR")
        Try
            iQuoteId = oDBDS.GetValue("U_JC1_CIS_Id", 0)
        Catch ex As Exception
            iQuoteId = 0
            Exit Sub
        End Try


        DisplayOnePDF(oForm, sType, iQuoteId)

    End Sub
    Private Sub DisplayOnePDF(oForm As SAPbouiCOM.Form, sType As String, iQuoteId As Integer)
        Dim uds As SAPbouiCOM.UserDataSource
        Dim arBytes As Byte(), bFound As Boolean, pUnmanagedBytes As IntPtr, nLength As Integer
        Dim oCombo As SAPbouiCOM.ComboBox, oOrd As SAPbobsCOM.Documents
        Dim ierr, iret As Integer, serr As String, sFileName, sFullPath, sSuffix As String

        Try

            If sType = "CUSTOMERCONFIRMATION" Then
                sSuffix = "_CC.PDF"
            Else
                sSuffix = "_FC.PDF"
            End If

            bFound = oCISDLL2.GetQuoteReport(iQuoteId, sType, arBytes)
            If bFound Then
                sFileName = iQuoteId.ToString & sSuffix
                sFullPath = oCISDLL2.sAttachmentPath & sFileName
                oCISDLL2.WriteByteArrayToFile(arBytes, sFullPath)
                OpenFile(sFullPath, oApplication)

            Else
                oApplication.MessageBox("Quote not found for Document! ")
            End If



        Catch ex As Exception
            Dim ex1 As New Exception("Error in DisplayOnePDF: " & ex.Message)
            Throw ex

        End Try

    End Sub

    Private Sub ReOpenConfiguration(ByVal oForm As SAPbouiCOM.Form, ByVal iRow As Integer, iid As Integer)
        Dim uds As SAPbouiCOM.UserDataSource, sCID, sURL As String, oBtn As SAPbouiCOM.Button, oItem As SAPbouiCOM.Item
        Dim oMatrix As SAPbouiCOM.Matrix, oCol As SAPbouiCOM.Column, oEdit As SAPbouiCOM.EditText

        're-open the configuration if it exists
        oMatrix = oForm.Items.Item("38").Specific
        oItem = oForm.Items.Item("btnConfig")
        oBtn = oItem.Specific

        oCol = oMatrix.Columns.Item("U_JC1CfgID")
        oEdit = oCol.Cells.Item(iRow).Specific
        sCID = oEdit.Value
        oCol = oMatrix.Columns.Item("U_JC1IID")
        oEdit = oCol.Cells.Item(iRow).Specific
        iid = oEdit.Value

        If sCID.Trim <> "" Then

            'Open Browser Here
            sURL = sServerPath & "CisConfigurator/Configurator.aspx?cid=" & sCID & "&iid=" & iid.ToString
            System.Diagnostics.Process.Start(sBrowser, sURL)

        End If


    End Sub
    Private Sub ConfiguratorButtonBOM(ByVal oForm As SAPbouiCOM.Form)

        Dim sOrder, sNowDate, sDate, sURL As String
        Dim sCID As String, oEdit As SAPbouiCOM.EditText ', uds As SAPbouiCOM.UserDataSource
        Dim oCombo As SAPbouiCOM.ComboBox
        Dim oItem As SAPbouiCOM.Item, oColID, oColXML, oCol As SAPbouiCOM.Column
        Dim sCardCode, sUserSig, sFormUserType, sFormUser, spricelist As String
        Dim iRow, iid As Integer, oFormUser As SAPbouiCOM.Form
        Dim oMenuItem As SAPbouiCOM.MenuItem



        If oForm.Mode = fm_FIND_MODE Then
            'no problem - just continue
        Else
            oApplication.MessageBox("Please Run Configurator from FIND mode")
            Exit Sub
        End If

        sFormUserType = "-" & oForm.TypeEx

        Try
            oFormUser = oApplication.Forms.GetFormByTypeAndCount(sFormUserType, oForm.TypeCount)
        Catch
            oMenuItem = oApplication.Menus.Item("6913")
            oMenuItem.Activate()
            oFormUser = oApplication.Forms.GetFormByTypeAndCount(sFormUserType, oForm.TypeCount)
        End Try

        sCardCode = ""
        sDate = Now.ToString("yyyy-MM-dd")
        'If sDate.Trim = "" Then
        '    oApplication.SetStatusBarMessage("Order Date Required! ", SAPbouiCOM.BoMessageTime.bmt_Short, True)
        'End If

        oCombo = oForm.Items.Item("7").Specific
        Try
            spricelist = oCombo.Selected.Value
        Catch ex As Exception
            spricelist = ""
        End Try

        sCID = oFormUser.Items.Item("U_JC1CfgID").Specific.value
        If sCID.Trim = "" Then
            sCID = GetNewCID(oForm, "18")
            oFormUser.Items.Item("U_JC1CfgID").Specific.value = sCID
        End If



        'Open Browser Here
        OpenBrowser(sCID, sDate, sCardCode, spricelist)



    End Sub
    Private Sub ConfiguratorButtonWO(ByVal oForm As SAPbouiCOM.Form)

        Dim sOrder, sNowDate, sDate, sURL As String
        Dim sCID As String, oEdit As SAPbouiCOM.EditText ', uds As SAPbouiCOM.UserDataSource
        Dim oCombo As SAPbouiCOM.ComboBox
        Dim oItem As SAPbouiCOM.Item, oColID, oColXML, oCol As SAPbouiCOM.Column
        Dim sCardCode, sUserSig, sFormUserType, sFormUser, spricelist As String
        Dim iRow, iid As Integer, oFormUser As SAPbouiCOM.Form
        Dim oMenuItem As SAPbouiCOM.MenuItem


        If oForm.Mode = fm_ADD_MODE Or oForm.Mode = fm_OK_MODE Or oForm.Mode = fm_UPDATE_MODE Then
            'no problem - just continue
        Else
            Exit Sub
        End If

        sFormUserType = "-" & oForm.TypeEx

        Try
            oFormUser = oApplication.Forms.GetFormByTypeAndCount(sFormUserType, oForm.TypeCount)
        Catch
            oMenuItem = oApplication.Menus.Item("6913")
            oMenuItem.Activate()
            oFormUser = oApplication.Forms.GetFormByTypeAndCount(sFormUserType, oForm.TypeCount)
        End Try

        sCardCode = oForm.Items.Item("68").Specific.Value
        sDate = BOdate(oForm.Items.Item("24").Specific.Value)
        If sDate.Trim = "" Then
            oApplication.SetStatusBarMessage("Order Date Required! ", SAPbouiCOM.BoMessageTime.bmt_Short, True)
        End If

        sCID = oFormUser.Items.Item("U_JC1CfgID").Specific.value
        If sCID.Trim = "" Then
            sCID = GetNewCID(oForm, "18")
            oFormUser.Items.Item("U_JC1CfgID").Specific.value = sCID
        End If

        If IsNothing(sCardCode) Then
            sCardCode = ""
        End If

        If IsNothing(spricelist) Then
            spricelist = ""
        End If

        'Open Browser Here
        OpenBrowser(sCID, sDate, sCardCode, spricelist)


    End Sub
    Private Sub GetCurrentConfigurationOITM(ByVal oForm As SAPbouiCOM.Form, Optional bProdOrder As Boolean = False)
        Dim sSQL, sXML, sDBConnStr, sCID, sBOM As String
        Dim Command1 As New System.Data.SqlClient.SqlCommand, DBConnection As System.Data.SqlClient.SqlConnection
        Dim SQLReader As System.Data.SqlClient.SqlDataReader, sPrice, sFormUserType As String, sEncryptedXML As String
        Dim oFormUser As SAPbouiCOM.Form, AnswerLineText As String, dQty As Double
        Dim oMenuItem As SAPbouiCOM.MenuItem, sb As StringBuilder
        Dim dt As DataTable, tblresponse 'As com.decisiondesign.cisb1uat_dbserv.clsDataTableResponse
        Dim oColXML, oCol As SAPbouiCOM.Column, oMatrix As SAPbouiCOM.Matrix, oEdit As SAPbouiCOM.EditText
        Dim dMarkup, dUprice As Double, iid, iCurrentRow As Integer
        Dim oCIS_API As CIS_API.CIS_API5, oConfigResponse As CIS_API.clsGetProductListResponse
        Dim bFirstAdd As Boolean
        Dim oPPSOne As clsPPSOne
        Dim oProductList As CIS_API.clsProductList, oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListAggregate As CIS_API.clsProductListPartAggregate
        Dim oProducListCustomPart As CIS_API.clsProductListPartCustom
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProducListQuestionPart As CIS_API.clsProductListPartQuestion, dPrice, dCost As Double
        Dim oProducListConfig As CIS_API.clsProductListConfig
        Dim bAutoExpandItems As Boolean, oProductListPartQuestion As CIS_API.clsProductListPartQuestion
        Dim oMaterial As clsPPSOne.clsMaterial
        Dim oCAnswerText As CIS_API.CAnswerText
        Dim sItemCode As String, dQuantity As Double
        Dim oCell As SAPbouiCOM.Cell, oBtn As SAPbouiCOM.Button
        Dim s As String
        Dim o, o2 As Object, lPrices As List(Of Double), lInches As List(Of Double), lFeet As List(Of Double), lTotalFeet As List(Of Double), lQty As List(Of Double)
        Dim dLprice As Double, iRow As Integer, oContents As CIS_API.clsProductListQuestion(), sUOM As String
        Dim smartpartArray As JsonArray
        Dim smartpartItem As JsonObject

        Try

            'oForm.Freeze(True)

            oApplication.SetStatusBarMessage("Getting Configuration", SAPbouiCOM.BoMessageTime.bmt_Medium, False)


            sFormUserType = "-" & oForm.TypeEx

            Try
                oFormUser = oApplication.Forms.GetFormByTypeAndCount(sFormUserType, oForm.TypeCount)
            Catch


                oMenuItem = oApplication.Menus.Item("6913")
                oMenuItem.Activate()
                oFormUser = oApplication.Forms.GetFormByTypeAndCount(sFormUserType, oForm.TypeCount)

            End Try

            sCID = oFormUser.Items.Item("U_JC1CfgID").Specific.value

            oApplication.SetStatusBarMessage("Getting oCIS_API ", SAPbouiCOM.BoMessageTime.bmt_Medium, False)

            oCISDLL2.oApplication = oApplication

            oCIS_API = oCISDLL2.GetCIS_Configuration(oCompany, sCID, oConfigResponse)

            oApplication.SetStatusBarMessage("Getting Product List ", SAPbouiCOM.BoMessageTime.bmt_Medium, False)

            oProductList = oConfigResponse.productList

            oProducListConfig = oProductList.Contents(0)

            bAutoExpandItems = False 'oProducListConfig.AutoExpandItems()

            dQty = 1

            'If bVndSmtPt = True Then

            '    'sBOM = oProducListConfig.SmartPart
            '    'Public Shared Function GetOrCreateBOM_API(oProducListConfig As CIS_API.clsProductListConfig, oContents As CIS_API.clsProductListQuestion(), ByRef dTotPrice As Double, ByRef dTotCost As Double, ByRef sAnswerText As String, oCompany As SAPbobsCOM.Company, sItemGroup As String, sBomWhse As String, ManageSerial As String, ManageBatch As String, bIntegration As Boolean, sIntegration As String, sBomType As String, bQuoteBuilder As Boolean, bIncludeQuestion As Boolean, sAnswerSeparator As String, sPlanningSystem As String, ByRef lPrices As List(Of Double), Optional iDealerId As Integer = 1) As String
            '    sBOM = oCISDLL2.GetOrCreateBOM_API(oProducListConfig, oContents, dPrice, dCost, AnswerLineText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, False, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, 1, "", Nothing)

            'Else

            'Standard B1 Bom

            oApplication.SetStatusBarMessage("Get or Create BOM ", SAPbouiCOM.BoMessageTime.bmt_Medium, False)

            sBOM = oCISDLL2.GetOrCreateBOM_API(oProducListConfig, oContents, dPrice, dCost, dQty, AnswerLineText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, False, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, 1, "", 1, "", lFeet, lInches, lTotalFeet, lQty, Nothing, sUOM, smartpartArray)

            'End If

            oApplication.SetStatusBarMessage("Set Form", SAPbouiCOM.BoMessageTime.bmt_Medium, False)


            If bProdOrder Then

                oForm.Items.Item("6").Specific.Value = sBOM

                oForm.Items.Item("12").Click()
            Else
                If oForm.Mode <> fm_FIND_MODE Then
                    oForm.Mode = fm_FIND_MODE
                End If

                oFormUser.Items.Item("U_JC1CfgID").Specific.value = ""
                oForm.Items.Item("4").Specific.Value = sBOM

                oForm.Items.Item("1").Click()

            End If

        Catch ex As Exception

            s = "GetCurrentConfigurationBOM " & ex.Message & " " & ex.StackTrace

            Dim ex1 As New Exception(s)

            Throw ex1
        Finally
            oForm.Freeze(False)
        End Try


    End Sub

    Private Sub GetCurrentConfigurationBOM(ByVal oForm As SAPbouiCOM.Form, Optional bProdOrder As Boolean = False)
        Dim sSQL, sXML, sDBConnStr, sCID, sBOM As String
        Dim Command1 As New System.Data.SqlClient.SqlCommand, DBConnection As System.Data.SqlClient.SqlConnection
        Dim SQLReader As System.Data.SqlClient.SqlDataReader, sPrice, sFormUserType As String, sEncryptedXML As String
        Dim oFormUser As SAPbouiCOM.Form, AnswerLineText As String, dQty As Double
        Dim oMenuItem As SAPbouiCOM.MenuItem, sb As StringBuilder
        Dim dt As DataTable, tblresponse 'As com.decisiondesign.cisb1uat_dbserv.clsDataTableResponse
        Dim oColXML, oCol As SAPbouiCOM.Column, oMatrix As SAPbouiCOM.Matrix, oEdit As SAPbouiCOM.EditText
        Dim dMarkup, dUprice As Double, iid, iCurrentRow As Integer
        Dim oCIS_API As CIS_API.CIS_API5, oConfigResponse As CIS_API.clsGetProductListResponse
        Dim bFirstAdd As Boolean
        Dim oPPSOne As clsPPSOne
        Dim oProductList As CIS_API.clsProductList, oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListAggregate As CIS_API.clsProductListPartAggregate
        Dim oProducListCustomPart As CIS_API.clsProductListPartCustom
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProducListQuestionPart As CIS_API.clsProductListPartQuestion, dPrice, dCost As Double
        Dim oProducListConfig As CIS_API.clsProductListConfig
        Dim bAutoExpandItems As Boolean, oProductListPartQuestion As CIS_API.clsProductListPartQuestion
        Dim oMaterial As clsPPSOne.clsMaterial
        Dim oCAnswerText As CIS_API.CAnswerText
        Dim sItemCode As String, dQuantity As Double
        Dim oCell As SAPbouiCOM.Cell, oBtn As SAPbouiCOM.Button
        Dim s As String
        Dim o, o2 As Object, lPrices As List(Of Double), lInches As List(Of Double), lFeet As List(Of Double), lTotalFeet As List(Of Double), lQty As List(Of Double)
        Dim dLprice As Double, iRow As Integer, oContents As CIS_API.clsProductListQuestion(), sUOM As String
        Dim smartpartArray As JsonArray
        Dim smartpartItem As JsonObject

        Try

            'oForm.Freeze(True)

            oApplication.SetStatusBarMessage("Getting Configuration", SAPbouiCOM.BoMessageTime.bmt_Medium, False)


            sFormUserType = "-" & oForm.TypeEx

            Try
                oFormUser = oApplication.Forms.GetFormByTypeAndCount(sFormUserType, oForm.TypeCount)
            Catch


                oMenuItem = oApplication.Menus.Item("6913")
                oMenuItem.Activate()
                oFormUser = oApplication.Forms.GetFormByTypeAndCount(sFormUserType, oForm.TypeCount)

            End Try

            sCID = oFormUser.Items.Item("U_JC1CfgID").Specific.value

            oApplication.SetStatusBarMessage("Getting oCIS_API ", SAPbouiCOM.BoMessageTime.bmt_Medium, False)

            oCISDLL2.oApplication = oApplication

            oCIS_API = oCISDLL2.GetCIS_Configuration(oCompany, sCID, oConfigResponse)

            oApplication.SetStatusBarMessage("Getting Product List ", SAPbouiCOM.BoMessageTime.bmt_Medium, False)

            oProductList = oConfigResponse.productList

            oProducListConfig = oProductList.Contents(0)

            bAutoExpandItems = False 'oProducListConfig.AutoExpandItems()

            dQty = 1

            'If bVndSmtPt = True Then

            '    'sBOM = oProducListConfig.SmartPart
            '    'Public Shared Function GetOrCreateBOM_API(oProducListConfig As CIS_API.clsProductListConfig, oContents As CIS_API.clsProductListQuestion(), ByRef dTotPrice As Double, ByRef dTotCost As Double, ByRef sAnswerText As String, oCompany As SAPbobsCOM.Company, sItemGroup As String, sBomWhse As String, ManageSerial As String, ManageBatch As String, bIntegration As Boolean, sIntegration As String, sBomType As String, bQuoteBuilder As Boolean, bIncludeQuestion As Boolean, sAnswerSeparator As String, sPlanningSystem As String, ByRef lPrices As List(Of Double), Optional iDealerId As Integer = 1) As String
            '    sBOM = oCISDLL2.GetOrCreateBOM_API(oProducListConfig, oContents, dPrice, dCost, AnswerLineText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, False, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, 1, "", Nothing)

            'Else

            'Standard B1 Bom

            oApplication.SetStatusBarMessage("Get or Create BOM ", SAPbouiCOM.BoMessageTime.bmt_Medium, False)

            sBOM = oCISDLL2.GetOrCreateBOM_API(oProducListConfig, oContents, dPrice, dCost, dQty, AnswerLineText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, False, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, 1, "", 1, "", lFeet, lInches, lTotalFeet, lQty, Nothing, sUOM, smartpartArray)

            'End If

            If oCISDLL2.bBuy Then

                s = "Buy Item Created : " & sBOM & " : " & oProducListConfig.SmartPart

                oApplication.SetStatusBarMessage(s, SAPbouiCOM.BoMessageTime.bmt_Medium, False)
                oFormUser.Items.Item("U_JC1CfgID").Specific.value = ""
                oApplication.MessageBox(s)

            Else

                oApplication.SetStatusBarMessage("Set Form", SAPbouiCOM.BoMessageTime.bmt_Medium, False)


                If bProdOrder Then

                    oForm.Items.Item("6").Specific.Value = sBOM

                    oForm.Items.Item("12").Click()
                Else
                    If oForm.Mode <> fm_FIND_MODE Then
                        oForm.Mode = fm_FIND_MODE
                    End If

                    oFormUser.Items.Item("U_JC1CfgID").Specific.value = ""
                    oForm.Items.Item("4").Specific.Value = sBOM

                    oForm.Items.Item("1").Click()

                End If

            End If



        Catch ex As Exception

            s = "GetCurrentConfigurationBOM " & ex.Message & " " & ex.StackTrace

            Dim ex1 As New Exception(s)

            Throw ex1
        Finally
            oForm.Freeze(False)
        End Try


    End Sub
    Private Sub CopyConfiguration(ByVal oForm As SAPbouiCOM.Form, iRow As Integer)
        Dim oItem As SAPbouiCOM.Item, oMatrix As SAPbouiCOM.Matrix, oColID, oColXML, oCol As SAPbouiCOM.Column
        Dim sCID, sNewCID As String, oEdit As SAPbouiCOM.EditText
        Dim oCopyResponse As CIS_API.clsCopyConfigurationResponse

        'First get the configuration id of the highlighted row
        Try
            oMatrix = oForm.Items.Item("38").Specific

            oForm.Freeze(True)

            oApplication.SetStatusBarMessage("Copying Configuration", SAPbouiCOM.BoMessageTime.bmt_Medium, False)

            'First get the configuration id of the highlighted row
            oMatrix = oForm.Items.Item("38").Specific
            oCol = oMatrix.Columns.Item("U_JC1CfgID")
            oEdit = oCol.Cells.Item(iRow).Specific
            sCID = oEdit.Value

            If sCID.Trim = "" Then
                oApplication.MessageBox("Please highlight a configured line to copy!")
                oForm.Freeze(False)
                Exit Sub
            End If

            'Create the new ID and store it on the new row
            iRow = oMatrix.RowCount
            oCol = oMatrix.Columns.Item(0)
            oCol.Cells.Item(iRow).Click()
            oColID = oMatrix.Columns.Item("U_JC1CfgID")
            oEdit = oColID.Cells.Item(iRow).Specific

            sNewCID = GetNewCID(oForm, "8")
            oEdit.Value = sNewCID

            'Copy the configuration in CIS_API
            oCIS_API = oCISDLL2.CopyCIS_Configuration(oCompany, sCID, sNewCID, oCopyResponse)

            If oCopyResponse.success = True Then
                'Open the configurator to the new configuration
                OpenConfigurator(oForm, sNewCID)
            Else
                oApplication.MessageBox("Copy Failure: " & oCopyResponse.message)
                oForm.Freeze(False)
                Exit Sub
            End If



        Catch ex As Exception

            Throw ex
        Finally
            oForm.Freeze(False)

        End Try


    End Sub
    Private Sub ValidateConfigurationBOM(ByVal oForm As SAPbouiCOM.Form)
        Dim sPreviousCID, sNewCID, sItemCode As String
        Dim crcyloc As String = "en-US", oFormUser As SAPbouiCOM.Form
        Dim oMenuItem As SAPbouiCOM.MenuItem, sFormUserType As String

        Try

            If oForm.Mode <> SAPbouiCOM.BoFormMode.fm_OK_MODE Then

                oApplication.MessageBox("Form must be in OK Mode!")
                Exit Sub

            End If


            sItemCode = oForm.Items.Item("4").Specific.Value
            ''Does it have a previous configuration id?
            sFormUserType = "-" & oForm.TypeEx
            Try
                oFormUser = oApplication.Forms.GetFormByTypeAndCount(sFormUserType, oForm.TypeCount)
            Catch
                oMenuItem = oApplication.Menus.Item("6913")
                oMenuItem.Activate()
                oFormUser = oApplication.Forms.GetFormByTypeAndCount(sFormUserType, oForm.TypeCount)
            End Try
            sPreviousCID = oFormUser.Items.Item("U_JC1CfgID").Specific.value

            If sPreviousCID.Trim = "" Then
                sPreviousCID = CheckPreviousConfiguration(sItemCode)
                'Try to get from sale line?
                If sPreviousCID.Trim = "" Then
                    Exit Sub
                End If
            End If

            sNewCID = ValidateAndUpdateBOM(sItemCode, sPreviousCID, "", 0, crcyloc)
            If sNewCID <> "" Then
                oApplication.SetStatusBarMessage("Updating B1: " & sNewCID, SAPbouiCOM.BoMessageTime.bmt_Short, False)
                oCISDLL2.UpdateB1BomFromConfig(sNewCID)
                oApplication.SetStatusBarMessage("BOM updated - Configuration ID: " & sNewCID, SAPbouiCOM.BoMessageTime.bmt_Short, False)
                oForm.Mode = SAPbouiCOM.BoFormMode.fm_FIND_MODE
                oForm.Items.Item("4").Specific.Value = sItemCode
                oForm.Items.Item("1").Click()
            Else
                oApplication.SetStatusBarMessage("Error - Bom not updated")
            End If

        Catch ex As Exception
            Dim ex1 As New Exception("ValidateConfigurationBOM Error:" & ex.Message)
            Throw ex1
        End Try

    End Sub


    Private Sub ValidateConfiguration(ByVal oForm As SAPbouiCOM.Form, iRow As Integer)
        Dim rs As SAPbobsCOM.Recordset, sSQL, iRet As Integer, sItemCode As String
        Dim oColXML, oCol As SAPbouiCOM.Column, oMatrix As SAPbouiCOM.Matrix, oEdit As SAPbouiCOM.EditText, oItem As SAPbouiCOM.Item
        Dim sPreviousCID, sNewCID, sMsg, sCardCode, spricelist, crcyloc, sCurrency, sPostData As String
        Dim response As String = String.Empty
        Dim url, sEncryptedParam As String, postData As New StringBuilder
        Dim sDate = Now.ToString("yyyy-MM-dd")
        Dim oCombo As SAPbouiCOM.ComboBox
        Dim oConfigResponse As CIS_API.clsGetProductListResponse
        Dim oProducListConfig As CIS_API.clsProductListConfig
        Dim _modelId As String
        Dim oProductList As CIS_API.clsProductList

        'TEST Change

        Try


            oMatrix = oForm.Items.Item("38").Specific
            oCol = oMatrix.Columns.Item("U_JC1CfgID")
            oEdit = oCol.Cells.Item(iRow).Specific
            sPreviousCID = oEdit.Value

            If String.IsNullOrEmpty(sPreviousCID) Then
                sPreviousCID = ""
            Else
                iRet = oApplication.MessageBox("Configuration ID already exists for this line. Click YES to create new updated configuration. No to cancel and keep existing configuration", 2, "Yes", "No")
                If iRet = 2 Then
                    Exit Sub
                End If
            End If

            sCardCode = oForm.Items.Item("4").Specific.Value
            If sCardCode.Trim = "" Then
                Exit Sub
            End If

            crcyloc = GetCrcyLoc(sCardCode, sCurrency)

            spricelist = ""
            If bPriceLst Then

                oCombo = oForm.Items.Item("JC1CPrcLst").Specific
                Try
                    spricelist = oCombo.Selected.Value
                Catch ex As Exception
                    oApplication.MessageBox("Price list required for Configurator")
                    Exit Sub
                End Try
                If spricelist.Trim = "" Then
                    oApplication.MessageBox("Price list required for Configurator")
                    Exit Sub
                End If
            End If

            'SEG2-S4-S5

            If oForm.Mode = fm_ADD_MODE Or oForm.Mode = fm_OK_MODE Or oForm.Mode = fm_UPDATE_MODE Then
                'no problem - just continue
            Else
                Exit Sub
            End If

            'Get the itemcode
            oCol = oMatrix.Columns.Item("1")
            oEdit = oCol.Cells.Item(iRow).Specific
            sItemCode = oEdit.Value
            If sItemCode.Trim = "" Then
                Exit Sub
            End If


            ''Does it have a previous configuration id?
            sPreviousCID = CheckPreviousConfiguration(sItemCode)
            If sPreviousCID.Trim = "" Then
                Exit Sub
            End If

            'rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            ''sSQL = "SELECT top 1 T0.""U_JC1CfgID"" FROM RDR1 T0 WHERE T0.""ItemCode"" = '" & sItemCode & "' ORDER BY T0.""DocEntry"", T0.""LineNum"" desc"
            'If bHANA Then
            '    sSQL = "SELECT top 1 T0.""U_JC1CfgID"" FROM RDR1 T0 WHERE T0.""ItemCode"" = '" & sItemCode & "'   AND IFNULL( T0.""U_JC1CfgID"", '') <> ''  ORDER BY T0.""DocEntry"" desc, T0.""LineNum"" desc"
            'Else
            '    sSQL = "SELECT top 1 T0.""U_JC1CfgID"" FROM RDR1 T0 WHERE T0.""ItemCode"" = '" & sItemCode & "'   AND ISNULL( T0.""U_JC1CfgID"", '') <> ''  ORDER BY T0.""DocEntry"" desc, T0.""LineNum"" desc"
            'End If

            'rs.DoQuery(sSQL)
            'If rs.RecordCount < 1 Then
            '    If String.IsNullOrEmpty(sPreviousCID) Then
            '        sMsg = "No existing configuration line found for " & sItemCode
            '        oApplication.SetStatusBarMessage(sMsg)
            '        Exit Sub
            '    End If
            'Else
            '    sPreviousCID = rs.Fields.Item(0).Value
            '    If String.IsNullOrEmpty(sPreviousCID) Then
            '        sMsg = "No existing configuration id found for " & sItemCode
            '        oApplication.SetStatusBarMessage(sMsg)
            '        Exit Sub
            '    End If
            'End If



            oApplication.SetStatusBarMessage("Validating and Updating Item: " & sItemCode, SAPbouiCOM.BoMessageTime.bmt_Short, False)

            'Not needed - silentcopy will look up the model id
            'oCIS_API = oCISDLL2.GetCIS_Configuration(Nothing, sPreviousCID, oConfigResponse)
            'oProductList = oConfigResponse.productList
            'oProducListConfig = oProductList.Contents(0)
            '_modelId = oProducListConfig.ModelId

            sNewCID = ValidateAndUpdateBOM(sItemCode, sPreviousCID, sCardCode, spricelist, crcyloc)


            ''Create request and call CIS
            'url = sConfiguratorString
            'url &= "/configurator.aspx/?"

            'postData.Append("mode=" & System.Web.HttpUtility.UrlEncode("silentcopy"))

            'postData.Append("&src=" & System.Web.HttpUtility.UrlEncode("Q"))

            'postData.Append("&qid=" & System.Web.HttpUtility.UrlEncode(0))

            'postData.Append("&cid=" & System.Web.HttpUtility.UrlEncode(sPreviousCID))

            '' postData.Append("&mid=" & System.Web.HttpUtility.UrlEncode(_modelId))

            ''postData.Append("&qpid=" & System.Web.HttpUtility.UrlEncode("0"))

            '''+++ CHANGE LOG

            ''postData.Append("&uid=" & System.Web.HttpUtility.UrlEncode(GetActiveUserId().ToString))

            '''--- CHANGE LOG

            ''WILL NOT OPEN BROWSER - sEncryptedParam will be returned.
            'sEncryptedParam = OpenBrowser(sPreviousCID, sDate, sCardCode, spricelist, True)

            'postData.Append("&crcyloc=" & System.Web.HttpUtility.UrlEncode(crcyloc))

            'postData.Append("&data=" & sEncryptedParam)  ' ** Parameters are already encrypted and encoded for web post in sEncryptedParam

            'sPostData = postData.ToString
            'response = CStr(EasyHttp.Send(url, sPostData, EasyHttp.HTTPMethod.HTTP_POST))

            'Dim jsObj As Script.Serialization.JavaScriptSerializer = New Script.Serialization.JavaScriptSerializer

            'Dim tResult As clsSilentConfigResult = jsObj.Deserialize(Of clsSilentConfigResult)(response)

            'If tResult.Success = True Then
            '    sNewCID = tResult.ConfigurationID
            'Else
            '    Dim ex1 As New Exception("Error in Configuration:  " & tResult.Message)
            '    Throw ex1
            'End If


            oCol = oMatrix.Columns.Item("U_JC1CfgID")
            oEdit = oCol.Cells.Item(iRow).Specific
            oEdit.Value = sNewCID

            GetCurrentConfiguration(oForm, iRow)

        Catch ex As Exception
            sMsg = "ValidateConfiguration " & ex.Message & "|" & ex.StackTrace
            oApplication.MessageBox(sMsg)
            Dim ex2 As New Exception(sMsg)
            Throw ex2
        End Try

    End Sub
    Private Function ValidateAndUpdateBOM(sItemCode As String, sPreviousCID As String, sCardCode As String, sPriceList As String, crcyloc As String) As String
        Dim url, sEncryptedParam As String, postData As New StringBuilder
        Dim sDate = Now.ToString("yyyy-MM-dd")
        Dim sPostData, response, sNewCID As String

        oApplication.SetStatusBarMessage("Validating and Updating Item: " & sItemCode, SAPbouiCOM.BoMessageTime.bmt_Short, False)

        'Not needed - silentcopy will look up the model id
        'oCIS_API = oCISDLL2.GetCIS_Configuration(Nothing, sPreviousCID, oConfigResponse)
        'oProductList = oConfigResponse.productList
        'oProducListConfig = oProductList.Contents(0)
        '_modelId = oProducListConfig.ModelId


        'Create request and call CIS
        url = sConfiguratorString
        url &= "/configurator.aspx/?"

        postData.Append("mode=" & System.Web.HttpUtility.UrlEncode("silentcopy"))

        postData.Append("&src=" & System.Web.HttpUtility.UrlEncode("Q"))

        postData.Append("&qid=" & System.Web.HttpUtility.UrlEncode(0))

        postData.Append("&cid=" & System.Web.HttpUtility.UrlEncode(sPreviousCID))

        ' postData.Append("&mid=" & System.Web.HttpUtility.UrlEncode(_modelId))

        'postData.Append("&qpid=" & System.Web.HttpUtility.UrlEncode("0"))

        ''+++ CHANGE LOG

        'postData.Append("&uid=" & System.Web.HttpUtility.UrlEncode(GetActiveUserId().ToString))

        ''--- CHANGE LOG

        'WILL NOT OPEN BROWSER - sEncryptedParam will be returned.
        sEncryptedParam = OpenBrowser(sPreviousCID, sDate, sCardCode, sPriceList, True)

        postData.Append("&crcyloc=" & System.Web.HttpUtility.UrlEncode(crcyloc))

        postData.Append("&data=" & sEncryptedParam)  ' ** Parameters are already encrypted and encoded for web post in sEncryptedParam

        sPostData = postData.ToString
        response = CStr(EasyHttp.Send(url, sPostData, EasyHttp.HTTPMethod.HTTP_POST))

        Dim jsObj As Script.Serialization.JavaScriptSerializer = New Script.Serialization.JavaScriptSerializer

        Dim tResult As clsSilentConfigResult = jsObj.Deserialize(Of clsSilentConfigResult)(response)

        If tResult.Success = True Then
            sNewCID = tResult.ConfigurationID
        Else
            Dim ex1 As New Exception("Error in Configuration:  " & tResult.Message)
            Throw ex1
        End If

        Return sNewCID


    End Function

    Private Function CheckPreviousConfiguration(sItemCode As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL, sMsg, sPreviousCID As String, iRet As Integer, bExists As Boolean
        sPreviousCID = ""

        'Does it have a previous configuration id?
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        'sSQL = "SELECT top 1 T0.""U_JC1CfgID"" FROM RDR1 T0 WHERE T0.""ItemCode"" = '" & sItemCode & "' ORDER BY T0.""DocEntry"", T0.""LineNum"" desc"
        If bHANA Then
            sSQL = "SELECT top 1 T0.""U_JC1CfgID"" FROM RDR1 T0 WHERE T0.""ItemCode"" = '" & sItemCode & "'   AND IFNULL( T0.""U_JC1CfgID"", '') <> ''  ORDER BY T0.""DocEntry"" desc, T0.""LineNum"" desc"
        Else
            sSQL = "SELECT top 1 T0.""U_JC1CfgID"" FROM RDR1 T0 WHERE T0.""ItemCode"" = '" & sItemCode & "'   AND ISNULL( T0.""U_JC1CfgID"", '') <> ''  ORDER BY T0.""DocEntry"" desc, T0.""LineNum"" desc"
        End If

        rs.DoQuery(sSQL)
        If rs.RecordCount < 1 Then
            If String.IsNullOrEmpty(sPreviousCID) Then
                sMsg = "No existing configuration line found for " & sItemCode
                oApplication.SetStatusBarMessage(sMsg)
                Return ""
            End If
        Else
            sPreviousCID = rs.Fields.Item(0).Value
            If String.IsNullOrEmpty(sPreviousCID) Then
                sMsg = "No existing configuration id found for " & sItemCode
                oApplication.SetStatusBarMessage(sMsg)
                Return ""
            End If
        End If

        Return sPreviousCID

    End Function

    Private Sub ConfiguratorButton(ByVal oForm As SAPbouiCOM.Form)

        Dim sOrder, sNowDate, sDate, sURL As String
        Dim sCID As String, oEdit As SAPbouiCOM.EditText ', uds As SAPbouiCOM.UserDataSource
        Dim oItem As SAPbouiCOM.Item, oMatrix As SAPbouiCOM.Matrix, oColID, oColXML, oCol As SAPbouiCOM.Column
        Dim sCardCode, sUserSig, sData As String
        Dim iRow As Integer, oCombo As SAPbouiCOM.ComboBox
        Dim spricelist As String


        oMatrix = oForm.Items.Item("38").Specific

        If oForm.Mode = fm_ADD_MODE Or oForm.Mode = fm_OK_MODE Or oForm.Mode = fm_UPDATE_MODE Then
            'no problem - just continue
        Else
            Exit Sub
        End If

        iRow = oMatrix.GetNextSelectedRow


        'If No row is selected then select the highest row.

        If iRow = -1 Then
            iRow = oMatrix.RowCount
            oCol = oMatrix.Columns.Item(0)
            oCol.Cells.Item(iRow).Click()
        End If

        oColID = oMatrix.Columns.Item("U_JC1CfgID")
        oEdit = oColID.Cells.Item(iRow).Specific

        If iRow = -1 Then
            sCID = GetNewCID(oForm, "8")

            oColID = oMatrix.Columns.Item("U_JC1CfgID")
            oEdit = oColID.Cells.Item(iRow).Specific
            oEdit.Value = sCID
        Else
            oColID = oMatrix.Columns.Item("U_JC1CfgID")
            oEdit = oColID.Cells.Item(iRow).Specific
            sCID = oEdit.Value
            If sCID.Trim = "" Then
                sCID = GetNewCID(oForm, "8")
                oEdit = oColID.Cells.Item(iRow).Specific
                oEdit.Value = sCID
            End If
        End If

        oMatrix.SetCellFocus(iRow, "1")
        If Not oMatrix.IsRowSelected(iRow) Then
            oCol = oMatrix.Columns.Item("0")
            oCol.Cells.Item(iRow).Click()
        End If
        oMatrix.SetCellFocus(iRow, "1")

        iLastRow = iRow

        OpenConfigurator(oForm, sCID)


    End Sub
    Private Sub OpenConfigurator(oForm As SAPbouiCOM.Form, sCID As String)
        Dim sCardCode As String, sDate As String, spricelist As String
        Dim oCombo As SAPbouiCOM.ComboBox

        sCardCode = oForm.Items.Item("4").Specific.Value
        If sCardCode.Trim = "" Then
            Exit Sub
        End If
        sDate = BOdate(oForm.Items.Item("10").Specific.Value)

        'iRow = oMatrix.RowCount

        If sDate.Trim = "" Then
            oApplication.SetStatusBarMessage("Posting Date Required! ", SAPbouiCOM.BoMessageTime.bmt_Short, True)
        End If

        spricelist = ""
        If bPriceLst Then

            oCombo = oForm.Items.Item("JC1CPrcLst").Specific
            Try
                spricelist = oCombo.Selected.Value
            Catch ex As Exception
                oApplication.MessageBox("Price list required for Configurator")
                Exit Sub
            End Try
            If spricelist.Trim = "" Then
                oApplication.MessageBox("Price list required for Configurator")
                Exit Sub
            End If
        End If

        'Open Browser Here
        OpenBrowser(sCID, sDate, sCardCode, spricelist)

    End Sub
    Public Shared Function OpenFile(ByVal FileName As String, objApplication As SAPbouiCOM.Application) As Boolean
        'IntPtr ptr = GetForegroundWindow();
        'WindowWrapper oWindow = new WindowWrapper(ptr);
        If FileName.ToUpper().StartsWith("WWW") OrElse FileName.ToUpper().StartsWith("HTTP") Then
            Try
                System.Diagnostics.Process.Start("IExplore.exe", FileName)
                Return (True)
            Catch ex As Exception

                objApplication.MessageBox("Please check the URL")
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
                objApplication.objApplication.MessageBox("Check the file path.")
                Return (False)

            ElseIf e.NativeErrorCode = 5 Then
                objApplication.MessageBox("You do not have permission to access this file.")
                Return (False)
            Else
                oProcess.StartInfo.UseShellExecute = True
                Try
                    oProcess.Start()
                    Return (True)
                Catch ex As Exception
                    objApplication.MessageBox(ex.Message)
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
    Private Function OpenBrowser(sCID As String, sDate As String, sCardCode As String, sPriceList As String, Optional bParamOnly As Boolean = False) As String
        Dim sb, sbParam As System.Text.StringBuilder
        Dim sDblQuote, sCompanyDB, sEncryptedParam, sEncodedParam, sLanguageCode As String
        Dim sURL, sSQL, sParam As String, crcyloc, sCurrency As String, rs As SAPbobsCOM.Recordset


        sDblQuote = Chr(34)
        sCompanyDB = oCompany.CompanyDB
        crcyloc = GetCrcyLoc(sCardCode, sCurrency)
        rs = oCompany.GetBusinessObject(BoRecordset)

        'GetLanguage Code
        sSQL = "SELECT T1.""ShortName"" FROM OCRD T0  INNER JOIN OLNG T1 ON T0.""LangCode"" = T1.""Code"" WHERE T0.""CardCode"" = '" & sCardCode & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sLanguageCode = rs.Fields.Item(0).Value
        Else
            sLanguageCode = ""
        End If

        ''http://cisb1uat-config.decisiondesign.com/configurator.aspx?cid=2013-07-24-jc1-02&theme=default&data={"quoteid":0,"date":"2013-06-28","customer":"C30000", "company":"CIS_API"}

        Dim oProcess As Process

        sbParam = New StringBuilder
        sbParam.Append("{")
        sbParam.Append(sDblQuote)
        sbParam.Append("quoteid")
        sbParam.Append(sDblQuote)
        sbParam.Append(":0,")
        sbParam.Append(sDblQuote)
        sbParam.Append("date")
        sbParam.Append(sDblQuote)
        sbParam.Append(":")
        sbParam.Append(sDblQuote)
        sbParam.Append(sDate)
        sbParam.Append(sDblQuote)
        sbParam.Append(",")
        sbParam.Append(sDblQuote)
        sbParam.Append("customernumber")
        sbParam.Append(sDblQuote)
        sbParam.Append(":")
        sbParam.Append(sDblQuote)
        sbParam.Append(sCardCode)
        sbParam.Append(sDblQuote)

        sbParam.Append(",")
        sbParam.Append(sDblQuote)
        sbParam.Append("currencycode")
        sbParam.Append(sDblQuote)
        sbParam.Append(":")
        sbParam.Append(sDblQuote)
        sbParam.Append(sCurrency.Trim)
        sbParam.Append(sDblQuote)

        sbParam.Append(",")
        sbParam.Append(sDblQuote)
        sbParam.Append("company")
        sbParam.Append(sDblQuote)
        sbParam.Append(":")
        sbParam.Append(sDblQuote)
        sbParam.Append(sCompanyDB.Trim)
        sbParam.Append(sDblQuote)

        sbParam.Append(",")
        sbParam.Append(sDblQuote)
        sbParam.Append("LanguageCode")
        sbParam.Append(sDblQuote)
        sbParam.Append(":")
        sbParam.Append(sDblQuote)
        sbParam.Append(sLanguageCode)
        sbParam.Append(sDblQuote)


        If bPriceLst Then
            sbParam.Append(",")
            sbParam.Append(sDblQuote)
            sbParam.Append("pricelist")
            sbParam.Append(sDblQuote)
            sbParam.Append(":")
            sbParam.Append(sDblQuote)
            sbParam.Append(sPriceList.Trim)
            sbParam.Append(sDblQuote)

        End If

        sbParam.Append("}")



        sParam = sbParam.ToString
        If CISAPIEncr = CISAPIEncrType.AES Then
            sEncryptedParam = oCISDLL2.EncryptAES(sParam, oCISDLL2.ExtKeyCrypt, oCISDLL2.ExtKeyAuth)
            sEncryptedParam = HttpUtility.UrlEncode(sEncryptedParam)
        Else
            sEncodedParam = HttpUtility.UrlEncode(sParam)
            If sExtKey.Trim = "" Then
                sEncryptedParam = sEncodedParam
            Else
                sEncryptedParam = Encrypt(sExtKey, sEncodedParam)
            End If
        End If

        If bParamOnly Then
            Return sEncryptedParam
        End If

        sb = New StringBuilder
        sb.Append(sConfiguratorString)
        sb.Append("/Configurator.aspx?cid=")
        sb.Append(sCID)
        sb.Append("&theme=default")
        sb.Append("&crcyloc=")
        sb.Append(crcyloc)
        sb.Append("&data=")
        sb.Append(sEncryptedParam)
        'sb.Append(sDblQuote)

        sURL = sb.ToString

        Try

            'Dim psi As New ProcessStartInfo
            'psi.FileName = sBrowser
            'psi.Arguments = sURL
            'oProcess = System.Diagnostics.Process.Start(psi)
            If sBrowser.Trim = "" Then
                oProcess = System.Diagnostics.Process.Start(sURL)
            Else
                oProcess = System.Diagnostics.Process.Start(sBrowser, sURL)
            End If

        Catch ex As Exception
            Dim ex2 As New Exception(ex.Message & " " & sBrowser & "'" & sURL)
            Throw ex2
        End Try


    End Function
    Private Function GetNewCID(oForm As SAPbouiCOM.Form, sItem As String) As String
        Dim sUserSig, sNowDate, sOrder, sCID As String, oItem As SAPbouiCOM.Item, oEdit As SAPbouiCOM.EditText


        sUserSig = oCompany.UserSignature.ToString
        sNowDate = Now.ToString("-yyyy-MM-dd-HH-mm-ss-")
        Try
            oItem = oForm.Items.Item(sItem)
            oEdit = oItem.Specific
            sOrder = oEdit.Value
        Catch ex As Exception
            sOrder = "100"
        End Try

        sCID = "JC1" & sNowDate & sOrder & "-" & sUserSig
        Return sCID


    End Function

    Public Sub SelectOneRow(ByVal sFormUID As String, ByVal sMatrixItem As String, ByVal iRow As Integer)
        Dim oMatrix As SAPbouiCOM.Matrix, i As Integer
        Dim oMatrixItem As SAPbouiCOM.Item, oForm As SAPbouiCOM.Form
        If iRow < 1 Then
            Exit Sub
        End If

        Try

            oForm = oApplication.Forms.Item(sFormUID)
            oMatrixItem = oForm.Items.Item(sMatrixItem)
            If oMatrixItem.Type <> SAPbouiCOM.BoFormItemTypes.it_MATRIX Then
                Exit Sub
            End If
            If oMatrixItem.Type = SAPbouiCOM.BoFormItemTypes.it_MATRIX Then
                oMatrix = oMatrixItem.Specific
                'oMatrix.SelectionMode = SAPbouiCOM.BoMatrixSelect.ms_Single
                oMatrix.SelectRow(iRow, True, False)
            Else
                Exit Sub
            End If


        Catch ex As Exception
            Throw ex
        End Try

    End Sub
    Public Function GetCrcyLoc(sCardCode As String, ByRef sCurrency As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, crcyloc As String = "en-US"

        sCurrency = ""
        rs = oCompany.GetBusinessObject(BoRecordset)

        If sCardCode.Trim <> "" Then

            sSQL = "SELECT T0.""Currency"" FROM OCRD T0 WHERE T0.""CardCode"" = '" & sCardCode & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                'get data
                sCurrency = rs.Fields.Item(0).Value
            Else
                Dim ex As New Exception("GetCrcyLoc - Customer Not Found!" & sCardCode)
                Throw ex
            End If

            crcyloc = oCISDLL2.GetCISCurrencyLocale(oCompany, sCurrency)

        Else
            'return default crcloc
        End If

        Return crcyloc

    End Function
    Private Function InsertInvokeRecord(sCardCode As String, sDate As String, ByRef sIid As String) As Boolean
        Dim sSQL, sXML, sDBConnStr, sCID, sBOM As String
        Dim Command1 As New System.Data.SqlClient.SqlCommand, DBConnection As System.Data.SqlClient.SqlConnection
        Dim SQLReader As System.Data.SqlClient.SqlDataReader, sPrice As String
        Dim oColXML, oCol As SAPbouiCOM.Column, oMatrix As SAPbouiCOM.Matrix, oEdit As SAPbouiCOM.EditText, iRet As Integer

        Try

            sDBConnStr = sCISConnectStr
            DBConnection = New System.Data.SqlClient.SqlConnection(sDBConnStr)
            Command1.Connection = DBConnection
            Command1.CommandType = System.Data.CommandType.Text
            DBConnection.Open()

            sSQL = "Insert Into cfg_Invoke(Status, StatusDate, Comment)"
            sSQL &= " VALUES(100,'" & Now.ToString("yyyy-MM-dd") & "', '')"
            Command1.CommandText = sSQL
            iRet = Command1.ExecuteNonQuery()
            If iRet = 0 Then
                Dim ex As New Exception("Error! InsertInvokeRecord: Insert Into cfg_Invoke.")
                Throw ex
            End If

            sSQL = "Select MAX(InvokeId) from cfg_Invoke "
            Command1.CommandText = sSQL
            sIid = Command1.ExecuteScalar()

            sSQL = "Insert Into cfg_InvokeParameter(InvokeId, Name, Value)"
            sSQL &= "VALUES(" & sIid & ",'CardCode','" & sCardCode & "')"
            Command1.CommandText = sSQL
            iRet = Command1.ExecuteNonQuery()
            If iRet = 0 Then
                Dim ex As New Exception("Error! InsertInvokeRecord: Insert Into cfg_InvokeParameter.")
                Throw ex
            End If

            sSQL = "Insert Into cfg_InvokeParameter(InvokeId, Name, Value)"
            sSQL &= "VALUES(" & sIid & ",'Date','" & sDate & "')"
            Command1.CommandText = sSQL
            iRet = Command1.ExecuteNonQuery()
            If iRet = 0 Then
                Dim ex As New Exception("Error! InsertInvokeRecord: Insert Into cfg_InvokeParameter.")
                Throw ex
            End If

        Catch ex As Exception
            Throw ex
        Finally

            DBConnection.Close()
        End Try


    End Function
    Private Sub CreateProcessForceMFO(oForm As SAPbouiCOM.Form, iRow As Integer)
        Dim oColXML, oCol As SAPbouiCOM.Column, oMatrix As SAPbouiCOM.Matrix, oEdit As SAPbouiCOM.EditText, oItem As SAPbouiCOM.Item
        Dim sCID, sResult, sParameters As String
        Dim oDBDS As SAPbouiCOM.DBDataSource, iDocEntry, iDocNum As Integer
        Dim jsParameters, jsData, jsErrMsg As JsonObject, jsMsgArray As JsonArray
        Dim jsResult As JsonObject, i As Integer
        Dim sSuccess, sErrMsg As String, sMsg As String

        Try

            'oForm.Freeze(True)
            oDBDS = oForm.DataSources.DBDataSources.Item("ORDR")
            iDocEntry = oDBDS.GetValue("DocEntry", 0)
            iDocNum = oDBDS.GetValue("DocNum", 0)


            oApplication.SetStatusBarMessage("Creating Mfg Orders for Order: " & iDocNum.ToString, SAPbouiCOM.BoMessageTime.bmt_Medium, False)

            'If oCompany.CompanyDB = sTestCompany Then
            '    'Do nothing - just test form
            'Else
            MFO_ProcessOneOrder(iDocEntry, iDocNum, True)
            'End If

            oForm.Items.Item("1").Click()

        Catch ex As Exception
            Throw ex

        Finally
            Try
                oForm.Freeze(False)
            Catch ex As Exception

            End Try


        End Try
    End Sub
    Private Sub UdateProcessForceMFO(oForm As SAPbouiCOM.Form, iRow As Integer)
        Dim oColXML, oCol As SAPbouiCOM.Column, oMatrix As SAPbouiCOM.Matrix, oEdit As SAPbouiCOM.EditText
        Dim sCID, sResult, sParameters As String
        Dim oDBDS, oDBDS2 As SAPbouiCOM.DBDataSource, iDocEntry, iDocNum, iLineNum As Integer
        Dim jsParameters, jsData, jsErrMsg As JsonObject, jsMsgArray As JsonArray
        Dim jsResult As JsonObject, i As Integer
        Dim sSuccess, sErrMsg As String, sMsg As String

        Try

            'oForm.Freeze(True)
            oDBDS = oForm.DataSources.DBDataSources.Item("ORDR")
            oDBDS2 = oForm.DataSources.DBDataSources.Item("RDR1")
            iDocEntry = oDBDS.GetValue("DocEntry", 0)
            iDocNum = oDBDS.GetValue("DocNum", 0)
            iLineNum = oDBDS2.GetValue("LineNum", iRow - 1)
            If oCompany.CompanyDB = sTestCompany Then
                iDocEntry = 203104
                iLineNum = 0
            End If

            oApplication.SetStatusBarMessage("Updating Mfg Order: " & iDocNum.ToString, SAPbouiCOM.BoMessageTime.bmt_Medium, False)

            jsData = New JsonObject
            'jsData("cid") = sCID
            jsData("docentry") = iDocEntry
            jsData("linenum") = iLineNum
            'jsData("lineid") = iRow

            jsParameters = New JsonObject
            jsParameters("parameters") = jsData
            sParameters = jsParameters.ToString

            'Call the web service
            jsResult = Call_CIS_B1_WS("UPDATEONEMFO", jsParameters.ToString, "ORDR", sResult)

            sSuccess = jsResult("success")
            If UCase(sSuccess) = "TRUE" Then
                oApplication.SetStatusBarMessage("MFO Update - Refresh Form " & sResult, SAPbouiCOM.BoMessageTime.bmt_Medium, False)
            Else
                jsMsgArray = jsResult("errMessages")
                If IsNothing(jsMsgArray) Then
                    oApplication.SetStatusBarMessage("MFO Update: " & sResult, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
                ElseIf jsMsgArray.Count > 0 Then
                    For i = 0 To jsMsgArray.Count - 1
                        jsErrMsg = jsMsgArray(i)
                        sErrMsg = jsErrMsg(i.ToString)
                        oApplication.SetStatusBarMessage("MFO Update: " & sErrMsg, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
                    Next
                    oApplication.SetStatusBarMessage("MFO Update with Errors - Refresh Form. Order: " & iDocNum.ToString, SAPbouiCOM.BoMessageTime.bmt_Medium, False)
                Else
                    oApplication.SetStatusBarMessage("MFO Error: " & sResult, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
                End If


            End If

        Catch ex As Exception
            Throw ex

        Finally
            oForm.Freeze(False)
        End Try
    End Sub
    Public Function Call_CIS_B1_WS(sPath As String, sParameters As String, sSource As String, ByRef sResult As String) As JsonObject
        Dim sExtUrl, sExtKey1, sParametersEncrypted, sData, sHandshake, sJSON As String, oB1ToCIS_WS As B1ToCIS_WS
        Dim sb As StringBuilder, sSynch As String, bSkip As Boolean
        Dim sEncrypted, sDecrypted, sYN As String, jsObj As Json.JsonObject


        'Use the web service to update the customer
        GetOneConfigRec("ExtUrl", sYN, sExtUrl)
        GetOneConfigRec("ExtKey", sYN, sExtKey1)
        GetOneConfigRec("ExtHsk", sYN, sHandshake)

        Try
            CISAPIEncr = oCISDLL2.CISAPIEncr
        Catch ex As Exception
            CISAPIEncr = clsCISDLL2.CISAPIEncrType.NONE
        End Try

        Try
            sEncrypted = clsCISDLL2.EncryptAES(sParameters, oCISDLL2.ExtKeyCrypt, oCISDLL2.ExtKeyAuth)
        Catch ex As Exception
            'no encryption
            sEncrypted = sParameters
        End Try

        If CISAPIEncr = clsCISDLL2.CISAPIEncrType.AES Then
            sEncrypted = HttpUtility.UrlEncode(sEncrypted)
        End If


        oB1ToCIS_WS = New B1ToCIS_WS(sExtUrl)

        Try
            oB1ToCIS_WS.Timeout = 120000
            sResult = oB1ToCIS_WS.Perform(sHandshake, sSource, sPath, sEncrypted)
        Catch ex As Exception
            Dim ex1 As New Exception("Call_CIS_B1_WS:oB1ToCIS_WS.Perform " & ex.Message & " Url: " & sExtUrl)
            Throw ex1
        End Try
        Try
            jsObj = clsCISDLL2.DecryptData(sResult, oCISDLL2, sSource)
            sDecrypted = jsObj.ToString
        Catch ex As Exception
            'no encryption
            sDecrypted = sResult
        End Try


        sResult = sDecrypted

        Return jsObj



    End Function
    Private Sub GetCurrentConfiguration(ByVal oForm As SAPbouiCOM.Form, ByVal iRow As Integer)
        Dim sSQL, sXML, sCID, sBOM As String
        Dim Command1 As New System.Data.SqlClient.SqlCommand
        Dim sPrice As String
        Dim oColXML, oCol As SAPbouiCOM.Column, oMatrix As SAPbouiCOM.Matrix, oEdit As SAPbouiCOM.EditText
        Dim dMarkup, dUprice As Double, iid, iCurrentRow As Integer, sb As StringBuilder
        Dim dt As DataTable, tblresponse 'As com.decisiondesign.cisb1uat_dbserv.clsDataTableResponse
        Dim AnswerLineText As String
        Dim oCIS_API As CIS_API.CIS_API5, oConfigResponse As CIS_API.clsGetProductListResponse
        Dim bFirstAdd As Boolean
        Dim oPPSOne As clsPPSOne
        Dim oItem As SAPbouiCOM.Item
        Dim oProductList As CIS_API.clsProductList, oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListAggregate As CIS_API.clsProductListPartAggregate
        Dim oProducListCustomPart As CIS_API.clsProductListPartCustom
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProducListQuestionPart As CIS_API.clsProductListPartQuestion, dPrice, dCost As Double
        Dim oProducListConfig As CIS_API.clsProductListConfig
        Dim bAutoExpandItems As Boolean, oProductListPartQuestion As CIS_API.clsProductListPartQuestion
        Dim oMaterial As clsPPSOne.clsMaterial
        Dim oCAnswerText As CIS_API.CAnswerText
        Dim sItemCode As String, dQuantity As Double
        Dim oCell As SAPbouiCOM.Cell
        Dim s, sCardCode, sUOM As String
        Dim o, o2 As Object, lPrices As List(Of Double), lInches As List(Of Double), lFeet As List(Of Double), lTotalFeet As List(Of Double), lQty As List(Of Double)
        Dim dLprice, dFeet, dInches, dValue As Double
        Dim bDetail As Boolean = False
        Dim totalInches, totalFeet, pieces, qtyFeet As Double
        Dim iThisRow, iInchesRow As Integer
        Dim rs As SAPbobsCOM.Recordset, dQty, dCurrentQty As Double
        Dim oAggregate As CIS_API.clsProductListPartAggregate
        Dim dictItemLabels As Dictionary(Of String, String)
        Dim jsNotInBOM As Jayrock.Json.JsonArray
        Dim jsNotInBOMLine As Jayrock.Json.JsonObject
        Dim bSingleItemBOM As Boolean, dTotPrice, DescriptionOverwrite As String
        Dim sMsg As String = ""
        Dim bQuotebuilder As Boolean = False
        Dim dPricesFromList As Double
        Dim sYN, sBOMPrListYN, value, sSuccess As String
        Dim smartpartArray As JsonArray, iret As Integer
        Dim oCombo As SAPbouiCOM.ComboBox, sComboPrice As String
        Dim sMFO_DocNum, sMFO_DocEntry As String, bMFO_Update As Boolean
        Dim bBOMFirstTime As Boolean
        Dim sTranslatedItemDesc As String, iLangCode As Integer

        Try

            sComboPrice = ""
            sUOM = ""
            If bPriceLst Then

                oCombo = oForm.Items.Item("JC1CPrcLst").Specific
                Try
                    sComboPrice = oCombo.Selected.Value
                Catch ex As Exception
                    oApplication.MessageBox("Price list required for Configurator")
                    Exit Sub
                End Try
                If sComboPrice.Trim = "" Then
                    oApplication.MessageBox("Price list required for Configurator")
                    Exit Sub
                End If
            End If


            oForm.Freeze(True)

            oApplication.SetStatusBarMessage("Getting Configuration", SAPbouiCOM.BoMessageTime.bmt_Medium, False)

            oItem = oForm.Items.Item("4")
            sCardCode = oItem.Specific.Value
            sMFO_DocNum = ""

            oMatrix = oForm.Items.Item("38").Specific

            If UCase(sIntegration.Trim) = "PROCESSFORCE" Then

                oCol = oMatrix.Columns.Item("U_DocNum")
                oEdit = oCol.Cells.Item(iRow).Specific
                sMFO_DocNum = oEdit.Value
                oCol = oMatrix.Columns.Item("U_DocEntry")
                oEdit = oCol.Cells.Item(iRow).Specific
                sMFO_DocEntry = oEdit.Value

                If sMFO_DocEntry <> "" Then
                    iret = oApplication.MessageBox("Mfg Order already exists for this line which will be overwritten. Continue?", 2, "Yes", "No")
                    If iret = 2 Then
                        Exit Sub
                    Else
                        bMFO_Update = True
                    End If

                End If


            End If

            oForm.Freeze(False)

            oCol = oMatrix.Columns.Item("U_JC1CfgID")
            oEdit = oCol.Cells.Item(iRow).Specific
            sCID = oEdit.Value
            bFirstAdd = True
            bAutoExpandItems = False
            dQty = 1


            'Get the configuration from CIS_API
            oCIS_API = oCISDLL2.GetCIS_Configuration(oCompany, sCID, oConfigResponse)

            oProductList = oConfigResponse.productList
            oProducListConfig = oProductList.Contents(0)

            bSingleItemBOM = oCISDLL2.CheckSingleItemBOM(oProducListConfig, oAggregate, sBOM, dQty, dPrice, dTotPrice, DescriptionOverwrite)
            If bSingleItemBOM Then
                oCol = oMatrix.Columns.Item("1")
                oEdit = oCol.Cells.Item(iRow).Specific
                oEdit.Value = sBOM
                oCol = oMatrix.Columns.Item("14")
                oEdit = oCol.Cells.Item(iRow).Specific
                oEdit.Value = dPrice.ToString
                oCol = oMatrix.Columns.Item("11")
                oEdit = oCol.Cells.Item(iRow).Specific
                oEdit.Value = dQty.ToString
                GoTo OneLineOnly
            End If
            If bBOMForceSL Then
                'Call the Connector web service to create the BOM or update
                oCol = oMatrix.Columns.Item("1")
                oEdit = oCol.Cells.Item(iRow).Specific
                Try
                    sBOM = oEdit.Value.ToString
                Catch ex As Exception
                End Try

                iLangCode = oForm.DataSources.DBDataSources.Item(0).GetValue("LangCode", 0)
                BOMForceSL(sCID, iLangCode, oMatrix, iRow, sBOM, AnswerLineText, dPrice, dQty, jsNotInBOM)
                GoTo SLBOM
            Else


                'bAutoExpandItems = oProducListConfig.AutoExpandItems()

                GetOneConfigRec("BOMType", sYN, sBomType)
                If bDetail Then oApplication.SetStatusBarMessage("BOMType: " & sBomType, SAPbouiCOM.BoMessageTime.bmt_Medium, False)

                If UCase(sBomType) = "NONE" Or UCase(oProducListConfig.ModelTag1) = B1EXPAND Then
                    bAutoExpandItems = True
                Else
                    bAutoExpandItems = False
                End If


                If bAutoExpandItems = True Then

                    ExpandItems(oProducListConfig, oForm, bFirstAdd, iRow, AnswerLineText)

                    oCol = oMatrix.Columns.Item("U_JC1Answr")
                    oEdit = oCol.Cells.Item(iRow).Specific
                    oEdit.Value = AnswerLineText

                    oCol = oMatrix.Columns.Item("U_JC1SMTPT")
                    oEdit = oCol.Cells.Item(iRow).Specific
                    oEdit.Value = oProducListConfig.SmartPart

                    oCol = oMatrix.Columns.Item("U_JC1CfgID")
                    oEdit = oCol.Cells.Item(iRow).Specific
                    oEdit.Value = sCID


                Else

                    'Handle BOM or Integrations here

                    If sIntegration.Trim = "PPSOne" Then


                        oPPSOne = New clsPPSOne(oCompany, sItemGroup, ManageSerial, ManageBatch, sBomWhse)
                        sBOM = oPPSOne.GetOrCreateArticle(oProducListConfig, dPrice, dCost)
                        AnswerLineText = oPPSOne.AnswerText

                    ElseIf sIntegration.Trim = "ProductionOne" Then

                        sBOM = oCISDLL2.GetOrCreateBOM_API(oProducListConfig, Nothing, dPrice, dCost, dQty, AnswerLineText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, bQuotebuilder, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, 1, "", 1, "", lFeet, lInches, lTotalFeet, lQty, Nothing, sUOM, smartpartArray)

                    Else

                        'Standard B1 Bom
                        '
                        dictItemLabels = oCISDLL2.getDictLabels(oProducListConfig)

                        If bDetail Then oApplication.SetStatusBarMessage("BOMType: " & sBomType, SAPbouiCOM.BoMessageTime.bmt_Medium, False)
                        Dim s1 As String = oCompany.CompanyDB
                        sBOM = oCISDLL2.GetOrCreateBOM_API(oProducListConfig, Nothing, dPrice, dCost, dQty, AnswerLineText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, bQuotebuilder, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, 1, "", 1, "", lFeet, lInches, lTotalFeet, lQty, jsNotInBOM, sUOM, smartpartArray, dictItemLabels)
                    End If

SLBOM:

                    GetOneConfigRec("BomPrList", sBOMPrListYN, value)
                    If sBOMPrListYN = "Y" Then
                        If Not IsNothing(lPrices) Then
                            For Each dLprice In lPrices
                                dPricesFromList = dLprice
                            Next
                        Else
                            dPricesFromList = 0
                        End If
                    End If

                    'sMsg = dPrice.ToString & " | " & dPricesFromList.ToString & " | " & sYN

                    If bVndMkBuy = True Then

                        'UpdateVndMkBuyPrices(sBOM, sComboPrice, dPrice, smartpartArray, oCISDLL2.sFirstItemCode)
                        UpdateVndMkBuyPricesExt(sBOM, sComboPrice, dPrice, smartpartArray, oCISDLL2.sFirstItemCode)

                    Else
                        oCISDLL2.UpdateItemPrice(sBOM, sBOMPriceList, dPrice, oCompany, sCardCode)
                        oCISDLL2.UpdateItemPrice(sBOM, sBOMCostList, dCost, oCompany, sCardCode)
                    End If


                    oCol = oMatrix.Columns.Item("1")
                    oEdit = oCol.Cells.Item(iRow).Specific
                    If oEdit.Value.ToString = "" Then
                        bBOMFirstTime = True
                    Else
                        bBOMFirstTime = False
                    End If
                    oEdit.Value = sBOM
                    If bDetail Then oApplication.SetStatusBarMessage("BOM: " & sBOM, SAPbouiCOM.BoMessageTime.bmt_Medium, False)
                    'JC1-2025-04-04-13-38-25-666-1

                    'If sCompanyCustomized = "Mariner" Then
                    '    sTranslatedItemDesc = GetTranslatedItemDesc(oForm, oProducListConfig.SmartPart)
                    '    If sTranslatedItemDesc <> "" Then

                    '        SetDescriptionWithoutValidation(oForm, iRow, sTranslatedItemDesc)
                    '        'oCol = oMatrix.Columns.Item("3")
                    '        'oEdit = oCol.Cells.Item(iRow).Specific
                    '        'oEdit.String = sTranslatedItemDesc
                    '        oCol = oMatrix.Columns.Item("11")
                    '        oCell = oCol.Cells.Item(iRow + 1)


                    '        oCell.Click(SAPbouiCOM.BoCellClickType.ct_Regular, SAPbouiCOM.BoModifiersEnum.mt_CTRL)
                    '    End If
                    'End If

                    oCol = oMatrix.Columns.Item("U_JC1Model")
                    oEdit = oCol.Cells.Item(iRow).Specific
                    oEdit.Value = oProducListConfig.ModelName
                    If bDetail Then oApplication.SetStatusBarMessage("MODEL: " & oProducListConfig.ModelName, SAPbouiCOM.BoMessageTime.bmt_Medium, False)

                    If sBomType = "Sales" Then

                        oCol = oMatrix.Columns.Item("U_JC1CfgID")
                        oEdit = oCol.Cells.Item(iRow).Specific
                        oEdit.Value = sCID

                        oCol = oMatrix.Columns.Item("U_JC1Answr")
                        oEdit = oCol.Cells.Item(iRow).Specific
                        oEdit.Value = AnswerLineText

                        If bBOMSlsPr = True Then
                            'Update the sales line Bom Price from Configuration
                            If bTreePricOn = True Then
                                oCol = oMatrix.Columns.Item("14")
                                oEdit = oCol.Cells.Item(iRow).Specific
                                oEdit.Value = dPrice.ToString
                            Else
                                For Each dLprice In lPrices
                                    iRow += 1
                                    oCol = oMatrix.Columns.Item("14")
                                    oEdit = oCol.Cells.Item(iRow).Specific
                                    oEdit.Value = dLprice
                                Next
                            End If
                        End If

                        iRow = oMatrix.RowCount - 1

                    ElseIf sBomType = "Template" Then
                        'dQty As Double
                        If UCase(sCompanyCustomized) = "METALMAX" Then
                            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
                            oCol = oMatrix.Columns.Item("U_JC1CfgID")
                            oEdit = oCol.Cells.Item(iRow).Specific
                            oEdit.Value = sCID

                            iThisRow = iRow + 1 'Skip Bom Line

                            'Look up the BOM
                            'Loop Through Items and populate mm user fields: Pieces, Feet, Inches
                            sSQL = "SELECT T1.""Father"", T1.""Code"", T1.""U_Pieces"", T1.""U_Feet"", T1.""U_Inches"" FROM ""ITT1""  T1 WHERE T1.""Father"" = '" & sBOM & "'"
                            rs.DoQuery(sSQL)
                            Do While Not rs.EoF
                                pieces = rs.Fields.Item("U_Pieces").Value
                                oCol = oMatrix.Columns.Item("U_Pieces")
                                oEdit = oCol.Cells.Item(iThisRow).Specific
                                oEdit.Value = pieces

                                dFeet = rs.Fields.Item("U_Feet").Value
                                oCol = oMatrix.Columns.Item("U_Feet")
                                oEdit = oCol.Cells.Item(iThisRow).Specific
                                oEdit.Value = dFeet

                                dInches = rs.Fields.Item("U_Inches").Value
                                oCol = oMatrix.Columns.Item("U_Inches")
                                oEdit = oCol.Cells.Item(iThisRow).Specific
                                oEdit.Value = dInches

                                oCol = oMatrix.Columns.Item("14")
                                oEdit = oCol.Cells.Item(iThisRow).Specific
                                oEdit.Value = 0.0 'price zero for MetalMax
                                oCol = oMatrix.Columns.Item("21")
                                oEdit = oCol.Cells.Item(iThisRow).Specific
                                oEdit.Value = 0.0 'price zero for MetalMax

                                iThisRow += 1
                                rs.MoveNext()

                            Loop
                        Else
                            oCol = oMatrix.Columns.Item("U_JC1CfgID")
                            oEdit = oCol.Cells.Item(iRow).Specific
                            oEdit.Value = sCID

                            'A regular template BOM so update quantity
                            oCol = oMatrix.Columns.Item("11")
                            oEdit = oCol.Cells.Item(iRow).Specific
                            oEdit.Value = dQty.ToString

                        End If

                        iRow = oMatrix.RowCount - 1


                    Else 'Production or Assembly
                        'iRow = oMatrix.RowCount - 1

                        oCol = oMatrix.Columns.Item("11")
                        oEdit = oCol.Cells.Item(iRow).Specific

                        If bBOMFirstTime = True Then
                            oEdit.Value = dQty.ToString
                        End If


                        If sBOMPriceList.Trim = "" Or sBomType = "None" Or sBOMPrListYN = "Y" Then

                            oCol = oMatrix.Columns.Item("14")
                            oEdit = oCol.Cells.Item(iRow).Specific
                            oEdit.Value = dPrice.ToString
                            'sMsg = sMsg & " " & sBOMPrListYN
                            If bDetail Then oApplication.SetStatusBarMessage("PRICE", SAPbouiCOM.BoMessageTime.bmt_Medium, False)

                        End If

                        If sUOM.Trim <> "" Then
                            oCol = oMatrix.Columns.Item("1470002145")
                            oEdit = oCol.Cells.Item(iRow).Specific
                            Try
                                oEdit.Value = sUOM
                            Catch ex As Exception
                            End Try

                        End If

                        oCol = oMatrix.Columns.Item("U_JC1CfgID")
                        oEdit = oCol.Cells.Item(iRow).Specific
                        oEdit.Value = sCID
                        If bDetail Then oApplication.SetStatusBarMessage("CID" + sCID, SAPbouiCOM.BoMessageTime.bmt_Medium, False)

                        oCol = oMatrix.Columns.Item("U_JC1Answr")
                        oEdit = oCol.Cells.Item(iRow).Specific
                        oEdit.Value = AnswerLineText
                        If bDetail Then oApplication.SetStatusBarMessage("Answer" + AnswerLineText, SAPbouiCOM.BoMessageTime.bmt_Medium, False)

                        oCol = oMatrix.Columns.Item("U_JC1SMTPT")
                        oEdit = oCol.Cells.Item(iRow).Specific
                        oEdit.Value = oProducListConfig.SmartPart
                        If bDetail Then oApplication.SetStatusBarMessage("SmartPart" + oProducListConfig.SmartPart, SAPbouiCOM.BoMessageTime.bmt_Medium, False)

                        oCol = oMatrix.Columns.Item("U_JC1SMTPTDESC")
                        oEdit = oCol.Cells.Item(iRow).Specific
                        oEdit.Value = oProducListConfig.SmartDescription
                        If sCompanyCustomized = "ESPEN" Then
                            oCol = oMatrix.Columns.Item("U_Enh_Desc")
                            oEdit = oCol.Cells.Item(iRow).Specific
                            If Not IsNothing(oProducListConfig.SmartDescription) Then
                                oEdit.Value = oProducListConfig.SmartDescription
                            End If
                        End If
                        If bDetail Then oApplication.SetStatusBarMessage("SmartDesc" + oProducListConfig.SmartDescription, SAPbouiCOM.BoMessageTime.bmt_Medium, False)


                    End If

                End If
                If bDetail Then oApplication.SetStatusBarMessage("SetCellFocus", SAPbouiCOM.BoMessageTime.bmt_Medium, False)



                oMatrix.SetCellFocus(iRow + 1, "1")
                oCell = oMatrix.Columns.Item("0").Cells.Item(iRow + 1)
                oCell.Click()

                Try

                    If Not IsNothing(jsNotInBOM) Then

                        iCurrentRow = oMatrix.RowCount

                        For Each jsNotInBOMLine In jsNotInBOM
                            'AddOneLineSL(oOrderJS, oThisLine, bFirstLine, jsNotInBOMLine("ItemCode"), "", jsNotInBOMLine("Quantity"), jsNotInBOMLine("Price"), oProducListConfig.QuoteProductId, sTaxCode, "", 100, "", bBomTaxable, 0, "", "", "", oQuoteHeader, "", Nothing, False)
                            oCol = oMatrix.Columns.Item("1")
                            oEdit = oCol.Cells.Item(iCurrentRow).Specific
                            oEdit.Value = jsNotInBOMLine("ItemCode")
                            oCol = oMatrix.Columns.Item("11")
                            oEdit = oCol.Cells.Item(iCurrentRow).Specific
                            oEdit.Value = jsNotInBOMLine("Quantity")
                            oCol = oMatrix.Columns.Item("14")
                            oEdit = oCol.Cells.Item(iCurrentRow).Specific
                            oEdit.Value = jsNotInBOMLine("Price")
                            iCurrentRow += 1
                        Next

                    End If

                Catch ex As Exception

                    oApplication.SetStatusBarMessage(ex.Message & " | " & ex.StackTrace, SAPbouiCOM.BoMessageTime.bmt_Short, False)
                End Try

                oApplication.SetStatusBarMessage("Getting Configuration Complete " & sMsg, SAPbouiCOM.BoMessageTime.bmt_Short, False)

                If (UCase(sIntegration.Trim = "PROCESSFORCE")) And bMFO_Update = True Then
                    oApplication.SetStatusBarMessage("Updating Mfg Order: " & sMsg, SAPbouiCOM.BoMessageTime.bmt_Short, False)

                    UdateProcessForceMFO(oForm, iRow)
                    'Refresh the Form? Data has changed.
                Else
                    'Do nothing
                End If

            End If

OneLineOnly:

        Catch ex As Exception
            Throw ex

        Finally
            oForm.Freeze(False)
        End Try

    End Sub

    Private Sub SetDescriptionWithoutValidation(form As SAPbouiCOM.Form, rowIndex As Integer, newDescription As String)
        Try
            ' Suppress events
            suppressEvents = True

            ' Get the matrix
            Dim matrix As SAPbouiCOM.Matrix = DirectCast(form.Items.Item("38").Specific, SAPbouiCOM.Matrix)

            ' Get the Description column (column 3)
            Dim description As SAPbouiCOM.EditText = DirectCast(matrix.Columns.Item("3").Cells.Item(rowIndex).Specific, SAPbouiCOM.EditText)

            ' Store the currently focused item and column
            'Dim currentFocusedItem As String = form.ActiveItem
            'Dim currentFocusedColumn As String = If(matrix.GetCellFocus()?.ColumnUID, Nothing)

            ' Set the Description value
            description.String = newDescription

            ' Move focus to the next column (mimicking Shift+Tab)
            'Dim nextColumn As String = GetNextColumn(matrix, "11")
            'If Not String.IsNullOrEmpty(nextColumn) Then
            '    matrix.Columns.Item(nextColumn).Cells.Item(rowIndex).Click()
            'End If

            ' Restore original focus if needed
            'If Not String.IsNullOrEmpty(currentFocusedItem) AndAlso Not String.IsNullOrEmpty(currentFocusedColumn) Then
            '    matrix.Columns.Item(currentFocusedColumn).Cells.Item(rowIndex).Click()
            'End If
        Catch ex As Exception
            oApplication.MessageBox($"Error: {ex.Message}")
        Finally
            ' Re-enable events
            suppressEvents = False
        End Try
    End Sub



    ' Helper method to determine the next column
    Private Function GetNextColumn(matrix As SAPbouiCOM.Matrix, currentColumnUID As String) As String
        Dim columns As SAPbouiCOM.Columns = matrix.Columns
        For i As Integer = 0 To columns.Count - 1
            If columns.Item(i).UniqueID = currentColumnUID AndAlso i + 1 < columns.Count Then
                Return columns.Item(i + 1).UniqueID
            End If
        Next
        Return Nothing
    End Function


    Private Function GetTranslatedItemDesc(oForm As SAPbouiCOM.Form, sSmartPart As String) As String
        Dim iLangCode As Integer, sDesciption, sSQL, sVal As String
        Dim rs As SAPbobsCOM.Recordset

        If sSmartPart.Trim = "" Then
            Return ""
        End If

        iLangCode = oForm.DataSources.DBDataSources.Item(0).GetValue("LangCode", 0)
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT T1.""Trans"" FROM OMLT T0 , MLT1 T1 WHERE T0.""TranEntry"" = T1.""TranEntry"" and  T0.""TableName"" = 'OITM' and   T0.""FieldAlias"" = 'ItemName' and   T1.""LangCode"" = " & iLangCode.ToString
        sSQL &= "  and T0.""PK"" = '" & sSmartPart & "'"

        rs.DoQuery(sSQL)

        If rs.RecordCount = 0 Then
            Return ""
        End If

        rs.MoveFirst()

        sVal = rs.Fields.Item(0).Value.ToString

        Return sVal

    End Function

    Private Sub UpdateVndMkBuyPricesExt(sItem As String, sPriceList As String, dPrice As Double, smartpartarray As JsonArray, sFirstItemCode As String)
        Dim jsData, jsParameters As JsonObject
        Dim sEncodedParam, sData As String
        Dim sYN, sExtUrl, sExtKey, sHandshake, sParameters, sDataEncrypted, sSource, sResult As String
        Dim oB1ToCIS_WS As B1ToCIS_WS
        Dim q1, q2 As String

        '{"parameters":{"itemCode":"SEG2-S3", "priceList":"5", "price":"1650","smartpartarray":[{"ItemCode":"SEG2-SEGMENT","Value":"SEG2","Category":"SERIES","Quantity":1},{"ItemCode":"SEG3","Value":"S3","Category":"Test1","Quantity":1}],"firstItemCode":"SEG2"}}

        q1 = Chr(34)
        q2 = q1 & q1
        'Use the web service to update the customer
        GetOneConfigRec("ExtUrl", sYN, sExtUrl)
        GetOneConfigRec("ExtKey", sYN, sExtKey)
        GetOneConfigRec("ExtHsk", sYN, sHandshake)

        'oDBDS = oForm.DataSources.DBDataSources.Item("OCRD")
        'sCardCode = oDBDS.GetValue("CardCode", 0)
        'sCardType = oDBDS.GetValue("CardType", 0)

        jsParameters = New JsonObject
        jsParameters("itemCode") = sItem
        jsParameters("priceList") = sPriceList
        jsParameters("price") = dPrice.ToString
        jsParameters("smartpartarray") = smartpartarray
        jsParameters("firstItemCode") = sFirstItemCode

        '{"parameters":{"itemCode":"SEG2-S3", "priceList":"5", "price":"1650","smartpartarray":[{"ItemCode":"SEG2-SEGMENT","Value":"SEG2","Category":"SERIES","Quantity":1},{"ItemCode":"SEG3","Value":"S3","Category":"Test1","Quantity":1}],"firstItemCode":"SEG2"}}
        sParameters = jsParameters.ToString

        jsData = New JsonObject
        jsData("parameters") = jsParameters
        sData = Jayrock.Json.Conversion.JsonConvert.ExportToString(jsData)

        If CISAPIEncr = CISAPIEncrType.AES Then
            sDataEncrypted = clsCISDLL2.EncryptAES(sData, oCISDLL2.ExtKeyCrypt, oCISDLL2.ExtKeyAuth)
            sDataEncrypted = HttpUtility.UrlEncode(sDataEncrypted)
        Else
            sEncodedParam = HttpUtility.UrlEncode(sData)
            If sExtKey.Trim = "" Then
                sDataEncrypted = sEncodedParam
            Else
                sDataEncrypted = Encrypt(sExtKey, sEncodedParam)
            End If
        End If


        'sData = jsData.ToString
        oB1ToCIS_WS = New B1ToCIS_WS(sExtUrl)
        sSource = "PriceUpdate"

        Try
            sResult = oB1ToCIS_WS.Perform(sHandshake, sSource, "UPDATEVNDPRICES", sDataEncrypted)
        Catch ex As Exception
            Dim ex1 As New Exception("oB1ToCIS_WS.Perform " & ex.Message & " Url: " & sExtUrl)
            Throw ex1
        End Try
        If sResult.Substring(0, 16) = "{""success"":false" Then
            Dim ex1 As New Exception("oB1ToCIS_WS.Perform Result: " & sResult)
            Throw ex1
        End If

    End Sub
    Private Sub UpdateVndMkBuyPrices(sItem As String, sPriceList As String, dPrice As Double, smartpartarray As JsonArray, sFirstItemCode As String)
        Dim oItem As SAPbobsCOM.Items, iRet, iErr As Integer, sErr As String, iPriceList, sMsg As String, dLineTot, dItemPrice As Double
        Dim smartpartobject As JsonObject
        Dim oCombo As SAPbouiCOM.ComboBox, rs As SAPbobsCOM.Recordset, sSQL, sCardCode, sListNum As String, sComponentItem, sDate As String
        oItem = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems)

        Try
            Try
                iPriceList = CInt(sPriceList)
            Catch ex As Exception
                Exit Sub
            End Try

            If oItem.GetByKey(sItem) Then
                '1. Update the item with the current sales price for the given price list

                UpdateOnePriceList(oItem, iPriceList, dPrice)

                '2. Update all the sales price lists
                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
                sSQL = "SELECT T0.""ListNum"" FROM OPLN T0 WHERE T0.""U_JC1_AutoPrice"" = 'Y'"
                rs.DoQuery(sSQL)
                Do While Not rs.EoF

                    sListNum = rs.Fields.Item(0).Value

                    TallyOnePrice(oItem, smartpartarray, sListNum)
                    rs.MoveNext()
                Loop


                '3 Finally - calc the vendors prices and update
                'For each Vendor
                'Get the Vendors price list
                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
                sSQL = "Select T1.""ListNum"" FROM OSCN T0  INNER JOIN OCRD T1 On T0.""CardCode"" = T1.""CardCode"" WHERE T0.""ItemCode"" = '" & sFirstItemCode & "'"
                rs.DoQuery(sSQL)
                Do While Not rs.EoF

                    sListNum = rs.Fields.Item(0).Value
                    TallyOnePrice(oItem, smartpartarray, sListNum)
                    rs.MoveNext()
                Loop

                iRet = oItem.Update()
                If iRet <> 0 Then
                    oCompany.GetLastError(iErr, sErr)
                    Dim ex As New Exception(sErr)
                    Throw ex
                End If

            End If


        Catch ex As Exception
            sMsg = "UpdateVndMkBuyPrices - Problem with Vendor setup data: " & ex.Message
            Dim ex1 As New Exception(sMsg)
            Throw ex1
        End Try

    End Sub
    Private Sub TallyOnePrice(oItem As SAPbobsCOM.Items, smartpartarray As JsonArray, sListNum As String)
        Dim smartpartobject As JsonObject, sComponentItem As String
        Dim dQuantity As Double
        Dim rtnParams As SAPbobsCOM.ItemPriceReturnParams
        Dim rs As SAPbobsCOM.Recordset, dLineTot, dItemPrice As Double, iListNum As Integer
        Dim params As SAPbobsCOM.ItemPriceParams
        Dim dTotal As Double

        dTotal = 0
        If IsNumeric(sListNum) Then
            iListNum = CInt(sListNum)
        Else
            iListNum = 0
        End If

        For Each smartpartobject In smartpartarray
            'Iterate through the smart part and lookup component prices and tally Vendor Price
            sComponentItem = smartpartobject("ItemCode")
            sValue = smartpartobject("Value")
            dQuantity = smartpartobject("Quantity")
            'look up the price in the Vendors PriceList 
            params = oCompany.GetCompanyService.GetDataInterface(SAPbobsCOM.CompanyServiceDataInterfaces.csdiItemPriceParams)
            'params.CardCode = sCardCode
            params.PriceList = iListNum
            params.ItemCode = sComponentItem
            'params.UoMEntry = 1
            'params.UoMQuantity = dQuantity
            params.InventoryQuantity = dQuantity
            'sDate = Now.ToString("yyyy-MM-dd")
            params.Date = Now
            'params.PriceList = sListNum
            '
            rtnParams = oCompany.GetCompanyService.GetDataInterface(SAPbobsCOM.CompanyServiceDataInterfaces.csdiItemPriceReturnParams)
            rtnParams = oCompany.GetCompanyService().GetItemPrice(params)
            dItemPrice = rtnParams.Price
            dLineTot = dItemPrice * dQuantity
            dTotal = dTotal + dLineTot

        Next


        'Update the price list for the item.
        UpdateOnePriceList(oItem, iListNum, dTotal)
    End Sub

    Private Sub UpdateOnePriceList(oItem As SAPbobsCOM.Items, iPriceList As Integer, dPrice As Double)
        Dim bFound As Boolean, i As Integer

        bFound = False
        For i = 0 To oItem.PriceList.Count - 1
            oItem.PriceList.SetCurrentLine(i)
            If oItem.PriceList.PriceList = iPriceList Then
                oItem.PriceList.Price = dPrice
                bFound = True
                Exit For
            End If
        Next


    End Sub
    Private Function GetPriceFromBOM(oCompany As SAPbobsCOM.Company, sBOM As String) As Double
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, dPrice As Double

        rs = oCompany.GetBusinessObject(BoRecordset)

        sSQL = "SELECT T0.""Father"",Sum (T0.""Quantity"" * T0.""Price"") FROM ITT1 T0 WHERE T0.""Father"" = '" & sBOM & "' GROUP BY T0.""Father"""
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            dPrice = rs.Fields.Item(1).Value
            Return dPrice
        Else
            Dim ex As New Exception("GetPriceFromBOM - Not found: " & sBOM)
            Throw ex
        End If


    End Function
    Private Sub SetOADMFlags()
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, bReturn As Boolean

        rs = oCompany.GetBusinessObject(BoRecordset)
        sSQL = "Select ""TreePricOn"" from OADM"
        rs.DoQuery(sSQL)
        If rs.Fields.Item(0).Value = "Y" Then
            bTreePricOn = True
        Else
            bTreePricOn = False
        End If



    End Sub
    Private Sub ExpandItems(oProducListConfig As CIS_API.clsProductListConfig, oForm As SAPbouiCOM.Form, ByRef bFirstAdd As Boolean, ByRef iCurrentRow As Integer, ByRef sAnswerText As String)

        Dim oCol As SAPbouiCOM.Column, oEdit As SAPbouiCOM.EditText
        Dim dMarkup, dUprice As Double, iid, sb As StringBuilder
        Dim oCIS_API As CIS_API.CIS_API5, oConfigResponse As CIS_API.clsGetProductListResponse
        '
        Dim oProductList As CIS_API.clsProductList, oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListAggregate As CIS_API.clsProductListPartAggregate
        Dim oProducListCustomPart As CIS_API.clsProductListPartCustom
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProducListQuestionPart As CIS_API.clsProductListPartQuestion, dPrice As Double
        Dim oProductListPartQuestion As CIS_API.clsProductListPartQuestion
        Dim oMaterial As clsPPSOne.clsMaterial
        Dim oCAnswerText As CIS_API.CAnswerText
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim sItemCode As String, dQuantity, dInches, dFeet As Double
        Dim s As String, oMatrix As SAPbouiCOM.Matrix
        Dim CRLF, sFieldName As String, dValue As Double
        Dim OneExtraField As CIS_API.T_FIELDDATA

        CRLF = Chr(13) & Chr(10)

        Try

            oMatrix = oForm.Items.Item("38").Specific


            For Each oProductListItem In oProducListConfig.Contents


                Select Case oProductListItem.Type

                    Case CIS_API.ProductListItemType.QUESTION_TYPE

                        oProducListQuestion = oProductListItem
                        For Each oProductListItem2 In oProducListQuestion.Contents 'the item list for this question


                            Select Case oProductListItem2.Type

                                Case CIS_API.ProductListItemType.AGGREGATE_TYPE

                                    oProductListPartAggregate = oProductListItem2

                                    If oProductListPartAggregate.AggregateType <> CIS_API.AggregateType.Item Then
                                        GoTo Next_Expanded_Item
                                    End If

                                    sItemCode = oProductListPartAggregate.ItemName
                                    dQuantity = oProductListPartAggregate.Quantity

                                    If dQuantity = 0 Then
                                        GoTo Next_Expanded_Item
                                    End If

                                    'Explode Lines to the order here

                                    Try

                                        If bFirstAdd = True Then
                                            bFirstAdd = False
                                        Else
                                            iCurrentRow = oMatrix.RowCount
                                            'oMatrix.AddRow(1, iCurrentRow)
                                            'iCurrentRow += 1
                                        End If


                                        oCol = oMatrix.Columns.Item("1")
                                        oEdit = oCol.Cells.Item(iCurrentRow).Specific
                                        oEdit.Value = sItemCode

                                        oCol = oMatrix.Columns.Item("11")
                                        oEdit = oCol.Cells.Item(iCurrentRow).Specific
                                        oEdit.Value = dQuantity.ToString



                                        If UCase(sCompanyCustomized) = "METALMAX" Then
                                            For Each OneExtraField In oProductListPartAggregate.ExtraFieldData

                                                sFieldName = OneExtraField.Name
                                                dValue = OneExtraField.Value

                                                Select Case sFieldName

                                                    Case "Cut Length FT"
                                                        oCol = oMatrix.Columns.Item("U_Feet")
                                                        oEdit = oCol.Cells.Item(iCurrentRow).Specific
                                                        oEdit.Value = dValue.ToString

                                                    Case "Cut Length INS"
                                                        oCol = oMatrix.Columns.Item("U_Inches")
                                                        oEdit = oCol.Cells.Item(iCurrentRow).Specific
                                                        oEdit.Value = dValue.ToString

                                                End Select
                                            Next


                                        End If


                                        oCol = oMatrix.Columns.Item("14")
                                        oCol.Cells.Item(iCurrentRow).Click()
                                        'oEdit = oCol.Cells.Item(iCurrentRow).Specific
                                        'oEdit.Value = oMaterial.Price




                                    Catch ex As Exception
                                        s = ex.Message & " " & sItemCode
                                        Throw ex

                                    End Try


                                Case CIS_API.ProductListItemType.QUESTIONPART_TYPE

                                    If bInclAnQu = True Then

                                        oProductListPartQuestion = oProductListItem2

                                        If bIncludeQuestion = True Then
                                            sAnswerText = " " & sAnswerText & oProductListPartQuestion.Label & oCISDLL2.sQASeparator & " "
                                        End If

                                        For Each oCAnswerText In oProductListPartQuestion.Answers

                                            sAnswerText = " " & sAnswerText & oCAnswerText.Description & sAnswerSeparator & " "

                                        Next

                                        sAnswerText = sAnswerText & CRLF
                                    End If


                            End Select
Next_Expanded_Item:


                        Next


                End Select

            Next

        Catch ex As Exception
            Dim ex1 As New Exception("Error in ExpandItems: " & ex.Message)
            Throw ex1

        Finally
            oForm.Freeze(False)
        End Try
    End Sub

    Private Function CreateOrUpdateProductionWO(sDocnum As String)
        Dim oWO As SAPbobsCOM.ProductionOrders

        oWO = oCompany.GetBusinessObject(oProductionOrders)
        oWO.ItemNo = sStdBOM












    End Function
    '    Private Function GetOrCreateBOM(ByVal sXML As String, ByRef sPrice As String, ByRef AnswerLineText As String) As String
    '        Dim sBom As String, bOK As Boolean, iRet, iErr As Integer, sErr As String
    '        Dim oBOM As SAPbobsCOM.ProductTrees
    '        Dim XMLSettings As New XmlReaderSettings
    '        Dim XMLTextReader As System.Xml.XmlTextReader ', XMLItemsTree, XMLItem
    '        Dim XMLDom As New XmlDocument, sXML2 As String

    '        Dim i As Integer
    '        Dim oLines As New Collection
    '        Dim bFirst As Boolean, oItem As SAPbobsCOM.Items
    '        Dim rs As SAPbobsCOM.Recordset, sSQL As String
    '        Dim dTotPrice, dQty As Double
    '        Dim dtItems As DataTable, dvItems As DataView, oValues() As Object
    '        Dim spartnumber, modelname, modeldescription, description, spartsource, answerlabel, answervalue As String
    '        Dim XMLItemsTree As XmlReader
    '        Dim XMLItem, XMLItemAnswerTree, XMLItemAnswer, XMLAnswers As XmlReader, questionid, questiontext, questiontype, answertext, smartpart, aggtype As String
    '        Dim crlf, tab, simpletext As String

    '        AnswerLineText = ""

    '        crlf = Chr(13) & Chr(10)
    '        tab = Chr(9)


    '        rs = oCompany.GetBusinessObject(BoRecordset)

    '        dTotPrice = 0
    '        dtItems = New DataTable("Items")
    '        dtItems.Columns.Add("partnumber", System.Type.GetType("System.String"))
    '        dtItems.Columns.Add("quantity", System.Type.GetType("System.Double"))
    '        dtItems.Columns.Add("price", System.Type.GetType("System.Double"))


    '        If 1 = 2 Then
    '            'replace xml here
    '            sXML = ""
    '            XMLDom.Load("../XMLFile1.xml")
    '            sXML = XMLDom.OuterXml

    '            'Dim fs As FileStream = File.Open("XMLFile2.xml", FileMode.Open, FileAccess.Read)
    '            'Dim buffer(fs.Length) As Byte
    '            'fs.Read(buffer, 0, fs.Length - 1)
    '            'sXML = System.Text.UTF8Encoding.UTF8.GetString(buffer)
    '            'fs.Close()

    '        End If


    '        XMLTextReader = New XmlTextReader(New System.IO.StringReader(sXML))

    '        bOK = XMLTextReader.ReadToFollowing("modelname")
    '        If bOK = False Then
    '            Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML! 'modelname'")
    '            Throw ex
    '        End If
    '        modelname = XMLTextReader.ReadString

    '        bOK = XMLTextReader.ReadToFollowing("modeldescription")
    '        If bOK = False Then
    '            Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML! 'modeldescription'")
    '            Throw ex
    '        End If
    '        modeldescription = XMLTextReader.ReadString

    '        bOK = XMLTextReader.ReadToFollowing("path")
    '        If bOK = False Then
    '            Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML! 'path'")
    '            Throw ex
    '        End If

    '        XMLItemsTree = XMLTextReader.ReadSubtree()
    '        Do While XMLItemsTree.ReadToFollowing("pathnode") = True

    '            'AnswerLineText &=  "Question " & tab & tab & "Answer" & crlf

    '            ReDim oValues(2)
    '            XMLItem = XMLItemsTree.ReadSubtree()
    '            '
    '            bOK = XMLItem.ReadToFollowing("questionid")
    '            If bOK = False Then
    '                Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - questionid!")
    '                Throw ex
    '            End If
    '            oValues(0) = XMLItem.ReadString
    '            questionid = oValues(0)

    '            '
    '            bOK = XMLItem.ReadToFollowing("questiontype")
    '            If bOK = False Then
    '                Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - questiontype!")
    '                Throw ex
    '            End If
    '            oValues(1) = XMLItem.ReadString
    '            questiontype = oValues(1)
    '            '
    '            bOK = XMLItem.ReadToFollowing("simpletext")
    '            If bOK = False Then
    '                Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - simpletext!")
    '                Throw ex
    '            End If
    '            simpletext = XMLItem.ReadString
    '            '
    '            bOK = XMLItem.ReadToFollowing("questiontext")
    '            If bOK = False Then
    '                GoTo Next_Q_item

    '                'Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - questiontext!")
    '                'Throw ex
    '            End If
    '            oValues(2) = XMLItem.ReadString
    '            questiontext = oValues(2)



    '            Select Case questiontype

    '                Case "SingleSelect", "MultipleSelect"

    '                    bOK = XMLItem.ReadToFollowing("answers")
    '                    If bOK = False Then
    '                        Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML! 'answers'")
    '                        Throw ex
    '                    End If

    '                    XMLItemAnswerTree = XMLItem.ReadSubtree()

    '                    Do While XMLItemAnswerTree.ReadToFollowing("answer") = True

    '                        bOK = XMLItemAnswerTree.ReadToFollowing("answertext")
    '                        If bOK = False Then
    '                            Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML! 'answertext'")
    '                            Throw ex
    '                        End If
    '                        answertext = XMLItemAnswerTree.ReadString
    '                        AnswerLineText &= questiontext & " " & tab & answertext & ", "
    '                    Loop

    '                Case "Numeric"

    '                    bOK = XMLItem.ReadToFollowing("numerics")
    '                    If bOK = False Then
    '                        Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML! 'numerics'")
    '                        Throw ex
    '                    End If

    '                    XMLItemAnswerTree = XMLItem.ReadSubtree()
    '                    bOK = XMLItemAnswerTree.ReadToFollowing("value")
    '                    If bOK = False Then
    '                        Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML! 'value'")
    '                        Throw ex
    '                    End If
    '                    answertext = XMLItemAnswerTree.ReadString
    '                    AnswerLineText &= questiontext & " " & tab & answertext & ", "

    '                Case "SimpleText"

    '                    answertext = simpletext
    '                    AnswerLineText &= questiontext & " " & tab & answertext & ", "


    '            End Select


    'Next_Q_item:

    '        Loop

    '        bOK = XMLTextReader.ReadToFollowing("smartpart")
    '        If bOK Then
    '            smartpart = XMLTextReader.ReadString
    '        Else
    '            smartpart = ""
    '        End If

    '        bOK = XMLTextReader.ReadToFollowing("totalcost")
    '        If bOK = False Then
    '            Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML! 'totalcost'")
    '            Throw ex
    '        End If
    '        sPrice = XMLTextReader.ReadString


    '        bOK = XMLTextReader.ReadToFollowing("items")
    '        If bOK = False Then
    '            Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML! 'items'")
    '            Throw ex
    '        End If

    '        XMLItemsTree = XMLTextReader.ReadSubtree()

    '        'XMLItemsTree = XMLTextReader.ReadSubtree
    '        Do While XMLItemsTree.ReadToFollowing("item") = True
    '            ReDim oValues(2)
    '            XMLItem = XMLItemsTree.ReadSubtree()
    '            '
    '            '
    '            bOK = XMLItem.ReadToFollowing("partsource")
    '            If bOK = False Then
    '                Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - partsource!")
    '                Throw ex
    '            End If
    '            oValues(0) = XMLItem.ReadString
    '            spartsource = oValues(0)
    '            If spartsource.Trim = "" Then
    '                Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - partsource blank!")
    '                Throw ex
    '            End If
    '            '
    '            bOK = XMLItem.ReadToFollowing("partnumber")
    '            If bOK = False Then
    '                Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - partnumber!")
    '                Throw ex
    '            End If
    '            oValues(0) = XMLItem.ReadString
    '            spartnumber = oValues(0)


    '            If spartsource = "Question" Then
    '                bOK = XMLItem.ReadToFollowing("questionanswers")
    '                If bOK = False Then
    '                    Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - questionanswers!")
    '                    Throw ex
    '                End If
    '                XMLAnswers = XMLItem.ReadSubtree
    '                Do While XMLAnswers.ReadToFollowing("answer") = True

    '                    bOK = XMLAnswers.ReadToFollowing("label")
    '                    If bOK = False Then
    '                        Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - label!")
    '                        Throw ex
    '                    End If
    '                    answerlabel = XMLAnswers.ReadString

    '                    bOK = XMLAnswers.ReadToFollowing("value")
    '                    If bOK = False Then
    '                        Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - value!")
    '                        Throw ex
    '                    End If
    '                    answervalue = XMLAnswers.ReadString

    '                    AnswerLineText &= answerlabel & " " & tab & answervalue & ", "

    '                Loop

    '            End If

    '            If spartnumber.Trim = "" Then
    '                GoTo Next_item
    '            End If
    '            '            '
    '            bOK = XMLItem.ReadToFollowing("quantity")
    '            If bOK = False Then
    '                Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - quantity!")
    '                Throw ex
    '            End If
    '            oValues(1) = XMLTextReader.ReadString
    '            Try
    '                dQty = CDbl(oValues(1))
    '            Catch ex As Exception
    '                dQty = 0
    '            End Try
    '            '
    '            bOK = XMLItem.ReadToFollowing("aggtype")
    '            If bOK = False Then
    '                Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - aggtype!")
    '                Throw ex
    '            Else
    '                aggtype = XMLTextReader.ReadString
    '            End If
    '            If aggtype.Trim <> "0" Then
    '                GoTo Next_item
    '            End If

    '            '
    '            bOK = XMLItem.ReadToFollowing("value")
    '            If bOK = False Then
    '                oValues(2) = "0"
    '                'Dim ex As New Exception("GetOrCreateBOM - Problem reading configuration XML - Price!")
    '                'Throw ex
    '            Else
    '                oValues(2) = XMLTextReader.ReadString
    '            End If


    '            If dQty <> 0 Then
    '                dtItems.Rows.Add(oValues)
    '            Else
    '                dQty = dQty
    '            End If
    'Next_item:

    '        Loop

    '        dvItems = New DataView(dtItems, "", "partnumber", DataViewRowState.CurrentRows)
    '        Dim sJC1BOM As String
    '        sJC1BOM = ""

    '        Dim sSeg, sResult As String, iSuffix As Integer

    '        For i = 0 To dvItems.Count - 1
    '            spartnumber = dvItems(i)("partnumber")
    '            dQty = dvItems(i)("quantity")
    '            If spartnumber.Trim <> "" Then
    '                sSeg = spartnumber.Trim & ":" & dQty.ToString
    '                sJC1BOM &= sSeg
    '                If i <> dvItems.Count - 1 Then
    '                    sJC1BOM &= ";"
    '                End If
    '            End If
    '        Next


    '        sSQL = "Select ItemCode, U_JC1BOM from OITM where cast(U_JC1BOM as nvarchar(max)) = cast('" & sJC1BOM & "' as nvarchar(max))"
    '        rs.DoQuery(sSQL)
    '        If rs.RecordCount > 0 Then
    '            sBom = rs.Fields.Item(0).Value
    '            'BOM could exist but if not then create it
    '            sSQL = "select * from oitt where ""TreeType"" = 'P' and ""Code"" = '" & sBom & "'"
    '            rs.DoQuery(sSQL)
    '            If rs.RecordCount < 1 Then
    '                CreateBOM(dvItems, sBom)
    '            End If
    '        Else
    '            'Create 20 Character or less BOM ID.
    '            sSQL = "Select isnull(MAX(""ItemCode""),'CBM1000000') from OITM where len(""Itemcode"") = 10 and (""ItemCode"" > 'CBM1000000') and (""ItemCode"" < 'CBM9999999')"
    '            rs.DoQuery(sSQL)
    '            sResult = rs.Fields.Item(0).Value
    '            iSuffix = sResult.Substring(3)
    '            iSuffix += 1
    '            sBom = "CBM" & iSuffix.ToString

    '            'Create the BOM item
    '            oItem = oCompany.GetBusinessObject(oItems)
    '            oItem.ItemCode = sBom
    '            If sItemGroup.Trim <> "" Then
    '                oItem.ItemsGroupCode = sItemGroup
    '            End If
    '            description = modelname & " - " & sBom
    '            oItem.ItemName = description
    '            oItem.ProcurementMethod = SAPbobsCOM.BoProcurementMethod.bom_Make
    '            oItem.PlanningSystem = SAPbobsCOM.BoPlanningSystem.bop_MRP
    '            oItem.ManageSerialNumbers = ManageSerial
    '            oItem.ManageBatchNumbers = ManageBatch
    '            oItem.UserFields.Fields.Item("U_JC1BOM").Value = sJC1BOM
    '            oItem.UserFields.Fields.Item("U_JC1Synch").Value = "N"
    '            oItem.UserFields.Fields.Item("U_JC1SMTPT").Value = smartpart
    '            oItem.InventoryUOM = "EA"
    '            oItem.PurchaseUnit = "EA"
    '            oItem.SalesUnit = "EA"
    '            If sBomWhse.Trim <> "" Then
    '                oItem.DefaultWarehouse = sBomWhse
    '            End If
    '            oItem.SalesItem = True
    '            Select Case sBomType
    '                Case "Sales", "Assembly", "Template"
    '                    oItem.InventoryItem = False
    '                    oItem.PurchaseItem = False
    '                Case Else 'Production
    '                    oItem.InventoryItem = True
    '                    oItem.PurchaseItem = False
    '            End Select

    '            'JC1Synch
    '            'oItem.PriceList.Price = dTotPrice.ToString
    '            iRet = oItem.Add
    '            If iRet <> 0 Then
    '                oCompany.GetLastError(iErr, sErr)
    '                Dim ex As New Exception(sErr)
    '                Throw ex
    '            End If

    '            'Create the BOM
    '            CreateBOM(dvItems, sBom)
    '        End If

    '        Return sBom

    '    End Function
    '    Private Sub UpdateJC1BOM(sKey As String, sUpdateDate As String)
    '        Dim sSQL As String, rs, rs2 As SAPbobsCOM.Recordset
    '        Dim sFatherCode, sItemCode, sJC1BOM, sOldJC1BOM, Seg As String, dQty As Double
    '        Dim oOITM As SAPbobsCOM.Items, ierr, iret As Integer, serr As String, bFound As Boolean

    '        rs = oCompany.GetBusinessObject(BoRecordset)
    '        rs2 = oCompany.GetBusinessObject(BoRecordset)

    '        oOITM = oCompany.GetBusinessObject(oItems)


    '        sSQL &= "     Select ""code"" from oitt where ""code"" like '" & sKey & "'"
    '        If sUpdateDate <> "" Then
    '            sSQL &= " and isnull(""updatedate"", ""createdate"") >= '" & sUpdateDate & "'"
    '        End If
    '        rs.DoQuery(sSQL)
    '        Do While Not rs.EoF
    '            sFatherCode = rs.Fields.Item(0).Value
    '            sJC1BOM = ""
    '            sSQL = "Select ""Code"", ""Quantity""  from itt1 where ""Father"" = '" & sFatherCode.Trim & "'"
    '            sSQL &= "  order by code"
    '            rs2.DoQuery(sSQL)
    '            Do While Not rs2.EoF
    '                sItemCode = rs2.Fields.Item(0).Value
    '                dQty = rs2.Fields.Item(1).Value
    '                Seg = sItemCode & ":" & dQty.ToString
    '                If sJC1BOM = "" Then
    '                    sJC1BOM = Seg
    '                Else
    '                    sJC1BOM &= ";" & Seg
    '                End If

    '                rs2.MoveNext()
    '            Loop

    '            bFound = oOITM.GetByKey(sFatherCode)
    '            If bFound = False Then
    '                oApplication.SetStatusBarMessage("Item Not Found. Item: " & sFatherCode, SAPbouiCOM.BoMessageTime.bmt_Short, True)
    '            End If
    '            sOldJC1BOM = oOITM.UserFields.Fields.Item("U_JC1BOM").Value
    '            If sJC1BOM.Trim <> sOldJC1BOM.Trim Then
    '                'Update OITM
    '                oOITM.UserFields.Fields.Item("U_JC1BOM").Value = sJC1BOM
    '                iret = oOITM.Update
    '                If iret <> 0 Then
    '                    oCompany.GetLastError(ierr, serr)
    '                    oApplication.SetStatusBarMessage("Error updating BOM Descriptor. Item: " & sFatherCode & " Error Nbr:" & ierr.ToString & " " & serr, SAPbouiCOM.BoMessageTime.bmt_Short, True)
    '                End If
    '            End If

    '            rs.MoveNext()
    '        Loop



    '        'sSQL = "Declare @Quantity as float"
    '        'sSQL &= " Declare @ItemCode as nvarchar(20)"
    '        'sSQL &= " Declare @FatherCode as nvarchar(20)"
    '        'sSQL &= " Declare @JC1BOM as nvarchar(MAX)"
    '        'sSQL &= " Declare @Seg as nvarchar(60)"
    '        'sSQL &= " DECLARE oitt_cursor CURSOR for"
    '        'sSQL &= "     Select code from oitt where code like '" & sKey & "'"
    '        'If sUpdateDate <> "" Then
    '        '    sSQL &= " and isnull(updatedate, createdate) >= '" & sUpdateDate & "'"
    '        'End If
    '        'sSQL &= " OPEN oitt_cursor"
    '        'sSQL &= " FETCH NEXT FROM oitt_cursor into @FatherCode"
    '        'sSQL &= " "
    '        'sSQL &= " WHILE @@FETCH_STATUS = 0"
    '        'sSQL &= " Begin"
    '        'sSQL &= " DECLARE itt1_cursor CURSOR for"
    '        'sSQL &= "     Select Code, Quantity  from itt1 where Father = @FatherCode order by code"
    '        'sSQL &= " 	OPEN itt1_cursor"
    '        'sSQL &= " 	set @JC1BOM = ''"
    '        'sSQL &= " 	FETCH NEXT FROM itt1_cursor into @ItemCode, @Quantity"
    '        'sSQL &= " 	WHILE @@FETCH_STATUS = 0"
    '        'sSQL &= " 	Begin"
    '        'sSQL &= " 	set @Seg = @ItemCode + CAST(':'  as nvarchar) + CAST(@Quantity as nvarchar)"
    '        'sSQL &= " 		if @JC1BOM = '' set @JC1BOM =  @Seg "
    '        'sSQL &= " 		else set @JC1BOM = @JC1BOM + ';' + @Seg "
    '        'sSQL &= " 		FETCH NEXT FROM itt1_cursor into @ItemCode, @Quantity"
    '        'sSQL &= " 	end"
    '        'sSQL &= " 	close itt1_cursor"
    '        'sSQL &= " 	deallocate itt1_cursor"
    '        'sSQL &= " 	Select @FatherCode, @JC1BOM"
    '        ''sSQL &= "   insert into #JC1BOM (ItemCode, JC1BOM) values (@FatherCode, @JC1BOM)"
    '        'sSQL &= " FETCH NEXT FROM oitt_cursor into @FatherCode"
    '        'sSQL &= " set @JC1BOM = ''"
    '        'sSQL &= " end"
    '        'sSQL &= " close oitt_cursor"
    '        'sSQL &= " deallocate oitt_cursor"
    '        'rs.DoQuery(sSQL)

    '        'Do While Not rs.EoF
    '        '    sItemCode = rs.Fields.Item(0).Value
    '        '    sJC1BOM = rs.Fields.Item(1).Value
    '        '    oOITM.GetByKey(sItemCode)
    '        '    sOldJC1BOM = oOITM.UserFields.Fields.Item("U_JC1BOM").Value
    '        '    If sJC1BOM.Trim <> sOldJC1BOM.Trim Then
    '        '        'Update OITM
    '        '        oOITM.UserFields.Fields.Item("U_JC1BOM").Value = sJC1BOM
    '        '        iret = oOITM.Update
    '        '        If iret <> 0 Then
    '        '            oApplication.SetStatusBarMessage("Error updating BOM Descriptor. Item: " & sItemCode & " " & serr, SAPbouiCOM.BoMessageTime.bmt_Short, True)
    '        '        End If
    '        '    End If

    '        '    rs.MoveNext()
    '        'Loop



    '    End Sub



    'Private Sub CreateBOM(dvItems As DataView, sBom As String)
    '    Dim bOK As Boolean, iRet, iErr, i As Integer, sErr, spartnumber As String
    '    Dim oBOM As SAPbobsCOM.ProductTrees, bFirst As Boolean, dqty As Double, smsg As String

    '    oBOM = oCompany.GetBusinessObject(oProductTrees)
    '    oBOM.Quantity = 1
    '    oBOM.TreeCode = sBom
    '    Select Case sBomType
    '        Case "Sales"
    '            oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iSalesTree
    '        Case "Assembly"
    '            oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iAssemblyTree
    '        Case "Template"
    '            oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iTemplateTree
    '        Case Else 'Production
    '            oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iProductionTree
    '    End Select

    '    bFirst = True
    '    For i = 0 To dvItems.Count - 1
    '        spartnumber = dvItems(i)("partnumber")
    '        dqty = dvItems(i)("quantity")

    '        If spartnumber.Trim <> "" Then
    '            If bFirst = True Then
    '                bFirst = False
    '            Else
    '                oBOM.Items.Add()
    '            End If
    '            oBOM.Items.ItemCode = spartnumber.Trim
    '            oBOM.Items.Quantity = dqty
    '            If bIntegration = True Then
    '                If sIntegration = "ProductionOne" Then
    '                    oBOM.Items.UserFields.Fields.Item("U_NBS_MatlQty").Value = dqty
    '                End If
    '            End If
    '            oBOM.Items.PriceList = -2
    '        End If

    '    Next

    '    iRet = oBOM.Add()
    '    If iRet <> 0 Then
    '        oCompany.GetLastError(iErr, sErr)
    '        If iErr = -2028 Then
    '            smsg = CheckForInvalidPartNumber(oBOM)
    '            Dim ex As New Exception(smsg)
    '            Throw ex
    '        Else
    '            Dim ex As New Exception(sErr)
    '            Throw ex
    '        End If



    '    End If

    'End Sub


    'Private Function CheckForInvalidPartNumber(oBOM As SAPbobsCOM.ProductTrees) As String

    '    Dim i As Integer, spartnumber As String, bOK As Boolean, sPartList As String

    '    For i = 0 To oBOM.Items.Count - 1
    '        oBOM.Items.SetCurrentLine(i)
    '        spartnumber = oBOM.Items.ItemCode
    '        bOK = ValidateItemCode(spartnumber)
    '        If bOK = False Then
    '            sPartList &= spartnumber & ";"

    '        End If

    '    Next

    '    Return "Missing Part Numbers for BOM: " & sPartList



    'End Function
    'Public Function ValidateItemCode(ByVal sItemCode As String) As Boolean
    '    Dim oRecset As SAPbobsCOM.Recordset, ssql As String, iCount As Integer
    '    oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
    '    ssql = "select ""ItemCode"" from oitm where ""ItemCode"" =  '" & sItemCode & "'"
    '    oRecset.DoQuery(ssql)
    '    iCount = oRecset.RecordCount
    '    System.Runtime.InteropServices.Marshal.ReleaseComObject(oRecset)
    '    GC.Collect()
    '    If iCount > 0 Then
    '        Return True
    '    Else
    '        Return False
    '    End If
    'End Function

    Private Sub EventHandlerMarketingDocsUFields(ByVal oForm As SAPbouiCOM.Form, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim sUserName As String, sCCOK As String, oItem As SAPbouiCOM.Item, sSuperUser As String
        Dim oFormMain As SAPbouiCOM.Form


        ' Suppress marketing documents that are not enabled
        Select Case oForm.TypeEx
            Case "-139"
                If bSalesOrder = False Then Exit Sub
            Case "-149"
                If bQuote = False Then Exit Sub
            Case "-133"
                If bInvoice = False Then Exit Sub
        End Select

        oFormMain = oApplication.Forms.GetFormByTypeAndCount(oForm.TypeEx, oForm.TypeCount)

        If pVal.Before_Action = False Then
            If pVal.EventType = et_FORM_ACTIVATE Then

            ElseIf pVal.EventType = et_COMBO_SELECT Then

            End If

        Else 'before action = true

        End If

    End Sub

    Private Sub SaveLastMode(ByVal oForm As SAPbouiCOM.Form, Optional ByVal bPaymentForm As Boolean = False)
        Dim sDocField As String, sSeries As String, oCombo As SAPbouiCOM.ComboBox, sSeriesField, sDocnum As String
        Dim oItem As SAPbouiCOM.Item, sDocentry As String, oEdit, oEdit2 As SAPbouiCOM.EditText

        oForm.DataSources.UserDataSources.Item("LastMode").Value = ""
        oForm.DataSources.UserDataSources.Item("Docnum").Value = ""
        oForm.DataSources.UserDataSources.Item("DocEntry").Value = ""

        If oForm.Mode = fm_ADD_MODE Or oForm.Mode = fm_UPDATE_MODE Then

            oForm.DataSources.UserDataSources.Item("LastMode").Value = oForm.Mode.ToString
            If bPaymentForm = False Then
                sDocField = "8"
                sSeriesField = "88"
            Else
                sDocField = "3"
                sSeriesField = "87"
            End If

            'oItem = oForm.Items.Item(sSeriesField)
            'oItem.Click(SAPbouiCOM.BoCellClickType.ct_Regular)
            'oCombo = oItem.Specific
            'sSeries = oCombo.Selected.Value
            ' oForm.DataSources.UserDataSources.Item("Series").Value = sSeries


            oEdit = oForm.Items.Item(sDocField).Specific
            sDocnum = oEdit.Value
            oEdit = oForm.Items.Item(sDocField).Specific
            oForm.DataSources.UserDataSources.Item("Docnum").Value = oEdit.Value
            sDocentry = oForm.DataSources.DBDataSources.Item(0).GetValue("DocEntry", 0)
            oForm.DataSources.UserDataSources.Item("DocEntry").Value = sDocentry
        End If



    End Sub


    Private Sub AddUserDataSources(ByVal oForm As SAPbouiCOM.Form)
        Dim uds As SAPbouiCOM.UserDataSource

        uds = oForm.DataSources.UserDataSources.Add("LastMode", dt_SHORT_TEXT, 50)
        uds = oForm.DataSources.UserDataSources.Add("LastCID", dt_SHORT_TEXT, 254)


    End Sub
    Public Sub LoadMenu(ByVal XMLFile As String)
        Dim oXML As System.Xml.XmlDocument
        Dim strXML As String
        Try
            oXML = New System.Xml.XmlDocument
            oXML.Load(XMLFile)
            strXML = oXML.InnerXml()
            oApplication.LoadBatchActions(strXML)
        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Sub

    Private Sub oApplication_LayoutKeyEvent(ByRef eventInfo As SAPbouiCOM.LayoutKeyInfo, ByRef BubbleEvent As Boolean) Handles oApplication.LayoutKeyEvent

    End Sub

    Private Sub oApplication_MenuEvent(ByRef pVal As SAPbouiCOM.MenuEvent, ByRef BubbleEvent As Boolean) Handles oApplication.MenuEvent
        Try
            MenuHandler(pVal, BubbleEvent)

        Catch ex As Exception
            oApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
        End Try

    End Sub
    Public Sub EventHandlerImport(ByVal FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim oForm As SAPbouiCOM.Form
        oForm = oApplication.Forms.Item(FormUID)

    End Sub
    Public Sub AddAlphaField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal Size As Integer, ByVal ValidValues As String, ByVal ValidDescriptions As String, ByVal SetValidValue As String)
        Try
            addField(TableName, ColumnName, ColDescription, SAPbobsCOM.BoFieldTypes.db_Alpha, Size, SAPbobsCOM.BoFldSubTypes.st_None, ValidValues, ValidDescriptions, SetValidValue)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub AddAlphaField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal Size As Integer)
        Try
            addField(TableName, ColumnName, ColDescription, SAPbobsCOM.BoFieldTypes.db_Alpha, Size, SAPbobsCOM.BoFldSubTypes.st_None, "", "", "")
        Catch ex As Exception

            MsgBox(ex.Message)
        End Try
    End Sub
    Public Sub addField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal FieldType As SAPbobsCOM.BoFieldTypes, ByVal Size As Integer, ByVal SubType As SAPbobsCOM.BoFldSubTypes, ByVal ValidValues As String, ByVal ValidDescriptions As String, ByVal SetValidValue As String)
        Dim intLoop, iret As Integer
        Dim strValue, strDesc As Array
        Dim objUserFieldMD As SAPbobsCOM.UserFieldsMD

        Try
            strValue = ValidValues.Split(Convert.ToChar(","))
            strDesc = ValidDescriptions.Split(Convert.ToChar(","))
            If (strValue.GetLength(0) <> strDesc.GetLength(0)) Then
                Throw New Exception("Invalid Valid Values")
            End If
            objUserFieldMD = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields)
            If (Not isColumnExist(TableName, ColumnName)) Then
                objUserFieldMD.TableName = TableName
                objUserFieldMD.Name = ColumnName
                objUserFieldMD.Description = ColDescription
                objUserFieldMD.Type = FieldType
                If (FieldType <> SAPbobsCOM.BoFieldTypes.db_Numeric) Then
                    objUserFieldMD.Size = Size
                Else
                    objUserFieldMD.EditSize = Size
                End If
                objUserFieldMD.SubType = SubType
                objUserFieldMD.DefaultValue = SetValidValue
                For intLoop = 0 To strValue.GetLength(0) - 1
                    objUserFieldMD.ValidValues.Value = strValue(intLoop)
                    objUserFieldMD.ValidValues.Description = strDesc(intLoop)
                    objUserFieldMD.ValidValues.Add()
                Next
                iret = objUserFieldMD.Add()

                If (iret <> 0) Then
                    If iret = -5002 Or iret = -2035 Then
                        'already exists so skip
                    Else
                        updateLastErrorDetails(-104)
                    End If
                End If
            End If
        Catch ex As Exception
            Dim ex1 As New Exception("addField Error: " & ex.Message & " " & TableName & " " & ColumnName)
            Throw ex1
        Finally
            System.Runtime.InteropServices.Marshal.ReleaseComObject(objUserFieldMD)
            GC.Collect()
        End Try
    End Sub
    Private Function isColumnExist(sTableName_in As String, sColumnName_in As String) As Boolean
        Dim objUserTable As SAPbobsCOM.UserTable
        Dim i As Integer, sName, s, sTableName, sColumnName As String, bFound As Boolean
        Try

            bFound = False

            If InStr(sTableName_in, "@") > 0 Then
                'a user table

                sTableName = sTableName_in.Replace("@", "")
                sColumnName = "U_" & sColumnName_in


                objUserTable = oCompany.UserTables.Item(sTableName)
                For i = 0 To objUserTable.UserFields.Fields.Count - 1
                    sName = objUserTable.UserFields.Fields.Item(i).Name
                    If UCase(sName.Trim) = UCase(sColumnName.Trim) Then
                        bFound = True
                        Return bFound
                    End If
                Next


            Else
                'a B1 Table
                'trap the error in the calling routine if it exists
                Return False
            End If


            Return bFound



        Catch ex As Exception

            s = "isColumnExist Error : " & ex.Message
            Dim ex1 As New Exception(s)
            Throw ex1

        Finally

            GC.Collect()
        End Try


    End Function
    Private Function isColumnExistOld(ByVal TableName As String, ByVal ColumnName As String) As Boolean
        Dim objRecordSet As SAPbobsCOM.Recordset
        objRecordSet = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        Try
            objRecordSet.DoQuery("SELECT COUNT(*) FROM CUFD WHERE TableID = '" & TableName & "' AND AliasID = '" & ColumnName & "'")
            Return (Convert.ToInt16(objRecordSet.Fields.Item(0).Value) <> 0)
        Catch ex As Exception
            Throw ex
        Finally
            System.Runtime.InteropServices.Marshal.ReleaseComObject(objRecordSet)
            GC.Collect()

        End Try
    End Function
    Private Sub updateLastErrorDetails(ByVal ErrorCode As Integer)
        Dim LastErrorDescription As String
        LastErrorDescription = oCompany.GetLastErrorCode() & ":" & oCompany.GetLastErrorDescription()
        MsgBox(LastErrorDescription)
    End Sub
    Public Function LoadForm(ByVal XMLFile As String, ByVal FormType As String) As SAPbouiCOM.Form
        Try
            XMLFile = Application.StartupPath & "\" & XMLFile
            Return LoadOneForm(XMLFile, FormType, FormType & "_" & oApplication.Forms.Count.ToString)

        Catch ex As Exception
            MsgBox(ex.Message)
        End Try
    End Function
    Private Function LoadOneForm(ByVal XMLFile As String, ByVal FormType As String, ByVal FormUID As String) As SAPbouiCOM.Form
        Dim oXML As System.Xml.XmlDocument, oForm As SAPbouiCOM.Form
        Dim objFormCreationParams As SAPbouiCOM.FormCreationParams
        Try
            oXML = New System.Xml.XmlDocument
            oXML.Load(XMLFile)
            objFormCreationParams = (oApplication.CreateObject(SAPbouiCOM.BoCreatableObjectType.cot_FormCreationParams))
            objFormCreationParams.XmlData = oXML.InnerXml
            objFormCreationParams.FormType = FormType
            objFormCreationParams.UniqueID = FormUID
            oForm = oApplication.Forms.AddEx(objFormCreationParams)
            Return oForm
        Catch ex As Exception
            MsgBox(ex.Message & " " & ex.StackTrace)
            Throw ex
        End Try
    End Function
    Public Function BOdate(ByVal sstr As String) As String
        Dim sDt As String

        If sstr.Trim = "" Then
            Return sstr
        Else
            sDt = sstr.Substring(0, 4) & "-" & sstr.Substring(4, 2) & "-" & sstr.Substring(6, 2)
            Return sDt

        End If

    End Function

    Private Sub OLD_CIS_WebService()



        'If bCISWebServ = True Then

        '    oDB_WebServ = New CISAddon.com.decisiondesign.cisb1uat_dbserv.Db_Webserv

        '    Try
        '        oDB_WebServ.Url = CISUrl

        '        iret = oDB_WebServ.Timeout
        '        Try
        '            WebResponse = oDB_WebServ.connectToDB(CISUserEncrypted, CISPwdEncrypted)
        '            If WebResponse.success = False Then

        '                oApplication.SetStatusBarMessage("CIS Web service not available. Check Configuration table for User, Password, url and key. 1 " & CISUrl & " " & WebResponse.message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
        '                Exit Sub
        '            End If

        '        Catch ex As Exception
        '            sStr = ex.Message
        '            oApplication.SetStatusBarMessage("CIS Web service not available. Check Configuration table for User, Password, url and key. 2 " & CISUrl & " " & sStr, SAPbouiCOM.BoMessageTime.bmt_Short, True)
        '            Exit Sub
        '        End Try

        '        sSQL = "update gen_Reference set Description = '" & sExtUrl & "' where Code = 'ExternalDataSourceReference'"
        '        nqresult = oDB_WebServ.executeNonQuery(CISUserEncrypted, CISPwdEncrypted, sSQL)
        '        If nqresult.success = True Then
        '            'do nothing
        '        Else
        '            oApplication.SetStatusBarMessage("CIS db Web service failure. Update of ExternalDataSourceReference. " & CISUrl & " " & sStr, SAPbouiCOM.BoMessageTime.bmt_Short, True)
        '            Exit Sub
        '        End If

        '    Catch ex As Exception
        '        sStr = ex.Message
        '        oApplication.SetStatusBarMessage("CIS db Web service not available. Check Configuration table for User, Password, url and key. 3 " & CISUrl & " " & sStr, SAPbouiCOM.BoMessageTime.bmt_Short, True)
        '        Exit Sub
        '    End Try


        '    If 1 = 2 Then


        '        sSQL = "select top 20 * from cfg_Configuration where ConfigId like 'JC1%' order by CreatedDate desc"
        '        sSQL = "select * from gen_Country"
        '        sSQL = "Select * from gen_Reference where Code like 'Ex%' --lDataSourceReference'"
        '        sSQL = "Select top 100 * from sys_Log order by LogID desc"
        '        sSQL = "Select t0.Name Name, t0.Description Description, isnull(t1.FieldValue,0) Price from agg_aggregate t0 left outer join agg_fieldValues t1 on t1.AggregateId = t0.AggregateId  and t1.FieldName = 'Price' where externaldata = 0 "

        '        sSQL = "select top 10 * from cfg_Configuration order by LastUpdate desc"
        '        sSQL = "Select * from usr_User"
        '        sSQL = "Select top 10 * from QuoteMaster order by quoteid desc"
        '        sSQL = "Select * from CustomerMaster"
        '        sSQL = "Select * from ShipTo"
        '        sSQL = "Select * from agg_aggregate where name like '0%'"
        '        sSQL = "Select code from gen_reference where tablename = 'EnableLogging'"
        '        sSQL = "select * from [QuoteProductModelField]"
        '        sSQL = "Select * from gen_ClientFields"
        '        sSQL = "Select * from QuoteProduct where quoteid = 100027"

        '        response = oDB_WebServ.getDataSet(CISUserEncrypted, CISPwdEncrypted, sSQL)
        '        ds = response.result

        '        sSQL = "update agg_aggregate set Active = 0"
        '        sSQL = "INSERT INTO [QuoteProductModelField] ([FieldListId],[FieldName],[DataIndex],[Width] ,[ShowTotal],[Sequence] ,[CreatedBy],[CreatedDate],[Editable],[DisplayInEditor],[DisplayInReport]) VALUES (1,'Item Cost','Item Cost',80,1,100,0,getdate(),0,1,0)"
        '        sSQL = "Delete from [QuoteProductModelField] where QPMFId = 0"
        '        NQResponse = oDB_WebServ.executeNonQuery(CISUserEncrypted, CISPwdEncrypted, sSQL)
        '        bOK = NQResponse.success
        '        '
        '    End If

        'End If

    End Sub
    Private Sub CreateVendorSmartPartTable()
        Dim sTname As String

        sTname = "JC1_VENDOR_ID_MAST"
        CreateTable(sTname, "Vendor Smart Part", bott_MasterData)
        sTname = "@" & sTname
        AddAlphaField(sTname, "VCODE", "Vendor Code", 50)
        AddAlphaField(sTname, "VName", "Vendor Name", 100)
        AddAlphaField(sTname, "SPT", "Vendor Smart Part Template", 200)
        AddAlphaField(sTname, "SMT", "Smart Part Template", 200)
        AddAlphaField(sTname, "MName", "Model Name", 200)

        sTname = "JC1_VENDOR_ID_ROW"
        CreateTable(sTname, "Vendor Smart Part Detail", bott_MasterDataLines)
        sTname = "@" & sTname
        AddAlphaField(sTname, "ItemCode", "ItemCode", 50)
        AddAlphaField(sTname, "SString", "Internal Segment String", 50)
        AddAlphaField(sTname, "VSS", "Vendor Segment String", 20)
        AddAlphaField(sTname, "Cat", "Category", 20)
        AddAlphaField(sTname, "Type", "Item or Segment", 10, "Item,Segment", "Item,Segment", "Item")
        addField(sTname, "Cost", "Cost", db_Float, 15, st_Price, "", "", "")


        RegisterObject("JC1_VENDOR_ID_MAST", "JC1_VENDOR_ID_MAST", "Vendor Smart Part", bott_MasterData, "JC1_VENDOR_ID_ROW", "U_VCODE,Vendor;U_VName,Name;U_SPT,Vendor Smart Part;U_MName,Model", SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO, SAPbobsCOM.BoYesNoEnum.tNO,
                           SAPbobsCOM.BoYesNoEnum.tYES, "Vendor Smart Part", "2048", "Vendor Smart Part", 19)


    End Sub
    Private Function Load_MFO_Form() As SAPbouiCOM.Form
        Dim oForm As SAPbouiCOM.Form, sSQL As String, oEditTextCol As SAPbouiCOM.EditTextColumn, oChk As SAPbouiCOM.CheckBox
        Dim oGrid As SAPbouiCOM.Grid, oDT As SAPbouiCOM.DataTable, oCombo1 As SAPbouiCOM.ComboBox, oItem As SAPbouiCOM.Item

        oForm = LoadForm("SQLViewerList.srf", "JC1_CIS_20")
        oForm.Title = "Create Mfg Orders"

        oForm.DataSources.UserDataSources.Add("combo1", SAPbouiCOM.BoDataType.dt_SHORT_TEXT, 254)
        oCombo1 = oForm.Items.Item("combo1").Specific
        oCombo1.DataBind.SetBound(True, "", "combo1")

        PopulateComboBox(oForm.UniqueID, "combo1", "SELECT t1.""IntrnalKey"", T1.""QName"" FROM OQCN T0 INNER JOIN OUQR T1 ON T1.""QCategory"" = T0.""CategoryId"" Where T0.""CatName"" = 'z_PF_MFO'", "", True)
        oDT = oForm.DataSources.DataTables.Add("tblDocuments")
        oGrid = oForm.Items.Item("mView").Specific
        oGrid.DataTable = oDT

        'oForm = RefreshMFOForm(oForm)

        Return oForm

    End Function
    Private Function RefreshMFOForm(oForm As SAPbouiCOM.Form) As SAPbouiCOM.Form

        Dim oGrid As SAPbouiCOM.Grid, i As Integer, oEditTextCol As SAPbouiCOM.EditTextColumn, oChk As SAPbouiCOM.CheckBox
        Dim sSQL As String, oDT As SAPbouiCOM.DataTable, oComboBox As SAPbouiCOM.ComboBox, sQname As String



        oComboBox = oForm.Items.Item("combo1").Specific
        Try
            sQname = oComboBox.Selected.Value
        Catch ex As Exception
            sQname = "Create Manufacturing Work Orders"
        End Try


        oGrid = oForm.Items.Item("mView").Specific
        oDT = oGrid.DataTable

        sSQL = GetUserQueryByName(sQname)

        oDT.ExecuteQuery(sSQL)

        For i = 0 To oGrid.Columns.Count - 1
            oGrid.Columns.Item(i).Editable = False
        Next

        oGrid.AutoResizeColumns()

        oGrid = oForm.Items.Item("mView").Specific

        oEditTextCol = oGrid.Columns.Item("Select")
        oEditTextCol.Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox
        oEditTextCol.Editable = True

        oEditTextCol = oGrid.Columns.Item("ID")
        oEditTextCol.Type = SAPbouiCOM.BoGridColumnType.gct_EditText
        oEditTextCol.LinkedObjectType = SAPbouiCOM.BoLinkedObject.lf_Order

        oEditTextCol = oGrid.Columns.Item("Customer")
        oEditTextCol.Type = SAPbouiCOM.BoGridColumnType.gct_EditText
        oEditTextCol.LinkedObjectType = SAPbouiCOM.BoLinkedObject.lf_BusinessPartner


        oChk = oForm.Items.Item("chkSelect").Specific
        oChk.Checked = True


        Return oForm


    End Function
    Private Function GetUserQueryByName(ByVal sQname As String) As String
        Dim oUQ As SAPbobsCOM.UserQueries, iRet As Integer, lQueryId As Long, sSQL, sQuery As String
        Dim rs As SAPbobsCOM.Recordset, sQCId As String

        oUQ = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserQueries)

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""QString"" FROM OUQR WHERE ""QName"" = '" + sQname + "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sQuery = rs.Fields.Item(0).Value
            Return sQuery
        Else

            oApplication.SetStatusBarMessage("Query not found: " & sQname, SAPbouiCOM.BoMessageTime.bmt_Short, True)


            'Dim ex As New Exception("Query not found: " & sQname)
            'Throw ex
        End If



    End Function

    Private Function GetUserQuery(ByVal sQname As String, Optional ByVal sQtype As String = "") As String
        Dim oUQ As SAPbobsCOM.UserQueries, iRet As Integer, lQueryId As Long, sSQL, sQuery As String
        Dim rs As SAPbobsCOM.Recordset, sQCId As String

        oUQ = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserQueries)

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "SELECT ""QString"" FROM OUQR WHERE ""QName"" = '" + sQname + "'  AND ""QCategory"" = " + iQCId.ToString
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sQuery = rs.Fields.Item(0).Value
            Return sQuery
        Else

            oApplication.SetStatusBarMessage("Query not found: " & sQname, SAPbouiCOM.BoMessageTime.bmt_Short, True)


            'Dim ex As New Exception("Query not found: " & sQname)
            'Throw ex
        End If



    End Function

    Public Function MFO_ItemEvent(oForm As SAPbouiCOM.Form, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim uds As SAPbouiCOM.UserDataSource, sDescription As String
        Dim oChk As SAPbouiCOM.CheckBox
        Dim oCombo As SAPbouiCOM.ComboBox

        If pVal.Before_Action = True Then


        Else 'pVal.Before_Action = False

            If pVal.EventType = SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED Then

                Select Case pVal.ItemUID

                    Case "btnProcess"
                        ProcessMFO(oForm)

                    Case "chkSelect"

                        oChk = oForm.Items.Item("chkSelect").Specific
                        uds = oForm.DataSources.UserDataSources.Item("Select")
                        SelectCol(oForm, uds.Value)

                End Select

            ElseIf pVal.EventType = SAPbouiCOM.BoEventTypes.et_COMBO_SELECT Then
                oCombo = oForm.Items.Item("combo1").Specific
                If Not IsNothing(oCombo.Selected) Then

                    sDescription = oCombo.Selected.Description
                    RefreshMFOForm(oForm)

                End If


            End If

        End If

    End Function
    Public Function Engineering_ItemEvent(oForm As SAPbouiCOM.Form, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim uds As SAPbouiCOM.UserDataSource
        Dim oChk As SAPbouiCOM.CheckBox, sXML As String

        If pVal.Before_Action = True Then


        Else 'pVal.Before_Action = False



            If pVal.EventType = SAPbouiCOM.BoEventTypes.et_FORM_LOAD Then
                sXML = oForm.GetAsXML


            End If

            If pVal.EventType = SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED Then

                Select Case pVal.ItemUID

                    Case ""
                        'Handle Event

                End Select

            End If

        End If

    End Function

    Private Sub SelectCol(ByVal oForm As SAPbouiCOM.Form, ByVal sYN As String)
        Dim i As Integer
        Dim oGrid As SAPbouiCOM.Grid, oDT As SAPbouiCOM.DataTable

        oForm.Freeze(True)

        oGrid = oForm.Items.Item("mView").Specific
        oDT = oGrid.DataTable

        For i = 0 To oDT.Rows.Count - 1
            oDT.SetValue("Select", i, sYN.Trim)

        Next


        oForm.Freeze(False)

    End Sub
    Private Sub ProcessMFO(oForm As SAPbouiCOM.Form)
        Dim iret As Integer
        Dim i As Integer, sYN As String, sMsg As String
        Dim oGrid As SAPbouiCOM.Grid, oDT As SAPbouiCOM.DataTable
        Dim sDocNum, sDocEntry As String, iNumRecs As Integer
        sDocNum = ""
        sDocEntry = ""
        Try

            iret = oApplication.MessageBox("Create Manufacturing Orders?", 1, "Continue", "Cancel")
            If iret = 2 Then
                Exit Sub
            End If


            oForm.Freeze(True)

            sMsg = "Processing MFOs"
            oApplication.SetStatusBarMessage(sMsg, SAPbouiCOM.BoMessageTime.bmt_Short, False)

            oGrid = oForm.Items.Item("mView").Specific
            oDT = oGrid.DataTable

            For i = 0 To oDT.Rows.Count - 1
                Try
                    sYN = oDT.GetValue("Select", i)
                    If sYN = "Y" Then
                        sDocNum = oDT.GetValue("Order", i)
                        sDocEntry = oDT.GetValue("ID", i)
                        MFO_ProcessOneOrder(CInt(sDocEntry), CInt(sDocNum), False)
                    End If
                Catch ex As Exception
                    sMsg = "MFO Error: Order: " & sDocNum & " Line Nbr: " & (i + 1).ToString & " " & ex.Message
                    oApplication.SetStatusBarMessage(sMsg, SAPbouiCOM.BoMessageTime.bmt_Short, True)
                    Dim ex1 As New Exception(sMsg)
                    Throw ex1
                End Try

            Next

            oForm = RefreshMFOForm(oForm)

            sMsg = "Processing MFOs Complete"
            oApplication.SetStatusBarMessage(sMsg, SAPbouiCOM.BoMessageTime.bmt_Short, False)

        Catch ex As Exception
            Dim ex1 As New Exception("ProcessMFO Error: " & ex.Message)
            Throw ex1

        Finally
            oForm.Freeze(False)

        End Try

    End Sub
    Private Function BOMForceSL(sCID As String, iLangCode As Integer, oMatrix As SAPbouiCOM.Matrix, iRow As Integer, ByRef sBOM As String, ByRef AnswerLineText As String, ByRef dPrice As Double, ByRef dQty As Double, ByRef jsNotInBOM As Jayrock.Json.JsonArray) As Boolean
        Dim jsData, jsParameters, jsResult, jsErrMsg, jsNotBOM As JsonObject, sParameters, sResult, sErrMsg As String
        Dim jsMsgArray As JsonArray, i As Integer
        Dim oCol As SAPbouiCOM.Column, oEdit As SAPbouiCOM.EditText, sJsNotInBOM As String

        jsData = New JsonObject
        jsData("cid") = sCID
        jsData("LangCode") = iLangCode.ToString
        jsData("BOM") = sBOM

        jsParameters = New JsonObject
        jsParameters("parameters") = jsData
        sParameters = jsParameters.ToString

        Dim sSuccess As String

        'Call the web service
        jsResult = Call_CIS_B1_WS("GETCONFIGUREDLINE", jsParameters.ToString, "ORDR", sResult)

        sBOM = ""
        'sSuccess = jsResult("success") - not implemented
        If Not IsNothing(jsResult("ItemCode")) Then
            sSuccess = "TRUE"
            sBOM = jsResult("ItemCode")
            dPrice = CDbl(jsResult("UnitPrice").ToString)
            dQty = CDbl(jsResult("Quantity").ToString)
            AnswerLineText = jsResult("AnswerText")
            sJsNotInBOM = jsResult("jsNotInBOM")
            Try
                jsNotInBOM = Jayrock.Json.Conversion.JsonConvert.Import(sJsNotInBOM)
            Catch ex As Exception
                sJsNotInBOM = ""
            End Try
        Else
            sSuccess = "FALSE"
        End If

        If UCase(sSuccess) = "TRUE" Then

            Return True

            'oApplication.SetStatusBarMessage("Success: " & sResult, SAPbouiCOM.BoMessageTime.bmt_Medium, False)
        Else
            jsMsgArray = jsResult("errMessages")
            If IsNothing(jsMsgArray) Then
                oApplication.SetStatusBarMessage("Error: " & sResult, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
            ElseIf jsMsgArray.Count > 0 Then
                For i = 0 To jsMsgArray.Count - 1
                    jsErrMsg = jsMsgArray(i)
                    sErrMsg = jsErrMsg(i.ToString)
                    oApplication.SetStatusBarMessage("Error: ", SAPbouiCOM.BoMessageTime.bmt_Medium, True)
                Next
                oApplication.SetStatusBarMessage("BOM Errors.", SAPbouiCOM.BoMessageTime.bmt_Medium, False)
            Else
                oApplication.SetStatusBarMessage("MFO Error: " & sResult, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
            End If

            Return False

        End If
    End Function
    Private Function MFO_ProcessOneOrder(iDocEntry As Integer, iDocNum As Integer, bMessages As Boolean)
        Dim jsData, jsParameters, jsResult, jsErrMsg As JsonObject, sParameters, sResult, sSuccess, sErrMsg As String
        Dim jsMsgArray As JsonArray, i As Integer

        jsData = New JsonObject
        'jsData("cid") = sCID
        jsData("docentry") = iDocEntry
        'jsData("lineid") = iRow

        jsParameters = New JsonObject
        jsParameters("parameters") = jsData
        sParameters = jsParameters.ToString

        'Call the web service
        jsResult = Call_CIS_B1_WS("PROVISIONORDER", jsParameters.ToString, "ORDR", sResult)

        sSuccess = jsResult("success")
        If UCase(sSuccess) = "TRUE" Then
            If bMessages Then
                oApplication.SetStatusBarMessage("Mfg Orders Created" & sResult, SAPbouiCOM.BoMessageTime.bmt_Medium, False)
            End If
        Else
            jsMsgArray = jsResult("errMessages")
            If IsNothing(jsMsgArray) Then
                oApplication.SetStatusBarMessage("MFO Error: " & sResult, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
            ElseIf jsMsgArray.Count > 0 Then
                For i = 0 To jsMsgArray.Count - 1
                    jsErrMsg = jsMsgArray(i)
                    sErrMsg = jsErrMsg(i.ToString)
                    oApplication.SetStatusBarMessage("Order: " & iDocNum.ToString & " MFO Error: " & sErrMsg, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
                Next
                If bMessages Then
                    oApplication.SetStatusBarMessage("Mfg Orders Completed with Errors. Order: " & iDocNum.ToString, SAPbouiCOM.BoMessageTime.bmt_Medium, False)
                End If
            Else
                oApplication.SetStatusBarMessage("MFO Error: " & sResult, SAPbouiCOM.BoMessageTime.bmt_Medium, True)
            End If


        End If

    End Function

    Private Sub RegisterObject(sCode As String, ByVal sTName As String, sName As String, ByVal TableType As SAPbobsCOM.BoUTBTableType, ByVal sChildTables As String, sFindCols As String, bDfltForm As SAPbobsCOM.BoYesNoEnum,
                                   EnableEnhanced As SAPbobsCOM.BoYesNoEnum, RebuildeEnhanced As SAPbobsCOM.BoYesNoEnum, MenuItem As SAPbobsCOM.BoYesNoEnum, MenuCaption As String, FatherMenuId As String, MenuUID As String, Position As Integer)
        Dim oNewUserObject As SAPbobsCOM.UserObjectsMD, iRetval As Integer, ierr As Integer, serr As String = ""
        Dim bFound As Boolean, aChildren(), aCols(), aCol() As String, sOneChild As String, i, j As Integer
        Dim bFirstChild As Boolean

        Try

            oNewUserObject = oCompany.GetBusinessObject(oUserObjectsMD)

            bFound = oNewUserObject.GetByKey(sCode)
            If Not bFound Then

                oNewUserObject.Code = sCode
                oNewUserObject.ObjectType = TableType
                oNewUserObject.TableName = sTName

            End If

            oNewUserObject.Name = sName
            oNewUserObject.CanDelete = SAPbobsCOM.BoYesNoEnum.tYES
            oNewUserObject.CanFind = SAPbobsCOM.BoYesNoEnum.tYES
            'oNewUserObject.CanLog = SAPbobsCOM.BoYesNoEnum.tYES
            'oNewUserObject.LogTableName = "A" + sTName
            oNewUserObject.ManageSeries = SAPbobsCOM.BoYesNoEnum.tYES

            'UI Form
            oNewUserObject.CanCreateDefaultForm = bDfltForm
            If bDfltForm = SAPbobsCOM.BoYesNoEnum.tYES Then
                oNewUserObject.EnableEnhancedForm = EnableEnhanced
                oNewUserObject.RebuildEnhancedForm = RebuildeEnhanced
                'oNewUserObject.MenuItem = MenuItem
                'oNewUserObject.MenuCaption = MenuCaption
                'oNewUserObject.FatherMenuID = FatherMenuId
                'oNewUserObject.MenuUID = MenuUID
                'oNewUserObject.Position = Position
            End If

            '
            If sTName = "JC1_VENDOR_ID_MAST" Then

                'oNewUserObject.FormColumns.FormColumnAlias = "Code"
                'oNewUserObject.FormColumns.FormColumnDescription = "Code"
                'oNewUserObject.FormColumns.Add()

                'oNewUserObject.FormColumns.FormColumnAlias = "U_VCODE"
                'oNewUserObject.FormColumns.FormColumnDescription = "Vendor Code"
                'oNewUserObject.FormColumns.Add()

                'oNewUserObject.FormColumns.FormColumnAlias = "U_MNO"
                'oNewUserObject.FormColumns.FormColumnDescription = "Model Number"
                'oNewUserObject.FormColumns.Add()

                'oNewUserObject.FormColumns.FormColumnAlias = "U_SPT"
                'oNewUserObject.FormColumns.FormColumnDescription = "Vendor Smart Part Template"
                ''oNewUserObject.FormColumns.Add()

            End If

            aCols = sFindCols.Split(";")
            If bFound = True Then 'Skip for now
                'If aCols(0).Trim <> "" Then
                '    If TableType = bott_MasterData Then
                '        j = 2
                '    Else
                '        j = 1
                '    End If

                '    For i = 0 To aCols.Length - 1
                '        aCol = aCols(i).Split(",")
                '        If oNewUserObject.FindColumns.Count < j + 1 Then
                '            oNewUserObject.FindColumns.Add()
                '        End If
                '        oNewUserObject.FindColumns.SetCurrentLine(j)
                '        oNewUserObject.FindColumns.ColumnAlias = aCol(0)
                '        oNewUserObject.FindColumns.ColumnDescription = aCol(1)
                '        j = j + 1
                '    Next
                'End If


            Else
                If TableType = bott_MasterData Then
                    oNewUserObject.FindColumns.ColumnAlias = "Code"
                    oNewUserObject.FindColumns.ColumnDescription = "Id"
                    'oNewUserObject.FindColumns.Add()
                    'oNewUserObject.FindColumns.ColumnAlias = "Name"
                    'oNewUserObject.FindColumns.ColumnDescription = "Description"
                Else
                    oNewUserObject.FindColumns.ColumnAlias = "DocNum"
                    oNewUserObject.FindColumns.ColumnDescription = "ID"
                End If

                If aCols(0).Trim <> "" Then
                    For i = 0 To aCols.Length - 1
                        aCol = aCols(i).Split(",")
                        oNewUserObject.FindColumns.Add()
                        oNewUserObject.FindColumns.ColumnAlias = aCol(0)
                        oNewUserObject.FindColumns.ColumnDescription = aCol(1)
                    Next
                End If


            End If

            aChildren = sChildTables.Split(",")
            i = 0
            If aChildren(0).Trim <> "" Then
                If bFound = True Then
                    For Each sOneChild In aChildren
                        If oNewUserObject.ChildTables.Count < i + 1 Then
                            oNewUserObject.ChildTables.Add()
                        End If
                        oNewUserObject.ChildTables.SetCurrentLine(i)

                        If oNewUserObject.ChildTables.TableName.Trim <> sOneChild.Trim Then

                            oNewUserObject.ChildTables.TableName = sOneChild
                        End If



                        i = i + 1
                    Next
                Else
                    bFirstChild = True
                    For Each sOneChild In aChildren
                        If bFirstChild = True Then
                            bFirstChild = False
                        Else
                            oNewUserObject.ChildTables.Add()
                        End If

                        oNewUserObject.ChildTables.TableName = sOneChild
                        'If sOneChild.Trim = "JC1_VENDOR_ID_ROW" Then

                        '    oNewUserObject.ChildTables.


                        'End If
                    Next

                End If
            End If


            If bFound = True Then
                iRetval = oNewUserObject.Update()
            Else
                iRetval = oNewUserObject.Add()
            End If


            If iRetval <> 0 Then
                oCompany.GetLastError(ierr, serr)
                Dim ex As New Exception(serr)
                Throw ex
            End If

        Catch ex As Exception
            Dim ex1 As New Exception("Error in RegisterObject: " & sTName & " " & ex.Message)
            Throw ex1

        Finally

            Try
                ReleaseMDObject(oNewUserObject)
            Catch
            End Try

        End Try

    End Sub
    Public Sub AddOneRow(oForm As SAPbouiCOM.Form, sMatrix As String, oDBDS As SAPbouiCOM.DBDataSource)
        Dim oMatrix As SAPbouiCOM.Matrix
        Dim sCode As String, i, j As Integer


        oMatrix = oForm.Items.Item(sMatrix).Specific
        oMatrix.FlushToDataSource()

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

    Public Sub DeleteRow(oForm As SAPbouiCOM.Form, sMatrix As String, oDBDS As SAPbouiCOM.DBDataSource)
        Dim oMatrix As SAPbouiCOM.Matrix, iRow As Integer

        oMatrix = oForm.Items.Item(sMatrix).Specific
        iRow = oMatrix.GetNextSelectedRow
        If iRow < 1 Then
            Exit Sub
        End If

        oMatrix.FlushToDataSource()

        oDBDS.RemoveRecord(iRow - 1)

        oMatrix.LoadFromDataSource()

        If oForm.Mode = SAPbouiCOM.BoFormMode.fm_OK_MODE Then
            oForm.Mode = SAPbouiCOM.BoFormMode.fm_UPDATE_MODE
        End If


    End Sub


    Public Sub ReleaseMDObject(ByRef myobject As Object)

        If Not IsNothing(myobject) Then
            Try
                System.Runtime.InteropServices.Marshal.ReleaseComObject(myobject)

            Catch ex As Exception

            End Try

        End If


        myobject = Nothing
        GC.Collect()


    End Sub

    Private Sub oApplication_ReportDataEvent(ByRef eventInfo As SAPbouiCOM.ReportDataInfo, ByRef BubbleEvent As Boolean) Handles oApplication.ReportDataEvent

    End Sub

    Protected Overrides Sub Finalize()
        MyBase.Finalize()
    End Sub

    Private Class OneConfig
        Public Code As String
        Public Name As String
        Public U_OnOff As String
        Public U_Value As String

        Public Sub New()

        End Sub
    End Class
    Private Class clsOneLine

        Public item As String
        Public quantity As String
        Public price As String

        Public Sub New()

        End Sub
    End Class

End Class
