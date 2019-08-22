Option Explicit On
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports System.Text
Imports System.IO
Imports System.ComponentModel
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Collections
Imports System.Web
Imports System.Web.Script.Serialization
Imports Jayrock
Imports Jayrock.Json
Imports Jayrock.Json.Conversion
Imports System.Diagnostics
Imports System.Data
Imports System.Net
Imports System.Security.Cryptography
Imports CISDLL
Imports CISDLL.B1ServiceLayer_1
Imports Newtonsoft
Imports Newtonsoft.Json
Imports Newtonsoft.Json.Linq
Imports Newtonsoft.Json.Formatting
Public Class clsPerform
    Private Const OP_GETCUSTOMERINFO As String = "GETCUSTOMERINFO"
    Private Const OP_VALIDATEADDRESS As String = "VALIDATEADDRESS"
    Private Const OP_GETMARKETINFO As String = "GETMARKETINFO"
    Private Const OP_GETITEMINFO As String = "GETITEMINFO"
    Private Const OP_ELEMENTSTATUS As String = "GETELEMENTSTATUS"
    Private Const OP_PLACEORDER As String = "PLACEORDER"
    Private Const OP_UPDATEORDER As String = "UPDATEORDER"
    Private Const OP_COMPLETEORDER As String = "COMPLETEORDER"
    Private Const OP_UPDATECUSTOMER As String = "UPDATECUSTOMER"
    Private Const OP_SHIPTOINFO As String = "SHIPTOINFO"
    'Private Const OP_SPECIALPRICING = "SPECIALPRICING"
    Private Const OP_B1Test As String = "TEST"
    Public bIntegration As Boolean
    Public bEventlogTrace As Boolean
    Public bDetail As Boolean
    Public sIntegration As String
    Public sUpdateShipTo As String
    Public sBomType As String
    Public bAddTextLine As Boolean
    Public sPlanningSystem As String
    Public sLinkBP As String
    Public sTaxExemptCode As String
    Public bBomTaxable As Boolean
    '
    Private oCompany As SAPbobsCOM.Company
    Private strCurrentServiceURL As String = String.Empty
    Private bServiceLayer As Boolean = False
    Private currentOdataService As clsCISDLL_SL.ServiceLayerService = clsCISDLL_SL.ServiceLayerService.GetInstance()
    Private currentConnectionInfo As clsCISDLL_SL.SboCred = New clsCISDLL_SL.SboCred()
    Private bConnected As Boolean = False
    Public oCIS_API As CIS_API.CIS_API4



    'as clsCISDLL_SL.SboCred()

    Private oPPSOne As clsPPSOne
    Private alState As ArrayList
    Private SAPUser As String
    Private sItemGroup, sBomWhse, ManageSerial, ManageBatch As String
    Private sPriceList, sCostList, sMsrpPriceList
    Private Shared logfile As TextWriterTraceListener
    Public bIncludeQuestion As Boolean
    Public sAnswerSeparator As String
    Public sCompanyCustomized As String
    Public sGenericItemGroup As String
    Public sAttachmentPath As String
    Public bBranchHandling As Boolean
    Public sDfltBrch As String
    Public sMngSerBt As String
    Public sCustomerConfirmation As String
    Public sVendorConfirmation As String
    Public bBOMSmtPt As Boolean
    Public sAltPrLst As String
    Public bAltPrLst As Boolean
    Public bVndSmtPt As Boolean
    Public bBomAnsDesc As Boolean
    Public CISKey As String
    Public CISUser As String
    Public CISPwd As String
    Public CIS_APIUrl As String
    Public sExtKey As String


    Private nbOrderPages As Double = -1
    Public Sub InitConstants(currentOdataService As clsCISDLL_SL.ServiceLayerService)
        'Retrieve the B1 Configurator Setup table.
        Dim listConfigItems, listBatchItems As ArrayList, Code As String, sYN, s, sValue As String, o As Object
        Dim Admininfo As Jayrock.Json.JsonObject
        Dim PathAdmin As Jayrock.Json.JsonObject

        Try

            sGenericItemGroup = ""
            sDfltBrch = ""

            Admininfo = currentOdataService.Get_PostJson("POST", "CompanyService_GetAdminInfo")
            sGenericItemGroup = ""
            sDfltBrch = ""

            sYN = Admininfo("EnableBranches")
            bBranchHandling = SetTrueFalse(sYN)
            sDfltBrch = Admininfo("DefaultBranch")
            If sDfltBrch Is Nothing Then
                sDfltBrch = ""
            End If

            PathAdmin = currentOdataService.Get_PostJson("POST", "CompanyService_GetPathAdmin")
            sAttachmentPath = PathAdmin("AttachmentsFolderPath")


            listConfigItems = currentOdataService.Get_JC1_CONFIG_Items()

            For Each cfg As SAPB1.JC1_CONFIG In listConfigItems


                SetConfigValue(cfg.Code, cfg.U_Value, cfg.U_OnOff)


            Next


            'PPSOne not supported for Service Layer
            'If bIntegration = True And sIntegration = "PPSOne" Then

            '    oPPSOne = New clsPPSOne(oCompany, sItemGroup, ManageSerial, ManageBatch, sBomWhse)
            '    'oPPSOne.PPSOneSetup() 'Handled in Addon
            'End If

            If UCase(sCompanyCustomized) = "ONRITE" Then
                If sGenericItemGroup.Trim = "" Then
                    Dim ex As New Exception("ONRITE - 'gnItmGrp' required in B1 Configurator Setup!")
                    Throw ex
                End If


            End If


            SetBatchManagement(sMngSerBt)

            CreateAlState(currentOdataService)


        Catch ex As Exception

            Dim ex1 As New Exception("Error in InitContstants: " & ex.Message & " " & ex.StackTrace)

            Throw ex1

        End Try



    End Sub
    Private Sub SetConfigValue(sCode As String, sValue As String, sYN As String)

        If sValue Is Nothing Then
            sValue = String.Empty
        End If
        If sYN Is Nothing Then
            sYN = "N"
        End If

        sValue = sValue.Trim
        sYN = sYN.Trim
        sCode = sCode.Trim

        Select Case sCode
            Case "ItmGrp"
                sItemGroup = sValue
            Case "BOMWhse"
                sBomWhse = sValue
            Case "BOMType"
                sBomType = sValue
            Case "TextLine"
                bAddTextLine = SetTrueFalse(sYN)
            Case "MngSerBt"
                sMngSerBt = sValue
            Case "LinkBP"
                sLinkBP = sValue
            Case "TaxExCde"
                sTaxExemptCode = sValue
            Case "Custom"
                sCompanyCustomized = sValue.ToString
            Case "BomPlan"
                sPlanningSystem = sValue
            Case "DfltBrch"
                If sValue.Trim <> "" Then
                    'only overwrite the company default if not blank.
                    sDfltBrch = sValue
                End If
            Case "BomTaxbl"
                bBomTaxable = SetTrueFalse(sYN)
            Case "InclQues"
                sAnswerSeparator = sValue
                bIncludeQuestion = SetTrueFalse(sYN)
                ClsB1CIS.SetQASeparator(sAnswerSeparator)
            Case "CISSynST"
                sUpdateShipTo = sYN
            Case "ProdIntg"
                sIntegration = sValue
                bIntegration = SetTrueFalse(sYN)
            Case "GnItmGrp"
                sGenericItemGroup = sValue
            Case "CCustPth"
                sCustomerConfirmation = sValue
            Case "BOMSmtPt"
                bBOMSmtPt = SetTrueFalse(sYN)
            Case "VndSmtPt"
                bVndSmtPt = SetTrueFalse(sYN)

            Case "BomAnDsc"
                bBomAnsDesc = SetTrueFalse(sYN)
            Case "CVendPth"
                sVendorConfirmation = sValue
            Case "AltPrLst"
                sAltPrLst = sValue
                bAltPrLst = SetTrueFalse(sYN)
            Case "CISAPIKey"
                CISKey = sValue
            Case "CISAPIUser"
                CISUser = sValue
            Case "CISAPIPwd"
                CISPwd = sValue
            Case "CISAPIUrl"
                CIS_APIUrl = sValue
                'sPriceList, sCostList, sMsrpPriceList
            Case "PriceLst"
                sPriceList = sValue
            Case "MsrpPriceList"
                sMsrpPriceList = sValue
            Case "CostList"
                sCostList = sValue
        End Select

    End Sub
    Private Function SetTrueFalse(sYN As String) As Boolean

        Dim bBool As Boolean

        If sYN = "Y" Or sYN = "tYES" Or sYN = "1" Then
            bBool = True
        Else
            bBool = False
        End If

        Return bBool

    End Function
    Public Sub InitConstants(oCompany_ As SAPbobsCOM.Company)
        Dim sCode, sYN, sValue, sSQL As String
        Dim oCompany_Service As SAPbobsCOM.CompanyService
        Dim rs As SAPbobsCOM.Recordset
        Dim oCompanyService As SAPbobsCOM.CompanyService
        Dim oPathAdmin As SAPbobsCOM.PathAdmin

        oCompany = oCompany_
        rs = oCompany_.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "Select ""Code"", ""U_Value"", ""U_OnOff"" from ""@JC1_CONFIG"""
        rs.DoQuery(sSQL)
        Do While Not rs.EoF

            sCode = rs.Fields.Item(0).Value
            sValue = rs.Fields.Item(1).Value
            sYN = rs.Fields.Item(2).Value

            SetConfigValue(sCode, sValue, sYN)

            rs.MoveNext()
        Loop

        'ClsB1CIS.GetOneConfigRec("ItmGrp", sYN, sItemGroup, oCompany)
        'ClsB1CIS.GetOneConfigRec("BOMWhse", sYN, sBomWhse, oCompany)
        'ClsB1CIS.GetOneConfigRec("BOMType", sYN, sBomType, oCompany)
        'ClsB1CIS.GetOneConfigRec("MngSerBt", sYN, sMngSerBt, oCompany)
        'ClsB1CIS.GetOneConfigRec("LinkBP", sYN, sLinkBP, oCompany)
        'ClsB1CIS.GetOneConfigRec("TaxExCde", sYN, sTaxExemptCode, oCompany)
        'ClsB1CIS.GetOneConfigRec("Custom", sYN, sCompanyCustomized, oCompany)
        'ClsB1CIS.GetOneConfigRec("BomPlan", sYN, sPlanningSystem, oCompany)
        'Try
        '    ClsB1CIS.GetOneConfigRec("GnItmGrp", sYN, sGenericItemGroup, oCompany)
        'Catch ex As Exception
        '    If sCompanyCustomized = "ONRITE" Then
        '        Dim ex1 As New Exception("GnItmGrp required in B1 Configurator Setup")
        '        Throw ex1
        '    Else
        '        'no problem if not ONRITE
        '    End If
        'End Try

        ''Branch Handling
        'sSQL = "SELECT top 1 ""BPLId"" from OBPL"
        'rs.DoQuery(sSQL)
        'If rs.RecordCount > 0 Then
        '    bBranchHandling = True
        '    ClsB1CIS.GetOneConfigRec("DfltBrch", sYN, sDfltBrch, oCompany)
        'Else
        '    sDfltBrch = ""
        '    bBranchHandling = False
        'End If


        'ClsB1CIS.GetOneConfigRec("BomTaxbl", sYN, sValue, oCompany)
        'If sYN = "Y" Then
        '    bBomTaxable = True
        'Else
        '    bBomTaxable = False
        'End If

        'ClsB1CIS.GetOneConfigRec("InclQues", sYN, sAnswerSeparator, oCompany)
        'If sYN = "Y" Then
        '    bIncludeQuestion = True
        'Else
        '    bIncludeQuestion = False
        'End If
        'ClsB1CIS.SetQASeparator(sAnswerSeparator)
        ''


        ''Set UpdateShipToFlag
        'ClsB1CIS.GetOneConfigRec("CISSynST", sUpdateShipTo, sValue, oCompany)


        'ClsB1CIS.GetOneConfigRec("ProdIntg", sYN, sIntegration, oCompany)
        'If sYN = "Y" Then
        '    bIntegration = True
        'Else
        '    bIntegration = False
        'End If

        'If bIntegration = True And sIntegration = "PPSOne" Then

        '    oPPSOne = New clsPPSOne(oCompany, sItemGroup, ManageSerial, ManageBatch, sBomWhse)
        '    'oPPSOne.PPSOneSetup() 'Handled in Addon
        'End If


        SetBatchManagement(sMngSerBt)


        CreateAlState()


        oCompanyService = oCompany.GetCompanyService
        oPathAdmin = oCompanyService.GetPathAdmin()
        sAttachmentPath = oPathAdmin.AttachmentsFolderPath
        Dim oAdmininfo As SAPbobsCOM.AdminInfo
        oAdmininfo = oCompanyService.GetAdminInfo()
        bBranchHandling = SetTrueFalse(oAdmininfo.EnableBranches)




    End Sub
    Private Sub SetBatchManagement(sMngSerBt As String)

        ManageSerial = "0" 'SAPbobsCOM.BoYesNoEnum.tNO
        ManageBatch = "0" ' SAPbobsCOM.BoYesNoEnum.tNO
        If UCase(sMngSerBt.Trim) = "NONE" Then
            'Do nothing - neither serial or batch
        ElseIf UCase(sMngSerBt.Trim) = "SERIAL" Or sMngSerBt.Trim = "" Then
            ManageSerial = "1" 'SAPbobsCOM.BoYesNoEnum.tYES
        ElseIf UCase(sMngSerBt.Trim) = "BATCH" Then
            ManageBatch = "1" 'SAPbobsCOM.BoYesNoEnum.tYES
        End If


    End Sub
    Private Sub CreateAlState(currentOdataService As clsCISDLL_SL.ServiceLayerService)
        Dim stateList, oneState As Jayrock.Json.JsonObject, arStateList As Jayrock.Json.JsonArray

        Try
            alState = New ArrayList

            stateList = currentOdataService.Get_PostJson("POST", "StatesService_GetStateList")
            arStateList = stateList("value")

            For Each oneState In arStateList
                alState.Add(oneState("Code"))
            Next

        Catch ex As Exception

            Throw ex

        End Try



    End Sub
    Private Sub CreateAlState()
        Dim sSQL As String, rs As SAPbobsCOM.Recordset

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        alState = New ArrayList
        sSQL = "Select ""Code"" from ocst"
        rs.DoQuery(sSQL)
        Do While Not rs.EoF
            alState.Add(rs.Fields.Item(0).Value)
            rs.MoveNext()
        Loop

    End Sub
    Public Function HandleUSGeoCoder(ByVal data As String) As String
        Dim USGURl, USGAuthKey, sUrl, sResponse As String
        Dim myRequest As WebRequest
        Dim myResponse As WebResponse
        Dim stream As Stream, sr As StreamReader

        Try

            USGURl = System.Configuration.ConfigurationManager.AppSettings("USGUrl")
            USGAuthKey = System.Configuration.ConfigurationManager.AppSettings("USGAuthKey")
            sUrl = USGURl & data & "&authkey=" & USGAuthKey

            myRequest = WebRequest.Create(sUrl)
            myResponse = myRequest.GetResponse

            stream = myResponse.GetResponseStream
            sr = New StreamReader(stream, Encoding.UTF8)
            sResponse = sr.ReadToEnd

            Return sResponse

        Catch ex As Exception
            Return ex.Message
        End Try


    End Function
    Public Function HandleOneCall(ByVal operation As String, ByVal data_in As String, ByVal source As String, ByRef oCompanyIn As SAPbobsCOM.Company) As String
        Dim w As New Jayrock.Json.JsonTextWriter, s As String, bOK As Boolean, sXML, sSkipCompany As String
        Dim obj As JsonObject = Nothing, objparameters As JsonObject = Nothing, xr As XmlReader, data As String
        Dim ExternalWebServiceKey As String, bConnected As Boolean
        Dim company, sapdbname, customdata, ar() As String
        Dim sMSG


        Try

            'data = HttpUtility.UrlDecode(data_in)

            'Trace.WriteLine(operation & "|" & data)



            Try
                obj = CType(Jayrock.Json.Conversion.JsonConvert.Import(data_in), JsonObject)
            Catch ex As Exception
                EmitErrorBlock(w, "Invalid JSON Data")
                Return w.ToString
            End Try

            If (IsNothing(obj)) Then
                EmitErrorBlock(w, "Invalid JSON Data")
                Return w.ToString
            End If





            If strCurrentServiceURL.Trim = "" Then




                oCompany = oCompanyIn

                If oCompany Is Nothing Then

                    Trace.WriteLine("Starting to Connect to B1 " & Now.ToString("yyyyMMdd-hh:mm:ss"))

                    Try
                        oCompany = New SAPbobsCOM.Company
                    Catch ex As Exception
                        Trace.WriteLine(ex.Message & Now.ToString("yyyyMMdd-hh:mm:ss") & " Company Not Instantiated")
                        Throw ex
                    End Try

                    Trace.WriteLine("Company instantiated " & Now.ToString("yyyyMMdd:hh-mm:ss"))


                    bOK = clsPerform.ConnectToB1(oCompany)

                    If bOK = True Then

                        InitConstants(oCompany)


                    Else 'bOK = False

                        Trace.WriteLine("Connection to B1 Failed! " & Now.ToString("yyyyMMdd:hh-mm:ss"))
                        Dim ex As New Exception("Connection to B1 Failed! ")
                        Throw ex

                    End If

                End If




                If oCompany.Connected = False Then

                    bOK = ConnectToB1(oCompany)
                    If bOK = False Then
                        EmitErrorBlock(w, "Business One Not Connected")
                        Return w.ToString
                    Else
                        oCompanyIn = oCompany
                    End If
                End If



            Else

                'Service Layer


                If operation = OP_B1Test Then
                    PerformOne(source, w, obj, operation)
                    Return w.ToString
                End If

                '1. Check for company mismatch
                ExternalWebServiceKey = System.Configuration.ConfigurationManager.AppSettings("ExternalWebServiceKey")
                objparameters = ExtractParameters(obj, sExtKey)
                Try
                    company = objparameters("company").ToString
                Catch ex As Exception
                    Try
                        customdata = objparameters("customdata").ToString
                        ar = customdata.Split(",")
                        company = ar(0)

                    Catch ex1 As Exception
                        Dim ex2 As New Exception("Company must be set up in Data Field in CIS System Options.")
                        Throw ex2
                    End Try
                End Try

                If company.Trim = "" Then
                    Dim ex As New Exception("CIS - Invalid company parameter - blank!")
                    Throw ex
                End If
                sapdbname = System.Configuration.ConfigurationManager.AppSettings("SAPDBName").Trim

                If UCase(sapdbname.Trim) <> UCase(company.Trim) Then
                    Dim ex As New Exception("CIS - Company Mismatch! " & sapdbname & " <> " & company)
                    Throw ex
                End If

                '2. Check that Service Layer is connected

                If 1 = 2 Then
                    currentOdataService.LogoutServer()
                End If


                bConnected = currentOdataService.TestConnection()


                If bConnected = False Then
                    '3. Try to connect if not.
                    Try
                        If LoginLogoutAction(True, sMSG) = False Then
                            Dim ex As New Exception(sMSG)
                            Throw ex
                        End If
                    Catch ex As Exception
                        Dim ex1 As New Exception("Service Layer Connection Failed! " & sMSG)
                        Throw ex1
                    End Try


                End If





            End If

            'Case statement to Perform B1 operations here

            Try
                PerformOne(source, w, obj, operation)
            Catch ex1 As Exception
                s = ex1.Message
                If s.Contains("HRESULT") Then
                    'B1 connection has failed.
                    'try to re-connect with B1 and try again
                    Try
                        'Try to disconnect company
                        oCompany.Disconnect()
                    Catch
                    End Try

                    bOK = ConnectToB1(oCompany)
                    If bOK Then
                        'TRY AGAIN NOW THAT B1 IS RE-CONNECTED
                        PerformOne(source, w, obj, operation)
                    Else
                        Throw ex1
                    End If
                ElseIf s.Contains("(-2038)") Then
                    Try
                        'Multi-user conflict so retry
                        PerformOne(source, w, obj, operation)
                    Catch ex As Exception
                        Dim ex2 As New Exception("Multi-user conflict - Please Retry Operation")
                        Throw ex2
                    End Try
                Else
                    Throw ex1
                End If

            End Try

            Trace.WriteLine(w.ToString & " " & Now.ToString("yyyy-MM-dd hh:mm:ss"))
            Return w.ToString


        Catch ex As Exception
            s = ex.Message
            If s.Contains("HRESULT") Then
                EmitErrorBlock(w, "Restart Windows Service: " & ex.Message)
            Else
                EmitErrorBlock(w, ex.Message)
            End If

            Return w.ToString
            'Trace.WriteLine(w.ToString)

        End Try

    End Function
    Private Sub PerformOne(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal obj As JsonObject, Operation As String)
        Dim sXML As String, bOK As Boolean

        If 1 = 2 Then
            Dim ex1 As New Exception("ERROR: Exception from HRESULT:")
            Throw ex1
        End If


        Select Case Operation
            Case OP_GETITEMINFO
                GetItemInfo(source, w, obj)
                'Case OP_SPECIALPRICING
                '    SpecialPricing(source, w, obj)

            Case OP_SHIPTOINFO
                GetShipToInfo(source, w, obj)
            Case OP_VALIDATEADDRESS
                ValidateAddress(source, w, obj)
            Case OP_ELEMENTSTATUS
                'GetElementStatus(source, w, obj)
            Case OP_GETMARKETINFO
                GetMarketInfo(source, w, obj)
            Case OP_GETCUSTOMERINFO
                bOK = CheckState("ca")
                GetCustomerInfo(source, w, obj)
            Case OP_PLACEORDER
                Trace.WriteLine("PLACEORDER")
                PlaceOrder(source, w, obj)
                Trace.Flush()

            Case "PLACEORDERTEST"
                Dim sr As New StreamReader("OrderInfo2.xml")
                sXML = sr.ReadToEnd
                PlaceOrder(source, w, obj, sXML)
            Case OP_UPDATEORDER
                UpdateOrder(source, w, obj)

            Case OP_UPDATECUSTOMER
                Trace.WriteLine(OP_UPDATECUSTOMER)
                UpdateCustomer(source, w, obj)

            Case "UPDATEORDERTEST"
                Dim sr As New StreamReader("OrderInfo2.xml")
                sXML = sr.ReadToEnd
                UpdateOrder(source, w, obj, sXML)
            Case OP_COMPLETEORDER
                'CompleteOrder(source, w, obj)
            Case "COMPLETEORDERTEST"
                Dim sr As New StreamReader("OrderInfo2.xml")
                sXML = sr.ReadToEnd
                'CompleteOrder(source, w, obj, sXML)
            Case "TEST"
                Trace.WriteLine("TEST")
                Test(Operation, w, obj, source)

            Case "TESTCISAPI"
                Trace.WriteLine("TESTCISAPI")
                TEST_CIS_API(Operation, w, obj, source)

            Case Else
                Dim ex As New Exception("Invalid Operation")
                Throw ex
        End Select
    End Sub
    Public Function Call_CIS_API()
        Dim VersionResponse As CISDLL.CIS_API.clsGetVersionResponse


        ClsB1CIS.oCIS_API = ClsB1CIS.Init_CIS_API(oCompany)

        VersionResponse = ClsB1CIS.oCIS_API.GetVersion()
        If VersionResponse.success = True Then
            Return True

        Else

            Return False
        End If



    End Function
    Private Sub UpdateCustomer(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject)
        Dim sCardCode As String

        Try

            ' data = {"cardcode":"1130641","prodmode":True}
            sCardCode = data("cardcode")

            ClsB1CIS.oCIS_API = ClsB1CIS.Init_CIS_API(oCompany)

            Trace.WriteLine("Call CIS" & Now.ToString("yyyyMMdd:hh-mm:ss"))
            CISDLL.ClsB1CIS.HandleOneBP(sCardCode, sUpdateShipTo, oCompany, False)
            Trace.WriteLine("Return CIS" & Now.ToString("yyyyMMdd:hh-mm:ss"))


return_success:
            w = New Jayrock.Json.JsonTextWriter
            w.WriteStartObject()
            w.WriteMember("success")
            w.WriteBoolean(True)
            w.WriteMember("results")
            w.WriteStartObject()
            w.WriteMember("cardcode")
            w.WriteString(sCardCode) ' Return the B1 Order Docnum
            'If UCase(sCompanyCustomized) = "ONRITE" Then 'update the carton id
            '    w.WriteMember("cartonid")
            '    w.WriteString(sCartonID) ' Return the B1 Order Docnum
            '    w.WriteMember("confirmationnumber")
            '    w.WriteString(sConfirmation) ' Return the B1 Order Docnum
            'End If
            w.WriteEndObject()
            w.WriteEndObject()

        Catch ex As Exception
            Try
                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
            Catch
            End Try
            Dim ex1 As New Exception("UpdateCustomer " & ex.Message & " url: " & ClsB1CIS.oCIS_API.Url)

            Throw ex1

        End Try

    End Sub
    'Private Sub CompleteOrder(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject, Optional ByVal sTestData As String = "")
    '    Dim oOrdr, oOINV, oCRME As SAPbobsCOM.Documents, bExists, bFirst As Boolean, sQuoteId As String, sDocentry As String
    '    Dim i, iRet, ierr As Integer, serr, sDocnum As String, oBP As SAPbobsCOM.BusinessPartners, sState As String, w1 As Jayrock.Json.JsonTextWriter
    '    Dim oDB_WebServ As CIS_DbServ.Db_Webserv, CISUserEncrypted As String, CISPwdEncrypted
    '    Dim sData, s, ReferenceNumber As String, ds As DataSet, bOK, dFound As Boolean
    '    Dim iQuoteID As Integer, dSalesPrice, dCMAmount As Double, sB1QuoteID As String
    '    Dim sYN As String, sValue As String, sSQL As String, rs As SAPbobsCOM.Recordset

    '    Dim sTechnician, sCISId, sUserID As String
    '    'This section only used by Delta

    '    ' data = {"quoteid":10008,"prodmode":True}

    '    Try

    '        iQuoteID = data("quoteid")
    '        sQuoteId = iQuoteID.ToString


    '        sTechnician = TechnicianLookup(sQuoteId, sDocnum, sDocentry, sUserID)

    '        'w1 = w
    '        'UpdateOrder(source, w1, data, "", True)

    '        'If sTestData = "" Then
    '        '    'ConnectCISWebServ(oDB_WebServ, CISUserEncrypted, CISPwdEncrypted)
    '        '    sData = GetOrderData(sQuoteId, oDB_WebServ, CISUserEncrypted, CISPwdEncrypted)
    '        '    ds = FromStringAsXML(sData)
    '        '    s = ds.GetXml
    '        'Else
    '        '    ds = FromStringAsXML(sTestData)
    '        '    s = ds.GetXml
    '        'End If

    '        'Try
    '        '    ReferenceNumber = GetFieldValue(dtHeaderExt, "SqlName", "FieldValue", "POReference")
    '        'Catch
    '        '    ReferenceNumber = ""
    '        'End Try

    '        ''If ReferenceNumber.Trim = "" Then
    '        '    Dim ex As New Exception("PO Number Required to Complete Quote " & sQuoteId)
    '        '    Throw ex
    '        'End If

    '        'Get the order
    '        oCompany.StartTransaction()
    '        oOrdr = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)


    '        bExists = DoesOrderExist(sQuoteId.ToString, sDocentry, sB1QuoteID)
    '        If bExists = False Then
    '            Dim ex As New Exception("Error - order not found for quote: " & sQuoteId)
    '            Throw ex
    '        End If

    '        bExists = oOrdr.GetByKey(sDocentry)
    '        If bExists = False Then
    '            Dim ex As New Exception("Error - order not found for quote: " & sQuoteId)
    '            Throw ex
    '        End If

    '        If oOrdr.DocumentStatus <> SAPbobsCOM.BoStatus.bost_Open Then
    '            Dim ex As New Exception("Order not open for quote: " & sQuoteId)
    '            Throw ex

    '        End If

    '        oOINV = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oInvoices)
    '        oOINV.CardCode = oOrdr.CardCode
    '        oOINV.DocDate = Now.ToString("yyyy-MM-dd")
    '        'oOINV.DocDueDate = Now.ToString("yyyy-MM-dd")

    '        bFirst = True
    '        For i = 0 To oOrdr.Lines.Count - 1
    '            If bFirst = True Then
    '                bFirst = False
    '            Else
    '                oOINV.Lines.Add()
    '            End If
    '            oOrdr.Lines.SetCurrentLine(i)
    '            oOINV.Lines.SetCurrentLine(i)
    '            oOINV.Lines.BaseEntry = oOrdr.DocEntry
    '            oOINV.Lines.BaseType = 17
    '            oOINV.Lines.BaseLine = oOrdr.Lines.LineNum
    '            oOINV.Lines.ItemCode = oOrdr.Lines.ItemCode
    '            oOINV.Lines.WarehouseCode = oOrdr.Lines.WarehouseCode
    '            oOINV.Lines.Quantity = oOrdr.Lines.RemainingOpenQuantity
    '            oOINV.Lines.TaxCode = oOrdr.Lines.TaxCode
    '            oOINV.Lines.UnitPrice = oOrdr.Lines.UnitPrice

    '        Next

    '        'add the invoice
    '        iRet = oOINV.Add
    '        If iRet <> 0 Then
    '            oCompany.GetLastError(ierr, serr)
    '            Dim ex As New Exception(serr)
    '            Throw ex
    '        Else

    '        End If


    '        oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)

    '        If (sQuoteId > 0) Then
    '            w = New Jayrock.Json.JsonTextWriter
    '            w.WriteStartObject()
    '            w.WriteMember("success")
    '            w.WriteBoolean(True)
    '            w.WriteMember("results")
    '            w.WriteStartObject()
    '            w.WriteMember("orderid")
    '            w.WriteString(sQuoteId.ToString) ' Just send the quote id back as the order number
    '            w.WriteEndObject()
    '            w.WriteEndObject()
    '        Else
    '            Dim ex1 As New Exception("Invalid Quote Id ")
    '            Throw ex1
    '        End If

    '    Catch ex As Exception
    '        Try
    '            oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
    '        Catch
    '        End Try
    '        Dim ex1 As New Exception("CompleteOrder: " & ex.Message)
    '        Throw ex1

    '    Finally
    '        Try
    '            System.Runtime.InteropServices.Marshal.ReleaseComObject(oOrdr)
    '            GC.Collect()
    '        Catch
    '        End Try

    '        Try
    '            System.Runtime.InteropServices.Marshal.ReleaseComObject(oOINV)
    '            GC.Collect()
    '        Catch
    '        End Try

    '    End Try


    'End Sub
    Private Function TechnicianLookup(sCISId As String, sDocnum As String, ByRef sDocentry As String, ByRef sUserID As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sTechnician, sCall, sCardCode, sOrderDate As String

        Try

            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            'look up the service call
            sSQL = "select t0.SrcvCallID , t1.DocEntry  from scl4 t0"
            sSQL &= " inner join ORDR t1 on t0.DocAbs = t1.DocEntry "
            sSQL &= " inner join OSCL t2 on t2.callID = t0.SrcvCallID "
            sSQL &= " where t0.Object  = 17 and t1.U_SCR_CIS_Id = '" & sCISId & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount < 1 Then
                Dim ex As New Exception("Service call not found  for quote: " & sCISId & " Order: " & sDocnum)
                Throw ex
            End If

            'If the technician is not filled in then return blank
            sCall = rs.Fields.Item(0).Value
            sDocentry = rs.Fields.Item(1).Value
            sSQL = "Select t1.empID, t1.UserID  from OCLG t0" '
            sSQL &= " 	inner join OHEM t1 on t1.userId = t0.AttendUser "
            sSQL &= " where parentType = 191 and CntctType <> 1 and parentId = " & sCall  '--and what? need to exlude any other activities.
            sSQL &= " and ISNULL(upper(substring(t0.details,1,6)),'') <> 'CANCEL' "
            'sSQL &= "  order by t0.ClgCode desc"
            rs.DoQuery(sSQL)
            If rs.RecordCount < 1 Then
                sTechnician = ""
                sUserID = ""
            Else
                sTechnician = rs.Fields.Item(0).Value
                sUserID = rs.Fields.Item(1).Value
            End If


            Return sTechnician


        Catch ex As Exception

            Dim ex1 As New Exception("TechnicianLookup failed for Order: " & sDocnum & " Quote: " & sCISId & " " & ex.Message)
            Throw ex1

        End Try

    End Function
    Private Sub UpdateOrder(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject, Optional ByVal sTestData As String = "", Optional ByVal bCompleteOrder As Boolean = False)
        '' data sample - TBD but below is suggestion
        ' data = {"quoteid":10008,"prodmode":True}
        Dim sQuoteID As String, bProdMode, bExists As Boolean, lQuoteId As Long
        'Dim oDB_WebServ As CIS_DbServ.Db_Webserv, CISUserEncrypted As String, CISPwdEncrypted
        Dim sData As String, ds As DataSet, bOK, dFound As Boolean
        Dim dQuoteid As Double
        Dim sOrderId, sDocnum As String
        Dim dtHeader, dtHeaderExt, dtLines, dtLinesExt, dtCustomer, dtShipTo, dtCustCC As DataTable, oRows(), oRow, oRow2 As DataRow
        Dim sCISCustomerID, sJobOriginator, sPriceLevel, sJobClass, sJobSubclass, sJobType, sStore, sMarket, sServiceCall, sEquipmentCard As String
        Dim EnUS As System.Globalization.CultureInfo, sDate As String, OrderDate As Date
        Dim sCustName As String, sAddr1 As String, sCity As String, sState As String, sZip As String, sCountry As String, sDiscountPct, sCustNumber As String
        Dim sShipName As String, sShipCompany As String, sShipAddr1 As String, sShipCity As String, sShipState As String, sShipZip As String, sShipJurisdiction As String
        Dim oOrdr As SAPbobsCOM.Documents, iret, ierr As Integer, serr, s As String, sItemCode As String, dQty As Double, dDeltaCut, dCommission, dPrice As Double
        Dim xsw As System.Xml.XmlWriter, sr As StreamWriter, i As Integer, sPriceList, sQuoteProductID As String, sTestQuoteID, sDocentry As String
        Dim oCEC As SAPbobsCOM.CustomerEquipmentCards, sItemCodeCEC, sFirstItemCodeCEC, sStoreCode As String
        Dim oSVC As SAPbobsCOM.ServiceCalls, bPermit As Boolean, sArray() As String
        Dim sPhone, sFax, sContact As String, dtTable As DataTable
        Dim sSQL, sProdQuoteID, sStoreNbr As String, bExternal As Boolean
        Dim sVendor As String, sLastVendor, sTaxable, sPO, sIsDeleted, sRowJobType As String, bLineFound As Boolean
        Dim oOPOR As SAPbobsCOM.Documents, oACT As SAPbobsCOM.Contacts
        Dim sVendorContact, sWhsCode, sPermitDescr As String, dSalesPrice, dTaxRate, dSalesTax, dUnitPrice As Double
        Dim bFirstLine As Boolean, sEMail As String
        Dim dTotSalePrice, dCost As Double
        Dim sCardno, sExpMonth, sExpYear As String, bDetailTrace As Boolean
        Dim ReferenceNumber, sPrevReferenceNumber, sInstallationNotes, sOrderNotes As String
        Dim ar(), sTaxCodeSeg, sPermitRef As String, bDetail As Boolean
        Dim sItemLine, sItemList, sCRNL, sTAb, sItemDesc, sEquipCard As String, sStatus As String
        Dim sCCName, sPaymentType, sCC_CVV, sQuoteNum, sStoreState As String
        Dim oQuoteHeader As CIS_API.clsQuote
        Dim oQuotePackage As CIS_API.clsQuotePackage
        Dim oQuoteProductList As CIS_API.clsProductList
        Dim oCIS_API As CIS_API.CIS_API4
        Dim oQuoteResponse As CIS_API.clsGetQuoteResponse
        Dim oProducListItem As CIS_API.clsProductListItem
        Dim oProducListConfig As CIS_API.clsProductListConfig
        Dim oProductListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListPart As CIS_API.clsProductListPart
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim bAutoExpandItems As Boolean, sBOM As String
        Dim dTotprice As Double, sAnswerText As String
        Dim QuoteProductIds(), sQuoteProductIds As String
        Dim QIndex As Integer
        Dim oOCRD As SAPbobsCOM.BusinessPartners
        Dim sFactory As String, sB1QuoteID As String
        Dim bQuoteChanged As Boolean
        Dim sCartonID, sQuoteCartonId, sConfigItemCode As String
        Dim dConfigTotalQty, dConfigTotalQtyOld As Double
        Dim dDiscountPct As Double, oOrder As SAPB1.Document, oOrderJS As Jayrock.Json.JsonObject, bp As SAPB1.BusinessPartner
        'QIndex = Array.IndexOf(QuoteProductIds, "gg")


        sCRNL = Chr(13) & Chr(10)
        sTAb = Chr(9)

        bDetail = False
        EnUS = System.Globalization.CultureInfo.CreateSpecificCulture("en-US")

        Try

            oCompany.StartTransaction()
            oOrdr = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)

            lQuoteId = data("quoteid")
            If (lQuoteId > 0) Then

                If bDetail Then Trace.WriteLine("Updating 1" & sQuoteID)

                sQuoteID = lQuoteId.ToString
                bProdMode = data("prodmode")

                'Get the order
                bExists = DoesOrderExist(sQuoteID, sDocentry, oOrderJS, oOrdr)
                If bExists = False Then
                    Dim ex As New Exception("Error - order not found for quote: " & sQuoteID)
                    Throw ex
                End If

                If bDetail Then Trace.WriteLine("Updating 1a" & sDocentry)

                bExists = oOrdr.GetByKey(sDocentry)
                If bExists = False Then
                    Dim ex As New Exception("Error - order not found for quote: " & sQuoteID)
                    Throw ex
                End If


                If oOrdr.DocumentStatus <> SAPbobsCOM.BoStatus.bost_Open Then
                    Dim ex As New Exception("Error - No change allowed to closed order! Quote: " & sQuoteID)
                    Throw ex
                End If

                sPrevReferenceNumber = oOrdr.NumAtCard.Trim

                If bDetail Then Trace.WriteLine("Updating 1b" & sDocentry)

                'First Get the Quote data by calling CIS API Web service here. 
                ClsB1CIS.GetCIS_Quote(oCompany, sQuoteID, oQuoteResponse, oQuotePackage, oQuoteHeader, oQuoteProductList)

                ValidateCISCustomer(oQuoteHeader, oOCRD, oCIS_API, bp)

                bQuoteChanged = False

                'Order Header  
                sStatus = oQuoteHeader.Status



                OrdrCommonFields(oQuoteHeader, oOrdr, oOCRD, bQuoteChanged, False, dDiscountPct)
                If bDetail Then Trace.WriteLine("Updating 2" & sQuoteID)

                bFirstLine = False

                If bDetail Then Trace.WriteLine("Updating 3" & sQuoteID)

                'GoTo Update_Order

                ' oOrdr.Lines.SetCurrentLine(0)


                sQuoteProductIds = ""





                'Process the lines
                dConfigTotalQtyOld = 0
                For i = 0 To oOrdr.Lines.Count - 1
                    oOrdr.Lines.SetCurrentLine(i)
                    dConfigTotalQtyOld = dConfigTotalQtyOld + oOrdr.Lines.Quantity
                Next


                'Instead of deleting
                '1. Delete Lines that no longer exist in CIS
                '2. update all lines that exists on both sides.
                '3. Insert lines that exist only in CIS


                'Do While oOrdr.Lines.Count > 1
                '    oOrdr.Lines.SetCurrentLine(oOrdr.Lines.Count - 1)
                '    oOrdr.Lines.Delete()
                'Loop
                'oOrdr.Lines.SetCurrentLine(0)
                'oOrdr.Lines.Delete()

                '

                ProcessOrderLinesSL(oQuoteProductList, oOrdr, sConfigItemCode, dConfigTotalQty, "", "", 0, False, dDiscountPct, oQuoteHeader, Nothing)



                If UCase(sCompanyCustomized) = "ONRITE" Then 'update the carton id
                    'HandleOnRiteCarton(oOrdr, sConfigItemCode, dConfigTotalQty, sFactory, sCartonID, sSalesItem)

                    UpdateOnriteLines(oOrdr)

                End If

                'update the order
                If bDetail Then Trace.WriteLine("Updating 5 " & sQuoteID)


                If sStatus.Trim = "999" Or sStatus.Trim = "8" Or sStatus.Trim = "9" Then
                    'CancelServiceCall(sQuoteID)
                    iret = oOrdr.Cancel()
                    If iret <> 0 Then
                        oCompany.GetLastError(ierr, serr)
                        Dim ex As New Exception(serr)
                        Throw ex
                    End If

                Else
                    If bDetail Then Trace.WriteLine("Updating 6 " & sQuoteID)

                    iret = oOrdr.Update
                    If iret <> 0 Then
                        oCompany.GetLastError(ierr, serr)
                        Dim ex As New Exception(serr)
                        Throw ex
                    End If

                    If UCase(sCompanyCustomized) = "ONRITE" Then
                        UpdateCarton(sCartonID)
                    End If


                End If

                If bDetail Then Trace.WriteLine("Updating 7 " & sQuoteID)

                'success:

                If 1 = 1 Then
                    oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)
                Else
                    oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
                End If

                w = New Jayrock.Json.JsonTextWriter
                w.WriteStartObject()
                w.WriteMember("success")
                w.WriteBoolean(True)
                w.WriteMember("results")
                w.WriteStartObject()
                w.WriteMember("orderid")
                w.WriteString(lQuoteId.ToString) ' Just send the quote id back as the order number
                w.WriteEndObject()
                w.WriteEndObject()
            Else
                Dim ex1 As New Exception("Invalid Quote Id")
                Throw ex1
            End If

        Catch ex As Exception

            Try
                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
            Catch
            End Try
            Dim ex1 As New Exception("UpdateOrder " & ex.Message)
            Throw ex1
        Finally
            Try
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oOrdr)
                GC.Collect()
            Catch
            End Try
            Try
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oOPOR)
                GC.Collect()
            Catch
            End Try
            Try
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oCEC)
                GC.Collect()
            Catch
            End Try
            Try
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oSVC)
                GC.Collect()
            Catch
            End Try


        End Try

    End Sub
    Private Function GetTechnicianWhs(sDfltWhsCode As String, sUserId As String)
        Dim rs As SAPbobsCOM.Recordset, sSQL As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        If sUserId.Trim = "" Then
            Return sDfltWhsCode
        End If

        sSQL = "Select WhsCode from owhs where U_COR_CLOUD_OWNER = '" & sUserId & "'"
        rs.DoQuery(sSQL)

        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(0).Value
        Else

            Return sDfltWhsCode
        End If


    End Function
    Private Sub CancelServiceCall(squoteid As String)
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sCancelledStatus As String
        Dim oSVC As SAPbobsCOM.ServiceCalls, iret, ierr As Integer, serr As String
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "select StatusId from oscs where name = 'Cancelled'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sCancelledStatus = rs.Fields.Item(0).Value
        Else
            Dim ex As New Exception("Service Call - Cancelled status must be set up!")
            Throw ex
        End If

        sSQL = "select * from oscl where U_SCR_CIS_Quotenbr = '" & squoteid & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            oSVC = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oServiceCalls)
            oSVC.Browser.Recordset = rs
            oSVC.Status = sCancelledStatus
            oSVC.Update()
            iret = oSVC.Update
            If iret <> 0 Then
                oCompany.GetLastError(ierr, serr)
                Dim ex As New Exception(serr)
                Throw ex
            End If
        End If

    End Sub
    Private Function SetCurrentLineSL(ByVal oOrderSL As Jayrock.Json.JsonObject, ByVal sCIS_id As String, ByRef oThisLine As Jayrock.Json.JsonObject) As Boolean
        Dim i As Integer, bFound As Boolean, s As String
        Dim DocumentLines As Jayrock.Json.JsonArray

        If IsNothing(DocumentLines) Then
            Return False
        End If

        For Each oThisLine In DocumentLines

            If sCIS_id.Trim = oThisLine("U_JC1_CIS_Id").Trim Then
                Return True
            End If

        Next

        oThisLine = New Jayrock.Json.JsonObject
        Return False

    End Function
    Private Function SetCurrentLine(ByVal oLines As SAPbobsCOM.Document_Lines, ByVal sCIS_id As String) As Boolean
        Dim i As Integer, bFound As Boolean, s As String

        For i = 0 To oLines.Count - 1
            oLines.SetCurrentLine(i)
            s = oLines.UserFields.Fields.Item("U_JC1_CIS_Id").Value
            If s = sCIS_id Then
                Return True
            End If

        Next

        Return False


    End Function
    Public Sub TEST_CIS_API(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject, Optional ByVal sTestData As String = "")
        Dim bexists, bOK As Boolean, sDocentry, sDatabase As String


        Dim sYN, CISKey, CISPwd, CIS_APIUrl, CISUser, sMSG As String

        bOK = Call_CIS_API()


        If bOK = False Then

            ClsB1CIS.GetOneConfigRec("CISAPIKey", sYN, CISKey, oCompany)
            ClsB1CIS.GetOneConfigRec("CISAPIUser", sYN, CISUser, oCompany)
            ClsB1CIS.GetOneConfigRec("CISAPIPwd", sYN, CISPwd, oCompany)
            ClsB1CIS.GetOneConfigRec("CISAPIUrl", sYN, CIS_APIUrl, oCompany)

            sMSG = "Error in TEST_CIS_API " & CISKey & " " & CISUser & " " & CISPwd & " " & CIS_APIUrl


            Trace.WriteLine(sMSG)

        End If



    End Sub

    Private Sub Test(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject, Optional ByVal sTestData As String = "")
        Dim bexists, bOK As Boolean, sDocentry, sDatabase As String, sB1QuoteID As String

        sDatabase = data("company")

        bOK = True

        Try
            'bexists = DoesOrderExist("999999", sDocentry, sB1QuoteID)
        Catch ex As Exception
            bOK = False
        End Try


        w = New Jayrock.Json.JsonTextWriter
        w.WriteStartObject()
        w.WriteMember("success")
        w.WriteBoolean(bOK)
        w.WriteMember("results")
        w.WriteStartObject()
        w.WriteMember("database")
        w.WriteString(sDatabase) '
        w.WriteEndObject()
        w.WriteEndObject()

    End Sub
    Private Function GetQuoteAttachments(oQuotePackage As CIS_API.clsQuotePackage, oCompany As SAPbobsCOM.Company) As String
        Dim oQuoteHeader As CIS_API.clsQuote
        Dim oQuoteProductList As CIS_API.clsProductList
        Dim oQuoteResponse As CIS_API.clsGetQuoteResponse
        Dim oAttachment As CIS_API.clsAttachmentRecord
        Dim oAttachmentResponse As CIS_API.clsGetQuoteAttachmentResponse
        Dim arBytes As Byte(), sr As StreamWriter
        Dim br As BinaryWriter
        Dim sNewPath As String, oJson As Jayrock.Json.JsonObject
        Dim sFileName, sFileExtension As String, sb As StringBuilder, al As ArrayList
        Dim oAttach2 As SAPbobsCOM.Attachments2, oAttach2Lines As SAPbobsCOM.Attachments2_Lines
        Dim iRet, iErr As Integer, sErr As String, sAbs, sQuoteID As String, bFirst As Boolean


        Try


            bFirst = True
            sAbs = String.Empty
            sQuoteID = oQuotePackage.quote.QuoteId.ToString

            For Each oAttachment In oQuotePackage.attachments


                'Do we want this one?

                If UCase(oAttachment.FileExtension) = "PDF" And oAttachment.SubType = "PO" Then



                    'Download it 
                    oAttachmentResponse = oCIS_API.GetQuoteAttachment(sQuoteID, oAttachment.AttachmentId, Nothing)


                    arBytes = Convert.FromBase64String(oAttachmentResponse.Attachment)




                    If bServiceLayer Then


                        'sb = New StringBuilder
                        'sb.AppendLine("--boundary=WebBoundary1")
                        'sb.AppendLine("Content-Disposition: form-data; name=""files""; filename=""line2.jpg""")
                        'sb.AppendLine("Content-Type: image/jpeg")
                        'sb.AppendLine()
                        'sb.AppendLine(oAttachmentResponse.Attachment)
                        'sb.AppendLine()
                        'sb.AppendLine("--boundary=WebBoundary1")

                        ''Create the attachment
                        'oJson = currentOdataService.Get_PostJson("POST", "Attachments2", sb.ToString, "multipart/form-data;boundary=WebBoundary1")
                        ''Add to the order



                    Else

                        If bFirst Then
                            oAttach2 = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oAttachments2)
                            bFirst = False
                        Else
                            oAttach2.Lines.Add()
                        End If

                        sAttachmentPath = "C:\CIS\"

                        sFileName = "JC1" & sQuoteID & "_" & oAttachmentResponse.attachmentId.ToString
                        sFileExtension = oAttachmentResponse.FileExtension

                        sNewPath = sAttachmentPath & sFileName & "." & sFileExtension


                        ClsB1CIS.WriteByteArrayToFile(arBytes, sNewPath)


                        oAttach2Lines = oAttach2.Lines
                        oAttach2Lines.FileName = sFileName
                        oAttach2Lines.FileExtension = sFileExtension
                        oAttach2Lines.Override = SAPbobsCOM.BoYesNoEnum.tYES
                        oAttach2Lines.SourcePath = sAttachmentPath
                    End If


                End If

            Next

            If bFirst = False Then
                iRet = oAttach2.Add
                If iRet <> 0 Then
                    oCompany.GetLastError(iErr, sErr)
                    Dim ex As New Exception(sErr)
                    Throw ex
                End If

                oCompany.GetNewObjectCode(sAbs)


            End If

            Return sAbs





        Catch ex As Exception

            Trace.WriteLine("GetQuoteAttachments " & ex.Message & " " & ex.StackTrace)
            Dim ex1 As New Exception("GetQuoteAttachments " & ex.Message & " " & ex.StackTrace)
            Throw ex1

        End Try


    End Function
    Private Sub PlaceOrder(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject, Optional ByVal sTestData As String = "")
        ' data = {"quoteid":3,"prodmode":True}
        Dim sData As String, ds As DataSet, bOK, dFound As Boolean
        Dim iQuoteId As Integer, sQuoteID As String, dQuoteid As Double
        Dim sOrderId, sDocnum As String
        Dim dtHeader, dtHeaderExt, dtLines, dtLinesExt, dtCustomer, dtShipTo, dtCustCC, dtUser As DataTable, oRows(), oRow, oRow2 As DataRow
        Dim sJobOriginator, sPriceLevel, sJobClass, sJobSubclass, sJobType, sStore, sMarket, sServiceCall, sEquipmentCard As String
        Dim EnUS As System.Globalization.CultureInfo, sDate As String, OrderDate As Date
        Dim sAddr1 As String, sCity As String, sState As String, sZip As String, sCountry As String, sDiscountPct, sCustNumber As String
        Dim sShipName As String, sShipCompany As String, sShipAddr1 As String, sShipCity As String, sShipState As String, sShipZip As String, sShipJurisdiction As String
        Dim oOrdr As SAPbobsCOM.Documents, iret, ierr As Integer, serr, s, s2 As String, sItemCode As String, dQty As Double, dDeltaCut, dCommission, dPrice, dPermitCost, dPermitPrice As Double
        Dim xsw As System.Xml.XmlWriter, sr As StreamWriter, i, j As Integer, sPriceList, sQuoteProductID As String, bExists As Boolean, sTestQuoteID As String
        Dim oCEC As SAPbobsCOM.CustomerEquipmentCards, sItemCodeCEC, sFirstItemCodeCEC, sStoreCode As String, bProdMode As Boolean
        Dim oSVC As SAPbobsCOM.ServiceCalls, bPermit As Boolean, sArray() As String
        Dim sPhone, sFax, sContact As String, dtTable As DataTable
        Dim sSQL, sProdQuoteID, sStoreNbr As String, bExternal As Boolean
        'Dim oDB_WebServ As CIS_DbServ.Db_Webserv
        Dim CISUserEncrypted As String, CISPwdEncrypted As String
        Dim sVendor As String, sLastVendor, sTaxable, sPO, sDocentry As String, sRowJobType As String
        Dim oOPOR As SAPbobsCOM.Documents, oACT As SAPbobsCOM.Contacts
        Dim sVendorContact, sWhsCode As String, dSalesPrice, dTaxRate, dSalesTax, dUnitPrice As Double, bFirstLine As Boolean
        Dim sPermitDescr As String, sCRNL, sTAb, sItemlist, sItemline, sItemDesc As String
        Dim dTotSalePrice As Double, sPermitVendor, sPermitVendorContact As String, sEmail As String
        Dim sCardno, sExpMonth, sExpYear As String, sUserCode, sEmpId As String
        Dim sActivity, sEquipCard, sQuoteNum As String
        Dim sReferenceNumber, sInstallationNotes, sOrderNotes As String
        Dim sTaxCodeSeg, ar(), sPermitRef, sPermitTaxCode As String
        Dim alCEC As New ArrayList
        Dim sPaymentType, sCCName, sCC_CVV As String
        Dim sIsDeleted As String
        Dim arCEC(), InternalSerialNum, sStoreState As String
        Dim oQuoteHeader As CIS_API.clsQuote
        Dim oQuotePackage As CIS_API.clsQuotePackage
        Dim oQuoteProductList As CIS_API.clsProductList
        Dim oQuoteResponse As CIS_API.clsGetQuoteResponse
        Dim oProducListItem As CIS_API.clsProductListItem
        Dim oProducListConfig As CIS_API.clsProductListConfig
        Dim oProductListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListPart As CIS_API.clsProductListPart
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim dTotprice, dCost As Double, sAnswerText, sBOM, sFactory, sAbs As String
        Dim oOCRD As SAPbobsCOM.BusinessPartners, iContactCode As Integer
        Dim bQuoteChanged As Boolean, sXML, sSalesItem As String ', sB1QuoteID
        Dim sCartonID, sConfirmation, sConfirmationLine, sConfigParent, sConfigItemCode, osComments As String, dConfigTotalPrice, dConfigLineTotal, dConfigTotalQty As Double
        Dim arBytes() As Byte, bFound As Boolean, o As Object
        Dim dDiscountPct As Double, iBPLId As Integer, oOrderJS As Jayrock.Json.JsonObject
        Dim tMsg As String = " t0", bp As SAPB1.BusinessPartner



        sCRNL = Chr(13) & Chr(10)
        sTAb = Chr(9)
        sCartonID = ""

        Try



            If bServiceLayer = True And bVndSmtPt = True Then

                Dim ex As New Exception("Vendor Smartpart not supported for HANA Service Layer")
                Throw ex

            End If


            sQuoteID = data("quoteid")
            bProdMode = data("prodmode")
            oCIS_API = ClsB1CIS.Init_CIS_API_SL(Me)

            'First Get the Quote data by calling CIS API Web service here. 
            ClsB1CIS.GetCIS_Quote_SL(Me, sQuoteID, oQuoteResponse, oQuotePackage, oQuoteHeader, oQuoteProductList)


            sQuoteNum = oQuoteHeader.QuoteNumberBase

            If bProdMode Then
                bExists = DoesOrderExist(sQuoteNum, sDocentry, oOrderJS, oOrdr) 'sQuoteID
            Else
                bExists = False
            End If

            If bExists Then
                'If this order already exists as an order then just update and return success to CIS 


                'This will set status in CIS appropriately to "Active" (Ordered)
                'oOrdr = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)
                'bFound = oOrdr.GetByKey(sDocentry)
                'If bFound = False Then
                '    Dim ex1 As New Exception("Order not found for Quote: " & sQuoteID & " Docentry: " & sDocentry)
                '    Throw ex1
                'End If


                If oOrderJS("DocumentStatus") = SAPbobsCOM.BoStatus.bost_Open.ToString Then
                    'If oOrdr.DocumentStatus = SAPbobsCOM.BoStatus.bost_Open Then

                    'Check that the QuoteID has not changed
                    If sQuoteID.Trim <> oOrderJS("U_JC1_CIS_Id").Trim Then 'sB1QuoteID.Trim

                        ''Update the user field
                        UpdateOrderQuoteID(oOrderJS, oOrdr, sQuoteID)

                        'oOrdr.UserFields.Fields.Item("U_JC1_CIS_Id").Value = sQuoteID
                        ''Trace.WriteLine(s)
                        'iret = oOrdr.Update
                        'If iret <> 0 Then
                        '    oCompany.GetLastError(ierr, serr)
                        '    s = "Error Ordr.Update QuoteId change : " & serr
                        '    Try
                        '        Trace.WriteLine(s)
                        '    Catch
                        '    End Try
                        '    Dim ex As New Exception(s) '
                        '    Throw ex
                        'End If
                    End If

                    If UCase(sCompanyCustomized) = "ONRITE" Then 'update the CISFields

                        If bServiceLayer = False Then
                            'Onrite only - not supported for Service Layer
                            'ClsB1CIS.GetCIS_Quote_SL(Me, sQuoteID, oQuoteResponse, oQuotePackage, oQuoteHeader, oQuoteProductList)
                            ValidateCISCustomer(oQuoteHeader, oOCRD, oCIS_API, bp)
                            UpdateOnriteFields(oOrdr, sQuoteID, oCIS_API, oOCRD)
                        End If

                    End If
                    sDocnum = oOrderJS("DocNum").ToString
                    GoTo return_success

                Else
                    Dim ex As New Exception("Order already exists for Quote: " & sQuoteID)
                    Throw ex
                End If


            End If

            'oCIS_API = ClsB1CIS.GetCIS_Quote(oCompany, sQuoteID, oQuoteResponse, oQuotePackage, oQuoteHeader, oQuoteProductList)


            If UCase(sCompanyCustomized) = "ONRITE" And Not bServiceLayer Then
                oCompany.StartTransaction()
                Trace.WriteLine("Transaction Started: " & Now.ToString("yyyyMMdd:hh-mm:ss"))
            End If


            ValidateCISCustomer(oQuoteHeader, oOCRD, oCIS_API, bp)

            bQuoteChanged = False

            'Place the Order

            If bBranchHandling Then
                bOK = GetBPLId(sDfltBrch, iBPLId, oCompany)
                If bOK Then
                    oOrdr.BPL_IDAssignedToInvoice = iBPLId
                End If
            End If

            'oOrderSL As SAPB1.Document

            'OrdrCommonFields(oQuoteHeader, oOrdr, oOCRD, bQuoteChanged, True, dDiscountPct)
            OrdrCommonFieldsSL(oQuoteHeader, oOrderJS, bp, bQuoteChanged, True, dDiscountPct)

            '''OrdrCommonFieldsSL(oQuoteHeader, oOrderSL, bp, bQuoteChanged, True, dDiscountPct)

            sItemCodeCEC = ""
            bFirstLine = True
            sFactory = ""
            sConfigParent = ""

            'Process the lines

            ProcessOrderLinesSL(oQuoteProductList, oOrderJS, sConfigItemCode, dConfigTotalQty, "", "", 0, True, dDiscountPct, oQuoteHeader, bp)


            If bServiceLayer Then


                'oOrderSL = currentOdataService.AddNewOrder(oOrderSL)
                sDocnum = currentOdataService.AddNewOrder_1(oOrderJS)


            Else
                tMsg = " t0.0"


                'Populate B1 object from Service Layer object

                PopulateB1Object(oOrderJS, oOrdr)


                If sCompanyCustomized = "BOGEN" Then
                    sAbs = GetQuoteAttachments(oQuotePackage, oCompany)
                    If IsNumeric(sAbs) Then
                        oOrdr.AttachmentEntry = sAbs
                    End If
                End If
               

                tMsg = " t0.1"

                If UCase(sCompanyCustomized) = "ONRITE" Then 'update the carton id
                    'HandleOnRiteCarton(oOrdr, sConfigItemCode, dConfigTotalQty, sFactory, sCartonID, sSalesItem)

                    UpdateOnriteLines(oOrdr)

                End If

                tMsg = " t0.2"
                sXML = oOrdr.GetAsXML

                tMsg = " t0.3"
                Try
                    iret = oOrdr.Add
                Catch ex As Exception
                    sDocnum = GetDocnumByQuoteId(sQuoteID)
                    s = "Error Ordr.Add Check Stored Procedure SBO_SP_PostTransactionNotice: " & ex.Message
                    Trace.WriteLine(s)
                    Dim ex1 As New Exception(s) ' & " Check Warehouse " & sWhsCode
                    Throw ex1
                End Try
                tMsg = " t0.2.1"
                'Trace.WriteLine(s)
                If iret <> 0 Then
                    oCompany.GetLastError(ierr, serr)
                    s = "Error: Ordr.Add : " & serr
                    Try
                        s2 = s & " XML: " & sXML
                        Trace.WriteLine(s2)
                    Catch
                    End Try
                    Dim ex As New Exception("Return: " & s) ' & " Check Warehouse " & sWhsCode
                    Throw ex
                End If

                tMsg = " t0.3"

                If UCase(sCompanyCustomized) = "ONRITE" Then 'update the CISFields

                    Try

                        tMsg = " t0.3.1"
                        UpdateCarton(sCartonID)
                        'tMsg = " t0.3.2"
                        'UpdateOnriteFields(oOrdr, sQuoteID, oCIS_API, oOCRD)
                        'tMsg = " t0.3.3"

                    Catch ex As Exception

                        Dim ex1 As New Exception("Error - Onrite Fields " & serr)
                        Throw ex1

                    End Try

                End If


                tMsg = " t1"
                'sDocentry = oCompany.GetNewObjectKey
                'sDocnum = GetDocnum(sDocentry)
                sDocnum = GetDocnumByQuoteId(sQuoteID)




                tMsg = " t2"


                If 1 = 2 Then
                    oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
                Else
                    If UCase(sCompanyCustomized) = "ONRITE" Then
                        Try
                            oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)
                        Catch ex As Exception
                            Dim ex1 As New Exception("EndTransaction Failed: " & ex.Message)
                            Throw ex1
                        End Try

                        Trace.WriteLine("End Transaction" & Now.ToString("yyyyMMdd:hh-mm:ss"))

                        tMsg = " t0.3.2"
                        UpdateOnriteFields(oOrdr, sQuoteID, oCIS_API, oOCRD)
                        tMsg = " t0.3.3"
                        Trace.WriteLine("Onrite - CIS Updated")

                    End If


                End If
            End If



            tMsg = " t3"
return_success:
            w = New Jayrock.Json.JsonTextWriter
            w.WriteStartObject()
            w.WriteMember("success")
            w.WriteBoolean(True)
            w.WriteMember("results")
            w.WriteStartObject()
            w.WriteMember("orderid")
            w.WriteString(sDocnum) ' Return the B1 Order Docnum
            'If UCase(sCompanyCustomized) = "ONRITE" Then 'update the carton id
            '    w.WriteMember("cartonid")
            '    w.WriteString(sCartonID) ' Return the B1 Order Docnum
            '    w.WriteMember("confirmationnumber")
            '    w.WriteString(sConfirmation) ' Return the B1 Order Docnum
            'End If
            w.WriteEndObject()
            w.WriteEndObject()
            tMsg = " t4"
        Catch ex As Exception
            Try
                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
            Catch
            End Try
            s = "PlaceOrder Failed: " & ex.Message & tMsg
            Dim ex1 As New Exception(s)
            Try
                Trace.WriteLine(s)
                Trace.WriteLine(ex.StackTrace)
            Catch
            End Try
            Throw ex1
        Finally


            Try
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oOrdr)
                GC.Collect()
            Catch
            End Try
            Try
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oOPOR)
                GC.Collect()
            Catch
            End Try
            Try
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oCEC)
                GC.Collect()
            Catch
            End Try
            Try
                System.Runtime.InteropServices.Marshal.ReleaseComObject(oSVC)
                GC.Collect()
            Catch
            End Try

        End Try

    End Sub
    Sub PopulateB1Object(oOrderJS As Jayrock.Json.JsonObject, ByRef oOrdr As SAPbobsCOM.Documents)
        Dim o As Object
        Dim DocumentLine As Jayrock.Json.JsonObject, bFirst As Boolean
        Dim DocumentSpecialLine As Jayrock.Json.JsonObject
        Dim UFieldName As String, jsItem As Jayrock.Json.JsonMember

        Try


            oOrdr = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)

            oOrdr.CardCode = oOrderJS("CardCode")
            oOrdr.DocDate = oOrderJS("DocDate")
            oOrdr.DocDueDate = oOrdr.DocDate
            oOrdr.Comments = oOrderJS("Comments")
            oOrdr.ShipToCode = oOrderJS("ShipToCode")
            oOrdr.NumAtCard = oOrderJS("NumAtCard")
            oOrdr.SalesPersonCode = oOrderJS("SalesPersonCode")
            oOrdr.DocCurrency = oOrderJS("DocCurrency")
            oOrdr.ContactPersonCode = oOrderJS("ContactPersonCode")

            Try
                If oOrderJS("TransportationCode") <> 0 Then
                    oOrdr.TransportationCode = oOrderJS("TransportationCode")
                End If

            Catch
            End Try

            oOrdr.DiscountPercent = oOrderJS("DiscountPercent")
            If oOrderJS("Confirmed") = SAPbobsCOM.BoYesNoEnum.tNO.ToString.ToString Then
                oOrdr.Confirmed = SAPbobsCOM.BoYesNoEnum.tNO
            Else
                oOrdr.Confirmed = SAPbobsCOM.BoYesNoEnum.tYES
            End If
            oOrdr.PickRemark = oOrderJS("PickRemark")

            'Handle the order user fields


            For Each jsItem In oOrderJS
                If Left(jsItem.Name, 2) = "U_" Then
                    Try
                        oOrdr.UserFields.Fields.Item(jsItem.Name).Value = jsItem.Value
                    Catch ex As Exception
                        o = o
                    End Try


                End If

            Next



            'For Each p As System.Reflection.PropertyInfo In oOrderJS("GetType().GetProperties()
            '    If p.CanRead Then
            '        UFieldName = p.Name
            '        If Left(UFieldName, 2) = "U_" Then
            '            'this is a user field
            '            o = p.GetValue(oOrderSL, Nothing)
            '            Try
            '                If Not IsNothing(o) Then
            '                    oOrdr.UserFields.Fields.Item(UFieldName).Value = o
            '                End If
            '            Catch ex As Exception
            '                'Throw ex
            '            End Try
            '        End If
            '    End If
            'Next


            bFirst = True
            For Each DocumentLine In oOrderJS("DocumentLines")

                If bFirst = True Then
                    bFirst = False
                Else
                    oOrdr.Lines.Add()
                End If

                oOrdr.Lines.DiscountPercent = DocumentLine("DiscountPercent")
                oOrdr.Lines.ItemCode = DocumentLine("ItemCode")

                If Not IsNothing(DocumentLine("ItemDescription")) Then
                    If DocumentLine("ItemDescription").Trim <> "" Then
                        oOrdr.Lines.ItemDescription = DocumentLine("ItemDescription")
                    End If
                End If

                oOrdr.Lines.UnitPrice = DocumentLine("UnitPrice")
                If Not String.IsNullOrEmpty(DocumentLine("TaxCode")) Then
                    oOrdr.Lines.TaxCode = DocumentLine("TaxCode")
                End If

                Try
                    oOrdr.Lines.ShippingMethod = DocumentLine("ShippingMethod")
                Catch ex As Exception
                End Try

                Try
                    oOrdr.Lines.ShipDate = DocumentLine("ShipDate")
                Catch ex As Exception
                End Try



                For Each jsItem In DocumentLine
                    If Left(jsItem.Name, 2) = "U_" Then
                        Try
                            oOrdr.Lines.UserFields.Fields.Item(jsItem.Name).Value = jsItem.Value
                        Catch ex As Exception
                            o = o
                        End Try


                    End If

                Next


                '    'Handle the user fields
                '    For Each p As System.Reflection.PropertyInfo In DocumentLine("GetType().GetProperties()
                '        If p.CanRead Then
                '            UFieldName = p.Name
                '            If Left(UFieldName, 2) = "U_" Then
                '                'this is a user field
                '                o = p.GetValue(DocumentLine, Nothing)
                '                Try
                '                    If Not String.IsNullOrEmpty(o) Then
                '                        oOrdr.Lines.UserFields.Fields.Item(UFieldName).Value = o
                '                    End If
                '                Catch ex As Exception
                '                    'Throw ex
                '                End Try
                '            End If
                '        End If
                '    Next

            Next


            bFirst = True
            For Each DocumentSpecialLine In oOrderJS("DocumentSpecialLines")


                If bFirst = True Then
                    bFirst = False
                Else
                    oOrdr.SpecialLines.Add()
                End If

                oOrdr.SpecialLines.AfterLineNumber = DocumentSpecialLine("AfterLineNumber")
                oOrdr.SpecialLines.LineText = DocumentSpecialLine("LineText")
                oOrdr.SpecialLines.LineType = SAPbobsCOM.BoDocSpecialLineType.dslt_Text


            Next


        Catch ex As Exception
            Dim ex1 As New Exception("PopulateB1Object: " & ex.Message & " " & ex.StackTrace)
            Throw ex1

        End Try

    End Sub
    Private Sub UpdateOrderQuoteID(oOrderJS As Jayrock.Json.JsonObject, oOrdr As SAPbobsCOM.Documents, sQuoteID As String)
        Dim iret, ierr As Integer, serr, s, sCommand, sBody As String, oJson, oBody As Jayrock.Json.JsonObject, iDocentry As Integer, dDocEntry As Double


        If bServiceLayer Then
            'Update B1 Order with QuoteID
            s = oOrderJS("DocEntry").ToString
            iDocentry = CInt(s)
            oBody = New Jayrock.Json.JsonObject
            oBody.Add("U_JC1_CIS_Id", sQuoteID)
            sBody = Newtonsoft.Json.JsonConvert.SerializeObject(oBody, Newtonsoft.Json.Formatting.Indented)
            sCommand = "Orders(" & iDocentry.ToString & ")"
            oJson = currentOdataService.Get_PostJson("PATCH", sCommand, sBody)
            'currentOdataService.UpdateOrderQuoteID(oOrderJS, clsCISDLL_SL.UpdateSemantics.PATCH)

        Else

            'Update the user field

            oOrdr.UserFields.Fields.Item("U_JC1_CIS_Id").Value = sQuoteID
            'Trace.WriteLine(s)
            iret = oOrdr.Update
            If iret <> 0 Then
                oCompany.GetLastError(ierr, serr)
                s = "Error UpdateOrderQuoteID : " & serr
                Try
                    Trace.WriteLine(s)
                Catch
                End Try
                Dim ex As New Exception(s) '
                Throw ex
            End If


        End If
    End Sub
    Private Function GetBPLId(sBranch As String, ByRef iBPLId As Integer, oCompany As SAPbobsCOM.Company) As Boolean
        Dim sSQL As String, rs As SAPbobsCOM.Recordset
        'this returns Business Place not Branch.

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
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
    Private Sub UpdateOnriteLines(oOrdr As SAPbobsCOM.Documents)
        Dim sCartonID As String
        Dim sConfirmation, sConfirmationLine, sEndCust As String, i As Integer

        sCartonID = oOrdr.UserFields.Fields.Item("U_JC1_Carton").Value.ToString.Trim
        sConfirmation = oOrdr.UserFields.Fields.Item("U_JC1_UniqID").Value.ToString.Trim
        sEndCust = oOrdr.UserFields.Fields.Item("U_JC1_EndCust").Value
        For i = 0 To oOrdr.Lines.Count - 1
            oOrdr.Lines.SetCurrentLine(i)
            oOrdr.Lines.UserFields.Fields.Item("U_JC1_Carton").Value = sCartonID
            sConfirmationLine = sConfirmation & "-" & Microsoft.VisualBasic.Format((i + 1), "000")
            oOrdr.Lines.UserFields.Fields.Item("U_JC1_UniqID").Value = sConfirmationLine
            oOrdr.Lines.ShipToCode = oOrdr.ShipToCode

            oOrdr.Lines.UserFields.Fields.Item("U_JC1_EndCust").Value = sEndCust

        Next
    End Sub
    '    Private Sub ProcessOrderLinesSL(oQuoteProductList As CIS_API.clsProductList, oOrderSL As SAPB1.Document, ByRef sConfigItemCode As String, ByRef dConfigTotalQty As Double, sTaxCode As String, sWarehouse As String, dAdjustment As Double, bAdd As Boolean, dHdrDiscountPct As Double, oQuoteHeader As CIS_API.clsQuote, Optional bp As SAPB1.BusinessPartner = Nothing)
    '        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate, bFirstLine As Boolean
    '        Dim sCartonID, sConfirmation, sConfirmationLine, sConfigParent, sComments As String, dConfigTotalPrice, dConfigLineTotal As Double
    '        Dim sAnswerText As String, oProducListConfig As CIS_API.clsProductListConfig, s, sFactory, sSalesItem, sBOM As String
    '        Dim dPrice, dCost, dTotPrice As Double, oProducListItem As CIS_API.clsProductListItem, bTaxLiable As Boolean
    '        Dim sOrdType, sQuoteNbr, sUniqueID As String, dQty, dLinePrice As Double, i As Integer, lPrices As List(Of Double)
    '        Dim oContents As CISDLL.CIS_API.clsProductListPart(), newLine As SAPB1.DocumentLine
    '        Dim oQuestions As CISDLL.CIS_API.clsProductListQuestion()


    '        Try

    '            bFirstLine = True
    '            sFactory = ""
    '            sConfigParent = ""
    '            sConfigItemCode = ""
    '            dConfigTotalQty = 0
    '            s = ""
    '            i = 0


    '            ValidateShipTo(oOrderSL.CardCode, oOrderSL.ShipToCode, sTaxCode, bTaxLiable, bp)


    '            For Each oProducListItem In oQuoteProductList.Contents

    '                Try
    '                    i += 1

    '                    'Is it an item or a configuration?


    '                    If oProducListItem.Type = CIS_API.ProductListItemType.AGGREGATE_TYPE Then

    '                        oProductListPartAggregate = oProducListItem
    '                        If sConfigParent.Trim <> "" Then
    '                            If oProductListPartAggregate.IsExpandedSubItem = False Then
    '                                'this is a new stand alone aggregate so finish up the config item
    '                                AddOneLineSL(oOrderSL, newLine, bFirstLine, sConfigItemCode, "", dConfigTotalQty, 0, 0, "", "", 100, sAnswerText, False, dHdrDiscountPct, "", "", "", oQuoteHeader)
    '                                newLine.LineTotal = Math.Round(dConfigTotalPrice, 2)
    '                                sConfigParent = ""
    '                                sConfigItemCode = ""
    '                                dConfigLineTotal = 0
    '                                dConfigTotalPrice = 0
    '                                dConfigTotalQty = 0
    '                                HandleOneLineAggregateSL(oOrderSL, newLine, oProducListItem, bFirstLine, "", "", dHdrDiscountPct, oQuoteHeader)
    '                            Else
    '                                'The expanded items on the configuration will be consolidated as one line on the sales order
    '                                If oProductListPartAggregate.Category = sGenericItemGroup Then
    '                                    sConfigItemCode = oProductListPartAggregate.ItemName
    '                                End If

    '                                'Tally the total config price
    '                                Dim d1, d2 As Double, s1 As String
    '                                d1 = oProductListPartAggregate.ItemAdjustmentAmount
    '                                d2 = oProductListPartAggregate.ItemAdjustmentPercent
    '                                s1 = oProductListPartAggregate.ItemAdjustmentMode.ToString

    '                                d1 = oProductListPartAggregate.Quantity * Math.Round(oProductListPartAggregate.BaseCost, 2)
    '                                dConfigTotalQty = oProducListConfig.Quantity 'oProductListPartAggregate.Quantity
    '                                dConfigLineTotal = d1 + Math.Round(oProductListPartAggregate.ItemAdjustmentAmount, 2)
    '                                dConfigTotalPrice = dConfigTotalPrice + dConfigLineTotal

    '                                If IsNothing(oContents) Then
    '                                    ReDim oContents(0)
    '                                Else
    '                                    ReDim Preserve oContents(oContents.Length)
    '                                End If
    '                                oContents(oContents.Length - 1) = oProducListItem

    '                            End If

    '                        Else
    '                            ''A normal stand alone aggregate line item on the quote
    '                            'If oProductListPartAggregate.IsExpandedSubItem = True Then
    '                            '    Dim ex1 As New Exception("Error - Stand Alone Line item marked as IsExpandedSubItem. Item: " & oProductListPartAggregate.ItemName)
    '                            '    Throw ex1
    '                            'Else
    '                            HandleOneLineAggregateSL(oOrderSL, newLine, oProducListItem, bFirstLine, "", "", 0, oQuoteHeader)
    '                            'End If

    '                        End If

    '                    ElseIf oProducListItem.Type = CIS_API.ProductListItemType.CONFIG_TYPE Then

    '                        oProducListConfig = oProducListItem


    '                        If UCase(sCompanyCustomized) = "ONRITE" Then


    '                            If sConfigParent.Trim <> "" Then

    '                                'Close out the onrite config

    '                                CloseOutOnriteConfigSL(oOrderSL, dConfigTotalQty, dConfigTotalPrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscountPct, bAdd, oQuoteHeader, bTaxLiable)

    '                            End If


    '                            'Set UP  Config type
    '                            sConfigParent = oProducListConfig.QuoteProductId.ToString
    '                            sConfigItemCode = ""
    '                            dConfigLineTotal = 0
    '                            dConfigTotalPrice = 0
    '                            dConfigTotalQty = oProducListConfig.Quantity


    '                            'ElseIf oProducListConfig.IsExpandedConfig = True Then
    '                            'sConfigParent = oProducListConfig.QuoteProductId
    '                            'End If


    '                            'Handle the BOM or PPSOne Resource List Here
    '                        ElseIf UCase(sBomType) = "NONE" Then 'And oProducListConfig.AutoExpandItems = False

    '                            'CIS has not expanded the items but they should be expanded for B1
    '                            ExpandItemsSL(oOrderSL, oProducListConfig, bFirstLine, "", "", sFactory, oQuoteHeader)

    '                        Else

    '                            If bIntegration = True Then


    '                                Select Case sIntegration.Trim

    '                                    Case "PPSOne"

    '                                        sBOM = oPPSOne.GetOrCreateArticle(oProducListConfig, dPrice, dCost)
    '                                        sAnswerText = oPPSOne.AnswerText
    '                                        '''AddOneLine(oOrdr, bFirstLine, sBOM, "", oProducListConfig.Quantity, dPrice, 0, "", "", 100, sAnswerText, bBomTaxable, 0, "", "", "", oQuoteHeader)

    '                                    Case "BXP"
    '                                        sBOM = ClsB1CIS.GetOrCreateBOM_API(oProducListConfig, oBomContents(0).Contents, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices)

    '                                        '''AddOneLine(oOrdr, bFirstLine, sBOM, "", oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)


    '                                    Case Else

    '                                        Dim ex1 As New Exception("Invalid Integration - Check ProdIntg in Configuration Table " & sIntegration)
    '                                        Throw ex1

    '                                End Select


    '                            ElseIf oProducListConfig.AutoExpandItems = True Then  'UCase(sBomType) <> "NONE" - CONFIG Type

    '                                'Create BOM by looping through oQuoteProductList.Contents that are children of this config
    '                                'oProducListConfig.Contents.Count = 0 because the items are already expanded. 

    '                                If sConfigParent.Trim = "" Then
    '                                    'skip to setup
    '                                ElseIf sConfigParent <> oProducListConfig.QuoteProductId.ToString Then 'will work If sConfigParent.Trim = "" also
    '                                    'create the BOM here - this would only happen if there were more than one Bom
    '                                    'CloseOutOnriteConfig(oOrdr, dConfigTotalQty, dConfigTotalPrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscountPct, bAdd, oQuoteHeader, bTaxLiable)
    '                                    ReDim oQuestions(0)
    '                                    Dim oQuestion As New CISDLL.CIS_API.clsProductListQuestion
    '                                    oQuestion.Type = CIS_API.ProductListItemType.QUESTION_TYPE
    '                                    oQuestion.Contents = oContents
    '                                    oQuestions(0) = oQuestion


    '                                    sBOM = ClsB1CIS.GetOrCreateBOM_API(oProducListConfig, oContents, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId)

    '                                    '''AddOneLine(oOrdr, bFirstLine, sBOM, "", oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)

    '                                End If


    '                                'Set UP  Config type
    '                                sConfigParent = oProducListConfig.QuoteProductId.ToString
    '                                sConfigItemCode = ""
    '                                dConfigLineTotal = 0
    '                                dConfigTotalPrice = 0
    '                                dConfigTotalQty = oProducListConfig.Quantity
    '                                oContents = Nothing
    '                                sAnswerText = ""

    '                            Else  'UCase(sBomType) <> "NONE" - CONFIG Type

    '                                'Standard Bom
    '                                'Create BOM by looping through oProducListConfig.Contents


    '                                sBOM = ClsB1CIS.GetOrCreateBOM_API(oProducListConfig, oContents, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId)

    '                                '''AddOneLine(oOrdr, bFirstLine, sBOM, "", oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)


    '                            End If

    '                        End If


    '                    ElseIf oProducListItem.Type = CIS_API.ProductListItemType.QUESTION_TYPE Then
    '                        s = s

    '                        If IsNothing(oContents) Then
    '                            ReDim Preserve oContents(0)
    '                        Else
    '                            ReDim Preserve oContents(oContents.Length + 1)
    '                        End If

    '                        oContents(oContents.Length - 1) = oProducListItem
    '                        'skip
    '                    ElseIf oProducListItem.Type = CIS_API.ProductListItemType.QUESTIONPART_TYPE Then
    '                        'skip
    '                        s = s

    '                        If IsNothing(oContents) Then
    '                            ReDim Preserve oContents(0)
    '                        Else
    '                            ReDim Preserve oContents(oContents.Length + 1)
    '                        End If

    '                        oContents(oContents.Length - 1) = oProducListItem
    '                    Else

    '                        Dim ex As New Exception("Invalid ProductListItem.Type")
    '                        Throw ex

    '                    End If

    'Next_line:

    '                Catch ex As Exception
    '                    s = ex.Message & " Item: " & i.ToString
    '                    Dim ex1 As New Exception(s)
    '                    Throw ex1

    '                End Try

    '            Next

    '            If sConfigParent.Trim <> "" Then
    '                If UCase(sCompanyCustomized) = "ONRITE" Then


    '                    'Close out the config

    '                    'Set Factory and Carton ID for first add only

    '                    If bAdd = True Then
    '                        '''HandleOnRiteCarton(oOrdr, sConfigItemCode, dConfigTotalQty, sFactory, sCartonID, sSalesItem)
    '                        If sFactory.Trim = "" Then
    '                            Dim ex As New Exception("Default Vendor not defined for Item: " & sConfigItemCode)
    '                            Throw ex
    '                        End If
    '                    End If

    '                    CloseOutOnriteConfigSL(oOrderSL, dConfigTotalQty, dConfigTotalPrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscountPct, bAdd, oQuoteHeader, bTaxLiable)

    '                Else

    '                    'Create the new BOM and add to order


    '                    ReDim oQuestions(0)
    '                    Dim oQuestion As New CISDLL.CIS_API.clsProductListQuestion
    '                    oQuestion.Type = CIS_API.ProductListItemType.QUESTION_TYPE
    '                    oQuestion.Contents = oContents
    '                    oQuestions(0) = oQuestion


    '                    sBOM = ClsB1CIS.GetOrCreateBOM_API(oProducListConfig, oContents, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId)

    '                    '''AddOneLine(oOrdr, bFirstLine, sBOM, "", oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)


    '                End If

    '            End If

    '        Catch ex As Exception
    '            Dim ex1 As New Exception("ProcessOrderLines: " & ex.Message)
    '            Throw ex1

    '        End Try



    '    End Sub
    Private Sub ProcessOrderLinesSL(oQuoteProductList As CIS_API.clsProductList, oOrderJS As Jayrock.Json.JsonObject, ByRef sConfigItemCode As String, ByRef dConfigTotalQty As Double, sTaxCode As String, sWarehouse As String, dAdjustment As Double, bAdd As Boolean, dHdrDiscountPct As Double, oQuoteHeader As CISDLL.CIS_API.clsQuote, bp As SAPB1.BusinessPartner)
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate, bFirstLine As Boolean
        Dim sCartonID, sConfirmation, sConfirmationLine, sConfigParent, sComments As String, dConfigTotalPrice, dConfigLineTotal As Double
        Dim sAnswerText, sLineDescription As String, oProducListConfig As CIS_API.clsProductListConfig, s, sFactory, sSalesItem, sBOM As String
        Dim dPrice, dCost, dTotPrice As Double, oProducListItem As CIS_API.clsProductListItem, bTaxLiable As Boolean
        Dim sOrdType, sQuoteNbr, sUniqueID As String, dQty, dLinePrice As Double, i As Integer, lPrices As List(Of Double)
        Dim oBomContents As CISDLL.CIS_API.clsProductListQuestion(), DescriptionOverwrite As String
        Dim oQuestions As CISDLL.CIS_API.clsProductListQuestion()
        Dim oQuestionPart As CISDLL.CIS_API.clsProductListPartQuestion
        Dim oThisLine As Jayrock.Json.JsonObject, DocumentLines As Jayrock.Json.JsonArray


        Try

            bFirstLine = True
            sFactory = ""
            sConfigParent = ""
            sConfigItemCode = ""
            dConfigTotalQty = 0
            s = ""
            i = 0


            ValidateShipTo(oOrderJS("CardCode"), oOrderJS("ShipToCode"), sTaxCode, bTaxLiable, bp)


            For Each oProducListItem In oQuoteProductList.Contents

                Try
                    i += 1

                    'Is it an item or a configuration?



                    If oProducListItem.Type = CIS_API.ProductListItemType.AGGREGATE_TYPE Then

                        oProductListPartAggregate = oProducListItem

                        If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Segment Then
                            GoTo Next_line 'Segments used in CIS only so skip
                        End If

                        If sConfigParent.Trim <> "" Then
                            If oProductListPartAggregate.IsExpandedSubItem = False Then



                                If UCase(sBomType) <> "NONE" Then
                                    CreateNewBomAndAddToOrderSL(sBOM, oProducListConfig, oBomContents, dTotPrice, dCost, sLineDescription, lPrices, oQuoteHeader, oOrderJS, bFirstLine, sTaxCode)




                                    'this is a new stand alone aggregate so finish up the config item
                                    'AddOneLine(oOrdr, bFirstLine, sConfigItemCode, "", dConfigTotalQty, 0, 0, "", "", 100, sAnswerText, False, dHdrDiscountPct, "", "", "", oQuoteHeader)
                                    'oOrderJS.DocumentLines(oOrderJS.DocumentLines.Count - 1).LineTotal = Math.Round(dConfigTotalPrice, 2)

                                    DocumentLines = oOrderJS("DocumentLines")
                                    oThisLine = DocumentLines(DocumentLines.Count - 1)
                                    oThisLine.Add("LineTotal", Math.Round(dConfigTotalPrice, 2))



                                Else
                                    '

                                End If

                                HandleOneLineAggregateSL(oOrderJS, oThisLine, oProductListPartAggregate, bFirstLine, sTaxCode, sWarehouse, dHdrDiscountPct, oQuoteHeader)

                                'HandleOneLineAggregateSL(oOrderJS, oThisLine, oProducListItem, bFirstLine, "", "", dHdrDiscountPct, oQuoteHeader

                                InitializeItemContents(sConfigParent, sConfigItemCode, dConfigLineTotal, dConfigTotalPrice, dConfigTotalQty, oBomContents)


                            Else ' UCase(sBomType) = "NONE", Autoexpand = true


                                'The expanded items on the configuration will be consolidated as one line on the sales order



                                If oProductListPartAggregate.Category = sGenericItemGroup Then
                                    'This is for the OnRite Generic Item
                                    sConfigItemCode = oProductListPartAggregate.ItemName
                                End If

                                'Tally the total config price
                                Dim d1, d2 As Double, s1 As String
                                d1 = oProductListPartAggregate.ItemAdjustmentAmount
                                d2 = oProductListPartAggregate.ItemAdjustmentPercent
                                s1 = oProductListPartAggregate.ItemAdjustmentMode.ToString

                                d1 = oProductListPartAggregate.Quantity * Math.Round(oProductListPartAggregate.BaseCost, 2)
                                dConfigTotalQty = oProducListConfig.Quantity 'oProductListPartAggregate.Quantity
                                dConfigLineTotal = d1 + Math.Round(oProductListPartAggregate.ItemAdjustmentAmount, 2)
                                dConfigTotalPrice = dConfigTotalPrice + dConfigLineTotal

                                If IsNothing(oBomContents(0).Contents) Then
                                    ReDim oBomContents(0).Contents(0)
                                Else
                                    ReDim Preserve oBomContents(0).Contents(oBomContents(0).Contents.Length)
                                End If
                                oBomContents(0).Contents(oBomContents(0).Contents.Length - 1) = oProducListItem


                            End If

                        Else
                            ''A normal stand alone aggregate line item on the quote
                            'If oProductListPartAggregate.IsExpandedSubItem = True Then
                            '    Dim ex1 As New Exception("Error - Stand Alone Line item marked as IsExpandedSubItem. Item: " & oProductListPartAggregate.ItemName)
                            '    Throw ex1
                            'Else

                            HandleOneLineAggregateSL(oOrderJS, oThisLine, oProducListItem, bFirstLine, "", "", 0, oQuoteHeader)

                            'End If

                        End If

                    ElseIf oProducListItem.Type = CIS_API.ProductListItemType.CONFIG_TYPE Then

                        oProducListConfig = oProducListItem


                        If UCase(sCompanyCustomized) = "ONRITE" Then


                            If sConfigParent.Trim <> "" Then

                                'Close out the onrite config

                                ''''CloseOutOnriteConfig(oOrdr, dConfigTotalQty, dConfigTotalPrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscountPct, bAdd, oQuoteHeader, bTaxLiable)

                            End If



                            'Set up this config item
                            InitializeItemContents(sConfigParent, sConfigItemCode, dConfigLineTotal, dConfigTotalPrice, dConfigTotalQty, oBomContents)
                            sConfigParent = oProducListConfig.QuoteProductId.ToString
                            dConfigTotalQty = oProducListConfig.Quantity




                            'ElseIf oProducListConfig.IsExpandedConfig = True Then
                            'sConfigParent = oProducListConfig.QuoteProductId
                            'End If



                        ElseIf UCase(sBomType) = "NONE" Then 'And oProducListConfig.AutoExpandItems = False??


                            'AddOneTextLineSL(oOrderJS, oProducListConfig.ModelName)

                            If oProducListConfig.AutoExpandItems = True Then

                                'CIS has already expanded the items

                            Else

                                'CIS has not expanded the items but they should be expanded for B1

                                AddOneTextLineSL(oOrderJS, oProducListConfig.ModelName)
                                ExpandItemsSL(oOrderJS, oProducListConfig, bFirstLine, "", "", sFactory, oQuoteHeader)

                            End If





                        Else

                            If bIntegration = True Then


                                Select Case sIntegration.Trim

                                    Case "PPSOne"
                                        'Handle the BOM or PPSOne Resource List Here
                                        sBOM = oPPSOne.GetOrCreateArticle(oProducListConfig, dPrice, dCost)
                                        sAnswerText = oPPSOne.AnswerText
                                        'AddOneLine(oOrdr, bFirstLine, sBOM, "", oProducListConfig.Quantity, dPrice, 0, "", "", 100, sAnswerText, bBomTaxable, 0, "", "", "", oQuoteHeader)

                                    Case "BXP"
                                        sBOM = ClsB1CIS.GetOrCreateBOM_API(oProducListConfig, Nothing, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, 1, DescriptionOverwrite)

                                        'AddOneLine(oOrdr, bFirstLine, sBOM, "", oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)


                                    Case Else

                                        Dim ex1 As New Exception("Invalid Integration - Check ProdIntg in Configuration Table " & sIntegration)
                                        Throw ex1

                                End Select


                            ElseIf oProducListConfig.AutoExpandItems = True Then  'UCase(sBomType) <> "NONE" - CONFIG Type

                                'Create BOM by looping through oQuoteProductList.Contents that are children of this config
                                'oProducListConfig.Contents.Count = 0 because the items are already expanded. 

                                If sConfigParent.Trim = "" Then
                                    'skip to setup
                                ElseIf sConfigParent <> oProducListConfig.QuoteProductId.ToString Then 'will work If sConfigParent.Trim = "" also
                                    'create the BOM here - this would only happen if there were more than one Bom
                                    'CloseOutOnriteConfig(oOrdr, dConfigTotalQty, dConfigTotalPrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscountPct, bAdd, oQuoteHeader, bTaxLiable)
                                    'ReDim oQuestions(0)
                                    'Dim oQuestion As New CISDLL.CIS_API.clsProductListQuestion
                                    'oQuestion.Type = CIS_API.ProductListItemType.QUESTION_TYPE
                                    'oQuestion.Contents = oBomContents
                                    'oQuestions(0) = oQuestion



                                    CreateNewBomAndAddToOrderSL(sBOM, oProducListConfig, oBomContents, dTotPrice, dCost, sLineDescription, lPrices, oQuoteHeader, oOrderJS, bFirstLine, sTaxCode)


                                    'sBOM = ClsB1CIS.GetOrCreateBOM_API(oProducListConfig, oBomContents, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId)

                                    'Dim sLineDesc As String

                                    'If sLineDescription <> "" Then
                                    '    sLineDesc = sLineDescription
                                    'Else
                                    '    sLineDesc = ""
                                    'End If


                                    'AddOneLineSL(oOrderJS, oThisLine, bFirstLine, sBOM, sLineDesc, oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)

                                End If


                                'Initialize Configuration
                                InitializeItemContents(sConfigParent, sConfigItemCode, dConfigLineTotal, dConfigTotalPrice, dConfigTotalQty, oBomContents)
                                sConfigParent = oProducListConfig.QuoteProductId.ToString
                                dConfigTotalQty = oProducListConfig.Quantity




                            Else  'UCase(sBomType) <> "NONE" - CONFIG Type

                                'Standard Bom



                                'Create BOM by looping through oProducListConfig.Contents

                                sBOM = ClsB1CIS.GetOrCreateBOM_API(oProducListConfig, Nothing, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId, DescriptionOverwrite)

                                AddOneLineSL(oOrderJS, oThisLine, bFirstLine, sBOM, DescriptionOverwrite, oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)




                            End If

                        End If


                    ElseIf oProducListItem.Type = CIS_API.ProductListItemType.QUESTION_TYPE Then
                        s = s

                        If IsNothing(oBomContents(0).Contents) Then
                            ReDim Preserve oBomContents(0).Contents(0)
                        Else
                            ReDim Preserve oBomContents(0).Contents(oBomContents(0).Contents.Length + 1)
                        End If

                        oBomContents(0).Contents(oBomContents(0).Contents.Length - 1) = oProducListItem
                        'skip
                    ElseIf oProducListItem.Type = CIS_API.ProductListItemType.QUESTIONPART_TYPE Then
                        'skip
                        s = s
                        oQuestionPart = oProducListItem

                        'If IsNothing(oBomContents) Then
                        '    ReDim Preserve oContents(0)
                        'Else
                        '    ReDim Preserve oContents(oContents.Length + 1)
                        'End If

                        'oContents(oContents.Length - 1) = oProducListItem


                        If UCase(sBomType) = "NONE" Then 'And oProducListConfig.AutoExpandItems = True
                            AddOneTextLineSL(oOrderJS, oQuestionPart.Text)

                        Else 'UCase(sBomType) <> "NONE"
                            'oQuestionPart = oProducListItem
                            If oQuestionPart.QuestionIDTag = "NAME" Then

                                sLineDescription = oQuestionPart.Answers(0).Description


                            End If
                        End If

                    ElseIf oProducListItem.Type = CIS_API.ProductListItemType.CUSTOMPART_TYPE Then
                        s = "Handle Custom Part Here"

                    Else

                        Dim ex As New Exception("Invalid ProductListItem.Type" & oProducListItem.Type.ToString)
                        Throw ex

                    End If


Next_line:

                Catch ex As Exception
                    s = ex.Message & " Item: " & i.ToString
                    Dim ex1 As New Exception(s)
                    Throw ex1

                End Try

            Next

            If sConfigParent.Trim <> "" Then
                If UCase(sCompanyCustomized) = "ONRITE" Then


                    'Close out the config

                    'Set Factory and Carton ID for first add only

                    If bAdd = True Then
                        ''''HandleOnRiteCarton(oOrdr, sConfigItemCode, dConfigTotalQty, sFactory, sCartonID, sSalesItem)
                        If sFactory.Trim = "" Then
                            Dim ex As New Exception("Default Vendor not defined for Item: " & sConfigItemCode)
                            Throw ex
                        End If
                    End If

                    ''''CloseOutOnriteConfig(oOrdr, dConfigTotalQty, dConfigTotalPrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscountPct, bAdd, oQuoteHeader, bTaxLiable)

                Else

                    'Create the new BOM and add to order


                    CreateNewBomAndAddToOrderSL(sBOM, oProducListConfig, oBomContents, dTotPrice, dCost, sLineDescription, lPrices, oQuoteHeader, oOrderJS, bFirstLine, sTaxCode)


                    ' ''ReDim oQuestions(0)
                    ' ''Dim oQuestion As New CISDLL.CIS_API.clsProductListQuestion
                    ' ''oQuestion.Type = CIS_API.ProductListItemType.QUESTION_TYPE
                    ' ''oQuestion.Contents = oContents
                    ' ''oQuestions(0) = oQuestion


                    ' ''sBOM = ClsB1CIS.GetOrCreateBOM_API(oProducListConfig, oQuestions, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId)

                    ' ''AddOneLine(oOrdr, bFirstLine, sBOM, "", oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)


                End If

            End If

        Catch ex As Exception
            Dim ex1 As New Exception("ProcessOrderLines: " & ex.Message)
            Throw ex1

        End Try



    End Sub
    Private Sub InitializeItemContents(ByRef sConfigParent As String, ByRef sConfigItemCode As String, ByRef dConfigLineTotal As Double, ByRef dConfigTotalPrice As Double, ByRef dConfigTotalQty As Double, ByRef oBomContents As CISDLL.CIS_API.clsProductListQuestion())
        Dim oQuestion As New CISDLL.CIS_API.clsProductListQuestion
        'oBomContents(0) is an array of 

        sConfigParent = ""
        sConfigItemCode = ""
        dConfigLineTotal = 0
        dConfigTotalPrice = 0
        dConfigTotalQty = 0

        ReDim oBomContents(0)
        oQuestion.Type = CIS_API.ProductListItemType.QUESTION_TYPE
        oBomContents(0) = oQuestion


    End Sub
    Private Sub CreateNewBomAndAddToOrderSL(ByRef sBOM As String, oProducListConfig As CISDLL.CIS_API.clsProductListConfig, oContents As CISDLL.CIS_API.clsProductListQuestion(), _
                                          ByRef dTotPrice As Double, ByRef dCost As Double, ByRef sLineDescription As String, lPrices As List(Of Double), oQuoteHeader As CISDLL.CIS_API.clsQuote, _
                                          oOrderJS As Jayrock.Json.JsonObject, ByRef bFirstLine As Boolean, sTaxCode As String)
        Dim thisLine As Jayrock.Json.JsonObject, sAnswerText, DescriptionOverwrite As String


        sBOM = ClsB1CIS.GetOrCreateBOM_API(oProducListConfig, oContents, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId, DescriptionOverwrite)

        AddOneLineSL(oOrderJS, thisLine, bFirstLine, sBOM, sLineDescription, oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)


    End Sub
    Private Sub CreateNewBomAndAddToOrder(ByRef sBOM As String, oProducListConfig As CISDLL.CIS_API.clsProductListConfig, oContents As CISDLL.CIS_API.clsProductListQuestion(), _
                                          ByRef dTotPrice As Double, ByRef dCost As Double, ByRef sAnswerText As String, lPrices As List(Of Double), oQuoteHeader As CISDLL.CIS_API.clsQuote, _
                                          oOrdr As SAPbobsCOM.Documents, ByRef bFirstLine As Boolean, sTaxCode As String)
        Dim DescriptionOverwrite As String


        sBOM = ClsB1CIS.GetOrCreateBOM_API(oProducListConfig, oContents, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId, DescriptionOverwrite)

        AddOneLine(oOrdr, bFirstLine, sBOM, "", oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)



    End Sub
    Private Sub CloseOutOnriteConfigSL(oOrderJS As Jayrock.Json.JsonObject, dConfigTotalQty As Double, dConfigTotalPrice As Double, sConfigItemCode As String, sConfigParent As String, sAnswerText As String, sTaxCode As String, sWarehouse As String, ByRef bFirstLine As Boolean, dHdrDiscPct As Double, bAdd As Boolean, oQuoteHeader As CIS_API.clsQuote, bTaxLiable As Boolean)
        Dim dLinePrice As Double, sOrdType, sQuoteNbr, sUniqueID, s As String, i, iCount, iCount2, iNew, iExtra, j As Integer
        Dim oLines As SAPbobsCOM.Document_Lines


        ValidateShipTo(oOrderJS("CardCode"), oOrderJS("ShipToCode"), sTaxCode, bTaxLiable)



        'split out quantity into lines of 1 and assign unique id
        sOrdType = oOrderJS("U_JC1_OrdType")
        sQuoteNbr = oOrderJS("U_JC1_CIS_Num")

        'Close out the onrite config
        dLinePrice = Math.Round(dConfigTotalPrice / dConfigTotalQty, 2)



        iCount = 0
        If bAdd Then
            'First time so just add.
            BreakOutQtySL(oOrderJS, dConfigTotalQty, dLinePrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscPct, bAdd, oQuoteHeader, bTaxLiable)

        Else
            ''' Handle UPDATEORDER ??? !!!!
            '' ''See if CIS and B1 match - Count up qty in B1
            ' ''oLines = oOrdr.Lines
            ' ''For i = 0 To oLines.Count - 1

            ' ''    oLines.SetCurrentLine(i)
            ' ''    s = oLines.UserFields.Fields.Item("U_JC1_CIS_Id").Value.ToString.Trim
            ' ''    If s = sConfigParent.Trim Then
            ' ''        iCount += 1

            ' ''    End If

            ' ''Next

            ' ''If iCount = Math.Round(dConfigTotalQty, 4) Then

            ' ''    'Just update the existing lines
            ' ''    UpdateExistingLines(oOrdr, 1, dLinePrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscPct, bAdd, oQuoteHeader, bTaxLiable)


            ' ''ElseIf iCount > Math.Round(dConfigTotalQty, 4) Then

            ' ''    'More lines in B1 than qty in CIS
            ' ''    'Delete the extra lines
            ' ''    iExtra = iCount - Math.Round(dConfigTotalQty, 4)
            ' ''    For i = 1 To iExtra
            ' ''        DeleteOneLastLine(oOrdr, sConfigParent)
            ' ''    Next


            ' ''    'Update the existing lines 
            ' ''    UpdateExistingLines(oOrdr, 1, dLinePrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscPct, bAdd, oQuoteHeader, bTaxLiable)


            ' ''ElseIf iCount < Math.Round(dConfigTotalQty, 4) Then

            ' ''    'More qty in cis than lines in B1

            ' ''    'Update the existing lines 
            ' ''    UpdateExistingLines(oOrdr, 1, dLinePrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscPct, bAdd, oQuoteHeader, bTaxLiable)

            ' ''    'Add new lines as needed
            ' ''    iNew = Math.Round(dConfigTotalQty, 4) - iCount

            ' ''    bFirstLine = False

            ' ''    BreakOutQty(oOrdr, iNew, dLinePrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscPct, bAdd, oQuoteHeader, bTaxLiable)

            ' ''End If



        End If


        'Do While oOrdr.Lines.Count > 1
        '    oOrdr.Lines.SetCurrentLine(oOrdr.Lines.Count - 1)
        '    oOrdr.Lines.Delete()
        'Loop
        'oOrdr.Lines.SetCurrentLine(0)
        'oOrdr.Lines.Delete()


    End Sub
    Private Sub CloseOutOnriteConfig(oOrdr As SAPbobsCOM.Documents, dConfigTotalQty As Double, dConfigTotalPrice As Double, sConfigItemCode As String, sConfigParent As String, sAnswerText As String, sTaxCode As String, sWarehouse As String, ByRef bFirstLine As Boolean, dHdrDiscPct As Double, bAdd As Boolean, oQuoteHeader As CIS_API.clsQuote, bTaxLiable As Boolean)
        Dim dLinePrice As Double, sOrdType, sQuoteNbr, sUniqueID, s As String, i, iCount, iCount2, iNew, iExtra, j As Integer
        Dim oLines As SAPbobsCOM.Document_Lines


        ValidateShipTo(oOrdr.CardCode, oOrdr.ShipToCode, sTaxCode, bTaxLiable)



        'split out quantity into lines of 1 and assign unique id
        sOrdType = oOrdr.UserFields.Fields.Item("U_JC1_OrdType").Value
        sQuoteNbr = oOrdr.UserFields.Fields.Item("U_JC1_CIS_Num").Value

        'Close out the onrite config
        dLinePrice = Math.Round(dConfigTotalPrice / dConfigTotalQty, 2)

        oLines = oOrdr.Lines

        iCount = 0
        If bAdd Then
            'First time so just add.
            BreakOutQty(oOrdr, dConfigTotalQty, dLinePrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscPct, bAdd, oQuoteHeader, bTaxLiable)

        Else
            'See if CIS and B1 match - Count up qty in B1
            For i = 0 To oLines.Count - 1

                oLines.SetCurrentLine(i)
                s = oLines.UserFields.Fields.Item("U_JC1_CIS_Id").Value.ToString.Trim
                If s = sConfigParent.Trim Then
                    iCount += 1

                End If

            Next

            If iCount = Math.Round(dConfigTotalQty, 4) Then

                'Just update the existing lines
                UpdateExistingLines(oOrdr, 1, dLinePrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscPct, bAdd, oQuoteHeader, bTaxLiable)


            ElseIf iCount > Math.Round(dConfigTotalQty, 4) Then

                'More lines in B1 than qty in CIS
                'Delete the extra lines
                iExtra = iCount - Math.Round(dConfigTotalQty, 4)
                For i = 1 To iExtra
                    DeleteOneLastLine(oOrdr, sConfigParent)
                Next


                'Update the existing lines 
                UpdateExistingLines(oOrdr, 1, dLinePrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscPct, bAdd, oQuoteHeader, bTaxLiable)


            ElseIf iCount < Math.Round(dConfigTotalQty, 4) Then

                'More qty in cis than lines in B1

                'Update the existing lines 
                UpdateExistingLines(oOrdr, 1, dLinePrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscPct, bAdd, oQuoteHeader, bTaxLiable)

                'Add new lines as needed
                iNew = Math.Round(dConfigTotalQty, 4) - iCount

                bFirstLine = False

                BreakOutQty(oOrdr, iNew, dLinePrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscPct, bAdd, oQuoteHeader, bTaxLiable)

            End If



        End If


        'Do While oOrdr.Lines.Count > 1
        '    oOrdr.Lines.SetCurrentLine(oOrdr.Lines.Count - 1)
        '    oOrdr.Lines.Delete()
        'Loop
        'oOrdr.Lines.SetCurrentLine(0)
        'oOrdr.Lines.Delete()


    End Sub
    Private Sub DeleteOneLastLine(oOrdr As SAPbobsCOM.Documents, sConfigParent As String)
        Dim j As Integer


        For j = oOrdr.Lines.Count - 1 To 0 Step -1

            oOrdr.Lines.SetCurrentLine(j)
            If oOrdr.Lines.UserFields.Fields.Item("U_JC1_CIS_Id").Value.ToString.Trim = sConfigParent.Trim Then
                oOrdr.Lines.Delete()
                Exit Sub

            End If

        Next


    End Sub
    Private Sub UpdateExistingLines(oOrdr As SAPbobsCOM.Documents, dQty As Double, dPrice As Double, sConfigItemCode As String, sConfigParent As String, sAnswerText As String, sTaxCode As String, sWarehouse As String, ByRef bFirstLine As Boolean, dHdrDiscPct As Double, bAdd As Boolean, oQuoteHeader As CIS_API.clsQuote, bTaxable As Boolean)
        Dim oLines As SAPbobsCOM.Document_Lines, i As Integer



        For i = 0 To oOrdr.Lines.Count - 1
            oOrdr.Lines.SetCurrentLine(i)
            If oOrdr.Lines.UserFields.Fields.Item("U_JC1_CIS_Id").Value.ToString.Trim = sConfigParent.Trim Then

                'oOrdr, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, oProductListPartAggregate.Quantity, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct)

                UpdateLineFields(oOrdr, sConfigItemCode, "", dQty, dPrice, sConfigParent, sTaxCode, sWarehouse, 100, "", bTaxable, dHdrDiscPct, "", "", "", oQuoteHeader)

            End If


        Next


    End Sub
    Private Sub BreakOutQtySL(oOrderSL As Jayrock.Json.JsonObject, dQty As Double, dLinePrice As Double, sConfigItemCode As String, sConfigParent As String, sAnswerText As String, sTaxCode As String, sWarehouse As String, ByRef bFirstLine As Boolean, dHdrDiscPct As Double, bAdd As Boolean, oQuoteHeader As CIS_API.clsQuote, bTaxable As Boolean)
        Dim sOrdType, sQuoteNbr, sUniqueID As String, i As Integer
        Dim newline As Jayrock.Json.JsonObject


        For i = 1 To dQty

            AddOneLineSL(oOrderSL, newline, bFirstLine, sConfigItemCode, "", 1, dLinePrice, sConfigParent, sTaxCode, sWarehouse, 100, sAnswerText, bTaxable, dHdrDiscPct, "", "", "", oQuoteHeader)

        Next

    End Sub
    Private Sub BreakOutQty(oOrdr As SAPbobsCOM.Documents, dQty As Double, dLinePrice As Double, sConfigItemCode As String, sConfigParent As String, sAnswerText As String, sTaxCode As String, sWarehouse As String, ByRef bFirstLine As Boolean, dHdrDiscPct As Double, bAdd As Boolean, oQuoteHeader As CIS_API.clsQuote, bTaxable As Boolean)
        Dim sOrdType, sQuoteNbr, sUniqueID As String, i As Integer


        For i = 1 To dQty

            AddOneLine(oOrdr, bFirstLine, sConfigItemCode, "", 1, dLinePrice, sConfigParent, sTaxCode, sWarehouse, 100, sAnswerText, bTaxable, dHdrDiscPct, "", "", "", oQuoteHeader)

        Next

    End Sub
    Private Sub HandleOnRiteCarton(oOrdr As SAPbobsCOM.Documents, sConfigItemCode As String, dConfigTotalQty As Double, ByRef sFactory As String, ByRef sCartonID As String, ByRef sSalesitem As String)
        Dim sComments As String, dtCarton As Date

        Try

            If IsNothing(sCartonID) Then
                sCartonID = ""
            End If

            If sCartonID.Trim <> "" Then
                Exit Sub
            End If

            'Set Factory and Carton ID

            If sConfigItemCode.Trim = "" Then
                Dim ex As New Exception("Generic Item not defined for this model.")
                Throw ex
            End If

            ClsB1CIS.GetItemDesc(oCompany, sConfigItemCode, sFactory, sSalesitem)
            oOrdr.UserFields.Fields.Item("U_JC1_Factory").Value = sFactory

            If sFactory.Trim = "" Then
                Dim ex As New Exception("Default Vendor not defined for Item: " & sConfigItemCode)
                Throw ex
            End If

            sComments = sFactory & " " & oOrdr.Comments
            oOrdr.Comments = Left(sComments, 254)

            sCartonID = HandleCartonID(sFactory, oOrdr.DocDate, dConfigTotalQty, dtCarton, True)
            oOrdr.UserFields.Fields.Item("U_JC1_Carton").Value = sCartonID
            oOrdr.UserFields.Fields.Item("U_CON_CartonShipdat").Value = dtCarton.ToString("yyyy-MM-dd")


        Catch ex As Exception
            Dim ex1 As New Exception("HandleOnRiteCarton " & ex.Message)
            Throw ex1

        End Try

    End Sub
    Private Sub UpdateOnriteFields(oOrdr As SAPbobsCOM.Documents, sQuoteID As String, oCIS_API As CIS_API.CIS_API4, oOCRD As SAPbobsCOM.BusinessPartners)
        Dim sCartonID, sConfirmation As String, sEmailFlag As String

        sCartonID = oOrdr.UserFields.Fields.Item("U_JC1_Carton").Value.ToString.Trim
        sConfirmation = oOrdr.UserFields.Fields.Item("U_JC1_UniqID").Value.ToString.Trim
        sEmailFlag = oOCRD.UserFields.Fields.Item("U_JC1_EmailConf").Value
        If sEmailFlag = "Y" Then
            sEmailFlag = "yes"
        Else
            sEmailFlag = "no"
        End If

        ClsB1CIS.UpdateCISFields(sCartonID, sConfirmation, sQuoteID, sEmailFlag.ToString, oCIS_API)

    End Sub
    Private Sub OrdrCommonFieldsSL(oQuoteHeader As CIS_API.clsQuote, ByRef oOrderJS As Jayrock.Json.JsonObject, bp As SAPB1.BusinessPartner, ByRef bQuoteChanged As Boolean, bAdd As Boolean, ByRef dDiscountPct As Double)
        Dim oEntry As CIS_API.DictionaryEntry
        Dim sShipType, sTranspCode, sOrderType, sIntlDirect, sCartonID As String, iContactCode As Integer, dDiscountAmt, dOrderTotal As Double
        Dim arBytes As Byte(), sFileName As String, sFullPath, sReceivedDate As String, dtReceived As Date, sCurrency As String
        Dim oClientFieldValues() As CIS_API.DictionaryEntry, oClientFieldValue As CIS_API.DictionaryEntry, sB1_UFieldName As String
        Dim iSlsPerId As Integer, s As String
        Dim DocumentLines, DocumentSpecialLines As Jayrock.Json.JsonArray


        oClientFieldValues = oQuoteHeader.ClientFieldValues

        Try

            oOrderJS = New Jayrock.Json.JsonObject
            oOrderJS.Add("CardCode", bp.CardCode)

            oOrderJS.Add("U_JC1_CIS_Num", oQuoteHeader.QuoteNumberBase)
            oOrderJS.Add("U_JC1_CIS_Id", oQuoteHeader.QuoteId.ToString)
            oOrderJS.Add("DocDate", Now.ToString("yyyy-MM-dd"))
            If UCase(sCompanyCustomized) = "ONRITE" Then
                If bAdd Then
                    oOrderJS.Add("DocDueDate", Now.ToString("yyyy-MM-dd"))
                    oOrderJS.Add("U_JC1_CConfPrt", "N")
                    oOrderJS.Add("U_JC1_FConfPrt", "N")

                End If
            Else 'standard handling                
                oOrderJS.Add("DocDueDate", oQuoteHeader.DeliveryDueDate.ToString("yyyy-MM-dd")) 'But Not for Onrite - see above
                oOrderJS.Add("Comments", Left(oQuoteHeader.Notes, 254))

            End If

            oOrderJS.Add("TransportationCode", "0")
            If sCompanyCustomized = "BOGEN" Then
                oOrderJS.Add("Confirmed", SAPbobsCOM.BoYesNoEnum.tNO.ToString)
            Else
                oOrderJS.Add("Confirmed", SAPbobsCOM.BoYesNoEnum.tYES.ToString)
            End If



            oOrderJS.Add("U_JC1_QNOTES", oQuoteHeader.Notes1) '
            oOrderJS.Add("U_JC1_ShortDesc", Left(oQuoteHeader.ShortDescription, 254))
            oOrderJS.Add("ShipToCode", oQuoteHeader.ShipName)
            'oOrderJS.Add("ShipToCode", oQuoteHeader.ShipCompany)
            oOrderJS.Add("NumAtCard", oQuoteHeader.ReferenceNumber)

            iSlsPerId = -1
            If UCase(sCompanyCustomized) = "RAZ" Or UCase(sCompanyCustomized) = "BOGEN" Then
                'RAZ/Bogen Customization 
                iSlsPerId = ClsB1CIS.GetSalesRep(oQuoteHeader.SalesrepUserId, oCompany)
            Else
                'Handle logic here if CIS passes name instead of CIS User ID
            End If
            oOrderJS.Add("SalesPersonCode", iSlsPerId)

            'Currency
            sCurrency = CISDLL.ClsB1CIS.GetB1Currency(oQuoteHeader.CurrencyLocale, oCompany)
            oOrderJS.Add("DocCurrency", sCurrency)

            'set contact person to default
            iContactCode = GetContactPersonCode(bp.CardCode, bp.ContactPerson, bp)
            If iContactCode <> -1 Then
                oOrderJS.Add("ContactPersonCode", iContactCode)
            End If

            sShipType = ""
            sReceivedDate = ""
            For Each oClientFieldValue In oQuoteHeader.ClientFieldValues 'oClientFieldValues

                sB1_UFieldName = "U_" & oClientFieldValue.Key.ToString.Trim
                Try
                    CallByName(oOrderJS, sB1_UFieldName, CallType.Set, oClientFieldValue.Value)
                    '    oOrdr.UserFields.Fields.Item(sB1_UFieldName).Value = oClientFieldValue.Value
                Catch ex As Exception
                End Try

                Select Case oClientFieldValue.Key.ToString.Trim
                    Case "shippingtype"
                        sShipType = oEntry.Value
                    Case "ordertype"
                        sOrderType = oEntry.Value
                    Case "IntlDirect"
                        sIntlDirect = oEntry.Value
                        'Case "cartonid"
                        'sCartonID = oEntry.Value
                    Case "receiveddate"
                        sReceivedDate = oEntry.Value
                End Select

            Next

            If 1 = 2 Then
                sShipType = "Fedex"
            End If



            If sShipType <> "" Then
                sTranspCode = GetTransportationCode(sShipType)
                If sTranspCode.Trim <> "" Then
                    oOrderJS("TransportationCode") = sTranspCode
                Else
                    Dim ex As New Exception("Shipping Type Not Found in Business One")
                    Throw ex
                End If
            Else
                oOrderJS("TransportationCode") = "-1"
            End If



            If sReceivedDate.Trim <> "" Then
                Try
                    dtReceived = CDate(sReceivedDate)
                    sReceivedDate = dtReceived.ToString("yyyy-MM-dd")
                    oOrderJS.Add("U_JC1_RcvdDt", sReceivedDate)
                Catch ex As Exception
                    Dim ex1 As New Exception("Invalid Received Date on quote!")
                    Throw ex1
                End Try
            End If


            dOrderTotal = oQuoteHeader.CustomerBasePriceNonTaxable + oQuoteHeader.CustomerBasePriceTaxable
            dDiscountAmt = oQuoteHeader.PreTaxAdjustmentTotal * -1
            If dDiscountAmt <> 0 Then
                dDiscountPct = dDiscountAmt / dOrderTotal
                dDiscountPct = Math.Round(dDiscountPct * 100, 3)

            Else
                dDiscountPct = oQuoteHeader.CustomerDiscount - 100
                If dDiscountPct < 0 Then
                    dDiscountPct = 0
                End If

            End If
            oOrderJS.Add("DiscountPercent", dDiscountPct)


            If UCase(sCompanyCustomized) = "BOGEN" Then

                For Each oClientFieldValue In oClientFieldValues
                    Select Case oClientFieldValue.Key
                        Case "PurchaseOrder"
                            oOrderJS("NumAtCard") = oClientFieldValue.Value
                        Case "CustomerReference"
                            oOrderJS.Add("U_V33_CUST_REF", oClientFieldValue.Value)
                        Case "NCESSchoolID"
                            oOrderJS.Add("U_BGN_ORD_SCH_ID", oClientFieldValue.Value)
                        Case "SchoolName"
                            oOrderJS.Add("U_BGN_ORD_SCH_NM", oClientFieldValue.Value)
                        Case "StateSchoolID"
                            oOrderJS.Add("U_BGN_ORD_SCH_STID", oClientFieldValue.Value)
                        Case "SchoolAddress1"
                            oOrderJS.Add("U_BGN_ORD_SCH_ADDR1", oClientFieldValue.Value)
                        Case "SchoolAddress2"
                            oOrderJS.Add("U_BGN_ORD_SCH_ADDR2", oClientFieldValue.Value)
                        Case "SchoolCity"
                            oOrderJS.Add("U_BGN_ORD_SCH_CTY", oClientFieldValue.Value)
                        Case "SchoolPostalCode"
                            oOrderJS.Add("U_BGN_ORD_SCH_ZIPCD", oClientFieldValue.Value)
                        Case "SchoolCounty"
                            oOrderJS.Add("U_BGN_ORD_SCH_CNTY", oClientFieldValue.Value)
                        Case "SchoolCountry"
                            oOrderJS.Add("U_BGN_ORD_SCH_CNTRY", oClientFieldValue.Value)
                        Case "SchoolPhone"
                            oOrderJS.Add("U_BGN_ORD_SCH_PHN_NUM", oClientFieldValue.Value)
                        Case "SchoolContact"
                            oOrderJS.Add("U_BGN_ORD_SCH_CONTACT", oClientFieldValue.Value)

                    End Select


                Next


                oOrderJS.Add("U_V33_ORDR_TAKER", "CIS")
                oOrderJS.Add("U_V33_CSR_HOLD2", SAPbobsCOM.BoYesNoEnum.tYES.ToString)
                oOrderJS.Add("U_BGN_SO_CNTCT_TYPE", "CIS")
                oOrderJS.Add("U_V33_SO_TYPE", "Finished Goods")

                'oOrderJS("DiscountPercent") - SHOULD ALREADY BE CORRECT





            ElseIf UCase(sCompanyCustomized) = "ONRITE" And bServiceLayer = False Then

                If bAdd = True Then
                    oOrderJS.Add("U_JC1_UniqID", GetUniqueID(sOrderType.Trim))
                    oOrderJS.Add("U_JC1_OrdType", sOrderType)
                    oOrderJS.Add("U_CON_OrdKeyer", GetUserName(oQuoteHeader.QuoteCreatorUName))
                    oOrderJS.Add("Confirmed", SAPbobsCOM.BoYesNoEnum.tNO.ToString)
                End If


                If sShipType = "" Then

                    Dim ex As New Exception("Shipping Type Required")
                    Throw ex
                End If

                s = Left(oOrderJS("U_JC1_ShortDesc"), 30)
                oOrderJS.Add("U_JC1_EndCust", s)


                If Len(sIntlDirect) > 0 Then
                    sIntlDirect = Left(sIntlDirect, 1)
                Else
                    sIntlDirect = ""
                End If
                Try
                    oOrderJS.Add("U_JC1_IntlDirect", Left(sIntlDirect, 1))
                Catch ex As Exception

                End Try



                oOrderJS.Add("PickRemark", Left(oQuoteHeader.Notes, 254))

                oOrderJS.Add("U_CON_ShippingNt", oQuoteHeader.Notes & "'" & oQuoteHeader.Notes1)

                oOrderJS.Add("U_CON_Stock", "N")

                If oOrderJS("NumAtCard.Trim").TRIM = "" Then
                    oOrderJS("NumAtCard") = "CUSTOM"
                End If

                oOrderJS("DiscountPercent") = 0
            End If


            DocumentLines = New Jayrock.Json.JsonArray
            oOrderJS.Add("DocumentLines", DocumentLines)
            DocumentSpecialLines = New Jayrock.Json.JsonArray
            oOrderJS.Add("DocumentSpecialLines", DocumentSpecialLines)

        Catch ex As Exception
            Dim ex1 As New Exception("OrdrCommonFields: " & ex.Message)
            Throw ex1

        End Try

    End Sub
    Private Sub OrdrCommonFields(oQuoteHeader As CIS_API.clsQuote, oOrdr As SAPbobsCOM.Documents, oOcrd As SAPbobsCOM.BusinessPartners, ByRef bQuoteChanged As Boolean, bAdd As Boolean, ByRef dDiscountPct As Double)
        Dim oEntry As CIS_API.DictionaryEntry
        Dim sShipType, sTranspCode, sOrderType, sIntlDirect, sCartonID As String, iContactCode As Integer, dDiscountAmt, dOrderTotal As Double
        Dim arBytes As Byte(), sFileName As String, sFullPath, sReceivedDate As String, dtReceived As Date, sCurrency As String
        Dim oClientFieldValues() As CIS_API.DictionaryEntry, oClientFieldValue As CIS_API.DictionaryEntry, sB1_UFieldName As String
        Dim iSlsPerId As Integer


        oClientFieldValues = oQuoteHeader.ClientFieldValues
        oOrdr.CardCode = oOcrd.CardCode

        Try

            oOrdr.UserFields.Fields.Item("U_JC1_CIS_Num").Value = oQuoteHeader.QuoteNumberBase '
            oOrdr.UserFields.Fields.Item("U_JC1_CIS_Id").Value = oQuoteHeader.QuoteId.ToString '
            If UCase(sCompanyCustomized) = "ONRITE" Then
                If bAdd Then
                    oOrdr.DocDate = Now.ToString("yyyy-MM-dd")
                    oOrdr.DocDueDate = oOrdr.DocDate
                    oOrdr.UserFields.Fields.Item("U_JC1_CConfPrt").Value = "N" '
                    oOrdr.UserFields.Fields.Item("U_JC1_FConfPrt").Value = "N" '
                End If
            Else 'standard handling
                oOrdr.DocDate = Now.ToString("yyyy-MM-dd")
                oOrdr.Comments = Left(oQuoteHeader.Notes, 254)
                oOrdr.DocDueDate = oQuoteHeader.DeliveryDueDate 'But Not for Onrite - see above
            End If

            For Each oClientFieldValue In oClientFieldValues
                sB1_UFieldName = "U_" & oClientFieldValue.Key.ToString.Trim
                Try
                    oOrdr.UserFields.Fields.Item(sB1_UFieldName).Value = oClientFieldValue.Value
                Catch
                End Try
            Next


            oOrdr.UserFields.Fields.Item("U_JC1_QNOTES").Value = oQuoteHeader.Notes1 '
            oOrdr.UserFields.Fields.Item("U_JC1_ShortDesc").Value = Left(oQuoteHeader.ShortDescription, 254) '


            oOrdr.ShipToCode = oQuoteHeader.ShipName

            oOrdr.NumAtCard = oQuoteHeader.ReferenceNumber

            If UCase(sCompanyCustomized) = "RAZ" Then
                iSlsPerId = ClsB1CIS.GetSalesRep(oQuoteHeader.SalesrepUserId, oCompany)
                If iSlsPerId > 0 Then
                    oOrdr.SalesPersonCode = iSlsPerId
                End If
            Else
                'Handle logic here if CIS passes name instead of CIS User ID
            End If



            'Currency
            sCurrency = CISDLL.ClsB1CIS.GetB1Currency(oQuoteHeader.CurrencyLocale, oCompany)
            If sCurrency.Trim <> "" Then
                oOrdr.DocCurrency = sCurrency
            End If

            'set contact person to default
            iContactCode = GetContactPersonCode(oOcrd.CardCode, oOcrd.ContactPerson)
            If iContactCode <> -1 Then
                oOrdr.ContactPersonCode = iContactCode
            End If

            sShipType = ""
            sReceivedDate = ""
            For Each oEntry In oQuoteHeader.ClientFieldValues
                Select Case oEntry.Key
                    Case "shippingtype"
                        sShipType = oEntry.Value
                    Case "ordertype"
                        sOrderType = oEntry.Value
                    Case "IntlDirect"
                        sIntlDirect = oEntry.Value
                        'Case "cartonid"
                        'sCartonID = oEntry.Value
                    Case "receiveddate"
                        sReceivedDate = oEntry.Value

                End Select
            Next

            If sShipType <> "" Then
                sTranspCode = GetTransportationCode(sShipType)
                If sTranspCode.Trim <> "" Then
                    oOrdr.TransportationCode = sTranspCode
                Else
                    Dim ex As New Exception("Shipping Type Not Found in Business One")
                    Throw ex
                End If
            End If


            If sReceivedDate.Trim <> "" Then
                Try
                    dtReceived = CDate(sReceivedDate)
                    sReceivedDate = dtReceived.ToString("yyyy-MM-dd")
                    oOrdr.UserFields.Fields.Item("U_JC1_RcvdDt").Value = sReceivedDate '
                Catch ex As Exception
                    Dim ex1 As New Exception("Invalid Received Date on quote!")
                    Throw ex1
                End Try

            End If

            dOrderTotal = oQuoteHeader.CustomerBasePriceNonTaxable + oQuoteHeader.CustomerBasePriceTaxable
            dDiscountAmt = oQuoteHeader.PreTaxAdjustmentTotal * -1
            If dDiscountAmt <> 0 Then
                dDiscountPct = dDiscountAmt / dOrderTotal
                dDiscountPct = Math.Round(dDiscountPct * 100, 3)

            Else
                dDiscountPct = oQuoteHeader.CustomerDiscount - 100
                If dDiscountPct < 0 Then
                    dDiscountPct = 0
                End If
                oOrdr.DiscountPercent = dDiscountPct
            End If


            If UCase(sCompanyCustomized) = "ONRITE" Then

                If bAdd = True Then
                    oOrdr.UserFields.Fields.Item("U_JC1_UniqID").Value = GetUniqueID(sOrderType.Trim)
                    oOrdr.UserFields.Fields.Item("U_JC1_OrdType").Value = sOrderType
                    oOrdr.UserFields.Fields.Item("U_CON_OrdKeyer").Value = GetUserName(oQuoteHeader.QuoteCreatorUName)
                    oOrdr.Confirmed = SAPbobsCOM.BoYesNoEnum.tNO
                End If


                If sShipType = "" Then

                    Dim ex As New Exception("Shipping Type Required")
                    Throw ex
                End If

                oOrdr.UserFields.Fields.Item("U_JC1_EndCust").Value = Left(oOrdr.UserFields.Fields.Item("U_JC1_ShortDesc").Value, 30)


                If Len(sIntlDirect) > 0 Then
                    sIntlDirect = Left(sIntlDirect, 1)
                Else
                    sIntlDirect = ""
                End If
                Try
                    oOrdr.UserFields.Fields.Item("U_JC1_IntlDirect").Value = Left(sIntlDirect, 1)
                Catch ex As Exception

                End Try



                oOrdr.PickRemark = Left(oQuoteHeader.Notes, 254)

                oOrdr.UserFields.Fields.Item("U_CON_ShippingNt").Value = oQuoteHeader.Notes & "'" & oQuoteHeader.Notes1



                oOrdr.UserFields.Fields.Item("U_CON_Stock").Value = "N"

                If oOrdr.NumAtCard.Trim = "" Then
                    oOrdr.NumAtCard = "CUSTOM"
                End If

                oOrdr.DiscountPercent = 0
            Else

                oOrdr.DiscountPercent = dDiscountPct
            End If


        Catch ex As Exception
            Dim ex1 As New Exception("OrdrCommonFields: " & ex.Message)
            Throw ex1

        End Try

    End Sub
    Private Function TestShipType(oQuoteHeader As CIS_API.clsQuote)
        Dim sshiptype, sOrderType, sIntlDirect As String
        Dim oEntry As CIS_API.DictionaryEntry


        sshiptype = ""
        For Each oEntry In oQuoteHeader.ClientFieldValues
            Select Case oEntry.Key
                Case "shippingtype"
                    sshiptype = oEntry.Value
                Case "ordertype"
                    sOrderType = oEntry.Value
                Case "IntlDirect"
                    sIntlDirect = oEntry.Value
                    'Case "cartonid"
                    'sCartonID = oEntry.Value

            End Select
        Next

        If UCase(sCompanyCustomized) = "ONRITE" Then

            If sshiptype = "" Then

                Dim ex As New Exception("Shipping Type Required")
                Throw ex
            End If

        End If



        sshiptype = sshiptype

    End Function

    Private Function GetUserName(sUserCode As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String

        sSQL = "Select ""U_NAME"" from ""OUSR"" Where ""USER_CODE"" = '" & sUserCode & "'"
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        rs.DoQuery(sSQL)

        If rs.RecordCount > 0 = True Then
            Return rs.Fields.Item(0).Value.ToString.Trim
        Else
            Return sUserCode & " Not Found"
        End If


    End Function

    Private Function GetUniqueID(sOrderType) As String
        Dim oUserTable As SAPbobsCOM.UserTable, bFound As Boolean
        Dim i, iret, ierr As Integer, s, serr, sUniqueID As String


        Try



            oUserTable = oCompany.UserTables.Item("CON_CIS_CONFIRM")
            bFound = oUserTable.GetByKey(sOrderType)
            If bFound = False Then
                Dim ex As New Exception("No Confirmation Number Series found for Order Type: " & sOrderType)
                Throw ex
            End If

            s = oUserTable.UserFields.Fields.Item("U_Seq_Nbr").Value

            i = CInt(s)

            i += 1

            s = i.ToString

            If s.Length <= 5 Then
                s = Microsoft.VisualBasic.Format(i, "000000")
            End If

            oUserTable.UserFields.Fields.Item("U_Seq_Nbr").Value = s

            iret = oUserTable.Update()
            If iret <> 0 Then
                oCompany.GetLastError(ierr, serr)
                Dim ex As New Exception(serr)
                Throw ex
            End If

            '

            sUniqueID = sOrderType.trim & s.Trim

            Return sUniqueID

        Catch ex As Exception
            Throw ex

        End Try

    End Function
    Private Function GetTransportationCode(sName As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sCode As String

        sCode = ""
        Try

            If bServiceLayer Then
                sCode = currentOdataService.GetBusinessShippingCode(sName)
            Else

                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

                sSQL = "Select ""TrnspCode"" from oshp where ""TrnspName"" = '" & sName & "'"
                rs.DoQuery(sSQL)
                If rs.RecordCount > 0 Then
                    sCode = rs.Fields.Item(0).Value
                End If

            End If


            Return sCode.Trim

        Catch ex As Exception

            Dim ex1 As New Exception("GetTransportationCode: " & ex.Message)
            Throw ex1

        End Try

    End Function

    Private Sub HandleOneLineConfig(oOrdr As SAPbobsCOM.Documents, oProducListConfig As CIS_API.clsProductListConfig, ByRef bFirstLine As Boolean, sItemName As String, sItemDescription As String, dBaseCost As Double, sTaxCode As String, sWarehouse As String, sAnswerText As String, dHdrDiscPct As Double, oQuoteHeader As CIS_API.clsQuote)
        Dim dAdjustment As Double, blinefound As Boolean

        dAdjustment = oProducListConfig.ItemAdjustmentPercent

        blinefound = SetCurrentLine(oOrdr.Lines, oProducListConfig.QuoteProductId)

        If blinefound Then
            UpdateLineFields(oOrdr, sItemName, sItemDescription, oProducListConfig.Quantity, dBaseCost, oProducListConfig.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, sAnswerText, oProducListConfig.Taxable, dHdrDiscPct, "", "", "", oQuoteHeader)
        Else
            AddOneLine(oOrdr, bFirstLine, sItemName, sItemDescription, oProducListConfig.Quantity, dBaseCost, oProducListConfig.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, sAnswerText, oProducListConfig.Taxable, dHdrDiscPct, "", "", "", oQuoteHeader)
        End If

    End Sub
    Private Sub HandleOneLineAggregateSL(oOrderSL As Jayrock.Json.JsonObject, ByRef oThisLine As Jayrock.Json.JsonObject, oProductListPartAggregate As CIS_API.clsProductListPartAggregate, ByRef bFirstLine As Boolean, sTaxCode As String, sWarehouse As String, dHdrDiscPct As Double, oQuoteHeader As CIS_API.clsQuote)
        Dim dAdjustment As Double, blinefound As Boolean

        dAdjustment = oProductListPartAggregate.ItemAdjustmentPercent

        blinefound = SetCurrentLineSL(oOrderSL, oProductListPartAggregate.QuoteProductId, oThisLine)

        If blinefound Then
            UpdateLineFieldsSL(oOrderSL, oThisLine, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, oProductListPartAggregate.Quantity, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, "", "", "", oQuoteHeader)
        Else

            AddOneLineSL(oOrderSL, oThisLine, bFirstLine, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, oProductListPartAggregate.Quantity, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, "", "", "", oQuoteHeader)
        End If

    End Sub
    Private Sub HandleOneLineAggregate(oOrdr As SAPbobsCOM.Documents, oProductListPartAggregate As CIS_API.clsProductListPartAggregate, ByRef bFirstLine As Boolean, sTaxCode As String, sWarehouse As String, dHdrDiscPct As Double, oQuoteHeader As CIS_API.clsQuote)
        Dim dAdjustment As Double, blinefound As Boolean

        dAdjustment = oProductListPartAggregate.ItemAdjustmentPercent

        blinefound = SetCurrentLine(oOrdr.Lines, oProductListPartAggregate.QuoteProductId)

        If blinefound Then
            UpdateLineFields(oOrdr, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, oProductListPartAggregate.Quantity, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, "", "", "", oQuoteHeader)
        Else

            AddOneLine(oOrdr, bFirstLine, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, oProductListPartAggregate.Quantity, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, "", "", "", oQuoteHeader)
        End If

    End Sub
    Private Sub ExpandItemsSL(oOrderSL As Jayrock.Json.JsonObject, oProducListConfig As CIS_API.clsProductListConfig, ByRef bFirstLine As Boolean, sTaxCode As String, sWarehouse As String, ByRef sFactory As String, oQuoteHeader As CIS_API.clsQuote)

        Dim dAdjustment, dUprice As Double, i As Integer, sb As StringBuilder
        Dim dt As DataTable
        Dim oCIS_API As CIS_API.CIS_API4, oConfigResponse As CIS_API.clsGetProductListResponse
        '
        Dim oProductList As CIS_API.clsProductList, oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListAggregate As CIS_API.clsProductListPartAggregate
        Dim oProducListCustomPart As CIS_API.clsProductListPartCustom
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProducListQuestionPart As CIS_API.clsProductListPartQuestion, dPrice As Double
        Dim oProductListPartQuestion As CIS_API.clsProductListPartQuestion
        Dim oMaterial As clsPPSOne.clsMaterial, oCAnswerText As CIS_API.CAnswerText
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim sItemCode, s As String, dQuantity As Double
        Dim newline As SAPB1.DocumentLine


        Try

            i = 0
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
                                        i = i + 1
                                        HandleOneExpandedLineSL(oOrderSL, oProductListPartAggregate, bFirstLine, sTaxCode, sWarehouse, oProducListConfig.Quantity, i, sFactory, 0, oQuoteHeader)


                                    Catch ex As Exception
                                        s = ex.Message
                                        Throw ex

                                    End Try
                                Case CIS_API.ProductListItemType.QUESTIONPART_TYPE

                                    oProducListQuestionPart = oProductListItem2
                                    If oProducListQuestionPart.QuestionIDTag = "NAME" Then

                                        s = oProducListQuestionPart.Answers(0).Description

                                        AddOneTextLineSL(oOrderSL, s)


                                    End If



                            End Select
Next_Expanded_Item:




                        Next


                End Select

            Next

        Catch ex As Exception
            Dim ex1 As New Exception("Error in ExpandItems: " & ex.Message)
            Throw ex1

        End Try
    End Sub
    Private Sub HandleOneExpandedLineSL(oOrderSL As Jayrock.Json.JsonObject, oProductListPartAggregate As CIS_API.clsProductListPartAggregate, ByRef bFirstLine As Boolean, sTaxCode As String, sWarehouse As String, dQty As Decimal, iQuoteLine As Integer, ByRef sFactory As String, dHdrDiscPct As Double, oQuoteHeader As CIS_API.clsQuote)
        Dim dAdjustment As Double, sComments As String, i As Integer, sUniqueID, sOrdType, sQuoteNbr, sCartonID, sSalesItem As String
        Dim newline As Jayrock.Json.JsonObject

        dAdjustment = oProductListPartAggregate.ItemAdjustmentPercent

        'Special Handling for OnRite
        If UCase(sCompanyCustomized) = "ONRITE" Then

            If bFirstLine = True Then
                ClsB1CIS.GetItemDesc(currentOdataService, oProductListPartAggregate.ItemName, sFactory, sSalesItem)
                If sSalesItem.Trim <> "Y" Then
                    'Skip this - onrite only needs the first item which is a sales item
                    Exit Sub
                End If


                'If sFactory.Trim = "" Then
                '    Dim ex As New Exception("Default Vendor not defined for Item: " & oProductListPartAggregate.ItemName)
                '    Throw ex
                'End If

                'split out quantity into lines of 1 and assign unique id
                sOrdType = oOrderSL("U_JC1_OrdType")
                sQuoteNbr = oOrderSL("U_JC1_CIS_Num")
                For i = 1 To dQty
                    sUniqueID = sOrdType.Trim & "-" & sQuoteNbr.Trim & "-" & i.ToString("D3")
                    AddOneLineSL(oOrderSL, newline, bFirstLine, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, 1, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, sUniqueID, sCartonID, "", oQuoteHeader)
                Next
            Else
                'For OnRite only the first line of the quote gets put on the B1 Order. The rest are ommitted
            End If

        Else
            'Regular Handling - all qty on one line
            AddOneLineSL(oOrderSL, newline, bFirstLine, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, oProductListPartAggregate.Quantity, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, "", "", "", oQuoteHeader)

        End If

    End Sub
    Private Sub ExpandItems(oOrdr As SAPbobsCOM.Documents, oProducListConfig As CIS_API.clsProductListConfig, ByRef bFirstLine As Boolean, sTaxCode As String, sWarehouse As String, ByRef sFactory As String, oQuoteHeader As CIS_API.clsQuote)

        Dim dAdjustment, dUprice As Double, i As Integer, sb As StringBuilder
        Dim dt As DataTable
        Dim oCIS_API As CIS_API.CIS_API4, oConfigResponse As CIS_API.clsGetProductListResponse
        '
        Dim oProductList As CIS_API.clsProductList, oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListAggregate As CIS_API.clsProductListPartAggregate
        Dim oProducListCustomPart As CIS_API.clsProductListPartCustom
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProducListQuestionPart As CIS_API.clsProductListPartQuestion, dPrice As Double
        Dim oProductListPartQuestion As CIS_API.clsProductListPartQuestion
        Dim oMaterial As clsPPSOne.clsMaterial, oCAnswerText As CIS_API.CAnswerText
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim sItemCode, s As String, dQuantity As Double

        Try

            i = 0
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
                                        i = i + 1
                                        HandleOneExpandedLine(oOrdr, oProductListPartAggregate, bFirstLine, sTaxCode, sWarehouse, oProducListConfig.Quantity, i, sFactory, 0, oQuoteHeader)

                                        'If bFirstAdd = True Then
                                        '    bFirstAdd = False
                                        'Else
                                        '    iCurrentRow = oMatrix.RowCount
                                        '    'oMatrix.AddRow(1, iCurrentRow)
                                        '    'iCurrentRow += 1
                                        'End If


                                        'oCol = oMatrix.Columns.Item("1")
                                        'oEdit = oCol.Cells.Item(iCurrentRow).Specific
                                        'oEdit.Value = sItemCode

                                        'oCol = oMatrix.Columns.Item("11")
                                        'oEdit = oCol.Cells.Item(iCurrentRow).Specific
                                        'oEdit.Value = dQuantity.ToString

                                        'oCol = oMatrix.Columns.Item("14")
                                        'oCol.Cells.Item(iCurrentRow).Click()
                                        ''oEdit = oCol.Cells.Item(iCurrentRow).Specific
                                        ''oEdit.Value = oMaterial.Price

                                    Catch ex As Exception
                                        s = ex.Message
                                        Throw ex

                                    End Try



                            End Select
Next_Expanded_Item:




                        Next


                End Select

            Next

        Catch ex As Exception
            Dim ex1 As New Exception("Error in ExpandItems: " & ex.Message)
            Throw ex1

        End Try
    End Sub
    Private Sub HandleOneExpandedLine(oOrdr As SAPbobsCOM.Documents, oProductListPartAggregate As CIS_API.clsProductListPartAggregate, ByRef bFirstLine As Boolean, sTaxCode As String, sWarehouse As String, dQty As Decimal, iQuoteLine As Integer, ByRef sFactory As String, dHdrDiscPct As Double, oQuoteHeader As CIS_API.clsQuote)
        Dim dAdjustment As Double, sComments As String, i As Integer, sUniqueID, sOrdType, sQuoteNbr, sCartonID, sSalesItem As String

        dAdjustment = oProductListPartAggregate.ItemAdjustmentPercent

        'Special Handling for OnRite
        If UCase(sCompanyCustomized) = "ONRITE" Then

            If bFirstLine = True Then
                ClsB1CIS.GetItemDesc(oCompany, oProductListPartAggregate.ItemName, sFactory, sSalesItem)
                If sSalesItem.Trim <> "Y" Then
                    'Skip this - onrite only needs the first item which is a sales item
                    Exit Sub
                End If


                'If sFactory.Trim = "" Then
                '    Dim ex As New Exception("Default Vendor not defined for Item: " & oProductListPartAggregate.ItemName)
                '    Throw ex
                'End If

                'split out quantity into lines of 1 and assign unique id
                sOrdType = oOrdr.UserFields.Fields.Item("U_JC1_OrdType").Value
                sQuoteNbr = oOrdr.UserFields.Fields.Item("U_JC1_CIS_Num").Value
                For i = 1 To dQty
                    sUniqueID = sOrdType.Trim & "-" & sQuoteNbr.Trim & "-" & i.ToString("D3")
                    AddOneLine(oOrdr, bFirstLine, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, 1, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, sUniqueID, sCartonID, "", oQuoteHeader)
                Next
            Else
                'For OnRite only the first line of the quote gets put on the B1 Order. The rest are ommitted
            End If

        Else
            'Regular Handling - all qty on one line
            AddOneLine(oOrdr, bFirstLine, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, oProductListPartAggregate.Quantity, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, "", "", "", oQuoteHeader)

        End If

    End Sub
    Private Function HandleCartonID(sFactory As String, dDocDate As Date, dQty As Double, ByRef dtCarton As Date, bIncrementOrders As Boolean) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL, sCode As String, iOrders, iUnits, iNumber As Integer

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "Select Top 1 Code, U_CON_DATE, U_CON_Orders,U_CON_Units,U_CON_Number  from [@CON_CIS_CARTON] Where U_CON_Factory = '" & sFactory & "'"
        sSQL &= " order by Convert(Int,U_CON_Year) desc, Convert(Int,U_CON_Week) desc, U_CON_DATE desc, Code Desc"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then

            sCode = rs.Fields.Item(0).Value
            dtCarton = rs.Fields.Item(1).Value
            iOrders = rs.Fields.Item(2).Value
            iUnits = rs.Fields.Item(3).Value
            iNumber = rs.Fields.Item(4).Value

            'If dtDate = dDocDate Then 'already a carton for today for this factory
            'Update this carton 
            If bIncrementOrders = True Then
                iOrders += 1
            End If
            iUnits = iUnits + CInt(dQty)

            'Else
            '    'Create a Carton for today
            '    sCode = InsertNewCarton(dDocDate, sFactory, 1, CInt(dQty), iNumber + 1)
            'End If

        Else
            Dim ex As New Exception("Carton does not exist for factory " & sFactory)
            Throw ex
            'Create the First Carton for This Factory
            'sCode = InsertNewCarton(dDocDate, sFactory, 1, CInt(dQty), 1)

        End If

        Return sCode


    End Function
    Private Function InsertNewCarton(dDocDate As Date, sFactory As String, iOrders As Integer, iUnits As Integer, iNumber As Integer) As String

        Dim sSQL, sCode As String, rs As SAPbobsCOM.Recordset, iWeekOfYear, iYear As Integer

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sCode = GetCode1("[@CON_CIS_CARTON]")

        iYear = DatePart(DateInterval.Year, dDocDate)
        iWeekOfYear = DatePart(DateInterval.WeekOfYear, dDocDate)

        sSQL = "INSERT INTO [@CON_CIS_CARTON]"
        sSQL &= "           ([Code]"
        sSQL &= "           ,[Name]"
        sSQL &= "           ,[U_CON_DATE]"
        sSQL &= "           ,[U_CON_Factory]"
        sSQL &= "           ,[U_CON_Year]"
        sSQL &= "           ,[U_CON_Week]"
        sSQL &= "           ,[U_CON_Number]"
        'sSQL &= "           ,[U_CON_Notes]"
        sSQL &= "           ,[U_CON_Orders]"
        sSQL &= "           ,[U_CON_Units])"
        sSQL &= "     VALUES"
        sSQL &= "           ('" & sCode
        sSQL &= "           ','" & sCode
        sSQL &= "           ','" & dDocDate.ToString("yyyy-MM-dd")
        sSQL &= "           ','" & sFactory
        sSQL &= "           '," & iYear.ToString
        sSQL &= "           ," & iWeekOfYear.ToString
        sSQL &= "           ," & iNumber.ToString
        'sSQL &= "           ,<U_CON_Notes, nvarchar(40),>"
        sSQL &= "           ," & iOrders.ToString
        sSQL &= "           ," & iUnits.ToString & ")"



        rs.DoQuery(sSQL)

        Return sCode


    End Function
    Private Sub UpdateCarton(sCode As String)
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, iWeekOfYear, iYear As Integer
        Dim iOrders As Integer, iUnits As Integer

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


        sSQL = "Select isnull(count(*),0) from ordr  with(NOLOCK)  where ordr.U_JC1_Carton = '" & sCode & "'"
        rs.DoQuery(sSQL)
        iOrders = rs.Fields.Item(0).Value

        sSQL = "select isnull(Sum(Quantity),0) from rdr1  with(NOLOCK) where rdr1.U_JC1_Carton = '" & sCode & "'"
        rs.DoQuery(sSQL)
        iUnits = rs.Fields.Item(0).Value



        sSQL = "UPDATE [@CON_CIS_CARTON]"
        sSQL &= " SET "
        sSQL &= "       [U_CON_Orders] = " & iOrders.ToString
        sSQL &= "       ,[U_CON_Units] = " & iUnits.ToString
        sSQL &= "  WHERE Code = '" & sCode & "'"

        rs.DoQuery(sSQL)

    End Sub


    Private Function GetCode1(ByVal sTableName As String) As String
        Dim oRecSet As SAPbobsCOM.Recordset, sCode As String
        Dim sQuery, sGetCode As String, icode As Integer

        oRecSet = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sQuery = "SELECT Top 1 Code FROM " & sTableName + " ORDER BY Convert(Int,Code) desc"
        oRecSet.DoQuery(sQuery)
        If Not oRecSet.EoF Then
            icode = Convert.ToInt32(oRecSet.Fields.Item(0).Value.ToString()) + 1
        Else
            icode = "10000000"
        End If

        Return icode.ToString("D8")

    End Function
    Private Sub AddOneLineSL(oOrderJS As Jayrock.Json.JsonObject, ByRef newLine As Jayrock.Json.JsonObject, ByRef bFirstLine As Boolean, sItemCode As String, sLineDescription As String, dQty As Double, dPrice As Double, iQuoteProductID As Integer, sTaxCode As String, sWarehouse As String, dAdjustment As Double, sAnswerText As String, bTaxable As Boolean, dDiscountPct As Double, sUniqueID As String, sCartonID As String, sSmartPart As String, oQuoteHeader As CIS_API.clsQuote)
        Dim DocumentLines As Jayrock.Json.JsonArray

        Try


            If sItemCode.Trim = "" Then
                Dim ex As New Exception("Blank Item Code!")
                Throw ex
            End If

            newLine = New Jayrock.Json.JsonObject


            'If bFirstLine = True Then
            '    bFirstLine = False
            'Else
            '    oOrdr.Lines.Add()
            'End If

            'oOrdr.Lines.SetCurrentLine(oOrdr.Lines.Count - 1)

            UpdateLineFieldsSL(oOrderJS, newLine, sItemCode, sLineDescription, dQty, dPrice, iQuoteProductID, sTaxCode, sWarehouse, dAdjustment, sAnswerText, bTaxable, dDiscountPct, sUniqueID, sCartonID, sSmartPart, oQuoteHeader)


            DocumentLines = oOrderJS("DocumentLines")

            DocumentLines.Add(newLine)

        Catch ex As Exception

            Dim ex1 As New Exception("Error in AddOneLineSL: " & ex.Message & " " & sItemCode)
            Throw ex

        End Try


    End Sub
    Private Sub AddOneTextLineSL(oOrderSL As Jayrock.Json.JsonObject, sText As String)
        Dim newTextLine As Jayrock.Json.JsonObject
        Dim DocumentSpecialLines As Jayrock.Json.JsonArray

        If bAddTextLine = False Then
            Exit Sub
        End If


        newTextLine = New Jayrock.Json.JsonObject
        DocumentSpecialLines = oOrderSL("DocumentSpecialLines")

        newTextLine.Add("AfterLineNumber", DocumentSpecialLines.Count - 1)
        newTextLine.Add("LineText", sText)
        newTextLine.Add("LineType", SAPbobsCOM.BoDocSpecialLineType.dslt_Text.ToString)
        'newTextLine.LineNum = oOrderSL.DocumentSpecialLines.Count

        DocumentSpecialLines = oOrderSL("DocumentSpecialLines")

        DocumentSpecialLines.Add(newTextLine)


    End Sub

    Private Sub AddOneTextLine(oOrdr As SAPbobsCOM.Documents, iLineAfter As Integer, sText As String, bfirst As Boolean)
        Dim oTextLine As SAPbobsCOM.Document_SpecialLines


        If bAddTextLine = False Then
            Exit Sub
        End If

        'oTextLine = New SAPbobsCOM.Document_SpecialLines



        If oOrdr.SpecialLines.Count = 1 And (oOrdr.SpecialLines.LineText.Trim = "") Then
            'This is the first line so use it
        Else
            'add a line

            oOrdr.SpecialLines.Add()
        End If

        If bfirst Then
            iLineAfter = 0
        Else
            iLineAfter = oOrdr.Lines.Count

        End If

        oOrdr.SpecialLines.AfterLineNumber = iLineAfter - 1
        oOrdr.SpecialLines.LineText = sText
        oOrdr.SpecialLines.LineType = SAPbobsCOM.BoDocSpecialLineType.dslt_Text.ToString


    End Sub

    Private Sub AddOneLine(oOrdr As SAPbobsCOM.Documents, ByRef bFirstLine As Boolean, sItemCode As String, sItemDescription As String, dQty As Double, dPrice As Double, iQuoteProductID As Integer, sTaxCode As String, sWarehouse As String, dAdjustment As Double, sAnswerText As String, bTaxable As Boolean, dDiscountPct As Double, sUniqueID As String, sCartonID As String, sSmartPart As String, oQuoteHeader As CIS_API.clsQuote, Optional sText As String = "")

        Try


            If sItemCode.Trim = "" Then
                Dim ex As New Exception("Blank Item Code!")
                Throw ex
            End If

            If bFirstLine = True Then
                bFirstLine = False
            Else
                oOrdr.Lines.Add()
            End If

            oOrdr.Lines.SetCurrentLine(oOrdr.Lines.Count - 1)

            UpdateLineFields(oOrdr, sItemCode, sItemDescription, dQty, dPrice, iQuoteProductID, sTaxCode, sWarehouse, dAdjustment, sAnswerText, bTaxable, dDiscountPct, sUniqueID, sCartonID, sSmartPart, oQuoteHeader)


        Catch ex As Exception

            Dim ex1 As New Exception("Error in AddOneLine: " & ex.Message & " " & sItemCode)
            Throw ex

        End Try


    End Sub
    Private Sub UpdateLineFieldsSL(oOrderJS As Jayrock.Json.JsonObject, oThisLine As Jayrock.Json.JsonObject, sItemCode As String, sLineDescription As String, dQty As Double, dPrice As Double, iQuoteProductID As Integer, sTaxCode As String, sWarehouse As String, dAdjustment As Double, sAnswerText As String, bTaxable As Boolean, dHdrDiscpct As Double, sUniqueID As String, sCartonID As String, sSmartPart As String, oQuoteHeader As CIS_API.clsQuote)
        Dim dDiscPct As Double, sEndCust, sPO As String, dtShip As Date, iShippingCode As Integer

        Try

            oThisLine.Add("TaxCode", "")
            dDiscPct = GetLineDiscount(dAdjustment)
            oThisLine.Add("DiscountPercent", dDiscPct + dHdrDiscpct)

            oThisLine.Add("ItemCode", sItemCode)
            If IsNothing(sLineDescription) Then
                sLineDescription = ""
            End If
            If sLineDescription.Trim <> "" Then
                oThisLine.Add("ItemDescription", Left(sLineDescription, 100))
            End If
            oThisLine.Add("UnitPrice", dPrice)
            If sTaxCode.Trim <> "" Then
                oThisLine("TaxCode") = sTaxCode
            End If
            oThisLine.Add("Quantity", dQty)
            If sWarehouse.Trim <> "" Then
                oThisLine.Add("WarehouseCode", sWarehouse)
            End If

            If bTaxable = False Then
                oThisLine("TaxCode") = sTaxExemptCode
            Else
                If sTaxCode.Trim = "" Then
                Else
                    oThisLine("TaxCode") = sTaxCode
                End If
            End If

            Try
                iShippingCode = CInt(oOrderJS("TransportationCode"))
            Catch ex As Exception
                iShippingCode = 0
            End Try

            If iShippingCode = "0" Then
                'do nothing
            Else
                oThisLine.Add("ShippingMethod", iShippingCode)
            End If


            oThisLine.Add("U_JC1_CIS_Id", iQuoteProductID.ToString)


            If IsNothing(sSmartPart) Then
                'do nothing
            ElseIf sSmartPart.Trim = "" Then
                'do nothing
            Else
                Try
                    oThisLine.Add("U_JC1SMTPT", sSmartPart)
                Catch
                    'Just skip if smartpart does not exist
                End Try
            End If



            If IsNothing(sAnswerText) Then
                'do nothing
            Else

                sAnswerText = ""
            End If
            oThisLine.Add("U_JC1Answr", sAnswerText)
            '

            If UCase(sCompanyCustomized) = "ONRITE" Then


                oThisLine.Add("U_JC1_UniqID", sUniqueID)


                sEndCust = oOrderJS("U_JC1_ShortDesc")
                sPO = oOrderJS("NumAtCard")


                If sPO.Trim = "CUSTOM" Then
                    oThisLine.Add("ItemDescription", sEndCust)
                Else
                    oThisLine.Add("ItemDescription", sEndCust & " " & sPO)
                End If

                Try
                    oThisLine.Add("ShipDate", oQuoteHeader.DeliveryDueDate)
                Catch

                End Try


                'newline.UserFields.Fields.Item("U_JC1_Carton").Value = sCartonID
            End If



        Catch ex As Exception
            Dim ex1 As New Exception("UpdateLineFieldsSL: " & ex.Message)
            Throw ex1

        End Try

    End Sub
    Private Sub UpdateLineFields(oOrdr As SAPbobsCOM.Documents, sItemCode As String, sItemDescription As String, dQty As Double, dPrice As Double, iQuoteProductID As Integer, sTaxCode As String, sWarehouse As String, dAdjustment As Double, sAnswerText As String, bTaxable As Boolean, dHdrDiscpct As Double, sUniqueID As String, sCartonID As String, sSmartPart As String, oQuoteHeader As CIS_API.clsQuote)
        Dim dDiscPct As Double, sEndCust, sPO As String, dtShip As Date

        Try


            dDiscPct = GetLineDiscount(dAdjustment)
            oOrdr.Lines.DiscountPercent = dDiscPct + dHdrDiscpct

            oOrdr.Lines.ItemCode = sItemCode
            If sItemDescription.Trim <> "" Then
                oOrdr.Lines.ItemDescription = Left(sItemDescription, 100)
            End If
            oOrdr.Lines.UnitPrice = dPrice
            If sTaxCode.Trim <> "" Then
                oOrdr.Lines.TaxCode = sTaxCode
            End If
            oOrdr.Lines.Quantity = dQty
            If sWarehouse.Trim <> "" Then
                oOrdr.Lines.WarehouseCode = sWarehouse
            End If

            If bTaxable = False Then
                oOrdr.Lines.TaxCode = sTaxExemptCode
            Else
                If sTaxCode.Trim = "" Then
                Else
                    oOrdr.Lines.TaxCode = sTaxCode
                End If
            End If

            If oOrdr.TransportationCode = 0 Then
                'do nothing
            Else
                oOrdr.Lines.ShippingMethod = oOrdr.TransportationCode
            End If


            oOrdr.Lines.UserFields.Fields.Item("U_JC1_CIS_Id").Value = iQuoteProductID.ToString '


            Try
                oOrdr.Lines.UserFields.Fields.Item("U_JC1SMTPT").Value = sSmartPart
            Catch
                'Just skip if smartpart does not exist
            End Try


            If IsNothing(sAnswerText) Then
                sAnswerText = ""
            End If
            oOrdr.Lines.UserFields.Fields.Item("U_JC1Answr").Value = sAnswerText
            '

            If UCase(sCompanyCustomized) = "ONRITE" Then


                oOrdr.Lines.UserFields.Fields.Item("U_JC1_UniqID").Value = sUniqueID

                sEndCust = oOrdr.UserFields.Fields.Item("U_JC1_ShortDesc").Value
                sPO = oOrdr.NumAtCard


                If sPO.Trim = "CUSTOM" Then
                    oOrdr.Lines.ItemDescription = sEndCust
                Else
                    oOrdr.Lines.ItemDescription = sEndCust & " " & sPO
                End If

                Try
                    oOrdr.Lines.ShipDate = oQuoteHeader.DeliveryDueDate
                Catch

                End Try


                'oOrdr.Lines.UserFields.Fields.Item("U_JC1_Carton").Value = sCartonID
            End If



        Catch ex As Exception
            Dim ex1 As New Exception("UpdateLineFields: " & ex.Message)
            Throw ex1

        End Try

    End Sub

    Private Function GetLineDiscount(dAdjustment As Double) As Double
        Dim sLineDiscount As String, dLineDiscount As Double

        If dAdjustment >= 100 Then
            dLineDiscount = "0"
        ElseIf dAdjustment <= 0 Then
            dLineDiscount = "0"
        Else
            dLineDiscount = 100 - dAdjustment
        End If

        If 1 = 2 Then
            dLineDiscount = 10
        End If

        Return dLineDiscount

    End Function


    Private Function GetOrigin(sJobOriginator As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sName As String
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sName = ""
        Select Case sJobOriginator
            Case "Cost"
                sName = "CostCo"
            Case "HD"
                sName = "HD"
            Case "PVT"
                sName = "Private"
            Case Else
                sName = sJobOriginator
        End Select

        sSQL = "Select originID from OSCO where Name = '" & sName & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(0).Value
        Else
            Return ""
        End If



    End Function
    Private Function GetTerritory(sMarket As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "Select territryID from OTER where descript = '" & sMarket & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(0).Value
        Else
            Return "-1"
        End If

    End Function

    Private Function GetActivitySubject(sJobType As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


        sSQL = "Select Code from ocls where Name = '" & sJobType & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(0).Value
        Else
            Return "-1"
        End If

    End Function

    Private Function GetUserCode(sUser As String, ByRef sSAPUser As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = " Select t0.""empID"", t1.""USERID"" from OHEM t0 inner join OUSR t1 on t1.""USERID"" = t0.""userId"" "
        sSQL &= " and t1.""USER_CODE"" = '" & sUser & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sSAPUser = rs.Fields.Item(1).Value
            Return rs.Fields.Item(0).Value
        Else

            Dim ex As New Exception(sUser & " is not set up as a user in Business One!")
            Throw ex


            Return ""
            'sSQL = "Select UserId from OUSR where USER_CODE = '" & sSAPUser & "'"
            'rs.DoQuery(sSQL)
            'If rs.RecordCount > 0 Then
            '    Return rs.Fields.Item(0).Value
            'Else
            '    Return ""
            'End If
        End If

    End Function

    Private Function CheckForNull(obj As Object) As String
        Dim s As String

        Try
            s = obj
            Return s
        Catch ex As Exception
            Return ""
        End Try

    End Function
    Private Function GetServiceCallID() As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "select MAX(callid) from oscl"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(0).Value
        Else
            Return "-1"
        End If

    End Function

    Private Function GetClgCode() As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "select MAX(clgcode) from oclg"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(0).Value
        Else
            Return "-1"
        End If

    End Function


    Private Function CallTypeCode(sJobType As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "select callTypeID  from osct where Name = '" & sJobType & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(0).Value
        Else
            Return ""
        End If

    End Function
    Private Function CISExecuteQueryExtended(ByVal iQuoteID As Integer, ByVal sRef As String) As Boolean

        Dim DBConnectionB1 As SqlClient.SqlConnection, sSQL As String, bOK As Boolean
        Dim Command1 As New SqlClient.SqlCommand, ConnectionString_CIS As String

        ConnectionString_CIS = System.Configuration.ConfigurationManager.AppSettings("ConnectionString_CIS")
        DBConnectionB1 = New System.Data.SqlClient.SqlConnection(ConnectionString_CIS)
        DBConnectionB1.Open()

        Dim sMSG As String
        sSQL = SQLQuoteExtended(iQuoteID.ToString, sRef, sRef)


        Command1.Connection = DBConnectionB1
        Command1.CommandType = System.Data.CommandType.Text

        Command1.CommandText = sSQL
        bOK = Command1.ExecuteNonQuery

        If bOK = False Then
            sMSG = "CISExecuteNonQuery failed. Quote: " & iQuoteID & " " & ToString()
            Dim ex As New Exception(sMSG)
            Throw ex
        End If


    End Function
    Private Function SQLQuoteExtended(ByVal iQuoteId As Long, ByVal sValue As String, ByVal sRef As String)
        Dim sSQL As String

        sSQL = " if exists("
        sSQL &= " select * from QuoteExtended WITH(NOLOCK)"
        sSQL &= " where ReferenceId = " & sRef
        sSQL &= " and QuoteId = " & iQuoteId.ToString
        sSQL &= ") begin"
        sSQL &= " UPDATE [QuoteExtended]"
        sSQL &= "    SET [FieldValue] = '" & sValue & "'"
        sSQL &= "       ,[LastModified] = SYSDATETIME() "
        sSQL &= "  WHERE QuoteId = " & iQuoteId.ToString & " and ReferenceId = " & sRef
        sSQL &= " end"
        sSQL &= " else"
        sSQL &= " begin"
        sSQL &= "  INSERT INTO [QuoteExtended]"
        sSQL &= "            ([QuoteId]"
        sSQL &= "            ,[ReferenceId]"
        sSQL &= "            ,[FieldValue]"
        sSQL &= "            ,[LastModified])"
        sSQL &= "      VALUES"
        sSQL &= "            (" & iQuoteId.ToString
        sSQL &= "            ," & sRef
        sSQL &= "            ,'" & sValue & "'"
        sSQL &= "            ,SYSDATETIME()) "
        sSQL &= " end"


        'sSQL.Replace("@QuoteId", iQuoteId.ToString)
        'sSQL.Replace("@ReferenceID", sRef)
        'sSQL.Replace("@Value", sRef)

        Return sSQL

    End Function

    Private Function GetDocnum(ByRef sDocentry As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sDocnum As String

        sDocentry = oCompany.GetNewObjectKey()

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "select ""DocNum"", ""DocEntry"" from ORDR where  ""DocEntry"" =  '" & sDocentry & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sDocnum = rs.Fields.Item(0).Value
            Return sDocnum
        Else
            Dim ex As New Exception("GetDocnum - Docentry not found: " & sDocentry)
            Throw ex
        End If

    End Function
    Private Function GetDocnumByQuoteId(ByRef sQuoteId As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sDocnum As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "select ""DocNum"", ""DocEntry"" from ORDR  where  ""U_JC1_CIS_Id"" =  '" & sQuoteId & "' Order By ""DocEntry"" DESC"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sDocnum = rs.Fields.Item(0).Value
            Return sDocnum
        Else
            Dim ex As New Exception("GetDocnumByQuoteId - Order not found for quote: " & sQuoteId)
            Throw ex
        End If

    End Function
    Private Function GetINVDocnum(ByRef sDocentry As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sDocnum As String

        sDocentry = oCompany.GetNewObjectKey()

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "select ""DocNum"" from OINV where  ""DocEntry"" =  '" & sDocentry & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sDocnum = rs.Fields.Item(0).Value
            Return sDocnum
        Else
            Dim ex As New Exception("GetInvDocnum - Docentry not found: " & sDocentry)
            Throw ex
        End If

    End Function
    Private Function DoesOrderExist(ByVal QuoteNum As String, ByRef sDocentry As String, ByRef oOrderJS As Jayrock.Json.JsonObject, ByRef oOrdr As SAPbobsCOM.Documents) As Boolean


        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        'Dim oOrdr As SAPbobsCOM.Documents
        oOrderJS = New Jayrock.Json.JsonObject

        sDocentry = ""


        If Me.bServiceLayer = True Then

            Try
                oOrderJS = currentOdataService.GetOrderWithQuoteNum(QuoteNum)
            Catch ex As Exception
                Dim ex1 As New Exception("Error DoesOrderExist. Quote Number: " & QuoteNum)
                Throw ex1
                Return False
            End Try

            If oOrderJS Is Nothing Then
                oOrderJS = New Jayrock.Json.JsonObject
                Return False
            End If

            sDocentry = oOrderJS("DocEntry").ToString
            If oOrderJS("U_JC1_CIS_Id") Is Nothing Then
                oOrderJS("U_JC1_CIS_Id") = ""
            End If


            Return True

        Else

            'Use DIAPI
            oOrdr = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)

            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            sSQL = "Select ""DocEntry"", ""DocNum"", ""U_JC1_CIS_Id"" from ORDR where ""U_JC1_CIS_Num"" = '" & QuoteNum & "'"
            'sSQL = "Select ""DocEntry"", ""DocNum"" from ORDR where ""U_JC1_CIS_Id"" = '" & ID & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                oOrdr = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)
                'sB1QuoteID = rs.Fields.Item(2).Value
                oOrdr.Browser.Recordset = rs
                oOrdr.Browser.MoveFirst()
                oOrderJS = New Jayrock.Json.JsonObject
                oOrderJS.Add("DocumentStatus", oOrdr.DocumentStatus.ToString)
                oOrderJS.Add("U_JC1_CIS_Num", oOrdr.UserFields.Fields.Item("U_JC1_CIS_Num").Value)
                oOrderJS.Add("U_JC1_CIS_Id", oOrdr.UserFields.Fields.Item("U_JC1_CIS_Id").Value)
                oOrderJS.Add("DocNum", oOrdr.DocNum)

                Return True
            Else
                oOrdr = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)
                Return False
            End If

        End If




    End Function
    Private Function FindOrCreateCustomer(ByVal sCISCustomerID As String, ByVal sCustName As String, ByVal sAddr1 As String, ByVal sCity As String, ByVal sState As String, ByVal sZip As String, ByVal sCountry As String, ByVal sDiscountPct As String, ByVal sCISCustNumber As String, _
                                          ByVal sDefault As String, ByVal sShipCompany As String, ByVal sShipAddr1 As String, ByVal sShipCity As String, ByVal sShipState As String, ByVal sShipZip As String, ByVal sShipJurisdiction As String, ByVal sJobSubclass As String, _
                                          ByVal sPriceList As String, ByVal sStore As String, ByVal sContact As String, ByVal sPhone As String, ByVal sFax As String, ByVal bExternal As Boolean, ByVal sMarket As String, ByVal sJobOrig As String, ByVal sStoreCode As String _
                                          , ByVal sJobType As String, sEmail As String, sCardno As String, sExpYear As String, sExpMonth As String) As String

        Dim sCardCode As String, sSQL As String, oOCRD As SAPbobsCOM.BusinessPartners, bFound As Boolean, sMSG As String
        Dim oADDR As SAPbobsCOM.BPAddresses, iret, ierr As Integer, serr As String ', rs As SAPbobsCOM.Recordset
        Dim sBankCode As String
        Dim sAccount, s As String


        Try

            'bOK = alState.Contains("NVX")

            'rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            oOCRD = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oBusinessPartners)
            oOCRD.CardType = SAPbobsCOM.BoCardTypes.cCustomer

            '
            sCardCode = CreateNewCardCode(sShipState, sCISCustomerID)
            bFound = ValidateCustomer(sCardCode)


            If bFound Then
                'update customer
                oOCRD.GetByKey(sCardCode)

            Else
                'Create New Customer
                'rs = Nothing
                'System.Runtime.InteropServices.Marshal.ReleaseComObject(rs)
                'GC.Collect()


                oOCRD.CardCode = sCardCode

                oOCRD.Addresses.AddressName = "BillTo"
                oOCRD.Addresses.Add()
                oOCRD.Addresses.AddressName = "ShipTo"

            End If

            'Common updates
            oOCRD.CardName = sCustName
            oOCRD.CardForeignName = sJobType
            oOCRD.GroupCode = GetCustomerGroup(sShipState)
            'oOCRD.CreditCardNum = sCardno
            'If sExpMonth <> "" And sExpYear <> "" Then
            ' Try
            ' Dim dtdate As Date
            ' dtdate = sExpYear & "-" & sExpMonth & "-01"
            ' dtdate = dtdate.AddMonths(1)
            ' dtdate = dtdate.AddDays(-1)
            ' oOCRD.CreditCardExpiration = dtdate
            'Catch
            'End Try
            'End If

            oOCRD.PriceListNum = sPriceList
            oOCRD.UserFields.Fields.Item("U_JC1_CIS_Id").Value = sCISCustomerID
            oOCRD.UserFields.Fields.Item("U_JC1_CIS_Num").Value = sCISCustNumber
            'oOCRD.UserFields.Fields.Item("U_MarketNumber").Value = sMarket
            'oOCRD.UserFields.Fields.Item("U_JC1_JobOrig").Value = sJobOrig
            'oOCRD.UserFields.Fields.Item("U_JC1_StoreCode").Value = sStoreCode

            If bExternal = True And sStore <> "" Then
                oOCRD.FatherCard = sStore
                oOCRD.VatLiable = SAPbobsCOM.BoYesNoEnum.tNO
            End If

            GetBankCode(sShipState, sBankCode, sAccount)
            'oOCRD.HouseBankCountry = "USA"
            oOCRD.HouseBank = sBankCode
            oOCRD.HouseBankAccount = sAccount

            'If bFound = False Then
            If sContact Is Nothing Then
                sContact = ""
            End If

            If sContact.Trim = "" Then
                sContact = sCustName
            End If

            oOCRD.ContactEmployees.Name = sContact
            oOCRD.ContactEmployees.Phone1 = sPhone
            oOCRD.ContactEmployees.Fax = sFax
            oOCRD.ContactEmployees.E_Mail = sEmail

            'End If

            oOCRD.ContactPerson = sContact
            oOCRD.Phone1 = sPhone
            oOCRD.Fax = sFax
            oOCRD.EmailAddress = sEmail


            'oOCRD.Phone1 = ?


            'Billto
            If alState.Contains(sState) = False Then
                Dim ex As New Exception("Invalid State: " & sState)
                Throw ex
            End If

            oOCRD.Addresses.SetCurrentLine(0)
            'oOCRD.Addresses.Block = "1"
            oOCRD.Addresses.Street = sAddr1
            oOCRD.Addresses.City = sCity
            oOCRD.Addresses.State = sState
            oOCRD.Addresses.ZipCode = sZip
            oOCRD.Addresses.Country = sCountry
            oOCRD.Addresses.AddressType = SAPbobsCOM.BoAddressType.bo_BillTo

            'Shipto
            If oOCRD.Addresses.Count = 1 Then
                oOCRD.Addresses.Add()
                oOCRD.Addresses.SetCurrentLine(1)
                oOCRD.Addresses.AddressName = "ShipTo"
            Else
                oOCRD.Addresses.SetCurrentLine(1)
            End If

            'oOCRD.Addresses.Block = "1"
            oOCRD.Addresses.Street = sShipAddr1
            oOCRD.Addresses.City = sShipCity
            If sShipState.Trim <> "" Then
                If alState.Contains(sShipState) = False Then
                    Dim ex As New Exception("Invalid State: " & sShipState)
                    Throw ex
                End If
                oOCRD.Addresses.State = sShipState.Trim
            End If
            oOCRD.Addresses.ZipCode = sShipZip
            oOCRD.Addresses.Country = sCountry
            oOCRD.Addresses.AddressType = SAPbobsCOM.BoAddressType.bo_ShipTo



            s = GetAcctCode("1200", sShipState)
            If s <> "" Then
                oOCRD.DebitorAccount = s
            End If

            Dim s2 As String
            s2 = GetAcctCode("1410", sShipState)
            If s <> "" Then
                oOCRD.DownPaymentClearAct = s2
            End If

            'update or add
            If bFound Then
                iret = oOCRD.Update
            Else
                iret = oOCRD.Add
            End If

            If iret <> 0 Then
                oCompany.GetLastError(ierr, serr)
                Dim ex As New Exception(serr)
                Throw ex
            End If

            'If bFound = False Then
            '    If s <> "" Then
            '        oOCRD.GetByKey(sCardCode)
            '        oOCRD.AccountRecivablePayables.AccountCode = s
            '        oOCRD.Update()
            '    End If
            'End If

            Return sCardCode

        Catch ex As Exception
            sMSG = "Error in FindOrCreateCustomer: " & ex.Message
            Dim ex1 As New Exception(sMSG)
            Throw ex1

        End Try

    End Function
    Private Function FindOrCreateShipTo(oOCRD As SAPbobsCOM.BusinessPartners, oQuoteHeader As CIS_API.clsQuote) As Boolean
        Dim bFound As Boolean, sAddressName As String, i, iCount As Integer, bAdd As Boolean

        Try

            sAddressName = oQuoteHeader.ShipName.Trim
            'sAddressName = oQuoteHeader.ShipCompany


            bAdd = True
            iCount = oOCRD.Addresses.Count
            If iCount = 1 Then
                oOCRD.Addresses.SetCurrentLine(0)
                If oOCRD.Addresses.AddressName.Trim = "" Then
                    bAdd = False
                End If
            End If



            For i = 0 To oOCRD.Addresses.Count - 1

                oOCRD.Addresses.SetCurrentLine(i)
                If oOCRD.Addresses.AddressType = SAPbobsCOM.BoAddressType.bo_ShipTo Then
                    If UCase(sAddressName.Trim) = UCase(oOCRD.Addresses.AddressName.Trim) Then

                        bFound = True
                        'Exit For
                    End If
                End If

            Next

            'Dim ex1 As New Exception("ShipTo not found: " & sAddressName)
            'Throw ex1

            If bFound = False Then
                If bAdd = True Then
                    oOCRD.Addresses.Add()
                End If
                oOCRD.Addresses.SetCurrentLine(oOCRD.Addresses.Count - 1)
                oOCRD.Addresses.AddressName = sAddressName
                oOCRD.Addresses.AddressType = SAPbobsCOM.BoAddressType.bo_ShipTo
            End If



            ''''oOCRD.Addresses.Block = "1"
            oOCRD.Addresses.Street = oQuoteHeader.ShipAddress1
            oOCRD.Addresses.Block = oQuoteHeader.ShipAddress2
            oOCRD.Addresses.City = oQuoteHeader.ShipCity
            If oQuoteHeader.ShipState.Trim <> "" Then
                If alState.Contains(oQuoteHeader.ShipState.Trim) = False Then
                    Dim ex As New Exception("Invalid State: " & oQuoteHeader.ShipState.Trim)
                    Throw ex
                End If
                oOCRD.Addresses.State = oQuoteHeader.ShipState.Trim
            End If
            oOCRD.Addresses.ZipCode = oQuoteHeader.ShipZipCode
            oOCRD.Addresses.Country = oQuoteHeader.ShipCountry
            '''oOCRD.Addresses.TaxCode = ? 
            '''
            Return bFound


        Catch ex As Exception
            Dim ex1 As New Exception("FindOrCreateShipTo " & ex.Message)
            Throw ex1

        End Try

    End Function

    Private Function GetAcctCode(ByVal sPrefix As String, ByVal sState As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, bFound As Boolean, sFormatCode As String


        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sFormatCode = sPrefix & sState & "DTA"


        sSQL = "Select AcctCode from OACT where Segment_0 = '" & sPrefix & "' "
        sSQL &= " and Segment_1 = '" & sState & "'"
        sSQL &= " and Segment_2 = 'DTA'"

        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(0).Value
        Else
            Return ""
        End If

    End Function
    Private Function GetCustomerGroup(ByVal sState As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, bFound As Boolean, s As String


        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "Select GroupCode from OCRG where GroupName like '" & sState & " C%'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            Return rs.Fields.Item(0).Value

        Else
            Return ""
        End If



    End Function

    Private Function GetBankCode(ByVal sState As String, ByRef sBankcode As String, ByRef sAccount As String)
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, bFound As Boolean, s As String


        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        s = "BMO - " & sState

        sSQL = "select Account from DSC1 where BankCode = '" & s & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sBankcode = s
            Do While Not rs.EoF
                sAccount = rs.Fields.Item(0).Value
                rs.MoveNext()
            Loop

        Else
            sBankcode = ""
            sAccount = ""
        End If



    End Function
    Private Function ValidateCISCustomer(oQuoteHeader As CIS_API.clsQuote, ByRef oOCRD As SAPbobsCOM.BusinessPartners, oCIS_API As CISDLL.CIS_API.CIS_API4, ByRef bp As SAPB1.BusinessPartner) As Boolean

        Dim sCardCode As String, bFound, bFoundShipTo As Boolean, sShipToName As String, i As Integer
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, iRet, iErr As Integer, sErr As String
        Dim IDList() As Integer, oDealer As CISDLL.CIS_API.clsDealer, bShiptoFound As Boolean


        Try

            'First determine whether this is a dealer or a regular customer and get the CardCode from CIS
            If oQuoteHeader.DealerId = 1 Then
                sCardCode = oQuoteHeader.CustomerNumber.ToString.Trim
            Else
                bFound = CISDLL.ClsB1CIS.CISDealerQuery(oCIS_API, oQuoteHeader.DealerId.ToString, oDealer, IDList, CISDLL.CIS_API.LocationField.ID)
                sCardCode = oDealer.AccountNumber.Trim
                If bFound = False Then
                    Dim ex1 As New Exception("Dealer Not found. ID: " & oQuoteHeader.DealerId.ToString)
                    Throw ex1
                End If
            End If


            If bServiceLayer = True Then

                'Look up the Customer in the Service Layer
                Try
                    bp = currentOdataService.GetBP(sCardCode)
                    If bp Is Nothing Then
                        GoTo InvalidCustomer
                    End If
                Catch ex1 As Exception
                    GoTo InvalidCustomer
                End Try

                'Validate the Shipto?
                sShipToName = oQuoteHeader.ShipName.Trim
                bShiptoFound = False
                For Each oAddress In bp.BPAddresses
                    If oAddress.AddressType = "bo_ShipTo" Then
                        If sShipToName.Trim = oAddress.AddressName Then
                            bShiptoFound = True
                            Exit For
                        End If
                    End If
                Next

                If bShiptoFound = False Then
                    Dim ex1 As New Exception(" Shipto Address not found: Customer: " & sCardCode & " Shipto: " & sShipToName)
                    Throw ex1
                End If


            Else 'DIAP

                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

                'This if code is probably obsolete as only CardCode is used now.
                'sLinkBP.Trim = "CardCode" always
                'Might still be used by Powertech
                If sLinkBP.Trim = "Nbr" Then
                    sSQL = "select ""CardCode"" from OCRD where ""U_JC1_CIS_Num"" = '" & oQuoteHeader.CustomerNumber.ToString.Trim & "'"
                ElseIf sLinkBP.Trim = "CardCode" Then
                    sSQL = "select ""CardCode"" from OCRD where ""CardCode"" = '" & sCardCode & "'"
                Else
                    sSQL = "select ""CardCode"" from OCRD where ""U_JC1_CIS_Id"" = '" & oQuoteHeader.CustomerId.ToString.Trim & "'"
                End If

                rs.DoQuery(sSQL)

                If rs.RecordCount > 0 Then
                    sCardCode = rs.Fields.Item(0).Value


                    oOCRD = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oBusinessPartners)
                    bFound = oOCRD.GetByKey(sCardCode)
                    If bFound = False Then
                        GoTo InvalidCustomer
                    End If

                    bFoundShipTo = FindOrCreateShipTo(oOCRD, oQuoteHeader)


                    bp = New SAPB1.BusinessPartner
                    bp.CardCode = oOCRD.CardCode
                    bp.ContactPerson = oOCRD.ContactPerson
                    bp.VatLiable = oOCRD.VatLiable.ToString


                    'If bFoundShipTo = True Then
                    Return True
                    'Else
                    iRet = oOCRD.Update
                    If iRet <> 0 Then
                        oCompany.GetLastError(iErr, sErr)
                        Dim ex1 As New Exception("Error updating Customer: " & sCardCode & " " & sErr)
                        Throw ex1
                    End If
                    'End If
                Else

                    GoTo InvalidCustomer

                End If


            End If

            Return True


InvalidCustomer:

            'If Customer Creation from CIS is ever supported then Create Here else throw error
            Dim ex As New Exception("Invalid Business One Customer. Quote:  " & oQuoteHeader.QuoteNumberBase & " Customer: " & oQuoteHeader.CustomerName.ToString & " CardCode: " & sCardCode)
            Throw ex

        Catch ex As Exception
            Dim ex1 As New Exception("ValidateCISCustomer: " & ex.Message)
            Throw ex1

        End Try

    End Function
    Private Function ValidateShipTo(sCardCode As String, sShipAddress As String, ByRef sTaxCode As String, ByRef bTaxLiable As Boolean, Optional bp As SAPB1.BusinessPartner = Nothing) As Boolean

        Dim rs As SAPbobsCOM.Recordset, sSQL As String, bFound As Boolean, s As String
        Dim ShipAddress As SAPB1.BPAddress

        Try


            If bServiceLayer Then

                bFound = False

                If bp.VatLiable = "vLiable" Then

                    bTaxLiable = True
                Else
                    bTaxLiable = False

                End If

                For Each ShipAddress In bp.BPAddresses
                    If ShipAddress.AddressName.Trim = sShipAddress.Trim Then
                        bFound = True
                        Exit For
                    End If
                Next


                If bFound Then
                    sTaxCode = ShipAddress.TaxCode.Trim
                    Return True
                Else
                    sTaxCode = ""
                    Return False
                End If

            Else

                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

                'Check the tax liability of the Customer
                sSQL = "Select ""VatStatus"" from ""OCRD"" where ""CardCode"" = '" & sCardCode.Trim.Replace("'", "''") & "'"
                rs.DoQuery(sSQL)
                If rs.RecordCount > 0 Then
                    s = rs.Fields.Item(0).Value
                    If s = "Y" Then
                        bTaxLiable = True
                    Else
                        bTaxLiable = False
                    End If
                Else
                    sTaxCode = ""
                    bTaxLiable = False
                    Return False
                End If


                'Check the ShipAddress
                sSQL = "Select ""TaxCode"" from ""CRD1"" where ""AdresType"" = 'S' and ""CardCode"" = '" & sCardCode.Trim.Replace("'", "''") & "'"
                sSQL &= " and ""Address"" = '" & sShipAddress.Trim.Replace("'", "''") & "'"
                rs.DoQuery(sSQL)
                If rs.RecordCount > 0 Then
                    sTaxCode = rs.Fields.Item(0).Value
                    sTaxCode = sTaxCode.Trim
                    Return True
                Else
                    sTaxCode = ""
                    Return False
                End If

            End If


        Catch ex As Exception
            Dim ex1 As New Exception("ValidateShipTo Error: " & ex.Message)
            Throw ex1

        End Try
    End Function

    Private Function ValidateCustomer(ByVal sCardCode As String) As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, bFound As Boolean


        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "select ""CardCode"" from OCRD where ""CardCode"" = '" & sCardCode.Replace("'", "''") & "'"
        rs.DoQuery(sSQL)

        If rs.RecordCount > 0 Then
            Return True
        Else
            Return False
        End If


    End Function

    Private Function CreateNewCardCode(ByVal sState As String, ByVal iCISID As Integer) As String
        Dim sCardCode, sCISID As String

        sCISID = iCISID.ToString.PadLeft(4, "0") '
        sCardCode = sState & "-C-5" & sCISID

        Return sCardCode

    End Function


    Private Function GetFieldValue(ByVal dt As DataTable, ByVal sColName As String, ByVal sValueColName As String, ByVal sFieldName As String, Optional ByVal sQuoteProductId As String = "") As String
        Dim sSelect As String, sValue As String, dFound() As DataRow

        sSelect = sColName & " = '" & sFieldName & "'"
        If sQuoteProductId <> "" Then
            sSelect &= " and QuoteProductId = '" & sQuoteProductId & "'"
        End If
        dFound = dt.Select(sSelect)

        If dFound.Count < 1 Then
            Dim ex As New Exception("Error - Field Value not found in CIS data: " & sFieldName)
            Throw ex
        Else
            Try
                sValue = dFound(0).Item(sValueColName)
            Catch ex As Exception
                sValue = ""
            End Try

            Return sValue
        End If

    End Function
    Private Function FromStringAsXML(ByVal sXML As String) As DataSet
        Dim ds As New DataSet, sr As StringReader, sPath As String
        Dim dt As DataTable

        sr = New StringReader(sXML)

        'Dim s As String = sr.ReadToEnd

        ds.ReadXml(sr)

        sr.Close()

        Return ds

    End Function

    'Private Sub UpdateQuoteExtended(ByVal iQuoteID As Long, ByVal sValue As String, ByVal sSQLName As String, ByRef oDB_WebServ As CIS_DbServ.Db_Webserv, ByVal CISUserEncrypted As String, ByVal CISPwdEncrypted As String)
    '    Dim sSQL, sMSG As String, bOK As Boolean, sRef As String, ds As DataSet, oRow As DataRow, dt As DataTable
    '    Dim DataSetResponse As CIS_DbServ.clsDataSetResponse, NonQueryResponse As CIS_DbServ.clsNonQueryResponse

    '    Try


    '        sSQL = "Select ClientFieldId  from gen_ClientFields where SqlName = '" & sSQLName & "'"
    '        Try
    '            DataSetResponse = oDB_WebServ.getDataSet(CISUserEncrypted, CISPwdEncrypted, sSQL)
    '            ds = DataSetResponse.result
    '            dt = ds.Tables.Item("Table")
    '            oRow = dt.Rows(0)
    '            sRef = oRow("ClientFieldId").ToString
    '        Catch ex As Exception
    '            Throw ex
    '        End Try

    '        sSQL = SQLQuoteExtended(iQuoteID.ToString, sValue, sRef)
    '        NonQueryResponse = oDB_WebServ.executeNonQuery(CISUserEncrypted, CISPwdEncrypted, sSQL)
    '        If NonQueryResponse.success = False Then
    '            sMSG = "UpdateQuoteExtended Failed. Quote: " & iQuoteID & " " & ToString()
    '            Dim ex As New Exception(sMSG)
    '            Throw ex
    '        End If

    '    Catch ex As Exception
    '        Dim ex1 As New Exception("UpdateQuoteExtended Failed: " & ex.Message)
    '        Throw ex1
    '    End Try

    'End Sub
    'Private Function GetOrderData(ByVal sQuoteID As String, ByVal oDB_WebServ As CIS_DbServ.Db_Webserv, ByVal CISUserEncrypted As String, ByVal CISPwdEncrypted As String) As String
    '    Dim Msg As String = ""
    '    Dim sSQL, s As String
    '    Dim dsDataset As DataSet, datasetresponse As CIS_DbServ.clsDataSetResponse


    '    Try

    '        sSQL = SQLGetQuote(sQuoteID)
    '        Try
    '            datasetresponse = oDB_WebServ.getDataSet(CISUserEncrypted, CISPwdEncrypted, sSQL)
    '            dsDataset = datasetresponse.result
    '        Catch
    '            'Try again
    '            datasetresponse = oDB_WebServ.getDataSet(CISUserEncrypted, CISPwdEncrypted, sSQL)
    '            dsDataset = datasetresponse.result
    '        End Try

    '        s = dsDataset.GetXml

    '        Return s

    '    Catch ex As Exception
    '        Dim ex1 As New Exception("Error in GetOrderData. Quote Id: " & sQuoteID)
    '        Throw ex1
    '    Finally

    '    End Try

    'End Function
    Private Function SQLGetQuote(ByVal sQuoteID As String) As String
        Dim ssQL As String

        ssQL = "Declare @QuoteID as nvarchar(40)"
        ssQL &= " set @QuoteID = '" & sQuoteID & "'"
        ssQL &= "SELECT * FROM QuoteMaster QM with(NOLOCK) WHERE QuoteId = @QuoteID "
        ssQL &= " SELECT CF.Description, CF.SqlName, QE.* FROM QuoteExtended QE with(NOLOCK) INNER JOIN gen_ClientFields CF with(NOLOCK) ON QE.ReferenceId = CF.ClientFieldId WHERE QE.QuoteId = @QuoteID "
        ssQL &= " SELECT AG.Name, ISNULL(QP.QuotedPrice, 0) QuotedPrice, ISNULL(QP.QuotedTaxCode, 0) QuotedTaxCode, QP.dlt_JobType dlt_JobType, QP.* FROM QuoteProduct QP with(NOLOCK) LEFT JOIN agg_Aggregate AG with(NOLOCK) ON AG.AggregateId = QP.ItemId WHERE QP.QuoteId = @QuoteID and QP.ConfigId is Null "
        ssQL &= " SELECT QPMF.FieldName, QPE.* FROM QuoteProductExtended QPE with(NOLOCK) INNER JOIN QuoteProduct QP with(NOLOCK) ON QP.QuoteProductId = QPE.QuoteProductId INNER JOIN QuoteProductModelField QPMF with(NOLOCK) ON QPE.ReferenceId = QPMF.QPMFId WHERE QP.QuoteId = @QuoteID "
        ssQL &= " select CM.* from CustomerMaster CM with(NOLOCK) INNER JOIN QuoteMaster QM with(NOLOCK) ON QM.CustomerId = CM.CustomerId WHERE QM.QuoteId = @QuoteID select ST.* from ShipTo ST with(NOLOCK) INNER JOIN QuoteMaster QM with(NOLOCK) ON QM.ShipToId = ST.ShipToId WHERE QM.QuoteId = @QuoteID"
        ssQL &= " SELECT * from CustomerPayment CP with(NOLOCK) INNER JOIN QuoteMaster QM with(NOLOCK) ON QM.customerid = CP.customerid  Inner Join gen_PaymentType PT  with(NOLOCK) on PT.PaymentTypeID = CP.PaymentType WHERE QM.QuoteId = @QuoteID and CP.inactive = 0"
        ssQL &= " Select UserName  from usr_User with(NOLOCK) where UserID = (select changedby from QuoteMaster with(NOLOCK) where QuoteId = @Quoteid )"
        Return ssQL
    End Function
    Private Sub GetCustomerInfo(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject)
        Dim bFound As Boolean, customerid, sCardCode, sErrorMsg As String
        ' data sample
        ' data = {"customerid":"1"}

        customerid = data("customerid")
        bFound = B1_Customer(customerid, sCardCode, sErrorMsg)

        If (bFound = False) Then
            w = New Jayrock.Json.JsonTextWriter
            w.WriteStartObject()
            w.WriteMember("success")
            w.WriteBoolean(False)
            w.WriteMember("message")
            w.WriteString("Customer not found. Customer CIS Id: " & customerid)
            w.WriteEndObject()
        Else

            w.WriteStartObject()
            w.WriteMember("success")
            w.WriteBoolean(True)

            w.WriteMember("results")

            w.WriteStartObject()
            w.WriteMember("customerid")
            w.WriteString(customerid)

            w.WriteMember("equipmentcards")
            w.WriteStartArray() ' Array of Equipment Cards

            B1_EquipmentCards(w, sCardCode, sErrorMsg)

            w.WriteEndArray()   ' End the EquipmentCard Array
            w.WriteEndObject() ' close the results

            w.WriteEndObject() ' close the top level object

        End If
    End Sub
    Private Function B1_EquipmentCards(ByRef w As Jayrock.Json.JsonTextWriter, ByVal sCardCode As String, ByRef sErrorMsg As String) As Boolean

        Dim sSQL As String, DBConnectionB1 As SqlClient.SqlConnection, SQLReader As SqlClient.SqlDataReader
        Dim Command1 As New SqlClient.SqlCommand
        Dim sCardID, sDescr As String
        Dim price As Double, rs As SAPbobsCOM.Recordset

        Try

            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            sSQL = "Select Itemcode + ':' + internalSN, itemName  from oins where customer = '" & sCardCode & "'"
            rs.DoQuery(sSQL)
            Do While Not rs.EoF
                sCardID = rs.Fields.Item(0).Value
                sDescr = rs.Fields.Item(1).Value
                w.WriteStartObject()
                w.WriteMember("value")
                w.WriteString(sCardID)
                w.WriteMember("description")
                w.WriteString(sCardID)
                w.WriteEndObject()
                rs.MoveNext()
            Loop


        Catch ex As Exception
            Throw ex

        End Try


    End Function
    Private Sub GetMarketInfo(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject)
        Dim sJobSubClass, sJurisdiction, sPostalCode, sSQL, sSQL1, sSQL2, sSQL3, sErrorMsg, sJobClass, sJobOriginator, sMarket, sStoreNumber, sStoreName As String, dTaxRate As Double, iCount As Integer
        Dim sStoreCardCode, sDfltStoreCardCode As String, bOK As Boolean
        Dim DBConnectionB1 As System.Data.SqlClient.SqlConnection, Command1 As System.Data.SqlClient.SqlCommand, SQLReader As System.Data.SqlClient.SqlDataReader
        Dim sZipServiced As String = "", sTaxCode As String, rs As SAPbobsCOM.Recordset, sPriceLevel, ar(), sPermitRefId, state, County, city As String, bStateStore As Boolean


        ' data sample
        '{"jobsubclass":"WH-HD","jurisdiction":"GAAMYJ","postalcode":"30097"}
        ' data =  {"jobsubclass":"HD Water Heaters","jurisdiction":"GA-ATL","postalcode":"30097"}
        '{“field”:”Store”,”value”:[{“storeid”:”12-34”,”name”:”Home Depot Livermore”,”isdefault”:false},{“storied”:”13-476”,”name”:”Home Depot Dublin”,”isdefault”:true}]}
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


        sJobSubClass = data("jobsubclass")
        sJurisdiction = data("jurisdiction")
        sPostalCode = data("postalcode")

        ar = sJurisdiction.Split("-")
        sTaxCode = ar(0)
        sPermitRefId = ar(1)

        GetStateCountyCity(sPermitRefId, state, County, city)


        w.WriteStartObject()
        w.WriteMember("success")
        w.WriteBoolean(True)
        w.WriteMember("results")
        w.WriteStartArray() ' Array of field objects


        'Tax Rate
        dTaxRate = GetTaxRate(sTaxCode)

        w.WriteStartObject()    ' TaxRate
        w.WriteMember("field")
        w.WriteString("taxRate")
        w.WriteMember("value")
        w.WriteNumber(dTaxRate)
        w.WriteEndObject()
        w.WriteStartObject()
        w.WriteMember("field")
        w.WriteString("jurisdiction")
        w.WriteMember("value")
        w.WriteString(sJurisdiction)
        w.WriteEndObject()

        'JobClass and Originator
        GetJobClass(sJobSubClass, sJobClass, sJobOriginator)

        w.WriteStartObject()   ' Jobclass
        w.WriteMember("field")
        w.WriteString("jobclass")
        w.WriteMember("value")
        w.WriteString(sJobClass)
        w.WriteEndObject()
        w.WriteStartObject()    ' JobOriginator
        w.WriteMember("field")
        w.WriteString("joboriginator")
        w.WriteMember("value")
        w.WriteString(sJobOriginator) ' 
        w.WriteEndObject()


        'Market/Stores
        'sSQL2 = "Select t1.U_Scr_Marketnumber, t0.U_StoreCode, t0.name  "
        'sSQL = sSQL2 & sSQL3
        bStateStore = False
        sSQL = "Select  U_Market,  U_Store  from [@SCR_STOREZIP] where U_JobOrig = '" & sJobOriginator & "'"
        sSQL &= " and U_PostalCode  = '" & sPostalCode & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sMarket = rs.Fields.Item(0).Value
            sStoreNumber = rs.Fields.Item(1).Value
        Else
            sSQL = "Select  U_Market,  U_Store  from [@SCR_STOREZIP] where U_JobOrig = '" & sJobOriginator & "'"
            sSQL &= " and U_PostalCode  >= '" & sPostalCode & "'"
            sSQL &= " order by U_PostalCode"
            If rs.RecordCount > 0 Then
                sMarket = rs.Fields.Item(0).Value
                sStoreNumber = rs.Fields.Item(1).Value
            Else
                ' Select distinct t0.U_Market from [@SCR_STOREZIP] t0
                '	inner join ocrd t1 on t0.U_Store = t1.U_SCR_StoreCode
                '		and t0.U_JobOrig = t1.U_SCR_JobOrig
                '		and t1.State1 = 'NV' 
                '	Where t1.U_SCR_JobOrig  = 'HD'


                bStateStore = True
                If state.Trim = "" Then
                    sErrorMsg = "Error - No Markets/Stores Found near PostalCode: "
                    Dim ex As New Exception(sErrorMsg & sPostalCode)
                    Throw ex
                Else
                    'Continue
                End If

            End If

        End If

        sStoreCardCode = ""
        sStoreName = ""
        sDfltStoreCardCode = ""
        If bStateStore = False Then
            bOK = GetDefaultStore(sJobOriginator, sStoreNumber, sStoreName, sDfltStoreCardCode, sErrorMsg)
        End If
        'If bOK = False Then
        '    Dim ex As New Exception(sErrorMsg)
        '    Throw ex
        'End If

        w.WriteStartObject()  ' Market
        w.WriteMember("field")
        w.WriteString("market")
        w.WriteMember("value")
        w.WriteString(sMarket)
        w.WriteEndObject()

        w.WriteStartObject() 'Store
        w.WriteMember("field")
        w.WriteString("Store")
        w.WriteMember("value")

        w.WriteStartArray()

        'w.WriteMember("storeid")
        'w.WriteString(sStoreCardCode)
        'w.WriteMember("name")
        'w.WriteString(sStoreName)
        'w.WriteMember("default")
        'w.WriteBoolean(True)
        'w.WriteEndObject() '1

        sSQL = "Select CardCode, CardName from ocrd Where CardType = 'C' and isnull(U_SCR_CIS_Id, '') = '' and  U_SCR_JobOrig  = '" & sJobOriginator & "'"
        If bStateStore = True Then
            sSQL &= " and state1 = '" & state & "'"
        Else
            sSQL &= " and U_MarketNumber = '" & sMarket & "'"
        End If
        'sSQL &= " and U_SCR_StoreCode <> '" & sStoreNumber & "'"

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        rs.DoQuery(sSQL)

        iCount = rs.RecordCount

        Do While Not rs.EoF
            sStoreCardCode = rs.Fields.Item(0).Value
            sStoreName = rs.Fields.Item(1).Value
            w.WriteStartObject()
            w.WriteMember("storeid")

            w.WriteString(sStoreCardCode)
            w.WriteMember("name")
            w.WriteString(sStoreName)
            w.WriteMember("default")
            If sStoreCardCode = sDfltStoreCardCode Then
                w.WriteBoolean(True)
            Else
                w.WriteBoolean(False)
            End If
            w.WriteEndObject()
            rs.MoveNext()
        Loop
        w.WriteEndArray()   ' End the Store eArray
        w.WriteEndObject()
        '


        w.WriteStartObject()    ' PriceLevel
        w.WriteMember("field")
        w.WriteString("priceLevel")
        w.WriteMember("value")
        w.WriteString(sDfltStoreCardCode)

        w.WriteEndObject()
        w.WriteEndArray()
        w.WriteEndObject()


    End Sub
    Private Function GetContactPersonCode(sCardCode As String, sContactName As String, Optional bp As SAPB1.BusinessPartner = Nothing) As Integer
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sErrorMsg As String, iCode As Integer, sName As String
        Dim oContact As SAPB1.Contact


        Try

            iCode = -1

            If bServiceLayer Then
                If bp.Contacts.Count > 0 Then

                    For Each oContact In bp.Contacts

                        If oContact.ContactPersonCode = sContactName Then
                            iCode = oContact.ContactCode
                        End If
                    Next

                End If

            Else
                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

                sName = sContactName.Replace("'", "''")


                sSQL = "Select ""CntctCode"" from ocpr where ""CardCode"" = '" & sCardCode.Replace("'", "''") & "'"
                sSQL &= "and ""Name"" = '" & sName & "'"

                rs.DoQuery(sSQL)

                If rs.RecordCount > 0 Then
                    iCode = rs.Fields.Item(0).Value
                End If

            End If


            Return iCode


        Catch ex As Exception
            Dim ex1 As New Exception("GetContactPersonCode: " & ex.Message)
            Throw ex1
        End Try

    End Function

    Private Sub GetJobClass(ByVal sJobSubClass As String, ByRef sJobClass As String, ByRef sJobOriginator As String)
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sErrorMsg As String
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


        'JobClass and Originator
        sSQL = "Select case when (charindex('-', PrcCode) - 1)> 0 then"
        sSQL &= " Substring(PrcCode, 1, (charindex('-', PrcCode) - 1)) "
        sSQL &= " else '' end [JobClass],"
        sSQL &= " case when (charindex('-', PrcCode) - 1)> 0 then"
        sSQL &= " Substring(PrcCode, (charindex('-', PrcCode) + 1), 100)"
        sSQL &= " else '' end [JobOrig] "
        sSQL &= " from oprc where  DimCode = 3 "
        sSQL &= " and PrcCode = '" & sJobSubClass & "'"

        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sJobClass = rs.Fields.Item(0).Value
            sJobOriginator = rs.Fields.Item(1).Value

        Else
            sErrorMsg = "Error - Job SubClass not found " & sJobClass
            Dim ex As New Exception(sErrorMsg)
            Throw ex
        End If

    End Sub
    Private Function GetJobSubClass(ByVal sJobType As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL, sErrorMsg, sValue As String


        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


        sSQL = "Select U_SCR_JobSubClass from OPRC where DimCode = 5 and PrcCode = '" & sJobType & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sValue = rs.Fields.Item(0).Value
            Return sValue
        Else
            sErrorMsg = "Error - JobSubClass not found " & sJobType
            Dim ex As New Exception(sErrorMsg)
            Throw ex
        End If


    End Function

    Private Function IsExternal(ByVal sJobType As String) As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL, sErrorMsg, sValue As String


        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


        sSQL = "Select U_SCRExternal from OPRC where DimCode = 5 and PrcCode = '" & sJobType & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sValue = rs.Fields.Item(0).Value
            If sValue = "1" Then
                Return True
            Else
                Return False
            End If

        Else
            sErrorMsg = "Error - Job Type not found " & sJobType
            Dim ex As New Exception(sErrorMsg)
            Throw ex
        End If


    End Function

    Private Sub GetMarketInfoOld(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject)
        ' data sample
        ' data = {"jobsubclass":"HD-WH","jurisdiction":"003.002.024"}


        Dim sJobSubClass As String = data("jobsubclass")
        w.WriteStartObject()
        w.WriteMember("success")
        w.WriteBoolean(True)
        w.WriteMember("results")
        w.WriteStartArray() ' Array of field objects

        w.WriteStartObject()    ' TaxRate
        w.WriteMember("field")
        w.WriteString("TaxRate")
        w.WriteMember("value")
        w.WriteString("8.75")
        w.WriteEndObject()

        w.WriteStartObject()   ' Jobclass
        w.WriteMember("field")
        w.WriteString("Jobclass")
        w.WriteMember("value")
        If (sJobSubClass.IndexOf("WH") >= 0) Then
            w.WriteString("Water Heater")
        ElseIf (sJobSubClass.IndexOf("WT") >= 0) Then
            w.WriteString("Water Treatment")
        Else
            w.WriteString("Other")
        End If
        w.WriteEndObject()

        w.WriteStartObject()    ' JobOriginator
        w.WriteMember("field")
        w.WriteString("JobOriginator")
        w.WriteMember("value")
        w.WriteString(Left(sJobSubClass, 2)) ' Just send back teh left two chars of the SubClass for testing
        w.WriteEndObject()


        w.WriteStartObject()  ' Market
        w.WriteMember("field")
        w.WriteString("Market")
        w.WriteMember("value")
        w.WriteString("MKT-1")
        w.WriteEndObject()

        w.WriteStartObject()  ' Store
        w.WriteMember("field")
        w.WriteString("Store")
        w.WriteMember("value")
        w.WriteStartArray()
        w.WriteStartObject()
        w.WriteMember("storeid")
        w.WriteString("301-25")
        w.WriteMember("name")
        w.WriteString("Home Depot Livermore")
        w.WriteMember("default")
        w.WriteBoolean(True)
        w.WriteEndObject()
        w.WriteStartObject()
        w.WriteMember("storeid")
        w.WriteString("307-26")
        w.WriteMember("name")
        w.WriteString("Home Depot Dublin")
        w.WriteMember("default")
        w.WriteBoolean(False)
        w.WriteEndObject()
        w.WriteEndArray()
        w.WriteEndObject()

        w.WriteStartObject()    ' PriceLevel
        w.WriteMember("field")
        w.WriteString("PriceLevel")
        w.WriteMember("value")
        w.WriteString("001")
        w.WriteEndObject()

        w.WriteEndArray()   ' End the eArray
        w.WriteEndObject()


    End Sub


    Private Function B1_Customer(ByVal sID As String, ByRef sCardCode As String, ByRef sErrorMsg As String) As Boolean

        Dim sSQL As String, DBConnectionB1 As SqlClient.SqlConnection, SQLReader As SqlClient.SqlDataReader
        Dim Command1 As New SqlClient.SqlCommand
        Dim sValue, sDescription As String, rs As SAPbobsCOM.Recordset
        Try


            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


            sSQL = "select cardcode from OCRD where U_SCR_CIS_Id = '" & sID & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sCardCode = rs.Fields.Item(0).Value
                Return True
            Else
                sErrorMsg = "Error GETCUSTOMERINFO - Customer Not Found:  " & sCardCode
                Return False
            End If


        Catch ex As Exception
            Throw ex

        End Try


    End Function
    Private Function GetDefaultStore(ByVal sJobOrig As String, ByVal sStoreNumber As String, ByRef sSToreName As String, ByRef sStoreCardCode As String, ByRef sErrorMsg As String) As Boolean
        Dim sSQL As String
        Dim Command1 As New SqlClient.SqlCommand
        Dim rs As SAPbobsCOM.Recordset

        Try

            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            sSQL = "Select CardCode, CardName from ocrd Where isnull(U_SCR_CIS_Id, '') = '' and U_SCR_JobOrig  = '" & sJobOrig & "'"
            sSQL &= " and U_SCR_StoreCode = '" & sStoreNumber & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sStoreCardCode = rs.Fields.Item(0).Value
                sSToreName = rs.Fields.Item(1).Value
                Return True
            Else
                sStoreCardCode = "None"
                sSToreName = ""
                sErrorMsg = "Error - Price Level Not Found. Job Originator: " & sJobOrig & " Store: " & sStoreNumber
                Return False
            End If

        Catch ex As Exception
            Throw ex
        End Try


    End Function
    'Private Sub GetElementStatus(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject)
    '    ' data sample
    '    '{"parameters":{"quoteid":10002,"date":"2012-12-19","pricelevel":"HD-131","jurisdiction":"GA-ATL","jobtype":"HD Tank W/H"},"elements":[{"type":"question","identifier":"Exp_Device","clientid":"122"},{"type":"question","identifier":"WH_Stand_Gas","clientid":"123"},{"type":"question","identifier":"WH_Stand_Elec","clientid":"124"},{"type":"question","identifier":"Drip_Pan","clientid":"125"}]}
    '    Dim clientid, sErrorMsg, quoteid, sStr, sTaxCode, type As String
    '    Dim objItem, objParameters As JsonObject, sIdentifier, sClientId, sQuoteId As String
    '    Dim iCount, i As Integer, EnUS As System.Globalization.CultureInfo
    '    Dim bHide As Boolean, bSelect As Boolean, bRequired As Boolean, sErrorStr, sPriceLevel, sData As String, bOK As Boolean
    '    Dim oDB_WebServ As CIS_DbServ.Db_Webserv, CISUserEncrypted As String, CISPwdEncrypted As String, ds As DataSet
    '    Dim sShipCity As String, sShipState As String, dtShipTo As DataTable

    '    objParameters = data("parameters")
    '    sTaxCode = objParameters("jurisdiction")
    '    sPriceLevel = objParameters("pricelevel")
    '    sQuoteId = objParameters("quoteid").ToString

    '    'ConnectCISWebServ(oDB_WebServ, CISUserEncrypted, CISPwdEncrypted)
    '    'sData = GetOrderData(sQuoteId, oDB_WebServ, CISUserEncrypted, CISPwdEncrypted)
    '    'ds = FromStringAsXML(sData)
    '    'dtShipTo = ds.Tables.Item("Table5")
    '    'sShipCity = dtShipTo.Rows(0).Item("ShipCity").ToString
    '    'sShipState = dtShipTo.Rows(0).Item("ShipState").ToString

    '    iCount = data("elements").length
    '    w.WriteStartObject()
    '    w.WriteMember("success")
    '    w.WriteBoolean(True)
    '    w.WriteMember("results")
    '    w.WriteStartArray()
    '    For i = 0 To iCount - 1
    '        objItem = data("elements")(i)
    '        type = objItem("type")
    '        sIdentifier = objItem("identifier")
    '        sClientId = objItem("clientid")
    '        w.WriteStartObject()
    '        w.WriteMember("type")
    '        w.WriteString(type)
    '        w.WriteMember("identifier")
    '        w.WriteString(sIdentifier)
    '        w.WriteMember("clientid")
    '        w.WriteString(sClientId)
    '        '
    '        bOK = B1_Requirement(sTaxCode, sIdentifier, sPriceLevel, bHide, bSelect, bRequired, sErrorStr)
    '        '
    '        w.WriteMember("hidden")
    '        w.WriteBoolean(bHide)
    '        w.WriteMember("selected")
    '        w.WriteBoolean(bSelect)
    '        w.WriteMember("required")
    '        w.WriteBoolean(bRequired)
    '        w.WriteEndObject()
    '    Next

    '    w.WriteEndArray()
    '    w.WriteEndObject()
    'End Sub
    Private Function B1_Requirement(ByVal sTaxCode As String, ByVal sRequirement As String, ByVal sCardCode As String, ByRef bHide As Boolean, ByRef bSelect As Boolean, ByRef bRequired As Boolean, ByRef sErrorMsg As String) As Boolean

        Dim sSQL As String
        Dim Command1 As New SqlClient.SqlCommand
        Dim sRequired As String, price As Double
        Dim rs As SAPbobsCOM.Recordset
        Dim sPermitRefId, ar() As String
        Dim state, city, county, sItemCode, sTaxable, dPermitCost, sPermitDescr As String

        Try
            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            ar = sTaxCode.Split("-")
            sPermitRefId = ar(1)

            Try
                'Check for items with price of zero

                'If this is a permit item get the price from the permit list
                sSQL = "select U_ItemCode, U_Price, U_Taxable from [@SCR_PERMITLIST]  where U_ItemCode = '" & sRequirement & "'"
                rs.DoQuery(sSQL)
                If rs.RecordCount > 0 Then
                    'It is a permit item
                    price = GetPermitPrice(sPermitRefId, sRequirement, sTaxable, dPermitCost, sPermitDescr)
                Else
                    price = GetItemPrice(sCardCode, sRequirement, 1, Now)
                End If

                If price = 0 Then
                    sRequired = "N"
                Else
                    sRequired = "Y"
                End If
                If sRequired = "Y" Then
                    bHide = False
                    bSelect = False
                    bRequired = True
                Else
                    bHide = True
                    bSelect = False
                    bRequired = False
                End If
                Return True
            Catch
                'if price errors then continue and look for a requirement
            End Try

            GetStateCountyCity(sPermitRefId, state, county, city)

            sSQL = "select U_Required from [@SCR_REQLIST] "
            sSQL &= " where U_State = '" & state & "'"
            sSQL &= " and U_county = '" & county & "'"
            sSQL &= " and U_Reqirmnt = '" & sRequirement & "'"
            If city.Trim <> "" Then
                sSQL &= " and U_City = '" & city & "'"
            End If
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sRequired = rs.Fields.Item(0).Value
                If sRequired = "Y" Then
                    bHide = False
                    bSelect = False
                    bRequired = True
                Else
                    bHide = True
                    bSelect = False
                    bRequired = False
                End If
            Else
                sErrorMsg = "B1_Requirement - Not Found " & sRequirement & " jurisdiction: " & sTaxCode
                bHide = True
                bSelect = False
                bRequired = False
                Return False
            End If

            Return True

        Catch ex As Exception
            Throw ex
        End Try

    End Function
    Private Function GetShipToInfo(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal obj As JsonObject)
        '{"parameters":"%7b%22quoteid%22%3a100001%2c%22customerid%22%3a46%2c%22customernumber%22%3a%221003747%22%2c%22date%22%3a%222013-10-17%22%2c%22customdata%22%3a%22raz_sandbox2%2c26%22%7d", "customerid":270,"customernumber":"C00292","shiptoid":100,"shiptoname":"Harrington Surgical"}

        ' data = {"parameters":{}, "customerid":10008,"shiptoid":100,"shiptoname":"Default"}
        Dim dTaxRate As Double
        Dim shipToId As Integer
        Dim shipToName As String
        Dim customernumber As String
        Dim objparameters, objItem As JsonObject

        Try

            'objparameters = obj("parameters")

            Try

                shipToId = obj("shiptoid").ToInt32

                shipToName = obj("shiptoname")

                customernumber = obj("customernumber")
            Catch ex As Exception
                Dim ex1 As New Exception("Error in JSON parameters.")
            End Try

            dTaxRate = currentOdataService.GetShipToTaxRate(customernumber, shipToName)

            w.WriteStartObject()

            w.WriteMember("success")

            w.WriteBoolean(True)

            w.WriteMember("results")

            w.WriteStartObject()

            w.WriteMember("taxrate")

            w.WriteNumber(dTaxRate)

            w.WriteEndObject()

            w.WriteEndObject()

            Return w.ToString

        Catch ex As Exception

            Dim ex1 As New Exception("GetShipToInfo: " & ex.Message)
            Throw ex1

        End Try

    End Function
    Private Function GetItemInfo(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal obj As JsonObject)
        Dim dPrice As Double, s, itemcode, cardcode As String, dDate As Date, currency As String, sData As String
        Dim objparameters, objItem As JsonObject, iCount As Integer, objitems As JsonArray, dB1Price As Double
        Dim quoteid, customerid, customernumber, dealeraccount, currencycode, itemid, dealerid, clientid As String, quantity As Double, sQuantity As String
        Dim description, PricelistToUse, sCustomerTaxable As String, dCost As Double, sTaxable, taxable As String, discount, dealerprice As Double
        Dim bp As CISDLL.B1ServiceLayer_1.SAPB1.BusinessPartner, customdata, ar(), cardcodeToUse As String
        Dim oItem As CISDLL.B1ServiceLayer_1.SAPB1.Item
        Dim EvalSystem, VATLiable As String, LstEvlPric, AvgPrice As Double, oJsonReturn As Jayrock.Json.JsonObject
        Dim ItemPriceParams As SAPB1.ItemPriceParams 'Jayrock.Json.JsonObject
        Dim ItemPriceReturnParams As New Jayrock.Json.JsonObject, sB1Currency As String, sb As StringBuilder

        '{""parameters"":{""quoteid"":150860,""customerid"":48,""customernumber"":""C00292"",""dealerid"":1,""dealeraccount"":""C00007"",""pricelist"":"""",""date"":""2019-03-11"",
        '""preferred shipping method"":"""",""default shipping notes"":"""",""hide prices in reports"":""N"",""customdata"":""raz_sandbox2,1"",""ordertype"":""C"",""currencycode"":""USD"",""msrppricelist"":"1"},
        '""items"":[{""clientid"":""1"",""itemid"":""Z300"",""quantity"":1},{""clientid"":""2"",""itemid"":""Z405"",""quantity"":1}]}

        'Return data example
        '{"success":true,"results":[{"clientid":"1","itemid":"Z300","description":"","replacement":false,"quantity":"1","taxable":"1","fields":{"Price":2291.77,"Item Cost":0,"DealerPrice":2291.77,"RubberPrice":2291.77}},{"clientid":"2","itemid":"Z405","description":"","replacement":false,"quantity":"1","taxable":"1","fields":{"Price":10,"Item Cost":0,"DealerPrice":10,"RubberPrice":10}}]}


        objparameters = ExtractParameters(obj, sExtKey)


        cardcode = objparameters("customernumber").ToString
        Try
            dealerid = objparameters("dealerid").ToString
        Catch ex As Exception
            dealerid = "1"
        End Try
        Try
            dealeraccount = objparameters("dealeraccountnumber").ToString
        Catch ex As Exception
            dealeraccount = String.Empty
        End Try

        dDate = CDate(objparameters("date"))
        currency = objparameters("currencycode")

        objitems = obj("items")

        iCount = objitems.Count


        bp = currentOdataService.GetOneBP(cardcode, "CardCode, VatLiable")
        sCustomerTaxable = "N"
        If Not IsNothing(bp) Then
            If bp.VatLiable = "vLiable" Then
                sCustomerTaxable = "Y"
            End If
        End If


        If sPriceList.Trim <> "" Then
            PricelistToUse = sPriceList.Trim
        ElseIf cardcode.Trim = "" Then

            customdata = objparameters("customdata").ToString
            ar = customdata.Split(",")
            Try
                PricelistToUse = ar(1)
            Catch ex As Exception
                Dim ex1 As New Exception("Default price list must be set up in Data Field in CIS System Options for Business One Integration.")
                Throw ex1
            End Try
        End If

        If dealerid = 1 Then 'Normal Handling
            cardcodeToUse = cardcode
        Else
            cardcodeToUse = dealeraccount
        End If



        sb = New StringBuilder("--batch_36522ad7-fc75-4b56-8c71-56071383e77c")
        '''sb.AppendLine()
        '''sb.AppendLine()


        w.WriteStartObject()
        w.WriteMember("success")
        w.WriteBoolean(True)
        w.WriteMember("results")
        w.WriteStartArray()

        For i = 0 To iCount - 1
            objItem = objitems(i)
            itemid = objItem("itemid").ToString
            clientid = objItem("clientid").ToString
            quantity = objItem("quantity").ToDouble

            'quantity = CDbl(sQuantity)


            oItem = currentOdataService.GetOneItem(itemid, "ItemCode,CostAccountingMethod,VatLiable,AvgStdPrice")



            '"EvalSystem","VATLiable", "LstEvlPric", "AvgPrice"
            sTaxable = GetTaxable(oItem.VatLiable)
            EvalSystem = oItem.CostAccountingMethod.ToString

            Dim ItemParamObject = New Jayrock.Json.JsonObject
            Dim ItemParams = New Jayrock.Json.JsonObject



            sB1Currency = ClsB1CIS.GetB1Currency(currency, oCompany)

            ItemParams("ItemCode") = itemid
            ItemParams("CardCode") = cardcode
            ItemParams("Date") = dDate.ToString("yyyyMMdd")
            ItemParams("Currency") = sB1Currency
            'ItemPriceParams.UoMEntry = "" 'if different from Inventory UOM and available
            ItemParams("UoMQuantity") = quantity 'This will discount by the quantity/price break if any
            'ItemPriceParams.InventoryQuantity = Quantity this bill cause quantity to be muliplied by price
            ItemParams("PriceList") = "0" 'non-zero price list will overwrite customer default price list
            ItemParamObject("ItemPriceParams") = ItemParams

            ''ItemPriceParams.ItemCode = itemid
            ''ItemPriceParams.CardCode = cardcode
            ''ItemPriceParams.Date = dDate.ToString("yyyy-MM-dd")
            ''ItemPriceParams.Currency = sB1Currency
            ' ''ItemPriceParams.UoMEntry = "" 'if different from Inventory UOM and available
            ''ItemPriceParams.UoMQuantity = quantity 'This will discount by the quantity/price break if any
            ' ''ItemPriceParams.InventoryQuantity = Quantity this bill cause quantity to be muliplied by price
            ''ItemPriceParams.PriceList = "0" 'non-zero price list will overwrite customer default price list

            'Dim serializer As New JavaScriptSerializer, body As Jayrock.Json.JsonObject
            'Dim params As String = serializer.Serialize(ItemParamObject)
            'params = params.Replace("sDate", "Date")

            'dPrice = GetOneItemPrice(itemid, cardcodeToUse, quantity, dDate, currency, PricelistToUse)

            'body = New Jayrock.Json.JsonObject
            'body.Add("ItemPriceParams", params)


            '''sb.AppendLine("--changeset_myChangeset001")
            '''sb.AppendLine("Content-Type: application/http")
            '''sb.AppendLine("Content-Transfer-Encoding:binary")
            '''sb.AppendLine()

            ItemPriceReturnParams = currentOdataService.Get_PostJson("POST", "CompanyService_GetItemPrice", ItemParamObject.ToString)

            '''sb.AppendLine("POST /B1s/b1s/v1/CompanyService_GetItemPrice")
            '''sb.AppendLine()
            '''sb.AppendLine(ItemParamObject.ToString)
            '''sb.AppendLine()



            dPrice = CDbl(ItemPriceReturnParams("Price").ToString)

            dealerprice = dPrice
            If dealerid <> 1 Then
                ItemParams("CardCode") = ""
                If Not IsNumeric(sMsrpPriceList) Then
                    sMsrpPriceList = "0"
                End If
                ItemParams("PriceList") = CInt(sMsrpPriceList)
                ItemParamObject("ItemPriceParams") = ItemParams


                '''sb.AppendLine("--changeset_myChangeset001")
                '''sb.AppendLine("Content-Type: application/http")
                '''sb.AppendLine("Content-Transfer-Encoding:binary")
                '''sb.AppendLine()

                ItemPriceReturnParams = currentOdataService.Get_PostJson("POST", "CompanyService_GetItemPrice", ItemParamObject.ToString)

                '''sb.AppendLine()
                '''sb.AppendLine("POST /B1s/b1s/v1/CompanyService_GetItemPrice")
                '''sb.AppendLine()
                '''sb.AppendLine(ItemParamObject.ToString)
                '''sb.AppendLine()

                dPrice = CDbl(ItemPriceReturnParams("Price").ToString)
                'dPrice = GetOneItemPrice(itemid, "", quantity, dDate, currency, sMsrpPriceList)
            End If



            'Get the cost
            If IsNumeric(sCostList) Then
                'use the configured cost list in all cases
                ItemParams("CardCode") = ""
                ItemParams("PriceList") = CInt(sCostList)
                ItemParamObject("ItemPriceParams") = ItemParams

                '''sb.AppendLine("--changeset_myChangeset001")
                '''sb.AppendLine("Content-Type: application/http")
                '''sb.AppendLine("Content-Transfer-Encoding:binary")
                '''sb.AppendLine()

                ItemPriceReturnParams = currentOdataService.Get_PostJson("POST", "CompanyService_GetItemPrice", ItemParamObject.ToString)

                '''sb.AppendLine("POST /B1s/b1s/v1/CompanyService_GetItemPrice")
                '''sb.AppendLine()
                '''sb.AppendLine(ItemParamObject.ToString)
                '''sb.AppendLine()



                dCost = CDbl(ItemPriceReturnParams("Price").ToString)
            Else
                'Just use the average or standard in OITM
                'This is then same lookup again but keeps the data in the return batch consistent.
                oItem = currentOdataService.GetOneItem(itemid, "ItemCode,CostAccountingMethod,VatLiable,AvgStdPrice")
                dCost = oItem.AvgStdPrice

            End If




            WriteOneItem(w, clientid, itemid, False, quantity, description, dPrice, dCost, sTaxable, dealerprice)



        Next i

        '''sb.AppendLine("--changeset_myChangeset001")
        '''sb.AppendLine("--batch_36522ad7-fc75-4b56-8c71-56071383e77c--")



        'currentOdataService.Get_PostJson("POST", "$batch", '''sb.ToString, "multipart/mixed;boundary=batch_36522ad7-fc75-4b56-8c71-56071383e77c")



        w.WriteEndArray() ' Array of Items
        w.WriteEndObject() ' results


    End Function
    Function ExtractParameters(ByRef data As JsonObject, skey As String) As JsonObject
        Dim sParametersJson As String = String.Empty, sParametersDecoded As String = String.Empty, s As String
        Try
            If (Not String.IsNullOrEmpty(skey)) Then
                sParametersJson = data("parameters")
                sParametersJson = Decrypt(skey, sParametersJson)
            Else
                sParametersJson = Jayrock.Json.Conversion.JsonConvert.ExportToString(data("parameters"))
                If sParametersJson.Substring(0, 1) = "[" Or sParametersJson.Substring(0, 1) = "'" Then
                    sParametersJson = sParametersJson.Substring(2, sParametersJson.Length - 4)
                End If
                If sParametersJson.Substring(0, 3) = "%22" Then
                    sParametersJson = sParametersJson.Substring(3, sParametersJson.Length - 6)
                End If

            End If
            sParametersDecoded = HttpUtility.UrlDecode(sParametersJson)


            Return CType(Jayrock.Json.Conversion.JsonConvert.Import(sParametersDecoded), JsonObject)
        Catch ex As Exception
            s = ex.Message
            Dim ex1 As New Exception("Error in ExtractParameters: " & s)
            Throw ex1
            Return Nothing
        End Try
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
    Private Sub WriteOneItem(ByRef w As Jayrock.Json.JsonTextWriter, ByVal clientid As String, ByVal itemid As String, ByVal replacement As Boolean, ByVal quantity As String, description As String, Price As Double, dCost As Double, sTaxable As String, dealerprice As Double)
        Dim iTaxable As Integer

        w.WriteStartObject()
        ' The uniqueid is required to be passed back to the client.  It has value to the client only
        '   but helps to identify the unique product record since itemid may be duplicated
        w.WriteMember("clientid")
        w.WriteString(clientid)
        ' The itemid is required.
        w.WriteMember("itemid")
        w.WriteString(itemid)
        w.WriteMember("description")
        w.WriteString(description)
        ' replacement is optional - if omitted assume false
        w.WriteMember("replacement")
        w.WriteBoolean(replacement)
        ' quantity is optional - if omitted the existing quantity will be used
        w.WriteMember("quantity")
        w.WriteString(quantity)
        w.WriteMember("taxable")
        w.WriteString(sTaxable)
        w.WriteMember("fields")
        w.WriteStartObject()
        '
        w.WriteMember("Price")
        w.WriteNumber(Price)
        'w.WriteMember("Markup")
        'w.WriteNumber(markup)
        'w.WriteMember("Base Price")
        'w.WriteNumber(dbaseprice)
        w.WriteMember("Item Cost")
        w.WriteNumber(dCost)
        w.WriteMember("DealerPrice")
        w.WriteNumber(dealerprice)
        ' w.WriteMember("Commission")
        ' w.WriteNumber(commission)
        ' w.WriteMember("Delta Cut")
        'w.WriteNumber(deltacut)
        'w.WriteMember("Delta Pct")
        'w.WriteNumber(deltapct)
        w.WriteMember("RubberPrice")
        w.WriteNumber(Price)
        w.WriteEndObject() ' fields
        w.WriteEndObject() ' item array object

    End Sub
    Private Function GetOneItemPrice(ItemCode As String, CardCode As String, Quantity As Double, dDate As Date, currency As String, pricelist As Integer) As Double
        Dim dPrice As Double, sDocCur As String, s, sB1Currency As String
        Dim oSBObob As SAPbobsCOM.SBObob, rs As SAPbobsCOM.Recordset


        Try

            sB1Currency = ClsB1CIS.GetB1Currency(currency, oCompany)

            If bServiceLayer Then
                Dim ItemPriceParams As Jayrock.Json.JsonObject
                Dim ItemPriceReturnParams As New Jayrock.Json.JsonObject


                ItemPriceParams.Add("CardCode", CardCode)
                ItemPriceParams.Add("ItemCode", ItemCode)
                ItemPriceParams.Add("Currency", sB1Currency)
                ItemPriceParams.Add("Date", dDate.ToString("yyyy-MM-dd"))
                ItemPriceParams.Add("UoMQuantity", Quantity)
                ItemPriceParams.Add("InventoryQuantity", 0)
                ItemPriceParams.Add("PriceList", "0")


                'ItemPriceParams.ItemCode = ItemCode
                'ItemPriceParams.CardCode = CardCode
                'ItemPriceParams.Date = dDate.ToString("yyyy-MM-dd")
                'ItemPriceParams.Currency = sB1Currency
                ''ItemPriceParams.UoMEntry = "" 'if different from Inventory UOM and available
                'ItemPriceParams.UoMQuantity = Quantity 'This will discount by the quantity/price break if any
                ''ItemPriceParams.InventoryQuantity = Quantity this bill cause quantity to be muliplied by price
                'ItemPriceParams.PriceList = pricelist 'non-zero price list will overwrite customer default price list

                'ItemPriceReturnParams = currentOdataService.GetItemPrice(ItemPriceParams)

                dPrice = 0




                'If anyone needs these
                'ItemPriceParams.UoMEntry = ""
                'ItemPriceParams.UoMQuantity = 0
                'ItemPriceParams.BlanketAgreementNumber = 0
                'ItemPriceParams.BlanketAgreementLine = 0

            Else

                oSBObob = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoBridge)
                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
                rs = oSBObob.GetItemPrice(CardCode, ItemCode.Trim, Quantity, dDate)


                If rs.RecordCount > 0 Then
                    dPrice = rs.Fields.Item(0).Value
                    sDocCur = rs.Fields.Item(1).Value
                    If IsNothing(sDocCur) Then
                        sDocCur = ""
                    End If
                    'Match Currency????
                End If


            End If


            Return dPrice

        Catch ex As Exception
            s = "GetOneItemPrice " & ItemCode.Trim & " " & ex.Message
            Dim ex1 As New Exception(s)
            Throw ex1
        End Try


    End Function
    Private Function GetItemInfo_old(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject) As String
        Dim dtDate As Date, sDate, pricelevel, jurisdiction, jobtype, jobtype_det, itemid, taxable As String
        Dim quantity, price, commission, deltacut, deltapct As Double
        Dim clientid, sErrorMsg, quoteid, sStr As String, bPermits As Boolean
        Dim objItem, objParameters As JsonObject
        Dim iCount, i As Integer, EnUS As System.Globalization.CultureInfo
        ' data sample - items is an array of one or many
        ' data = "{"parameters":{"quoteid":10002,"date":"2012-12-19","pricelevel":"HD-131","jurisdiction":"GA-ATL","jobtype":"HD Solar W/H"},"items":[{"clientid":1,"itemid":"AP-HD-FLAT-S-0001","quantity":1, "jobtype":""}, {"clientid":2,"itemid":"AP-HD-FLAT-S-0001","quantity":2, "jobtype":"HD Solar W/H"}, {"clientid":3,"itemid":"AP-HD-FLAT-S-0002","quantity":1, "jobtype":""}, {"clientid":4,"itemid":"AP-HD-FLAT-S-0003","quantity":1, "jobtype":""}, {"clientid":5,"itemid":"AP-HD-FLAT-S-0004","quantity":1, "jobtype":""}]}
        ' data = "{"parameters":{"quoteid":10002,"date":"2012-12-19","pricelevel":"HD-131","jurisdiction":"GA-ATL","jobtype":"HD Solar W/H"},"items":[{"clientid":"0","itemid":"AP-HD-FLAT-S-0001","quantity":1,"jobtype":"HD Tank W/H"}]}"
        ' data = "{"parameters":{"quoteid":10002,"date":"2013-01-18","pricelevel":"GACUST1","jurisdiction":"GA-ATL","jobtype":"HD Tank W/H"},"items":[{"clientid":"0","itemid":"Permits-Tank-WH","quantity":1,"jobtype":""}]}"
        EnUS = System.Globalization.CultureInfo.CreateSpecificCulture("en-US")

        objParameters = data("parameters")
        quoteid = objParameters("date").ToString
        sDate = objParameters("date").ToString
        dtDate = Date.Parse(sDate, EnUS)
        pricelevel = objParameters("pricelevel").ToString
        jurisdiction = objParameters("jurisdiction").ToString
        jobtype = objParameters("jobtype").ToString


        w.WriteStartObject()
        w.WriteMember("success")
        w.WriteBoolean(True)
        w.WriteMember("results")
        w.WriteStartArray()

        iCount = data("items").length

        For i = 0 To iCount - 1
            objItem = data("items")(i)
            itemid = objItem("itemid")
            clientid = objItem("clientid").ToString
            quantity = objItem("quantity").ToDouble
            Try
                jobtype_det = objItem("jobtype").ToString
            Catch
                jobtype_det = ""
            End Try
            If jobtype_det.Trim = "" Then
                jobtype_det = jobtype
            End If

            'If (Not String.IsNullOrEmpty(itemid)) Then

            'bPermits = B1_GetPermitList(w, clientid, itemid, jurisdiction, quantity, sErrorMsg)
            'If Not bPermits Then
            B1_GetItemInfo(pricelevel, jobtype_det, itemid, quantity, price, commission, deltacut, taxable, jurisdiction, dtDate, sErrorMsg, deltapct)
            WriteOneItem(w, clientid, itemid, False, quantity, taxable, price, commission, deltacut, deltapct)
            'End If

        Next
        w.WriteEndArray() ' Array of Items
        w.WriteEndObject() ' results

        Return w.ToString
    End Function

    'Private Sub WriteOneItem(ByRef w As Jayrock.Json.JsonTextWriter, ByVal clientid As String, ByVal itemid As String, ByVal replacement As Boolean, ByVal quantity As String, ByVal taxable As String, ByVal price As Double, ByVal commission As Double, ByVal deltacut As Double, deltapct As Double)

    '    w.WriteStartObject()
    '    ' The uniqueid is required to be passed back to the client.  It has value to the client only
    '    '   but helps to identify the unique product record since itemid may be duplicated
    '    w.WriteMember("clientid")
    '    w.WriteString(clientid)
    '    ' The itemid is required.
    '    w.WriteMember("itemid")
    '    w.WriteString(itemid)
    '    ' replacement is optional - if omitted assume false
    '    w.WriteMember("replacement")
    '    w.WriteBoolean(replacement)
    '    ' quantity is optional - if omitted the existing quantity will be used
    '    w.WriteMember("quantity")
    '    w.WriteString(quantity)
    '    ' description is optional - if omitted the description will not be changed
    '    '   note:  It is not clear yet if we need to support changing the description in QB/CONFIG
    '    'w.WriteMember("description")
    '    'w.WriteString("")
    '    ' taxable is optional - if omitted the taxable status of the item will be retrieved from the
    '    '   CIS database
    '    w.WriteMember("taxable")
    '    w.WriteString(taxable)
    '    'fields are optional - if fields exist then any field that maps to a Model Builder Field 
    '    ' (case sensitive) willb eupdated.  You do not have to include all fields.  Only those present 
    '    ' will be updated
    '    w.WriteMember("fields")
    '    w.WriteStartObject()

    '    w.WriteMember("Price")
    '    w.WriteNumber(price)
    '    w.WriteMember("Commission")
    '    w.WriteNumber(commission)
    '    w.WriteMember("Delta Cut")
    '    w.WriteNumber(deltacut)
    '    w.WriteMember("Delta Pct")
    '    w.WriteNumber(deltapct)
    '    w.WriteEndObject() ' fields
    '    w.WriteEndObject() ' item array object



    'End Sub
    Private Function B1_GetItemInfo(ByVal sCardCode As String, ByVal sJobType As String, ByVal sItemCode As String, ByVal quantity As Double, ByRef price As Double, ByRef commission As Double, ByRef deltacut As Double, ByRef sTaxable As String, ByVal jurisdiction As String, ByVal dtDate As Date, ByRef sErrorMsg As String, ByRef deltapct As Double) As Boolean

        Dim sSQL As String, DBConnectionB1 As SqlClient.SqlConnection, SQLReader As SqlClient.SqlDataReader
        Dim Command1 As New SqlClient.SqlCommand
        Dim dPermitCost, dFlatAmt As Double
        Dim sFlatAmount As String, rs As SAPbobsCOM.Recordset
        Dim sPermitRefId, sPermitDescr, ar() As String


        Try
            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            ar = jurisdiction.Split("-")
            sPermitRefId = ar(1)



            'If this is a permit item get the price from the permit list
            sSQL = "select U_ItemCode, U_Price, U_Taxable from [@SCR_PERMITLIST]  where U_ItemCode = '" & sItemCode & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                'It is a permit item
                price = GetPermitPrice(sPermitRefId, sItemCode, sTaxable, dPermitCost, sPermitDescr)
                commission = 0.0 'no commission
                deltapct = GetDeltaCut(sJobType)
                deltacut = Math.Round(price * deltapct / 100, 2)
                If price = 0 Then
                    quantity = 0
                End If
                Return True

            End If



            sSQL = "Select t1.Price, isnull(t1.U_SCR_Taxable, '0'), isnull(t1.U_SCR_Commission, '0'), isnull(t1.U_SCR_FlatAmount, '0') , isnull(t2.U_SCRDeltaPct, 0)  "
            sSQL &= " from OCRD t0  inner join itm1  t1 on t1.PriceList = t0.listnum and t1.ItemCode = '" & sItemCode & "'"
            sSQL &= " inner join OPRC t2 on DimCode = 5 and PrcCode = '" & sJobType & "'"
            sSQL &= " where t0.CardCode = '" & sCardCode & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                'price = Math.Round(rs.Fields.Item(0).Value, 2)
                price = GetItemPrice(sCardCode, sItemCode, quantity, dtDate)
                sTaxable = GetTaxable(rs.Fields.Item(1).Value)
                commission = rs.Fields.Item(2).Value
                sFlatAmount = rs.Fields.Item(3).Value
                deltapct = rs.Fields.Item(4).Value
                If sFlatAmount.Contains("%") Then
                    'If there is a percent sign then calculate the delta cut using it
                    deltapct = CDbl(sFlatAmount.Replace("%", ""))
                    deltacut = Math.Round(price * deltapct / 100, 2)
                ElseIf Math.Round(CDbl(sFlatAmount), 2) = 0.0 Then
                    'Use the rate from the jobtype
                    deltacut = Math.Round(price * deltapct / 100, 2)
                Else
                    'Use the value
                    deltacut = CDbl(sFlatAmount)
                    deltapct = Math.Round((deltacut / price * 100), 2)

                End If

                Return True


            Else

                If sCardCode = "None" Then
                    sTaxable = 0
                    commission = 0
                    deltacut = 0
                    price = 0
                    deltapct = 0
                    Return True
                End If
                sErrorMsg = " - Price Data Not Found. Business Partner: " & sCardCode & " JobType: " & sJobType & " Item Code: " & sItemCode
                Dim ex As New Exception(sErrorMsg)
                Throw ex

            End If

        Catch ex As Exception
            sErrorMsg = "Error GETITEMINFO " & ex.Message
            Dim ex1 As New Exception(sErrorMsg)
            Throw ex1

        End Try



    End Function
    Private Function GetPermitPrice(RefPermitID As String, sItemCode As String, ByRef sTaxable As String, ByRef dPermitCost As Double, ByRef sPermitDescr As String) As Double

        Dim rs As SAPbobsCOM.Recordset, sSQL As String, dPrice, dCityPrice, dCountyPrice, dCityCost, dCountyCost As Double
        Dim city As String, state As String, County As String
        Dim sTaxCity, sTaxCounty As String

        GetStateCountyCity(RefPermitID, state, County, city)

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        'Get County Price
        dCountyPrice = 0
        dCountyCost = 0
        sTaxCounty = "N"
        sSQL = "Select U_price, U_Taxable, U_Cost   from [@SCR_PERMITLIST] "
        sSQL &= " Where U_State = '" & state & "'"
        sSQL &= " and U_County = '" & County & "'"
        sSQL &= " and U_ItemCode = '" & sItemCode & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            dCountyPrice = rs.Fields.Item(0).Value
            sTaxCounty = rs.Fields.Item(1).Value
            dCountyCost = rs.Fields.Item(2).Value
        End If

        'Get City Price
        sTaxCity = "N"
        dCityPrice = 0
        dCityCost = 0
        If city <> "" Then
            sSQL = "Select U_price, U_Taxable, U_Cost    from [@SCR_PERMITLIST] "
            sSQL &= " Where U_State = '" & state & "'"
            sSQL &= " and U_County = '" & County & "'"
            sSQL &= " and U_City = '" & city & "'"
            sSQL &= " and U_ItemCode = '" & sItemCode & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                dCityPrice = rs.Fields.Item(0).Value
                sTaxCity = rs.Fields.Item(1).Value
                dCityCost = rs.Fields.Item(2).Value
            End If
        End If

        If dCityPrice > dCountyPrice Then
            dPrice = dCityPrice
        ElseIf dPrice > dCityPrice Then
            dPrice = dCountyPrice
        Else 'They are equal
            dPrice = dCountyPrice
        End If


        If dCityCost > dCountyCost Then
            dPermitCost = dCityCost
            sTaxable = sTaxCity
        ElseIf dCountyCost > dCityCost Then
            dPermitCost = dCountyCost
            sTaxable = sTaxCounty
        Else 'They are equal
            dPermitCost = dCountyCost
            sTaxable = sTaxCounty
        End If

        If city.Trim = "" Then
            sPermitDescr = County & " County " & state
        Else
            sPermitDescr = city & ", " & County & " County " & state
        End If

        sTaxable = GetTaxable(sTaxable)

        Return dPrice


    End Function

    Private Sub GetStateCountyCity(sCode As String, ByRef state As String, ByRef county As String, ByRef city As String)

        Dim rs As SAPbobsCOM.Recordset, sSQL As String, dPrice As Double

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "Select U_State, U_County, U_City  from [@SCR_PERMITLIST] Where Code = '" & sCode & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            state = rs.Fields.Item(0).Value
            county = rs.Fields.Item(1).Value
            city = rs.Fields.Item(2).Value
        Else
            Dim ex As New Exception("GetPermitPrice - Not Found: " & sCode)
            Throw ex
        End If

    End Sub

    Private Function GetTaxable(ByVal sTaxable As String) As String
        If sTaxable = "Y" Or sTaxable = "1" Or sTaxable = SAPbobsCOM.BoYesNoEnum.tYES.ToString Then
            Return "1"
        Else
            Return "0"
        End If

    End Function
    Private Function GetDeltaCut(sJobType As String) As Double
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, taxrate As Double, dDeltaCut As Double

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "Select U_SCRDeltaPct  from OPRC where DimCode = 5 and PrcCode = '" & sJobType & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            dDeltaCut = rs.Fields.Item(0).Value
        Else
            dDeltaCut = 0
        End If

        Return dDeltaCut

    End Function

    Public Function GetItemPrice(ByVal cardCode As String, ByVal itemCode As String, ByVal amount As Double, ByVal refDate As Date) As Double
        Dim vObj As SAPbobsCOM.SBObob, dPrice As Double
        Dim rs As SAPbobsCOM.Recordset
        Dim strResult As String
        Dim errResult As String

        If itemCode.Trim = "" Then
            dPrice = 0
            Return dPrice
        End If

        Try

            vObj = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoBridge)
            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            rs = vObj.GetItemPrice(cardCode, itemCode, amount, refDate)

            If rs.RecordCount > 0 Then
                dPrice = rs.Fields.Item(0).Value
            End If

            Return dPrice

        Catch ex As Exception
            Dim ex1 As New Exception("GetItemPrice " & ex.Message)
            Throw ex1
        End Try


    End Function
    Private Function CheckState(sState As String) As Boolean

        Return alState.Contains(UCase(sState))


    End Function

    Private Function ValidateAddress(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject) As String

        Dim sJurisdiction, sPostalcode As String
        Dim serviced As String = ""
        Dim oValidateGEO As ClsValidateGEO, bOK As String, obj As Object, s As String, sMSG As String
        Dim city, state, county, municipal_status, postalcode, municipal_name, sMunicipal As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, taxrate As Double
        Dim sAddressType, scitysave, sstatesave, spostalsave As String, sJurisdictionPermit, sRefPermitId As String
        Dim sMessage, address1, address2, address3 As String

        'data sample
        'data in = {"addresstype":"SHIPTO","adress1":"999 E Street","address2":"","address3":"","city":"Brentwood","state":"CA","postalcode":"30097","country":"USA","jurisdiction":"", "serviced":""}
        'data from geocoder = {"success":true,"message":"Address Valid","city":"Decatur","state":"GA","postalcode":"30033","county_status":"Match Found","county_name":"DeKalb","municipal_status":"Un-incorporated","municipal_name":""}

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sAddressType = data("addresstype")

        If (sAddressType = "SHIPTO") Then

            scitysave = data("city")
            sstatesave = data("state")
            spostalsave = data("postalcode")
            address1 = data("address1")
            address2 = data("address2")
            address3 = data("address3")

            oValidateGEO = New ClsValidateGEO
            bOK = oValidateGEO.HandleUSGeoCoder(source, w, data)

            sMessage = ""

            If bOK = False Then
                city = scitysave
                state = sstatesave
                postalcode = spostalsave

                If city.Trim = "" Or state.Trim = "" Then
                    sMSG = "Address not found in this zip code. City and State required."
                    Dim ex As New Exception(sMSG)
                    Throw ex

                End If

                sJurisdiction = LookupTaxCode(state, city, county, taxrate)

                Try
                    sRefPermitId = GetRefPermitID(state, county, city)
                Catch ex As Exception
                    sRefPermitId = GetRefPermitID(state, county, "")
                End Try

                sMessage = "Address not verified.  Using: " & city & ", " & state

                'sSQL = " select U_TaxCode, U_price, U_County  from [@SCR_PERMITLIST] "
                'sSQL &= " where U_ItemCode like 'pmt-wh-tk-el%'"
                'sSQL &= " and U_State = '" & sstatesave & "'"
                'sSQL &= " and U_City = '" & scitysave & "'"
                'rs.DoQuery(sSQL)
                'If rs.RecordCount > 0 Then
                '    sJurisdiction = rs.Fields.Item(0).Value
                '    sSQL = " select rate from ostc"
                '    sSQL &= " where code = '" & sJurisdiction & "'"
                '    rs.DoQuery(sSQL)
                '    If rs.RecordCount > 0 Then
                '        taxrate = rs.Fields.Item(0).Value
                '    Else
                '        Return w.ToString
                '    End If
                'Else
                '    Return (w.ToString)
                'End If

            Else 'Address is valid from GEOCoder

                data = CType(Jayrock.Json.Conversion.JsonConvert.Import(w.ToString), JsonObject)
                s = w.ToString

                postalcode = data("postalcode")
                city = data("city")
                state = data("state")
                county = data("county")
                municipal_status = data("municipal_status")
                municipal_name = data("municipal_name")
                If municipal_status = "Un-incorporated" Then
                    sMunicipal = "N"
                Else
                    sMunicipal = "Y"
                End If

                'Get the tax code
                If sMunicipal = "Y" Then
                    sSQL = " select code, rate from ostc"
                    sSQL &= " where U_SCR_State = '" & state & "'"
                    sSQL &= " and U_SCR_County = '" & county & "'"
                    sSQL &= " and U_SCR_city = '" & municipal_name & "'"
                    sSQL &= " and U_SCR_Municipl = 'Y'"
                    rs.DoQuery(sSQL)
                    If rs.RecordCount > 0 Then
                        sJurisdiction = rs.Fields.Item(0).Value
                        'taxrate = rs.Fields.Item(1).Value
                    Else

                        sSQL = " select code, rate from ostc"
                        sSQL &= " where U_SCR_State = '" & state & "'"
                        sSQL &= " and U_SCR_County = '" & county & "'"
                        sSQL &= " and U_SCR_Municipl = 'N'"
                        rs.DoQuery(sSQL)
                        If rs.RecordCount > 0 Then
                            sJurisdiction = rs.Fields.Item(0).Value
                            'taxrate = rs.Fields.Item(1).Value
                        Else
                            sMSG = "Tax not found for State: " & state & " County: " & county & "City: " & city
                            Dim ex1 As New Exception(sMSG)
                            Throw ex1
                        End If
                    End If
                Else 'Not municipal
                    sSQL = " select code, rate from ostc"
                    sSQL &= " where U_SCR_State = '" & state & "'"
                    sSQL &= " and U_SCR_County = '" & county & "'"
                    sSQL &= " and U_SCR_Municipl = 'N'"
                    rs.DoQuery(sSQL)
                    If rs.RecordCount > 0 Then
                        sJurisdiction = rs.Fields.Item(0).Value
                        'taxrate = rs.Fields.Item(1).Value
                    Else
                        sMSG = "Tax not found for State: " & state & " County: " & county & "City: " & city
                        Dim ex As New Exception(sMSG)
                        Throw ex
                    End If

                End If

                taxrate = GetTaxRate(sJurisdiction)


                sRefPermitId = GetRefPermitID(state, county, city)


            End If

            sJurisdictionPermit = sJurisdiction & "-" & sRefPermitId


            'Is it in a service area
            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            sSQL = "Select U_PostalCode, *  from [@SCR_STOREZIP] where U_Postalcode = '" & postalcode & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                serviced = "1"
            Else
                'sSQL = "Select top 1 cast(U_PostalCode as integer), *  from [@SCR_STOREZIP] where cast(U_PostalCode as integer) >" & postalcode & " order by cast(U_PostalCode as integer)"
                serviced = "0"
            End If



            w = New Jayrock.Json.JsonTextWriter
            w.WriteStartObject()
            w.WriteMember("success")
            w.WriteBoolean(True)
            w.WriteMember("message")
            w.WriteString(sMessage)
            w.WriteMember("postalcode")
            w.WriteString(postalcode)
            w.WriteMember("jurisdiction")
            w.WriteString(sJurisdictionPermit)
            w.WriteMember("address1")
            w.WriteString(address1)
            w.WriteMember("address2")
            w.WriteString(address2)
            w.WriteMember("address3")
            w.WriteString(address3)
            w.WriteMember("state")
            w.WriteString(state)
            w.WriteMember("county")
            w.WriteString(county)
            w.WriteMember("city")
            w.WriteString(city)
            w.WriteMember("taxrate")
            w.WriteNumber(taxrate)
            w.WriteMember("serviced")
            w.WriteString(serviced)
            w.WriteEndObject()

        Else
            Dim ex As New Exception("Invalid Address Type")
            Throw ex
        End If
        Return w.ToString
    End Function
    Private Function GetTaxRate(sJurisdiction As String) As Double
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, dRate As Double, sTaxCode As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "Select sum(isnull(t1.Rate,0))"
        sSQL &= " from stc1 T0 inner join OSTA t1 on t1.Code = t0.STACode "
        sSQL &= " where STCCode = '" & sJurisdiction & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            dRate = rs.Fields.Item(0).Value
            Return dRate
        Else
            Return 0
        End If

    End Function


    Private Function LookupTaxCode(state As String, city As String, ByRef county As String, ByRef taxrate As Double) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, dRate As Double, sTaxCode As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        taxrate = 0

        sSQL = " select code, rate, U_SCR_County from ostc"
        sSQL &= " where U_SCR_State = '" & state & "'"
        'sSQL &= " and U_SCR_County = '" & county & "'"
        sSQL &= " and U_SCR_city = '" & city & "'"
        'sSQL &= " and U_SCR_Municipl = 'Y'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sTaxCode = rs.Fields.Item(0).Value
            'taxrate = rs.Fields.Item(1).Value
            county = rs.Fields.Item(2).Value
        Else
            Dim ex As New Exception("TaxCode - not found: " & state & "-" & city)
            Throw ex
        End If


        taxrate = GetTaxRate(sTaxCode)


        Return sTaxCode

    End Function

    Private Function GetRefPermitID(sState As String, ByRef sCounty As String, sCity As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, dPrice As Double, sRefPermitId As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


        sSQL = "Select Code, U_County from [@SCR_PERMITLIST]"
        sSQL &= " Where U_ItemCode = 'PMT-WH-TK-GAS-0001'"
        sSQL &= " and U_state = '" & sState & "'"
        If sCounty <> "" Then
            sSQL &= " and U_County = '" & sCounty & "'"
        End If
        sSQL &= " and U_City like  '" & sCity & "%'"
        rs.DoQuery(sSQL)
        If rs.RecordCount < 1 Then
            sSQL = "Select Code, U_County from [@SCR_PERMITLIST]"
            sSQL &= " Where U_ItemCode = 'PMT-WH-TK-GAS-0001'"
            sSQL &= " and U_state = '" & sState & "'"
            If sCounty <> "" Then
                sSQL &= " and U_County = '" & sCounty & "'"
            End If
            rs.DoQuery(sSQL)
            If rs.RecordCount < 1 Then
                Dim ex As New Exception("GetRefPermitID - not found: " & sState & "-" & sCounty & "-" & sCity)
                Throw ex
            End If

        End If

        sRefPermitId = rs.Fields.Item(0).Value

        If sCounty = "" Then
            sCounty = rs.Fields.Item(1).Value
        End If

        Return sRefPermitId

    End Function

    'Private Function CreateSCRLog() As Boolean
    '    Dim sSQL As String, rs As SAPbobsCOM.Recordset, sMSG As String, bOK As Boolean

    '    Try

    '        Trace.WriteLine("OCST")

    '        alState = New ArrayList
    '        sSQL = "Select Code from ocst"
    '        rs.DoQuery(sSQL)
    '        Do While Not rs.EoF
    '            alState.Add(rs.Fields.Item(0).Value)
    '            rs.MoveNext()
    '        Loop


    '        Return True


    '    Catch ex As Exception
    '        sMSG = "CreateSCRLog Error: " & ex.Message
    '        Trace.WriteLine("CreateSCRLog Error: " & ex.Message)
    '        Return False
    '    End Try

    'End Function

    Public Sub EmitErrorBlock(ByRef w As Jayrock.Json.JsonTextWriter, ByVal msgText As String)
        w = New Jayrock.Json.JsonTextWriter
        w.WriteStartObject()
        w.WriteMember("success")
        w.WriteBoolean(False)
        w.WriteMember("messages")
        w.WriteStartArray()
        w.WriteString(msgText)
        w.WriteEndArray()
        w.WriteEndObject()

        Trace.WriteLine(msgText)
        'Trace.Flush()

    End Sub
    Public Shared Function ConnectToB1ServiceLayer(oPerform As clsPerform, bLogin As Boolean, ByRef sMsg As String) As Boolean

        Try




            oPerform.strCurrentServiceURL = System.Configuration.ConfigurationManager.AppSettings("B1ServiceLayer")

            oPerform.bServiceLayer = True

            oPerform.currentConnectionInfo.CompanyDB = System.Configuration.ConfigurationManager.AppSettings("SAPDBName").Trim
            oPerform.currentConnectionInfo.UserName = System.Configuration.ConfigurationManager.AppSettings("SAPUser").Trim
            oPerform.currentConnectionInfo.Password = System.Configuration.ConfigurationManager.AppSettings("SAPPassword").Trim


            Trace.WriteLine("Connecting to Service Layer: " & oPerform.currentConnectionInfo.CompanyDB.Trim & " User: " & oPerform.currentConnectionInfo.UserName & " " & Now.ToString("yyyyMMdd:hh-mm:ss"))





            If oPerform.LoginLogoutAction(bLogin, sMsg) = False Then
                Dim ex1 As New Exception(sMsg)
                Throw ex1
            End If


            oPerform.InitConstants(oPerform.currentOdataService)


            'oPerform.GetOrderPages()
            ClsB1CIS.currentOdataService = oPerform.currentOdataService
            ClsB1CIS.bServiceLayer = oPerform.bServiceLayer


            Return True

        Catch ex As Exception

            sMsg = "Error in ConnectToB1ServiceLayer: " & ex.Message

            Return False
        End Try




    End Function
    Public Function LoginLogoutAction(blogin As Boolean, ByRef sMsg As String) As Boolean
        Dim oB1session As B1ServiceLayer_1.SAPB1.B1Session, oJson As Jayrock.Json.JsonObject, sBody As String

        Try

            If blogin Then

                'currentOdataService.InitServiceContainer(strCurrentServiceURL)

                'sBody = "{""CompanyDB"":""C5252580_MEETING_61"",""UserName"":""sapaddonuser5"", ""Password"":""SAPUser061""}"
                'oJson = currentOdataService.Get_PostJson("Login", "POST", sBody)

                'oJson = currentOdataService.POST_Login("POST", "Login", sBody)


                'SetResultMessage("Please wait while login...")
                'ReadUserInput()
                currentOdataService.InitServiceContainer(strCurrentServiceURL)

                If Not currentConnectionInfo.IsValid() Then
                    sMsg = "LoginLogoutAction: Make sure correct user name, password and company database provided"
                    'Dim ex As New Exception(sMsg)
                    Return False
                End If





                'oB1session = currentOdataService.LoginServer_1(currentConnectionInfo) 'B1Session
                oB1session = currentOdataService.LoginServer(currentConnectionInfo) 'B1Session

                If oB1session IsNot Nothing Then
                    bConnected = True
                    Dim strDisplay As String = currentOdataService.GetRequestHeaders() + currentOdataService.GetResponsetHeaders() + Newtonsoft.Json.JsonConvert.SerializeObject(oB1session, Newtonsoft.Json.Formatting.Indented)
                    'button_LoginLogout.Text = "Logout"
                    'button_LoginLogout.BackColor = Color.LightGreen
                    'SetResultMessage(strDisplay)
                    'button_InitData.Enabled = True
                    sMsg = strDisplay
                Else
                    'button_LoginLogout.BackColor = Color.Red
                    bConnected = False
                    'button_LoginLogout.Text = "Login"
                    sMsg = "Failed to login, please make sure server is running and the credentials are correct."
                    Return False
                End If
            Else
                bConnected = False
                currentOdataService.LogoutServer()
                'button_Prev.Enabled = False
                'button_Next.Enabled = False
                'groupBox_InsertOrder.Enabled = False
                'button_InitData.Enabled = False
                'button_GetOrderPages.Enabled = False
                'button_LoginLogout.Text = "Login"
                'button_LoginLogout.BackColor = Color.Empty
                'SetResultMessage("Logout from service successfully")
                sMsg = "Logout from service successful!"
            End If

            Return True

        Catch ex As Exception

            sMsg = "LoginLogoutAction: " & ex.Message
            Return False

        End Try

    End Function

    Public Shared Function ConnectToB1(ByRef oCompanyOut As SAPbobsCOM.Company) As Boolean

        Dim SAPUser, ServerName, LicenseServer, SQLVersion, DBUser, DBPassword, SAPDBName, SAPPassword, sUseTrusted As String, bUseTrusted As Boolean
        Dim sbConnection As New System.Text.StringBuilder, oCompany As SAPbobsCOM.Company

        Try
            oCompany = oCompanyOut

            ServerName = System.Configuration.ConfigurationManager.AppSettings("ServerName")
            LicenseServer = System.Configuration.ConfigurationManager.AppSettings("LicenseServer")
            SQLVersion = System.Configuration.ConfigurationManager.AppSettings("SQLVersion")
            DBPassword = System.Configuration.ConfigurationManager.AppSettings("DBPassword")
            DBUser = System.Configuration.ConfigurationManager.AppSettings("DBUser")
            SAPDBName = System.Configuration.ConfigurationManager.AppSettings("SAPDBName")
            SAPUser = System.Configuration.ConfigurationManager.AppSettings("SAPUser")
            SAPPassword = System.Configuration.ConfigurationManager.AppSettings("SAPPassword")
            If 1 = 2 Then
                SAPDBName = "SBOTESTUS"
                SAPUser = "manager"
                SAPPassword = "Duffy01!"

            End If
            Try
                sUseTrusted = System.Configuration.ConfigurationManager.AppSettings("UseTrusted")
                If UCase(sUseTrusted.Trim) = "TRUE" Then
                    bUseTrusted = True
                Else
                    bUseTrusted = False
                End If
            Catch ex As Exception
                bUseTrusted = False
            End Try


            Trace.WriteLine("Connecting B1. Company: " & SAPDBName.Trim & " User: " & SAPUser.Trim)

            If Not ConnectCompany(ServerName, LicenseServer, SQLVersion, SAPDBName, DBUser, DBPassword, SAPUser, SAPPassword, oCompany, bUseTrusted) Then
                Return False
            End If

            'CreateSCRLog()

            'Check License Here




            Trace.WriteLine("B1 Connected")

            oCompanyOut = oCompany

            Return True

        Catch ex As Exception
            Trace.WriteLine(ex.Message)
            Trace.WriteLine("Connection to  B1 failed")

            Throw ex

        End Try


    End Function
    Private Shared Function ConnectCompany(ByVal sServer As String, ByVal LicenseServer As String, ByVal SQLVersion As String, ByVal sDB As String, ByVal sDBUser As String, ByVal sDBPassword As String, ByVal sUser As String, ByVal sPassword As String, ByRef oCompany As SAPbobsCOM.Company, bUseTrusted As Boolean) As Boolean
        Dim lRetCode As Long, lErrCode As Long, sErrMsg As String, bReturn As Boolean

        Try

            oCompany.Server = Trim$(sServer)
            If LicenseServer Is Nothing Then
                LicenseServer = ""
            End If

            If LicenseServer.Trim <> "" Then
                oCompany.LicenseServer = Trim$(LicenseServer)
            End If

            Select Case SQLVersion
                Case "2005"
                    oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2005
                Case "2008"
                    oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2008
                Case "2012"
                    oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2012
                Case "2014"
                    oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2014
                Case "2016"
                    oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2016
                Case "2017"
                    oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2017
                Case "HANADB"
                    oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_HANADB
            End Select
            oCompany.CompanyDB = Trim$(sDB)
            oCompany.DbUserName = sDBUser
            oCompany.DbPassword = sDBPassword
            oCompany.UserName = Trim$(sUser)
            oCompany.Password = Trim$(sPassword)
            oCompany.language = SAPbobsCOM.BoSuppLangs.ln_English
            oCompany.UseTrusted = bUseTrusted

            lRetCode = oCompany.Connect


            If lRetCode <> 0 Then
                oCompany.GetLastError(lErrCode, sErrMsg)
                Trace.WriteLine(sErrMsg)
                'MsgBox(sErrMsg)
                'WriteLogError(sErrMsg)

                Dim ex As New Exception(sErrMsg)
                Throw ex

                Return False

            Else
                Return True
            End If

        Catch ex As Exception
            Trace.WriteLine(ex.Message)
            Throw ex
            Return False ' something went wrong with connecting to sap
        End Try



    End Function


    Public Sub New()

    End Sub


#Region "Service_Layer_Code"

    Private Function SL_Insert_Order(ordr As SAPbobsCOM.Documents, ByRef sMsg As String) As Boolean
        Try
            sMsg = "Please wait, adding new order..."
            'Dim order As SAPB1.Document = New SAPB1.Document()
            'order.CardCode = ordr.CardCode
            'order.DocDueDate = DateTime.Today
            'order.DocDate = DateTime.Today
            'order.DocType = "dDocument_Items"
            'order.DownPaymentType = "tYES"
            'Dim newLine As SAPB1.DocumentLine = SAPB1.GetNewDocumentLine()
            'order.DocumentLines.Add(newLine)
            Dim newRetDoc As SAPB1.Document = currentOdataService.AddNewOrder(ordr)
            Dim strDisplayResults As String = String.Empty
            Dim strHeaders As String = currentOdataService.GetRequestHeaders()
            Dim strReturnBody As String = String.Empty
            Dim strResponseHeaders As String = currentOdataService.GetResponsetHeaders()

            If newRetDoc IsNot Nothing Then
                sMsg = Newtonsoft.Json.JsonConvert.SerializeObject(newRetDoc, Newtonsoft.Json.Formatting.Indented)
            End If

            strDisplayResults = strHeaders & strResponseHeaders & strReturnBody
            sMsg = strDisplayResults

            Return True
        Catch ex As Exception
            sMsg = "SL_Insert_Order " & ex.Message
            Return False

        End Try
    End Function
    Private Sub GetOrderPages()
        Dim ordersFirstPage As ArrayList = Nothing

        Try
            'SetResultMessage("Please wait, getting Orders first page...")
            currentOdataService.ReinitPages()
            currentOdataService.SetPagingSize(20)
            ordersFirstPage = currentOdataService.GetNextOrdersPage()
            Dim strJson As String = Newtonsoft.Json.JsonConvert.SerializeObject(ordersFirstPage, Newtonsoft.Json.Formatting.Indented)
            Dim strHeader As String = currentOdataService.GetRequestHeaders()
            'SetResultMessage(strHeader & strJson)
            nbOrderPages = CDbl(currentOdataService.GetOrdersCount()) / currentOdataService.GetCurrentPagingSize()
            Dim currentPage As Integer = currentOdataService.GetCurrentPage()
            'button_Prev.Enabled = currentPage > 0
            'button_Next.Enabled = currentPage < nbOrderPages - 1
        Catch ex As Exception

            Throw ex
            'SetResultMessage(ex)
        End Try
    End Sub



#End Region
End Class
