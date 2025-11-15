Imports System.IO
Imports System.IO.Compression
Imports System.Net
Imports System.Net.Security
Imports System.Runtime.Serialization
Imports System.Security.Cryptography
Imports System.Security.Cryptography.X509Certificates
Imports System.Text
Imports System.Web
Imports System.Xml
Imports Jayrock
Imports Jayrock.Json
Imports Jayrock.Json.Conversion
Imports SAPbobsCOM
Imports System.Text.RegularExpressions
Imports Brotli

Public Class clsCISDLL2
    Public sVersion As String = "19.25"
    Public strCurrentServiceURL, strB1Session, strB1Node As String
    Public strPFServiceURL, strPFToken As String
    Public SetCookieStr As String
    Public strCurrentRouteID, sExtKey, strCompanyDB, strCompanyKey As String
    Private sItemGroup, sBomWhse, ManageSerial, ManageBatch As String
    Private sPriceList, sCostList, sMsrpPriceList
    Private Shared logfile As TextWriterTraceListener
    Public bIncludeQuestion As Boolean
    Public bSlsRepCk As Boolean
    Public sAnswerSeparator As String
    Public sQASeparator As String
    Public sCompanyCustomized As String
    Public bCompanyCustomized As Boolean
    Public sGenericItemGroup As String
    Public sAttachmentPath As String
    Public bBranchHandling As Boolean
    Public sLocalCurrency, sSystemCurrency As String
    Public sDfltBrch As String
    Public sCustCISItm As String
    Public bCustCISItm As Boolean
    Public sMngSerBt As String
    Public sCustomerConfirmation As String
    Public sVendorConfirmation As String
    Public bBOMSmtPt As Boolean
    Public sBOMSmtPt As String
    Public bBOMForceNew
    Public sAltPrLst As String
    Public bAltPrLst As Boolean
    Public bVndSmtPt As Boolean
    Public bBomAnsDesc As Boolean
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
    Public CISKey As String
    Public CISUser As String
    Public CISPwd As String
    Public CIS_APIUrl As String
    Private alState As ArrayList
    Private diCurrency As Dictionary(Of String, String)
    Public oCompany As SAPbobsCOM.Company
    Public oApplication As SAPbouiCOM.Application
    Public bServiceLayer As Boolean
    Public oCIS_API As CIS_API.CIS_API5
    Public oPPSOne As clsPPSOne
    Private Const OP_PLACEORDER As String = "PLACEORDER"
    Private Const OP_SUBMITQUOTE As String = "SUBMITQUOTE"
    Private Const OP_UPDATEORDER As String = "UPDATEORDER"
    Private Const OP_UPDATESUBMITTED As String = "UPDATESUBMITTED"
    Private Const UNAPPROVED As String = "UNAPPROVED"
    Private Const OP_B1Test As String = "TEST"
    Public Const FIRSTITEMGROUP = "@FIRSTITEM"
    Public Const B1EXPAND = "@B1EXPAND"
    Public dtCallStart As Date
    Public BatchCode As String = ""
    Public BatchData As String = ""
    Public bPLACEORDER, bUPDATEORDER, bSUBMITQUOTE, bUPDATESUBMITTED
    Public bCISSynCn As Boolean
    Public bCISQtCnMd As Boolean
    Public sCISQtCnMd As String
    Public bVAT As Boolean
    Public bCISGetQt As Boolean
    Public sCISGetQt As String
    Public bCISGetAt As Boolean
    Public sCISGetAt As String
    Public sTempFld As String
    Public bPyTermsKey As Boolean
    Public bCISIncQtyBr As Boolean
    Public bCancelQt As Boolean
    Public bOrdrDraft As Boolean
    Public CISAPIEncr As CISAPIEncrType
    Public CADCode As String
    Public EURLocale As String
    Public ExtKey As String
    Public ExtKeyAuth As String
    Public ExtKeyCrypt As String
    Public CISAPIKey As String
    Public CISAPIKeyAuth As String
    Public CISAPIKeyCrypt As String
    Public CISAuthKey As String
    Public bCustItemDesc As Boolean
    Public SCustItemDesc As String
    Public bClientMessages As Boolean = True
    Public bPreTaxLineAdj As Boolean = False
    Public sBomDfltPrc As String
    Public Admininfo As Jayrock.Json.JsonObject
    Public SkipShipTo As Boolean
    Public bBOMDebug As Boolean
    Public bShipToCreate As Boolean
    Public bDropShip As Boolean
    Public bOneOffBillTo As Boolean
    Public bCISSyncd As String
    Public bDealer1Price As Boolean
    Private oSPOrderContents As Object
    Public LocalFolder As String = ""
    Private CTSession As String
    Public SAPDBName As String
    Public sBOMUpdPr As String
    Public sBOMUpdCs As String
    Private dCISHdrDiscountPct As Double
    Public sBomUOM As String
    Public sUOMArray() As String
    Public bVndMkBuy As Boolean
    Public bCISGetForSL As Boolean
    Public bValidateCfg As Boolean
    Public sFirstItemCode As String = ""
    Dim sFirstItemUOM As String = ""
    Public bBuy As Boolean = False
    Const ERROR_BATCH_FAILURE = -6
    Const ERROR_FATAL = -99
    Const sBoundary = "JC156071383e77c"
    Const sContentTypeAttach = "multipart/form-data;boundary=" & sBoundary
    Const CRLF = Chr(13) & Chr(10)
    Private attachmentBytesNoHdr() As Byte
    Private attachmentHdr() As Byte
    Private attachmentFtr() As Byte
    Public sAnswerText2 As String = ""
    Public bFrtCostZn As Boolean
    Public sCustomDet As String
    Public sTestCompany As String = "SBOTESTUS"
    Public bPriceAlt As Boolean
    Public bBOMForceSL As Boolean
    Public bCreditCheck As Boolean
    Public sCreditCheck As String
    Public bCreateSerNbrs As Boolean
    Public sSAPB1QTY As String
    Public sBulkB1QTY As String
    Public sBulkDocentry(0) As Integer
    Public sBulkDocNum(0) As Integer
    Public sModelTag As String
    Public sModelTag2 As String
    Public sConfigItemComment As String
    Public iTotalTemplateLines, iNewTemplateLines As Integer
    Public bUnapproved As Boolean
    Public bSlsRepRef As Boolean
    Public sB1ItemGroup As String
    Private oAddressExtension As Jayrock.Json.JsonObject
    Private productSpecifications As JsonObject
    Private configArray As JsonArray
    Private arExtraFieldData As CIS_API.T_FIELDDATA()
    Private firstAggregate As CIS_API.clsProductListPartAggregate
    Public sHeaderSmartPart As String
    Public allSmartParts As JsonArray
    Public oOneSmartPart As JsonObject
    Private iLangCode As Integer
    Public bFirstLineConfig As Boolean
    Private bRAZChair As Boolean
    Private sRAZ_OrderType As String
    Public oQuotePackage As CIS_API.clsQuotePackage
    Public sQuestionsAnswers, sQuestionsAnswersEnc, sQuestionsAnswers2 As String
    Public sQuestionsHash As String
    Public GenericAuthKey As String = "D05E9CCD32419D48F988F1E8987BB1F4A161CEF8E379B424FA60670058FC3652"
    Public GenericCryptKey As String = "F722F7F03A8CDEC3DC5CA7662DA82F7214C79504D6ED0FAB207F31E8DA078FB0"
    Public customDataResponse As CIS_API.clsGetConfigCustomDataResponse
    Public bCISUFields As Boolean
    Public OITMFields As List(Of String)
    Private dtstart, dtend, dtcheck1, dtcheck2, dtcheck3 As Date
    Private sMainSupplier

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
    Public Sub New(_CurrentServiceURL As String)

        strCurrentServiceURL = _CurrentServiceURL
        If strCurrentServiceURL.Trim <> String.Empty Then
            bServiceLayer = True
        Else
            bServiceLayer = False
        End If
        oPPSOne = New clsPPSOne(oCompany)

        ServicePointManager.ServerCertificateValidationCallback = New System.Net.Security.RemoteCertificateValidationCallback(AddressOf Me.ValidateServerCertficate)
        '
        ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls Or SecurityProtocolType.Ssl3 Or CType(3072, SecurityProtocolType) Or CType(768, SecurityProtocolType)


        'ClientCertificate = Nothing

    End Sub
    Public Function ConnectToB1(ByRef oCompany As SAPbobsCOM.Company) As Boolean

        Dim SAPUser, ServerName, LicenseServer, SQLVersion, DBUser, DBPassword, SAPDBName, SAPPassword, sUseTrusted As String, bUseTrusted As Boolean
        Dim sbConnection As New System.Text.StringBuilder

        Try

            ServerName = System.Configuration.ConfigurationManager.AppSettings("ServerName")
            LicenseServer = System.Configuration.ConfigurationManager.AppSettings("LicenseServer")
            SQLVersion = System.Configuration.ConfigurationManager.AppSettings("SQLVersion")
            DBPassword = System.Configuration.ConfigurationManager.AppSettings("DBPassword")
            DBUser = System.Configuration.ConfigurationManager.AppSettings("DBUser")
            SAPDBName = System.Configuration.ConfigurationManager.AppSettings("SAPDBName")
            SAPUser = System.Configuration.ConfigurationManager.AppSettings("SAPUser")
            SAPPassword = System.Configuration.ConfigurationManager.AppSettings("SAPPassword")

            bUseTrusted = False
            Try
                sUseTrusted = System.Configuration.ConfigurationManager.AppSettings("UseTrusted")
                If Not IsNothing(sUseTrusted) Then
                    If UCase(sUseTrusted.Trim) = "TRUE" Then
                        bUseTrusted = True
                    Else
                        bUseTrusted = False
                    End If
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

            Return True

        Catch ex As Exception
            Trace.WriteLine(ex.Message)
            Trace.WriteLine("Connection to  B1 failed")

            Throw ex

        End Try


    End Function
    Private Function ConnectCompany(ByVal sServer As String, ByVal LicenseServer As String, ByVal SQLVersion As String, ByVal sDB As String, ByVal sDBUser As String, ByVal sDBPassword As String, ByVal sUser As String, ByVal sPassword As String, ByRef oCompany As SAPbobsCOM.Company, bUseTrusted As Boolean) As Boolean
        Dim lRetCode As Long, lErrCode As Long, sErrMsg As String, bReturn As Boolean
        sErrMsg = ""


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
                Case "2019"
                    oCompany.DbServerType = SAPbobsCOM.BoDataServerTypes.dst_MSSQL2019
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
    Public Function POST_LogInOut(sMethod As String, strCommandType As String, Optional body As String = Nothing, Optional sDB As String = "") As Jayrock.Json.JsonObject
        Dim listAdmininfo As ArrayList = New ArrayList(), s As String
        Dim lenBody As Integer = 0, thisSession, strError As String
        Dim responseStream As Stream, streamRdr As StreamReader
        Dim data_in As String, oJsonReturn As Jayrock.Json.JsonObject
        Dim request As HttpWebRequest
        Dim httpResponse As HttpWebResponse
        Dim webResponse As WebResponse, strmBody As System.IO.Stream
        Dim webClient As New WebClient
        Dim Headers As System.Net.WebHeaderCollection
        Dim iPos As Integer, strCookie As String

        If Not IsNothing(body) Then
            lenBody = body.Length
        End If

        Try

            Try
                Dim cmdQuery As Uri = New Uri(strCurrentServiceURL & strCommandType)

                request = DirectCast(WebRequest.Create(cmdQuery), HttpWebRequest)
                request.Method = sMethod
                request.ContentType = "application/json;odata=minimalmetadata;charset=utf8" '"text/plain"
                request.ContentLength = lenBody

                request.Accept = "application/json;odata=minimalmetadata"
                request.KeepAlive = True
                request.ServicePoint.Expect100Continue = False
                request.AllowAutoRedirect = True
                request.Timeout = 10000000

                If CISAuthKey.Trim <> "" Then
                    request.Headers.Add("Authkey", CISAuthKey)
                End If

                'strB1Session = "B1SESSION=" & String.Empty
                'If Not String.IsNullOrEmpty(strCurrentRouteIDString) Then strB1Session += "; " & strCurrentRouteIDString
                'request.Headers.Add("Cookie", strB1Session)

                If strCommandType = "Logout" Then
                    'thisSession = "B1SESSION=" & strB1Session
                    'If Not String.IsNullOrEmpty(strCurrentRouteID) Then
                    '    thisSession += "; " & strCurrentRouteID
                    'End If
                    request.Headers.Add("Cookie", SetCookieStr)

                End If

                'Add the body content
                If Not IsNothing(body) Then
                    strmBody = request.GetRequestStream()
                    Dim requestWriter As New StreamWriter(strmBody)
                    requestWriter.Write(body)
                    requestWriter.Close()
                End If

                webResponse = request.GetResponse()

                httpResponse = DirectCast(webResponse, HttpWebResponse)

                responseStream = httpResponse.GetResponseStream()

                streamRdr = New StreamReader(responseStream)
                data_in = streamRdr.ReadToEnd

                streamRdr.Close()
                httpResponse.Close()

                If strCommandType = "Login" Then
                    Try
                        oJsonReturn = CType(Jayrock.Json.Conversion.JsonConvert.Import(data_in), Jayrock.Json.JsonObject)
                    Catch ex As Exception
                        Dim ex1 As New Exception("Invalid JSON Data")
                        Throw ex
                    End Try


                    strB1Session = oJsonReturn("SessionId")
                    Headers = httpResponse.Headers
                    SetCookieStr = httpResponse.Headers("Set-Cookie")

                    'NOTE - this sections seems not to be needed
                    'if the Set-Cookie string does not have both Session and Route parsed correctly then this may need to be enabled to get node correct.
                    'iPos = InStr(SetCookieStr, ".node")
                    'strB1Node = SetCookieStr.Substring(iPos - 1, 6)
                    'strCookie = "B1SESSION=" & strB1Session & ";" & "ROUTEID=" & strB1Node
                    'SetCookieStr = strCookie

                    HttpContext.Current.Application(strCompanyKey) = SetCookieStr



                Else  'Logout
                    oJsonReturn = New Jayrock.Json.JsonObject
                    strB1Session = ""
                    SetCookieStr = ""
                    strCompanyKey = ""
                    HttpContext.Current.Application("LoginCookie") = ""
                End If



            Catch ex As Exception

                Try
                    Dim exWeb As System.Net.WebException = DirectCast(ex, System.Net.WebException)
                    streamRdr = New StreamReader(exWeb.Response.GetResponseStream)
                    strError = streamRdr.ReadToEnd
                    If sMethod = "GET" And strError.Contains("-2028") Then
                        'Item was not found so return nothing
                        Return Nothing
                    End If

                    streamRdr.Close()
                    Dim ex2 As New Exception("http error:  " & strError)
                    Throw ex2

                Catch ex3 As Exception
                    Throw ex 'the original error
                End Try


                s = "Execute: " & ex.Message & " " & strError
                Dim ex1 As New Exception(s)
                Throw ex1



            End Try


            Return oJsonReturn


        Catch ex As Exception
            s = "POST_LoginOut: " & ex.Message & " " & sMethod
            Dim ex1 As New Exception(s)
            Throw ex1
        End Try


    End Function
    Public Function GetCardCodeAndPriceList(objparameters As JsonObject, ByRef PriceListToUse As String) As String
        Dim CardCode As String, customdata As String
        Dim spricelistlocal As String, ar() As String

        Try
            CardCode = objparameters("customernumber").ToString
        Catch
            Try
                CardCode = objparameters("customer").ToString
            Catch
                CardCode = ""
            End Try
        End Try

        PriceListToUse = "0"
        Try
            spricelistlocal = objparameters("pricelist").ToString
        Catch ex As Exception
            spricelistlocal = "0"
        End Try
        If Not IsNumeric(spricelistlocal) Then
            spricelistlocal = "0"
        End If
        If CInt(spricelistlocal) <> 0 Then
            PriceListToUse = spricelistlocal
        End If

        '3. If B1 config PriceLst <> "" then use it - Global override from config table
        If IsNumeric(sPriceList) Then
            If CInt(sPriceList) <> 0 Then
                PriceListToUse = sPriceList
            End If
        End If

        If PriceListToUse = "0" And CardCode.Trim = "" Then
            'Try to get price list from customdata
            'E.g. call might be coming from configurator run from modelbuilder

            customdata = objparameters("customdata").ToString
            ar = customdata.Split(",")
            Try
                PriceListToUse = ar(1).Trim
            Catch ex As Exception
                'This would only happen if CardCode = "" - such as coming from modelbuilder/configurator
                'If price list is blank but not customer then just use price list 1 - usually base price


                PriceListToUse = "1"
            End Try

        End If

        Return CardCode



        ''2 If CIS Calls with a valid price list then overwrite with that
        'cisPriceList = objparameters("pricelist")
        'If IsNumeric(cisPriceList) Then
        '    sLoc = "3.2 "
        '    If CInt(cisPriceList) > 0 Then
        '        PricelistToUse = CInt(cisPriceList)
        '    End If
        'End If


    End Function
    Public Function CheckCadCode(CurrencyIn As String) As String
        Dim sCurrency As String

        If IsNothing(CurrencyIn) Then
            CurrencyIn = ""
        End If

        sCurrency = CurrencyIn
        'Special Handling when B1 Currency if non-standard "CAN" for "CAD"
        If CADCode.Trim <> "" Then
            If CurrencyIn.Trim = "CAD" Then
                sCurrency = CADCode.Trim
            End If
        End If

        Return sCurrency

    End Function
    Public Function UpdateB1BomFromConfig(sCID As String)
        Dim oProductList, oProductList2 As CIS_API.clsProductList, oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oAggregate As CIS_API.clsProductListPartAggregate
        Dim oConfigResponse As CIS_API.clsGetProductListResponse
        Dim oProducListConfig As CIS_API.clsProductListConfig
        Dim objparameters As JsonObject
        Dim sBOM As String, sAnswerText As String = "", dTotPrice, dCost As Double
        Dim lPrices As List(Of Double), DealerId As String, DescriptionOverwrite As String, sBOMTypeCIS As String = "", lFeet As List(Of Double), lInches As List(Of Double), lTotalFeet As List(Of Double), lQty As List(Of Double)
        Dim LineTot, dLPrice, LinePrice As Double, bQuotebuilder As Boolean = False
        Dim dQty As Double
        Dim jsNotInBOM As JsonArray
        Dim dictItemLabels As Dictionary(Of String, String), sLabelPrefix, sIDTag, sLabel As String
        Dim oQuestionPart As CIS_API.clsProductListPartQuestion
        Dim oQuestion As CIS_API.clsProductListQuestion, s, sUOM As String
        Dim bSingleItemBOM As Boolean
        Dim smartpartArray As JsonArray
        Dim smartpartItem As JsonObject
        'Dim iDocEntry As Integer, sDocEntry As String, sLineId As String
        'Dim iLineId As Integer

        Try
            oCIS_API = Init_CIS_API_SL()

            InitConstants()

            oCIS_API = GetCIS_Configuration(Nothing, sCID, oConfigResponse)

            oProductList = oConfigResponse.productList
            'oProductList = oConfigResponse.productList
            oProducListConfig = oProductList.Contents(0)


            dictItemLabels = getDictLabels(oProducListConfig)

            sBOM = GetOrCreateBOM_API(oProducListConfig, Nothing, dTotPrice, dCost, dQty, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, bQuotebuilder, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, DealerId, DescriptionOverwrite, 1, sBOMTypeCIS, lFeet, lInches, lTotalFeet, lQty, jsNotInBOM, sUOM, smartpartArray, dictItemLabels)

        Catch ex As Exception
            Dim ex1 As New Exception("GetConfiguredLine: " & ex.Message & " | " & ex.StackTrace)
            Throw ex1
        End Try

        Return True

    End Function
    Public Function GetConfiguredLine(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal obj As Jayrock.Json.JsonObject)
        Dim sCID, B1BOM As String
        Dim oProductList, oProductList2 As CIS_API.clsProductList, oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oAggregate As CIS_API.clsProductListPartAggregate
        Dim oConfigResponse As CIS_API.clsGetProductListResponse
        Dim oProducListConfig As CIS_API.clsProductListConfig
        Dim objparameters As JsonObject
        Dim sBOM As String, sAnswerText As String = "", dTotPrice, dCost As Double
        Dim lPrices As List(Of Double), DealerId As String, DescriptionOverwrite As String, sBOMTypeCIS As String = "", lFeet As List(Of Double), lInches As List(Of Double), lTotalFeet As List(Of Double), lQty As List(Of Double)
        Dim LineTot, dLPrice, LinePrice As Double, bQuotebuilder As Boolean = False
        Dim dQty As Double
        Dim jsNotInBOM As JsonArray
        Dim dictItemLabels As Dictionary(Of String, String), sLabelPrefix, sIDTag, sLabel As String
        Dim oQuestionPart As CIS_API.clsProductListPartQuestion
        Dim oQuestion As CIS_API.clsProductListQuestion, s, sUOM, sJsNotInBOM As String
        Dim bSingleItemBOM As Boolean, iCountryCode As Integer
        Dim smartpartArray As JsonArray
        Dim smartpartItem As JsonObject
        Dim arOptions() As String
        Dim dDiff As Double, lDiff As Long
        'Dim iDocEntry As Integer, sDocEntry As String, sLineId As String
        'Dim iLineId As Integer

        Try

            dtstart = Now
            'Format CIS Configuration Data for SANA/ProcessForce 
            'Called by SANA after Configuration has been completed or changed
            'Returns data formatted for Sana line - Quantity, Price, Answers, etc

            'e.g. {parameters: {"cid":"JC1-2023-12-15-13-23-11-594-1"}}
            objparameters = obj("parameters")
            sCID = objparameters("cid")
            dQty = 1
            Try
                iLangCode = objparameters("LangCode")
            Catch ex As Exception
                iLangCode = 0
            End Try
            Try
                B1BOM = objparameters("BOM")
            Catch ex As Exception
                B1BOM = ""
            End Try


            'sDocEntry = objparameters("docentry").ToString
            'sLineId = objparameters("lineid").ToString
            'iDocEntry = CInt(sDocEntry)
            'iLineId = CInt(sLineId)

            InitConstantsSL()


            'UTC_PILOT
            oCIS_API = Init_CIS_API_SL()


            oCIS_API = GetCIS_Configuration(Nothing, sCID, oConfigResponse)
            If bCISUFields = True Then
                customDataResponse = oCIS_API.GetConfigCustomData(sCID, arOptions)
            End If


            oProductList = oConfigResponse.productList
            'oProductList = oConfigResponse.productList
            oProducListConfig = oProductList.Contents(0)

            bSingleItemBOM = CheckSingleItemBOM(oProducListConfig, oAggregate, sBOM, dQty, LinePrice, dTotPrice, DescriptionOverwrite, Nothing)
            If bSingleItemBOM Then
                GoTo WriteOneLine
            End If

            'HandleVendorSmartPart(oProducListConfig, "SEG1")

            dictItemLabels = getDictLabels(oProducListConfig)

            dtcheck1 = Now
            sBOM = GetOrCreateBOM_API(oProducListConfig, Nothing, dTotPrice, dCost, dQty, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, bQuotebuilder, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, DealerId, DescriptionOverwrite, 1, sBOMTypeCIS, lFeet, lInches, lTotalFeet, lQty, jsNotInBOM, sUOM, smartpartArray, dictItemLabels, B1BOM)
            dtcheck3 = Now

            If IsNothing(jsNotInBOM) Then
                sJsNotInBOM = ""
            Else
                sJsNotInBOM = jsNotInBOM.ToString
            End If


            If DescriptionOverwrite.Trim = "" Then
                DescriptionOverwrite = oProducListConfig.ModelDescription
            End If ' = oProducListConfig.ModelName

            'For Each dLPrice In lPrices
            '    LinePrice += dLPrice
            'Next
            'LineTot = Math.Round(Qty * LinePrice, 2)

            LinePrice = Math.Round(dTotPrice / dQty, 4)

WriteOneLine:


            w.WriteStartObject()

            w.WriteMember("ItemCode")

            w.WriteString(sBOM)

            w.WriteMember("Description")

            w.WriteString(DescriptionOverwrite)

            w.WriteMember("Quantity")

            w.WriteNumber(dQty)

            w.WriteMember("UnitPrice")

            w.WriteNumber(LinePrice)

            w.WriteMember("Total Price")

            w.WriteNumber(dTotPrice)

            w.WriteMember("AnswerText")

            w.WriteString(sAnswerText)

            w.WriteMember("parameters")

            w.WriteString(objparameters.ToString)

            w.WriteMember("jsNotInBOM")

            w.WriteString(sJsNotInBOM)

            dtend = Now
            lDiff = dtstart.Ticks - dtCallStart.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            w.WriteMember("@!@!_start_secs")
            w.WriteNumber(dDiff) ' 

            lDiff = dtcheck1.Ticks - dtstart.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            w.WriteMember("@!@!_Check1_secs")
            w.WriteNumber(dDiff) ' 

            lDiff = dtcheck2.Ticks - dtcheck1.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            w.WriteMember("@!@!_Check2_secs")
            w.WriteNumber(dDiff)


            lDiff = dtcheck3.Ticks - dtcheck2.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            w.WriteMember("@!@!_Check3_secs")
            w.WriteNumber(dDiff)

            lDiff = dtend.Ticks - dtCallStart.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            w.WriteMember("@!@!_tot_secs")
            w.WriteNumber(dDiff) ' 

            w.WriteEndObject() ' results

            Return w.ToString

        Catch ex As Exception
            Dim ex1 As New Exception("GetConfiguredLine: " & ex.Message & " | " & ex.StackTrace & " " & sCID)
            Throw ex1
        End Try



    End Function
    Public Function CheckSingleItemBOM(oProducListConfig As CIS_API.clsProductListConfig, ByRef oAggregate As CIS_API.clsProductListPartAggregate,
        ByRef sBOM As String, ByRef Qty As Double, ByRef LinePrice As Double, ByRef dTotPrice As Double, ByRef DescriptionOverwrite As String, Optional oContents As CIS_API.clsProductListItem() = Nothing) As Boolean
        'Dim oProductList As CIS_API.clsProductList
        Dim oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        'Dim oProducListConfig As CIS_API.clsProductListConfig
        Dim oProductListQuestion As CIS_API.clsProductListQuestion
        Dim oAggregateItem As CIS_API.clsProductListPartAggregate
        Dim iItemCount, j As Integer
        Dim dTallyPrice As Double
        dTallyPrice = 0

        'If there is only one aggregate
        'ignore resources except tally in price
        iItemCount = 0


        If sCompanyCustomized = "ANDERSON" Or sCompanyCustomized = "LUXWALL" Then
            'oProductList = oConfigResponse.productList
            'oProducListConfig = oProductList.Contents(0)

            If IsNothing(oContents) Then
                For i = 0 To oProducListConfig.Contents.Length - 1
                    oProductListItem = oProducListConfig.Contents(i)
                    If oProductListItem.Type = CIS_API.ProductListItemType.QUESTION_TYPE Then
                        oProductListQuestion = oProductListItem
                        For j = 0 To oProductListQuestion.Contents.Length - 1
                            oProductListItem2 = oProductListQuestion.Contents(j)
                            If oProductListItem2.Type = CIS_API.ProductListItemType.AGGREGATE_TYPE Then
                                oAggregateItem = oProductListItem2
                                TallyPrice(oAggregateItem, dTallyPrice)
                                If oAggregateItem.AggregateType = CIS_API.AggregateType.Item Then
                                    'this is an item - skip resources and segments
                                    oAggregate = oAggregateItem
                                    iItemCount += 1
                                End If
                            End If
                        Next
                    End If
                Next
            Else
                For i = 0 To oContents.Length - 1
                    oProductListItem = oContents(i)
                    If oProductListItem.Type = CIS_API.ProductListItemType.QUESTION_TYPE Then
                        oProductListQuestion = oProductListItem
                        For j = 0 To oProductListQuestion.Contents.Length - 1
                            oProductListItem2 = oProductListQuestion.Contents(j)
                            If oProductListItem2.Type = CIS_API.ProductListItemType.AGGREGATE_TYPE Then
                                oAggregateItem = oProductListItem2
                                TallyPrice(oAggregateItem, dTallyPrice)
                                If oAggregateItem.AggregateType = CIS_API.AggregateType.Item Then
                                    'this is an item - skip resources and segments
                                    oAggregate = oAggregateItem
                                    iItemCount += 1
                                End If
                            End If
                        Next
                    End If
                Next
            End If

        Else
            Return False 'not Anderson
        End If

        If iItemCount <> 1 Then
            Return False 'not a single item BOM
        End If

        'single item BOM so return true
        sBOM = oAggregate.ItemName
        DescriptionOverwrite = oAggregate.ItemDescription
        Qty = 1
        dTotPrice = dTallyPrice
        LinePrice = dTotPrice


        Return True


    End Function
    Public Function TallyPrice(ByRef oAggregate As CIS_API.clsProductListPartAggregate, ByRef dTotPrice As Double) As Double
        Dim Qty, LinePrice, dTotLinePrice As Double

        Qty = oAggregate.Quantity
        Try
            LinePrice = GetExtraFieldData(oAggregate, "Price")
        Catch ex As Exception
            LinePrice = 0
        End Try
        If LinePrice = 0 Then
            LinePrice = oAggregate.BaseCost
        End If
        dTotLinePrice = Math.Round(LinePrice * Qty, 2)
        dTotPrice = dTotPrice + dTotLinePrice
        Return LinePrice

    End Function

    Public Function getDictLabels(oProducListConfig) As Dictionary(Of String, String)
        Dim oAggregate As CIS_API.clsProductListPartAggregate, bFirstLine As Boolean
        Dim oQuestion As CIS_API.clsProductListQuestion
        Dim oQuestionPart As CIS_API.clsProductListPartQuestion
        Dim dictItemLabels As Dictionary(Of String, String), sLabelPrefix As String
        Dim sIdTag, sLabel As String

        If sCompanyCustomized = "ANDERSON" Then
            dictItemLabels = New Dictionary(Of String, String)
            For Each oProductListItem In oProducListConfig.Contents
                If oProductListItem.Type = CIS_API.ProductListItemType.QUESTION_TYPE Then
                    oQuestion = oProductListItem
                    sIdTag = ""
                    For Each oProductListItem2 In oQuestion.Contents
                        If oProductListItem2.Type = CIS_API.ProductListItemType.QUESTIONPART_TYPE Then
                            oQuestionPart = oProductListItem2
                            'Store the Question Labels and ID's for lookup when creating the BOM

                            sLabel = oQuestionPart.Label
                            sLabelPrefix = sLabel.Substring(0, 2)
                            Select Case sLabelPrefix
                                Case "BD", "UC", "UG", "DI", "RD"
                                    Try
                                        sIdTag = oQuestionPart.QuestionIDTag
                                        dictItemLabels.Add(sIdTag, sLabel)
                                    Catch ex As Exception
                                        Dim ex1 As New Exception("GetConfiguredLine " & ex.Message)
                                        Throw ex1
                                    End Try

                                Case Else
                                    'Do nothing
                            End Select

                        ElseIf oProductListItem2.Type = CIS_API.ProductListItemType.AGGREGATE_TYPE Then
                            oAggregate = oProductListItem2
                            If sIdTag.Trim <> "" Then
                                oAggregate.ExpandedSubItemQuestionIdTag = sIdTag
                            End If
                        End If


                    Next
                End If
            Next
        End If

        Return dictItemLabels
    End Function
    Public Function GetFreightCost(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal obj As Jayrock.Json.JsonObject) As String
        Dim objparameters, jsResponse As JsonObject, shippingzone, freightcode As String
        Dim oCopyResponse As CIS_API.clsCopyConfigurationResponse
        Dim objFail As New JsonObject, sReturn As String, k As Integer

        Try

            '{"parameters":"freightcode":"AT-CAT Box","shippingzone":"5"}
            'objparameters = obj("parameters")
            shippingzone = obj("shippingzone").ToString
            'If IsNumeric(shippingzone) Then
            '    k = obj("shippingzone")
            '    shippingzone = k.ToString
            'End If
            freightcode = obj("freightcode").ToString
            'If IsNumeric(freightcode) Then
            '    k = obj("freightcode")
            '    freightcode = k.ToString
            'End If

            oCIS_API = Init_CIS_API_SL()
            InitConstantsSL()


            jsResponse = GetFreightCostRequest(shippingzone, freightcode)
            sReturn = jsResponse.ToString

            Return sReturn

        Catch ex As Exception
            objFail = New JsonObject
            objFail("success") = False
            objFail("resultcode") = 500
            objFail("Error") = ex.Message
            sReturn = objFail.ToString
            Return sReturn

        End Try



    End Function
    Public Function GetFreightCostRequest(shippingzone As String, freightcode As String) As JsonObject
        Dim listCodes As ArrayList = New ArrayList(), sVatGrp As String
        Dim ShipCode, sFilter, s, taxcode As String, response As Object, dRate As Double = 0
        'Dim bp As BusinessPartner, BPAddress As BPAddress
        Dim jsObj, jsBody, jsReturn, jsResult, jsResult2, jsRate As JsonObject, jsBPAddresses, jsValueArray As JsonArray, sCommand As String
        Dim sRate As String, sBody, sQueryOption As String


        If Not String.IsNullOrEmpty(SetCookieStr) Then

            Try

                sCommand = "QueryService_PostQuery"
                jsBody = New JsonObject
                jsBody("QueryPath") = "$crossjoin(JC1_FRTCSTZN,JC1_FRTCSTZN/JC1_FRTCSTZN_DETCollection)"
                sQueryOption = "$expand=JC1_FRTCSTZN/JC1_FRTCSTZN_DETCollection($select=U_Size,U_Rate)&$filter=JC1_FRTCSTZN/Code eq JC1_FRTCSTZN/JC1_FRTCSTZN_DETCollection/Code and JC1_FRTCSTZN/Code eq '" & shippingzone & "' "
                sQueryOption &= "and JC1_FRTCSTZN/JC1_FRTCSTZN_DETCollection/U_Size eq '" & freightcode & "'"
                jsBody("QueryOption") = sQueryOption

                jsObj = Get_PostJson("POST", sCommand, jsBody.ToString)

                jsValueArray = jsObj("value")

                If jsValueArray.Count = 1 Then
                    '{[{"JC1_FRTCSTZN/JC1_FRTCSTZN_DETCollection":{"U_Size":"10","U_Rate":1.30}}]}
                    jsResult = jsValueArray(0)
                    jsResult2 = jsResult("JC1_FRTCSTZN/JC1_FRTCSTZN_DETCollection")
                    dRate = CDbl(jsResult2("U_Rate").ToString)

                    jsReturn = New JsonObject
                    jsReturn("success") = True
                    jsReturn("resultcode") = 0

                    jsRate = New JsonObject
                    jsRate("freightcost") = jsResult2("U_Rate")

                    jsReturn("results") = jsRate

                    Return jsReturn
                ElseIf jsValueArray.Count = 0 Then
                    'Not Found
                    Dim Ex1 As New Exception("Rate Not Found")
                    Throw Ex1
                ElseIf jsValueArray.Count > 1 Then
                    'Not Found
                    Dim Ex1 As New Exception("Duplicate Rate!")
                    Throw Ex1
                End If

            Catch ex As Exception

                Dim ex1 As New Exception("GetFreightCostSL Error! Zone:" & shippingzone & ";" & freightcode & " " & ex.Message)
                Throw ex1
            End Try

        Else

            s = "GetFreightCostSL: No B1 Session!"
            Dim ex1 As New Exception(s)
            Throw ex1

        End If

    End Function
    Public Function CopyCISConfigurationSL(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal obj As Jayrock.Json.JsonObject, slCreds As Dictionary(Of String, String)) As String
        Dim objparameters As JsonObject, cid, targetcid, sStr As String
        Dim oCopyResponse As CIS_API.clsCopyConfigurationResponse
        Dim objFail As New JsonObject, sReturn As String

        Try

            objparameters = obj("parameters")
            cid = objparameters("cid").ToString
            targetcid = objparameters("targetcid").ToString

            oCIS_API = Init_CIS_API_SL()
            InitConstantsSL()


            oCopyResponse = oCIS_API.CopyConfiguration(cid, targetcid, Nothing)

            If oCopyResponse.success = True Then
                'Return success
                Dim objSuccess As New JsonObject
                objSuccess("success") = True
                objSuccess("resultcode") = 0
                objSuccess("parameters") = objparameters
                sReturn = objSuccess.ToString
            Else
                objFail = New JsonObject
                objFail("success") = False
                objFail("resultcode") = 500
                objFail("Error") = oCopyResponse.message
                sReturn = objFail.ToString
            End If


            Return sReturn

        Catch ex As Exception
            objFail = New JsonObject
            objFail("success") = False
            objFail("resultcode") = 500
            objFail("Error") = ex.Message
            sReturn = objFail.ToString

        End Try



    End Function
    Function EncryptResponse(sData As String) As String
        Dim sReturn As String

        sReturn = EncryptAES(sData, ExtKeyCrypt, ExtKeyAuth)
        sReturn = HttpUtility.UrlEncode(sReturn)

        Return sReturn


    End Function
    Public Function ProvisionOrder(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal obj As Jayrock.Json.JsonObject, slCreds As Dictionary(Of String, String), sPFDetails As String)
        Dim jPFCreds As JsonObject, sPFCreds() As String, sOneConfig As String, sOneSplit() As String, sUrl, sBOMBaseCode As String, i, j As Integer
        Dim dBomQuantity As Double, pfObj, jsMFO, jsMFO_SalesOrder, jsItem, jsRoutingOperations, jsRoutingOperationsResource As JsonObject, jsArItems, jsArSalesOrders, jsArRoutingsOperations, jsArRoutingsOperationsResources As JsonArray
        Dim BomQuantity As Jayrock.Json.JsonNumber, vType
        Dim objparameters As JsonObject, DocEntry, DocNum, JC1CfgID, BomItemCode As String, b1Order, b1Line As JsonObject, b1Lines As JsonArray
        Dim oProductList As CIS_API.clsProductList, oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oConfigResponse As CIS_API.clsGetProductListResponse
        Dim oProducListConfig As CIS_API.clsProductListConfig
        Dim sBOM As String, sAnswerText As String = "", dTotPrice, dCost As Double
        Dim lPrices As List(Of Double), DealerId As String, DescriptionOverwrite As String, sBOMTypeCIS As String = "", lFeet As List(Of Double), lInches As List(Of Double)
        Dim Qty As Double = 1.0, LinePrice, LineTot, dLPrice As Double, bConfigurator As Boolean = False
        Dim oProductListQuestion As CIS_API.clsProductListQuestion, DeliveryDate As String
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim oProductListPartQuestion As CIS_API.clsProductListPartQuestion
        Dim sJC1BOM As String, sSeg, sLineSeg, sLineMsg As String, dPrice, dQty, dLineTot As Double
        Dim OneExtraField As CIS_API.T_FIELDDATA, sFieldName As String, sFieldValue As String
        Dim iFieldValue, iMfoDocentry As Integer, dFieldValue, dFeet, dInches As Double, sItemCode As String, bFirstItem As Boolean
        Dim jsNewMFO As JsonObject, oMsgArray As JsonArray, oMsg As JsonObject
        Dim updatedB1Order, jsProductionProcess As Json.JsonObject, sRqDate As String, dtRqDate As Date
        Dim objReturn As JsonObject, docDueDate As Date, LineNum As Integer, sLoc As String, sOneMsg As String


        'Called after new order has been created in B1
        'Loops through line items and created Mfg Order for every line - (Or Changes?)
        'Returns success if no errors.
        'Errors are handled and reported then line processing resumes with next line. 

        sLoc = "0.0"

        Try

            objReturn = New JsonObject
            oMsgArray = New JsonArray

            '{"parameters":{"docentry":"131784"}}
            objparameters = obj("parameters")
            Try
                DocEntry = objparameters("docentry").ToString
            Catch ex As Exception
                Try
                    DocEntry = objparameters("DocEntry").ToString
                Catch ex2 As Exception
                    Dim ex3 As New Exception("Invalid Parameters")
                    Throw ex3
                End Try

            End Try

            sLoc = "1.0"

            pfObj = loginPFApi(sPFDetails, slCreds)

            sLoc = "3.0"

            oCIS_API = Init_CIS_API_SL()
            InitConstantsSL()

            sLoc = "4.0"

            'Retrieve Order
            b1Order = handleB1Order(DocEntry)

            sLoc = "5.0"

            If IsNothing(b1Order) Then

                objReturn("success") = False
                objReturn("resultcode") = 500
                objReturn("DocEntry") = DocEntry
                objReturn("Error") = "Order Not Found!"
                Return objReturn.ToString

            End If


            Dim sOrder = b1Order.ToString

            sLoc = "6.0"
            '
            DocNum = b1Order("DocNum").ToString
            objReturn("success") = True
            objReturn("resultcode") = 200
            objReturn("DocEntry") = DocEntry
            objReturn("DocNum") = b1Order("DocNum")
            objReturn("deliverydate") = "20230131"

            docDueDate = b1Order("DocDueDate")
            b1Lines = b1Order("DocumentLines")

            jsMFO_SalesOrder = New JsonObject
            jsMFO_SalesOrder("U_DocEntry") = b1Order("DocEntry")
            jsMFO_SalesOrder("U_DocNo") = b1Order("DocNum")

            '***Determine requested production date here
            dtRqDate = Now.AddDays(1)
            sRqDate = dtRqDate.ToString("yyyy-MM-dd")

            'loop through lines and create mfg orders
            For i = 0 To b1Lines.Length - 1

                sLoc = sLoc & "." & i.ToString
                ''For Each Bom create the mfg order from the template
                ''Get the BOM Base Code
                b1Line = b1Lines(i)

                JC1CfgID = b1Line("U_JC1CfgID")
                If String.IsNullOrEmpty(JC1CfgID) Then
                    GoTo NextSaleLine
                End If

                LineNum = CInt(b1Line("LineNum").ToString)
                If IsProvisioned(DocEntry, LineNum, iMfoDocentry) Then
                    GoTo NextSaleLine
                End If

                Try
                    jsNewMFO = HandleOneMFO(b1Line, i, DocEntry, DocNum, sLineMsg, sRqDate, True)
                Catch ex As Exception
                    'Issue message and go to next item
                    oMsg = New JsonObject
                    oMsg(oMsgArray.Count) = sLineMsg
                    oMsgArray.Add(oMsg)
                    GoTo NextSaleLine
                End Try

                'Not Needed - ProcessForce updates the sale with the MFO
                ' Update Sales Order Line with U_DocEntry And U_DocNum from the New Manufacturing Order.
                'b1Line("U_DocEntry") = jsNewMFO("DocEntry")
                'b1Line("U_DocNum") = jsNewMFO("DocNum")
                'b1Order("DocumentLines") = b1Lines
NextSaleLine:


            Next 'Sales Order Line


            sLoc = "10.0"

            'Return success

            If oMsgArray.Count > 0 Then

                objReturn("success") = False
                objReturn("resultcode") = 500
                objReturn("errMessages") = oMsgArray

            Else

                objReturn("success") = True
                objReturn("resultcode") = 200
            End If


            objReturn("docentry") = DocEntry
            objReturn("deliverydate") = docDueDate.ToString("yyy-MM-dd")

            Return objReturn.ToString


        Catch ex As Exception

            Dim ex1 As New Exception("CISDLL2.PROVISIONORDER " & sLoc & " " & ex.Message & " | " & ex.StackTrace)
            Throw ex1

        End Try


    End Function
    Public Function UpdateOneMFO(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal obj As Jayrock.Json.JsonObject, slCreds As Dictionary(Of String, String), sPFDetails As String) As String
        Dim objReturn, objparameters, pfObj As JsonObject, oMsgArray As JsonArray
        Dim DocEntry, DocNum, LineNum As Integer, b1Order, jsBody As JsonObject, sQueryOption As String
        Dim sCommand As String, MFO_DocEntry, MFO_DocNum As Integer
        Dim jsObj, jsCurrentMFO, jsNewMFO, jsNewMFO2, jsValue, jsOrder, b1Line As JsonObject, jsSalesOrders, jsValues As JsonArray
        Dim dtRqDate As Date, sRqDate, sLineMsg, s As String

        Try

            sLineMsg = ""

            objReturn = New JsonObject
            oMsgArray = New JsonArray

            '{"parameters":{"docentry":"203799", "linenum":0}}
            objparameters = obj("parameters")
            Try
                DocEntry = objparameters("docentry").ToString
            Catch ex As Exception
                Try
                    DocEntry = objparameters("DocEntry").ToString
                Catch ex2 As Exception
                    Dim ex3 As New Exception("Invalid Parameters")
                    Throw ex3
                End Try
            End Try

            Try
                LineNum = objparameters("linenum").ToString
            Catch ex As Exception
                Try
                    LineNum = objparameters("LineNum").ToString
                Catch ex2 As Exception
                    Dim ex3 As New Exception("Invalid Parameters")
                    Throw ex3
                End Try

            End Try


            pfObj = loginPFApi(sPFDetails, slCreds)
            oCIS_API = Init_CIS_API_SL()
            InitConstantsSL()

            jsBody = New JsonObject
            jsBody("QueryPath") = "$crossjoin(Orders, Orders/DocumentLines)"
            sQueryOption = "$expand=Orders($select=DocEntry,DocNum),Orders/DocumentLines($select=U_DocEntry,U_DocNum,U_JC1CfgID,ItemCode,Quantity,LineNum)"
            sQueryOption &= "&$filter=Orders/DocEntry eq Orders/DocumentLines/DocEntry and Orders/DocEntry eq " & DocEntry
            sQueryOption &= " and Orders/DocumentLines/LineNum eq " & LineNum
            jsBody("QueryOption") = sQueryOption

            'Get the MFO for this line and update it in B1/ProcessForce
            sCommand = "/QueryService_PostQuery"
            jsObj = Get_PostJson("POST", sCommand, jsBody.ToString, "application/json", 0, False)
            jsValues = jsObj("value")
            If jsValues.Count <> 1 Then
                objReturn("success") = False
                objReturn("resultcode") = 500
                objReturn("DocEntry") = DocEntry
                objReturn("LineNum") = LineNum
                objReturn("Error") = "Order Line Not Found!"
                Return objReturn.ToString
            End If
            jsValue = jsValues(0)

            jsOrder = jsValue("Orders")
            DocNum = jsOrder("DocNum").ToString

            b1Line = jsValue("Orders/DocumentLines")
            MFO_DocEntry = b1Line("U_DocEntry")
            MFO_DocNum = b1Line("U_DocNum")
            sCommand = "/api/ProcessForce/ManufacturingOrder/" & MFO_DocEntry
            'Get the manufacturing order.
            jsCurrentMFO = Get_PostJson("GET", sCommand, Nothing, "", 0, True)

            'Update the existing MF

            '***Determine requested production date here
            dtRqDate = Now.AddDays(1)
            sRqDate = dtRqDate.ToString("yyyy-MM-dd")
            jsNewMFO = HandleOneMFO(b1Line, LineNum, DocEntry, DocNum, sLineMsg, sRqDate, False)

            'jsCurrentMFO("RoutingOperations") = jsNewMFO("RoutingOperations")

            'jsNewMFO("DocEntry") = MFO_DocEntry.ToString
            'jsNewMFO("DocNum") = MFO_DocNum.ToString
            s = "Updated By CIS: "
            s &= Now.ToString.Format("yyyy-MM-dd hh:mm")
            jsCurrentMFO("U_Remarks") = s
            jsCurrentMFO("Items") = jsNewMFO("Items")
            sCommand = "/api/ProcessForce/ManufacturingOrder/" & MFO_DocEntry
            jsNewMFO2 = Get_PostJson("PUT", sCommand, jsCurrentMFO.ToString, "", 0, True)

            objReturn("success") = True
            objReturn("resultcode") = 200
            objReturn("MFO_Docnum") = MFO_DocNum.ToString
            objReturn("MFO_Entry") = MFO_DocEntry.ToString

            Return objReturn.ToString

        Catch ex As Exception
            Dim ex1 As New Exception("UpdateOneMFO: " & ex.Message)
            Throw ex1
        End Try

    End Function
    Public Function HandleOneMFO(b1Line As JsonObject, LineNum As Integer, iDocEntry As Integer, iDocNum As Integer, ByRef sLineMsg As String, sRqDate As String, bAdd As Boolean) As JsonObject
        Dim sLoc, JC1CfgID As String
        Dim jsSalesOrder, jsItem As JsonObject
        Dim oProductList As CIS_API.clsProductList, oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oConfigResponse As CIS_API.clsGetProductListResponse
        Dim oProducListConfig As CIS_API.clsProductListConfig
        Dim jsMFO As JsonObject, jsArItems As JsonArray, jsArSalesOrders As JsonArray
        Dim BomItemCode, sBOMBaseCode As String 'LineNum,
        Dim BomQuantity As Jayrock.Json.JsonNumber
        Dim dBomQuantity, dQty As Double
        Dim lPrices As List(Of Double), bFirstItem As Boolean, iSequence As Integer
        Dim oProductListQuestion As CIS_API.clsProductListQuestion, DeliveryDate As String
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim oProductListPartQuestion As CIS_API.clsProductListPartQuestion
        Dim dPrice, dLineTot, dTotPrice As Double
        Dim sFieldName, sItemCodem, sFieldValue, sItemCode As String
        Dim jsRoutingOperation, jsProductionResource As Json.JsonObject, iPrd, iRsc As Integer, sSeq As String
        Dim jsArProductionProcess, jsArProductionResources As JsonArray
        Dim jsProductionProcess, jsRoutingOperationsResource, jsNewMFO As JsonObject, jsArRoutingsOperations, jsArRoutingsOperationsResources As JsonArray
        Dim RtgOprCode, RtgOprCode2

        sLineMsg = ""

        Try


            JC1CfgID = b1Line("U_JC1CfgID")
            oCIS_API = GetCIS_Configuration(Nothing, JC1CfgID, oConfigResponse)
            oProductList = oConfigResponse.productList
            oProducListConfig = oProductList.Contents(0)

            ''Create the MFO
            ''Add the 
            jsMFO = New JsonObject
            jsArItems = New JsonArray
            jsArSalesOrders = New JsonArray

            BomItemCode = b1Line("ItemCode") ''Bom
            BomQuantity = b1Line("Quantity")
            LineNum = CInt(b1Line("LineNum").ToString)
            dBomQuantity = BomQuantity.ToDouble

            'jsMFO("U_Status") = "SC"
            jsMFO("U_RequiredDate") = sRqDate
            jsMFO("U_ItemCode") = BomItemCode
            jsMFO("U_Quantity") = dBomQuantity
            jsMFO("U_Description") = oProducListConfig.ModelDescription
            jsMFO("U_Remarks") = "From CIS"
            jsMFO("U_Revision") = "code00" ''might have to look this up????


            '   Loop  Items and add to MFO
            lPrices = New List(Of Double)
            bFirstItem = True
            iSequence = 0
            For Each oProductListItem In oProducListConfig.Contents ' 'oContents

                Select Case oProductListItem.Type

                    Case CIS_API.ProductListItemType.QUESTION_TYPE

                        oProductListQuestion = oProductListItem

                        For Each oProductListItem2 In oProductListQuestion.Contents 'the item list for this question 

                            If oProductListItem2 Is Nothing Then
                                GoTo next_item
                            End If



                            Select Case oProductListItem2.Type

                                Case CIS_API.ProductListItemType.AGGREGATE_TYPE

                                    If bFirstItem = True Then
                                        'skip the first item which is the BOM Code
                                        bFirstItem = False
                                        GoTo next_item
                                    End If

                                    oProductListPartAggregate = oProductListItem2

                                    sFieldName = ""
                                    sItemCode = oProductListPartAggregate.ItemName
                                    dQty = oProductListPartAggregate.Quantity

                                    jsItem = New JsonObject
                                    iSequence += 10
                                    jsItem("Sequence") = iSequence.ToString
                                    jsItem("U_ItemCode") = sItemCode
                                    jsItem("U_Description") = oProductListPartAggregate.ItemDescription
                                    jsItem("U_Quantity") = dQty
                                    jsItem("U_Revision") = "code00"

                                    For Each OneExtraField In oProductListPartAggregate.ExtraFieldData

                                        sFieldName = OneExtraField.Name
                                        sFieldValue = OneExtraField.Value

                                        Select Case sFieldName



                                            Case "Price"
                                                Try
                                                    dPrice = sFieldValue
                                                Catch
                                                    dPrice = 0
                                                End Try

                                                lPrices.Add(dPrice)

                                                Try
                                                    dLineTot = dPrice * dQty
                                                    dTotPrice = dTotPrice + dLineTot
                                                Catch ex As Exception
                                                    dTotPrice = dTotPrice
                                                End Try

                                        End Select
                                    Next

                                    jsArItems.Add(jsItem) 'Add the item to the MFO items list


                                Case CIS_API.ProductListItemType.QUESTIONPART_TYPE


                            End Select


next_item:
                        Next

                End Select

            Next 'Configuration Product List Item (Questions and items)

            sLoc = "7.0"


            jsMFO("Items") = jsArItems
            If bAdd = False Then
                'Only new items are needed
                Return jsMFO
            End If

            'Add the sales order to the MFO
            jsSalesOrder = New JsonObject
            jsSalesOrder("U_DocEntry") = iDocEntry.ToString
            jsSalesOrder("U_DocNo") = iDocNum.ToString
            jsSalesOrder("U_LineNo") = LineNum
            jsSalesOrder("U_ItemCode") = BomItemCode
            jsSalesOrder("U_ItemName") = oProducListConfig.ModelDescription
            jsSalesOrder("U_Quantity") = dBomQuantity
            jsSalesOrder("U_WhseCode") = "01" '????????????????????
            jsSalesOrder("U_IsViaMRP") = "No"
            jsSalesOrder("U_LineNo") = LineNum

            jsArSalesOrders.Add(jsSalesOrder)
            jsMFO("SalesOrders") = jsArSalesOrders


            sLoc = "8.0"
            ''Add the routings and resources. 
            sBOMBaseCode = GetBOMBaseCode(BomItemCode)
            'get the production process


            jsProductionProcess = getProductionProcess(sBOMBaseCode)
            jsArProductionProcess = jsProductionProcess("CT_PF_BOM12Collection")
            jsArProductionResources = jsProductionProcess("CT_PF_BOM16Collection")

            jsArRoutingsOperations = New Json.JsonArray
            For iPrd = 0 To jsArProductionProcess.Length - 1

                sLoc = "8.0." & (iPrd + 1).ToString

                jsProductionProcess = jsArProductionProcess(iPrd)
                jsRoutingOperation = New Json.JsonObject
                jsRoutingOperation("U_MorCode") = jsProductionProcess("U_BomCode")
                jsRoutingOperation("U_RevCode") = jsProductionProcess("U_RevCode")
                jsRoutingOperation("U_RtgCode") = jsProductionProcess("U_RtgCode")
                jsRoutingOperation("U_RtgOprCode") = jsProductionProcess("U_RtgOprCode")
                jsRoutingOperation("U_OprCode") = jsProductionProcess("U_OprCode")
                sSeq = ((iPrd + 1) * 10).ToString
                jsRoutingOperation("U_OprSequence") = sSeq
                jsArRoutingsOperationsResources = New JsonArray

                RtgOprCode = jsProductionProcess("U_RtgOprCode").ToString

                For iRsc = 0 To jsArProductionResources.Length - 1

                    jsProductionResource = jsArProductionResources(iRsc)
                    RtgOprCode2 = jsProductionResource("U_RtgOprCode").ToString
                    If RtgOprCode = RtgOprCode2 Then
                        jsRoutingOperationsResource = New JsonObject
                        jsRoutingOperationsResource("U_MorCode") = jsProductionResource("U_BomCode")
                        jsRoutingOperationsResource("U_RevCode") = jsProductionResource("U_RevCode")
                        jsRoutingOperationsResource("U_RscCode") = jsProductionResource("U_RscCode")
                        jsRoutingOperationsResource("U_RtgOprRscCode") = jsProductionResource("U_RtgOprRscCode")
                        jsRoutingOperationsResource("U_RunTime") = jsProductionResource("U_RunTime")
                        jsArRoutingsOperationsResources.Add(jsRoutingOperationsResource)
                    End If

                Next

                jsRoutingOperation("RoutingOperationResources") = jsArRoutingsOperationsResources
                jsArRoutingsOperations.Add(jsRoutingOperation)

            Next

            jsMFO("RoutingOperations") = jsArRoutingsOperations

            If bAdd Then
                jsNewMFO = POST_PUT_MfgOrd("POST", jsMFO)
                If IsNothing(jsNewMFO) Then
                    Dim ex1 As New Exception("MFO Failed! Order: " & iDocNum.ToString & " Line:" & LineNum.ToString & " BOM: " & BomItemCode)
                    Throw ex1
                End If
                Return jsNewMFO
            Else
                'just return for the routing operations
                Return jsMFO
            End If


        Catch ex As Exception
            'HandleOneMFO
            sLineMsg = "Order: " & iDocNum.ToString & " Line:" & (LineNum + 1).ToString & " " & ex.Message
            Dim ex1 As New Exception("HandleOneMFO  " & sLineMsg)
            Throw ex1

        End Try


    End Function
    Public Function GetItemInfoSL(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal obj As Jayrock.Json.JsonObject, iMSRP_PRICELIST As Integer)
        Dim dPrice As Double, s, itemcode, cardcode As String, dDate As Date, currency As String, sData As String
        Dim objparameters, objItem, objSuccess As JsonObject, iCount As Integer, objitems As JsonArray, dB1Price As Double
        Dim quoteid, customerid, customernumber, dealeraccount, currencycode, itemid, itemidResponse, dealerid, clientid As String, quantity As Double, sQuantity As String
        Dim description, PricelistToUse, sCustomerTaxable As String, dCost As Double, sTaxable, taxable As String, discount, dealerprice As Double
        Dim cisPriceList As String, altPrices As Dictionary(Of String, String)
        Dim customdata, ar() As String
        Dim EvalSystem, VATLiable As String, LstEvlPric, AvgPrice As Double, oJsonReturn As Jayrock.Json.JsonObject
        Dim ItemPriceReturnParams As New Jayrock.Json.JsonObject, sB1Currency As String, sb As StringBuilder
        Dim jsBP, jsObj, jsOITM As JsonObject, sCommand, sBatch, sBatchID, sContentType As String, d1 As Double
        Dim spricelistlocal, JC1_SPSegment As String
        Dim arParse(), firstLine, oneResponse, sVatLiable As String, sr As StringReader, j, k, iStart, iEnd, ilength As Integer, price, tempPrice, AvgStdPrice As Double, jsResponse As JsonObject
        Dim dtstart, dtstart2, dtend As Date, sLoc As String = "", oPriceBreaks As JsonObject
        Dim ItemParamObject, ItemParams As Jayrock.Json.JsonObject, sUrlArg As String
        Dim strBatchRequest As String, xrate, xrate1 As Double
        Dim rd_doorheight, rd_doorwidth As Double
        Dim customerPrice As Double
        Dim sPriceCurrency, sCustomPrice, sRazPriceList As String
        Dim objMain, objDet As JsonObject
        dtstart = Now
        itemidResponse = ""
        Dim sErrorReason, sReturn As String
        Dim sOld, sNew As String
        Dim bPriceCost As Boolean = False
        Dim priceArray As Dictionary(Of String, String)
        Dim itemDiscount As Double, strItemDiscount As String


        Try
            'Sample request data:
            '{"parameters":{"quoteid":150860,"customerid":48,"customernumber":"","dealerid":1,"dealeraccount":"","pricelist":"","date":"2019-03-11",
            '"preferred shipping method":"","default shipping notes":"","hide prices in reports":"N","customdata":"raz_sandbox2,1","ordertype":"C","currencycode":"USD","msrppricelist":"1"},
            '"items":[{"clientid":"1","itemid":"500004","quantity":1}]}}

            'RAZ: {"parameters":{"quoteid":10132,"customerid":3,"customernumber":"C00180","pricelist":"","date":"2024-06-26","customdata":"SBOTESTUS, 2","currencycode":"USD","IncludeQuantityPricingData":false},"items":[{"clientid":"0","itemid":"ZAB1820D","quantity":1}]}

            'Return data example
            '{"success":true,"results":[{"clientid":"1","itemid":"Z300","description":"","replacement":false,"quantity":"1","taxable":"1","fields":{"Price":2291.77,"Item Cost":0,"DealerPrice":2291.77,"RubberPrice":2291.77}},{"clientid":"2","itemid":"Z405","description":"","replacement":false,"quantity":"1","taxable":"1","fields":{"Price":10,"Item Cost":0,"DealerPrice":10,"RubberPrice":10}}]}

            sLoc = "0"
            sCustomPrice = "N"

            objparameters = obj("parameters")
            objitems = obj("items")


            sLoc = "1"

            cardcode = GetCardCodeAndPriceList(objparameters, PricelistToUse)


            If sCompanyCustomized = "RAZ" Then
                If cardcode <> "" Then
                    priceArray = GetRAZPriceListsForThisCustomer(cardcode)
                End If
            ElseIf bPriceAlt = True Then
                priceArray = GetAltPriceListsForThisCustomer(cardcode)
            End If

            sLoc = "1.1"

            If IsNothing(objparameters("dealerid")) Then
                dealerid = "-1"
                dealeraccount = String.Empty
            Else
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
            End If

            'If dealerid <> 1 And MSRP Not blank Then use MSRP
            If dealerid <> 1 Then 'Check for MSRP
                'The B1 config table entry will overwrite the web.config for iMSRP_PRICELIST
                sLoc = "3.3 "
                If IsNumeric(sMsrpPriceList) Then
                    iMSRP_PRICELIST = sMsrpPriceList
                End If

                If iMSRP_PRICELIST > 0 Then
                    PricelistToUse = iMSRP_PRICELIST.ToString
                End If
            End If

            sLoc = "1.2"

            dDate = CDate(objparameters("date"))

            sLoc = "1.3"

            currency = objparameters("currencycode")
            currency = CheckCadCode(currency)


            Dim sIncludeQuantityPricingData As String, bIncludeQuantityPricingData As Boolean
            sIncludeQuantityPricingData = ""
            bIncludeQuantityPricingData = False
            If bCISIncQtyBr Then
                Try
                    sIncludeQuantityPricingData = objparameters("IncludeQuantityPricingData").ToString
                Catch ex As Exception
                    sIncludeQuantityPricingData = ""
                End Try
                If UCase(sIncludeQuantityPricingData) = "TRUE" Then
                    bIncludeQuantityPricingData = True
                End If
            End If


            sLoc = "2"

            sCustomerTaxable = "N"
            If cardcode.Trim <> "" Then
                sCommand = "BusinessPartners('" & cardcode & "')?$select=VatLiable,PriceListNum"
                jsBP = Get_PostJson("GET", sCommand)
                If IsNothing(jsBP) Then
                    Dim ex As New Exception("Invalid Customer: " & cardcode)
                    Throw ex
                End If
                If jsBP("VatLiable") = "vLiable" Then
                    sCustomerTaxable = "Y"
                End If
                's = jsBP("PriceListNum").ToString
            End If




            sLoc = "4"
            'sB1Currency = GetB1CurrencyFromLocale(currency, oCompany)
            sB1Currency = CheckDollarCurrency(currency)
            'objitems = obj("items")
            iCount = objitems.Count

            sBatchID = "batch_36522ad7-fc75-4b56-8c71-56071383e77c"
            sBatch = "--" & sBatchID
            sb = New StringBuilder(sBatch)
            sb.AppendLine()
            sBatch = sBatch & "--"

            sLoc = "5"

            Dim sPrefix As String
            For i = 0 To iCount - 1
                objItem = objitems(i)
                itemid = objItem("itemid").ToString
                clientid = objItem("clientid").ToString
                quantity = objItem("quantity").ToDouble
                If sCompanyCustomized = "RAZ" Then
                    sCustomPrice = "N"
                    If Not IsNothing(objItem("JC1_CustomPrice")) Then
                        sCustomPrice = objItem("JC1_CustomPrice").ToString
                    ElseIf Not IsNothing(objItem("jc1_customprice")) Then
                        sCustomPrice = objItem("jc1_customprice").ToString
                    End If

                End If



                AddOrUpdateJSONField(objItem, False, "sPrefix", sPrefix)
                sCommand = ""

                Try

                    sPrefix = itemid.Substring(0, 3)
                Catch ex As Exception
                    sPrefix = ""
                End Try

                If UCase(sCompanyCustomized) = "ANDERSON" And (sPrefix = "BD_" Or sPrefix = "UC_" Or sPrefix = "UG_") Then
                    'Special handling for ANDERSON. Else skip to regular handling
                    Try


                        '1. Get the item data
                        sb.AppendLine("Content-Type: application/http")
                        sb.AppendLine("Content-Transfer-Encoding:binary")
                        sb.AppendLine()
                        sb.Append("GET ")

                        Select Case itemid.Substring(0, 3)
                            Case "BD_"
                                rd_doorheight = Math.Round(CDbl(objItem("rd_doorheight")), 4)
                                rd_doorwidth = Math.Round(CDbl(objItem("rd_doorwidth")), 4)
                                sCommand = "/b1s/v2/$crossjoin(JC1_BASE_DOOR,JC1_BASE_DOOR/JC1_BASE_DOOR_DETCollection)?"
                                sCommand &= "$expand=JC1_BASE_DOOR($select=Code,Name),JC1_BASE_DOOR/JC1_BASE_DOOR_DETCollection($select=Code,U_Width, U_Height, U_Price)"
                                sCommand &= "&$filter=JC1_BASE_DOOR/Code eq '" & itemid.ToString & "'"
                                sCommand &= " and JC1_BASE_DOOR/JC1_BASE_DOOR_DETCollection/Code eq JC1_BASE_DOOR/Code"
                                sCommand &= " and JC1_BASE_DOOR/JC1_BASE_DOOR_DETCollection/U_Width eq " & rd_doorwidth.ToString
                                sCommand &= " and JC1_BASE_DOOR/JC1_BASE_DOOR_DETCollection/U_Height eq " & rd_doorheight.ToString

                            Case "UC_"
                                rd_doorheight = Math.Round(CDbl(objItem("rd_doorheight")), 4)
                                rd_doorwidth = Math.Round(CDbl(objItem("rd_doorwidth")), 4)
                                sCommand = "/b1s/v2/$crossjoin(JC1_UPCHARGE,JC1_UPCHARGE/JC1_UPCHARGE_DETCollection)?"
                                sCommand &= "$expand=JC1_UPCHARGE($select=Code,Name),JC1_UPCHARGE/JC1_UPCHARGE_DETCollection($select=Code,U_Width, U_Height, U_Price)"
                                sCommand &= "&$filter=JC1_UPCHARGE/Code eq '" & itemid.ToString & "'"
                                sCommand &= " and JC1_UPCHARGE/JC1_UPCHARGE_DETCollection/Code eq JC1_UPCHARGE/Code"
                                sCommand &= " and JC1_UPCHARGE/JC1_UPCHARGE_DETCollection/U_Width eq " & rd_doorwidth.ToString
                                sCommand &= " and JC1_UPCHARGE/JC1_UPCHARGE_DETCollection/U_Height eq " & rd_doorheight.ToString

                            Case "UG_"
                                sCommand = "/b1s/v2/JC1_GLASS('" & itemid.ToString & "')?$select=Code,Name,U_Price"

                            Case Else
                                Dim ex1 As New Exception("Error in ANDERSON pricing - Bad Prefix! " & " Item:" & objItem.ToString)
                                itemidResponse = objItem.ToString
                                Throw ex1
                        End Select



                        sb.AppendLine(sCommand)
                        sb.AppendLine()
                        sb.AppendLine()
                        sb.AppendLine(sBatch)
                        sb.AppendLine()


                    Catch ex As Exception
                        Dim ex1 As New Exception("Error in ANDERSON pricing! " & ex.Message & " Item:" & objItem.ToString)
                        Throw ex1
                    End Try

                Else 'Regular price Handling - Not for prefixed Anderson items


                    'jsOITM = Get_PostJson("GET", sCommand)
                    '"EvalSystem","VATLiable", "LstEvlPric", "AvgPrice"
                    'sTaxable = GetTaxable(jsOITM("VatLiable"))
                    'EvalSystem = jsOITM("CostAccountingMethod")

                    '1. Get the item data
                    sb.AppendLine("Content-Type: application/http")
                    sb.AppendLine("Content-Transfer-Encoding:binary")
                    sb.AppendLine()
                    sb.Append("GET ")
                    sCommand = "/b1s/v1/Items('" & itemid & "')?$select=ItemCode,CostAccountingMethod,VatLiable,AvgStdPrice"
                    If bVndMkBuy Or sCompanyCustomized = "EVENLITE" Then
                        sCommand = sCommand & ",U_JC1_SPSegment"
                    End If
                    sb.AppendLine(sCommand)
                    sb.AppendLine()
                    sb.AppendLine()
                    sb.AppendLine(sBatch)
                    sb.AppendLine()

                    '2. Get the Item Price
                    'ItemPriceReturnParams = Get_PostJson("POST", "CompanyService_GetItemPrice", ItemParamObject.ToString)

                    ItemParamObject = New Jayrock.Json.JsonObject
                    ItemParams = New Jayrock.Json.JsonObject
                    ItemParams("ItemCode") = itemid
                    ItemParams("CardCode") = cardcode
                    ItemParams("Date") = dDate.ToString("yyyyMMdd")
                    ItemParams("Currency") = sB1Currency
                    'ItemPriceParams.UoMEntry = "" 'if different from Inventory UOM and available
                    ItemParams("UoMQuantity") = quantity 'This will discount by the quantity/price break if any
                    'ItemPriceParams.InventoryQuantity = Quantity this bill cause quantity to be muliplied by price
                    ItemParams("PriceList") = PricelistToUse  'non-zero price list will overwrite customer default price list
                    If sCompanyCustomized = "RAZ" And sCustomPrice = "Y" And Not IsNothing(priceArray) Then
                        'PricelistToUse = raz custom price list
                        If priceArray.TryGetValue("Custom", sRazPriceList) Then
                            ItemParams("PriceList") = sRazPriceList  'non-zero price list will overwrite customer default price list
                        End If
                    Else

                    End If

                    ItemParamObject("ItemPriceParams") = ItemParams

                    sb.AppendLine("Content-Type: application/http")
                    sb.AppendLine("Content-Transfer-Encoding:binary")
                    sb.AppendLine()
                    sb.Append("POST ")
                    sb.AppendLine("/b1s/v1/CompanyService_GetItemPrice")
                    sb.AppendLine()
                    sb.AppendLine()
                    sb.AppendLine(ItemParamObject.ToString)
                    sb.AppendLine()
                    sb.AppendLine(sBatch)
                    sb.AppendLine()


                    'ItemPriceReturnParams = Get_PostJson("POST", "CompanyService_GetItemPrice", ItemParamObject.ToString)

                    'dPrice = CDbl(ItemPriceReturnParams("Price").ToString)

                    'dealerprice = dPrice
                    'If dealerid <> 1 Then
                    '    ItemParams("CardCode") = ""
                    '    If Not IsNumeric(sMsrpPriceList) Then
                    '        sMsrpPriceList = "0"
                    '    End If
                    '    ItemParams("PriceList") = CInt(sMsrpPriceList)
                    '    ItemParamObject("ItemPriceParams") = ItemParams


                    '    '''sb.AppendLine("--changeset_myChangeset001")
                    '    '''sb.AppendLine("Content-Type: application/http")
                    '    '''sb.AppendLine("Content-Transfer-Encoding:binary")
                    '    '''sb.AppendLine()

                    '    ItemPriceReturnParams = Get_PostJson("POST", "CompanyService_GetItemPrice", ItemParamObject.ToString)

                    '    '''sb.AppendLine()
                    '    '''sb.AppendLine("POST /B1s/b1s/v1/CompanyService_GetItemPrice")
                    '    '''sb.AppendLine()
                    '    '''sb.AppendLine(ItemParamObject.ToString)
                    '    '''sb.AppendLine()

                    '    dPrice = CDbl(ItemPriceReturnParams("Price").ToString)
                    '    'dPrice = GetOneItemPrice(itemid, "", quantity, dDate, currency, sMsrpPriceList)
                    'End If


                    sb.AppendLine("Content-Type: application/http")
                    sb.AppendLine("Content-Transfer-Encoding:binary")
                    sb.AppendLine()


                    sLoc = "6"

                    '3. Get the cost
                    If IsNumeric(sCostList) Then
                        'use the configured cost list if it exists
                    Else
                        sCostList = "0"
                        'This will just use the price as a placeholder. It will be ignored later.
                    End If

                    '
                    sLoc = "7"

                    ItemParams("CardCode") = ""
                    ItemParams("PriceList") = CInt(sCostList)
                    ItemParamObject("ItemPriceParams") = ItemParams
                    sb.AppendLine()
                    sb.Append("POST ")
                    sb.AppendLine("/b1s/v1/CompanyService_GetItemPrice")
                    sb.AppendLine()
                    sb.AppendLine()
                    sb.AppendLine(ItemParamObject.ToString)
                    sb.AppendLine()
                    sb.AppendLine(sBatch)
                    sb.AppendLine()


                    sLoc = "8"

                    '4. Get the Dealer Price                
                    ItemParams("ItemCode") = itemid
                    sLoc = "8.1 " & itemid
                    If dealeraccount = Nothing Then
                        dealeraccount = ""
                    End If
                    sLoc = "8.2  " & itemid
                    If dealeraccount = "" Then
                        ItemParams("CardCode") = cardcode
                        sLoc = "8.3 " & itemid
                    Else
                        If dealerid = "1" And bDealer1Price Then
                            ItemParams("CardCode") = cardcode
                            sLoc = "8.4 " & itemid
                        Else
                            ItemParams("CardCode") = dealeraccount
                            sLoc = "8.5 " & itemid
                        End If
                    End If

                    sLoc = "8.6 " & itemid

                    ItemParams("Date") = dDate.ToString("yyyyMMdd")
                    ItemParams("Currency") = sB1Currency
                    'ItemPriceParams.UoMEntry = "" 'if different from Inventory UOM and available
                    ItemParams("UoMQuantity") = quantity 'This will discount by the quantity/price break if any
                    'ItemPriceParams.InventoryQuantity = Quantity this bill cause quantity to be muliplied by price

                    ItemParams("PriceList") = "0"   'non-zero price list will overwrite customer(dealers) default price list
                    ItemParamObject("ItemPriceParams") = ItemParams

                    sLoc = "8.7 " & itemid

                    sb.AppendLine("Content-Type: application/http")
                    sb.AppendLine("Content-Transfer-Encoding:binary")
                    sb.AppendLine()
                    sb.Append("POST ")
                    sb.AppendLine("/b1s/v1/CompanyService_GetItemPrice")
                    sb.AppendLine()
                    sb.AppendLine()
                    sb.AppendLine(ItemParamObject.ToString)
                    sb.AppendLine()
                    sb.AppendLine(sBatch)
                    sb.AppendLine()

                    If sCompanyCustomized = "RAZ" Then
                        'Add code to pull in additional RAZ Prices
                        If Not IsNothing(priceArray) Then
                            GetRAZPrices(sb, priceArray, sBatch, itemid, quantity, sCustomPrice)
                        End If
                    ElseIf bPriceAlt Then
                        GetAltPrices(sb, priceArray, sBatch, itemid, quantity)
                    End If


                    'sLoc = "9"

                    ''This did not work well in a batch - any error stops the batch
                    ''To add service layer support it will be necessary to make two more calls for each item code to check for price breaks. 
                    ''One by customer and one by pricelist
                    ''will be handled after the batch returns and before writing the JSON
                    ''

                    ''5. Get the  customer quantity breaks
                    'sUrlArg = " /b1s/v1/SpecialPrices(CardCode='" & cardcode & "',ItemCode='A00002')"
                    'sb.AppendLine("Content-Type: application/http")
                    'sb.AppendLine("Content-Transfer-Encoding:binary")
                    'sb.AppendLine()
                    'sb.Append("GET")
                    'sb.Append(sUrlArg)
                    'sb.AppendLine("")
                    'sb.AppendLine()
                    'sb.AppendLine(sBatch)
                    'sb.AppendLine()

                    ''6. Get the price List Breaks
                    'sUrlArg = " /b1s/v1/SpecialPrices(CardCode='" & "*" & iPriceListNum.ToString & "',ItemCode='A00002')"
                    'sb.AppendLine("Content-Type: application/http")
                    'sb.AppendLine("Content-Transfer-Encoding:binary")
                    'sb.AppendLine()
                    'sb.Append("GET")
                    'sb.Append(sUrlArg)
                    'sb.AppendLine("")
                    'sb.AppendLine()
                    'sb.AppendLine(sBatch)
                    'sb.AppendLine()

                End If

Skip_Item:
            Next i

            sLoc = "9"

            strBatchRequest = sb.ToString

            xrate = GetExchangeRateSL(sB1Currency, dDate)
            sContentType = "multipart/mixed; boundary=" & sBatchID
            dtstart2 = Now
            oJsonReturn = Get_PostJson("POST", "$batch", strBatchRequest, sContentType)
            'LogSeconds(dtstart2, "$batch")

            BatchCode = sb.ToString


            sData = oJsonReturn("data")
            BatchData = sData

            sLoc = "9.0 "

            sr = New StringReader(sData)
            firstLine = sr.ReadLine 'the first line is the delimiter of the responses
            'If the first line is blank try the second
            If firstLine.Trim = "" Then
                firstLine = sr.ReadLine 'the first line is the delimiter of the responses
            End If

            Dim al As ArrayList, nextStart As Integer, sResponse As String

            sLoc = "9.1 "

            'splitting responses did not work for the long delimiter
            'scan through the string and split into an array
            al = New ArrayList
            nextStart = 1
            iStart = -1
            Do Until iStart = 0
                iStart = InStr(nextStart, sData, firstLine, CompareMethod.Text)
                al.Add(iStart)
                nextStart = iStart + firstLine.Length
            Loop


            sLoc = "9.2 "

            'result list has two extra elements at end
            'ignore them
            'also subract one more for reference zero - thus al.Count - 3
            ReDim arParse(al.Count - 3)
            For i = 0 To al.Count - 3
                iStart = CInt(al(i) - 1)
                iEnd = CInt(al(i + 1)) - 2
                ilength = iEnd - iStart
                sResponse = sData.Substring(iStart, ilength)
                arParse(i) = sResponse
            Next

            sLoc = "9.3 "

            w.WriteStartObject()
            w.WriteMember("success")
            w.WriteBoolean(True)
            w.WriteMember("resultcode")
            w.WriteNumber(0)
            w.WriteMember("results")
            w.WriteStartArray()

            'Write Array of Items here from service layer data

            sLoc = "10 "
            Dim oItemJson As JsonObject, ar1 As String(), strPrice, calcPrice, msg As String, iPos As Integer
            strPrice = ""
            msg = "start"

            j = 0
            k = 0
            sTaxable = ""
            Dim arValue As JsonArray, oneItem As JsonObject
            For i = 0 To arParse.Count - 1

                sLoc = "10.1 "

                objItem = objitems(k)
                itemid = objItem("itemid").ToString
                Try
                    sPrefix = itemid.Substring(0, 3)
                Catch ex As Exception
                    sPrefix = ""
                End Try

                sLoc = "10.2 "

                oneResponse = arParse(i)
                If oneResponse.Contains("""error""") Then
                    sLoc = "10.3 "
                    oItemJson = objitems(k)
                    itemidResponse = oItemJson("itemid")
                    sErrorReason = "Item: " & itemidResponse & " " & oneResponse & "}"
                    objItem = objitems(k)
                    itemid = objItem("itemid").ToString
                    clientid = objItem("clientid").ToString
                    quantity = objItem("quantity").ToDouble

                    'write error and goto next
                    'w = New Jayrock.Json.JsonTextWriter
                    'msg = "B1 Item Error"
                    'w.WriteStartObject()
                    'w.WriteMember("success")
                    'w.WriteBoolean(False)
                    'w.WriteMember("resultcode")
                    'w.WriteNumber(ERROR_BATCH_FAILURE)
                    'w.WriteMember("results")
                    'w.WriteStartArray()
                    WriteOneItem(w, clientid, itemid, False, quantity, "", 0.0, 0.0, "0", 0.0, Nothing, msg, True, sErrorReason)
                    w.WriteEndArray() 'End Array of Items
                    w.WriteEndObject()

                    sLoc = "10.4 "

                    sReturn = w.ToString
                    sOld = """success"":true,""resultcode"":0,"
                    sNew = """success"":false,""resultcode"":-6, ""messages"": [""Error processing request For item " & itemid & ": Entity with the specified value does not exist.""],"
                    sReturn = sReturn.Replace(sOld, sNew)
                    Return sReturn

                End If

                sLoc = "10.5 "

                If UCase(sCompanyCustomized) = "ANDERSON" And (sPrefix = "BD_" Or sPrefix = "UC_" Or sPrefix = "UG_") Then
                    'Custom Price Handling for Anderson Door

                    itemid = objItem("itemid").ToString
                    clientid = objItem("clientid").ToString
                    quantity = objItem("quantity").ToDouble

                    dealerprice = 0
                    description = ""
                    customerPrice = 0
                    dCost = 0
                    sTaxable = "1"
                    oPriceBreaks = Nothing
                    msg = ""

                    jsResponse = ParseResponse(oneResponse)

                    If sPrefix = "UG_" Then
                        oneItem = jsResponse
                    Else 'BD_,UC_
                        rd_doorheight = Math.Round(CDbl(objItem("rd_doorheight")), 4)
                        rd_doorwidth = Math.Round(CDbl(objItem("rd_doorwidth")), 4)

                        arValue = jsResponse("value")

                        Dim sMsg As String

                        If arValue.Count = 0 Then
                            itemidResponse = itemid
                            sMsg = "B1: No Price Found for item: " & itemid & " width: " & rd_doorwidth & " height: " & rd_doorheight
                            Dim ex1 As New Exception(sMsg)
                            Throw ex1
                        ElseIf arValue.Count > 1 Then
                            itemidResponse = itemid
                            sMsg = "B1: More than one Price found for item:  " & itemid & " width: " & rd_doorwidth & " height: " & rd_doorheight
                            Dim ex1 As New Exception(sMsg)
                            Throw ex1
                        End If

                        oneItem = arValue(0)

                    End If

                    sLoc = "10.6 "

                    Select Case sPrefix
                        Case "BD_"
                            objMain = oneItem("JC1_BASE_DOOR")
                            objDet = oneItem("JC1_BASE_DOOR/JC1_BASE_DOOR_DETCollection")
                            customerPrice = objDet("U_Price").ToString
                            description = objMain("Name").ToString
                            msg = "W=" & rd_doorwidth.ToString & " H=" & rd_doorheight.ToString
                        Case "UC_"
                            objMain = oneItem("JC1_UPCHARGE")
                            objDet = oneItem("JC1_UPCHARGE/JC1_UPCHARGE_DETCollection")
                            description = objMain("Name").ToString
                            customerPrice = objDet("U_Price").ToString
                            msg = "W=" & rd_doorwidth.ToString & " H=" & rd_doorheight.ToString
                        Case "UG_"
                            itemid = oneItem("Code")
                            description = oneItem("Name")
                            customerPrice = oneItem("U_Price").ToString
                            msg = ""
                    End Select

                    sLoc = "10.6 "

                    WriteOneItem(w, clientid, itemid, False, quantity, description, customerPrice, dCost, sTaxable, dealerprice, oPriceBreaks, msg)
                    j = 0
                    k = k + 1

                Else 'Standard price handling

                    sLoc = "10.7"

                    jsResponse = ParseResponse(oneResponse)



                    Select Case j

                        Case 0
                            sLoc = "10.8"


                            dealerprice = 0
                            description = ""
                            customerPrice = 0
                            dCost = 0
                            sTaxable = "0"
                            oPriceBreaks = Nothing
                            msg = ""

                            oItemJson = objitems(k)
                            itemidResponse = oItemJson("itemid")
                            'if the jsresponse contains an error then just send the error



                            sVatLiable = jsResponse("VatLiable")
                            Try
                                AvgStdPrice = jsResponse("AvgStdPrice").ToString
                            Catch ex As Exception
                                AvgStdPrice = "0.0"
                            End Try

                            sTaxable = GetTaxable(sVatLiable)
                            '
                            description = ""

                            If IsNothing(jsResponse("U_JC1_SPSegment")) Then
                                jsResponse("U_JC1_SPSegment") = ""
                            End If
                            Try
                                JC1_SPSegment = jsResponse("U_JC1_SPSegment")
                                If JC1_SPSegment.Trim <> "" Then
                                    description = JC1_SPSegment
                                End If
                            Catch ex As Exception
                                'no problem
                            End Try


                            j = 1
                            GoTo Next_I

                        Case 1

                            sLoc = "10.9 "


                            strPrice = jsResponse("Price").ToString
                            '
                            sLoc = "10.9.0"
                            iPos = InStr(1, strPrice, "E", CompareMethod.Text)
                            sLoc = "10.9.00"
                            If iPos > 0 Then
                                sLoc = "10.9.1"
                                ar1 = strPrice.Split("E")
                                'msg = ar1(0)
                                calcPrice = Replace(ar1(0), ",", "")
                                calcPrice = Replace(calcPrice, ".", "")
                                price = calcPrice
                                msg = "top " & calcPrice
                            Else
                                sLoc = "10.9.2"
                                iPos = InStr(1, strPrice, ".", CompareMethod.Text)
                                If iPos > 0 Then
                                    ar1 = strPrice.Split(".")
                                    strPrice = ar1(0)
                                    strPrice = strPrice & "." & Left(ar1(1), 3)
                                    price = strPrice
                                    price = Math.Round(price, 3)
                                Else
                                    price = strPrice
                                End If
                                msg = iPos.ToString & ": " & strPrice

                            End If
                            'price = jsResponse("Price").ToString
                            'price = Math.Round(price, 4)
                            sLoc = "10.9.3"
                            sPriceCurrency = jsResponse("Currency")
                            sLoc = "10.9.3.0"
                            If sPriceCurrency <> sB1Currency Then
                                xrate1 = GetExchangeRateSL(sPriceCurrency, dDate)
                                xrate1 = Math.Round(xrate1, 4)
                                price = Math.Round(price * xrate1, 3)
                            End If
                            sLoc = "10.9.4"

                            strItemDiscount = jsResponse("Discount").ToString
                            itemDiscount = strItemDiscount
                            If itemDiscount = 0 Then
                                customerPrice = price
                            Else
                                itemDiscount = (100 - itemDiscount) / 100
                                customerPrice = price * itemDiscount
                            End If










                            sLoc = "10.9.5"
                            j = 2
                            GoTo Next_I

                        Case 2

                            sLoc = "10.10"

                            If Not IsNumeric(sCostList) Then
                                dCost = AvgStdPrice
                            ElseIf sCostList = "0" Then
                                dCost = AvgStdPrice
                            Else
                                dCost = jsResponse("Price").ToString
                            End If

                            j = 3

                            GoTo Next_I


                        Case 3

                            sLoc = "10.11"

                            objItem = objitems(k)
                            itemid = objItem("itemid").ToString
                            clientid = objItem("clientid").ToString
                            quantity = objItem("quantity").ToDouble
                            tempPrice = 0
                            If Not IsNothing(jsResponse) Then
                                tempPrice = jsResponse("Price").ToString
                            End If


                            If sPriceCurrency <> sB1Currency Then
                                'xrate1 = GetExchangeRateSL(sPriceCurrency, dDate)
                                'xrate1 = Math.Round(xrate1, 4)
                                tempPrice = Math.Round(tempPrice * xrate1, 3)
                            End If
                            strPrice = tempPrice.ToString
                            iPos = InStr(1, strPrice, ".", CompareMethod.Text)
                            If iPos > 0 Then
                                ar1 = strPrice.Split(".")
                                strPrice = ar1(0) & "." & Left(ar1(1), 3)
                                tempPrice = strPrice
                                dealerprice = Math.Round(tempPrice, 3)

                            Else
                                dealerprice = strPrice
                            End If


                            msg = iPos.ToString & ": " & strPrice
                            msg = ""


                            'dealerprice = Math.Round(dealerprice, 4)
                            oPriceBreaks = jsResponse("PriceBreaks")

                            'If dealerid <> 1 And iMSRP_PRICELIST > 0 Then
                            '    'the customer will get the msrp - override the dealer price
                            '    price = jsResponse("Price").ToString

                            'End If

                            'What is this for?
                            If CInt(clientid) >= 67 Then
                                j = j
                            End If

                            sLoc = "10.11.1"
                            altPrices = Nothing
                            j = 4

                            If sCompanyCustomized = "RAZ" And Not IsNothing(priceArray) Then
                                'Get the raz prices
                                GoTo Next_I
                            ElseIf bPriceAlt Then
                                'Get the alternate price
                                GoTo Next_I
                            Else
                                'no extra prices 
                                WriteOneItem(w, clientid, itemid, False, quantity, description, customerPrice, dCost, sTaxable, dealerprice, oPriceBreaks, msg, False, "", altPrices)

                            End If

                        Case 4
                            If Not IsNothing(priceArray) Then
                                altPrices = New Dictionary(Of String, String)
                                ParseAltPrices(jsResponse, 0, priceArray, altPrices)
                                j = 5
                                If sCompanyCustomized = "RAZ" Then
                                    GoTo Next_I
                                Else
                                    'This includes the alternate price
                                    WriteOneItem(w, clientid, itemid, False, quantity, description, customerPrice, dCost, sTaxable, dealerprice, oPriceBreaks, msg, False, "", altPrices)
                                End If
                            End If

                        Case 5
                            ParseAltPrices(jsResponse, 1, priceArray, altPrices)
                            j = 6
                            GoTo Next_I
                        Case 6
                            ParseAltPrices(jsResponse, 2, priceArray, altPrices)
                            j = 7
                            GoTo Next_I
                        Case 7
                            ParseAltPrices(jsResponse, 3, priceArray, altPrices)
                            j = 8
                            GoTo Next_I
                        Case 8
                            ParseAltPrices(jsResponse, 4, priceArray, altPrices)
                            j = 9
                            WriteOneItem(w, clientid, itemid, False, quantity, description, customerPrice, dCost, sTaxable, dealerprice, oPriceBreaks, msg, False, "", altPrices)


                    End Select


                    sLoc = "10.12"


                    j = 0
                    k = k + 1


                End If 'regular pricing


Next_I:

            Next

            w.WriteEndArray() 'End Array of Items


            sLoc = "11"

            dtend = Now
            Dim dDiff As Double, lDiff As Long
            lDiff = dtend.Ticks - dtstart.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            w.WriteMember("@!@!_sl_secs")
            w.WriteNumber(dDiff) ' 
            lDiff = dtend.Ticks - dtCallStart.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            w.WriteMember("@!@!_tot_secs")
            w.WriteNumber(dDiff) ' 
            w.WriteEndObject() ' results


            sLoc = "12"


            Return w.ToString

        Catch ex As Exception
            If Not IsNothing(itemidResponse) Then
                sLoc = "Error Item:" & itemidResponse & " !!! Location:" & sLoc
            End If

            Dim ex1 As New Exception("CISDLL2.GETITEMINFO " & sLoc & " " & ex.Message)
            Throw ex1

        End Try

    End Function
    Function GetRAZPriceListsForThisCustomer(sCardCode As String) As Dictionary(Of String, String)
        Dim SAPriceName, MSRPName, SAMSRPName, BaseName, SABaseName, sCustomName, sSACustomName, sCommand As String
        Dim sPriceNbr As String
        Dim jsBP, jsPriceNbrs As JsonObject, sbCommand As StringBuilder
        Dim priceArray As Dictionary(Of String, String)

        Try
            priceArray = New Dictionary(Of String, String)
            If sCardCode = "" Then
                'just return blank array to prevent error
                sPriceNbr = 0.ToString
                priceArray.Add("SAPrice", "")
                priceArray.Add("MSRP", "")
                priceArray.Add("SAMSRP", "")
                priceArray.Add("Base", "")
                priceArray.Add("SABase", "")
                priceArray.Add("Custom", "")
                priceArray.Add("SACustom", "")
                Return priceArray
            End If

            sCommand = "BusinessPartners('" & sCardCode & "')?$select=U_JC1_SAPrice,U_JC1_MSRP,U_JC1_SAMSRP,U_JC1_SAMSRP,U_JC1_Base,U_JC1_SABase, U_JC1_Custom, U_JC1_SACustom "
            jsBP = Get_PostJson("GET", sCommand)
            SAPriceName = jsBP("U_JC1_SAPrice")
            MSRPName = jsBP("U_JC1_MSRP")
            SAMSRPName = jsBP("U_JC1_SAMSRP")
            BaseName = jsBP("U_JC1_Base")
            SABaseName = jsBP("U_JC1_SABase")
            sCustomName = jsBP("U_JC1_Custom")
            sSACustomName = jsBP("U_JC1_SACustom")
            '
            sbCommand = New StringBuilder("PriceLists?$select=PriceListName,PriceListNo")
            sbCommand.Append("&$filter=")
            sbCommand.Append("PriceListName eq '")
            sbCommand.Append(SAPriceName)
            sbCommand.Append("' or PriceListName eq '")
            sbCommand.Append(MSRPName)
            sbCommand.Append("' or PriceListName eq '")
            sbCommand.Append(SAMSRPName)
            sbCommand.Append("' or PriceListName eq '")
            sbCommand.Append(BaseName)
            sbCommand.Append("' or PriceListName eq '")
            sbCommand.Append(SABaseName)
            sbCommand.Append("' or PriceListName eq '")
            sbCommand.Append(sCustomName)
            sbCommand.Append("' or PriceListName eq '")
            sbCommand.Append(sSACustomName)
            sbCommand.AppendLine("'")
            sCommand = sbCommand.ToString

            jsPriceNbrs = Get_PostJson("GET", sCommand)

            sPriceNbr = GetPriceNum(jsPriceNbrs, SAPriceName)
            priceArray.Add("SAPrice", sPriceNbr.ToString)
            sPriceNbr = GetPriceNum(jsPriceNbrs, MSRPName)
            priceArray.Add("MSRP", sPriceNbr.ToString)
            sPriceNbr = GetPriceNum(jsPriceNbrs, SAMSRPName)
            priceArray.Add("SAMSRP", sPriceNbr.ToString)
            sPriceNbr = GetPriceNum(jsPriceNbrs, BaseName)
            priceArray.Add("Base", sPriceNbr.ToString)
            sPriceNbr = GetPriceNum(jsPriceNbrs, SABaseName)
            priceArray.Add("SABase", sPriceNbr.ToString)
            sPriceNbr = GetPriceNum(jsPriceNbrs, sCustomName)
            priceArray.Add("Custom", sPriceNbr.ToString)
            sPriceNbr = GetPriceNum(jsPriceNbrs, sSACustomName)
            priceArray.Add("SACustom", sPriceNbr.ToString)

            Return priceArray

        Catch ex As Exception
            Dim ex1 As New Exception("GetRAZPriceListsForThisCustomer: " & ex.Message)
            Throw ex1
        End Try

    End Function
    Function GetAltPriceListsForThisCustomer(sCardCode As String) As Dictionary(Of String, String)
        Dim AltPriceName, MSRPName, SAMSRPName, BaseName, SABaseName, sCommand As String
        Dim sPriceNbr As String
        Dim jsBP, jsPriceNbrs As JsonObject, sbCommand As StringBuilder
        Dim priceArray As Dictionary(Of String, String)

        Try
            priceArray = New Dictionary(Of String, String)
            If sCardCode = "" Then
                'just return blank array to prevent error
                sPriceNbr = 0.ToString
                priceArray.Add("PriceAlt", "")
                Return priceArray
            End If

            sCommand = "BusinessPartners('" & sCardCode & "')?$select=U_JC1_AltPriceLst"
            jsBP = Get_PostJson("GET", sCommand)
            AltPriceName = jsBP("U_JC1_AltPriceLst")
            '
            sbCommand = New StringBuilder("PriceLists?$select=PriceListName,PriceListNo")
            sbCommand.Append("&$filter=")
            sbCommand.Append("PriceListName eq '")
            sbCommand.Append(AltPriceName)
            sbCommand.Append("'")

            sCommand = sbCommand.ToString

            jsPriceNbrs = Get_PostJson("GET", sCommand)

            sPriceNbr = GetPriceNum(jsPriceNbrs, AltPriceName)
            priceArray.Add("PriceAlt", sPriceNbr.ToString)

            Return priceArray

        Catch ex As Exception
            Dim ex1 As New Exception("GetRAZPriceListsForThisCustomer: " & ex.Message)
            Throw ex1
        End Try

    End Function
    Function GetAltPrices(ByRef sb As StringBuilder, priceArray As Dictionary(Of String, String), sBatch As String, sItemCode As String, quantity As Double) As Dictionary(Of String, String)
        Dim oReturnDict As Dictionary(Of String, String)
        Dim sCustomDetArray(), sCustomDetItem(), sBatchEnd As String
        Dim sPriceItem As String, iItem As Integer, sbCommand As StringBuilder, sContentType, strBatchRequest As String
        Dim oJsonReturn, jsPriceNbrs, jsItemPrice, jsBP As JsonObject, ItemParams, ItemParamObject As JsonObject
        Dim dDate As Date = Now, arParse() As String
        Dim sData, sPriceListName, sPriceListNo, firstline, sPrice As String, SR As StringReader, dPrice As Double
        Dim al As ArrayList, nextStart, iStart, iEnd, iLength As Integer, sResponse, oneResponse, sJson As String
        Dim SAPriceName, MSRPName, SAMSRPName, BaseName, SABaseName, sCommand As String
        Dim SAPriceNbr, MSRPNbr, SAMSRPNbr, BaseNbr, SABasebr As String, sPriceNbr As String


        Try


            For Each kvp As KeyValuePair(Of String, String) In priceArray
                sPriceListName = kvp.Key
                sPriceListNo = kvp.Value
                If IsNothing(sPriceListNo) Then
                    sPriceListNo = ""
                ElseIf sPriceListNo = "" Then
                    sPriceListNo = ""
                End If

                ItemParams = New JsonObject
                ItemParamObject = New JsonObject
                ItemParams("ItemCode") = sItemCode
                ItemParams("CardCode") = ""
                ItemParams("PriceList") = sPriceListNo
                ItemParams("Date") = dDate.ToString("yyyyMMdd")
                'ItemParams("Currency") = sB1Currency
                ItemParams("UoMQuantity") = quantity 'This will discount by the quantity/price break if any
                ItemParamObject("ItemPriceParams") = ItemParams
                '
                'sb.AppendLine(sBatch)
                sb.AppendLine("Content-Type: application/http")
                sb.AppendLine("Content-Transfer-Encoding:binary")
                sb.AppendLine()
                sb.Append("POST ")
                sb.AppendLine("/b1s/v1/CompanyService_GetItemPrice")
                sb.AppendLine()
                sb.AppendLine()
                sb.AppendLine(ItemParamObject.ToString)
                sb.AppendLine()
                sb.AppendLine(sBatch)
                sb.AppendLine()

            Next

            Dim s = sb.ToString


        Catch ex As Exception
            Dim ex1 As New Exception("GetAltPrices: " & ex.Message & " " & ex.StackTrace)
            Throw ex1

        End Try

    End Function
    Function GetRAZPrices(ByRef sb As StringBuilder, priceArray As Dictionary(Of String, String), sBatch As String, sItemCode As String, quantity As Double, sCustomPrice As String) As Dictionary(Of String, String)
        Dim oReturnDict As Dictionary(Of String, String)
        Dim sCustomDetArray(), sCustomDetItem(), sBatchEnd As String
        Dim sPriceItem As String, iItem As Integer, sbCommand As StringBuilder, sContentType, strBatchRequest As String
        Dim oJsonReturn, jsPriceNbrs, jsItemPrice, jsBP As JsonObject, ItemParams, ItemParamObject As JsonObject
        Dim dDate As Date = Now, arParse() As String
        Dim sData, sPriceListName, sPriceListNo, firstline, sPrice As String, SR As StringReader, dPrice As Double
        Dim al As ArrayList, nextStart, iStart, iEnd, iLength As Integer, sResponse, oneResponse, sJson As String
        Dim SAPriceName, MSRPName, SAMSRPName, BaseName, SABaseName, sCommand As String
        Dim SAPriceNbr, MSRPNbr, SAMSRPNbr, BaseNbr, SABasebr As String, sPriceNbr As String
        Dim kvp As KeyValuePair(Of String, String), sSAPriceList As String, localPriceArray As Dictionary(Of String, String)


        Try
            sSAPriceList = ""


            localPriceArray = New Dictionary(Of String, String)(priceArray)

            If sCustomPrice = "Y" Then
                If priceArray.TryGetValue("SACustom", sSAPriceList) Then
                    localPriceArray.Item("SAPrice") = sSAPriceList
                End If
            End If

            localPriceArray.Remove("Custom")
            localPriceArray.Remove("SACustom")

            For Each kvp In localPriceArray

                sPriceListName = kvp.Key
                sPriceListNo = kvp.Value
                If IsNothing(sPriceListNo) Then
                    sPriceListNo = ""
                ElseIf sPriceListNo = "" Then
                    sPriceListNo = ""
                End If

                ItemParams = New JsonObject
                ItemParamObject = New JsonObject
                ItemParams("ItemCode") = sItemCode
                ItemParams("CardCode") = ""
                ItemParams("PriceList") = sPriceListNo
                ItemParams("Date") = dDate.ToString("yyyyMMdd")
                'ItemParams("Currency") = sB1Currency
                ItemParams("UoMQuantity") = quantity 'This will discount by the quantity/price break if any
                ItemParamObject("ItemPriceParams") = ItemParams
                '
                'sb.AppendLine(sBatch)
                sb.AppendLine("Content-Type: application/http")
                sb.AppendLine("Content-Transfer-Encoding:binary")
                sb.AppendLine()
                sb.Append("POST ")
                sb.AppendLine("/b1s/v1/CompanyService_GetItemPrice")
                sb.AppendLine()
                sb.AppendLine()
                sb.AppendLine(ItemParamObject.ToString)
                sb.AppendLine()
                sb.AppendLine(sBatch)
                sb.AppendLine()

            Next

            Dim s = sb.ToString


        Catch ex As Exception
            Dim ex1 As New Exception("GetRAZPrices: " & ex.Message & " " & ex.StackTrace)
            Throw ex1

        End Try

    End Function

    Private Function ParseAltPrices(jsItemPrice As JsonObject, iIndex1 As Integer, pricearray As Dictionary(Of String, String), ByRef razprices As Dictionary(Of String, String))
        Dim oReturnDict As Dictionary(Of String, String), sPrice, sPriceListName, sPriceListNo As String, dPrice As Double


        sPrice = jsItemPrice("Price").ToString
        sPriceListName = pricearray.ElementAt(iIndex1).Key
        sPriceListNo = pricearray.ElementAt(iIndex1).Value
        'If the price list is blank or 0 then B1 might return a default non-zero price
        'But the price needs to be zero - so this will force it.
        If IsNothing(sPriceListNo) Then
            sPrice = "0"
        ElseIf sPriceListNo = "" Then
            sPrice = "0"
        End If
        dPrice = CDbl(sPrice)
        razprices.Add(sPriceListName, sPrice)

    End Function
    Private Function GetPriceNum(jsPriceNbrs As JsonObject, PricelistName As String) As String
        Dim jsArray As JsonArray, i As Integer, s, s2 As String, jsObj As JsonObject

        s = ""
        jsArray = jsPriceNbrs("value")
        For i = 0 To jsArray.Count - 1
            jsObj = jsArray(i)
            s2 = jsObj("PriceListName")
            If s2 = PricelistName Then
                s = jsObj("PriceListNo").ToString
                If IsNothing(s) Then s = "0"
                Return s
            End If
        Next

        Return s
    End Function
    Public Function GetExchangeRateSL(sCurrency As String, dtDate As Date) As Double
        Dim s, sMainCurncy As String
        Dim sSQL As String, bOK As Boolean, ar() As String, rate As Double
        Dim CurrencyInfo As Jayrock.Json.JsonObject, sBody As String
        Dim obj As JsonObject = Nothing, data As JsonObject, sRate As String

        Try

            rate = 1.0

            sMainCurncy = Admininfo("SystemCurrency")

            If sMainCurncy = sCurrency Or sCurrency.Trim = "" Then
                'Currencies match
                Return rate '1.0
            Else
                'Look up the exchange rate for this currency
                obj = New JsonObject
                obj.Add("Currency", sCurrency)
                obj.Add("Date", dtDate.ToString("yyyyMMdd"))
                sBody = obj.ToString
                CurrencyInfo = Get_PostJson("POST", "SBOBobService_GetCurrencyRate", sBody, "text/plain")
                If Not IsNothing(CurrencyInfo) Then
                    sRate = CurrencyInfo("data")
                End If

                If IsNumeric(sRate) Then
                    rate = CDbl(sRate)
                Else
                    If sMainCurncy = "$" Then
                        'Could happen if CIS has a dollar currency such as AUD, CAD, USD
                        Return rate '1.0
                    Else
                        s = "Exchange rate not found! Currency: " & sCurrency & " Date: " & dtDate.ToString("yyyy-MM-dd")
                        Dim ex As New Exception(s)
                        Throw ex
                    End If

                End If

            End If

            Return rate


        Catch ex As Exception
            'Return rate '1.0
            s = "Error in GetExchangeRateSL Currency: " & sCurrency & " Main: " & sMainCurncy & " " & ex.Message
            Dim ex1 As New Exception(s)
            Throw ex1
        End Try




    End Function
    Public Function ParseResponse(strParse As String) As JsonObject
        Dim jsResponse As JsonObject, iStart As Integer, strJson As String
        Try


            iStart = 0

            Try
                iStart = InStr(strParse, "{")
            Catch
            End Try

            If iStart < 1 Then
                Dim ex As New Exception("Invalid response!")
                Throw ex
            End If

            strJson = strParse.Substring(iStart - 1)

            jsResponse = CType(JsonConvert.Import(strJson), JsonObject)


        Catch ex As Exception
            Dim ex1 As New Exception("ParseResponse " & ex.Message)

            Throw ex1

        End Try

        Return jsResponse


    End Function
    Public Sub WriteOneItem(ByRef w As Jayrock.Json.JsonTextWriter, ByVal clientid As String, ByVal itemid As String, ByVal replacement As Boolean, ByVal quantity As String, description As String, Price As Double, dCost As Double, sTaxable As String, dealerprice As Double, oPriceBreaks As JsonObject, Optional msg As String = "", Optional bError As Boolean = False, Optional sErrorReason As String = "", Optional otherPrices As Dictionary(Of String, String) = Nothing)
        Dim iTaxable As Integer, s As String, oPriceBreak As JsonObject, oPriceBreaksArray As JsonArray
        Dim k1, v1 As String, kvp As KeyValuePair(Of String, String), dPrice2 As Double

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
        If IsNothing(oPriceBreaks) Then
            w.WriteNumber(Price)
            If sCompanyCustomized = "RAZ" Or bPriceAlt Then
                If Not IsNothing(otherPrices) Then
                    For Each kvp In otherPrices
                        k1 = kvp.Key
                        v1 = kvp.Value
                        w.WriteMember(k1)
                        dPrice2 = CDbl(v1)
                        w.WriteNumber(dPrice2)
                    Next

                End If
            End If
        Else
            w.WriteStartObject()
            w.WriteMember("selectedvalue")
            w.WriteNumber(oPriceBreaks("selectedvalue"))
            w.WriteMember("table")
            w.WriteStartArray()
            oPriceBreaksArray = oPriceBreaks("table")
            For Each oPriceBreak In oPriceBreaksArray
                w.WriteStartObject()
                w.WriteMember("quantity")
                w.WriteNumber(oPriceBreak("quantity"))
                w.WriteMember("value")
                w.WriteNumber(oPriceBreak("value"))
                'w.WriteMember("discount")
                'w.WriteNumber(oPriceBreak("discount"))
                w.WriteEndObject()
            Next
            w.WriteEndArray()
            w.WriteEndObject()
            's = oPriceBreaks.ToString
            'w.WriteStringArray(s)
        End If
        'w.WriteMember("Markup")
        'w.WriteNumber(markup)
        'w.WriteMember("Base Price")
        'w.WriteNumber(dbaseprice)

        If sCompanyCustomized = "RAZ" Then
            'Do nothing
        Else
            w.WriteMember("Item Cost")
            w.WriteNumber(dCost)
            w.WriteMember("DealerPrice")
            w.WriteNumber(dealerprice)
        End If

        If Not String.IsNullOrEmpty(msg) Then
            w.WriteMember("msg")
            w.WriteString(msg)
        End If

        ' w.WriteMember("Commission")
        ' w.WriteNumber(commission)
        ' w.WriteMember("Delta Cut")
        'w.WriteNumber(deltacut)
        'w.WriteMember("Delta Pct")
        'w.WriteNumber(deltapct)
        'w.WriteMember("RubberPrice")
        'w.WriteNumber(Price)
        w.WriteEndObject() ' fields
        w.WriteMember("error")
        w.WriteBoolean(bError)
        w.WriteMember("errorReason")
        w.WriteString(sErrorReason)
        w.WriteEndObject() ' item array object

    End Sub
    Public Function CheckDollarCurrency(sCurrencyIn As String)
        Dim sFilter, sCurrency, sSQL As String


        sCurrencyIn = CheckCadCode(sCurrencyIn)

        If sCurrencyIn.Trim = "" Then
            'if blank in CIS the just let B1 use the default
            Return sCurrencyIn.Trim
        End If

        If sCurrencyIn.Trim = "##" Then
            'CIS should not return "##" but does sometimes
            Return ""
        End If

        If 1 = 1 Then
            'sCurrencyIn = "AUD"
            'sCurrencyIn = "JPY"
            'sCurrencyIn = "NZD"
            'sCurrencyIn = "CAN"
        End If

        'Is this valid B1 Currency?
        sFilter = "DocumentsCode eq '" & sCurrencyIn & "'"
        sSQL = " Select ""CurrCode"" from OCRN where ""DocCurrCod"" = '" & sCurrencyIn & "'"
        sCurrency = FetchB1Currency(oCompany, sFilter, sSQL)
        If sCurrency = sCurrencyIn Then
            'This is a valid currency in both systems
            Return sCurrency
        End If

        If sCurrency = "" Then
            sCurrency = sCurrencyIn
        End If

        'If CIS currency is not blank and not found in B1 then see if it is a dollar currency and possibly use $
        Select Case sCurrency
            'Dollar Currencies or blank
            Case "AUD", "CAD", "USD", "NZD", "SGD", "TWD", "HKD" 'Dollar Currencies or blank
                If sSystemCurrency = "$" Or sLocalCurrency = "$" Then
                    Return "$"
                Else
                    'A Dollar currency but not $ in B1 so use it
                    Return sCurrency
                End If

            Case Else
                'not a dollar currency and not found in B1 - it will fail in B1 return and it will throw error on add/update of order
                If sCurrency.Trim = "" Then

                Else
                    Return sCurrency
                End If
        End Select

        'Should never get here
        Dim ex As New Exception("CheckDollarCurrency: Currency not found! " & sCurrency)
        Throw ex


    End Function
    Public Function GetB1CurrencyFromLocale(sCurrencyLocale As String, oCompany As SAPbobsCOM.Company) As String
        Dim sCurrency, sCurrName As String, sfilter As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset




        If diCurrency.ContainsValue(sCurrencyLocale) Then
            For Each pair As KeyValuePair(Of String, String) In diCurrency

                If pair.Value = sCurrencyLocale Then
                    sCurrency = pair.Key
                    GoTo Curr_return
                End If
            Next

        End If

        sCurrency = "$"

        Select Case sCurrencyLocale

            Case "en-IE"
                sCurrency = "EUR"
            Case "en-AU"
                sCurrency = "AUD"
            Case "en-CA"
                sCurrency = "CAD"
            Case "en-GB"
                sCurrency = "GBP"
            Case "en-US"
                sCurrency = "USD"
            Case "en-ZA"
                sCurrency = "ZAR"
            Case "en-NZ"
                sCurrency = "NZD"
            Case "zh-SG"
                sCurrency = "SGD"
            Case "zh-TW"
                sCurrency = "TWD"
            Case "zh-HK"
                sCurrency = "TWD"
            Case Else
                sCurrency = "HKD"
        End Select

        If sCurrency = "EUR" Then
            sSQL = " Select ""CurrCode"" from OCRN where ""CurrName"" = 'EURO'"
            'rs.DoQuery(sSQL)
            'If rs.RecordCount > 0 Then
            '    sCurrency = rs.Fields.Item(0).Value
            'End If
            sfilter = "Name eq 'EURO'"
            sCurrency = FetchB1Currency(oCompany, sfilter, sSQL)
        Else
            Select Case sCurrency
                Case "USD"
                    sCurrName = "US"
                Case "AUD"
                    sCurrName = "AU"
                Case "NZD"
                    sCurrName = "Ne"
                Case "CAD"
                    sCurrName = "Ca"
                Case Else
                    sCurrName = ""
            End Select

            If sCurrName = "" Then
                'Do Nothing
            Else
                sSQL = " Select ""CurrCode"" from OCRN where Substring(""CurrName"", 1, 2) = '" & sCurrName & "'"
                sfilter = "startswith(Name,'" & sCurrName.Trim & "')"
                sCurrency = FetchB1Currency(oCompany, sfilter, sSQL)
            End If


        End If


Curr_return:

        'If a $ currency is system then correct here.
        sCurrency = CheckDollarCurrency(sCurrency)


        If sCurrency = "USD" And (sCompanyCustomized = "BOGEN" Or sCompanyCustomized = "ONRITE") Then


            sCurrency = "$"


        End If


        Return sCurrency.Trim


    End Function
    Public Function FetchB1Currency(oCompany As SAPbobsCOM.Company, sFilter As String, sSQL As String) As String
        Dim sCurrency As String = ""
        Dim rs As SAPbobsCOM.Recordset, jsObj, jsItem As JsonObject, jsArr As JsonArray, sCommand As String

        Try

            sCurrency = ""
            If bServiceLayer = True Then
                'sCurrency = GetCurrencyCode(sFilter, sCurrName)

                sCommand = "Currencies?$filter=" & sFilter
                jsObj = Get_PostJson("GET", sCommand)
                jsArr = jsObj("value")
                Try
                    jsItem = jsArr(0)
                    sCurrency = jsItem("Code")
                Catch ex As Exception
                    sCurrency = ""
                End Try



            Else


                'sSQL = " Select ""CurrCode"" from OCRN where ""CurrName"" = '" & CurrName & "'"


                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
                rs.DoQuery(sSQL)
                If rs.RecordCount > 0 Then
                    sCurrency = rs.Fields.Item(0).Value
                End If


            End If




            Return sCurrency

        Catch ex As Exception
            Dim ex1 As New Exception("FetchB1Currency " & sFilter & " " & ex.Message)
            Throw ex1

        End Try

    End Function
    Private Function GetTaxable(ByVal sTaxable As String) As String
        If sTaxable = "Y" Or sTaxable = "1" Or sTaxable = SAPbobsCOM.BoYesNoEnum.tYES.ToString Then
            Return "1"
        Else
            Return "0"
        End If

    End Function
    Public Function ExtractParameters(ByRef data As JsonObject, skey As String) As JsonObject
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
    Public Shared Function Encrypt(ByVal sKey As String, ByVal pstrText As String) As String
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

    Public Shared Function EncryptAES(strData As String, sKey As String, sAuth As String) As String
        Dim bKey As Byte() = Encryption.AESThenHMAC.HexStringToBytes(sKey), jsonResult As String
        Dim bAuth As Byte() = Encryption.AESThenHMAC.HexStringToBytes(sAuth)

        jsonResult = Encryption.AESThenHMAC.SimpleEncrypt(strData, bKey, bAuth)
        HttpUtility.UrlEncode(jsonResult)

        Return jsonResult
    End Function
    Public Shared Function DecryptData(ByRef data As String, oCISDLL2 As clsCISDLL2, Optional source As String = "") As JsonObject
        Dim sParametersJson As String = String.Empty, sParametersDecoded As String = String.Empty, s As String
        Dim sDataDecoded As String, objItems As JsonArray, objData, objHeader, objParameters As JsonObject
        Dim sKey As String, btKey, btAuth As Byte(), ReturnJSON As JsonObject, sDataDecypted As String
        Try

            sKey = oCISDLL2.ExtKey
            If String.IsNullOrEmpty(sKey) And oCISDLL2.CISAPIEncr = clsCISDLL2.CISAPIEncrType.NONE Then
                oCISDLL2.CISAPIEncr = clsCISDLL2.CISAPIEncrType.DES
            End If

            If UCase(source) = "DEBUG" Then

                Try
                    ReturnJSON = JsonConvert.Import(data)

                Catch ex As Exception
                    ReturnJSON = CType(JsonConvert.Import(data), JsonObject)
                End Try

                sDataDecoded = HttpUtility.UrlDecode(data)
                If String.IsNullOrEmpty(sDataDecoded) Then
                    sDataDecoded = "{}"
                End If
                'Dim o As Object = sDataDecoded
                'ReturnJSON = CType(o, JsonObject)
                Try
                    ReturnJSON = Jayrock.Json.Conversion.JsonConvert.Import(sDataDecoded)
                Catch ex As Exception
                    ReturnJSON = Jayrock.Json.Conversion.JsonConvert.Import(data)
                End Try



                'ReturnJSON = Jayrock.Json.Conversion.JsonConvert.Import(sDataDecoded)
                'ReturnJSON = CType(sDataDecoded, JsonObject) 'JsonConvert.Import(sDataDecoded)


            ElseIf UCase(source) = "DECRYPTEXTERNAL" Then
            ElseIf UCase(source) = "DECRYPTAPI" Then
            ElseIf oCISDLL2.CISAPIEncr = clsCISDLL2.CISAPIEncrType.DES Then

                If (Not String.IsNullOrEmpty(sKey)) Then
                    objData = CType(JsonConvert.Import(data), JsonObject)
                    sParametersJson = objData("parameters")
                    sParametersJson = oCISDLL2.Decrypt(sKey, sParametersJson)
                    ReturnJSON = objData
                    ReturnJSON.Remove("parameters")
                    'ReturnJSON.Remove("items")
                Else
                    ReturnJSON = New JsonObject
                    sParametersJson = JsonConvert.ExportToString(data("parameters"))
                    If sParametersJson.Substring(0, 1) = "[" Or sParametersJson.Substring(0, 1) = "'" Then
                        sParametersJson = sParametersJson.Substring(2, sParametersJson.Length - 4)
                    End If
                    If sParametersJson.Substring(0, 3) = "%22" Then
                        sParametersJson = sParametersJson.Substring(3, sParametersJson.Length - 6)
                    End If

                End If
                'objItems = objData("items")
                sParametersDecoded = HttpUtility.UrlDecode(sParametersJson)
                objParameters = CType(JsonConvert.Import(sParametersDecoded), JsonObject)

                ReturnJSON.Add("parameters", objParameters)
                'If Not IsNothing(objItems) Then
                '    Try
                '        ReturnJSON.Add("items", objItems)
                '    Catch ex As Exception
                '        Throw ex
                '    End Try
                'End If
                'Return CType(JsonConvert.Import(sParametersDecoded), JsonObject)

            ElseIf oCISDLL2.CISAPIEncr = clsCISDLL2.CISAPIEncrType.AES Then
                btKey = Encryption.AESThenHMAC.HexStringToBytes(oCISDLL2.ExtKeyCrypt)
                btAuth = Encryption.AESThenHMAC.HexStringToBytes(oCISDLL2.ExtKeyAuth)
                sDataDecoded = HttpUtility.UrlDecode(data)
                sDataDecypted = Encryption.AESThenHMAC.SimpleDecrypt(sDataDecoded, btKey, btAuth)
                ReturnJSON = CType(JsonConvert.Import(sDataDecypted), JsonObject)



            Else  'CISAPIEncr = clsCISDLL2.CISAPIEncrType.NONE

                sDataDecoded = HttpUtility.UrlDecode(data)
                ReturnJSON = CType(JsonConvert.Import(sDataDecoded), JsonObject)

            End If

            Return ReturnJSON


            'Return CType(JsonConvert.Import(sParametersDecoded), JsonObject)
        Catch ex As Exception
            s = ex.Message
            Dim ex1 As New Exception("Error in DecryptData: " & s & " Check Encryption Keys")
            Throw ex1
            Return Nothing
        End Try
    End Function
    Public Function GetShipToInfo(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal jsonobj As JsonObject) As String
        '{"parameters":"%7b%22quoteid%22%3a100001%2c%22customerid%22%3a46%2c%22customernumber%22%3a%221003747%22%2c%22date%22%3a%222013-10-17%22%2c%22customdata%22%3a%22raz_sandbox2%2c26%22%7d", "customerid":270,"customernumber":"C00292","shiptoid":100,"shiptoname":"Harrington Surgical"}

        ' data = {"parameters":{}, "customerid":10008,"shiptoid":100,"shiptoname":"Default"}
        Dim dTaxRate As Double
        Dim shipToId As Integer
        Dim shipToName As String
        Dim customernumber As String
        Dim objparameters, objItem As JsonObject
        Dim dtstart, dtend, dtdiff As Date
        dtstart = Now

        Try

            'objparameters = obj("parameters")

            Try

                shipToId = jsonobj("shiptoid").ToInt32

                shipToName = jsonobj("shiptoname")

                customernumber = jsonobj("customernumber")
            Catch ex As Exception
                Dim ex1 As New Exception("Error in JSON parameters.")
            End Try

            dTaxRate = GetShipToTaxRateSL(customernumber, shipToName)

            w.WriteStartObject()

            w.WriteMember("success")

            w.WriteBoolean(True)

            w.WriteMember("resultcode")
            w.WriteNumber(0)

            w.WriteMember("results")

            w.WriteStartObject()

            w.WriteMember("taxrate")

            w.WriteNumber(dTaxRate)

            w.WriteEndObject()

            dtend = Now
            Dim dDiff As Double, lDiff As Long
            lDiff = dtend.Ticks - dtstart.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            w.WriteMember("@!@!_sl_secs")
            w.WriteNumber(dDiff) ' 
            lDiff = dtend.Ticks - dtCallStart.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            w.WriteMember("@!@!_tot_secs")
            w.WriteNumber(dDiff) ' 
            w.WriteEndObject() ' results

            Return w.ToString

        Catch ex As Exception

            Dim ex1 As New Exception("GetShipToInfo: " & ex.Message)
            Throw ex1

        End Try

    End Function

    Public Function GetShipToTaxRateSL(CardCode As String, Address As String) As Double
        Dim listCodes As ArrayList = New ArrayList(), sVatGrp As String
        Dim ShipCode, sFilter, s, taxcode As String, response As Object, taxrate As Double = 0
        'Dim bp As BusinessPartner, BPAddress As BPAddress
        Dim jsBPs, jsBP, jsObj, jsAddr, jsVat, jsVatLine, jsRate As JsonObject, jsBPAddresses, jsVatLines As JsonArray, sCommand As String, jsBPArray, jsVatArray As JsonArray
        Dim sRate As String


        If Not String.IsNullOrEmpty(SetCookieStr) Then

            Try
                sCommand = "BusinessPartners('" & CardCode & "')"
                jsBP = Get_PostJson("GET", sCommand)


                If IsNothing(jsBP) Then
                    Dim ex As New Exception("BP not found: " & CardCode)
                    Throw ex
                End If


                sCommand = "VatGroups()?$top=1"
                jsVat = Get_PostJson("GET", sCommand)
                jsVatArray = jsVat("value")


                If IsNothing(jsVat) Or jsVatArray.Count = 0 Then
                    'not vat

                    jsBPAddresses = jsBP("BPAddresses")

                    taxcode = String.Empty
                    For Each jsAddr In jsBPAddresses
                        If jsAddr("AddressType") = "bo_ShipTo" Then
                            If jsAddr("AddressName") = Address Then
                                taxcode = jsAddr("TaxCode")
                                If IsNothing(taxcode) Then
                                    taxcode = ""
                                End If
                                If taxcode.Trim <> "" Then
                                    Exit For
                                End If
                            End If
                        End If
                    Next

                    If taxcode = String.Empty Then
                        taxrate = 0
                        Return taxrate
                    End If

                    taxrate = 0
                    sCommand = "SalesTaxCodes('" & taxcode & "')"
                    jsObj = Get_PostJson("GET", sCommand)
                    Try
                        sRate = jsObj("Rate").ToString
                        taxrate = CDbl(sRate)
                    Catch ex As Exception
                        taxrate = 0
                    End Try
                Else
                    'get vat rate
                    sVatGrp = jsBP("VatGroup")
                    If sVatGrp.Trim = "" Then
                        taxrate = 0
                    Else
                        sCommand = "VatGroups('" & sVatGrp.Trim & "')"
                        jsVat = Get_PostJson("GET", sCommand)
                        jsVatLines = jsVat("VatGroups_Lines")
                        taxrate = 0

                        For Each jsVatLine In jsVatLines
                            'This will get the last rate in the table
                            'could refine by adding effective date check
                            taxrate = jsVatLine("Rate")
                        Next

                    End If


                End If


                taxrate = taxrate / 100

                Return taxrate


                'Dim strRequstCmd As String = strCurrentServerURL & "sml.svc/CIS_SHIPTO" & sFilter
                'Dim cmdQuery As Uri = New Uri(strRequstCmd)

                'Dim strCommandType As String = "GET"
                ''Dim queryOptions As UriOperationParameter() '= Nothing

                ''response = currentServiceContainer.Execute(Of CIS_SHIPTO)(cmdQuery, strCommandType, True)
                'currentServiceContainer.Execute(Of CIS_SHIPTO)(cmdQuery, strCommandType, False)

                ''taxrate = response.Rate
                ''strCurrentSessionGUID = String.Empty

            Catch ex As Exception


                'Return taxrate

                s = "GetShipToTaxRate - Execute: " & ex.Message
                Dim ex1 As New Exception(s)
                Throw ex1
            End Try

        Else

            s = "GetShipToTaxRate: No B1 Session!"
            Dim ex1 As New Exception(s)
            Throw ex1

        End If


        Return taxrate
    End Function
    Public Function Get_PostJson(sMethod As String, strCommandType As String, Optional body As String = Nothing, Optional ContentType As String = "", Optional iMaxRecs As Integer = 0, Optional bPf As Boolean = False, Optional attachmentBytes As Byte() = Nothing) As Jayrock.Json.JsonObject
        Dim listAdmininfo As ArrayList = New ArrayList(), s, strError As String
        'Dim interRsltAdmininfo As DataServiceQuery(Of AdminInfo)
        Dim responseStream As Stream, streamRdr As StreamReader
        Dim headers As System.Collections.Specialized.NameValueCollection
        Dim data_in, rqUrl As String, oJsonReturn As Jayrock.Json.JsonObject, oJsonArray As Jayrock.Json.JsonArray
        Dim request As HttpWebRequest
        Dim httpResponse As HttpWebResponse
        Dim webResponse As WebResponse, lenBody As Integer
        Dim dfltContenType As String = "application/json;odata=minimalmetadata;charset=utf8"
        Dim thisSession, thisCompany, sSize, sPrefer As String, bodyBytes() As Byte
        Dim encoding As UTF8Encoding = New UTF8Encoding()
        strError = "??"

        lenBody = 0
        If Not IsNothing(body) Then
            bodyBytes = encoding.GetBytes(body)
            lenBody = bodyBytes.Length
        End If

        If bPf Then
            rqUrl = strPFServiceURL
        Else
            rqUrl = strCurrentServiceURL
        End If

        Try

            If Not String.IsNullOrEmpty(SetCookieStr) Then

                Try
                    Dim strRequstCmd As String = rqUrl & strCommandType
                    Dim cmdQuery As Uri = New Uri(strRequstCmd)

                    request = DirectCast(WebRequest.Create(cmdQuery), HttpWebRequest)
                    request.Method = sMethod
                    If CISAuthKey.Trim <> "" Then
                        request.Headers.Add("Authkey", CISAuthKey)
                    End If
                    request.Headers.Add("Cookie", SetCookieStr)
                    request.Headers.Add("B1S-CaseInsensitive", "true")
                    If ContentType.Trim = String.Empty Then
                        request.ContentType = dfltContenType
                    Else
                        request.ContentType = ContentType
                    End If
                    'request.ContentLength = lenBody
                    'request.Accept = "application/json;odata=minimalmetadata"
                    request.Accept = "*.*"
                    request.KeepAlive = True
                    request.ServicePoint.Expect100Continue = False
                    request.AllowAutoRedirect = True

                    If bPf And (CTSession <> "") Then
                        request.Headers.Add("Cookie", CTSession)
                    End If

                    request.Timeout = 10000000
                    If iMaxRecs <> 0 Then
                        sSize = "odata.maxpagesize=" & iMaxRecs.ToString
                        sPrefer = CreateHeaderItem("Prefer", sSize)
                        sPrefer = "Prefer:" & sSize
                        request.Headers.Add(sPrefer)
                    End If

                    'Add the body content

                    If IsNothing(attachmentBytes) = False And bCISGetForSL Then

                        Dim base64 As String = Convert.ToBase64String(attachmentBytes)
                        Dim strDecoded = System.Text.Encoding.Default.GetString(attachmentBytes)

                        request.Headers.Add(HttpRequestHeader.CacheControl, "no-cache")


                        Dim newStream As System.IO.Stream 'Using abstract class? 

                        newStream = request.GetRequestStream()
                        newStream.Write(attachmentBytes, 0, attachmentBytes.Length)
                        newStream.Close()


                    ElseIf Not IsNothing(body) Then
                        Dim requestWriter As New StreamWriter(request.GetRequestStream())
                        requestWriter.Write(body)
                        requestWriter.Close()
                    End If


                    webResponse = request.GetResponse()


                    httpResponse = DirectCast(webResponse, HttpWebResponse)

                    If bPf And (CTSession = "") Then
                        Dim sName, sValue As String, k As Integer
                        Dim arSemi(), arEq() As String
                        headers = httpResponse.Headers
                        For k = 0 To headers.Count - 1

                            sName = headers.GetKey(k)
                            If sName = "Set-Cookie" Then
                                sValue = headers.Get(k)
                                arSemi = sValue.Split(";")
                                CTSession = arSemi(0)
                                arEq = arSemi(0).Split("=")
                            End If
                        Next
                    End If


                    responseStream = httpResponse.GetResponseStream()

                    streamRdr = New StreamReader(responseStream)
                    data_in = streamRdr.ReadToEnd

                    streamRdr.Close()
                    httpResponse.Close()

                    'CT_PF_
                    If dfltContenType = request.ContentType Or request.ContentType = "application/json" Then
                        If data_in.Trim <> "" Then
                            Try
                                If strCommandType = "$metadata" Then
                                    oJsonReturn = New JsonObject
                                    oJsonReturn.Add("xml", data_in)
                                ElseIf data_in.StartsWith("[") Then
                                    oJsonArray = Jayrock.Json.Conversion.JsonConvert.Import(data_in)
                                    oJsonArray = CType(oJsonArray, Jayrock.Json.JsonArray)
                                    oJsonReturn = New JsonObject
                                    oJsonReturn.Add("value", oJsonArray)
                                ElseIf IsNumeric(data_in) Then
                                    oJsonReturn = New JsonObject
                                    oJsonReturn.Add("count", data_in)
                                Else
                                    oJsonReturn = Jayrock.Json.Conversion.JsonConvert.Import(data_in)
                                    oJsonReturn = CType(oJsonReturn, Jayrock.Json.JsonObject)
                                End If


                            Catch ex As Exception

                                Dim ex1 As New Exception(" Get_PostJson - Invalid JSON Data " & sMethod & " " & strCommandType)
                                Throw ex1
                            End Try
                        End If
                    Else 'multipart/mixed;boundary=batch_36522ad7-fc75-4b56-8c71-56071383e77c
                        'Parse out batch response here
                        oJsonReturn = New JsonObject
                        oJsonReturn.Add("data", data_in)

                    End If

                Catch ex As Exception
                    Try
                        Try


                            Dim exWeb As System.Net.WebException = DirectCast(ex, System.Net.WebException)
                            Try
                                streamRdr = New StreamReader(exWeb.Response.GetResponseStream)
                                strError = streamRdr.ReadToEnd
                                If strError.Trim = "" Then
                                    strError = ex.Message
                                End If
                            Catch ex3 As Exception
                                Throw ex
                            End Try

                        Catch ex4 As Exception
                            Throw ex4
                        End Try

                        If bOrdrDraft Then
                            If sMethod = "POST" And strError.Contains("-2028") Then
                                'This is probably a bug error that B1 returns 
                                'The draft gets saved but Service Layer returns a -2028 anyway
                                Return oJsonReturn
                            End If
                        End If
                        If sMethod = "GET" And strError.Contains("-2028") Then
                            'Item was not found so return nothing
                            Return Nothing
                        End If

                        streamRdr.Close()
                        Dim ex2 As New Exception("http error:  " & strError)
                        Throw ex2

                    Catch ex3 As Exception
                        Throw ex3 '
                    End Try


                    s = "Execute: " & ex.Message & " " & strError
                    Dim ex1 As New Exception(s)
                    Throw ex1
                End Try

            Else

                s = "No B1 Session!"
                Dim ex1 As New Exception(s)
                Throw ex1

            End If

            Return oJsonReturn


        Catch ex As Exception

            If IsNothing(strError) Then
                strError = ""
            End If

            If strError = "" Then
                strError = ex.Message
            End If

            s = "Get_PostJson: " & strError & " Method:" & sMethod & " Command: " & Left(strCommandType, 300)
            If bPf Then
                s &= " ProcessForce=" & bPf.ToString
            End If
            Try
                If strError.Trim = "" Then
                    s &= " Inner Exception: " & ex.InnerException.Message
                End If
            Catch
            End Try
            Dim ex1 As New Exception(s)
            Throw ex1
        End Try


    End Function
    Function DecompressByteStream(ByVal toDecompress As Byte()) As Byte()
        ' Get the stream of the source file.
        Try


            Using inputStream As MemoryStream = New MemoryStream(toDecompress)

                ' Create the decompressed stream.
                Using outputStream As MemoryStream = New MemoryStream()
                    Using decompressionStream As DeflateStream =
                    New DeflateStream(inputStream, CompressionMode.Decompress)

                        ' Copy the decompression stream
                        ' into the output file.
                        decompressionStream.CopyTo(outputStream)

                    End Using

                    DecompressByteStream = outputStream.ToArray

                End Using
            End Using

        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Public Function FileToByteArray(ByVal fileName As String) As Byte()
        Try

            Dim fileContent As Byte() = Nothing
            Dim fs As System.IO.FileStream = New System.IO.FileStream(fileName, System.IO.FileMode.Open, System.IO.FileAccess.Read)
            Dim binaryReader As System.IO.BinaryReader = New System.IO.BinaryReader(fs)
            Dim byteLength As Long = New System.IO.FileInfo(fileName).Length
            fileContent = binaryReader.ReadBytes(CType(byteLength, Int32))
            fs.Close()
            fs.Dispose()
            binaryReader.Close()
            Return fileContent

        Catch ex As Exception
            Throw ex
        End Try
    End Function
    Private Function CreateHeaderItem(ByVal strName As String, ByVal strValue As String) As String
        Dim strFormat As String = "{0} : {1}" & vbLf
        Return String.Format(strFormat, strName, strValue)
    End Function
    Public Sub InitConstants()
        Dim sCode, sYN, sValue, sSQL As String
        Dim oCompany_Service As SAPbobsCOM.CompanyService
        Dim rs As SAPbobsCOM.Recordset
        Dim oCompanyService As SAPbobsCOM.CompanyService
        Dim oPathAdmin As SAPbobsCOM.PathAdmin

        CADCode = ""

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sSQL = "Select ""Code"", ""U_Value"", ""U_OnOff"" from ""@JC1_CONFIG"""
        rs.DoQuery(sSQL)
        Do While Not rs.EoF

            sCode = rs.Fields.Item(0).Value
            sValue = rs.Fields.Item(1).Value
            sYN = rs.Fields.Item(2).Value

            SetConfigValue(sCode, sValue, sYN)

            rs.MoveNext()
        Loop


        SetBatchManagement(sMngSerBt)


        CreateAlState()
        CreateDiCurrency()


        oCompanyService = oCompany.GetCompanyService
        oPathAdmin = oCompanyService.GetPathAdmin()
        sAttachmentPath = oPathAdmin.AttachmentsFolderPath
        Dim oAdmininfo As SAPbobsCOM.AdminInfo
        oAdmininfo = oCompanyService.GetAdminInfo()
        bBranchHandling = SetTrueFalse(oAdmininfo.EnableBranches)
        sSystemCurrency = oAdmininfo.SystemCurrency
        sLocalCurrency = oAdmininfo.LocalCurrency


        'is this a VAT Tax localization?
        sSQL = "SELECT COUNT(*) FROM OVTG"
        rs.DoQuery(sSQL)
        If rs.Fields.Item(0).Value > 0 Then
            bVAT = True
        Else
            bVAT = False
        End If


    End Sub
    Public Function HandleOneCall(ByVal operation As String, ByVal data_in As String, ByVal source As String) As String
        Dim w As New Jayrock.Json.JsonTextWriter, s As String, bOK As Boolean, sXML, sSkipCompany As String
        Dim obj As JsonObject = Nothing, objparameters As JsonObject = Nothing, xr As XmlReader, data As String
        Dim ExternalWebServiceKey As String, bConnected As Boolean
        Dim company, sapdbname, customdata, ar() As String
        Dim sMSG

        Try

            dtCallStart = Now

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



                If oCompany Is Nothing Then

                    Trace.WriteLine("Starting to Connect to B1 " & Now.ToString("yyyyMMdd-hh:mm:ss"))

                    Try
                        oCompany = New SAPbobsCOM.Company
                    Catch ex As Exception
                        Trace.WriteLine(ex.Message & Now.ToString("yyyyMMdd-hh:mm:ss") & " Company Not Instantiated")
                        Throw ex
                    End Try

                    Trace.WriteLine("Company instantiated " & Now.ToString("yyyyMMdd:hh-mm:ss"))


                    bOK = ConnectToB1(oCompany)

                    If bOK = True Then

                        InitConstantsSL()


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
                    End If
                End If



            Else

                'Service Layer

                EmitErrorBlock(w, "Service Layer not supported!")
                Return w.ToString


                'If operation = OP_B1Test Then
                '    PerformOne(source, w, obj, operation)
                '    Return w.ToString
                'End If

                ''1. Check for company mismatch
                ''ExternalWebServiceKey = System.Configuration.ConfigurationManager.AppSettings("ExternalWebServiceKey")
                'objparameters = ExtractParameters(obj, sExtKey)
                'Try
                '    company = objparameters("company").ToString
                'Catch ex As Exception
                '    Try
                '        customdata = objparameters("customdata").ToString
                '        ar = customdata.Split(",")
                '        company = ar(0)

                '    Catch ex1 As Exception
                '        Dim ex2 As New Exception("Company must be set up in Data Field in CIS System Options.")
                '        Throw ex2
                '    End Try
                'End Try

                'If company.Trim = "" Then
                '    Dim ex As New Exception("CIS - Invalid company parameter - blank!")
                '    Throw ex
                'End If
                'sapdbname = System.Configuration.ConfigurationManager.AppSettings("SAPDBName").Trim

                'If UCase(sapdbname.Trim) <> UCase(company.Trim) Then
                '    Dim ex As New Exception("CIS - Company Mismatch! " & sapdbname & " <> " & company)
                '    Throw ex
                'End If

                ''2. Check that Service Layer is connected



                ''bConnected = currentOdataService.TestConnection()


                'If bConnected = False Then
                '    '3. Try to connect if not.
                '    Try
                '        If LoginLogoutAction(True, sMSG) = False Then
                '            Dim ex As New Exception(sMSG)
                '            Throw ex
                '        End If
                '    Catch ex As Exception
                '        Dim ex1 As New Exception("Service Layer Connection Failed! " & sMSG)
                '        Throw ex1
                '    End Try


                'End If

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
            'Case OP_GETITEMINFO
            '    GetItemInfo(source, w, obj)
            '    'Case OP_SPECIALPRICING
            '    '    SpecialPricing(source, w, obj)

            'Case OP_SHIPTOINFO
            '    GetShipToInfo(source, w, obj)
            'Case OP_VALIDATEADDRESS
            '    ValidateAddress(source, w, obj)
            'Case OP_ELEMENTSTATUS
            '    'GetElementStatus(source, w, obj)
            'Case OP_GETMARKETINFO
            '    GetMarketInfo(source, w, obj)
            'Case OP_GETCUSTOMERINFO
            '    bOK = CheckState("ca")
            '    GetCustomerInfo(source, w, obj)
            Case OP_PLACEORDER
                Trace.WriteLine(OP_PLACEORDER)
                PlaceOrder(source, w, obj, False, False, Operation)
                Trace.Flush()
            Case OP_SUBMITQUOTE
                Trace.WriteLine(OP_SUBMITQUOTE)
                PlaceOrder(source, w, obj, False, True, Operation)
                Trace.Flush()
            Case OP_UPDATEORDER
                Trace.WriteLine(OP_UPDATEORDER)
                PlaceOrder(source, w, obj, True, False, Operation)
                Trace.Flush()
            Case OP_UPDATESUBMITTED
                Trace.WriteLine(OP_UPDATESUBMITTED)
                PlaceOrder(source, w, obj, True, True, Operation)
                Trace.Flush()
            Case OP_B1Test

                Trace.WriteLine(OP_B1Test)
                TESTDIAPI(w)
                Trace.Flush()


                'Case "PLACEORDERTEST"
                '    Dim sr As New StreamReader("OrderInfo2.xml")
                '    sXML = sr.ReadToEnd
                '    PlaceOrder(source, w, obj, sXML)
                'Case OP_UPDATEORDER
                '    UpdateOrder(source, w, obj)

                'Case OP_UPDATECUSTOMER
                '    Trace.WriteLine(OP_UPDATECUSTOMER)
                '    UpdateCustomer(source, w, obj)

                'Case "UPDATEORDERTEST"
                '    Dim sr As New StreamReader("OrderInfo2.xml")
                '    sXML = sr.ReadToEnd
                '    UpdateOrder(source, w, obj, sXML)
                'Case OP_COMPLETEORDER
                '    'CompleteOrder(source, w, obj)
                'Case "COMPLETEORDERTEST"
                '    Dim sr As New StreamReader("OrderInfo2.xml")
                '    sXML = sr.ReadToEnd
                '    'CompleteOrder(source, w, obj, sXML)
                'Case "TEST"
                '    Trace.WriteLine("TEST")
                '    Test(Operation, w, obj, source)

                'Case "TESTCISAPI"
                '    Trace.WriteLine("TESTCISAPI")
                '    TEST_CIS_API(Operation, w, obj, source)

            Case Else
                Dim ex As New Exception("Invalid Operation")
                Throw ex
        End Select
    End Sub
    Public Sub InitConstantsSL()
        'Retrieve the B1 Configurator Setup table.
        Dim listConfigItems, listBatchItems As ArrayList, Code As String, sYN, s, sValue As String, o As Object
        Dim CustomerInfo As Jayrock.Json.JsonObject
        Dim PathAdmin As Jayrock.Json.JsonObject
        Dim Config, ConfigItem As JsonObject, ConfigItems As JsonArray
        Dim msg As String = "t0"

        Try

            sGenericItemGroup = ""
            sDfltBrch = ""
            CADCode = ""

            'CustomerInfo = Get_PostJson("GET", "BusinessPartners('C0001')", Nothing, "", 0, False)

            Admininfo = Get_PostJson("POST", "CompanyService_GetAdminInfo", Nothing, "", 0, False)
            msg = "t1"
            sGenericItemGroup = ""
            sDfltBrch = ""

            sYN = Admininfo("EnableBranches")
            bBranchHandling = SetTrueFalse(sYN)
            sDfltBrch = Admininfo("DefaultBranch")
            If sDfltBrch Is Nothing Then
                sDfltBrch = ""
            End If
            If Not IsNothing(Admininfo("SystemCurrency")) Then
                sSystemCurrency = Admininfo("SystemCurrency")
            End If
            If Not IsNothing(Admininfo("LocalCurrency")) Then
                sSystemCurrency = Admininfo("LocalCurrency")
            End If

            msg = "t2"
            PathAdmin = Get_PostJson("POST", "CompanyService_GetPathAdmin")
            msg = "t3"
            sAttachmentPath = PathAdmin("AttachmentsFolderPath")

            'Config = Get_PostJson("GET", "U_JC1_CONFIG()", Nothing, "")
            Config = Get_PostJson("GET", "U_JC1_CONFIG()", Nothing, "", 1000)
            msg = "t4"
            ConfigItems = Config("value")
            For Each ConfigItem In ConfigItems
                SetConfigValue(ConfigItem("Code"), ConfigItem("U_Value"), ConfigItem("U_OnOff"))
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
            msg = "t5"

            SetBatchManagement(sMngSerBt)
            Try
                CreateAlState()
            Catch ex As Exception

            End Try
            msg = "t6"

            CreateDiCurrency()



        Catch ex As Exception

            Dim ex1 As New Exception("Error in InitContstantsSL: " & msg & ": " & ex.Message & " " & ex.StackTrace)

            Throw ex1

        End Try



    End Sub
    Public Sub CreateDiCurrency()
        Dim currList, oneCurrency As Jayrock.Json.JsonObject, arCurrList As Jayrock.Json.JsonArray
        Dim sSQL, sCode, sDocCode, sCIS As String, rs As SAPbobsCOM.Recordset, ar(1) As String

        Try
            diCurrency = New Dictionary(Of String, String)
            diCurrency.Add("ARS", "es-AR")
            diCurrency.Add("AUD", "en-AU")
            diCurrency.Add("BRL", "pt-BR")
            diCurrency.Add("CAD", "en-CA")
            diCurrency.Add("CHF", "de-CH")
            diCurrency.Add("CNY", "zh")
            diCurrency.Add("CZK", "cs")
            diCurrency.Add("DKK", "da")
            diCurrency.Add("EUR", "en-IE")
            diCurrency.Add("GBP", "en-GB")
            diCurrency.Add("HKD", "zh-HK")
            diCurrency.Add("JPY", "ja")
            diCurrency.Add("KRW", "ko")
            diCurrency.Add("MXN", "es-MX")
            diCurrency.Add("MYR", "en-MY")
            diCurrency.Add("NOK", "nn-NO")
            diCurrency.Add("NZD", "en-NZ")
            diCurrency.Add("PEN", "es-PE")
            diCurrency.Add("PLN", "pl")
            diCurrency.Add("RON", "ro")
            diCurrency.Add("RUB", "ru")
            diCurrency.Add("SEK", "sv")
            diCurrency.Add("SGD", "zh-SG")
            diCurrency.Add("THB", "th")
            diCurrency.Add("TWD", "zh-TW")
            diCurrency.Add("UAH", "uk")
            diCurrency.Add("USD", "en-US")
            diCurrency.Add("VND", "vi")
            diCurrency.Add("ZAR", "en-ZA")

        Catch ex As Exception
            Dim ex1 As New Exception("CreateDiCurrency " & ex.Message)
            Throw ex1
        End Try

    End Sub
    Private Sub CreateAlState()
        Dim stateList, oneState As Jayrock.Json.JsonObject, arStateList As Jayrock.Json.JsonArray
        Dim sSQL As String, rs As SAPbobsCOM.Recordset

        Try
            alState = New ArrayList

            If bServiceLayer = True Then
                Try
                    stateList = Get_PostJson("POST", "StatesService_GetStateList")
                    arStateList = stateList("StatesParams")
                    If arStateList Is Nothing Then
                        arStateList = stateList("value")
                    End If

                    For Each oneState In arStateList
                        alState.Add(oneState("Code"))
                    Next
                Catch ex As Exception

                End Try

            Else

                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
                sSQL = "Select ""Code"" from ocst"
                rs.DoQuery(sSQL)
                Do While Not rs.EoF
                    alState.Add(rs.Fields.Item(0).Value)
                    rs.MoveNext()
                Loop
            End If




        Catch ex As Exception
            'Throw ex
        End Try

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
    Private Sub SetConfigValue(sCode As String, sValue As String, sYN As String)
        Try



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
                    bCompanyCustomized = SetTrueFalse(sYN)
                Case "CustomDet"
                    'sCustomDet = sValue.ToString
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
                    SetQASeparator()
                    bIncludeQuestion = SetTrueFalse(sYN)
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
                    sBOMSmtPt = sValue
                Case "BOMForceNew"
                    bBOMForceNew = SetTrueFalse(sYN)
                Case "BOMForceSL"
                    bBOMForceSL = SetTrueFalse(sYN)
                Case "VndSmtPt"
                    bVndSmtPt = SetTrueFalse(sYN)
                    'obsolete so always false
                    bVndSmtPt = False
                Case "VndMkBuy"
                    bVndMkBuy = SetTrueFalse(sYN)
                    'bCISGetForSL
                Case "CISGetForSL"
                    bCISGetForSL = SetTrueFalse(sYN)
                Case "ValidateCfg"
                    bValidateCfg = SetTrueFalse(sYN)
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
                Case "CustCISItm"
                    sCustCISItm = sValue
                    bCustCISItm = SetTrueFalse(sYN)
                Case "SlsRepCk"
                    bSlsRepCk = SetTrueFalse(sYN)
                Case "mPlaceOr"
                    bPLACEORDER = SetTrueFalse(sYN)
                Case "mSUBQuot"
                    bSUBMITQUOTE = SetTrueFalse(sYN)
                Case "mUpdQuot"
                    bUPDATESUBMITTED = SetTrueFalse(sYN)
                Case "mUpdtOrd"
                    bUPDATEORDER = SetTrueFalse(sYN)
                Case "CISSynCn"
                    bCISSynCn = SetTrueFalse(sYN)
                Case "CISQtCnMd"
                    bCISQtCnMd = SetTrueFalse(sYN)
                    sCISQtCnMd = sValue
                Case "CISGetQt"
                    bCISGetQt = SetTrueFalse(sYN)
                    sCISGetQt = sValue
                Case "CISGetAt"
                    bCISGetAt = SetTrueFalse(sYN)
                    sCISGetAt = sValue
                Case "TempFld"
                    sTempFld = sValue
                Case "CISIncQtyBr"
                    bCISIncQtyBr = SetTrueFalse(sYN)
                Case "CancelQt"
                    bCancelQt = SetTrueFalse(sYN)
                Case "OrdrDraft"
                    bOrdrDraft = SetTrueFalse(sYN)
                Case "CustItemDesc"
                    bCustItemDesc = SetTrueFalse(sYN)
                    SCustItemDesc = sValue
                Case "SkipShipTo"
                    SkipShipTo = SetTrueFalse(sYN)
                Case "PreTaxLineAdj"
                    bPreTaxLineAdj = SetTrueFalse(sYN)
                Case "ExtKey"
                    ExtKey = sValue
                Case "ExtKeyAuth"
                    ExtKeyAuth = sValue
                Case "ExtKeyCrypt"
                    ExtKeyCrypt = sValue
                Case "CISAPIKey"
                    CISAPIKey = sValue
                Case "CISAPIKeyAuth"
                    CISAPIKeyAuth = sValue
                Case "CISAPIKeyCrypt"
                    CISAPIKeyCrypt = sValue
                Case "CISAPIEncr"
                    CISAPIEncr = sValue
                Case "BomUpdPr"
                    sBOMUpdPr = sValue
                Case "BomUOM"
                    sBomUOM = sValue
                    Try
                        sUOMArray = sBomUOM.Split(",")
                    Catch ex As Exception
                    End Try
                Case "BomUpdCs"
                    sBOMUpdCs = sValue
                Case "FrtCostZn"
                    bFrtCostZn = SetTrueFalse(sYN)
                Case "BomDfltPrc"
                    sBomDfltPrc = sValue
                Case "CADCode"
                    CADCode = sValue
                Case "EURLocale"
                    EURLocale = sValue
                Case "BomDebug"
                    bBOMDebug = SetTrueFalse(sYN)
                Case "ShipToCreate"
                    bShipToCreate = SetTrueFalse(sYN)
                    '"PriceAlt"
                Case "PriceAlt"
                    bPriceAlt = SetTrueFalse(sYN)
                Case "CreditCheck"
                    bCreditCheck = SetTrueFalse(sYN)
                    sCreditCheck = sValue
                Case "CreateSerNbrs"
                    bCreateSerNbrs = SetTrueFalse(sYN)
                Case "Unapproved"
                    bUnapproved = SetTrueFalse(sYN)
                Case "SlsRepRef"
                    bSlsRepRef = SetTrueFalse(sYN)
                Case "CISUFields"
                    bCISUFields = SetTrueFalse(sYN)
            End Select



        Catch ex As Exception

            Throw ex

        End Try

    End Sub
    Public Sub SetQASeparator()
        Dim ar() As String

        Try
            ar = sAnswerSeparator.Split("|")
        Catch
            Exit Sub
        End Try
        If ar.Length <= 1 Then
            'Do nothing - sAnswerSeparator is OK and sQASeparator is blank
            sQASeparator = ""
        Else
            sAnswerSeparator = ar(0)
            sQASeparator = ar(1)
        End If


    End Sub
    Public Function SetTrueFalse(sYN As String) As Boolean

        Dim bBool As Boolean

        If sYN = "Y" Or sYN = "tYES" Or sYN = "1" Then
            bBool = True
        Else
            bBool = False
        End If

        Return bBool

    End Function
    Public Function TestOperationEnabled(operation) As Boolean
        Dim s As String

        's = " ERROR_GENERAL (-100) "
        s = "ERROR_UNSUPPORTED (-1) "

        Select Case operation
            Case OP_PLACEORDER
                If bPLACEORDER = False Then
                    Dim ex1 As New Exception(s & operation & " Not Enabled")
                    Throw ex1
                End If
            Case OP_SUBMITQUOTE
                If bSUBMITQUOTE = False Then
                    Dim ex1 As New Exception(s & operation & " Not Enabled")
                    Throw ex1
                End If
            Case OP_UPDATEORDER
                If bUPDATEORDER = False Then
                    Dim ex1 As New Exception(s & operation & " Not Enabled")
                    Throw ex1
                End If
            Case OP_UPDATESUBMITTED
                If bUPDATESUBMITTED = False Then
                    Dim ex1 As New Exception(s & operation & " Not Enabled")
                    Throw ex1
                End If

        End Select

        Return True

    End Function
    Public Function PlaceOrder(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject, ByVal bUpdate As Boolean, ByVal bB1Quote As Boolean, operation As String) As String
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
        Dim oCEC As SAPbobsCOM.CustomerEquipmentCards, sItemCodeCEC, sFirstItemCodeCEC, sStoreCode As String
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
        Dim oQuoteProductList As CIS_API.clsProductList
        Dim oQuoteResponse As CIS_API.clsGetQuoteResponse
        Dim oProducListItem As CIS_API.clsProductListItem
        Dim oProducListConfig As CIS_API.clsProductListConfig
        Dim oProductListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListPart As CIS_API.clsProductListPart
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim dTotprice, dCost As Double, sAnswerText, sBOM, sFactory, sCISParam As String
        Dim oOCRD As SAPbobsCOM.BusinessPartners, iContactCode As Integer
        Dim bQuoteChanged As Boolean, sXML, sSalesItem As String ', sB1QuoteID
        Dim sCartonID, sConfirmation, sConfirmationLine, sConfigParent, sConfigItemCode, osComments As String, dConfigTotalPrice, dConfigLineTotal, dConfigTotalQty As Double
        Dim arBytes(), arBytesAttachments() As Byte, bFound As Boolean, o As Object
        Dim dHdrDiscount As Double, iBPLId As Integer, oOrderJS As Jayrock.Json.JsonObject
        Dim tMsg As String = " t0 ", jsBP As JsonObject
        Const ALTERNATE = "Alternate"
        Dim sFileName, sFullPath, sSuffix As String
        Dim dtstart, dtend, dtdiff As Date
        Dim sAttachmentEntry As String, oAttachBody As JsonObject
        Dim oBody, oResult As JsonObject, sCommand, sMethod As String
        'Dim sContentType As String, sContentDisposition As String, sBoundary As String
        Dim attachmentBytes() As Byte
        Dim oAttachment As CIS_API.clsAttachmentRecord
        Dim oAttachmentResponse As CIS_API.clsGetQuoteAttachmentResponse
        Dim oAttachments As JsonArray, bFoundQuoteReport, bFoundPOAttachment As Boolean
        Dim oAttach2 As SAPbobsCOM.Attachments2
        Dim oBomContents As CIS_API.clsProductListQuestion()
        Dim arTempBytes As Byte(), sBody As String
        Dim sAttachmentFtr As String, iAttachmentEntry, i2 As Integer, oJsonObj As JsonObject


        dtstart = Now

        'Quote(Statuses)
        'CIS_API.QuoteStatus.APPROVE = 4
        'CIS_API.QuoteStatus.CANCEL = 10
        'CIS_API.QuoteStatus.COMPLETE = 7
        'CIS_API.QuoteStatus.CREATE = 0
        'CIS_API.QuoteStatus.IGNORE = 11
        'CIS_API.QuoteStatus.MAX_EDITABLE = 8
        'CIS_API.QuoteStatus.ORDER = 6
        'CIS_API.QuoteStatus.REJECT = 1
        'CIS_API.QuoteStatus.REVIEW = 3
        'CIS_API.QuoteStatus.REVISE = 2
        'CIS_API.QuoteStatus.SUBMIT = 5
        'CIS_API.QuoteStatus.SUPERCEDE = 9


        'Cancellation
        'UPDATESUBMITTED will cancel any quote in B1 that has a status of "Cancelled" in B1 except for LECO.

        'Standard Cancel Mode
        'For Ordered Quotes
        'Must be enabled in CIS in System Options and the CIS user must have permission
        'PLACEORDER is called for quote with CIS_API.QuoteStatus.CANCEL = 10
        'The order will be cancelled in B1 if it is open. If it has no longer open (invoiced) then an error will be returned to CIS.

        'CIS Cancel Mode - this has never been implemented
        'If a Submitted quote is Updated in CIS then the changes will be posted to B1 when saved. 
        'There is no checking done in B1 as to which fields are allowed to be changed so this must be enforced on the CIS side if there are restrictions such as at LECO.
        'If a CIS Quote goes into revision mode it will be cancelled both in CIS and B1.
        'If revised then a new instance of the same quote will be created in CIS and B1 with the revision number.

        'Alternate Cancel Mode  ("LECO").
        'If a CIS Quote goes into revision mode it will be cancelled in CIS but not in B1.
        'The B1 quote will be marked as being in revision status
        'If revised then the existing quote in B1 will be updated, marked as not being revised, and the new revision number will be posted to the quote. 

        'No Revision Button.
        'If there is no revision button in CIS then any changes permitted on the CIS side and made to an existing quote will be updated in CIS when UPDATESUBMITTED is called. 
        'This is implicit for all cases.

        sCRNL = Chr(13) & Chr(10)
        sTAb = Chr(9)
        sCartonID = ""
        'oSPOrderContents = New CIS_API.clsProductListQuestion

        Try
            If bB1Quote = True Then
                sCISParam = "submitNumber"
            Else
                sCISParam = "orderid"
            End If


            If bServiceLayer = True And bVndSmtPt = True Then

                Dim ex As New Exception("Vendor Smartpart not supported for HANA Service Layer")
                Throw ex

            End If

            'InitConstantsSL()
            Try
                sQuoteID = data("quoteid").ToString
            Catch ex As Exception
                Dim ex1 As New Exception("Quote Id error!")
                Throw ex1
            End Try

            oCIS_API = Init_CIS_API_SL()


            'First Get the Quote data by calling CIS API Web service here. 
            GetCIS_Quote_SL(sQuoteID, oQuoteResponse, oQuotePackage, oQuoteHeader, oQuoteProductList)

            oOrderJS = New Jayrock.Json.JsonObject
            sQuoteNum = oQuoteHeader.QuoteNumberBase

            Try
                productSpecifications = CType(JsonConvert.Import(oQuotePackage.extraData), JsonObject)
                configArray = productSpecifications("productSpecifications")
            Catch ex As Exception
                productSpecifications = Nothing
                configArray = Nothing
            End Try

            bExists = DoesOrderExist(sQuoteNum, sQuoteID, sDocentry, oOrderJS, oOrdr, bUpdate, bB1Quote)

            If bUpdate = False Then
                'Adding new document.

                If bExists Then
                    'If this order already exists as an order or quote then just update and return success to CIS 

                    'This will set status in CIS appropriately to "Active" (Ordered)
                    'oOrdr = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)
                    'bFound = oOrdr.GetByKey(sDocentry)
                    'If bFound = False Then
                    '    Dim ex1 As New Exception("Order not found for Quote: " & sQuoteID & " Docentry: " & sDocentry)
                    '    Throw ex1
                    'End If

                    If operation = OP_UPDATESUBMITTED Then

                        If oQuoteHeader.Status <> CIS_API.QuoteStatus.SUBMIT Then
                            'It goes through

                        ElseIf oQuoteHeader.Status <> CIS_API.QuoteStatus.SUPERCEDE Then
                            Dim ex1 As New Exception("Quote must be in superceded or submitted status: " & sQuoteID & " Docentry: " & sDocentry)
                            Throw ex1
                        End If

                        'Just cancel this quote and return success
                        'quote is being revised in CIS and cannot be changed.

                    ElseIf oOrderJS("Cancelled") = BoYesNoEnum.tYES.ToString Then
                        'This is a cancelled quote order
                        'Proceed with creating a new one. 
                        oOrdr = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)
                        oOrderJS = New Jayrock.Json.JsonObject


                    ElseIf oOrderJS("DocumentStatus") = SAPbobsCOM.BoStatus.bost_Open.ToString Then
                        'If oOrdr.DocumentStatus = SAPbobsCOM.BoStatus.bost_Open Then

                        '!!!!!!!The existing B1 quote is being updated - should all fields be updated and not just "QuoteID" ??????????????????

                        ''Update the user field
                        If bOrdrDraft = False Then
                            UpdateDocQuoteID(oOrderJS, oOrdr, sQuoteID, bB1Quote)
                        End If

                        If UCase(sCompanyCustomized) = "ONRITE" Then 'update the CISFields

                            'If bServiceLayer = False Then
                            ValidateCISCustomer(oQuoteHeader, oOCRD, oCIS_API, jsBP)
                            UpdateOnriteFields(oOrdr, sQuoteID, oCIS_API, oOCRD, oOrderJS, jsBP)


                        End If



                        If bOrdrDraft Then
                            sDocnum = UNAPPROVED

                        Else
                            sDocnum = oOrderJS("DocNum").ToString
                        End If


                        If sCISQtCnMd = ALTERNATE Then
                            bUpdate = True
                            'Just continue through and update
                            'CIS revisions will be updated in B1
                        Else

                            'If sCompanyCustomized = "RAZ" Then
                            '    'Check for Production Work Orders
                            '    oJsonObj = HandleRAZProductionOrders(oQuoteHeader.QuoteId)
                            '    GoTo return_success
                            'Else
                            GoTo return_success
                            'End If

                        End If


                    Else
                        sDocnum = oOrderJS("DocNum").ToString
                        GoTo return_success

                        'Dim ex As New Exception("B1 Document already exists  and not open for Quote: " & sQuoteID)
                        'Throw ex
                    End If

                End If

            Else 'if bupdate = true

                If bExists = False Then

                    Dim ex As New Exception("B1 Document not found to update for Document: " & sQuoteID)
                    Throw ex

                Else


                    sDocnum = oOrderJS("DocNum").ToString



                    If oQuoteHeader.Status = CIS_API.QuoteStatus.CANCEL Or oQuoteHeader.Status = CIS_API.QuoteStatus.SUPERCEDE Then

                        'Just fall through and update unless explicitly cancelled or revised
                        If sCISQtCnMd = ALTERNATE Then
                            'This was for LECO - B1 quote is not cancelled for revision/supercede
                            If oQuoteHeader.Status = CIS_API.QuoteStatus.CANCEL Then
                                CancelOneB1Doc(oOrdr, oOrderJS, bB1Quote)
                                GoTo return_success
                            End If

                        Else 'standard - cancel for superceded or cancel if requested

                            CancelOneB1Doc(oOrdr, oOrderJS, bB1Quote)
                            GoTo return_success

                        End If
                        'End If


                        'If sStatus.Trim = "999" Or sStatus.Trim = "8" Or sStatus.Trim = "9" Then


                        '    If sCISQtCnMd = ALTERNATE Then


                        '    Else
                        '        CancelOneB1Doc(oOrdr, oOrderJS, bB1Quote)

                        '        GoTo return_success

                        '    End If

                        '    'If UCase(sCompanyCustomized) = "LECO" Then
                        '    '    If sStatus.Trim = "999" Then
                        '    '        'Do nothing - just fall through and cancel
                        '    '    Else
                        '    '        Dim ex As New Exception("Change not allowed - Revision Required! Quote: " & sQuoteNum)
                        '    '        Throw ex

                        '    '    End If
                        '    'End If

                    Else
                        'No Problem - just proceed with the update for any other quote status
                    End If
                End If

            End If


            If UCase(sCompanyCustomized) = "ONRITE" And Not bServiceLayer Then
                'If bServiceLayer Then
                'Dim ex As New Exception("Service Layer not supported for ONRITE")
                'Throw ex
                'Else
                oCompany.StartTransaction()
                '    Trace.WriteLine("Transaction Started: " & Now.ToString("yyyyMMdd:hh-mm:ss"))
                'End If

            End If

            ValidateCISCustomer(oQuoteHeader, oOCRD, oCIS_API, jsBP)

            bQuoteChanged = False

            'Place the Order

            ''Branch Handling is messed up. See comments in GetBPLId
            'If bBranchHandling Then
            '    bOK = GetBPLId(sDfltBrch, iBPLId, oCompany)
            '    If bOK Then
            '        oOrdr.BPL_IDAssignedToInvoice = iBPLId
            '    End If
            'End If

            'oOrderSL As SAPB1.Document

            'OrdrCommonFields(oQuoteHeader, oOrdr, oOCRD, bQuoteChanged, True, dHdrDiscount)


            OrdrCommonFieldsSL(oQuoteHeader, oOrderJS, jsBP, bUpdate, dHdrDiscount, sDocentry, bB1Quote)

            sItemCodeCEC = ""
            bFirstLine = True
            sFactory = ""
            sConfigParent = ""


            ProcessOrderLinesSL(oQuoteProductList, oOrderJS, sConfigItemCode, dConfigTotalQty, "", "", 0, True, dHdrDiscount, oQuoteHeader, jsBP, bB1Quote, oBomContents)

            'Attach quote report?
            bFoundQuoteReport = False
            bFoundPOAttachment = False
            If bCISGetQt Then
                bFoundQuoteReport = GetQuoteReport(sQuoteID, sCISGetQt, arBytes)
                If bFoundQuoteReport = False Then
                    Dim ex As New Exception("Quote Report not found to attach!")
                    Throw ex
                End If
            End If
            Dim AttachmentList As New List(Of Byte())()

            If bCISGetAt Then

                GetQuoteAttachments(oQuotePackage, AttachmentList)
            End If


            sAttachmentEntry = "0"
            If bServiceLayer Then


                If UCase(sCompanyCustomized) = "ONRITE" Then 'update the carton id
                    'HandleOnRiteCarton(oOrdr, sConfigItemCode, dConfigTotalQty, sFactory, sCartonID, sSalesItem)

                    UpdateOnriteLinesSL(oOrderJS)

                End If


                tMsg = " t0 Service Layer"

                sDocnum = AddNewOrder_1(oOrderJS, bUpdate, bB1Quote, sDocentry, jsBP, oQuoteHeader)
                HandleSpecialProductionOrder(sDocnum, sDocentry, bUpdate, Now.ToString("yyyy-MM-dd")) ' '""

                'Handle attachments
                If bUpdate = False Then
                    Try
                        'may need to add support for updated docs
                        'Try
                        '    iAttachmentEntry = oOrderJS("AttachmentEntry") '"DocDueDate"
                        'Catch ex As Exception
                        '    iAttachmentEntry = 0
                        'End Try

                        tMsg = " t0.1 Service Layer - Attachments: "

                        If bFoundQuoteReport Then
                            'Write to file
                            sFileName = strCompanyDB & "_JC1QT_" & sQuoteID & "" & Now.ToString("yyMMddHHmm")
                            AttachOneCISDocumentSL(oAttachBody, arBytes, sFileName, "pdf", attachmentBytes)
                            tMsg = " t0.1.1 Service Layer - Attachments"
                        End If

                        tMsg = " t0.1.2 Service Layer - Attachments: "

                        j = 0
                        For Each arBytesAttachments In AttachmentList
                            j += 1
                            sFileName = strCompanyDB & "_JC1AT" & sQuoteID & "_" & Now.ToString("yyMMddHHmm") & "_" & j.ToString
                            AttachOneCISDocumentSL(oAttachBody, arBytesAttachments, sFileName, "pdf", attachmentBytes)

                        Next

                        tMsg = " t0.1.3 Service Layer - Attachments: "

                        sMethod = "Post"
                        sCommand = "Attachments2"

                        Dim iByteLen As Integer = 0
                        If Not IsNothing(attachmentBytes) Then
                            iByteLen = attachmentBytes.Length
                        End If
                        If bCISGetForSL And iByteLen > 0 Then
                            tMsg = " t0.2.1 Service Layer - Attachment Bytes"
                            'Upload directly to Service Layer
                            sAttachmentFtr = "--" & sBoundary & "--" & CRLF
                            attachmentFtr = Text.Encoding.Default.GetBytes(sAttachmentFtr)
                            attachmentBytes = MergeByteArrays(attachmentBytes, attachmentFtr)

                            oResult = Get_PostJson(sMethod, sCommand, "", sContentTypeAttach, 100, False, attachmentBytes)
                            Dim oJsonData As JsonObject, sJson As String, o1 As Object
                            o1 = oResult("data")
                            sJson = CStr(o1)

                            oJsonData = CType(Jayrock.Json.Conversion.JsonConvert.Import(sJson), Jayrock.Json.JsonObject)
                            iAttachmentEntry = CInt(oJsonData("AbsoluteEntry").ToString)

                            'Update the attachment id field in the order/quote header
                            Dim sTempDocEntry As String
                            If sBulkDocentry.Count > 0 Then
                                For i2 = 0 To sBulkDocentry.Count - 1
                                    sTempDocEntry = sBulkDocentry(i2).ToString
                                    oResult = UpdateAttachmentField(bB1Quote, sTempDocEntry, iAttachmentEntry)
                                Next
                            Else
                                oResult = UpdateAttachmentField(bB1Quote, sDocentry, iAttachmentEntry)
                            End If

                        ElseIf Not IsNothing(oAttachBody) Then

                            tMsg = " t0.2.2 Service Layer - Attachments"

                            'File is already copied to attachments folder
                            'So just update the attachments list

                            oResult = Get_PostJson(sMethod, sCommand, oAttachBody.ToString)
                            sAttachmentEntry = oResult("AbsoluteEntry").ToString
                            'If iAttachmentEntry = 0 Then
                            '    iAttachmentEntry = oResult("AbsoluteEntry")
                            'End If


                            tMsg = " t0.3 Service Layer - Attachments"

                            oBody = New JsonObject
                            oBody.Add("AttachmentEntry", sAttachmentEntry)
                            sMethod = "PATCH"
                            If bB1Quote Then
                                sCommand = "Quotations(" & sDocentry & ")"
                            Else
                                sCommand = "Orders(" & sDocentry & ")"
                            End If
                            oResult = Get_PostJson(sMethod, sCommand, oBody.ToString)
                        End If


                    Catch ex As Exception
                        'skip for onrite
                        Trace.WriteLine("Error t0.3.0: " & ex.Message & "Stacktrace: " & ex.StackTrace)
                        If sCompanyCustomized = "ONRITE" Then
                            tMsg = " t0.3.1 " & sCompanyCustomized
                            'skip attachment errors for now for OnRite
                        ElseIf sCompanyCustomized = "RAZ" Then
                            tMsg = " t0.3.1 " & sCompanyCustomized
                            'skip attachment errors for now for "RAZ"
                        Else
                            tMsg = " t0.3.2 - Attachment Error " & sCompanyCustomized & " "
                            'Throw ex
                        End If
                    End Try

                End If

                Trace.WriteLine("t0.3.3")

            Else 'DIAPI not service layer
                tMsg = " t0.0"


                'Populate B1 object from Service Layer object

                PopulateB1Object(oOrderJS, oOrdr, bUpdate, bB1Quote)
                'bFound = oCISDLL2.GetQuoteReport(10002, "CUSTOMERQUOTE", arBytes)
                'nLength = arBytes.Length


                Dim bAddNewAttachment As Boolean = False, sAbs As String
                If bFoundQuoteReport Then
                    'attach the quote report
                    If bFoundQuoteReport Then
                        AddOneAttachmentDIAPI("JC1QT" & sQuoteID, "pdf", arBytes, oAttach2, bAddNewAttachment)
                    End If

                End If

                For Each arBytesAttachments In AttachmentList

                    AddOneAttachmentDIAPI("JC1PO" & sQuoteID, "pdf", arBytesAttachments, oAttach2, bAddNewAttachment)

                Next

                If bAddNewAttachment Then
                    iret = oAttach2.Add
                    If iret = 0 Then
                        oCompany.GetNewObjectCode(sAbs)
                        oOrdr.AttachmentEntry = sAbs
                    Else
                        oCompany.GetLastError(ierr, serr)
                        Dim ex As New Exception(serr)
                        Throw ex
                    End If
                    'Else
                    '    iret = oAttach2.Update
                End If

                'If iRet <> 0 Then
                '    oCompany.GetLastError(iErr, sErr)
                '    Dim ex As New Exception(sErr)
                '    Throw ex
                'End If

                tMsg = " t0.1"

                If UCase(sCompanyCustomized) = "ONRITE" Then 'update the carton id
                    UpdateOnriteLines(oOrdr)
                End If

                tMsg = " t0.2"
                sXML = oOrdr.GetAsXML

                tMsg = " t0.3"
                Try
                    If bUpdate Then
                        iret = oOrdr.Update
                    Else
                        iret = oOrdr.Add
                    End If

                Catch ex As Exception
                    'sDocnum = GetDocnumByQuoteId(sQuoteID, bB1Quote)
                    s = "Error Ordr.Add Check Stored Procedure SBO_SP_PostTransactionNotice: " & ex.Message
                    Trace.WriteLine(s)
                    Dim ex1 As New Exception(s) ' & " Check Warehouse " & sWhsCode
                    Throw ex1
                End Try
                tMsg = " t0.2.1"
                'Trace.WriteLine(s)
                If iret <> 0 Then
                    oCompany.GetLastError(ierr, serr)
                    s = "Error: Ordr.Add/Update : " & serr & " Update=" & bUpdate.ToString
                    Try
                        s2 = s & " XML: " & sXML
                        Trace.WriteLine(s2)
                    Catch
                    End Try
                    Dim ex As New Exception("Return: " & s) ' & " Check Warehouse " & sWhsCode
                    Throw ex
                End If

                tMsg = " t0.3"

                tMsg = " t1"
                'sDocentry = oCompany.GetNewObjectKey
                'sDocnum = GetDocnum(sDocentry)

                If bOrdrDraft Then
                    sDocnum = UNAPPROVED
                Else
                    sDocnum = GetDocnumByQuoteId(sQuoteID, bB1Quote)
                End If

                tMsg = " t2"


                If 1 = 2 Then
                    oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
                Else
                    If UCase(sCompanyCustomized) = "ONRITE" Then
                        If Not bServiceLayer Then

                            Try
                                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)
                            Catch ex As Exception
                                Dim ex1 As New Exception("EndTransaction Failed: " & ex.Message)
                                Throw ex1
                            End Try

                            Trace.WriteLine("End Transaction" & Now.ToString("yyyyMMdd:hh-mm:ss"))
                        End If


                        tMsg = " t0.3.2"
                        'UpdateOnriteFields(oOrdr, sQuoteID, oCIS_API, oOCRD)
                        tMsg = " t0.3.3"
                        Trace.WriteLine("Onrite - CIS Updated")

                    End If

                End If
            End If 'Not Service Layer

            If UCase(sCompanyCustomized) = "ONRITE" Then 'update the CISFields
                If SAPDBName = sTestCompany Then
                    'Skip this if in test company

                    'ElseIf oCompany.CompanyName = sTestCompany Then
                    'Skip this if in test company
                Else
                    Try

                        tMsg = " t0.3.1.1 - Update Carton"
                        UpdateCarton(oOrderJS("U_JC1_Carton").ToString)

                        tMsg = " t0.3.2 Onrite CIS Fields Could not Update CIS with order number"
                        UpdateOnriteFields(oOrdr, sQuoteID, oCIS_API, oOCRD, oOrderJS, jsBP)
                        tMsg = " t0.3.3"


                    Catch ex As Exception

                        Dim ex1 As New Exception("Error - Onrite Fields " & serr & "" & ex.Message & " " & ex.StackTrace)
                        Throw ex1

                    End Try

                End If



            End If

            tMsg = " t3"
return_success:

            '
            w = New Jayrock.Json.JsonTextWriter
            w.WriteStartObject()
            w.WriteMember("success")
            w.WriteBoolean(True)
            w.WriteMember("resultcode")
            w.WriteNumber(0)
            w.WriteMember("results")
            w.WriteStartObject()
            w.WriteMember(sCISParam)
            w.WriteString(sDocnum) ' Return the B1 Order Docnum

            dtend = Now
            Dim dDiff As Double, lDiff As Long
            lDiff = dtend.Ticks - dtstart.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            w.WriteMember("@!@!_ovhd_secs")
            w.WriteNumber(dDiff) ' 
            lDiff = dtend.Ticks - dtCallStart.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            w.WriteMember("@!@!_tot_secs")
            w.WriteNumber(dDiff) ' 
            w.WriteEndObject()
            w.WriteEndObject()

            tMsg = " t4"
            Return w.ToString
        Catch ex As Exception
            Try
                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
            Catch
            End Try
            s = operation + " Failed: " & tMsg & ex.Message & "StackTrace: " & ex.StackTrace
            Dim ex1 As New Exception(s)
            Try
                Trace.WriteLine(s)
                Trace.WriteLine(ex.StackTrace)
            Catch
            End Try
            Try
                Trace.WriteLine("Product List: ")
                Trace.WriteLine(oQuoteProductList.ToString)
            Catch

            End Try
            Throw ex1
        Finally


            Try
                If Not IsNothing(oOrdr) Then
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oOrdr)
                    GC.Collect()
                End If

            Catch
            End Try
            Try
                If Not IsNothing(oOPOR) Then
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oOrdr)
                    GC.Collect()
                End If

            Catch
            End Try
            Try
                If Not IsNothing(oCEC) Then
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oOrdr)
                    GC.Collect()
                End If
            Catch
            End Try
            Try
                If Not IsNothing(oSVC) Then
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oOrdr)
                    GC.Collect()
                End If
            Catch
            End Try

            Trace.Flush()

        End Try

    End Function
    Private Function UpdateAttachmentField(bB1Quote As Boolean, sDocEntry As String, iAttachmentEntry As Integer) As JsonObject
        'Update the attachment id field in the order/quote header
        Dim sCommand, sBody As String, oResult As JsonObject
        Dim sMethod As String

        sMethod = "PATCH"
        If bB1Quote Then
            sCommand = "Quotations(" & sDocEntry & ")"
        Else
            sCommand = "Orders(" & sDocEntry & ")"
        End If
        sBody = "{""AttachmentEntry"":""" & iAttachmentEntry.ToString & """}"
        oResult = Get_PostJson(sMethod, sCommand, sBody)
        Return oResult
    End Function


    Private Sub HandleSpecialProductionOrder(sDocnum As String, sDocEntry As String, bUpdate As Boolean, sDate As String)
        Dim oProductionOrderJS As Jayrock.Json.JsonObject, sAbsoluteEntry, sBody, ItemNo As String, dQty As Double
        Dim oContent As CIS_API.clsProductListQuestion
        Dim oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListConfigContents() As CIS_API.clsProductListQuestion
        Dim jsBom, jsItem, jsStage As JsonObject, jsItems, jsStages As JsonArray, i, j As Integer
        Dim oProductionOrderLine, oProductionOrdersStage As Jayrock.Json.JsonObject
        Dim ItemType, StageID, StageEntry As String

        Try



            If IsNothing(oSPOrderContents) Then
                Return
            End If

            If oSPOrderContents.Length < 1 Then
                Return
            End If


            If bUpdate = True Then
                Dim ex As New Exception(" Update not supported for Special Purchase Orders")
                Throw ex
            End If

            For i = 0 To oSPOrderContents.Length - 1

                oProducListConfigContents = oSPOrderContents(i)
                jsBom = New JsonObject

                'Create Header
                oProductionOrderJS = New Jayrock.Json.JsonObject
                AddOrUpdateJSONField(oProductionOrderJS, bUpdate, "ProductionOrderOriginNumber", sDocnum)
                AddOrUpdateJSONField(oProductionOrderJS, bUpdate, "ProductionOrderOriginEntry", sDocEntry)
                AddOrUpdateJSONField(oProductionOrderJS, bUpdate, "DueDate", sDate)
                AddOrUpdateJSONField(oProductionOrderJS, bUpdate, "PostingDate", sDate)

                AddOrUpdateJSONField(oProductionOrderJS, bUpdate, "ProductionOrderType", "bopotSpecial")


                HandleBOMItemsSL(jsBom, Nothing, oProducListConfigContents, bIntegration, sIntegration, oCompany, 1, True)

                'First Item is the main item code
                jsItems = jsBom("ProductionOrderLines")
                jsItem = jsItems(0)
                ItemNo = jsItem("ItemCode")
                dQty = jsItem("Quantity")

                AddOrUpdateJSONField(oProductionOrderJS, bUpdate, "ItemNo", ItemNo)
                AddOrUpdateJSONField(oProductionOrderJS, bUpdate, "PlannedQuantity", dQty)

                Dim ProductionOrderLines = New Jayrock.Json.JsonArray
                For j = 1 To jsItems.Length - 1
                    oProductionOrderLine = New Jayrock.Json.JsonObject
                    jsItem = jsItems(j)
                    ItemNo = jsItem("ItemCode")
                    dQty = jsItem("Quantity")
                    ItemType = jsItem("ItemType")
                    StageID = jsItem("StageID")

                    AddOrUpdateJSONField(oProductionOrderLine, bUpdate, "ItemNo", ItemNo)
                    AddOrUpdateJSONField(oProductionOrderLine, bUpdate, "PlannedQuantity", dQty)
                    AddOrUpdateJSONField(oProductionOrderLine, bUpdate, "ItemType", ItemType)
                    AddOrUpdateJSONField(oProductionOrderLine, bUpdate, "StageID", StageID)
                    ProductionOrderLines.Add(oProductionOrderLine)
                Next
                oProductionOrderJS.Add("ProductionOrderLines", ProductionOrderLines)

                jsStages = jsBom("ProductionOrdersStages")
                Dim ProductionOrdersStages = New Jayrock.Json.JsonArray

                For j = 0 To jsStages.Length - 1
                    oProductionOrdersStage = New Jayrock.Json.JsonObject
                    jsStage = jsStages(j)
                    StageEntry = jsStage("StageEntry")
                    AddOrUpdateJSONField(oProductionOrdersStage, bUpdate, "StageEntry", StageEntry)
                    ProductionOrdersStages.Add(oProductionOrdersStage)
                Next
                oProductionOrderJS.Add("ProductionOrdersStages", ProductionOrdersStages)



                sBody = oProductionOrderJS.ToString
                oProductionOrderJS = Get_PostJson("POST", "ProductionOrders", sBody)

            Next

        Catch ex As Exception

            Dim ex1 As New Exception("HandleSpecialProductionOrder " & ex.Message)
            Throw ex1

        End Try

    End Sub
    Private Sub AddOneAttachmentDIAPI(ByRef sFilePrefix As String, sFileExtension As String, arBytes() As Byte, ByRef oAttach2 As SAPbobsCOM.Attachments2, ByRef bAddNewAttachment As Boolean)
        Dim sFileName, sNewPath As String, oAttach2Lines As SAPbobsCOM.Attachments2_Lines
        Dim sAbs As String, iRet, iErr As Integer, sErr, sBody As String

        Try

            If IsNothing(oAttach2) Then
                oAttach2 = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oAttachments2)
            Else
                oAttach2.Lines.Add()
            End If

            sFileName = strCompanyDB & "_" & sFilePrefix & "_" & oAttach2.Lines.Count.ToString
            sNewPath = sTempFld & sFileName & "." & sFileExtension

            WriteByteArrayToFile(arBytes, sNewPath)

            oAttach2Lines = oAttach2.Lines
            oAttach2Lines.FileName = sFileName
            oAttach2Lines.FileExtension = sFileExtension
            oAttach2Lines.Override = SAPbobsCOM.BoYesNoEnum.tYES
            oAttach2Lines.SourcePath = sTempFld

            bAddNewAttachment = True


        Catch ex As Exception
            Dim ex1 As New Exception("AddOneAttachmentDIAPI: ")
            Throw ex1

        End Try

    End Sub
    Public Sub AttachOneCISDocumentSL(ByRef oAttachBody As JsonObject, arBytes() As Byte, sFileName As String, sSuffix As String, ByRef attachmentBytes() As Byte)
        Dim oAttachment As JsonObject, sBoundaryHeader As String
        Dim sFullPath As String, oAttachmentsLines As JsonArray, iCount As Integer
        Dim newBytes() As Byte = New Byte() {}
        If String.IsNullOrEmpty(sTempFld) Then
            sTempFld = "C:\Temp\"
        End If

        If Not IsNothing(LocalFolder) Then
            sTempFld = LocalFolder
        End If


        If bCISGetForSL Then
            If IsNothing(attachmentBytes) Then
                attachmentBytes = newBytes
            End If
            If arBytes.Length > 0 Then
                sBoundaryHeader = "--" & sBoundary & CRLF
                sBoundaryHeader &= "Content-Disposition: form-data; name=""""; filename=""" & sFileName & "." & sSuffix & """" & CRLF
                sBoundaryHeader &= "Content-Type: application/pdf" '
                sBoundaryHeader &= CRLF
                sBoundaryHeader &= CRLF
                'strDecoded = System.Text.ASCIIEncoding.ASCII.GetString(arBytes)
                attachmentHdr = Text.Encoding.Default.GetBytes(sBoundaryHeader)
                attachmentBytes = MergeByteArrays(attachmentBytes, attachmentHdr)
                attachmentBytes = MergeByteArrays(attachmentBytes, arBytes)
                'CRLF must follow byte array
                attachmentBytes = MergeByteArrays(attachmentBytes, Text.Encoding.Default.GetBytes(CRLF))
            End If

        Else
            'Write to local file
            Try
                iCount = oAttachmentsLines.Count.ToString()
            Catch ex As Exception
                iCount = 0
            End Try

            sFullPath = sTempFld & sFileName & "_" & iCount.ToString() & "." & sSuffix
            If IsNothing(oAttachBody) Then
                oAttachBody = New JsonObject
                oAttachmentsLines = New JsonArray
                oAttachBody.Add("Attachments2_Lines", oAttachmentsLines)
            Else
                oAttachmentsLines = oAttachBody("Attachments2_Lines")
            End If
            WriteByteArrayToFile(arBytes, sFullPath)
            oAttachment = New JsonObject
            AddOrUpdateJSONField(oAttachment, False, "FileExtension", sSuffix)
            AddOrUpdateJSONField(oAttachment, False, "FileName", sFileName & "_" & oAttachmentsLines.Count.ToString())
            AddOrUpdateJSONField(oAttachment, False, "SourcePath", sTempFld)
            AddOrUpdateJSONField(oAttachment, False, "Override", SAPbobsCOM.BoYesNoEnum.tYES.ToString)
            'AddOrUpdateJSONField(oAttachment, False, "UserID", oCompany.UserSignature.ToString)   
            oAttachmentsLines.Add(oAttachment)

        End If


    End Sub

    Public Function MergeByteArrays(aByte() As Byte, bByte() As Byte) As Byte()
        Dim mergedByte(aByte.Length + bByte.Length - 1) As Byte
        aByte.CopyTo(mergedByte, 0)
        bByte.CopyTo(mergedByte, aByte.Length)

        Return mergedByte

    End Function
    Private Sub CancelOneB1Doc(oDoc As SAPbobsCOM.Documents, oDocJS As Jayrock.Json.JsonObject, bB1Quote As Boolean)
        Dim iret, ierr As Integer, serr, sStr As String, iDocEntry As Integer

        Try

            If bServiceLayer Then

                Dim s As String
                s = oDocJS("DocEntry").ToString


                iDocEntry = CInt(s)

                If bB1Quote Then
                    sStr = "Quotations(" & iDocEntry.ToString & ")/Cancel"
                Else
                    sStr = "Orders(" & iDocEntry.ToString & ")/Cancel"
                End If

                Get_PostJson("Post", sStr)

            Else

                If oDoc.Cancelled = BoYesNoEnum.tYES Then
                    'exit sub - already cancelled
                    Exit Sub

                End If

                iret = oDoc.Cancel()
                If iret <> 0 Then
                    oCompany.GetLastError(ierr, serr)
                    Dim ex As New Exception(serr)
                    Throw ex
                End If

            End If

        Catch ex As Exception
            Dim ex1 As New Exception("CancelOneB1Doc " & ex.Message)
            Throw ex1

        End Try

    End Sub

    'Public Function UpdateOrder(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject, Optional ByVal bB1Quote As Boolean = False) As String
    '    '' data sample - TBD but below is suggestion
    '    ' data = {"quoteid":10008,"prodmode":True}
    '    Dim sQuoteID As String, bProdMode, bExists As Boolean, lQuoteId As Long
    '    'Dim oDB_WebServ As CIS_DbServ.Db_Webserv, CISUserEncrypted As String, CISPwdEncrypted
    '    Dim sData As String, ds As DataSet, bOK, dFound As Boolean
    '    Dim dQuoteid As Double
    '    Dim sOrderId, sDocnum As String
    '    Dim dtHeader, dtHeaderExt, dtLines, dtLinesExt, dtCustomer, dtShipTo, dtCustCC As DataTable, oRows(), oRow, oRow2 As DataRow
    '    Dim sCISCustomerID, sJobOriginator, sPriceLevel, sJobClass, sJobSubclass, sJobType, sStore, sMarket, sServiceCall, sEquipmentCard As String
    '    Dim EnUS As System.Globalization.CultureInfo, sDate As String, OrderDate As Date
    '    Dim sCustName As String, sAddr1 As String, sCity As String, sState As String, sZip As String, sCountry As String, sDiscountPct, sCustNumber As String
    '    Dim sShipName As String, sShipCompany As String, sShipAddr1 As String, sShipCity As String, sShipState As String, sShipZip As String, sShipJurisdiction As String
    '    Dim oOrdr As SAPbobsCOM.Documents, iret, ierr As Integer, serr, s As String, sItemCode As String, dQty As Double, dDeltaCut, dCommission, dPrice As Double
    '    Dim xsw As System.Xml.XmlWriter, sr As StreamWriter, i As Integer, sPriceList, sQuoteProductID As String, sTestQuoteID, sDocentry As String
    '    Dim oCEC As SAPbobsCOM.CustomerEquipmentCards, sItemCodeCEC, sFirstItemCodeCEC, sStoreCode As String
    '    Dim oSVC As SAPbobsCOM.ServiceCalls, bPermit As Boolean, sArray() As String
    '    Dim sPhone, sFax, sContact As String, dtTable As DataTable
    '    Dim sSQL, sProdQuoteID, sStoreNbr As String, bExternal As Boolean
    '    Dim sVendor As String, sLastVendor, sTaxable, sPO, sIsDeleted, sRowJobType As String, bLineFound As Boolean
    '    Dim oOPOR As SAPbobsCOM.Documents, oACT As SAPbobsCOM.Contacts
    '    Dim sVendorContact, sWhsCode, sPermitDescr As String, dSalesPrice, dTaxRate, dSalesTax, dUnitPrice As Double
    '    Dim bFirstLine As Boolean, sEMail As String
    '    Dim dTotSalePrice, dCost As Double
    '    Dim sCardno, sExpMonth, sExpYear As String, bDetailTrace As Boolean
    '    Dim ReferenceNumber, sPrevReferenceNumber, sInstallationNotes, sOrderNotes As String
    '    Dim ar(), sTaxCodeSeg, sPermitRef As String, bDetail As Boolean
    '    Dim sItemLine, sItemList, sCRNL, sTAb, sItemDesc, sEquipCard As String, sStatus As String
    '    Dim sCCName, sPaymentType, sCC_CVV, sQuoteNum, sStoreState As String
    '    Dim oQuoteHeader As CIS_API.clsQuote
    '    Dim oQuotePackage As CIS_API.clsQuotePackage
    '    Dim oQuoteProductList As CIS_API.clsProductList
    '    Dim oCIS_API As CIS_API.CIS_API5
    '    Dim oQuoteResponse As CIS_API.clsGetQuoteResponse
    '    Dim oProducListItem As CIS_API.clsProductListItem
    '    Dim oProducListConfig As CIS_API.clsProductListConfig
    '    Dim oProductListQuestion As CIS_API.clsProductListQuestion
    '    Dim oProductListPart As CIS_API.clsProductListPart
    '    Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
    '    Dim bAutoExpandItems As Boolean, sBOM As String
    '    Dim dTotprice As Double, sAnswerText As String
    '    Dim QuoteProductIds(), sQuoteProductIds As String
    '    Dim QIndex As Integer
    '    Dim oOCRD As SAPbobsCOM.BusinessPartners
    '    Dim sFactory As String, sB1QuoteID As String
    '    Dim bQuoteChanged As Boolean
    '    Dim sCartonID, sQuoteCartonId, sConfigItemCode As String
    '    Dim dConfigTotalQty, dConfigTotalQtyOld As Double
    '    Dim dDiscountPct As Double, oOrderJS As Jayrock.Json.JsonObject, jsBP As JsonObject
    '    'QIndex = Array.IndexOf(QuoteProductIds, "gg")


    '    sCRNL = Chr(13) & Chr(10)
    '    sTAb = Chr(9)

    '    bDetail = False
    '    EnUS = System.Globalization.CultureInfo.CreateSpecificCulture("en-US")

    '    Try

    '        oCompany.StartTransaction()
    '        oOrdr = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)

    '        lQuoteId = data("quoteid")
    '        If (lQuoteId > 0) Then

    '            If bDetail Then Trace.WriteLine("Updating 1" & sQuoteID)

    '            sQuoteID = lQuoteId.ToString
    '            bProdMode = data("prodmode")

    '            'Get the order
    '            bExists = DoesOrderExist(sQuoteID, sDocentry, oOrderJS, oOrdr, bB1Quote)
    '            If bExists = False Then
    '                Dim ex As New Exception("Error - order not found for quote: " & sQuoteID)
    '                Throw ex
    '            End If

    '            If bDetail Then Trace.WriteLine("Updating 1a" & sDocentry)

    '            bExists = oOrdr.GetByKey(sDocentry)
    '            If bExists = False Then
    '                Dim ex As New Exception("Error - order not found for quote: " & sQuoteID)
    '                Throw ex
    '            End If


    '            If oOrdr.DocumentStatus <> SAPbobsCOM.BoStatus.bost_Open Then
    '                Dim ex As New Exception("Error - No change allowed to closed order! Quote: " & sQuoteID)
    '                Throw ex
    '            End If

    '            sPrevReferenceNumber = oOrdr.NumAtCard.Trim

    '            If bDetail Then Trace.WriteLine("Updating 1b" & sDocentry)


    '            oCIS_API = Init_CIS_API_SL()

    '            'First Get the Quote data by calling CIS API Web service here. 
    '            GetCIS_Quote_SL(sQuoteID, oQuoteResponse, oQuotePackage, oQuoteHeader, oQuoteProductList)


    '            ValidateCISCustomer(oQuoteHeader, oOCRD, oCIS_API, jsBP)

    '            bQuoteChanged = False

    '            'Order Header  
    '            sStatus = oQuoteHeader.Status

    '            OrdrCommonFieldsSL(oQuoteHeader, oOrderJS, jsBP, True, dDiscountPct, sDocentry)

    '            If bDetail Then Trace.WriteLine("Updating 2" & sQuoteID)

    '            bFirstLine = False

    '            If bDetail Then Trace.WriteLine("Updating 3" & sQuoteID)

    '            'GoTo Update_Order

    '            ' oOrdr.Lines.SetCurrentLine(0)


    '            sQuoteProductIds = ""


    '            'Process the lines
    '            dConfigTotalQtyOld = 0
    '            For i = 0 To oOrdr.Lines.Count - 1
    '                oOrdr.Lines.SetCurrentLine(i)
    '                dConfigTotalQtyOld = dConfigTotalQtyOld + oOrdr.Lines.Quantity
    '            Next


    '            'Instead of deleting
    '            '1. Delete Lines that no longer exist in CIS
    '            '2. update all lines that exists on both sides.
    '            '3. Insert lines that exist only in CIS


    '            'Do While oOrdr.Lines.Count > 1
    '            '    oOrdr.Lines.SetCurrentLine(oOrdr.Lines.Count - 1)
    '            '    oOrdr.Lines.Delete()
    '            'Loop
    '            'oOrdr.Lines.SetCurrentLine(0)
    '            'oOrdr.Lines.Delete()

    '            '

    '            ProcessOrderLinesSL(oQuoteProductList, oOrdr, sConfigItemCode, dConfigTotalQty, "", "", 0, False, dDiscountPct, oQuoteHeader, Nothing)



    '            If UCase(sCompanyCustomized) = "ONRITE" Then 'update the carton id
    '                'HandleOnRiteCarton(oOrdr, sConfigItemCode, dConfigTotalQty, sFactory, sCartonID, sSalesItem)

    '                UpdateOnriteLines(oOrdr)

    '            End If

    '            'update the order
    '            If bDetail Then Trace.WriteLine("Updating 5 " & sQuoteID)


    '            If sStatus.Trim = "999" Or sStatus.Trim = "8" Or sStatus.Trim = "9" Then
    '                'CancelServiceCall(sQuoteID)
    '                iret = oOrdr.Cancel()
    '                If iret <> 0 Then
    '                    oCompany.GetLastError(ierr, serr)
    '                    Dim ex As New Exception(serr)
    '                    Throw ex
    '                End If

    '            Else
    '                If bDetail Then Trace.WriteLine("Updating 6 " & sQuoteID)

    '                iret = oOrdr.Update
    '                If iret <> 0 Then
    '                    oCompany.GetLastError(ierr, serr)
    '                    Dim ex As New Exception(serr)
    '                    Throw ex
    '                End If

    '                If UCase(sCompanyCustomized) = "ONRITE" Then
    '                    UpdateCarton(sCartonID)
    '                End If


    '            End If

    '            If bDetail Then Trace.WriteLine("Updating 7 " & sQuoteID)

    '            'success:

    '            If 1 = 1 Then
    '                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)
    '            Else
    '                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
    '            End If

    '            w = New Jayrock.Json.JsonTextWriter
    '            w.WriteStartObject()
    '            w.WriteMember("success")
    '            w.WriteBoolean(True)
    '            w.WriteMember("results")
    '            w.WriteStartObject()
    '            w.WriteMember("orderid")
    '            w.WriteString(lQuoteId.ToString) ' Just send the quote id back as the order number
    '            w.WriteEndObject()
    '            w.WriteEndObject()
    '        Else
    '            Dim ex1 As New Exception("Invalid Quote Id")
    '            Throw ex1
    '        End If

    '    Catch ex As Exception

    '        Try
    '            oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
    '        Catch
    '        End Try
    '        Dim ex1 As New Exception("UpdateOrder " & ex.Message)
    '        Throw ex1
    '    Finally
    '        Try
    '            System.Runtime.InteropServices.Marshal.ReleaseComObject(oOrdr)
    '            GC.Collect()
    '        Catch
    '        End Try
    '        Try
    '            System.Runtime.InteropServices.Marshal.ReleaseComObject(oOPOR)
    '            GC.Collect()
    '        Catch
    '        End Try
    '        Try
    '            System.Runtime.InteropServices.Marshal.ReleaseComObject(oCEC)
    '            GC.Collect()
    '        Catch
    '        End Try
    '        Try
    '            System.Runtime.InteropServices.Marshal.ReleaseComObject(oSVC)
    '            GC.Collect()
    '        Catch
    '        End Try


    '    End Try

    'End Function

    Public Function GetQuoteReport(iQuote As Integer, sReportType As String, ByRef arBytes() As Byte) As Boolean
        Dim oReportList As CIS_API.clsReportNameList
        Dim oQuoteReportResponse As CIS_API.clsGetQuoteReportResponse
        Dim s, s2 As String, bFound As Boolean

        If IsNothing(sReportType) Then
            sReportType = "CUSTOMERQUOTE"
        End If

        'Initial Version Report List
        'CUSTOMERQUOTE
        'CUSTOMERCONFIRMATION
        'FACTORYCONFIRMATION

        bFound = False
        oReportList = oCIS_API.GetReportNames(Nothing)
        Try

            For Each s In oReportList.ReportNames

                If s.ToString.Trim = sReportType.Trim Then
                    bFound = True
                    Exit For
                End If
            Next

        Catch ex As Exception
            Return False
        End Try

        If bFound = False Then
            Dim ex As New Exception("GetQuoteReport. Report Type not found in CIS_API: " & sReportType)
            Throw ex
        End If

        oQuoteReportResponse = oCIS_API.GetQuoteReport(iQuote, sReportType, Nothing)
        If oQuoteReportResponse.success = True Then
            s2 = oQuoteReportResponse.Report
            arBytes = Convert.FromBase64String(oQuoteReportResponse.Report)

            Return True
        Else
            Dim Ex As New Exception("GetQuoteReport. Error retrieving Report. " & oQuoteReportResponse.message & " " & sReportType & " For Quote: " & iQuote.ToString)
            Throw Ex
        End If

        Return bFound

    End Function
    Public Function Init_CIS_API(oCompany As SAPbobsCOM.Company) As CIS_API.CIS_API5
        Dim sYN As String
        Dim Msg As String = ""
        'Dim CISKey, CISUser, CISPwd, CIS_APIUrl As String
        Dim CISUserEncrypted As String, CISPwdEncrypted As String
        Dim oCompanyService As SAPbobsCOM.CompanyService
        Dim oPathAdmin As SAPbobsCOM.PathAdmin, sValue As String

        Try

            oCompanyService = oCompany.GetCompanyService
            oPathAdmin = oCompanyService.GetPathAdmin()
            sAttachmentPath = oPathAdmin.AttachmentsFolderPath
            sValue = ""
            sYN = ""

            'JC1_CCustPth, JC1_CVendPth
            GetOneConfigRec("CCustPth", sCustomerConfirmation, sValue, oCompany)
            GetOneConfigRec("CVendPth", sVendorConfirmation, sValue, oCompany)
            GetOneConfigRec("Custom", sYN, sCompanyCustomized, oCompany)
            GetOneConfigRec("LinkBP", sYN, sLinkBP, oCompany)
            GetOneConfigRec("ItmGrp", sYN, sItemGroup, oCompany)
            GetOneConfigRec("BomDfltPrc", sYN, sBomDfltPrc, oCompany)
            'BomDfltPrc

            'Atlternate Price List
            GetOneConfigRec("AltPrLst", sYN, sAltPrLst, oCompany)
            If sYN = "Y" Then
                bAltPrLst = True
            Else
                bAltPrLst = False
            End If
            'Smart Part Flag
            GetOneConfigRec("BOMSmtPt", sYN, sValue, oCompany)
            If sYN = "Y" Then
                bBOMSmtPt = True
            Else
                bBOMSmtPt = False
            End If
            'Smart Part Flag
            GetOneConfigRec("VndSmtPt", sYN, sValue, oCompany)
            If sYN = "Y" Then
                bVndSmtPt = True
            Else
                bVndSmtPt = False
            End If

            'Synch Contacts
            GetOneConfigRec("CISSynCn", sYN, sValue, oCompany)
            If sYN = "Y" Then
                bCISSynCn = True
            Else
                bCISSynCn = False
            End If


            'BomAnsDesc
            GetOneConfigRec("BomAnDsc", sYN, sValue, oCompany)
            If sYN = "Y" Then
                bBomAnsDesc = True
            Else
                bBomAnsDesc = False
            End If

            'CISKey, CISUser, CISPwd, CISUrl
            GetOneConfigRec("CISAPIKey", sYN, CISKey, oCompany)
            GetOneConfigRec("CISAPIUser", sYN, CISUser, oCompany)
            GetOneConfigRec("CISAPIPwd", sYN, CISPwd, oCompany)
            GetOneConfigRec("CISAPIKeyCrypt", sYN, CISAPIKeyCrypt, oCompany)
            GetOneConfigRec("CISAPIKeyAuth", sYN, CISAPIKeyAuth, oCompany)
            GetOneConfigRec("ExtKeyCrypt", sYN, ExtKeyCrypt, oCompany)
            GetOneConfigRec("ExtKeyAuth", sYN, ExtKeyAuth, oCompany)
            GetOneConfigRec("CISAPIUrl", sYN, CIS_APIUrl, oCompany)
            GetOneConfigRec("CISAPIUrl", sYN, CIS_APIUrl, oCompany)


            oCIS_API = New CIS_API.CIS_API5
            oCIS_API.Url = CIS_APIUrl

            oCIS_API = CISAPIHandleCreds(oCIS_API)

            'If CISAPIEncr = CISAPIEncrType.AES Then


            '    'Dim AESCreds As New CIS_API.APICredentials

            '    Dim oJ = New JsonObject
            '    oJ.Add("userName", CISUser)
            '    oJ.Add("password", CISPwd)

            '    Dim s = oJ.ToString

            '    'AESCreds.data = EncryptAES(s, CISAPIKeyCrypt, CISAPIKeyAuth)
            '    'oCIS_API.APICredentialsValue = AESCreds

            'Else

            '    Dim creds As New CIS_API.UserCredentials
            '    CISUserEncrypted = Encrypt(CISKey, CISUser)
            '    CISPwdEncrypted = Encrypt(CISKey, CISPwd)
            '    creds.userName = CISUserEncrypted
            '    creds.password = CISPwdEncrypted
            '    oCIS_API.UserCredentialsValue = creds
            'End If



            Return oCIS_API

        Catch ex As Exception
            Dim ex1 As New Exception("Error in Init_CIS_API: " & ex.Message & " " & CIS_APIUrl)
            Throw ex1
        End Try

    End Function
    Public Sub GetOneConfigRec(ByVal sCode As String, ByRef sYN As String, ByRef sValue As String, oCompany As SAPbobsCOM.Company)
        Dim sSQL As String, rs As SAPbobsCOM.Recordset

        Try

            sYN = ""
            sValue = ""

            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            sSQL = "select ""U_OnOff"", ""U_Value"" from ""@JC1_CONFIG"" where ""Code"" = '" + sCode + "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount <= 0 Then
                Dim ex As New Exception("Missing @JC1_CONFIG record " & sCode)
                Throw ex
            End If

            sYN = rs.Fields.Item(0).Value
            sValue = rs.Fields.Item(1).Value.ToString.Trim

        Catch ex As Exception
            Dim ex1 As New Exception("GetOneConfigRec " & ex.Message)
            Throw ex1

        Finally

            System.Runtime.InteropServices.Marshal.ReleaseComObject(rs)
            rs = Nothing
            GC.Collect()

        End Try

    End Sub
    Public Function Init_CIS_API_SL() As CIS_API.CIS_API5
        Dim sYN, s As String
        Dim Msg As String = ""
        'Dim CISKey, CISUser, CISPwd, CIS_APIUrl As String
        Dim creds As New CIS_API.UserCredentials
        Dim AESCreds As New CIS_API.APICredentials
        'Dim CISUserEncrypted As String, CISPwdEncrypted As String, sTestUrl As String = "https://garyplattqb.cisuat2.com/webservices/cis_api5.asmx"
        Dim oJ As JsonObject, bSkip As Boolean
        'Dim oCompanyService As SAPbobsCOM.CompanyService
        'Dim oPathAdmin As SAPbobsCOM.PathAdmin, sValue As String

        ''FOR DES
        'Change web reference to cis_api4
        'Replace  CIS_API.CIS_API5 CIS_API.CIS_API4
        'Comment compile errors for API5
        'uncomment code for oCIS_API.UserCredentialsValue
        'Change CISAPIEncr to 2, cisapiurl in config to cis_api4.asmx

        ''For AES
        'Change web reference to cis_api5
        'Replace  CIS_API.CIS_API4 CIS_API.CIS_API5
        ''Comment compile errors for API5
        'AESCreds.data = EncryptAES(s, CISAPIKeyCrypt, CISAPIKeyAuth)
        'uncomment code for  AESCreds variables
        'Change ISAPIEncr to 1,cisapiurl in config to cis_api4.asmx
        Try

            oCIS_API = New CIS_API.CIS_API5
            oCIS_API.Url = CIS_APIUrl

            'bSkip = False
            'bSkip = True
            'If bSkip = False Then
            '    oCIS_API.Url = sTestUrl
            'End If

            oCIS_API = CISAPIHandleCreds(oCIS_API)

            'If CISAPIEncr = CISAPIEncrType.AES Then

            '    oJ = New JsonObject
            '    oJ.Add("userName", CISUser)
            '    oJ.Add("password", CISPwd)

            '    s = oJ.ToString

            '    'AESCreds.data = EncryptAES(s, CISAPIKeyCrypt, CISAPIKeyAuth)
            '    'oCIS_API.APICredentialsValue = AESCreds

            'Else

            '    CISUserEncrypted = Encrypt(CISKey, CISUser)
            '    CISPwdEncrypted = Encrypt(CISKey, CISPwd)
            '    creds.userName = CISUserEncrypted
            '    creds.password = CISPwdEncrypted
            '    oCIS_API.UserCredentialsValue = creds

            'End If

            Return oCIS_API

        Catch ex As Exception
            Dim ex1 As New Exception("Error in Init_CIS_API: " & ex.Message & " " & CIS_APIUrl)
            Throw ex1
        End Try

    End Function
    Public Function CISAPIHandleCreds(oCIS_API As CIS_API.CIS_API5) As CIS_API.CIS_API5
        Dim CISUserEncrypted As String, CISPwdEncrypted As String
        Dim oJ As JsonObject, s As String
        Dim creds As New CIS_API.UserCredentials
        Dim AESCreds As New CIS_API.APICredentials

        ''FOR DES
        'Change web reference to cis_api4
        'Replace  CIS_API.CIS_API5 CIS_API.CIS_API4
        'Comment compile errors for API5
        'uncomment code for oCIS_API.UserCredentialsValue
        'Change CISAPIEncr to 2, cisapiurl in config to cis_api4.asmx

        ''For AES
        'Change web reference to cis_api5
        'Replace  CIS_API.CIS_API4 CIS_API.CIS_API5
        ''Comment compile errors for API5
        'AESCreds.data = EncryptAES(s, CISAPIKeyCrypt, CISAPIKeyAuth)
        'uncomment code for  AESCreds variables
        'Change ISAPIEncr to 1,cisapiurl in config to cis_api4.asmx

        If CISAPIEncr = CISAPIEncrType.AES Then

            oJ = New JsonObject
            oJ.Add("userName", CISUser)
            oJ.Add("password", CISPwd)

            s = oJ.ToString

            AESCreds.data = EncryptAES(s, CISAPIKeyCrypt, CISAPIKeyAuth)
            oCIS_API.APICredentialsValue = AESCreds

        Else

            CISUserEncrypted = Encrypt(CISKey, CISUser)
            CISPwdEncrypted = Encrypt(CISKey, CISPwd)
            creds.userName = CISUserEncrypted
            creds.password = CISPwdEncrypted
            'oCIS_API.UserCredentialsValue = creds

        End If

        Return oCIS_API

    End Function
    Public Function GetCIS_Quote_SL(iQuote As Integer, ByRef oQuoteResponse As CIS_API.clsGetQuoteResponse, ByRef oQuotePackage As CIS_API.clsQuotePackage, ByRef oQuoteHeader As CIS_API.clsQuote, ByRef oQuoteProductList As CIS_API.clsProductList) As CIS_API.CIS_API5
        Dim sStr As String, optionList() As String
        Dim Msg As String = ""
        'Dim oClientFieldValues() As CIS_API.DictionaryEntry
        Dim options As New List(Of String)
        If sCompanyCustomized = "PLASTPRO" Then
            options.Add("LoadQuestionAnswerList")
            optionList = options.ToArray
        End If

        'Call the Web Service Here
        Try

            oQuoteResponse = oCIS_API.GetQuote(iQuote, optionList)
            If oQuoteResponse.success = True Then
                oQuotePackage = oQuoteResponse.quotePackage
                oQuoteHeader = oQuotePackage.quote
                oQuoteProductList = oQuotePackage.productList
                'oClientFieldValues = oQuoteHeader.ClientFieldValues()
                Return oCIS_API
            Else
                sStr = oQuoteResponse.message
                Dim ex1 As New Exception(sStr)
                Throw ex1
            End If

            Return oCIS_API

        Catch ex As Exception
            sStr = ex.Message
            Dim ex1 As New Exception("GetCIS_Quote Error! " & sStr)
            Throw ex1
        End Try



    End Function
    Private Function DoesOrderExist(ByVal QuoteNum As String, sQuoteID As String, ByRef sDocentry As String, ByRef oDocJS As Jayrock.Json.JsonObject, ByRef oDoc As SAPbobsCOM.Documents, bUpdate As Boolean, bB1Quote As Boolean) As Boolean

        Dim rs As SAPbobsCOM.Recordset, sSQL As String, iRet As Integer
        oDocJS = New Jayrock.Json.JsonObject

        sDocentry = ""

        If bServiceLayer = True Then

            Try
                If bOrdrDraft Then
                    oDocJS = GetDraftWithQuoteNum(QuoteNum, bB1Quote)
                Else
                    oDocJS = GetOrderWithQuoteNum(QuoteNum, bB1Quote)
                End If

            Catch ex As Exception
                Dim ex1 As New Exception("Error DoesOrderExist. Quote Number: " & QuoteNum & " " & ex.Message & ex.InnerException.StackTrace)
                Throw ex1
                Return False
            End Try

            If oDocJS Is Nothing Then
                oDocJS = New Jayrock.Json.JsonObject
                Return False
            End If


            sDocentry = oDocJS("DocEntry").ToString
            If oDocJS("U_JC1_CIS_Id") Is Nothing Then
                oDocJS("U_JC1_CIS_Id") = ""
            End If

            If bUpdate Then
                oDocJS = GetDocByID(sDocentry, bB1Quote)
                AddOrUpdateJSONField(oDocJS, bUpdate, "U_JC1_CIS_Id", sQuoteID)

            End If

            Return True

        Else

            'Use DIAPI

            If bOrdrDraft Then
                If bB1Quote = True Then
                    oDoc = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oQuotations)
                    sSQL = "Select ""DocEntry"", ""DocNum"", ""U_JC1_CIS_Id"" from ODRF where ""ObjType"" = '23' and ""U_JC1_CIS_Num"" = '" & QuoteNum & "' Order By ""DocEntry"" DESC"
                Else
                    oDoc = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)
                    sSQL = "Select ""DocEntry"", ""DocNum"", ""U_JC1_CIS_Id"" from ODRF where ""ObjType"" = '17' and ""U_JC1_CIS_Num"" = '" & QuoteNum & "' Order By ""DocEntry"" DESC"
                End If

            Else
                If bB1Quote = True Then
                    oDoc = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oQuotations)
                    sSQL = "Select ""DocEntry"", ""DocNum"", ""U_JC1_CIS_Id"" from OQUT where ""U_JC1_CIS_Num"" = '" & QuoteNum & "' Order By ""DocEntry"" DESC"
                Else
                    oDoc = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)
                    sSQL = "Select ""DocEntry"", ""DocNum"", ""U_JC1_CIS_Id"" from ORDR where ""U_JC1_CIS_Num"" = '" & QuoteNum & "' Order By ""DocEntry"" DESC"
                End If
            End If

            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            'sSQL = "Select ""DocEntry"", ""DocNum"" from ORDR where ""U_JC1_CIS_Id"" = '" & ID & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                'If bB1Quote = True Then
                '    oDoc = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oQuotations)
                'Else
                '    oDoc = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)
                'End If
                'sDocentry = oDoc.DocEntry
                'iRet = oDoc.GetByKey(sDocentry)
                'If iRet <> 0 Then
                '    Dim ex As New Exception("DoesOrderExist - B1 Document not found")
                '    Throw ex
                'End If

                'sB1QuoteID = rs.Fields.Item(2).Value
                oDoc.Browser.Recordset = rs
                oDoc.Browser.MoveFirst()

                oDocJS = New Jayrock.Json.JsonObject
                oDocJS.Add("DocNum", oDoc.DocNum)
                oDocJS.Add("DocumentStatus", oDoc.DocumentStatus.ToString)
                oDocJS.Add("U_JC1_CIS_Id", sQuoteID)
                oDocJS.Add("U_JC1_CIS_Num", oDoc.UserFields.Fields.Item("U_JC1_CIS_Num").Value)
                oDocJS.Add("U_JC1_Carton", oDoc.UserFields.Fields.Item("U_JC1_Carton").Value)
                oDocJS.Add("U_JC1_UniqID", oDoc.UserFields.Fields.Item("U_JC1_UniqID").Value)

                oDocJS.Add("Cancelled", oDoc.Cancelled.ToString)

                sDocentry = oDoc.DocEntry.ToString

                Return True
            Else
                oDoc = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)
                Return False
            End If

        End If

    End Function
    Public Function GetDraftWithQuoteNum(ByVal QuoteNum As String, bB1Quote As Boolean) As Jayrock.Json.JsonObject
        Dim oDocJS, jsObj As Jayrock.Json.JsonObject, jsArr As JsonArray, sCommand As String

        Try

            sCommand = "Drafts?"

            If bB1Quote = True Then
                sCommand &= "$filter=DocObjectCode eq 'oQuotes' and U_JC1_CIS_Num eq '"
            Else
                sCommand &= "$filter=DocObjectCode eq 'oOrders' and U_JC1_CIS_Num eq '"
            End If

            sCommand &= QuoteNum.Trim & "'&$select=DocEntry,DocNum,DocumentStatus,U_JC1_CIS_Id"
            jsObj = Get_PostJson("GET", sCommand)
            jsArr = jsObj("value")
            Try
                oDocJS = jsArr(0)
            Catch ex As Exception
                oDocJS = Nothing
            End Try


            Return oDocJS

        Catch ex As Exception
            Throw ex
        End Try

    End Function
    Public Function GetOrderWithQuoteNum(ByVal QuoteNum As String, bB1Quote As Boolean) As Jayrock.Json.JsonObject
        Dim oDocJS, jsObj As Jayrock.Json.JsonObject, jsArr As JsonArray, sCommand As String

        Try

            If bB1Quote = True Then
                sCommand = "Quotations?"
            Else
                sCommand = "Orders?"
            End If

            sCommand &= "$filter=U_JC1_CIS_Num eq '"
            If sCompanyCustomized = "ONRITE" Then
                sCommand &= QuoteNum.Trim & "'&$select=DocEntry,DocNum,DocumentStatus,U_JC1_CIS_Id,U_JC1_UniqID,U_JC1_Carton"
            Else
                sCommand &= QuoteNum.Trim & "'&$select=DocEntry,DocNum,DocumentStatus,U_JC1_CIS_Id"
            End If

            jsObj = Get_PostJson("GET", sCommand)
            jsArr = jsObj("value")
            Try
                oDocJS = jsArr(0)
            Catch ex As Exception
                oDocJS = Nothing
            End Try


            Return oDocJS

        Catch ex As Exception
            Dim ex1 As New Exception(ex.StackTrace)
            Throw ex1
        End Try

    End Function
    Public Function GetDocByID(ByVal Docentry As String, bB1Quote As Boolean) As Jayrock.Json.JsonObject
        Dim oDocJS As Jayrock.Json.JsonObject, jsArr As JsonArray, sCommand As String

        Try

            If bB1Quote = True Then
                sCommand = "Quotations(" & Docentry.Trim & ")"
            Else
                sCommand = "Orders(" & Docentry.Trim & ")"
            End If

            oDocJS = Get_PostJson("GET", sCommand)

            Return oDocJS

        Catch ex As Exception
            Throw ex
        End Try

    End Function
    Private Sub UpdateDocQuoteID(oDocJS As Jayrock.Json.JsonObject, oDoc As SAPbobsCOM.Documents, sQuoteID As String, bB1Quotes As Boolean)
        Dim iret, ierr As Integer, serr, s, sCommand, sBody As String, oJson, oBody As Jayrock.Json.JsonObject, iDocentry As Integer, dDocEntry As Double

        Try



            If bServiceLayer Then
                'Update B1 Order with QuoteID
                s = oDocJS("DocEntry").ToString
                iDocentry = CInt(s)

                oBody = New Jayrock.Json.JsonObject
                oBody.Add("U_JC1_CIS_Id", sQuoteID)
                sBody = oBody.ToString

                If bB1Quotes Then
                    sCommand = "Quotations(" & iDocentry.ToString & ")"
                Else
                    sCommand = "Orders(" & iDocentry.ToString & ")"
                End If

                oJson = Get_PostJson("PATCH", sCommand, sBody)

            Else

                'Update the user field

                oDoc.UserFields.Fields.Item("U_JC1_CIS_Id").Value = sQuoteID
                'Trace.WriteLine(s)
                iret = oDoc.Update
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
        Catch ex As Exception

        End Try

    End Sub
    Private Function ValidateCISCustomer(oQuoteHeader As CIS_API.clsQuote, ByRef oOCRD As SAPbobsCOM.BusinessPartners, oCIS_API As CIS_API.CIS_API5, ByRef jsBP As JsonObject) As Boolean
        Dim sCardCode As String, bFound, bFoundShipTo As Boolean, sShipToName As String, i As Integer
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, iRet, iErr As Integer, sErr, sCommand As String, oShipTo As CIS_API.clsShipTo
        Dim IDList() As Integer, oDealer As CIS_API.clsDealer, bShiptoFound As Boolean, jsBPAddresses As JsonArray, sName As String


        Try

            'First determine whether this is a dealer or a regular customer and get the CardCode from CIS
            If oQuoteHeader.DealerId = 1 Then
                sCardCode = oQuoteHeader.CustomerNumber.ToString.Trim
            Else
                bFound = CISDealerQuery(oCIS_API, oQuoteHeader.DealerId.ToString, oDealer, IDList, CIS_API.LocationField.ID)
                sCardCode = oDealer.AccountNumber.Trim
                If bFound = False Then
                    Dim ex1 As New Exception("Dealer Not found. ID: " & oQuoteHeader.DealerId.ToString)
                    Throw ex1
                End If
            End If

            'Is this a "quote specific" Ship to, i.e. a drop ship?

            bDropShip = False
            If bShipToCreate Then
                oShipTo = CISShipToQueryByID(oCIS_API, oQuoteHeader.ShipToId)

                Try
                    If IsNothing(oShipTo.SpecificQuoteId) Then
                        'Then this is regular ShipTo
                        'It must be validated
                    Else
                        'this is a quote specific ship to 
                        'The address will be populated to the sales order only
                        If oShipTo.SpecificQuoteId > 0 Then
                            bDropShip = True
                        End If
                    End If
                Catch
                    'no problem drop ship is false
                End Try

            End If

            If bServiceLayer = True Then

                'Look up the Customer in the Service Layer
                Try
                    sCommand = "BusinessPartners('" & sCardCode & "')"
                    jsBP = Get_PostJson("GET", sCommand)
                    If jsBP Is Nothing Then
                        GoTo InvalidCustomer
                    End If
                Catch ex1 As Exception
                    GoTo InvalidCustomer
                End Try
                If Not SkipShipTo Then
                    If Not bDropShip Then
                        'Validate the Shipto?
                        sShipToName = oQuoteHeader.ShipName.Trim
                        bShiptoFound = False
                        jsBPAddresses = jsBP("BPAddresses")
                        For Each jsAddr In jsBPAddresses
                            If jsAddr("AddressType") = "bo_ShipTo" Then
                                sName = jsAddr("AddressName")
                                If sName.Trim = sShipToName.Trim Then
                                    bShiptoFound = True
                                    Exit For
                                End If
                            End If
                        Next

                        If bShiptoFound = False Then
                            Dim ex1 As New Exception(" Shipto Address not found: Customer: " & sCardCode & " Shipto: " & sShipToName)
                            Throw ex1
                        End If
                    End If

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

                    'bFoundShipTo = FindOrCreateShipTo(oOCRD, oQuoteHeader)

                    jsBP = New JsonObject

                    jsBP("CardCode") = oOCRD.CardCode
                    jsBP("ContactPerson") = oOCRD.ContactPerson
                    jsBP("VatLiable") = oOCRD.VatLiable.ToString
                    jsBP("ShippingType") = oOCRD.ShippingType.ToString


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
            Dim ex As New Exception("Invalid Business One Customer: " & sCardCode & " Quote:  " & oQuoteHeader.QuoteNumberBase & " Customer: " & oQuoteHeader.CustomerName.ToString & " ")
            Throw ex

        Catch ex As Exception
            Dim ex1 As New Exception("ValidateCISCustomer: " & ex.Message)
            Throw ex1

        End Try

    End Function
    Private Sub UpdateOnriteFields(oOrdr As SAPbobsCOM.Documents, sQuoteID As String, oCIS_API As CIS_API.CIS_API5, oOCRD As SAPbobsCOM.BusinessPartners, oOrderJS As JsonObject, jsBP As JsonObject)
        Dim sCartonID, sConfirmation As String, sEmailFlag As String


        Try
            If bServiceLayer Then
                sCartonID = oOrderJS("U_JC1_Carton").ToString
                sConfirmation = oOrderJS("U_JC1_UniqID").ToString
                If IsNothing(jsBP("U_JC1_EmailConf")) Then
                    sEmailFlag = "no"
                Else
                    sEmailFlag = jsBP("U_JC1_EmailConf").ToString
                End If


            Else
                sCartonID = oOrdr.UserFields.Fields.Item("U_JC1_Carton").Value.ToString.Trim
                sConfirmation = oOrdr.UserFields.Fields.Item("U_JC1_UniqID").Value.ToString.Trim
                sEmailFlag = oOCRD.UserFields.Fields.Item("U_JC1_EmailConf").Value
            End If
        Catch ex As Exception
            Dim ex1 As New Exception(" -UpdateOnriteFields - B1 update failed " & ex.Message)
            Throw ex1
        End Try




        If sEmailFlag = "Y" Then
            sEmailFlag = "yes"
        Else
            sEmailFlag = "no"
        End If

        'If oCompany.CompanyName <> "SBOTESTUS" Then
        UpdateCISFields(sCartonID, sConfirmation, sQuoteID, sEmailFlag.ToString, oCIS_API)
        'End If



    End Sub


    Public Shared Sub UpdateCISFields(sCartonID As String, sConfirmationNumber As String, sQuoteID As String, sEmailFlag As String, oCIS_API As CIS_API.CIS_API5)
        Dim QuoteUpdateDataInputs As CIS_API.clsQuoteUpdateDataInputs
        Dim oClientFieldData(2) As CIS_API.DictionaryEntry
        Dim oEntry As CIS_API.DictionaryEntry, oResponse As CIS_API.clsUpdateQuoteDataResponse

        QuoteUpdateDataInputs = New CIS_API.clsQuoteUpdateDataInputs

        oEntry = New CIS_API.DictionaryEntry
        oEntry.Key = "cartonid"
        oEntry.Value = sCartonID
        oClientFieldData(0) = oEntry

        oEntry = New CIS_API.DictionaryEntry
        oEntry.Key = "confirmationnumber"
        oEntry.Value = sConfirmationNumber
        oClientFieldData(1) = oEntry

        oEntry = New CIS_API.DictionaryEntry
        oEntry.Key = "email"
        oEntry.Value = sEmailFlag
        oClientFieldData(2) = oEntry

        QuoteUpdateDataInputs.clientFieldData = oClientFieldData

        oResponse = oCIS_API.UpdateQuoteData(sQuoteID, QuoteUpdateDataInputs, Nothing)

        If oResponse.success <> True Then
            Dim ex As New Exception("UpdateCISFields Error: " & oResponse.message)
            Throw ex
        End If

    End Sub
    Public Function CISDealerQuery(oCIS_API As CIS_API.CIS_API5, sKey As String, ByRef oDealer As CIS_API.clsDealer, ByRef IDList() As Integer, Optional LocationField As CIS_API.LocationField = CIS_API.LocationField.ACCOUNTNUM) As Boolean
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CIS_API.clsLocationFilter
        Dim s As String
        Dim oqryResponse As CIS_API.clsDealerQueryResponse

        Try

            FilterList(0) = New CIS_API.clsLocationFilter
            FilterList(0).Field = LocationField
            FilterList(0).PredValue = sKey
            FilterList(0).Relation = CIS_API.QueryRelation.EQ
            qryInput.FilterList = FilterList
            oqryResponse = oCIS_API.QueryDealers(qryInput, Nothing)
            If oqryResponse.success = True Then
                If oqryResponse.NumberFound > 0 Then
                    Try
                        oDealer = oqryResponse.Dealers(0)
                    Catch
                    End Try
                    IDList = oqryResponse.DealerIDs
                Else
                    Return False
                End If
                Return True
            Else
                Dim ex As New Exception(oqryResponse.message)
                Throw ex
            End If


        Catch ex As Exception
            s = "CISDealerQuery " & ex.Message
            Dim ex1 As New Exception(s)
            Throw ex1

        End Try

    End Function
    Private Function FindOrCreateShipTo(oOCRD As SAPbobsCOM.BusinessPartners, oQuoteHeader As CIS_API.clsQuote) As Boolean
        Dim bFound As Boolean, sAddressName As String, i, iCount As Integer, bAdd As Boolean

        Try

            sAddressName = oQuoteHeader.ShipName.Trim
            'sAddressName = oQuoteHeader.ShipCompany



            If sAddressName.Trim = "" Then


            End If


            bAdd = True
            iCount = oOCRD.Addresses.Count
            If iCount = 1 Then
                oOCRD.Addresses.SetCurrentLine(0)
                If oOCRD.Addresses.AddressName.Trim = "" Then
                    bAdd = False
                End If
            End If

            ' SELECT T0."CardCode", T0."Address", T0."AdresType" FROM CRD1 T0 WHERE T0."AdresType"  = 'S' and T0."CardCode" = 'cTEST' and  T0."Address" = 'ShipTo'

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
    Private Function GetBPLId(sBranch As String, ByRef iBPLId As Integer, oCompany As SAPbobsCOM.Company) As Boolean
        Dim sSQL As String, rs As SAPbobsCOM.Recordset
        Dim sCommand As String, jsObj, jsItem As JsonObject, jsArr As JsonArray

        'This is messed up. It seems like brances are being stored in OBPL when the Branches Services gets data from OUBR!!!

        'How to assign an order to a branch in Code?????

        If bServiceLayer Then

            sCommand = "BranchesService_GetBranchList"
            jsObj = Get_PostJson("GET", sCommand)
            jsArr = jsObj("value")
            For Each jsItem In jsArr
                If sBranch = jsItem("Name") Then
                    'This will fail because code is not an integer
                    iBPLId = jsItem("Code")
                End If


            Next





        Else

            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            sSQL = "Select ""Code"" from OBPL where ""BPLName"" = '" & sBranch.Trim & "'"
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
        End If



    End Function
    Public Sub AddOrUpdateJSONField(oOrderJS As Jayrock.Json.JsonObject, bUpdate As Boolean, FieldName As String, Value As Jayrock.Json.JsonObject)
        Try

            If bUpdate Then
                Try
                    oOrderJS(FieldName) = Value
                Catch ex As Exception
                    'in case it does not exist then create it
                    oOrderJS.Add(FieldName, Value)
                End Try
            Else
                Try
                    oOrderJS.Add(FieldName, Value)
                Catch ex As Exception
                    oOrderJS(FieldName) = Value
                End Try

            End If

        Catch ex As Exception
            Dim ex1 As New Exception("AddOrUpdateJSONField: " & ex.Message)
            Throw ex1
        End Try

    End Sub
    Public Sub AddOrUpdateJSONField(oOrderJS As Jayrock.Json.JsonObject, bUpdate As Boolean, FieldName As String, Value As String)
        Try

            If bUpdate Then
                Try
                    oOrderJS(FieldName) = Value
                Catch ex As Exception
                    'in case it does not exist then create it
                    oOrderJS.Add(FieldName, Value)
                End Try
            Else
                Try
                    oOrderJS.Add(FieldName, Value)
                Catch ex As Exception
                    oOrderJS(FieldName) = Value
                End Try

            End If

        Catch ex As Exception
            Dim ex1 As New Exception("AddOrUpdateJSONField: " & ex.Message)
            Throw ex1
        End Try

    End Sub
    Private Sub OrdrCommonFieldsSL(oQuoteHeader As CIS_API.clsQuote, ByRef oOrderJS As Jayrock.Json.JsonObject, jsBP As JsonObject, bUpdate As Boolean, ByRef dDiscountPct As Double, sDocEntry As String, bB1Quote As Boolean)
        Dim oEntry As CIS_API.DictionaryEntry
        Dim sShipType, sTranspCode, sOrderType, sIntlDirect, sCartonID As String, iContactCode As Integer, dDiscountAmt, dOrderTotal As Double
        Dim arBytes As Byte(), sFileName As String, sFullPath, sReceivedDate As String, dtReceived As Date, sCurrency As String
        Dim oClientFieldValues() As CIS_API.DictionaryEntry, oClientFieldValue As CIS_API.DictionaryEntry, sB1_UFieldName As String
        Dim PostTaxAdjustments() As CIS_API.QuoteAdjustment, oPostTaxAdjustmentdValue As CIS_API.QuoteAdjustment
        Dim PreTaxAdjustments() As CIS_API.QuoteAdjustment, oPreTaxAdjustmentdValue As CIS_API.QuoteAdjustment
        Dim iSlsPerId As Integer, s, sReference, sRevStat As String, iPayterms As Integer
        Dim DocumentLines, DocumentSpecialLines As Jayrock.Json.JsonArray, dFreight As Double
        Dim DocumentAdditionalExpenses = New Jayrock.Json.JsonArray
        Dim OneExpenseLine As Jayrock.Json.JsonObject
        Dim sClientName As String, dtDocDueDate As Date
        Dim sBillCountry, sShipCountry, sAddress, sExpenseCode As String

        sClientName = ""
        oClientFieldValues = oQuoteHeader.ClientFieldValues
        PostTaxAdjustments = oQuoteHeader.PostTaxAdjustments
        PreTaxAdjustments = oQuoteHeader.PreTaxAdjustments

        bOneOffBillTo = False

        Try
            If bUpdate = False Then
                oOrderJS = New Jayrock.Json.JsonObject
            End If

            'oOrderJS.Add("CardCode", jsBP("CardCode"))
            AddOrUpdateJSONField(oOrderJS, bUpdate, "CardCode", jsBP("CardCode"))
            'oOrderJS.Add("U_JC1_CIS_Num", oQuoteHeader.QuoteNumberBase)
            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_CIS_Num", oQuoteHeader.QuoteNumberBase)
            'oOrderJS.Add("U_JC1_CIS_Id", oQuoteHeader.QuoteId.ToString)
            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_CIS_Id", oQuoteHeader.QuoteId.ToString)
            'oOrderJS.Add("DocDate", Now.ToString("yyyy-MM-dd"))
            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_ReqBy", oQuoteHeader.RequestedBy)

            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_CIS_RevNbr", oQuoteHeader.QuoteRevision.ToString)
            If oQuoteHeader.Status = CIS_API.QuoteStatus.SUPERCEDE Then
                sRevStat = "R"
            Else
                sRevStat = "S"
            End If
            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_CIS_RevStat", sRevStat)

            If UCase(sCompanyCustomized) = "ONRITE" Then
                If bUpdate = False Then
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "DocDueDate", Now.ToString("yyyy-MM-dd"))
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_CConfPrt", "N")
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_FConfPrt", "N")
                End If
            Else 'standard handling    
                If UCase(sCompanyCustomized) = "LECO" Then
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "DocDueDate", oQuoteHeader.ValidUntilDate.ToString("yyyy-MM-dd"))
                Else
                    dtDocDueDate = oQuoteHeader.DeliveryDueDate
                    If dtDocDueDate < Now.AddYears(-100) Then
                        dtDocDueDate = Now
                    End If
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "DocDueDate", dtDocDueDate.ToString("yyyy-MM-dd"))
                End If
                AddOrUpdateJSONField(oOrderJS, bUpdate, "Comments", Left(oQuoteHeader.Notes, 254))
            End If

            AddOrUpdateJSONField(oOrderJS, bUpdate, "Confirmed", SAPbobsCOM.BoYesNoEnum.tYES.ToString)

            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_QNOTES", oQuoteHeader.Notes1) '
            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_QNOTES2", oQuoteHeader.Notes2)

            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_ShortDesc", Left(oQuoteHeader.ShortDescription, 254))


            If SkipShipTo Then
                'do nothing
            ElseIf bDropShip Then
                oAddressExtension = New Jayrock.Json.JsonObject
                'Populate the sales order ship to address with blank. 
                AddOrUpdateJSONField(oOrderJS, bUpdate, "ShipToCode", "")

                'If sCompanyCustomized = "RAZ" Then
                sShipCountry = oQuoteHeader.ShipCountry
                If UCase(sShipCountry) = "US" Then
                    'sShipCountry = "USA"
                End If
                If sCompanyCustomized = "RAZ" Then
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "ShipToStreet", oQuoteHeader.ShipAddress1)
                    'AddOrUpdateJSONField(oAddressExtension, bUpdate, "ShipToStreetNo", oQuoteHeader.ShipAddress2)
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "ShipToBlock", oQuoteHeader.ShipAddress2)
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "ShipToBuilding", oQuoteHeader.ShipAddress3)
                Else
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "ShipToStreet", oQuoteHeader.ShipName)
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "ShipToStreetNo", oQuoteHeader.ShipAddress1)
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "ShipToBlock", oQuoteHeader.ShipAddress2)
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "ShipToBuilding", oQuoteHeader.ShipAddress3)

                End If
                AddOrUpdateJSONField(oAddressExtension, bUpdate, "U_JC1_CIS_IDS", oQuoteHeader.ShipName)
                AddOrUpdateJSONField(oAddressExtension, bUpdate, "ShipToCity", oQuoteHeader.ShipCity)
                AddOrUpdateJSONField(oAddressExtension, bUpdate, "ShipToState", oQuoteHeader.ShipState)
                AddOrUpdateJSONField(oAddressExtension, bUpdate, "ShipToZipCode", oQuoteHeader.ShipZipCode)
                AddOrUpdateJSONField(oAddressExtension, bUpdate, "ShipToCountry", sShipCountry)

                'Else
                'sAddress = oQuoteHeader.ShipName & CRLF & oQuoteHeader.ShipAddress1 & CRLF & oQuoteHeader.ShipAddress2 & CRLF & oQuoteHeader.ShipCity & ", " & oQuoteHeader.ShipState & "  " & oQuoteHeader.ShipZipCode & CRLF & sShipCountry
                'AddOrUpdateJSONField(oOrderJS, bUpdate, "Address2", sAddress)
                'End If

            Else
                'Just populate the code and use the address already in B1
                AddOrUpdateJSONField(oOrderJS, bUpdate, "ShipToCode", oQuoteHeader.ShipName)
            End If

            Try
                If oQuoteHeader.BillToId > 0 Then
                    bOneOffBillTo = True
                End If
            Catch ex As Exception
            End Try

            If bOneOffBillTo = True Then
                If oAddressExtension Is Nothing Then
                    oAddressExtension = New Jayrock.Json.JsonObject
                End If
                AddOrUpdateJSONField(oOrderJS, bUpdate, "PayToCode", "")
                sBillCountry = oQuoteHeader.BillCountry
                If UCase(sBillCountry) = "US" Then
                    'sBillCountry = "USA"
                End If


                If sCompanyCustomized = "RAZ" Then
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToStreet", oQuoteHeader.BillAddress1)
                    'AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToStreetNo", oQuoteHeader.BillAddress2) - not used by RAZ
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToBlock", oQuoteHeader.BillAddress2)
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToBuilding", oQuoteHeader.BillAddress3)
                Else
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToStreet", oQuoteHeader.BillAddress1)
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToStreetNo", oQuoteHeader.BillAddress2)
                    AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToBlock", oQuoteHeader.BillAddress3)
                    'AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToBuilding", oQuoteHeader.?)
                End If

                'AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToBuilding", oQuoteHeader.?)
                AddOrUpdateJSONField(oAddressExtension, bUpdate, "U_JC1_CIS_IDB", oQuoteHeader.BillName)
                AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToCity", oQuoteHeader.BillCity)
                AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToState", oQuoteHeader.BillState)
                AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToZipCode", oQuoteHeader.BillZipCode)
                AddOrUpdateJSONField(oAddressExtension, bUpdate, "BillToCountry", sBillCountry)
                'sAddress = oQuoteHeader.BillName & CRLF & oQuoteHeader.BillAddress1 & CRLF & oQuoteHeader.BillAddress2 & CRLF & oQuoteHeader.BillCity & ", " & oQuoteHeader.BillState & "  " & oQuoteHeader.BillZipCode & CRLF & sBillCountry
                'AddOrUpdateJSONField(oOrderJS, bUpdate, "Address", sAddress)
            Else
                'B1 will handle Default Billto 
            End If

            If Not IsNothing(oAddressExtension) Then

                AddOrUpdateJSONField(oOrderJS, bUpdate, "AddressExtension", oAddressExtension)

            End If

            AddOrUpdateJSONField(oOrderJS, bUpdate, "NumAtCard", oQuoteHeader.ReferenceNumber)
            If IsNumeric(sDfltBrch) Then
                AddOrUpdateJSONField(oOrderJS, bUpdate, "BPL_IDAssignedToInvoice", sDfltBrch)
            End If

            iSlsPerId = -1
            If UCase(sCompanyCustomized) = "RAZ" Or UCase(sCompanyCustomized) = "BOGEN" Then
                'RAZ/Bogen Customization 
                iSlsPerId = GetSalesRep(oQuoteHeader.SalesrepUserId, oCompany)
            Else
                If bSlsRepCk Then
                    'Look up CIS user to get B1 Sales rep id
                    If oQuoteHeader.SalesrepUserId = 0 Then
                        'just leave as -1
                    Else
                        iSlsPerId = GetSalesRep(oQuoteHeader.SalesrepUserId, oCompany)

                        'If IsNumeric(sReference) Then
                        '    CISUserQuery(oQuoteHeader.SalesrepUserId.ToString, sReference)

                        'End If

                        'If IsNumeric(sReference) Then
                        '    If CInt(sReference) = 0 Then
                        '        iSlsPerId = -1
                        '    Else

                        '    End If
                        '    iSlsPerId = CInt(sReference)
                        'Else
                        '    iSlsPerId = GetSalesRep(oQuoteHeader.SalesrepUserId, oCompany)
                        'End If
                        'iSlsPerId = GetSalesRep(oQuoteHeader.SalesrepUserId, oCompany)
                    End If
                End If
            End If

            If UCase(sCompanyCustomized) = "ONRITE" Then
                'Do nothing - skip slsper
            Else
                AddOrUpdateJSONField(oOrderJS, bUpdate, "SalesPersonCode", iSlsPerId) '
            End If



            'Currency
            Try
                sCurrency = CheckDollarCurrency(oQuoteHeader.CurrencyCode)
            Catch ex As Exception
                Try
                    sCurrency = GetB1CurrencyFromLocale(oQuoteHeader.CurrencyLocale, oCompany)
                Catch ex1 As Exception
                    sCurrency = ""
                End Try
            End Try
            If sCurrency.Trim <> "" Then
                AddOrUpdateJSONField(oOrderJS, bUpdate, "DocCurrency", sCurrency) '
            End If



            'set contact person to default
            Try
                iContactCode = GetContactPersonCode(jsBP("CardCode"), jsBP("ContactPerson"), jsBP)
            Catch ex As Exception
                iContactCode = 0
            End Try

            Try
                s = ""
                If Not IsNothing(oQuoteHeader.Contact) Then
                    If Not IsNothing(oQuoteHeader.Contact.ExternalReference1) Then
                        s = oQuoteHeader.Contact.ExternalReference1
                        If IsNumeric(s) Then
                            iContactCode = CInt(s)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "ContactPersonCode", iContactCode) '
                        Else
                            'Do nothing - just leave it blank
                        End If
                    End If
                End If


            Catch ex As Exception
                'Do nothing - just leave it blank
            End Try

            If iContactCode > 0 Then
                AddOrUpdateJSONField(oOrderJS, bUpdate, "ContactPersonCode", iContactCode)
            End If


            sShipType = ""
            sTranspCode = ""
            sReceivedDate = ""
            sOrderType = ""
            iPayterms = 0
            sIntlDirect = "N"
            For Each oClientFieldValue In oQuoteHeader.ClientFieldValues 'oClientFieldValues

                sB1_UFieldName = "U_" & oClientFieldValue.Key.ToString.Trim
                Try
                    CallByName(oOrderJS, sB1_UFieldName, CallType.Set, oClientFieldValue.Value)
                    '    oOrdr.UserFields.Fields.Item(sB1_UFieldName).Value = oClientFieldValue.Value
                Catch ex As Exception
                End Try


                Select Case oClientFieldValue.Key.ToString.Trim
                    Case "shippingtype"
                        sShipType = oClientFieldValue.Value
                    Case "ordertype"
                        sOrderType = oClientFieldValue.Value
                    Case "IntlDirect"
                        sIntlDirect = oClientFieldValue.Value
                        'Case "cartonid"
                        'sCartonID = oEntry.Value
                    Case "receiveddate"
                        sReceivedDate = oClientFieldValue.Value
                    Case "client"
                        sClientName = oClientFieldValue.Value
                        If sCompanyCustomized = "RAZ" Then
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_ClientName", sClientName) '
                        End If
                    Case "payterms"
                        Try
                            iPayterms = oClientFieldValue.Value
                        Catch
                            'Just leave as  0
                        End Try
                End Select

            Next

            If Not String.IsNullOrEmpty(sShipType.Trim) Then
                sTranspCode = GetTransportationCode(sShipType)
                If sTranspCode.Trim = "" Then
                    Dim ex As New Exception("CIS Shipping Type Not Found in Business One: " & sShipType)
                    Throw ex
                End If

            Else
                'Use the default from the customer
                sTranspCode = ""
                If IsNothing(jsBP("ShippingType")) Then
                    sShipType = ""
                Else
                    Try
                        sShipType = jsBP("ShippingType").ToString
                    Catch ex As Exception
                        sShipType = ""
                    End Try
                    If IsNumeric(sShipType) Then
                        If CInt(sShipType) > 0 Then
                            sTranspCode = sShipType
                        End If
                    Else
                        sTranspCode = ""
                    End If
                End If



            End If


            If IsNumeric(sTranspCode) Then
                If CInt(sTranspCode) > 0 Then
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "TransportationCode", sTranspCode) '
                End If
            End If

            If sReceivedDate.Trim <> "" Then
                Try
                    dtReceived = CDate(sReceivedDate)
                    sReceivedDate = dtReceived.ToString("yyyy-MM-dd")
                    'oOrderJS.Add("U_JC1_RcvdDt", sReceivedDate)
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_RcvdDt", sReceivedDate) '
                Catch ex As Exception
                    Dim ex1 As New Exception("Invalid Received Date on quote!")
                    Throw ex1
                End Try
            End If

            '"PaymentGroupCode"
            If iPayterms = 0 Then
                If sCompanyCustomized = "LECO" Then
                    Dim ex1 As New Exception("Invalid Payment Terms!")
                    Throw ex1
                End If
            Else
                AddOrUpdateJSONField(oOrderJS, bUpdate, "PaymentGroupCode", iPayterms.ToString)
            End If

            '




            dOrderTotal = oQuoteHeader.CustomerBasePriceNonTaxable + oQuoteHeader.CustomerBasePriceTaxable
            dDiscountAmt = 0
            If bPreTaxLineAdj = False Then
                If sCompanyCustomized = "LUXWALL" Then
                    dDiscountAmt = 0
                Else
                    dDiscountAmt = oQuoteHeader.PreTaxAdjustmentTotal * -1
                End If

            Else
                dDiscountAmt = 0
            End If

            If dDiscountAmt <> 0 Then
                dDiscountPct = dDiscountAmt / dOrderTotal
                dDiscountPct = Math.Round(dDiscountPct * 100, 6)

            Else
                dDiscountPct = 0
                'This will need to be handled if oQuoteHeader.CustomerDiscount <> 0
                'dDiscountPct = oQuoteHeader.CustomerDiscount - 100
                'May never happen

                'If dDiscountPct < 0 Then
                '    dDiscountPct = 0
                'End If

            End If

            If UCase(sCompanyCustomized) = "ONRITE" Then
                dCISHdrDiscountPct = dDiscountPct
                AddOrUpdateJSONField(oOrderJS, bUpdate, "DiscountPercent", 0) 'oOrderJS("DiscountPercent")
            Else
                AddOrUpdateJSONField(oOrderJS, bUpdate, "DiscountPercent", dDiscountPct) 'oOrderJS("DiscountPercent")
            End If




            If UCase(sCompanyCustomized) = "BOGEN" Then
                AddOrUpdateJSONField(oOrderJS, bUpdate, "U_V33_ORDR_TAKER", "CIS") '
                AddOrUpdateJSONField(oOrderJS, bUpdate, "U_V33_CSR_HOLD2", "Yes") '
                AddOrUpdateJSONField(oOrderJS, bUpdate, "U_V33_SO_TYPE", "Finished Goods") '
                AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_SO_CNTCT_TYPE", "CIS") '
                AddOrUpdateJSONField(oOrderJS, bUpdate, "Confirmed", BoYesNoEnum.tNO.ToString) '


                For Each oClientFieldValue In oClientFieldValues
                    Select Case oClientFieldValue.Key
                        Case "PurchaseOrder"
                            'oOrderJS("NumAtCard") = oClientFieldValue.Value
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "NumAtCard", oClientFieldValue.Value) '
                        Case "CustomerReference"
                            'oOrderJS.Add("U_V33_CUST_REF", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_V33_CUST_REF", oClientFieldValue.Value) '
                        Case "NCESSchoolID"
                            'oOrderJS.Add("U_BGN_ORD_SCH_ID", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_ID", oClientFieldValue.Value) '
                        Case "SchoolName"
                            'oOrderJS.Add("U_BGN_ORD_SCH_NM", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_NM", oClientFieldValue.Value) '
                        Case "StateSchoolID"
                            'oOrderJS.Add("U_BGN_ORD_SCH_STID", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_STID", oClientFieldValue.Value) '
                        Case "SchoolAddress1"
                            'oOrderJS.Add("U_BGN_ORD_SCH_ADDR1", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_ADDR1", oClientFieldValue.Value) '
                        Case "SchoolAddress2"
                            'oOrderJS.Add("U_BGN_ORD_SCH_ADDR2", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_ADDR2", oClientFieldValue.Value) '
                        Case "SchoolCity"
                            'oOrderJS.Add("U_BGN_ORD_SCH_CTY", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_CTY", oClientFieldValue.Value) '
                        Case "SchoolState"
                            'oOrderJS.Add("U_BGN_ORD_SCH_ST", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_ST", oClientFieldValue.Value) '
                        Case "SchoolPostalCode"
                            'oOrderJS.Add("U_BGN_ORD_SCH_ZIPCD", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_ZIPCD", oClientFieldValue.Value) '
                        Case "SchoolCounty"
                            'oOrderJS.Add("U_BGN_ORD_SCH_CNTY", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_CNTY", oClientFieldValue.Value) '
                        Case "SchoolCountry"
                            'oOrderJS.Add("U_BGN_ORD_SCH_CNTRY", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_CNTRY", oClientFieldValue.Value) '
                        Case "SchoolPhone"
                            'oOrderJS.Add("U_BGN_ORD_SCH_PHN_NUM", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_PHN_NUM", oClientFieldValue.Value) '
                        Case "SchoolContact"
                            'oOrderJS.Add("U_BGN_ORD_SCH_CONTACT", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_CONTACT", oClientFieldValue.Value) '
                        Case "SchoolDistrict"
                            'oOrderJS.Add("U_BGN_ORD_SCH_DIST_NM", oClientFieldValue.Value)
                            AddOrUpdateJSONField(oOrderJS, bUpdate, "U_BGN_ORD_SCH_DIST_NM", oClientFieldValue.Value) '
                    End Select

                Next



            ElseIf UCase(sCompanyCustomized) = "ONRITE" Then


                If bUpdate = False Then
                    'oOrderJS.Add("U_JC1_UniqID", GetUniqueID(sOrderType.Trim))
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_UniqID", GetUniqueID(sOrderType.Trim)) '
                    'oOrderJS.Add("U_JC1_OrdType", sOrderType)
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_OrdType", sOrderType) '
                    'oOrderJS.Add("U_CON_OrdKeyer", GetUserName(oQuoteHeader.QuoteCreatorUName))
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "U_CON_OrdKeyer", GetUserName(oQuoteHeader.QuoteCreatorUName)) '
                    'oOrderJS("Confirmed") = SAPbobsCOM.BoYesNoEnum.tNO.ToString
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "Confirmed", SAPbobsCOM.BoYesNoEnum.tNO.ToString) '
                End If


                If sShipType = "" Then
                    Dim ex As New Exception("Shipping Type Required")
                    Throw ex
                End If

                s = Left(oOrderJS("U_JC1_ShortDesc"), 30)
                AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_EndCust", s) '


                If Len(sIntlDirect) > 0 Then
                    sIntlDirect = Left(sIntlDirect, 1)
                Else
                    sIntlDirect = ""
                End If
                Try
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "U_JC1_IntlDirect", Left(sIntlDirect, 1)) '
                Catch ex As Exception

                End Try



                'oOrderJS.Add("PickRemark", Left(oQuoteHeader.Notes, 254))
                AddOrUpdateJSONField(oOrderJS, bUpdate, "PickRemark", Left(oQuoteHeader.Notes, 254)) '

                'oOrderJS.Add("U_CON_ShippingNt", oQuoteHeader.Notes & "'" & oQuoteHeader.Notes1)
                AddOrUpdateJSONField(oOrderJS, bUpdate, "U_CON_ShippingNt", oQuoteHeader.Notes & "'" & oQuoteHeader.Notes1) '

                'oOrderJS.Add("U_CON_Stock", "N")
                AddOrUpdateJSONField(oOrderJS, bUpdate, "U_CON_Stock", "N") '

                If oOrderJS("NumAtCard").TRIM = "" Then
                    'oOrderJS("NumAtCard") = "CUSTOM"
                    AddOrUpdateJSONField(oOrderJS, bUpdate, "NumAtCard", "CUSTOM") '
                End If

                'oOrderJS("DiscountPercent") = 0

            End If


            DocumentLines = New Jayrock.Json.JsonArray
            DocumentSpecialLines = New Jayrock.Json.JsonArray
            If bUpdate Then
                'null it out - will rebuild in processorderlinessl
                oOrderJS("DocumentLines") = DocumentLines
                oOrderJS("DocumentSpecialLines") = DocumentSpecialLines
                oOrderJS("DocumentAdditionalExpenses") = DocumentAdditionalExpenses
            Else
                oOrderJS.Add("DocumentLines", DocumentLines)
                oOrderJS.Add("DocumentSpecialLines", DocumentSpecialLines)
                oOrderJS.Add("DocumentAdditionalExpenses", DocumentAdditionalExpenses)
            End If

            'Freight

            sExpenseCode = "3"
            If sCompanyCustomized = "LUXWALL" Then
                sExpenseCode = "2"
            End If

            dFreight = 0
            For Each PostTaxAdjustment In PostTaxAdjustments
                If PostTaxAdjustment.Name = "Freight" Or PostTaxAdjustment.Name = "Freight Discount" Then
                    dFreight += PostTaxAdjustment.Amount
                End If
            Next
            If dFreight <> 0 Then
                OneExpenseLine = New Jayrock.Json.JsonObject
                OneExpenseLine.Add("ExpenseCode", sExpenseCode)
                OneExpenseLine.Add("LineGross", dFreight)
                OneExpenseLine.Add("DistributionMethod", "aedm_RowTotal")
                OneExpenseLine.Add("TaxLiable", "tNO")
                DocumentAdditionalExpenses.Add(OneExpenseLine)

            End If

            dFreight = 0
            For Each PreTaxAdjustment In PreTaxAdjustments
                If PreTaxAdjustment.Name = "Freight" Or PreTaxAdjustment.Name = "Freight Discount" Then
                    dFreight += PreTaxAdjustment.Amount
                End If
            Next
            If dFreight <> 0 Then
                OneExpenseLine = New Jayrock.Json.JsonObject
                OneExpenseLine.Add("ExpenseCode", sExpenseCode)
                OneExpenseLine.Add("LineGross", dFreight)
                OneExpenseLine.Add("DistributionMethod", "aedm_RowTotal")
                OneExpenseLine.Add("TaxLiable", "tYES")
                DocumentAdditionalExpenses.Add(OneExpenseLine)

            End If



        Catch ex As Exception
            Dim ex1 As New Exception("OrdrCommonFieldsSL: " & ex.Message & " Stacktrace: " & ex.StackTrace)
            Throw ex1

        End Try

    End Sub
    Public Function CISB1SalesmanQuery(SlpCode As String, ByRef iCisUser As Integer) As Boolean
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CIS_API.clsLocationFilter
        Dim s, FIRSTNAME, LASTNAME As String
        Dim oqryResponse As CIS_API.clsQuoteBuilderUserQueryResponse
        Dim oUser As CIS_API.clsQuoteBuilderUser
        Dim LocationField1, LocationField2 As CIS_API.LocationField
        Dim rs As SAPbobsCOM.Recordset, sSQL, SlpName As String, bLookupByName As Boolean


        LocationField1 = CIS_API.LocationField.REFERENCE
        iCisUser = 0

        Try
            If bSlsRepRef = True Then

                FilterList(0) = New CIS_API.clsLocationFilter
                FilterList(0).Field = LocationField1
                FilterList(0).PredValue = SlpCode
                FilterList(0).Relation = CIS_API.QueryRelation.EQ
                '
                qryInput.FilterList = FilterList
                oqryResponse = oCIS_API.QueryQuoteBuilderUsers(qryInput, Nothing)
                If oqryResponse.success = True Then
                    If oqryResponse.NumberFound > 0 Then
                        Try
                            oUser = oqryResponse.Users(0)
                            iCisUser = oUser.UserID
                            Return True
                        Catch ex1 As Exception
                            Throw ex1
                        End Try
                    Else
                        'look up by Name
                    End If
                Else
                    'The query failed so throw error
                    Dim ex1 As New Exception(" CIS Error:" & oqryResponse.message)
                    Throw ex1

                End If

            End If


            'Lookup by Name
            rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)
            sSQL = "Select ""SlpName""  from OSLP where""SlpCode"" = '" & SlpCode & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                'Try to look up default sales rep in CIS by Name
                SlpName = rs.Fields.Item(0).Value
                iCisUser = CISUserIDByNameQuery(SlpName)
                If iCisUser = 0 Then
                    Dim ex1 As New Exception(" CIS Sales User Not Found " & SlpName)
                    Throw ex1
                Else
                    Return True
                End If
            Else
                'Should not happen - sales user should always exist in B1
                Dim ex1 As New Exception("B1 Sales User not in B1 ")
                Throw ex1
            End If



        Catch ex As Exception
            s = "CISB1SalesmanQuery. Sales Rep  B1 ID: " & SlpCode & " " & ex.Message
            Dim ex1 As New Exception(s)
            Throw ex1

        End Try

    End Function
    Public Function CISUserQuery(sKey As String, ByRef iCisUser As Integer) As Boolean
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CIS_API.clsLocationFilter
        Dim s, FIRSTNAME, LASTNAME, aName() As String
        Dim oqryResponse As CIS_API.clsQuoteBuilderUserQueryResponse
        Dim oUser As CIS_API.clsQuoteBuilderUser
        Dim LocationField1, LocationField2 As CIS_API.LocationField


        LocationField1 = CIS_API.LocationField.FIRSTNAME
        LocationField2 = CIS_API.LocationField.LASTNAME
        iCisUser = 0
        FIRSTNAME = ""
        LASTNAME = ""

        Try

            aName = sKey.Split(" ")
            Try
                FIRSTNAME = aName(0)
                FIRSTNAME = FIRSTNAME.Trim
            Catch
            End Try
            Try
                LASTNAME = aName(1)
                LASTNAME = LASTNAME.Trim
            Catch
            End Try
            Try
                LASTNAME = LASTNAME & " " & aName(2)
                LASTNAME = LASTNAME.Trim
            Catch
            End Try



            FilterList(0) = New CIS_API.clsLocationFilter
            FilterList(0).Field = LocationField1
            FilterList(0).PredValue = FIRSTNAME
            FilterList(0).Relation = CIS_API.QueryRelation.EQ
            '
            If LASTNAME.Trim <> "" Then
                ReDim Preserve FilterList(1)
                FilterList(1) = New CIS_API.clsLocationFilter
                FilterList(1).Field = LocationField2
                FilterList(1).PredValue = LASTNAME
                FilterList(1).Relation = CIS_API.QueryRelation.EQ
            End If

            '
            qryInput.FilterList = FilterList
            oqryResponse = oCIS_API.QueryQuoteBuilderUsers(qryInput, Nothing)
            If oqryResponse.success = True Then
                If oqryResponse.NumberFound > 0 Then
                    Try
                        oUser = oqryResponse.Users(0)
                        iCisUser = oUser.UserID
                        Return True
                    Catch ex1 As Exception
                        Throw ex1
                    End Try
                Else
                    If bSlsRepCk Then
                        Dim ex As New Exception("CIS User not found!")
                        Throw ex
                    Else
                        iCisUser = 0
                        Return False
                    End If

                End If
                Return True
            Else
                Dim ex As New Exception(oqryResponse.message)
                Throw ex
            End If


        Catch ex As Exception
            s = "CISUserQuery. Sales Rep: " & sKey & " " & ex.Message
            Dim ex1 As New Exception(s)
            Throw ex1

        End Try

    End Function
    Public Function CISUserIDByNameQuery(B1UserName As String) As Integer
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CIS_API.clsLocationFilter
        Dim s, FIRSTNAME, LASTNAME As String, iCISKey As Integer
        Dim oqryResponse As CIS_API.clsQuoteBuilderUserQueryResponse
        Dim oUser As CIS_API.clsQuoteBuilderUser
        Dim FirstNameField As CIS_API.LocationField
        Dim LastNameField As CIS_API.LocationField, NameArray() As String

        FirstNameField = CIS_API.LocationField.FIRSTNAME
        LastNameField = CIS_API.LocationField.LASTNAME
        FIRSTNAME = ""
        LASTNAME = ""

        NameArray = B1UserName.Split(" ")
        For i As Integer = 0 To NameArray.Length - 1
            If i = 0 Then
                FIRSTNAME = NameArray(i)
                FilterList(0) = New CIS_API.clsLocationFilter
                FilterList(0).Field = FirstNameField
                FilterList(0).PredValue = FIRSTNAME
                FilterList(0).Relation = CIS_API.QueryRelation.EQ
            ElseIf i = 1 Then
                ReDim Preserve FilterList(1)
                LASTNAME = NameArray(i)
                FilterList(1) = New CIS_API.clsLocationFilter
                FilterList(1).Field = LastNameField
                FilterList(1).PredValue = LASTNAME
                FilterList(1).Relation = CIS_API.QueryRelation.EQ
            ElseIf i > 1 Then
                s = " " & NameArray(i)
                LASTNAME &= s
                FilterList(1).PredValue = LASTNAME
            End If
        Next

        Try

            qryInput.FilterList = FilterList
            oqryResponse = oCIS_API.QueryQuoteBuilderUsers(qryInput, Nothing)
            If oqryResponse.success = True Then
                If oqryResponse.NumberFound > 0 Then
                    Try
                        oUser = oqryResponse.Users(0)
                        iCISKey = CInt(oUser.UserID.ToString)
                        Return iCISKey
                    Catch ex1 As Exception
                        Return 0
                        'Throw ex1
                    End Try
                Else
                    Return 0
                    'Dim ex As New Exception("CIS User not found!")
                    'Throw ex
                End If
            Else
                Return 0
                'Dim ex As New Exception(oqryResponse.message)
                'Throw ex
            End If


        Catch ex As Exception
            s = "CISUserNameQuery. User: " & B1UserName & " " & ex.Message
            Dim ex1 As New Exception(s)
            Return 0
            'Throw ex1

        End Try

    End Function
    Public Function CISUserQuery(sCISKey As String, ByRef sB1Key As String) As String
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CIS_API.clsLocationFilter
        Dim s, sName, FIRSTNAME, LASTNAME As String
        Dim oqryResponse As CIS_API.clsQuoteBuilderUserQueryResponse
        Dim oUser As CIS_API.clsQuoteBuilderUser
        Dim LocationField1 As CIS_API.LocationField

        LocationField1 = CIS_API.LocationField.ID

        Try


            FilterList(0) = New CIS_API.clsLocationFilter
            FilterList(0).Field = LocationField1
            FilterList(0).PredValue = sCISKey
            FilterList(0).Relation = CIS_API.QueryRelation.EQ
            '
            '
            qryInput.FilterList = FilterList
            oqryResponse = oCIS_API.QueryQuoteBuilderUsers(qryInput, Nothing)
            If oqryResponse.success = True Then
                If oqryResponse.NumberFound > 0 Then
                    Try
                        oUser = oqryResponse.Users(0)
                        FIRSTNAME = oUser.FirstName
                        LASTNAME = oUser.LastName
                        sB1Key = oUser.Reference
                        sName = FIRSTNAME & " " & LASTNAME
                        Return sName

                    Catch ex1 As Exception
                        Throw ex1
                    End Try
                Else
                    Dim ex As New Exception("CIS User not found!")
                    Throw ex
                End If
            Else
                Dim ex As New Exception(oqryResponse.message)
                Throw ex
            End If


        Catch ex As Exception
            s = "CISUserNameQuery. User: " & sCISKey & ex.Message
            Dim ex1 As New Exception(s)
            Return ""
            'Throw ex1

        End Try

    End Function

    Public Function GetAlternatePriceTotals(oCompany As SAPbobsCOM.Company, sItemList As String, ByRef dTotal1 As Double, ByRef dTotal2 As Double, ByRef dTotal3 As Double, ByRef ErrMsg As String) As Boolean
        Dim arItems(), arLists(), arOneItem() As String, i, j As Integer
        Dim sItemCode, sListName As String, dQty, dUnitPrice, dExtendedPrice, dTotPrice As Double
        Dim rs As SAPbobsCOM.Recordset, sSQL, s As String

        Try
            rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)

            sListName = ""
            sItemCode = ""

            sSQL = "Select ""U_Value"" from ""@JC1_CONFIG"" Where ""Code"" = 'AltPrLst'"
            rs.DoQuery(sSQL)
            If rs.RecordCount < 1 Then
                ErrMsg = "CIS Configuration missing: AltPrLst"
                Return False
            End If
            sAltPrLst = rs.Fields.Item(0).Value.ToString.Trim
            arLists = sAltPrLst.Split(";")
            arItems = sItemList.Split(";")
            '
            ';ItemId:SIG110 X630;Quantity:1;ItemId:SIG201 X630;Quantity:1;ItemId:TL0625 X630;Quantity:1

            'For Isolite - ;ItemId:ITEM: RL_SERIES;Quantity:1;ItemId:ITEM: RL_OP_USA-US;Quantity:1


            For i = 0 To arLists.Length - 1
                sListName = arLists(i).Trim
                dTotPrice = 0

                'Process the items
                For j = 1 To arItems.Length - 1 Step 2

                    ParseItemList(arItems, j, sItemCode, dQty)

                    dUnitPrice = GetPriceByListName(oCompany, sListName, sItemCode)
                    dExtendedPrice = dQty * dUnitPrice
                    dTotPrice = dTotPrice + dExtendedPrice
                Next

                dTotPrice = Math.Round(dTotPrice, 2)

                Select Case i
                    Case 0
                        dTotal1 = dTotPrice
                    Case 1
                        dTotal2 = dTotPrice
                    Case 2
                        dTotal3 = dTotPrice
                End Select

            Next

            Return True

        Catch ex As Exception

            ErrMsg = ex.Message
            Return False

        End Try

    End Function
    Public Function GetPriceListName(oCompany As SAPbobsCOM.Company, sPricelist As String) As String
        Dim sSQL, sListName As String, rs As SAPbobsCOM.Recordset

        sListName = ""
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = " SELECT T0.""ListName"" FROM OPLN T0 WHERE T0.""ListNum"" = '" & sPricelist.Trim & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount < 1 Then
            Dim ex As New Exception("GetPriceListName - Price List/Item Not Found! " & sPricelist.Trim)
            Throw ex
        Else
            sListName = rs.Fields.Item(0).Value
            Return sListName
        End If

    End Function
    Public Function GetPriceByListName(oCompany As SAPbobsCOM.Company, sPricelist As String, sItemCode As String) As Double
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, dPrice As Double

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = " select T1.""Price""  from OPLN T0"
        sSQL &= " inner join ITM1 T1 on T1.""PriceList"" = t0.""ListNum"" "
        sSQL &= " Where T1.""ItemCode"" = '" & sItemCode.Trim & "'"
        sSQL &= " and T0.""ListName"" = '" & sPricelist.Trim & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount < 1 Then
            Dim ex As New Exception("Price List/Item Not Found! " & sPricelist.Trim & " " & sItemCode.Trim)
            Throw ex
        Else
            dPrice = rs.Fields.Item(0).Value
            Return dPrice
        End If

    End Function
    Private Function GetContactPersonCode(sCardCode As String, sContactName As String, Optional jsBP As JsonObject = Nothing) As Integer
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sErrorMsg, s As String, iCode As Integer, sName As String
        Dim jsArr As JsonArray, jsItem, jsArrayItem As JsonObject


        Try

            iCode = -1

            If bServiceLayer Then

                If Not IsNothing(jsBP) Then
                    '''!!!This is not working???


                    jsArr = jsBP("ContactEmployees")
                    s = jsArr.ToString

                    For Each jsItem In jsArr
                        If jsItem("Name") = sContactName Then
                            iCode = jsItem("InternalCode").ToString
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
    Public Function CopyCIS_Configuration(oCompany As SAPbobsCOM.Company, sCID As String, sNewCID As String, ByRef oCopyResponse As CIS_API.clsCopyConfigurationResponse) As CIS_API.CIS_API5
        Dim sStr As String
        Dim Msg As String = ""

        Try

            oCIS_API = Init_CIS_API(oCompany)

            oCopyResponse = oCIS_API.CopyConfiguration(sCID, sNewCID, Nothing)

            If oCopyResponse.success = True Then
                Return oCIS_API
            Else
                sStr = oCopyResponse.message
                Dim ex1 As New Exception(sStr)
                Throw ex1
            End If

        Catch ex As Exception
            sStr = ex.Message
            Dim ex1 As New Exception("CopyCIS_Configuration Error! " & sStr)
            Throw ex1
        End Try

    End Function
    Public Function GetCIS_Configuration(oCompany As SAPbobsCOM.Company, sCID As String, ByRef oConfigResponse As CIS_API.clsGetProductListResponse) As CIS_API.CIS_API5
        Dim sStr, optionList() As String
        Dim Msg As String = ""
        Dim options As New List(Of String)
        Dim questionListResponse As CIS_API.clsGetQuestionListResponse


        Try

            If IsNothing(oCompany) Then
                'Do Nothing - oCIS_API is already initialized
            Else
                oCIS_API = Init_CIS_API(oCompany)

            End If

            oConfigResponse = oCIS_API.GetConfigProductList(sCID, Nothing)


            If oConfigResponse.success = True Then


                Return oCIS_API
            Else
                sStr = oConfigResponse.message
                Dim ex1 As New Exception(sStr)
                Throw ex1
            End If

        Catch ex As Exception
            sStr = ex.Message
            Dim ex1 As New Exception("GetCIS_Configuration Error! " & sStr)
            Throw ex1
        End Try

    End Function
    Public Function UpdateItemPriceSL(sItemCode As String, sPriceList As String, dPrice As Double) As Boolean
        'Simple update of one price list
        Dim jsOITM, jsItemPrice, oJson As JsonObject, ItemPrices As JsonArray

        Try
            '
            'PUT the new ITEM for price udpdate
            jsOITM = New JsonObject
            ItemPrices = New JsonArray
            jsItemPrice = New JsonObject
            jsItemPrice("PriceList") = sPriceList
            jsItemPrice("Price") = dPrice
            ItemPrices.Add(jsItemPrice)
            jsOITM("ItemPrices") = ItemPrices
            oJson = Get_PostJson("PATCH", "Items('" & sItemCode & "')", jsOITM.ToString)


        Catch ex As Exception
            'Do nothing - no price to update - fix bom price in configuration
        End Try
    End Function
    Public Sub UpdateItemPrice(sItemCode As String, sPriceList As String, dPrice As Double, oCompany As SAPbobsCOM.Company, sCardCode As String)
        Dim oOITM As SAPbobsCOM.Items, bFound As Boolean, i, ierr, iret As Integer, serr, s As String
        Dim oOCRD As SAPbobsCOM.BusinessPartners, bUpdateCustomerPriceList As Boolean
        Dim dBasePrice, dFactor, dCalcPrice As Double, iBasePriceList As Integer, msg As String, iCustomerPriceList As Integer


        Try

            msg = "1.0"

            If sPriceList.Trim = "" Then
                Exit Sub
            End If

            If sPriceList.Trim = "-1" Then
                bUpdateCustomerPriceList = True
            Else
                bUpdateCustomerPriceList = False
            End If


            oOCRD = oCompany.GetBusinessObject(BoObjectTypes.oBusinessPartners)
            oOCRD.GetByKey(sCardCode)
            sPriceList = oOCRD.PriceListNum.ToString
            iCustomerPriceList = oOCRD.PriceListNum
            sPriceList = iCustomerPriceList.ToString


            oOITM = oCompany.GetBusinessObject(BoObjectTypes.oItems)

            msg = "1.2"

            bFound = oOITM.GetByKey(sItemCode)
            'JC1-2023-03-22-15-43-16-573-1

            If bFound = False Then
                Dim ex1 As New Exception("UpdateItemPrice Item not found: " & sItemCode)
                Throw ex1
            End If

            msg = "1.3"

            'Get the factor and compute base price
            bFound = False
            For i = 0 To oOITM.PriceList.Count - 1
                oOITM.PriceList.SetCurrentLine(i)
                If oOITM.PriceList.PriceList = sPriceList Then

                    dFactor = oOITM.PriceList.Factor
                    iBasePriceList = oOITM.PriceList.BasePriceList
                    dBasePrice = Math.Round(dPrice / dFactor, 8)
                    bFound = True
                    Exit For

                End If
            Next

            msg = "1.4"

            If bFound = False Then
                Dim ex1 As New Exception("Customer Price list not found. Item: " & sItemCode & " List: " & sPriceList)
                Throw ex1
            End If

            msg = "1.5"

            Dim iPriceListToUpdate As Integer, dPriceToUpdate As Double
            If bUpdateCustomerPriceList Then
                iPriceListToUpdate = iCustomerPriceList
                dPriceToUpdate = dPrice
            Else
                iPriceListToUpdate = iBasePriceList
                dPriceToUpdate = dBasePrice
            End If

            bFound = False
            For i = 0 To oOITM.PriceList.Count - 1
                oOITM.PriceList.SetCurrentLine(i)
                If oOITM.PriceList.PriceList = iPriceListToUpdate Then
                    oOITM.PriceList.Price = dPriceToUpdate
                    bFound = True
                    Exit For
                End If
            Next

            msg = "1.6"

            If bFound = False Then
                Dim ex1 As New Exception("Base Price list not found. Item: " & sItemCode & " List: " & iBasePriceList.ToString)
                Throw ex1
            End If

            msg = "1.7"

            iret = oOITM.Update()
            If iret <> 0 Then
                oCompany.GetLastError(ierr, serr)
                Dim ex1 As New Exception("B1 Error: " & serr)
                Throw ex1
            End If

        Catch ex As Exception

            Dim ex2 As New Exception("UpdateItemPrice: " & ex.Message & " | " & ex.StackTrace & " msg: " & msg)

        End Try


    End Sub
    Public Function UpdateVndPrices(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal obj As Jayrock.Json.JsonObject) As String
        '(sItem As String, sPriceList As String, dPrice As Double, smartpartarray As JsonArray, sFirstItemCode As String)
        Dim iRet, iErr As Integer, sErr As String, iPriceList, sMsg As String, dLineTot, dItemPrice As Double
        Dim smartpartobject, newpriceobject, pricelistobject, bpObject, itemObject As JsonObject, smartpartarray, pricearray, newpricearray, pricelistarray As JsonArray
        Dim oCombo As SAPbouiCOM.ComboBox, rs As SAPbobsCOM.Recordset, sSQL, sCardCode, sListNum
        Dim sItemCode, sfirstItemCode, sPriceList, sPrice, sCommand, s As String, sComponentItem, sDate As String
        Dim objparameters As JsonObject, jsResponse, jsList As JsonObject, sTotalPrice As String, dTotalPrice As Double

        Try
            'e.g. {"parameters":{"itemCode":"SEG2-S3", "priceList":"5", "price":"1650","smartpartarray":[{"ItemCode":"SEG2-SEGMENT","Value":"SEG2","Category":"SERIES","Quantity":1},{"ItemCode":"SEG3","Value":"S3","Category":"Test1","Quantity":1}],"firstItemCode":"SEG2"}}
            objparameters = obj("parameters")
            sItemCode = objparameters("itemCode")
            sPriceList = objparameters("priceList")
            sPrice = objparameters("price")
            smartpartarray = objparameters("smartpartarray")
            sfirstItemCode = objparameters("firstItemCode")

            Try
                iPriceList = CInt(sPriceList)
            Catch ex As Exception
                Throw ex
            End Try

            newpricearray = New JsonArray
            newpriceobject = New JsonObject


            ''1. Update the item with the current sales price for the given price list
            newpriceobject = New JsonObject
            newpriceobject("PriceList") = iPriceList.ToString
            newpriceobject("Price") = sPrice
            newpricearray.Add(newpriceobject)

            ''2. Get all the automatic price lists and update (Update all the sales price lists)
            sCommand = "PriceLists?$select=PriceListNo&$filter=U_JC1_AutoPrice eq 'Y'"
            jsResponse = Get_PostJson("GET", sCommand)
            pricearray = jsResponse("value")
            For i = 0 To pricearray.Count - 1
                pricelistobject = pricearray(i)
                sListNum = pricelistobject("PriceListNo").ToString
                dTotalPrice = TallyOnePriceAPI(smartpartarray, sListNum)
                '
                newpriceobject = New JsonObject
                newpriceobject("PriceList") = sListNum
                s = dTotalPrice.ToString
                newpriceobject("Price") = s
                newpricearray.Add(newpriceobject)

            Next

            '3 Finally - calc the vendors prices and update
            sCommand = "$crossjoin(BusinessPartners,AlternateCatNum)?$expand=BusinessPartners($select=PriceListNum)&$filter=BusinessPartners/CardCode "
            sCommand &= " eq AlternateCatNum/CardCode  "
            sCommand &= " and AlternateCatNum/ItemCode eq '" & sfirstItemCode & "'"

            jsResponse = Get_PostJson("GET", sCommand)
            pricearray = jsResponse("value")
            For Each pricelistobject In pricearray
                bpObject = pricelistobject("BusinessPartners")
                sListNum = bpObject("PriceListNum").ToString
                dTotalPrice = TallyOnePriceAPI(smartpartarray, sListNum)
                '
                newpriceobject = New JsonObject
                newpriceobject("PriceList") = sListNum
                newpriceobject("Price") = dTotalPrice.ToString
                newpricearray.Add(newpriceobject)

            Next

            'Patch the Item
            itemObject = New JsonObject
            itemObject("ItemCode") = sItemCode
            itemObject("ItemPrices") = newpricearray
            sCommand = "Items('" & sItemCode & "')"


            jsResponse = Get_PostJson("PATCH", sCommand, itemObject.ToString)


            Return "Prices Updated :" & sItemCode

        Catch ex As Exception
            sMsg = "UpdateVndPrices - Error Updating Prices: " & ex.Message & " " & ex.StackTrace
            Dim ex1 As New Exception(sMsg)
            Throw ex1
        End Try

    End Function
    Private Function TallyOnePriceAPI(smartpartarray As JsonArray, sListNum As String) As Double
        Dim smartpartobject As JsonObject, sComponentItem, sValue, sItemPrice As String
        Dim dQuantity As Double
        Dim rtnParams As SAPbobsCOM.ItemPriceReturnParams
        Dim rs As SAPbobsCOM.Recordset, dLineTot, dItemPrice As Double, iListNum As Integer
        Dim params As SAPbobsCOM.ItemPriceParams
        Dim dTotal As Double, jsResponse As JsonObject
        Dim ItemParamObject, ItemParams As Jayrock.Json.JsonObject
        Dim dDate As Date

        dDate = Now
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
            dQuantity = CDbl(smartpartobject("Quantity").ToString)

            ItemParamObject = New Jayrock.Json.JsonObject
            ItemParams = New Jayrock.Json.JsonObject
            ItemParams("ItemCode") = sComponentItem
            ItemParams("Date") = dDate.ToString("yyyyMMdd")
            'ItemParams("Currency") = 
            'ItemPriceParams.UoMEntry = "" 'if different from Inventory UOM and available
            ItemParams("UoMQuantity") = dQuantity.ToString 'This will discount by the quantity/price break if any
            'ItemPriceParams.InventoryQuantity = Quantity this bill cause quantity to be muliplied by price
            ItemParams("PriceList") = sListNum 'non-zero price list will overwrite customer default price list
            ItemParamObject("ItemPriceParams") = ItemParams
            jsResponse = Get_PostJson("POST", "CompanyService_GetItemPrice", ItemParamObject.ToString)
            sItemPrice = jsResponse("Price").ToString

            dItemPrice = CDbl(sItemPrice)
            dLineTot = dItemPrice * dQuantity
            dTotal = dTotal + dLineTot


            'CompanyService_GetItemPrice

            ''look up the price in the Vendors PriceList 
            'params = oCompany.GetCompanyService.GetDataInterface(SAPbobsCOM.CompanyServiceDataInterfaces.csdiItemPriceParams)
            ''params.CardCode = sCardCode
            'params.PriceList = iListNum
            'params.ItemCode = sComponentItem
            ''params.UoMEntry = 1
            ''params.UoMQuantity = dQuantity
            'params.InventoryQuantity = dQuantity
            ''sDate = Now.ToString("yyyy-MM-dd")
            'params.Date = Now
            ''params.PriceList = sListNum
            ''
            'rtnParams = oCompany.GetCompanyService.GetDataInterface(SAPbobsCOM.CompanyServiceDataInterfaces.csdiItemPriceReturnParams)
            'rtnParams = oCompany.GetCompanyService().GetItemPrice(params)


        Next

        Return dTotal

        'Update the price list for the item.
        'UpdateOnePriceList(oItem, iListNum, dTotal)
    End Function
    Private Function GetTransportationCode(sName As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sCode As String

        sCode = ""
        Try

            If bServiceLayer Then
                sCode = GetBusinessShippingCode(sName)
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
    Public Function loginPFApi(sPFDetails As String, slCreds As Dictionary(Of String, String)) As JsonObject
        Dim sCommand, sPFCreds(), sOneConfig, sOneSplit(), sUrl As String
        Dim jPFCreds As JsonObject, jsObj As JsonObject

        'already logged on to the service layer
        'Get the process force details render as a json object.
        jPFCreds = New JsonObject
        sPFCreds = sPFDetails.Split(";")
        Dim pfCreds = New Dictionary(Of String, String)
        For i = 0 To sPFCreds.Length - 1
            sOneConfig = sPFCreds(i)
            sOneSplit = sOneConfig.Split("=")
            If sOneSplit(0) = "url" Then
                sUrl = sOneSplit(1)
            Else
                jPFCreds(sOneSplit(0)) = sOneSplit(1)
            End If

        Next


        strPFServiceURL = sUrl
        'add the B1 credentials from slCreds
        jPFCreds("CompanySchema") = slCreds("SAPDBName")
        jPFCreds("UserName") = slCreds("SAPUser")
        jPFCreds("Password") = slCreds("SAPPassword")

        'Log in to Process Force and get token
        CTSession = ""
        strPFServiceURL = sUrl

        Try
            sCommand = "api/Login"
            jsObj = Get_PostJson("POST", sCommand, jPFCreds.ToString, "application/json", 0, True)
            Return jsObj

        Catch ex As Exception
            Dim ex1 As New Exception("loginPFApi " & ex.Message & " " & sPFDetails.ToString)
            Throw ex1
        End Try

    End Function
    Public Function IsProvisioned(DocEntry As Integer, sLine As String, ByRef iMfoDocEntry As Integer) As Boolean
        Dim sCommand, sQuery As String, obj As Object
        Dim jsValues As JsonArray
        Dim jsBody As New JsonObject
        Dim jsObj As JsonObject

        iMfoDocEntry = 0

        Try
            sCommand = "/api/SqlQuery"
            sQuery = "select ""DocEntry"", ""LineId"" from ""@CT_PF_MOR6"" where ""U_DocEntry"" = " & DocEntry.ToString
            sQuery &= " and ""U_LineNo"" = " & sLine
            jsBody("Query") = sQuery
            jsObj = Get_PostJson("POST", sCommand, jsBody.ToString, "application/json", 0, True)
            jsValues = jsObj("value")
            If jsValues.Count > 0 Then
                jsObj = jsValues(0)
                iMfoDocEntry = jsObj("DocEntry")
                Return True
            Else
                Return False
            End If

        Catch ex As Exception
            Dim ex1 As New Exception("POSTMfgOrd" & ex.Message)
            Throw ex1
        End Try

    End Function

    Public Function POST_PUT_MfgOrd(method As String, jsMfgOrd As JsonObject) As JsonObject
        Dim sCommand As String
        Dim jsObj, jsValue As JsonObject, jsValues As JsonArray

        Try
            sCommand = "/api/ProcessForce/ManufacturingOrder"
            jsObj = Get_PostJson(method, sCommand, jsMfgOrd.ToString, "application/json", 0, True)
            Return jsObj

        Catch ex As Exception
            Dim ex1 As New Exception("POSTMfgOrd: " & ex.Message)
            Throw ex1
        End Try

    End Function

    Public Function GetBOMBaseCode(ItemCode As String) As String
        Dim sCommand As String
        Dim jsObj, jsValue As JsonObject, jsValues As JsonArray

        Try
            sCommand = "/odata/ProcessForce/BillOfMaterial?$filter=U_ItemCode eq '" & ItemCode & "'&$select=Code, U_ItemCode"
            jsObj = Get_PostJson("GET", sCommand, Nothing, "application/json", 0, True)

            jsValues = jsObj("value")
            jsValue = jsValues(0)

            Return jsValue("Code").ToString

        Catch ex As Exception
            Dim ex1 As New Exception("GetBOMBaseCode " & ex.Message)
            Throw ex1
        End Try

    End Function
    Public Function getProductionProcess(sBOMBaseCode As String) As JsonObject
        Dim sCommand As String
        Dim jsObj As JsonObject

        Try
            sCommand = "CT_PF_OBOMCode('" & sBOMBaseCode & "')"
            jsObj = Get_PostJson("GET", sCommand)

            Return jsObj

        Catch ex As Exception
            Dim ex1 As New Exception("getProductionProcess " & ex.Message)
            Throw ex1
        End Try

    End Function

    Public Function handleB1Order(DocEntry As String, Optional data As Json.JsonObject = Nothing) As JsonObject
        Dim sCommand As String
        Dim jsObj As JsonObject

        Try
            If IsNothing(data) Then
                sCommand = "Orders(" & DocEntry & ")"
                jsObj = Get_PostJson("GET", sCommand)
            Else
                sCommand = "Orders(" & DocEntry & ")"
                jsObj = Get_PostJson("PATCH", sCommand, data.ToString)
            End If

            Return jsObj

        Catch ex As Exception
            Dim ex1 As New Exception("GetB1Order " & ex.Message)
            Throw ex1
        End Try

    End Function
    Public Function GetBusinessShippingCode(sShipname As String) As String
        Dim listCodes As ArrayList = New ArrayList()
        Dim ShipCode As String = ""
        Dim jsObj, jsItem As JsonObject, sCommand As String, jsArr As JsonArray

        Try

            sCommand = "ShippingTypes?$filter=Name eq '" & sShipname.Trim & "'"
            ShipCode = ""

            jsObj = Get_PostJson("GET", sCommand)
            jsArr = jsObj("value")
            If jsArr.Count > 0 Then
                jsItem = jsArr(0)
                ShipCode = jsItem("Code").ToString
                Return ShipCode
            Else
                Return "0"
            End If



        Catch ex As Exception
            Dim ex1 As New Exception("GetBusinessShippingCode " & ex.Message)
            Throw ex1
        End Try


    End Function
    Private Function GetUniqueID(sOrderType) As String
        Dim oUserTable As SAPbobsCOM.UserTable, bFound As Boolean
        Dim i, iret, ierr As Integer, s, serr, sUniqueID As String
        Dim sCommand As String, jsObj, jsBody As JsonObject, jsArray As JsonArray

        bFound = False
        sCommand = ""
        s = ""
        If SAPDBName = sTestCompany Then
            sOrderType = "01"
        End If

        Try

            If bServiceLayer Then

                sCommand = "U_CON_CIS_CONFIRM('" & sOrderType & "')"
                jsObj = Get_PostJson("GET", sCommand)
                If IsNothing(jsObj) Then
                    bFound = False
                Else
                    s = jsObj("U_Seq_Nbr")
                    bFound = True
                End If

            Else

                oUserTable = oCompany.UserTables.Item("CON_CIS_CONFIRM")
                bFound = oUserTable.GetByKey(sOrderType)
                If bFound Then
                    s = oUserTable.UserFields.Fields.Item("U_Seq_Nbr").Value
                End If
            End If


            If bFound = False Then
                Dim ex As New Exception("No Confirmation Number Series found for Order Type: " & sOrderType)
                Throw ex
            End If

            i = CInt(s)
            i += 1
            s = i.ToString

            If s.Length <= 5 Then
                s = Microsoft.VisualBasic.Format(i, "000000")
            End If

            sUniqueID = sOrderType.trim & s.Trim

            If bServiceLayer Then
                sCommand = "U_CON_CIS_CONFIRM('" & sOrderType & "')"
                jsBody = New JsonObject
                jsBody("U_Seq_Nbr") = s
                jsObj = Get_PostJson("PATCH", sCommand, jsBody.ToString)

            Else
                oUserTable.UserFields.Fields.Item("U_Seq_Nbr").Value = s
                iret = oUserTable.Update()
                If iret <> 0 Then
                    oCompany.GetLastError(ierr, serr)
                    Dim ex As New Exception(serr)
                    Throw ex
                End If
            End If


            Return sUniqueID

        Catch ex As Exception
            Dim ex1 As New Exception("GetUniqueID " & ex.Message & " Command: " & sCommand & "Order Type:" & sOrderType & "s: " & s)
            Throw ex1

        End Try

    End Function
    Private Function TESTDIAPI(ByRef w As Jayrock.Json.JsonTextWriter) As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        Try
            sSQL = "Select ""CompnyName"" from OADM"
            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            rs.DoQuery(sSQL)

            If rs.RecordCount > 0 = True Then
                w = New Jayrock.Json.JsonTextWriter
                w.WriteStartObject()
                w.WriteMember("success")
                w.WriteBoolean(True)
                w.WriteMember("resultcode")
                w.WriteNumber(0)
                w.WriteMember("results")
                w.WriteStartObject()
                w.WriteMember("")
                w.WriteString("") ' Return the B1 Order Docnum

                w.WriteEndObject()
                w.WriteEndObject()
                Return True
            Else
                Dim ex1 As New Exception("TESTDIAPI OADM not found!")
                Throw ex1
                Return False
            End If

        Catch ex As Exception
            Dim ex1 As New Exception("TESTDIAPI " & ex.Message)
            Throw ex1
        End Try




    End Function
    Private Function GetUserName(sUserCode As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        Dim sCommand, sName As String, jsObj, jsBody As JsonObject, jsArray As JsonArray

        Try



            If bServiceLayer Then

                sCommand = "Users?$filter=UserCode eq '" & sUserCode & "'"
                jsObj = Get_PostJson("GET", sCommand)
                jsArray = jsObj("value")
                If jsArray.Length > 0 Then
                    jsBody = jsArray(0)
                    sName = jsBody("UserName")
                    Return sName
                Else
                    Return sUserCode & " Not Found"
                End If

            Else
                sSQL = "Select ""U_NAME"" from ""OUSR"" Where ""USER_CODE"" = '" & sUserCode & "'"
                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
                rs.DoQuery(sSQL)

                If rs.RecordCount > 0 = True Then
                    Return rs.Fields.Item(0).Value.ToString.Trim
                Else
                    Return sUserCode & " Not Found"
                End If

            End If


        Catch ex As Exception
            Dim ex1 As New Exception("GetUserName " & ex.Message)
            Throw ex1
        End Try
    End Function
    Private Sub ProcessOrderLinesSL(oQuoteProductList As CIS_API.clsProductList, oOrderJS As Jayrock.Json.JsonObject, ByRef sConfigItemCode As String, ByRef dConfigTotalQty As Double, sTaxCode As String, sWarehouse As String, dAdjustment As Double, bAdd As Boolean, dHdrDiscountPct As Double, oQuoteHeader As CIS_API.clsQuote, jsBP As JsonObject, bB1Quote As Boolean, ByRef oBomContents As CIS_API.clsProductListQuestion())
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate, bFirstLine As Boolean
        Dim oQuestions As CIS_API.clsProductListQuestion()
        Dim oQuestionPart As CIS_API.clsProductListPartQuestion
        Dim dictItemLabels As Dictionary(Of String, String), sLabelPrefix As String
        Dim sIdTag, sLabel As String
        Dim sCartonID, sConfirmation, sConfirmationLine, sConfigParent, sComments As String, dConfigTotalPrice, dConfigLineTotal As Double
        Dim sAnswerText = "", sLineDescription As String, oProducListConfig, oProducListConfig_Prev As CIS_API.clsProductListConfig, s, sFactory, sSalesItem, sBOM As String
        Dim dPrice, dCost, dTotPrice As Double, oProducListItem As CIS_API.clsProductListItem, bTaxLiable As Boolean
        Dim sOrdType, sQuoteNbr, sUniqueID As String, dQty, dLinePrice As Double, i As Integer, lPrices As List(Of Double)
        Dim DescriptionOverwrite As String
        Dim oThisLine As Jayrock.Json.JsonObject, DocumentLines As Jayrock.Json.JsonArray, sBOMTypeCIS As String, lInches As List(Of Double), lFeet As List(Of Double), lTotalFeet As List(Of Double), lQty As List(Of Double)
        Dim jsNotInBOM As JsonArray
        Dim jsNotInBOMLine As JsonObject, sUOM As String
        Dim smartpartArray As JsonArray
        Dim smartpartItem As JsonObject, sItem1 As String
        Dim sAltWH As String, sProductSpecs As String
        Dim bSingleItemBOM As Boolean, LinePrice As Double, oAggregate As CIS_API.clsProductListPartAggregate
        Dim thisSmartPart, thisText As JsonObject
        Dim bSkip As Boolean

        ''Structure
        'For Each oProducListItem In oQuoteProductList.Contents
        '   If oProducListItem.Type = CIS_API.ProductListItemType.AGGREGATE_TYPE Then
        '        If sConfigParent.Trim <> ""
        '		   If oProductListPartAggregate.IsExpandedSubItem = False Then
        '			If UCase(sBomType) <> "NONE" Then
        '           Else ''A normal stand alone aggregate line item on the quote
        '               -add a standalone item
        '           End                               
        '   ElseIf oProducListItem.Type = CIS_API.ProductListItemType.CUSTOMPART_TYPE Then
        '   ElseIf oProducListItem.Type = CIS_API.ProductListItemType.CONFIG_TYPE Then
        '   ElseIf oProducListItem.Type = CIS_API.ProductListItemType.QUESTION_TYPE Then
        '   ElseIf oProducListItem.Type = CIS_API.ProductListItemType.QUESTIONPART_TYPE Then
        '   Else -- Invalid


        Try

            bFirstLine = True
            sFactory = ""
            sConfigParent = ""
            sConfigItemCode = ""
            dConfigTotalQty = 0
            sSAPB1QTY = "1"
            sModelTag = ""
            sConfigItemComment = ""
            s = ""
            i = 0
            iTotalTemplateLines = 0
            dictItemLabels = New Dictionary(Of String, String)
            bFirstLineConfig = False
            allSmartParts = New JsonArray
            bRAZChair = False
            sRAZ_OrderType = "P" 'This will be changed to "C" if there are any chair configurations. 

            If Not SkipShipTo Then
                ValidateShipTo(oOrderJS("CardCode"), oOrderJS("ShipToCode"), sTaxCode, bTaxLiable, jsBP)
            Else
                oOrderJS("ShipToCode") = ""
            End If

            For Each oProducListItem In oQuoteProductList.Contents


                Try
                    i += 1

                    'Is it an item or a configuration?

                    If oProducListItem.Type = CIS_API.ProductListItemType.AGGREGATE_TYPE Then

                        If IsNothing(firstAggregate) Then
                            firstAggregate = oProducListItem
                        End If

                        oProductListPartAggregate = oProducListItem
                        s = GetExtraFieldData(oProductListPartAggregate, "B1ItemGroup")
                        If IsNumeric(s) Then
                            If CInt(s) > 0 Then
                                sB1ItemGroup = s
                            End If
                        End If

                        sItem1 = oProductListPartAggregate.ItemName

                        If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Segment Then
                            '
                            TallyTotalPrice(oProducListConfig, oProductListPartAggregate, dConfigTotalPrice, dConfigTotalQty, dConfigLineTotal)
                            GoTo Next_line 'Segments used in CIS only so skip
                        End If

                        If sConfigParent.Trim <> "" Then
                            'This has a parent 
                            If oProductListPartAggregate.IsExpandedSubItem = False Then
                                'It is a configuration

                                If UCase(sBomType) <> "NONE" Then
                                    'NOT "NONE" means it will be added as a bom.
                                    CreateNewBomAndAddToOrderSL(sBOM, oProducListConfig, oBomContents, dTotPrice, dCost, sLineDescription, lPrices, oQuoteHeader, oOrderJS, bFirstLine, sTaxCode, 1, sBOMTypeCIS, dConfigTotalPrice, sAnswerText, dictItemLabels)

                                    'this is a new stand alone aggregate so finish up the config item
                                    'AddOneLine(oOrdr, bFirstLine, sConfigItemCode, "", dConfigTotalQty, 0, 0, "", "", 100, sAnswerText, False, dHdrDiscountPct, "", "", "", oQuoteHeader)
                                    'oOrderJS.DocumentLines(oOrderJS.DocumentLines.Count - 1).LineTotal = Math.Round(dConfigTotalPrice, 2)

                                    If sCompanyCustomized = "ANDERSON" Or sCompanyCustomized = "LUXWALL" Then
                                        'Do nothing
                                    Else
                                        DocumentLines = oOrderJS("DocumentLines")
                                        oThisLine = DocumentLines(DocumentLines.Count - 1)
                                        oThisLine.Add("LineTotal", Math.Round(dConfigTotalPrice, 2))
                                    End If


                                Else
                                    '

                                End If

                                HandleOneLineAggregateSL(oOrderJS, oThisLine, oProductListPartAggregate, bFirstLine, sTaxCode, sWarehouse, dHdrDiscountPct, oQuoteHeader)

                                'HandleOneLineAggregateSL(oOrderJS, oThisLine, oProducListItem, bFirstLine, "", "", dHdrDiscountPct, oQuoteHeader

                                InitializeItemContents(sConfigParent, sConfigItemCode, dConfigLineTotal, dConfigTotalPrice, dConfigTotalQty, oBomContents, sBOMTypeCIS)


                            Else ' UCase(sBomType) = "NONE", Autoexpand = true


                                'The expanded items on the configuration will be consolidated as one line on the sales order



                                If oProductListPartAggregate.Category = sGenericItemGroup Then
                                    'This is for the OnRite Generic Item
                                    sConfigItemCode = oProductListPartAggregate.ItemName

                                End If

                                'Tally the total config price
                                TallyTotalPrice(oProducListConfig, oProductListPartAggregate, dConfigTotalPrice, dConfigTotalQty, dConfigLineTotal)

                                'Dim d1, d2 As Double, s1 As String
                                'd1 = oProductListPartAggregate.ItemAdjustmentAmount
                                'd2 = oProductListPartAggregate.ItemAdjustmentPercent
                                's1 = oProductListPartAggregate.ItemAdjustmentMode.ToString

                                'd1 = oProductListPartAggregate.Quantity * Math.Round(oProductListPartAggregate.BaseCost, 2)
                                'dConfigTotalQty = oProducListConfig.Quantity 'oProductListPartAggregate.Quantity
                                'dConfigLineTotal = d1 + Math.Round(oProductListPartAggregate.ItemAdjustmentAmount, 2)
                                'dConfigTotalPrice = dConfigTotalPrice + dConfigLineTotal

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

                            'This is a standalone item so use the alternate WH if it exists.
                            sAltWH = GetExtraFieldData(oProductListPartAggregate, "JC1_AltWH")
                            If sAltWH = "0" Then
                                sAltWH = ""
                            End If


                            HandleProductNotes(oProducListConfig, i)

                            HandleOneLineAggregateSL(oOrderJS, oThisLine, oProducListItem, bFirstLine, "", sAltWH, 0, oQuoteHeader)
                            'Check for number of template lines 
                            checkTemplateLines(oOrderJS, oProducListItem)

                            'End If

                        End If

                    ElseIf oProducListItem.Type = CIS_API.ProductListItemType.CUSTOMPART_TYPE Then

                        HandleOneLinePartCustom(oOrderJS, oThisLine, oProducListItem, bFirstLine, "", "", 0, oQuoteHeader)


                    ElseIf oProducListItem.Type = CIS_API.ProductListItemType.CONFIG_TYPE Then

                        oProducListConfig = oProducListItem
                        If i = 1 Then
                            bFirstLineConfig = True
                            sHeaderSmartPart = oProducListConfig.SmartPart
                        End If

                        If sCompanyCustomized = "RAZ" Then
                            HandleProductNotes(oProducListConfig, i)

                        End If

                        sModelTag = oProducListConfig.ModelTag1
                        sModelTag2 = oProducListConfig.ModelTag2
                        sConfigItemComment = oProducListConfig.ItemComment

                        If sModelTag.Trim <> "" And UCase(sCompanyCustomized) = "RAZ" Then
                            bRAZChair = True
                        End If

                        If UCase(sCompanyCustomized) = "RAZ" And i = 1 And bRAZChair = True Then
                            sBulkB1QTY = oProducListConfig.Quantity.ToString
                        Else
                            sBulkB1QTY = 1
                        End If

                        If UCase(sCompanyCustomized) = "ONRITE" Then


                            If sConfigParent.Trim <> "" Then
                                'Close out the onrite config
                                'CloseOutOnriteConfig(oOrdr, dConfigTotalQty, dConfigTotalPrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscountPct, bAdd, oQuoteHeader, bTaxLiable)
                                CloseOutOnriteConfigSL(oOrderJS, dConfigTotalQty, dConfigTotalPrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscountPct, bAdd, oQuoteHeader, bTaxLiable, jsBP)
                            End If



                            'Set up this config item
                            InitializeItemContents(sConfigParent, sConfigItemCode, dConfigLineTotal, dConfigTotalPrice, dConfigTotalQty, oBomContents, sBOMTypeCIS)
                            sConfigParent = oProducListConfig.QuoteProductId.ToString
                            dConfigTotalQty = oProducListConfig.Quantity

                            'ElseIf oProducListConfig.IsExpandedConfig = True Then
                            'sConfigParent = oProducListConfig.QuoteProductId
                            'End If





                        ElseIf UCase(sBomType) = "NONE" Then

                            'AddOneTextLineSL(oOrderJS, oProducListConfig.ModelName)

                            If oProducListConfig.AutoExpandItems = True Then

                                'CIS has already expanded the items

                            Else

                                'CIS has not expanded the items but they should be expanded for B1

                                AddOneTextLineSL(oOrderJS, oProducListConfig.ModelName)
                                ExpandItemsSL(oOrderJS, oProducListConfig, bFirstLine, sTaxCode, "", sFactory, oQuoteHeader, Nothing)

                            End If

                        Else

                            If bIntegration = True And sIntegration.Trim <> "ProductionOne" Then
                                'Production One is handled normally

                                Select Case sIntegration.Trim

                                    Case "PPSOne"
                                        'Handle the BOM or PPSOne Resource List Here
                                        sBOM = oPPSOne.GetOrCreateArticle(oProducListConfig, dPrice, dCost)
                                        sAnswerText = oPPSOne.AnswerText
                                        'AddOneLine(oOrdr, bFirstLine, sBOM, "", oProducListConfig.Quantity, dPrice, 0, "", "", 100, sAnswerText, bBomTaxable, 0, "", "", "", oQuoteHeader)

                                    Case "BXP"
                                        sBOM = GetOrCreateBOM_API(oProducListConfig, Nothing, dTotPrice, dCost, dQty, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, 1, DescriptionOverwrite, 1, sBOMTypeCIS, lFeet, lInches, lTotalFeet, lQty, Nothing, sUOM, smartpartArray)

                                        'AddOneLine(oOrdr, bFirstLine, sBOM, "", oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)
                                        'Case "ProductionOne"
                                        'OK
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
                                    'Dim oQuestion As New CIS_API.clsProductListQuestion
                                    'oQuestion.Type = CIS_API.ProductListItemType.QUESTION_TYPE
                                    'oQuestion.Contents = oBomContents
                                    'oQuestions(0) = oQuestion

                                    If UCase(oProducListConfig_Prev.ModelTag1) = B1EXPAND Then
                                        ExpandItemsSL(oOrderJS, oProducListConfig_Prev, bFirstLine, sTaxCode, "", sFactory, oQuoteHeader, oBomContents)
                                    Else
                                        CreateNewBomAndAddToOrderSL(sBOM, oProducListConfig_Prev, oBomContents, dTotPrice, dCost, sLineDescription, lPrices, oQuoteHeader, oOrderJS, bFirstLine, sTaxCode, oProducListConfig_Prev.Quantity, sBOMTypeCIS, dConfigTotalPrice, sAnswerText, dictItemLabels)
                                    End If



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
                                InitializeItemContents(sConfigParent, sConfigItemCode, dConfigLineTotal, dConfigTotalPrice, dConfigTotalQty, oBomContents, sBOMTypeCIS)
                                firstAggregate = Nothing

                                sConfigParent = oProducListConfig.QuoteProductId.ToString
                                dConfigTotalQty = oProducListConfig.Quantity
                                oProducListConfig_Prev = oProducListConfig
                                Try
                                    sBOMTypeCIS = oProducListConfig.ModelTag1.Trim
                                Catch ex As Exception
                                    sBOMTypeCIS = ""
                                End Try

                            Else  'UCase(sBomType) <> "NONE" - CONFIG Type

                                'Standard Bom


                                bSingleItemBOM = CheckSingleItemBOM(oProducListConfig, oAggregate, sBOM, dQty, LinePrice, dTotPrice, DescriptionOverwrite)
                                If bSingleItemBOM Then
                                    GoTo WriteOneLine
                                End If

                                'Create BOM From Product List
                                sBOM = GetOrCreateBOM_API(oProducListConfig, Nothing, dTotPrice, dCost, dQty, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId, DescriptionOverwrite, 1, sBOMTypeCIS, lFeet, lInches, lTotalFeet, lQty, jsNotInBOM, sUOM, smartpartArray, dictItemLabels)
                                dQty = oProducListConfig.Quantity

                                UpdateItemPriceSL(sBOM, sBOMUpdPr, dTotPrice)
WriteOneLine:
                                sProductSpecs = GetProductSpecs(oProducListConfig.ConfigId)

                                AddOneLineSL(oOrderJS, oThisLine, bFirstLine, sBOM, DescriptionOverwrite, dQty, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader, sBOM, Nothing, False, oProducListConfig, oProducListConfig.SmartDescription, False, sProductSpecs)

                                'Add Anderson lines that have been skipped from configuration to the order
                                For Each jsNotInBOMLine In jsNotInBOM
                                    AddOneLineSL(oOrderJS, oThisLine, bFirstLine, jsNotInBOMLine("ItemCode"), "", jsNotInBOMLine("Quantity"), jsNotInBOMLine("Price"), oProducListConfig.QuoteProductId, sTaxCode, "", 100, "", bBomTaxable, 0, "", "", "", oQuoteHeader, "", Nothing, False, oProducListConfig)
                                Next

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
                        If sCompanyCustomized = "ANDERSON" Or sCompanyCustomized = "LUXWALL" Or sCompanyCustomized = "PLASTPRO" Then
                            'Store the Question Labels and ID's for lookup when creating the BOM
                            sIdTag = oQuestionPart.ExpandedSubItemQuestionIdTag
                            sLabel = oQuestionPart.Label
                            sLabelPrefix = sLabel.Substring(0, 2)
                            If oQuestionPart.Answers.Count > 0 Then
                                sAnswerText2 = " " & sAnswerText2 & sLabel & sQASeparator & " "
                                sAnswerText2 = " " & sAnswerText2 & oQuestionPart.Answers(0).Description & sAnswerSeparator & " "
                                sAnswerText2 = sAnswerText2 & CRLF
                            End If

                            Select Case sLabelPrefix
                                Case "BD", "UC", "UG", "DI", "RD"
                                    dictItemLabels.Add(sIdTag, sLabel)
                                Case Else
                                    'Do nothing
                            End Select

                        Else
                            'Save Quantity from configuration question

                            s = oQuestionPart.ExpandedSubItemQuestionIdTag

                            If s.Contains("SAPB1QTY") Then
                                sSAPB1QTY = oQuestionPart.Answers(0).NumericValue.ToString
                            End If



                        End If


                        If UCase(sBomType) = "NONE" Then 'And oProducListConfig.AutoExpandItems = True


                            AddOneTextLineSL(oOrderJS, oQuestionPart.Text)

                            Dim sNotes, sNote As String, sbNote As StringBuilder

                            'This next section is for RAZ
                            If Not IsNothing(allSmartParts) Then
                                thisSmartPart = allSmartParts(allSmartParts.Count - 1)
                                sNotes = thisSmartPart("Notes")
                                sbNote = New StringBuilder(sNotes)
                                sNote = oQuestionPart.Label & ":  " & oQuestionPart.Answers(0).Description
                                sbNote.AppendLine(sNote)
                                thisSmartPart("Notes") = sbNote.ToString
                            End If

                        Else 'UCase(sBomType) <> "NONE"
                            'oQuestionPart = oProducListItem
                            If oQuestionPart.QuestionIDTag = "NAME" Then

                                sLineDescription = oQuestionPart.Answers(0).Description

                            End If
                        End If

                    Else

                        Dim ex As New Exception("Invalid ProductListItem.Type" & oProducListItem.Type.ToString)
                        Throw ex

                    End If


Next_line:

                Catch ex As Exception
                    s = ex.Message & " Item: " & i.ToString & " " & ex.StackTrace
                    Dim ex1 As New Exception(s)
                    Throw ex1

                End Try

            Next


            For Each oProducListItem In oQuoteProductList.ExtraItems

                If oProducListItem.Type = CIS_API.ProductListItemType.AGGREGATE_TYPE Then
                    'This is an alternate item and only goes on quote not an order
                    If bB1Quote Then
                        oProductListPartAggregate = oProducListItem
                        HandleOneLineAggregateSL(oOrderJS, oThisLine, oProductListPartAggregate, bFirstLine, sTaxCode, sWarehouse, dHdrDiscountPct, oQuoteHeader, True)
                    End If

                End If



            Next

            If sConfigParent.Trim <> "" Then
                If UCase(sCompanyCustomized) = "ONRITE" Then


                    'Close out the config

                    'Set Factory and Carton ID for first add only

                    If bAdd = True Then
                        HandleOnRiteCartonSL(oOrderJS, sConfigItemCode, dConfigTotalQty, sFactory, sCartonID, sSalesItem)
                        If sFactory.Trim = "" Then
                            Dim ex As New Exception("Default Vendor not defined for Item: " & sConfigItemCode)
                            Throw ex
                        End If
                    End If

                    CloseOutOnriteConfigSL(oOrderJS, dConfigTotalQty, dConfigTotalPrice, sConfigItemCode, sConfigParent, sAnswerText, sTaxCode, sWarehouse, bFirstLine, dHdrDiscountPct, bAdd, oQuoteHeader, bTaxLiable, jsBP)

                Else

                    'Create the new BOM and add to order

                    s = oProducListConfig_Prev.ModelTag1

                    If UCase(oProducListConfig_Prev.ModelTag1) = B1EXPAND Then
                        ExpandItemsSL(oOrderJS, oProducListConfig_Prev, bFirstLine, sTaxCode, "", sFactory, oQuoteHeader, oBomContents)

                    Else
                        CreateNewBomAndAddToOrderSL(sBOM, oProducListConfig_Prev, oBomContents, dTotPrice, dCost, sLineDescription, lPrices, oQuoteHeader, oOrderJS, bFirstLine, sTaxCode, oProducListConfig_Prev.Quantity, sBOMTypeCIS, dConfigTotalPrice, sAnswerText, dictItemLabels)
                    End If



                    ' ''ReDim oQuestions(0)
                    ' ''Dim oQuestion As New CIS_API.clsProductListQuestion
                    ' ''oQuestion.Type = CIS_API.ProductListItemType.QUESTION_TYPE
                    ' ''oQuestion.Contents = oContents
                    ' ''oQuestions(0) = oQuestion


                    ' ''sBOM = ClsB1CIS.GetOrCreateBOM_API(oProducListConfig, oQuestions, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId)

                    ' ''AddOneLine(oOrdr, bFirstLine, sBOM, "", oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)


                End If

            End If

        Catch ex As Exception
            Dim ex1 As New Exception("ProcessOrderLinesSL: " & ex.Message)
            Throw ex1

        End Try



    End Sub
    Private Sub HandleProductNotes(oProducListConfig As CIS_API.clsProductListConfig, i As Integer)
        If IsNothing(oProducListConfig) Then
            Return
        End If

        'Store all smartparts/configurations in an array for later'If i = 1 Then
        oOneSmartPart = New JsonObject
        oOneSmartPart("Key") = oProducListConfig.QuoteProductId.ToString
        oOneSmartPart("SmartPart") = oProducListConfig.SmartPart
        oOneSmartPart("LineNumber") = (i - 1).ToString
        oOneSmartPart("Notes") = ""
        allSmartParts.Add(oOneSmartPart)

    End Sub
    Private Function GetProductSpecs(ConfigId As String) As String
        Dim sProductSpecs As String, jsConfig1 As JsonObject

        sProductSpecs = ""

        If Not IsNothing(configArray) Then
            For Each jsConfig1 In configArray
                If jsConfig1("configId") = ConfigId Then
                    sProductSpecs = jsConfig1("reportProductSpecs").ToString
                End If
            Next
        End If

        Return sProductSpecs


    End Function
    Private Sub TallyTotalPrice(oProducListConfig As CIS_API.clsProductListConfig, oProductListPartAggregate As CIS_API.clsProductListPartAggregate, ByRef dConfigTotalPrice As Double, ByRef dConfigTotalQty As Double, ByRef dConfigLineTotal As Double)
        Dim d1, d2 As Double, s1, fData As String

        fData = GetExtraFieldData(oProductListPartAggregate, "jc1_cisnotinbom")
        If fData = "1" Then
            'Item not in BOM so do not tally
            Exit Sub
        End If
        If IsNothing(oProducListConfig) Then
            Exit Sub
        End If

        d1 = oProductListPartAggregate.ItemAdjustmentAmount
        d2 = oProductListPartAggregate.ItemAdjustmentPercent
        s1 = oProductListPartAggregate.ItemAdjustmentMode.ToString

        d1 = oProductListPartAggregate.Quantity * Math.Round(oProductListPartAggregate.BaseCost, 2)
        dConfigTotalQty = oProducListConfig.Quantity 'oProductListPartAggregate.Quantity
        dConfigLineTotal = d1 + Math.Round(oProductListPartAggregate.ItemAdjustmentAmount, 2)
        dConfigTotalPrice = dConfigTotalPrice + dConfigLineTotal

    End Sub

    Private Sub HandleOnRiteCartonSL(oOrderJS As Jayrock.Json.JsonObject, ByRef sConfigItemCode As String, ByRef dConfigTotalQty As Double, ByRef sFactory As String, ByRef sCartonID As String, ByRef sSalesitem As String)
        Dim sComments As String, dtCarton As Date

        Try

            If IsNothing(sCartonID) Then
                sCartonID = ""
            End If

            If sCartonID.Trim <> "" Then
                Exit Sub
            End If

            'Set Factory and Carton ID

            If 1 = 2 Then

                sConfigItemCode = "ConfigParent"
                dConfigTotalQty = 3
            End If



            If sConfigItemCode.Trim = "" Then
                If SAPDBName = sTestCompany Then
                    sConfigItemCode = "GPItem1"
                ElseIf oCompany.CompanyName = sTestCompany Then
                    sConfigItemCode = "GENERIC"

                Else
                    Dim ex As New Exception("Generic Item not defined for this model.")
                    Throw ex
                End If

            End If

            GetItemDesc(oCompany, sConfigItemCode, sFactory, sSalesitem)
            AddOrUpdateJSONField(oOrderJS, False, "U_JC1_Factory", sFactory)
            'oOrderJS.Add("U_JC1_Factory", sFactory)
            'oOrdr.UserFields.Fields.Item("U_JC1_Factory").Value = sFactory

            If sFactory.Trim = "" Then
                Dim ex As New Exception("Default Vendor not defined for Item: " & sConfigItemCode)
                Throw ex
            End If

            sComments = sFactory & " " & oOrderJS("Comments")
            oOrderJS("Comments") = Left(sComments, 254)

            Try
                sCartonID = oOrderJS("U_JC1_Carton")
            Catch ex As Exception
                sCartonID = ""
            End Try



            If SAPDBName = sTestCompany Then
                'skip carton for testing
            ElseIf sCartonID = "" Then
                sCartonID = HandleCartonID(sFactory, dConfigTotalQty, dtCarton, True)
                oOrderJS.Add("U_JC1_Carton", sCartonID)
                oOrderJS.Add("U_CON_CartonShipdat", dtCarton.ToString("yyyy-MM-dd"))
            End If

        Catch ex As Exception
            Dim ex1 As New Exception("HandleOnRiteCartonSL " & ex.Message)
            Throw ex1

        End Try

    End Sub
    Private Function HandleCartonID(sFactory As String, dQty As Double, ByRef dtCarton As Date, bIncrementOrders As Boolean) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL, sCode As String, iOrders, iUnits, iNumber As Integer
        Dim sCommand As String, jsCartons, jsCarton As JsonObject, jsArray As JsonArray

        If bServiceLayer Then

            sCommand = "U_CON_CIS_CARTON?$filter=U_CON_Factory eq '" & sFactory & "'&$orderby=U_CON_Year desc,U_CON_Week desc,U_CON_DATE desc&$top=1"
            jsCartons = Get_PostJson("GET", sCommand)
            jsArray = jsCartons("value")
            If jsArray.Length > 0 Then
                jsCarton = jsArray(0)
                sCode = jsCarton("Code")
                dtCarton = jsCarton("U_CON_DATE")
            Else
                Dim ex As New Exception("Carton does not exist for factory " & sFactory)
                Throw ex
            End If

        Else
            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            If oCompany.DbServerType = BoDataServerTypes.dst_HANADB Then
                sSQL = "Select Top 1 ""Code"", ""U_CON_DATE"", ""U_CON_Orders"",""U_CON_Units"",""U_CON_Number""  from ""@CON_CIS_CARTON"" Where ""U_CON_Factory"" = '" & sFactory & "'"
                sSQL &= " order by CAST(""U_CON_Year"" As Integer) desc, CAST(""U_CON_Week"" as Integer) desc, ""U_CON_DATE"" desc, ""Code"" Desc"

            Else

                sSQL = "Select Top 1 ""Code"", ""U_CON_DATE"", ""U_CON_Orders"",""U_CON_Units"",""U_CON_Number""  from [@CON_CIS_CARTON] Where ""U_CON_Factory"" = '" & sFactory & "'"
                sSQL &= " order by Convert(Int,""U_CON_Year"") desc, Convert(Int,""U_CON_Week"") desc, ""U_CON_DATE"" desc, ""Code"" Desc"
            End If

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

        End If

        Return sCode

    End Function

    Private Sub CloseOutOnriteConfigSL(oOrderJS As Jayrock.Json.JsonObject, dConfigTotalQty As Double, dConfigTotalPrice As Double, sConfigItemCode As String, sConfigParent As String, sAnswerText As String, sTaxCode As String, sWarehouse As String, ByRef bFirstLine As Boolean, dHdrDiscPct As Double, bAdd As Boolean, oQuoteHeader As CIS_API.clsQuote, bTaxLiable As Boolean, jsBP As JsonObject)
        Dim dLinePrice As Double, sOrdType, sQuoteNbr, sUniqueID, s As String, i, iCount, iCount2, iNew, iExtra, j As Integer
        Dim oLines As SAPbobsCOM.Document_Lines


        ValidateShipTo(oOrderJS("CardCode"), oOrderJS("ShipToCode"), sTaxCode, bTaxLiable, jsBP)



        'split out quantity into lines of 1 and assign unique id
        sOrdType = oOrderJS("U_JC1_OrdType")
        sQuoteNbr = oOrderJS("U_JC1_CIS_Num")

        'Close out the onrite config
        dLinePrice = Math.Round(dConfigTotalPrice / dConfigTotalQty, 2)

        If sConfigItemCode.Trim = "" Then
            If SAPDBName = sTestCompany Then
                sConfigItemCode = "GPItem1"
            ElseIf oCompany.CompanyName = sTestCompany Then
                sConfigItemCode = "GENERIC"

            Else
                Dim ex As New Exception("Generic Item not defined for this model.")
                Throw ex
            End If

        End If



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

            AddOneLineSL(oOrderSL, newline, bFirstLine, sConfigItemCode, "", 1, dLinePrice, sConfigParent, sTaxCode, sWarehouse, 100, sAnswerText, bTaxable, dHdrDiscPct, "", "", "", oQuoteHeader, sConfigItemCode, Nothing, False, Nothing)

        Next

    End Sub
    Private Function ValidateShipTo(sCardCode As String, sShipAddress As String, ByRef sTaxCode As String, ByRef bTaxLiable As Boolean, Optional jsBP As JsonObject = Nothing) As Boolean

        Dim rs As SAPbobsCOM.Recordset, sSQL As String, bFound As Boolean, s As String
        Dim jsArr As JsonArray, ShipAddress As JsonObject


        Try


            If bServiceLayer Then

                bFound = False

                If jsBP("VatLiable") = "vLiable" Then

                    bTaxLiable = True
                Else
                    bTaxLiable = False

                End If

                jsArr = jsBP("")


                For Each ShipAddress In jsBP("BPAddresses")

                    If ShipAddress("AddressName").Trim = sShipAddress.Trim Then
                        bFound = True
                        Exit For
                    End If
                Next

                If String.IsNullOrEmpty(sTaxCode) Then
                    sTaxCode = ""
                End If

                If bFound Then
                    If Not IsNothing(ShipAddress("TaxCode")) Then
                        sTaxCode = ShipAddress("TaxCode").Trim
                        If sTaxCode = "" Then
                            sTaxCode = sTaxExemptCode
                        End If
                    Else
                        sTaxCode = sTaxExemptCode
                    End If
                    Return True
                Else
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
                    If sTaxCode = "" Then
                        sTaxCode = sTaxExemptCode
                    End If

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
    Private Sub CreateNewBomAndAddToOrderSL(ByRef sBOM As String, oProducListConfig As CIS_API.clsProductListConfig, oContents As CIS_API.clsProductListItem(),
                                      ByRef dTotPrice As Double, ByRef dCost As Double, ByRef sLineDescription As String, lPrices As List(Of Double), oQuoteHeader As CIS_API.clsQuote,
                                      oOrderJS As Jayrock.Json.JsonObject, ByRef bFirstLine As Boolean, sTaxCode As String, dQtyDiv As Decimal, sBomTypeCIS As String, dConfigTotalPrice As Double, ByRef sAnswerText As String, Optional dictItemLabels As Dictionary(Of String, String) = Nothing)
        Dim oThisLine As Jayrock.Json.JsonObject, DescriptionOverwrite As String, dQty, dUnitPrice As Double
        Dim SPItem As String, SPDescription As String, lInches As List(Of Double), lFeet As List(Of Double), lTotalFeet As List(Of Double), lQty As List(Of Double)
        Dim jsNotInBOM As JsonArray, jsNotInBOMLine As JsonObject, sUOM As String
        Dim smartpartArray As JsonArray, DocumentLines As JsonArray
        Dim smartpartItem As JsonObject
        Dim bSingleItemBOM As Boolean, LinePrice As Double, oAggregate As CIS_API.clsProductListPartAggregate
        Dim oProducListConfigItems As CIS_API.clsProductListConfig
        Dim oProductListItem As CIS_API.clsProductListItem
        Dim oProductListQuestion As CIS_API.clsProductListQuestion
        Dim contentsField() As CIS_API.clsProductListQuestion, dLineTotPrice As Double
        Dim sProductSpecs As String
        Dim oneProductListQuestion As CIS_API.clsProductListQuestion, cCount, notCount As Integer

        dQty = 1

        If dQtyDiv = 0 Then 'oProducListConfig.Quantity
            dQtyDiv = 1
        Else
            dQtyDiv = oProducListConfig.Quantity
        End If

        'oProductListQuestion = oContents(0)
        'oProducListConfigItems = New CIS_API.clsProductListConfig
        'Dim o As Object = oProductListQuestion.Contents
        'oProducListConfigItems.Contents = o

        bSingleItemBOM = CheckSingleItemBOM(Nothing, oAggregate, sBOM, dQty, LinePrice, dTotPrice, DescriptionOverwrite, oContents)
        If bSingleItemBOM Then
            If sCompanyCustomized = "ANDERSON" Or sCompanyCustomized = "LUXWALL" Then
                dUnitPrice = dTotPrice / dQtyDiv
            End If
            GoTo WriteOneLine
        End If


        sBOM = GetOrCreateBOM_API(oProducListConfig, oContents, dTotPrice, dCost, dQty, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId, DescriptionOverwrite, dQtyDiv, sBomTypeCIS, lFeet, lInches, lTotalFeet, lQty, jsNotInBOM, sUOM, smartpartArray, dictItemLabels)
        dQty = oProducListConfig.Quantity
        If sBOM <> "" Then

            If dLineTotPrice = 0 And dConfigTotalPrice > 0 Then

                dLineTotPrice = dConfigTotalPrice

            End If

            If dQty > 1 Then
                dUnitPrice = Math.Round(dLineTotPrice / dQty, 2)
            Else
                dUnitPrice = dLineTotPrice
            End If

            UpdateItemPriceSL(sBOM, sBOMUpdPr, dUnitPrice)
            sProductSpecs = GetProductSpecs(oProducListConfig.ConfigId)

WriteOneLine:

            oneProductListQuestion = oContents(0)
            cCount = oneProductListQuestion.Contents.Count
            notCount = 0
            Try
                notCount = jsNotInBOM.Count
            Catch
            End Try
            If notCount = cCount Then
                'Skip this line  - no BOM needed because no contents
            Else
                AddOneLineSL(oOrderJS, oThisLine, bFirstLine, sBOM, sLineDescription, oProducListConfig.Quantity, dUnitPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader, sBOM, Nothing, False, oProducListConfig, oProducListConfig.SmartDescription, False, sProductSpecs, oContents)
                'need the first aggregate on the ProductList for luxwall
                If sCompanyCustomized = "LUXWALL" And Not IsNothing(firstAggregate) Then
                    PopulateExtraFieldData(firstAggregate, oThisLine)
                Else
                    'oProductListPartAggregate = oProductQuestion.Contents(0)
                    PopulateExtraFieldData(oneProductListQuestion.Contents(0), oThisLine)
                End If

            End If

        End If


        'Add lines that have been skipped from configuration to the order
        If (sCompanyCustomized = "ANDERSON" Or sCompanyCustomized = "LUXWALL") And Not IsNothing(jsNotInBOM) Then
            If sCompanyCustomized = "LUXWALL" Then
                sAnswerText2 = ""
            End If
            For Each jsNotInBOMLine In jsNotInBOM
                AddOneLineSL(oOrderJS, oThisLine, bFirstLine, jsNotInBOMLine("ItemCode"), "", jsNotInBOMLine("Quantity"), jsNotInBOMLine("Price"), oProducListConfig.QuoteProductId, sTaxCode, "", 100, "", bBomTaxable, 0, "", "", "", oQuoteHeader, "", Nothing, False, oProducListConfig, "")
            Next
        End If



    End Sub
    Public Function GetOrCreateBOM_API(oProducListConfig As CIS_API.clsProductListConfig, oBomContents As CIS_API.clsProductListQuestion(), ByRef dTotPrice As Double, ByRef dTotCost As Double, ByRef dB1Qty As Double, ByRef sAnswerText As String, oCompany As SAPbobsCOM.Company, sItemGroup As String, sBomWhse As String, ManageSerial As String, ManageBatch As String, bIntegration As Boolean, sIntegration As String, sBomType_In As String, bQuoteBuilder As Boolean, bIncludeQuestion As Boolean, sAnswerSeparator As String, sPlanningSystem As String, ByRef lPrices As List(Of Double), iDealerId As Integer, ByRef DescriptionOverwrite As String, dQtyDivide As Decimal, sBOMTypeCIS As String, ByRef lFeet As List(Of Double), ByRef lInches As List(Of Double), ByRef lTotalFeet As List(Of Double), lQty As List(Of Double), ByRef jsNotInBOM As JsonArray, ByRef sUOM As String, ByRef smartpartArray As JsonArray, Optional dictItemLabels As Dictionary(Of String, String) = Nothing, Optional B1BOM As String = "") As String
        Dim oProductListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim oProductListPartQuestion As CIS_API.clsProductListPartQuestion
        Dim oCAnswerText As CIS_API.CAnswerText
        Dim OneExtraField As CIS_API.T_FIELDDATA, sFieldName As String, sFieldValue As String
        Dim iFieldValue As Integer, dFieldValue, dFeet, dInches, dTotalFeet As Double
        Dim ePPSTrantype As PPSTranType
        Dim i, j, iSuffix As Integer, s, sMsg As String
        Dim sJC1BOM As String, sSeg, sLineSeg As String, dPrice, dPrice2, dCost, dLineTot As Double
        Dim sSQL, sBOM, sResult As String, rs As SAPbobsCOM.Recordset
        Dim iErr, iRet As Integer, serr, sLabelPrefix As String
        Dim sSmartpartDesc As String
        'Dim oItem As SAPbobsCOM.Items
        Dim sDescription, sSmartPartItemCode As String
        Dim bCreate, bFound, bCISNotInBOM As Boolean
        Dim ar(), arUField(), sBomType As String
        Dim oProducListConfigContents() As CIS_API.clsProductListQuestion
        Dim oQuestion As New CIS_API.clsProductListQuestion
        Dim oQuestions() As CIS_API.clsProductListQuestion
        Dim bItemFound, bBomExists As Boolean, dQty As Double
        Dim sFirstItemDesc As String = "", dRD_DoorWidth, dRD_DoorHeight As Double
        Dim sFirstItemGroup As String = ""
        Dim sSmartItmGrp As String = ""
        Dim BomOverrideItem As String = ""
        Dim B1_Desc_1 As String = ""
        Dim B1_Desc_2 As String = ""
        Dim QuestionIDTag As String = ""
        Dim ItemIDTag As String = ""
        Dim sItemCode, sResList, sItemPrefix, sUfield, sUvalue As String
        Dim mmInches, mmFeet, mmPieces As Double
        Dim jsUDF As JsonObject, jsUDFArray As JsonArray
        Dim jsNotInBOMLine As JsonObject
        Dim dTotPriceAlternate As Double, sAndersonLabel, sDictKey, sDictKeyItem() As String
        Dim dBaseCost As Double, iUOM As Integer
        Dim SAPB1UOM As String = "", UOMGroup As String = "", sSeries As String = ""
        Dim jso As JsonObject, sLoc As String
        Dim sUDFName As String, sUDFValue As String, jsObj As JsonObject
        'Dim smartpartArray As JsonArray
        Dim smartpartItem As JsonObject
        Dim sTempItem As String
        Dim sNewItemCode As String

        bBuy = False
        sBOM = ""
        If IsNothing(sUOM) Then
            sUOM = ""
        End If

        smartpartArray = New JsonArray
        arExtraFieldData = Nothing

        sLoc = "00"
        If IsNothing(sBOMTypeCIS) Then
            sBOMTypeCIS = ""
        End If

        If sBOMTypeCIS.Trim = "" Then
            sBomType = sBomType_In
        Else
            sBomType = sBOMTypeCIS
        End If

        If oBomContents Is Nothing Then
            'Question array from unexpanded product list
            oProducListConfigContents = oProducListConfig.Contents
            oBomContents = oProducListConfigContents
        Else
            oProducListConfigContents = oBomContents
        End If

        If 1 = 2 Then
            s = oProducListConfigContents.ToString
        End If

        'Loop through the "Contents" of the productlist to get the items in the BOM
        'If the item is a question get the Question contents.

        sMainSupplier = ""

        dB1Qty = 1

        jsNotInBOM = New JsonArray
        jsUDFArray = New JsonArray


        If sCompanyCustomized = "ANDERSON" Then
            bQuoteBuilder = True
        End If


        Try

            sLoc = "10"

            If bServiceLayer = False Then
                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            End If

            sJC1BOM = ""
            sSeg = ""

            i = 0
            dTotPrice = 0.0
            DescriptionOverwrite = ""

            lPrices = New List(Of Double)
            lFeet = New List(Of Double)
            lInches = New List(Of Double)
            lTotalFeet = New List(Of Double)
            lQty = New List(Of Double)
            sResList = ""
            bCISNotInBOM = False
            dTotPriceAlternate = 0
            Dim options As List(Of String), optionList() As String
            Dim questionListResponse As CIS_API.clsGetQuestionListResponse
            If sCompanyCustomized = "PLASTPRO" Then
                'get the config answerlist here
                If IsNothing(oQuotePackage) Then
                    options = New List(Of String)
                    options.Add("LoadQuestionAnswerList")
                    optionList = options.ToArray
                    questionListResponse = oCIS_API.GetConfigQuestionList(oProducListConfig.ConfigId, optionList)
                    getQuestionsAnswers(0, questionListResponse.questionList)
                Else
                    getQuestionsAnswers(oProducListConfig.QuoteProductId, oQuotePackage.questionAnswerList)
                End If
            Else
                sQuestionsAnswers = ""
            End If

            For Each oProductListItem In oProducListConfigContents 'oProducListConfig.Contents 'oContents
                QuestionIDTag = ""
                ItemIDTag = ""

                i = i + 1
                j = 0

                sLoc = "10." & i.ToString

                Select Case oProductListItem.Type

                    Case CIS_API.ProductListItemType.QUESTION_TYPE

                        oProductListQuestion = oProductListItem
                        If IsNothing(oProductListQuestion.Contents) Then GoTo Skip_no_Contents
                        For Each oProductListItem2 In oProductListQuestion.Contents 'the item list for this question 
                            If oProductListItem2 Is Nothing Then
                                GoTo next_item
                            End If

                            j = j + 1
                            sLineSeg = ""

                            Select Case oProductListItem2.Type

                                Case CIS_API.ProductListItemType.AGGREGATE_TYPE

                                    oProductListPartAggregate = oProductListItem2
                                    sFieldName = ""
                                    sItemCode = oProductListPartAggregate.ItemName
                                    dBaseCost = oProductListPartAggregate.BaseCost


                                    If sCompanyCustomized = "ANDERSON" And oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Resource Then
                                        sResList &= "ItemId:" & sItemCode.Trim
                                        sResList &= ";Quantity:" & oProductListPartAggregate.Quantity.ToString & CRLF
                                        arUField = sItemCode.Split("_")

                                        If arUField.Count >= 2 Then
                                            'Get values for OITM user fields for Anderson
                                            sLabelPrefix = ""
                                            'sDictKeyItem = 
                                            If dictItemLabels.TryGetValue(oProductListPartAggregate.ExpandedSubItemQuestionIdTag, sAndersonLabel) Then
                                                Try
                                                    sLabelPrefix = sAndersonLabel.Substring(0, 2)
                                                Catch ex As Exception
                                                    sLabelPrefix = ""
                                                End Try
                                            Else
                                                sAndersonLabel = ""
                                            End If

                                            sItemPrefix = sItemCode.Substring(0, 2)
                                            If dBaseCost = 0 Then
                                                'try to get price from "Price" field
                                                dBaseCost = CDbl(GetExtraFieldData(oProductListPartAggregate, "Price"))

                                            End If
                                            Select Case sLabelPrefix
                                                Case "BD", "UC", "UG", "DI"
                                                    If sItemPrefix <> sLabelPrefix Then
                                                        Dim ex As New Exception("Invalid Resource: " & sItemCode)
                                                        Throw ex
                                                    End If
                                                    jsUDF = New JsonObject
                                                    jsUDF("Value") = sItemCode
                                                    jsUDF("Quantity") = oProductListPartAggregate.Quantity.ToString
                                                    If sLabelPrefix = "BD" Then
                                                        jsUDF("UDFName") = "U_JC1_" & sLabelPrefix & "_BaseDoor"
                                                        jsUDFArray.Add(jsUDF)
                                                        'get the rounded width and height
                                                        jsUDF = New JsonObject
                                                        dRD_DoorWidth = CDbl(GetExtraFieldData(oProductListPartAggregate, "RD_DoorWidth"))
                                                        jsUDF("UDFName") = "U_JC1_" & "RD_DoorWidth"
                                                        jsUDF("Value") = dRD_DoorWidth.ToString()
                                                        jsUDFArray.Add(jsUDF)
                                                        '
                                                        jsUDF = New JsonObject
                                                        dRD_DoorHeight = CDbl(GetExtraFieldData(oProductListPartAggregate, "RD_DoorHeight"))
                                                        jsUDF("UDFName") = "U_JC1_" & "RD_DoorHeight"
                                                        jsUDF("Value") = dRD_DoorHeight.ToString()
                                                        jsUDFArray.Add(jsUDF)
                                                    ElseIf sLabelPrefix = "UG" Then
                                                        If sAndersonLabel = "UG_Glass" Then
                                                            jsUDF("UDFName") = "U_JC1_UG_Glass"
                                                            jsUDF("Value") = sItemCode
                                                            jsUDFArray.Add(jsUDF)
                                                            jsUDF = New JsonObject
                                                            jsUDF("UDFName") = "U_JC1_UG_Glass_QTY"
                                                            jsUDF("Value") = oProductListPartAggregate.Quantity.ToString
                                                            jsUDFArray.Add(jsUDF)
                                                        End If
                                                    ElseIf sLabelPrefix = "DI" Then
                                                        jsUDF("UDFName") = "U_JC1_DI_SODiscount"
                                                        jsUDF("Value") = CStr(Math.Round(dBaseCost / dTotPriceAlternate * -100, 2))
                                                        jsUDFArray.Add(jsUDF)
                                                    ElseIf sLabelPrefix = "UC" Then
                                                        jsUDF("UDFName") = "U_JC1_" & sAndersonLabel
                                                        jsUDF("Value") = sItemCode
                                                        jsUDFArray.Add(jsUDF)
                                                        If UCase(sAndersonLabel) = UCase("UC_ExtraStrut") Then
                                                            'Populate extra quantity field
                                                            jsUDF = New JsonObject
                                                            jsUDF("UDFName") = "U_JC1_UC_ExtraStrut_QTY"
                                                            jsUDF("Value") = oProductListPartAggregate.Quantity.ToString
                                                            jsUDFArray.Add(jsUDF)
                                                        End If
                                                    End If



                                                    If sLabelPrefix = "UG" Then
                                                        dPrice = dBaseCost * oProductListPartAggregate.Quantity
                                                    ElseIf UCase(sAndersonLabel) = UCase("UC_ExtraStrut") Then
                                                        dPrice = dBaseCost * oProductListPartAggregate.Quantity
                                                    Else
                                                        dPrice = dBaseCost
                                                    End If
                                                    dTotPriceAlternate += dPrice

                                                Case Else

                                                    'do nothing - not a valid prefix for Anderson so skip resources
                                            End Select

                                        End If

                                        GoTo next_item
                                    End If 'end of special handling for Anderson Resources


                                    If QuestionIDTag = "SAPBOMCODE" Then
                                        If BomOverrideItem.Trim = "" Then
                                            BomOverrideItem = sItemCode
                                            QuestionIDTag = ""
                                        End If
                                    End If

                                    If i = 1 And j = 1 And sBomType = "SAPBOMCODE" Then
                                        'This will pick up the item code from the first question even if it is not displayed
                                        'sBomType value must be set in B1
                                        If BomOverrideItem.Trim = "" Then
                                            BomOverrideItem = sItemCode
                                        End If

                                    End If

                                    'Handle concatenated Description from 
                                    If UCase(oProductListPartAggregate.Category) = "B1_DESC_1" Then
                                        B1_Desc_1 = oProductListPartAggregate.ItemDescription
                                    End If

                                    If UCase(oProductListPartAggregate.Category) = "B1_DESC_2" Then
                                        B1_Desc_2 = oProductListPartAggregate.ItemDescription
                                    End If


                                    If UCase(oProductListPartAggregate.Category) = "BASE ROLLS" And sCompanyCustomized = "USTC" Then
                                        USTC_PopulateJSUDFArray(oProductListPartAggregate, jsUDFArray)
                                    End If

                                    'Determine if this is a material or operation
                                    ePPSTrantype = PPSTranType.Skip

                                    If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Item Then
                                        ePPSTrantype = PPSTranType.Material
                                    Else
                                        'segments not used in standard B1 yet
                                        'If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Segment Then
                                        '    ePPSTrantype = PPSTranType.Operation
                                        'End If

                                        If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Segment Then
                                            'Add to smart part array
                                            smartpartItem = New JsonObject
                                            smartpartItem("ItemCode") = oProductListPartAggregate.ItemName
                                            smartpartItem("Value") = oProductListPartAggregate.ItemDescription
                                            smartpartItem("Category") = oProductListPartAggregate.Category
                                            smartpartItem("Quantity") = oProductListPartAggregate.Quantity

                                            smartpartArray.Add(smartpartItem)

                                        End If
                                        If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Stage Or oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Resource Then

                                            sSeg = ";ItemId:" & sItemCode.Trim
                                            sJC1BOM &= sSeg
                                            sSeg = ";Quantity:" & oProductListPartAggregate.Quantity.ToString
                                            sJC1BOM &= sSeg
                                        End If
                                    End If

                                    If ePPSTrantype = PPSTranType.Material Then 'material

                                        If sFirstItemDesc = "" Then
                                            If IsNothing(oProductListPartAggregate.ItemDescription) Then
                                                'leave blank
                                            Else
                                                sFirstItemDesc = oProductListPartAggregate.ItemDescription.Trim
                                            End If

                                        End If

                                        If sItemGroup = FIRSTITEMGROUP And sFirstItemGroup = "" Then
                                            'Look up the item group of the first item to use on BOM
                                            ValidateItemCode(sItemCode.Trim, oCompany, sFirstItemGroup, sFirstItemUOM)
                                            sFirstItemCode = sItemCode
                                        End If

                                        dTotalFeet = 0
                                        dQty = oProductListPartAggregate.Quantity / dQtyDivide
                                        GetMetalMaxQty(oProductListPartAggregate, dQty, mmInches, mmFeet, mmPieces)

                                        sSeg = ";ItemId:" & sItemCode.Trim
                                        sJC1BOM &= sSeg
                                        sSeg = ";Quantity:" & dQty.ToString
                                        sJC1BOM &= sSeg

                                        dQty = oProductListPartAggregate.Quantity / dQtyDivide

                                        dPrice2 = 0
                                        If bQuoteBuilder Then 'Quotebuilder

                                            dPrice = oProductListPartAggregate.BaseCost

                                            If oProductListPartAggregate.ItemAdjustmentPercent <> 0 Then
                                                dPrice = dPrice * oProductListPartAggregate.ItemAdjustmentPercent / 100
                                            End If

                                            For Each OneExtraField In oProductListPartAggregate.ExtraFieldData
                                                sFieldName = OneExtraField.Name
                                                sFieldValue = OneExtraField.Value
                                                Select Case UCase(sFieldName)
                                                    'Case UCase("JC1_CISNotInBOM")
                                                    '    If sFieldValue = "Y" Or sFieldValue <> "0" Then
                                                    '        bCISNotInBOM = True
                                                    '        'dPrice = 0 'This item will not total into the price
                                                    '        'it will be added as a line item after the BOM
                                                    '    ElseIf sFieldValue = "N" Then
                                                    '        bCISNotInBOM = False
                                                    '    Else
                                                    '        bCISNotInBOM = False
                                                    '    End If
                                                    Case "Price"
                                                        dPrice2 = OneExtraField.Value
                                                    Case "dealerprice"
                                                        If iDealerId <> 1 Then
                                                            dPrice = sFieldValue
                                                        End If
                                                End Select
                                            Next

                                            If dPrice2 = 0 Then
                                                dPrice2 = GetExtraFieldData(oProductListPartAggregate, "Price")
                                                If dPrice2 = 0 And dPrice <> 0 Then
                                                    dPrice2 = dPrice
                                                End If
                                            Else
                                                'dPrice2 <> 0 
                                                dPrice2 = dPrice2
                                            End If

                                            bCISNotInBOM = CheckIfNotInBOM(oProductListPartAggregate, True, jsNotInBOM, sItemCode, oProductListPartAggregate.Quantity, dPrice2)
                                            If bCISNotInBOM Then
                                                'handling for Anderson
                                                'Exclude from price?? 
                                                'dTotPriceAlternate += (dPrice * dQty)

                                            Else '  Configurator not quotebuilder
                                                If dPrice2 <> 0 Then
                                                    dTotPriceAlternate += (dPrice2 * dQty)
                                                Else
                                                    dTotPriceAlternate += (dPrice * dQty)
                                                End If

                                            End If

                                            dLineTot = dPrice * dQty
                                            dTotPrice = dTotPrice + dLineTot

                                        Else 'Configurator

                                            lQty.Add(oProductListPartAggregate.Quantity)

                                            For Each OneExtraField In oProductListPartAggregate.ExtraFieldData

                                                sFieldName = OneExtraField.Name
                                                sFieldValue = OneExtraField.Value
                                                dFeet = 0
                                                dInches = 0
                                                dTotalFeet = 0

                                                Select Case sFieldName

                                                    Case "Cut Length FT"
                                                        Try
                                                            dFeet = sFieldValue
                                                        Catch
                                                            dFeet = 0
                                                        End Try
                                                        lFeet.Add(dFeet)

                                                    Case "Cut Length IN"
                                                        Try
                                                            dInches = sFieldValue
                                                        Catch
                                                            dInches = 0
                                                        End Try
                                                        lInches.Add(dInches)

                                                    Case "Total FT"
                                                        Try
                                                            dTotalFeet = sFieldValue
                                                        Catch
                                                            dTotalFeet = 0
                                                        End Try

                                                        If dTotalFeet > 0 Then
                                                            dTotalFeet = dTotalFeet
                                                        End If

                                                        lTotalFeet.Add(dTotalFeet)

                                                    Case "Price"
                                                        Try
                                                            dPrice = sFieldValue
                                                        Catch
                                                            dPrice = 0
                                                        End Try

                                                        If UCase(sCompanyCustomized) = "METALMAX" Then
                                                            'set all prices to zero per metalmax request
                                                            dPrice = 0
                                                        End If

                                                        lPrices.Add(dPrice)

                                                        Try
                                                            dLineTot = dPrice * dQty
                                                            dTotPrice = dTotPrice + dLineTot
                                                        Catch ex As Exception
                                                            dTotPrice = dTotPrice
                                                        End Try

                                                    Case "Item Cost"
                                                        Try
                                                            dCost = sFieldValue
                                                        Catch
                                                            dCost = 0
                                                        End Try

                                                        Try
                                                            dLineTot = dCost * dQty
                                                            dTotCost = dTotCost + dLineTot
                                                        Catch ex As Exception
                                                            dTotCost = dTotCost
                                                        End Try


                                                End Select

                                            Next

                                        End If
                                    ElseIf oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Segment Then
                                        'if a segment then get "PRICE" extra field and add to total                                      
                                        dPrice = GetExtraFieldData(oProductListPartAggregate, "Price")
                                        dQty = oProductListPartAggregate.Quantity
                                        dLineTot = dPrice * dQty
                                        dTotPrice = dTotPrice + dLineTot
                                        If UCase(oProductListPartAggregate.Category) = "SERIES" And bVndMkBuy Then
                                            sSeries = oProductListPartAggregate.ItemName
                                        End If
                                    End If

                                Case CIS_API.ProductListItemType.QUESTIONPART_TYPE

                                    oProductListPartQuestion = oProductListItem2
                                    QuestionIDTag = oProductListPartQuestion.QuestionIDTag
                                    ItemIDTag = oProductListPartQuestion.Label

                                    If QuestionIDTag = "MANUF" Then

                                        sMainSupplier = oProductListPartQuestion.Answers(0).AnswerIDTag
                                    End If

                                    If oProductListPartQuestion.QuestionIDTag = "SAPBOMCODE" Then
                                        QuestionIDTag = "SAPBOMCODE"
                                        'BomOverrideItem = the first item in list
                                    Else
                                        QuestionIDTag = ""

                                    End If




                                    If oProductListPartQuestion.QuestionIDTag = "SAPB1UOM" Then
                                        Try
                                            SAPB1UOM = oProductListPartQuestion.Answers(0).NumericValue
                                        Catch ex As Exception
                                        End Try
                                    End If

                                    If bBomAnsDesc = True Then
                                        If Left(UCase(oProductListPartQuestion.QuestionIDTag.Trim), 4) = "NAME" Then
                                            DescriptionOverwrite = ""
                                            For Each oCAnswerText In oProductListPartQuestion.Answers
                                                If DescriptionOverwrite = "" Then
                                                    DescriptionOverwrite = oCAnswerText.Description
                                                    Exit For
                                                End If
                                            Next
                                        End If
                                    End If

                                    If bIncludeQuestion = True Then

                                        sAnswerText = " " & sAnswerText & oProductListPartQuestion.Label & sQASeparator & " "
                                    End If

                                    For Each oCAnswerText In oProductListPartQuestion.Answers
                                        If oProductListPartQuestion.QuestionIDTag = "SAPB1QTY" Then
                                            Try
                                                dB1Qty = CDbl(oCAnswerText.Description)
                                                sSAPB1QTY = oCAnswerText.Description
                                            Catch ex As Exception
                                                'dB1Qty = 1
                                            End Try


                                        End If

                                        sAnswerText = " " & sAnswerText & oCAnswerText.Description & sAnswerSeparator & " "




                                    Next

                                    sAnswerText = sAnswerText & CRLF

                            End Select

                            sFieldName = ""
next_item:
                        Next

Skip_no_Contents:

                End Select

            Next



            sLoc = "20"
            'Unit of Measure
            'Currently only used by USTC
            sUOM = ""

            If IsNumeric(SAPB1UOM) Then
                'This is for USTC
                'Set default UOM
                Try
                    iUOM = CInt(SAPB1UOM)
                    UOMGroup = sUOMArray(iUOM)
                Catch ex As Exception
                    UOMGroup = ""
                End Try

                If UOMGroup = "EA" Then
                    sUOM = "EA"
                ElseIf UOMGroup = "LENGTH" Then
                    sUOM = "MT"
                End If
            End If

            sLoc = "25"

            IsItABuyItem(bBuy, sFirstItemCode)

            sLoc = "30"

            If sBomType = "SPOrder" Then
                'Handle Special Order

                'Add these contents to the special production order array.
                If IsNothing(oSPOrderContents) Then
                    oSPOrderContents = New CIS_API.clsProductListQuestion()
                    ReDim oSPOrderContents(0)
                Else
                    ReDim Preserve oSPOrderContents(oSPOrderContents.Length)
                End If
                oSPOrderContents(oSPOrderContents.Length - 1) = oBomContents
                Dim firstContent As CIS_API.clsProductListQuestion
                firstContent = oBomContents(0)
                Dim firstAggregate As CIS_API.clsProductListPartAggregate
                firstAggregate = firstContent.Contents(0)
                sBOM = firstAggregate.ItemName
                Return sBOM

            ElseIf sBomType = "SAPBOMCODE" Then

                Return BomOverrideItem

            Else

                'Handle as a regular BOM
                If bBOMSmtPt = True Or sBOMSmtPt = "DUPECHECK" Then

                    'If bVndSmtPt Then
                    'sSmartPartItemCode = ""
                    'ar = oProducListConfig.SmartPart.Trim.Split("-")
                    'For i = 0 To ar.Length - 1
                    '    If ar(i) <> "$" Then
                    '        If i > 0 Then
                    '            sSmartPartItemCode = sSmartPartItemCode & "-"
                    '        End If
                    '        sSmartPartItemCode = sSmartPartItemCode & ar(i)
                    '    End If
                    'Next
                    '''''

                    'bItemFound = GetItemByItemCode(oCompany, sSmartPartItemCode.Trim, sBOM, oProducListConfig.SmartPart.Trim)
                    'Else
                    bItemFound = GetItemByItemCode(oCompany, oProducListConfig.SmartPart.Trim, sBOM, oProducListConfig.SmartPart.Trim)

                Else

                    sLoc = "30.1"
                    If bBOMSmtPt Then
                        sTempItem = oProducListConfig.SmartPart.Trim
                    Else
                        sTempItem = ""
                    End If
                    If sBOM = "" And B1BOM <> "" Then
                        sBOM = B1BOM
                    End If
                    bItemFound = GetItemByJC1BOM(oCompany, sJC1BOM, sBOM, sTempItem, oProducListConfig)
                End If

                sLoc = "30.2"

                If sBOM = "" And bItemFound = False Then
                    sNewItemCode = CreateBOM_Id(oCompany)
                Else
                    sNewItemCode = sBOM
                End If

                sDescription = HandleItemDescription(oProducListConfig, B1_Desc_1, B1_Desc_2, sFirstItemGroup, sFirstItemDesc, sNewItemCode, sSmartpartDesc)

                sLoc = "40"
                If bItemFound = True Then
                    'If 

                    If bBOMSmtPt = True Then
                        sLoc = "40.1"
                        'Check if Bom exists or the product list has changed
                        'If bVndSmtPt Then
                        '    CheckSmartPartProductList(sSmartPartItemCode.Trim, sJC1BOM, oCompany, oProducListConfig, oProducListConfigContents, bIntegration, sIntegration, sBomType, dQtyDivide, sDescription)
                        'Else


                        Trace.WriteLine("Start")
                        Trace.WriteLine(sBomType)
                        Trace.WriteLine(sJC1BOM)
                        Trace.WriteLine(oProducListConfig.ToString)
                        Trace.WriteLine(oProducListConfigContents.Length.ToString)

                        If bBuy = False Then
                            '
                            'If bBomExists = False And bBuy = False Then
                            '    CreateBOM(oProducListConfig, oProducListConfigContents, sBOM, oCompany, bIntegration, sIntegration, sBomType, dQtyDivide)
                            'Else
                            '    'not needed
                            '    'If sCompanyCustomized = "ANDERSON" Then
                            '    '    'Update BOM Item List
                            '    'End If

                            'End If

                            CheckSmartPartProductList(oProducListConfig.SmartPart.Trim, sJC1BOM, oCompany, oProducListConfig, oProducListConfigContents, bIntegration, sIntegration, sBomType, dQtyDivide, sDescription)
                        End If

                        'End If

                    ElseIf sBOMSmtPt = "DUPECHECK" Or B1BOM <> "" Then

                        sLoc = "40.2"
                        CheckSmartPartProductList(sBOM, sJC1BOM, oCompany, oProducListConfig, oProducListConfigContents, bIntegration, sIntegration, sBomType, dQtyDivide, sDescription)
                        sLoc = "40.3"
                    End If
                    bCreate = False
                Else 'not found
                    bCreate = True
                End If

                sLoc = "45"



                'USTC_PopulateJSUDFArray(oProducListConfig, jsUDFArray)

                sLoc = "47"

                If sCompanyCustomized = "PLASTPRO" Then
                    'sQuestionsAnswers = sQuestionsAnswers.Replace("''", "\'")
                    'sQuestionsAnswers = sQuestionsAnswers.Replace("''", "'")
                    sAnswerText = sQuestionsAnswers2
                End If
                '

                dtcheck2 = Now


                If bCreate = False Then
                    sLoc = "50"


                    ''If sCompanyCustomized = "ANDERSON" Or sBOMSmtPt = "DUPECHECK" Or bVndMkBuy Then
                    ''This is probably needed every time in case anything changes - even Description.

                    CreateOrUpdateBOM_OITM(oCompany, sBOM, oProducListConfig.SmartPart, sDescription, sFirstItemGroup, sPlanningSystem, ManageSerial, ManageBatch, sJC1BOM, bIntegration, sIntegration, sBomType, sBomWhse, sAnswerText, jsUDFArray, True, UOMGroup, sUOM, sSmartpartDesc, oProducListConfig)
                    ''End If



                    'BOM could exist but if not then create it
                    'sSQL = "select * from oitt where  Code = '" & sBOM & "'"

                    ''''Not sure this section would ever be executed

                    If bServiceLayer Then
                        bBomExists = True
                        s = "ProductTrees('" & sBOM & "')?$select=TreeCode"
                        Try
                            jso = Get_PostJson("GET", s)
                        Catch ex As Exception
                            Dim ex1 As New Exception("ProductTrees. Query: " & s & " ")
                            Throw ex1
                        End Try

                        Try
                            Dim sTreeCode As String = jso("TreeCode")
                        Catch ex As Exception
                            bBomExists = False
                        End Try
                    Else
                        sSQL = "select * from oitt where  ""Code"" = '" & sBOM & "'"
                        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

                        rs.DoQuery(sSQL)

                        If rs.RecordCount > 0 Then
                            bBomExists = True
                        Else
                            bBomExists = False

                        End If
                    End If

                    If bBomExists = False Then
                        'Create the BOM - not needed if buying.
                        If jsNotInBOM.Count <> oProducListConfigContents(0).Contents.Count Then
                            CreateBOM(oProducListConfig, oProducListConfigContents, sBOM, oCompany, bIntegration, sIntegration, sBomType, dQtyDivide, sFirstItemCode)
                        Else
                            'no items in BOM so Skip
                            sBOM = ""
                            GoTo Skip_BOM
                        End If


                    End If

                Else 'bCreate = true
                    sLoc = "60"
                    If bBOMSmtPt = True Then
                        sBOM = oProducListConfig.SmartPart.Trim

                        If sBOM.Length > 50 Then
                            'too long to be an ItemCode
                            sMsg = "Smart Part Item Code too long. Must be <= 50.  " & sBOM
                            Dim ex2 As New Exception("GetOrCreateBOM_API: " & sMsg) ' & " " & sFieldName)
                            Throw ex2
                        End If

                        If sBOM.Trim = "" Then
                            If sCompanyCustomized = "ANDERSON" Then
                                '    'Blank BOM OK for Anderson - If there are no BOM items in the product list.
                            Else
                                sMsg = "Smart Part Item Number Blank in Configuration! " & sBOM
                                Dim ex1 As New Exception("GetOrCreateBOM_API: " & sMsg) ' " " & sFieldName)
                                Throw ex1
                            End If

                        End If

                    Else
                        'Not Smartpart
                        If sBOM = "" Then
                            If sNewItemCode = "" Then
                                sBOM = CreateBOM_Id(oCompany)
                            Else
                                sBOM = sNewItemCode
                            End If

                        End If

                    End If


                    'Create the BOM item
                    sLoc = "70"

                    If sFirstItemGroup.Trim = "" Then
                        sFirstItemGroup = sItemGroup
                    End If
                    CreateOrUpdateBOM_OITM(oCompany, sBOM, oProducListConfig.SmartPart, sDescription, sFirstItemGroup, sPlanningSystem, ManageSerial, ManageBatch, sJC1BOM, bIntegration, sIntegration, sBomType, sBomWhse, sAnswerText, jsUDFArray, False, UOMGroup, sUOM, sSmartpartDesc, oProducListConfig)



                    'Create the BOM
                    sLoc = "80"
                    SetStatusBarMessage(oApplication, "CreateBOM(oProducListConfig ")
                    If bBuy = False Then
                        'Create the BOM - not needed if buying.
                        If jsNotInBOM.Count <> oProducListConfigContents(0).Contents.Count Then
                            CreateBOM(oProducListConfig, oProducListConfigContents, sBOM, oCompany, bIntegration, sIntegration, sBomType, dQtyDivide, sFirstItemCode)
                        Else
                            'no items in BOM so Skip
                            sBOM = ""
                            GoTo Skip_BOM
                        End If

                    End If


                End If

                If bBuy Then
                    'Update vendor smart parts:
                    HandleVendorSmartPart(oProducListConfig, smartpartArray, sSeries, sFirstItemCode)
                End If

                sLoc = "90"

                If sCompanyCustomized = "ANDERSON" Then 'Or sCompanyCustomized = "LUXWALL"  ????????
                    dTotPrice = dTotPriceAlternate
                End If
                If bVndSmtPt Then
                    Return sSmartPartItemCode
                Else
                    Return sBOM
                End If
Skip_BOM:


            End If
        Catch ex As Exception
            sMsg = "GetOrCreateBOM_API: " & sLoc & " " & ex.Message & " " & ex.StackTrace
            Trace.WriteLine(sMsg)
            Trace.WriteLine("Stacktrace: " & ex.StackTrace)
            If Not IsNothing(oProducListConfig) Then
                Trace.Write("Product list: ")
                Trace.WriteLine(oProducListConfig.ToString)
            End If
            Trace.Flush()
            Dim ex1 As New Exception(sMsg) ' & " " & sFieldName)
            Throw ex1

        End Try

    End Function
    Private Sub HandleVendorSmartPart(oProducListConfig As CIS_API.clsProductListConfig, smartpartArray As JsonArray, sSeries As String, sBOM As String)
        Dim sSmartPartTemplateIn, sSmartPartTemplate As String, jsArray As JsonArray, jsObject As JsonObject
        Dim sCISSegment, sKey As String, i, j As Integer
        Dim templateResponse As CIS_API.clsGetConfigurationTemplateDataResponse
        Dim dictSmartPart As Dictionary(Of String, String)
        Dim rs, rs2, rs3 As SAPbobsCOM.Recordset, sSQL, sSQL2, sSQL3, sVendor, sSubstitute, sVendorMap, sVendorMapArray() As String
        Dim sVendorSegmentCategory, sVendorSegmentItem As String, sVendorSegmentValue As String, sVendorDelimiter As String = "-"
        Dim sVendorSmartPart As String = "", oItem As SAPbobsCOM.Items, oAtlCat As SAPbobsCOM.AlternateCatNum, iret, ierr As Integer, serr, sMsg As String
        Try

            'For each segment translate to vendor value using the dictionary by segment lookup
            'Store the new vendor smart part in the configured item.

            'get list of vendors with templates for the SERIES
            rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)
            rs2 = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)
            rs3 = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)

            'sSQL = "SELECT T0.""ItemCode"", T0.""CardCode"", T0.""Substitute"", T0.""Descriptio"" FROM OSCN  T0 WHERE T0.""ItemCode"" = '" & sFirstItemCode & "'"
            sSQL = "SELECT T0.""ItemCode"", T0.""CardCode"", T0.""Substitute"", T0.""U_FormatString"" FROM OSCN  T0 WHERE T0.""ItemCode"" = '" & sFirstItemCode & "'"
            rs.DoQuery(sSQL)
            Do While Not rs.EoF
                'For each Vendor
                sVendor = rs.Fields.Item(1).Value
                sSubstitute = rs.Fields.Item(2).Value
                sVendorMap = rs.Fields.Item(3).Value
                sVendorMapArray = sVendorMap.Split(",")
                sVendorSmartPart = ""
                'iterate the vendor template 
                For j = 0 To sVendorMapArray.Count - 1
                    'For each Series/Category in the vendor map

                    '1. Find the itemcode from the Category in the configuration smartpart
                    sVendorSegmentCategory = sVendorMapArray(j) 'Vendor Segment/Category from map - from Series lookup
                    sVendorSegmentItem = getVendorSegmentItem(sVendorSegmentCategory, smartpartArray)
                    If sVendorSegmentItem = "" Then
                        GoTo next_seg 'no itemcode found in CIS so skip segment
                    End If

                    '2. Look up the Vendor segment value
                    sVendorSegmentValue = ""
                    sSQL2 = "SELECT T1.""Substitute"" FROM OITM T0  INNER JOIN OSCN T1 ON T0.""ItemCode"" = T1.""ItemCode"" WHERE T0.""ItemCode"" = '" & sVendorSegmentItem & "' and  T1.""CardCode"" = '" & sVendor & "'"
                    rs2.DoQuery(sSQL2)
                    If rs2.RecordCount > 1 Then
                        'This is an duplicate error. The Vendor has more that one entry for a given Item.
                        'Or maybe this can never happen!
                        sMsg = " Duplicate Catalog Vendor: " & sVendor & " Category: " & sVendorSegmentItem
                        Dim ex As New Exception(sMsg)
                        Throw ex
                    ElseIf rs.RecordCount > 0 Then
                        sVendorSegmentValue = rs2.Fields.Item(0).Value 'The substitue segment value
                    End If

                    '3. Append to the vendor smart part
                    If sVendorSegmentValue.Trim <> "" Then
                        If sVendorSmartPart.Trim = "" Then
                            'Do nothing - this is the first segment so no delimiter
                        Else
                            sVendorSmartPart = sVendorSmartPart & sVendorDelimiter
                        End If
                        sVendorSmartPart = sVendorSmartPart & sVendorSegmentValue
                    End If
next_seg:
                Next

                'Update the vendor smart part for the configured item BOM
                oAtlCat = oCompany.GetBusinessObject(BoObjectTypes.oAlternateCatNum)
                sSQL3 = "SELECT * FROM OSCN T0 WHERE T0.""ItemCode"" = '" & oProducListConfig.SmartPart.Trim & "' and  T0.""CardCode"" = '" & sVendor & "'"
                rs3.DoQuery(sSQL3)
                If rs3.RecordCount > 0 Then
                    'update existing
                    oAtlCat.Browser.Recordset = rs3
                    oAtlCat.Browser.MoveFirst()
                    If oAtlCat.Substitute = sVendorSmartPart Then
                        'do nothing it is already correct
                    Else
                        'update
                        oAtlCat.Substitute = sVendorSmartPart
                        oAtlCat.IsDefault = BoYesNoEnum.tYES
                        iret = oAtlCat.Update
                        If iret = 0 Then
                            'no problem
                        Else
                            oCompany.GetLastError(ierr, serr)
                            Dim ex As New Exception("Update Item: " & oProducListConfig.SmartPart.Trim & " Vendor: " & sVendor & " " & serr & " Vendor Alternate Catalog Nbr:  ")
                            Throw ex
                        End If

                    End If


                Else
                    oAtlCat = oCompany.GetBusinessObject(BoObjectTypes.oAlternateCatNum)
                    oAtlCat.CardCode = sVendor
                    oAtlCat.ItemCode = oProducListConfig.SmartPart.Trim
                    oAtlCat.Substitute = sVendorSmartPart
                    oAtlCat.IsDefault = BoYesNoEnum.tYES
                    iret = oAtlCat.Add
                    If iret = 0 Then
                        'no problem
                    Else
                        oCompany.GetLastError(ierr, serr)
                        Dim ex As New Exception("Add Item: " & oProducListConfig.SmartPart.Trim & " Vendor: " & sVendor & " " & serr & " Vendor Alternate Catalog Nbr:  ")
                        Throw ex
                    End If

                End If

                rs.MoveNext()

            Loop



        Catch ex As Exception
            Dim ex1 As New Exception("HandleVendorSmartPart: " & ex.Message & " Stacktrace: " & ex.StackTrace)
            Throw ex1
        End Try


    End Sub
    Private Function getVendorSegmentItem(sVendorSegmentCategory As String, smartpartArray As JsonArray) As String
        Dim i As Integer, ItemCode As String, jsObject As JsonObject

        ItemCode = ""
        For i = 0 To smartpartArray.Count - 1
            jsObject = smartpartArray(i)
            If UCase(jsObject("Category")) = UCase(sVendorSegmentCategory) Then
                ItemCode = jsObject("ItemCode")
                Exit For
            End If

        Next
        Return ItemCode.Trim

    End Function
    Public Function USTC_PopulateJSUDFArray(oProductListPartAggregate As CIS_API.clsProductListPartAggregate, ByRef jsUDFArray As JsonArray)
        'Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim QuestionIDTag, sLoc, sUDFName, sUDFValue As String
        Dim oProductListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListPartQuestion, oProductListPartQuestion2 As CIS_API.clsProductListPartQuestion
        Dim jsObj As JsonObject
        Dim oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oCAnswerText As CIS_API.CAnswerText
        Dim OneExtraField As CIS_API.T_FIELDDATA

        Try
            'Populate B1 item user fields from answer based on questionIDTab

            If sCompanyCustomized = "USTC" Then
                jsUDFArray = New JsonArray
                'populate jsUDFArray for item user fields.
                For Each OneExtraField In oProductListPartAggregate.ExtraFieldData
                    Select Case OneExtraField.Name

                        Case "Pitch", "Width", "Length", "DrawingNo", "BackCover", "ToothCover", "Cord", "Material", "BeltType", "SpecConfiguration"
                            sUDFName = "U_SII_" & OneExtraField.Name
                            sUDFValue = OneExtraField.Value
                            jsObj = New JsonObject
                            jsObj("UDFName") = sUDFName
                            jsObj("Value") = sUDFValue
                            jsUDFArray.Add(jsObj)
                    End Select

Next_item1:
                Next

                '
            End If



        Catch ex As Exception
            Dim ex1 As New Exception("USTC_PopulateJSUDFArray: " & ex.Message)
            Throw ex1
        End Try


    End Function
    Public Function CheckIfNotInBOM(oProductListPartAggregate As CIS_API.clsProductListPartAggregate, bAdd As Boolean, ByRef jsNotInBOM As JsonArray, sItemCode As String, dQty As Double, dPrice As Double) As Boolean
        Dim sFieldValue As String, bCISNotInBOM As Boolean, jsNotInBOMLine As JsonObject

        If sCompanyCustomized = "ANDERSON" Or sCompanyCustomized = "LUXWALL" Then


            Try
                sFieldValue = GetExtraFieldData(oProductListPartAggregate, "JC1_CISNotInBOM")
            Catch ex As Exception
                If sCompanyCustomized = "ANDERSON" Then
                    Throw ex
                Else
                    Return False
                End If

            End Try

            If sFieldValue = "Y" Or sFieldValue <> "0" Then
                bCISNotInBOM = True
                'dPrice = 0 'This item will not total into the price
                'it will be added as a line item after the BOM
            ElseIf sFieldValue = "N" Then
                bCISNotInBOM = False
            Else
                bCISNotInBOM = False
            End If

            If bAdd And bCISNotInBOM Then

                jsNotInBOMLine = New JsonObject
                'jsNotInBOMLine("ItemCode"), "", jsNotInBOMLine("Quantity"), jsNotInBOMLine("Price")
                jsNotInBOMLine("ItemCode") = sItemCode
                jsNotInBOMLine("Quantity") = dQty.ToString
                jsNotInBOMLine("Price") = dPrice.ToString
                jsNotInBOM.Add(jsNotInBOMLine)

            End If

            Return bCISNotInBOM

        Else

            Return False
        End If


    End Function

    Private Function GetExtraFieldData(oProductListPartAggregate As CIS_API.clsProductListPartAggregate, sFieldNameIn As String) As Object
        Dim pValue As Object

        For Each OneExtraField In oProductListPartAggregate.ExtraFieldData
            If UCase(sFieldNameIn) = UCase(OneExtraField.Name) Then
                pValue = OneExtraField.Value
                Return pValue
            End If
        Next

        pValue = 0
        Return pValue

    End Function
    Private Function PopulateExtraFieldData(oProductListPartAggregate As CIS_API.clsProductListPartAggregate, ByRef oThisLine As Jayrock.Json.JsonObject) As Boolean
        Dim pValue As Object, sFieldName, sValue As String
        Dim oProductListItem As CIS_API.clsProductListItem

        Try

            'oProductListPartAggregate = oProductQuestion.Contents(0)

            If UCase(sCompanyCustomized) = "LUXWALL" And bCompanyCustomized = True Then
                'Get the first aggregate in the Product List

                For Each OneExtraField In oProductListPartAggregate.ExtraFieldData
                    sFieldName = UCase(OneExtraField.Name)

                    Select Case sFieldName
                        Case UCase("Width")
                            If IsNumeric(OneExtraField.Value) Then
                                oThisLine("U_JC1_Width") = CDbl(OneExtraField.Value)
                            End If
                        Case UCase("Height")
                            If IsNumeric(OneExtraField.Value) Then
                                oThisLine("U_JC1_Height") = CDbl(OneExtraField.Value)
                            End If
                        Case UCase("HT")
                            oThisLine("U_JC1_HT") = CStr(OneExtraField.Value)
                        Case UCase("HS")
                            oThisLine("U_JC1_HS") = CStr(OneExtraField.Value)
                        Case UCase("SQFT")
                            If IsNumeric(OneExtraField.Value) Then
                                oThisLine("U_JC1_SQFT") = CDbl(OneExtraField.Value)
                            End If
                        Case UCase("LF")
                            If IsNumeric(OneExtraField.Value) Then
                                oThisLine("U_JC1_LF") = CDbl(OneExtraField.Value)
                            End If
                        Case UCase("Aspect")
                            If IsNumeric(OneExtraField.Value) Then
                                oThisLine("U_JC1_Aspect") = CDbl(OneExtraField.Value)
                            End If
                        Case UCase("DPRating")
                            oThisLine("U_JC1_DPRating") = CStr(OneExtraField.Value)
                        Case UCase("Thickness")
                            If IsNumeric(OneExtraField.Value) Then
                                oThisLine("U_JC1_Thickness") = CDbl(OneExtraField.Value)
                            End If
                        Case UCase("Symmetry")
                            oThisLine("U_JC1_Symmetry") = CStr(OneExtraField.Value)
                        Case UCase("CapLoc")
                            oThisLine("U_JC1_CapLoc") = CStr(OneExtraField.Value)
                        Case UCase("LogoC")
                            oThisLine("U_JC1_LogoC") = CStr(OneExtraField.Value)
                        Case UCase("LogoL")
                            oThisLine("U_JC1_LogoL") = CStr(OneExtraField.Value)
                        Case UCase("Tag")
                            oThisLine("U_JC1_Tag") = CStr(OneExtraField.Value)
                        Case UCase("CapType")
                            oThisLine("U_JC1_CapType") = CStr(OneExtraField.Value)
                        Case UCase("Spec")
                            oThisLine("U_JC1_Spec") = CStr(OneExtraField.Value)
                        Case UCase("Tint")
                            oThisLine("U_JC1_Tint") = CStr(OneExtraField.Value)
                        Case UCase("Spandrel")
                            oThisLine("U_JC1_Spandrel") = CStr(OneExtraField.Value)
                    End Select
                Next
            End If

        Catch ex As Exception
            Dim ex1 As New Exception("PopulateExtraFieldData: " & ex.Message)
            Throw ex1

        End Try

    End Function
    Private Function HandleItemDescription(ByRef oProducListConfig As CIS_API.clsProductListConfig, B1_Desc_1 As String, B1_Desc_2 As String, sFirstItemGroup As String, sFirstItemDesc As String, sBOM As String, ByRef sSmartPartDesc As String) As String
        Dim iAnswers, sDescription
        Dim arCustDesc() As String


        sDescription = ""
        If IsNothing(oProducListConfig.SmartDescription) Then
            sSmartPartDesc = ""
        Else
            sSmartPartDesc = oProducListConfig.SmartDescription
        End If
        If B1_Desc_1 <> "" Then
            sDescription = B1_Desc_1
            If B1_Desc_2 <> "" Then
                sDescription = sDescription & " " & B1_Desc_2
            End If
        ElseIf bCustItemDesc Then
            If UCase(SCustItemDesc) = "SMARTPART" Then
                sDescription = oProducListConfig.ModelName & " - " & oProducListConfig.SmartPart
            ElseIf UCase(SCustItemDesc) = "MODEL" Then
                sDescription = oProducListConfig.ModelName
            ElseIf UCase(SCustItemDesc) = "MODELDESC" Then
                sDescription = oProducListConfig.ModelDescription
            ElseIf UCase(SCustItemDesc) = "SMARTPARTONLY" Then
                sDescription = oProducListConfig.SmartPart
            ElseIf UCase(SCustItemDesc) = "SMARTPARTFULL" Then
                sDescription = oProducListConfig.SmartPart & " - " & oProducListConfig.SmartDescription
            ElseIf UCase(SCustItemDesc) = "SMARTPARTDESC" Then
                sDescription = sSmartPartDesc
            ElseIf UCase(SCustItemDesc) = "TWOANSWERS" Then
                sDescription = ""
                iAnswers = 0
                'For Each oCAnswerText In oProductListPartQuestion.Answers
                '    If iAnswers >= 2 Then
                '        Exit For
                '    End If


                '    iAnswers += 1
                'Next
                'User the first two answers as the description

            Else
                sDescription = oProducListConfig.ModelName & " - " & sFirstItemDesc
            End If
        Else
            sDescription = oProducListConfig.ModelName & " - " & sBOM
        End If

        If sItemGroup = FIRSTITEMGROUP And sFirstItemGroup <> "" Then
            sItemGroup = sFirstItemGroup

        End If

        Return Left(sDescription, 200)

    End Function

    Private Sub GetMetalMaxQty(oProductListPartAggregate As CIS_API.clsProductListPartAggregate, ByRef dQty As Double, ByRef mmPieces As Double, ByRef mmFeet As Double, ByRef mmInches As Double)
        Dim sFieldName, sFieldValue As String
        Dim dTotalFeet As Double
        mmInches = 0
        mmFeet = 0
        mmPieces = 0

        If UCase(sCompanyCustomized) = "METALMAX" Then

            For Each OneExtraField In oProductListPartAggregate.ExtraFieldData
                sFieldName = OneExtraField.Name
                sFieldValue = OneExtraField.Value

                If sFieldName = "Total FT" Then
                    dTotalFeet = sFieldValue
                    If dTotalFeet > 0 Then
                        mmPieces = dQty
                        dQty = dTotalFeet * dQty
                    End If
                End If

                If sFieldName = "Cut Length FT" Then
                    mmFeet = sFieldValue
                End If


                If sFieldName = "Cut Length IN" Then
                    mmInches = sFieldValue
                End If
            Next

        End If

    End Sub




    Private Sub SetStatusBarMessage(oApplication As SAPbouiCOM.Application, sMsg As String)
        'Messages to be posted from clsCISDLL2 when in B1 Client.
        'Set bClientMessages to true to activate. 


        If bClientMessages = False Then
            Exit Sub
        End If

        If IsNothing(oApplication) Then
            Exit Sub
        End If

        Try
            oApplication.SetStatusBarMessage(sMsg, SAPbouiCOM.BoMessageTime.bmt_Medium, False)
        Catch ex As Exception

        End Try
    End Sub

    Public Function GetItemByItemCode(oCompany As SAPbobsCOM.Company, sItemCode As String, ByRef sBOM As String, Optional sSmartPart As String = "") As Boolean
        Dim sSQL, sResult As String, rs As SAPbobsCOM.Recordset, sCommand, sSmartPart2 As String, bSmartPartDupeCheck As Boolean, jsArray As JsonArray

        Dim jsItem, jsItem2 As JsonObject

        Try

            If bBOMSmtPt = False And sBOMSmtPt = "DUPECHECK" Then
                bSmartPartDupeCheck = True
                If sSmartPart.Trim = "" Then
                    Dim ex As New Exception("Smartpart blank!")
                    Throw ex
                End If
            Else
                bSmartPartDupeCheck = False
            End If

            If bServiceLayer = True Then


                If bSmartPartDupeCheck Then
                    '&$filter=startswith(U_JC1SMTPT,  'JOINED 30 AT10 3130 ARAMID CORD')

                    sCommand = "Items?$select=ItemCode,U_JC1SMTPT&$filter=startswith(U_JC1SMTPT,'" & sSmartPart & "')&$orderby=UpdateDate desc"
                Else
                    sCommand = "Items('" & sItemCode & "')?$select=ItemCode"
                End If

                jsItem = Get_PostJson("GET", sCommand)
                Try

                    If bSmartPartDupeCheck Then
                        'startswith does not check entire string
                        jsArray = jsItem("value")
                        jsItem2 = jsArray(0)
                        sBOM = jsItem2("ItemCode")
                        sSmartPart2 = jsItem2("U_JC1SMTPT")
                        If sSmartPart2 <> sSmartPart Then
                            Return False
                        End If
                    Else
                        sBOM = jsItem("ItemCode")
                    End If

                    Return True
                Catch ex As Exception
                    sBOM = ""
                    Return False
                End Try

            Else
                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


                If bSmartPartDupeCheck Then
                    sSQL = "SELECT T0.""ItemCode"" FROM OITM T0 WHERE cast(T0.""U_JC1SMTPT"" as nvarchar) = cast('" & sSmartPart & "' as nvarchar) ORDER BY T0.""UpdateDate"" desc"
                    '
                Else
                    sSQL = "Select ""ItemCode"", ""U_JC1BOM"" from OITM where ""ItemCode"" = '" & sItemCode.Trim & "'"
                End If

                rs.DoQuery(sSQL)

                If rs.RecordCount > 0 Then
                    sBOM = rs.Fields.Item(0).Value
                    sBOM = sBOM.Trim
                    Return True
                Else
                    sBOM = ""
                    Return False
                End If


            End If

        Catch ex As Exception
            Dim ex1 As New Exception("GetItemByItemCode: " & ex.Message & " | " & ex.StackTrace)
            Throw ex1

        End Try
    End Function
    Public Function GetItemByJC1BOM(oCompany As SAPbobsCOM.Company, sJC1BOM As String, ByRef sBOM As String, sItemCode As String, oProducListConfig As CIS_API.clsProductListConfig) As Boolean
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sSmartPart, sAnswr As String
        Dim sCommand As String, jsObj, jsItem As JsonObject, jsItems As JsonArray, sMsg

        Try
            sSmartPart = oProducListConfig.SmartPart
        Catch ex As Exception
            sSmartPart = ""
        End Try

        sMsg = "00"

        Try

            If bBOMForceNew Then
                'Force a new BOM ID everytime
                'Do not re-use existing BOMs
                Return False
            End If


            If bServiceLayer = True Then

                sMsg = "01"

                If sBOM <> "" Then
                    'This is coming from the validate function so the B1 BOM should exist
                    'If it does then return true to update it.
                    sCommand = "Items('" & sBOM & "')"
                    jsObj = Get_PostJson("GET", sCommand)
                    If Not IsNothing(jsObj("ItemCode")) Then
                        Return True
                    End If
                End If

                sMsg = "02"

                If sCompanyCustomized = "PLASTPRO" Then

                    sMsg = "03"
                    'If a matching BOM exists then use it. 
                    'This section will return either true or false and following code will be skipped
                    'sEncoded = sQuestionsAnswers.Replace("'", "''")
                    'sQuestionsAnswers = HttpUtility.UrlEncode(sQuestionsAnswers)

                    Try
                        sCommand = "ProductTrees?$select=TreeCode&$filter=startswith(U_JC1Hash,'" & sQuestionsHash.Substring(0, 253) & "')"
                        'sCommand = "ProductTrees?$filter=TreeCode eq 'CBM1000293'"
                        sMsg = "04"
                        jsObj = Get_PostJson("GET", sCommand)
                        jsItems = jsObj("value")
                        If jsItems.Count > 0 Then
                            jsItem = jsItems(0)
                            sBOM = jsItem("TreeCode")
                            Return True
                        Else
                            sBOM = ""
                            Return False
                        End If
                    Catch ex As Exception
                        sMsg = "05"
                        sBOM = ""
                        Return False

                    End Try

                    sMsg = "06"

                    sBOM = ""
                    Return False

                End If

                sMsg = "07"

                sCommand = "Items?$select=ItemCode&$filter=startswith(U_JC1BOM,'" & sJC1BOM.Trim & "')"
                If sItemCode.Trim <> "" Then '
                    'If checking by for smartpart dupe then look up by smartpart and get the itemcode.
                    sCommand &= " and ItemCode eq '" & sItemCode.Trim & "'"
                End If

                jsObj = Get_PostJson("GET", sCommand)
                Try
                    jsItems = jsObj("value")
                    If jsItems.Count > 0 Then
                        jsItem = jsItems(0)
                        sBOM = jsItem("ItemCode")
                        Return True
                    Else
                        sBOM = ""
                        Return False
                    End If
                Catch ex As Exception
                    sBOM = ""
                    Return False
                End Try

            Else

                sMsg = "08"
                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

                'if checking for smartpart dupe then check here
                'Customization for USTC - currently does not work for Service Layer
                If sBOMSmtPt.Trim = "DUPECHECK" Then
                    'Look up the BOM by the smartpart user field
                    'return the CBM number if existing
                    If sSmartPart.Trim = "" Then
                        Dim ex1 As New Exception("Smartpart blank!")
                        Throw ex1
                    End If
                    sSQL = "Select ""ItemCode"", ""U_JC1BOM"" from OITM where  cast(""U_JC1SMTPT"" as nvarchar(4000))  =  cast('" & sSmartPart.Trim & "' as nvarchar(4000)) "

                Else 'Normal lookup by item code
                    sSQL = "Select ""ItemCode"", ""U_JC1BOM"" from OITM where cast(""U_JC1BOM"" as nvarchar(4000)) = cast('" & sJC1BOM & "' as nvarchar(4000)) "
                    If sItemCode.Trim <> "" Then
                        sSQL &= " and  ""ItemCode"" = '" & sItemCode.Trim & "'"
                    End If
                End If

                rs.DoQuery(sSQL)

                If rs.RecordCount > 0 Then
                    sBOM = rs.Fields.Item(0).Value
                    sBOM = sBOM.Trim
                    Return True
                Else
                    sBOM = ""
                    Return False
                End If


            End If



        Catch ex As Exception
            Dim ex1 As New Exception("GetItemBYJC1BOM " & sMsg & ex.Message)
            Throw ex1
        End Try
    End Function
    Private Function getQuestionsAnswers(quoteProductId As Integer, questionAnswerList As CIS_API.clsQuestionAnswerList) As String
        Dim oProductListItem As CIS_API.clsProductListItem, sLineText As String, sAllText, sReturn As String
        Dim questionPart As CIS_API.clsProductListPartQuestion, sb, sb2 As StringBuilder, bFirst As Boolean
        Dim sDblQt As String = Chr(34) & Chr(34), sQt As String = Chr(34), sMsg As String
        '.oQuotePackage.questionAnswerList.
        Try
            bFirst = True
            sb = New StringBuilder
            sb2 = New StringBuilder

            For Each oProductListItem In questionAnswerList.Contents
                If oProductListItem.Type = CIS_API.ProductListItemType.QUESTIONPART_TYPE Then
                    questionPart = oProductListItem
                    If questionPart.QuoteProductId = quoteProductId Or quoteProductId = 0 Then
                        'if 0 then this list is coming from the configuration so no need to filter
                        If bFirst = True Then
                            bFirst = False
                        Else
                            'sb.Append(";")
                        End If
                        sLineText = questionPart.Text
                        sb2.AppendLine(sLineText)
                        sLineText = Replace(sLineText, vbLf, "")
                        sLineText = sLineText & vbLf
                        sb.Append(sLineText)
                    End If
                End If
            Next

            sQuestionsAnswers = sb.ToString.Trim
            sQuestionsAnswers2 = sb2.ToString
            sQuestionsAnswersEnc = HttpUtility.HtmlEncode(sQuestionsAnswers)
            sQuestionsHash = CompressAndHashTo255(sQuestionsAnswersEnc)

            Return sQuestionsAnswers

        Catch ex As Exception
            sMsg = "getQuestionsAnswers: " & ex.Message & " Confirm bin/Brotli.Core.dll and bin/runtimes/win/native/brolib64.dll exist"
            Dim ex1 As New Exception(sMsg)
            If sCompanyCustomized = "PLASTPRO" Then
                Throw ex1
            End If
            Return ""
            'no problem just skip
        End Try

    End Function
    Function CompressAndHashTo255(input As String) As String
        ' Step 1: Compress with Brotli
        Dim inputBytes As Byte() = Encoding.UTF8.GetBytes(input)
        Dim compressedBytes As Byte()
        Dim MemoryStream As New MemoryStream()
        Dim brotliStream As New BrotliStream(MemoryStream, CompressionMode.Compress, 11)


        brotliStream.Write(inputBytes, 0, inputBytes.Length)
        brotliStream.Flush() ' Explicitly flush to ensure data is written
        compressedBytes = MemoryStream.ToArray()

        ' Step 2: Convert to hex
        Dim hexString As String = BitConverter.ToString(compressedBytes).Replace("-", "").ToLower()

        ' Step 3: Create SHA256 hash (64 chars)
        Dim sha256 As SHA256 = SHA256.Create()
        Dim hashBytes As Byte() = sha256.ComputeHash(Encoding.UTF8.GetBytes(hexString))
        Dim hashString As String = BitConverter.ToString(hashBytes).Replace("-", "").ToLower()

        ' Step 4: Pad to 255 chars with first char of hash
        Return hashString.PadRight(255, hashString(0))
    End Function

    Function StringToHex(input As String) As String
        Dim hexString As New System.Text.StringBuilder
        For Each c As Char In input
            hexString.Append(Asc(c).ToString("X2"))
        Next
        Return hexString.ToString()
    End Function
    Private Sub CheckSmartPartProductList(sItemCode As String, sJC1BOM As String, oCompany As SAPbobsCOM.Company, oProducListConfig As CIS_API.clsProductListConfig, oContents As CIS_API.clsProductListQuestion(), bIntegration As Boolean, sIntegration As String, sBOMType As String, dQtyDivide As Decimal, sDescription As String)
        Dim sSQL, sJC1BOMNew As String, rs As SAPbobsCOM.Recordset, sBOM
        Dim iRet, ierr As Integer, sErr As String, bFound As Boolean, i, c As Integer
        Dim bBOM_OK As Boolean, sBody As String, bFirst As Boolean
        Dim oOITM As SAPbobsCOM.Items, oBOM As SAPbobsCOM.ProductTrees
        Dim jsItem, jsBOM, ProductTreeStage As JsonObject, ProductTreeStages, ProductTreeLines As JsonArray
        Dim bAddBom As Boolean, sMethod, sItemCode2, sSmartpart As String, s, ar() As String
        Dim NewProductTreeLines As JsonArray

        If bBuy = True Then
            Exit Sub
        End If


        sSmartpart = oProducListConfig.SmartPart.Trim()

        Try

            If sBOMType = "None" Then
                Exit Sub
            End If

            If sCompanyCustomized = "PLASTPRO" Then
                bBOM_OK = GetItemByJC1BOM(oCompany, sJC1BOM, sBOM, sItemCode, oProducListConfig)
            ElseIf sCompanyCustomized = "ANDERSON" Or sCompanyCustomized = "PROCAMED" Or sBOMSmtPt = "DUPECHECK" Then
                bBOM_OK = True

                ar = oProducListConfig.SmartPart.Trim.Split("-")
                If ar.Count = 1 And bVndMkBuy = True Then
                    'No BOM - Just the Series Item.
                    Exit Sub
                End If

            Else
                bBOM_OK = GetItemByJC1BOM(oCompany, sJC1BOM, sBOM, sItemCode, oProducListConfig)
                If sCompanyCustomized = "EVENLITE" Then
                    'Rebuild the BOM everytime for Evenlite
                ElseIf bVndMkBuy = False Then
                    Exit Sub
                    'else
                End If

            End If

            sJC1BOMNew = ""

            Trace.WriteLine(sItemCode)



            jsBOM = GetOneBOM(oCompany, sItemCode, oBOM, bAddBom)

            NewProductTreeLines = HandleBOMItemsSL(jsBOM, oProducListConfig, oContents, bIntegration, sIntegration, oCompany, dQtyDivide, False)


            Trace.WriteLine("Handle")

            Dim ProductTreeLine As JsonObject
            Dim sSeg As String

            'Re-calc JC1BOM
            If sCompanyCustomized = "ANDERSON" Or sBOMSmtPt = "DUPECHECK" Then
                'jsBOM("ProductTreeLines") = NewProductTreeLines
                ProductTreeLines = NewProductTreeLines
                sMethod = "PUT"
            Else
                'oR MAYBE SHOULD BE ProductTreeLines = jsBOM("ProductTreeLines") also?
                ProductTreeLines = jsBOM("ProductTreeLines")
                sMethod = "PUT"
            End If
            For Each ProductTreeLine In ProductTreeLines
                If ProductTreeLine("ItemType") = ProductionItemType.pit_Item.ToString Then

                    If ProductTreeLine("ItemCode").Trim = sItemCode.Trim Then
                        'The header item cannot be in the item list
                    ElseIf ProductTreeLine("ItemCode").Trim = sFirstItemCode.Trim And (bVndMkBuy = True Or sCompanyCustomized = "EVENLITE") Then
                        'The series item must be skipped for Evenlite/VndMkBuy

                    Else
                        sSeg = ";ItemId:" & ProductTreeLine("ItemCode").Trim
                        sJC1BOMNew &= sSeg
                        sSeg = ";Quantity:" & ProductTreeLine("Quantity").ToString
                        sJC1BOMNew &= sSeg
                    End If
                End If
            Next


            '
            If bServiceLayer Then

                'The new BOM for overwrite
                Dim oJson As JsonObject
                jsBOM("U_JC1CfgID") = oProducListConfig.ConfigId
                jsBOM("ProductTreeLines") = NewProductTreeLines
                jsBOM("ProductDescription") = sDescription
                sBody = "ProductTrees('" & sItemCode & "')"
                If bAddBom Then
                    sMethod = "POST"
                    sBody = "ProductTrees"
                End If
                If sCompanyCustomized = "PLASTPRO" Then
                    jsBOM("U_JC1Answr") = sQuestionsAnswersEnc
                    jsBOM("U_JC1Hash") = sQuestionsHash.Substring(0, 254)
                Else
                    jsBOM("U_JC1Answr") = sQuestionsAnswers
                End If



            Else

                ''''Copy the lines to the Bom
                oBOM.ProductDescription = sDescription
                ProductTreeStages = jsBOM("ProductTreeStages")
                oBOM.UserFields.Fields.Item("U_JC1CfgID").Value = oProducListConfig.ConfigId
                For Each ProductTreeStage In ProductTreeStages

                    oBOM.Stages.Add()
                    oBOM.Stages.SetCurrentLine(ProductTreeStages.Count - 1)
                    oBOM.Stages.StageEntry = ProductTreeStage("StageEntry")

                Next

                bFirst = True
                ProductTreeLines = jsBOM("ProductTreeLines")
                For Each ProductTreeLine In ProductTreeLines
                    If String.IsNullOrEmpty(ProductTreeLine("ItemCode")) Then

                    End If


                    c = oBOM.Items.Count
                    If ProductTreeLine("ItemType") = ProductionItemType.pit_Item.ToString Then

                        If bFirst Then
                            bFirst = False
                            If c = 0 Then
                                oBOM.Items.Add()
                            End If
                        Else
                            oBOM.Items.Add()
                        End If
                        c = oBOM.Items.Count

                        oBOM.Items.SetCurrentLine(oBOM.Items.Count - 1)
                        sItemCode2 = ProductTreeLine("ItemCode")
                        oBOM.Items.ItemCode = ProductTreeLine("ItemCode")
                        oBOM.Items.Quantity = ProductTreeLine("Quantity")
                        If IsNumeric(ProductTreeLine("StageID")) Then
                            oBOM.Items.StageID = CInt(ProductTreeLine("StageID"))
                        End If

                        oBOM.Items.ItemType = ProductionItemType.pit_Item

                    ElseIf ProductTreeLine("ItemType") = ProductionItemType.pit_Resource.ToString Then

                        If bFirst Then
                            bFirst = False
                        Else
                            oBOM.Items.Add()
                        End If
                        oBOM.Items.SetCurrentLine(oBOM.Items.Count - 1)
                        oBOM.Items.ItemCode = ProductTreeLine("ItemCode")
                        oBOM.Items.Quantity = ProductTreeLine("Quantity")
                        If IsNumeric(ProductTreeLine("StageID")) Then
                            oBOM.Items.StageID = CInt(ProductTreeLine("StageID"))
                        End If
                        oBOM.Items.ItemType = ProductionItemType.pit_Resource
                        Trace.WriteLine(oBOM.Items.ItemCode)

                    ElseIf ProductTreeLine("ItemType") = ProductionItemType.pit_Text.ToString Then

                        If bFirst Then
                            bFirst = False
                        Else
                            oBOM.Items.Add()
                        End If
                        oBOM.Items.SetCurrentLine(oBOM.Items.Count - 1)
                        oBOM.Items.ItemType = ProductionItemType.pit_Text
                        oBOM.Items.LineText = ProductTreeLine("LineText")

                    End If

                Next


                'Update the BOM
                oBOM.UserFields.Fields.Item("U_JC1CfgID").Value = oProducListConfig.ConfigId
                If bAddBom = True Then
                    iRet = oBOM.Add
                Else
                    iRet = oBOM.Update
                End If

                If iRet <> 0 Then

                    oCompany.GetLastError(ierr, sErr)
                    Trace.WriteLine("Error - Add/Update the BOM " & sErr)

                    Dim ex As New Exception(sErr)
                    Throw ex
                End If

                oOITM = oCompany.GetBusinessObject(BoObjectTypes.oItems)
                bFound = oOITM.GetByKey(sItemCode.Trim)
                If bFound = False Then
                    Trace.WriteLine("Item Not Found")
                    Dim ex As New Exception(" Item Not Found: " & sItemCode.Trim & " ")
                    Throw ex
                End If

                'Update the Item
                Trace.WriteLine("Update the Item")
                oOITM.UserFields.Fields.Item("U_JC1BOM").Value = sJC1BOMNew.Trim
                iRet = oOITM.Update
                If iRet <> 0 Then
                    oCompany.GetLastError(ierr, sErr)
                    Dim ex As New Exception(sErr)

                    Throw ex
                End If

                Trace.WriteLine("After Update the Item")

            End If



        Catch ex As Exception
            Dim ex1 As New Exception("Error in CheckSmartPartProductList: " & ex.Message & " " & ex.StackTrace)
            'Dim ex1 As New Exception("Error in CheckSmartPartProductList: " & ex.Message & " " & sBOM & " " & sJC1BOMNew & " " & ProductTreeLines.ToString)
            Throw ex1

        End Try

    End Sub
    Public Function GetOneBOM(oCompany As SAPbobsCOM.Company, sBOM As String, ByRef oBOM As SAPbobsCOM.ProductTrees, ByRef bAddBom As Boolean) As JsonObject
        Dim oOITM As SAPbobsCOM.Items, rs As SAPbobsCOM.Recordset, c As Integer
        Dim jsBOM As Jayrock.Json.JsonObject, bFound As Boolean, sCommand, sTreeCode, s As String

        Try

            bAddBom = False

            If bServiceLayer = True Then
                'oBOM_SL = currentOdataService.GetOneBOM(sBOM, "TreeCode,ProductTreeLines,ProductTreeStages") '"TreeCode, ProductTreeLines"
                'oBOM_SL.ProductTreeStages = New System.Collections.ObjectModel.ObservableCollection(Of B1ServiceLayer_1.SAPB1.ProductTreeStage)
                'oBOM_SL.ProductTreeLines = New System.Collections.ObjectModel.ObservableCollection(Of B1ServiceLayer_1.SAPB1.ProductTreeLine)

                'ProductTrees('CBM1000001')?$select=TreeCode,ProductTreeLines
                sCommand = "ProductTrees('" & sBOM & "')?$select=TreeCode,ProductTreeLines,ProductTreeStages,TreeType"
                jsBOM = Get_PostJson("GET", sCommand)
                Try
                    sTreeCode = jsBOM("TreeCode")
                Catch ex As Exception

                    jsBOM = New JsonObject
                    jsBOM("TreeCode") = sBOM
                    jsBOM("Quantity") = 1
                    Select Case sBomType
                        Case "Sales"
                            jsBOM("TreeType") = SAPbobsCOM.BoItemTreeTypes.iSalesTree.ToString
                        Case "Assembly"
                            jsBOM("TreeType") = SAPbobsCOM.BoItemTreeTypes.iAssemblyTree.ToString
                        Case "Template"
                            jsBOM("TreeType") = SAPbobsCOM.BoItemTreeTypes.iTemplateTree.ToString
                        Case Else 'Production
                            jsBOM("TreeType") = SAPbobsCOM.BoItemTreeTypes.iProductionTree.ToString
                    End Select

                    'Other fields as needed
                    bAddBom = True

                    'Dim ex1 As New Exception(" BOM Not Found: " & sBOM.Trim & " ")
                    'Throw ex1
                End Try

            Else
                oBOM = oCompany.GetBusinessObject(BoObjectTypes.oProductTrees)
                oOITM = oCompany.GetBusinessObject(BoObjectTypes.oItems)
                rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)


                bFound = oBOM.GetByKey(sBOM.Trim)
                If bFound = True Then
                    s = oBOM.GetAsXML
                    'Clear the items
                    For i = 0 To oBOM.Items.Count - 1
                        oBOM.Items.SetCurrentLine(0)
                        oBOM.Items.Delete()
                    Next
                    c = oBOM.Items.Count
                Else
                    'The BOM Header is missing so create it
                    oBOM = oCompany.GetBusinessObject(BoObjectTypes.oProductTrees)
                    CreateBOMHeader(oBOM, sBOM.Trim)
                    bAddBom = True
                End If


                jsBOM = New JsonObject
                jsBOM.Add("TreeCode", oBOM.TreeCode)
                jsBOM.Add("ProductDescription", oBOM.ProductDescription)
                'Other fields as needed
            End If

            Return jsBOM


        Catch ex As Exception

            Dim ex1 As New Exception("GetOneBOM " & ex.Message)
            Throw ex

        End Try


    End Function
    Public Function HandleBOMItemsSL(ByRef jsBOM As JsonObject, oProducListConfig As CIS_API.clsProductListConfig, oContents As CIS_API.clsProductListQuestion(), bIntegration As Boolean, sIntegration As String, oCompany As SAPbobsCOM.Company, dQtyDivide As Decimal, bProductionOrder As Boolean) As JsonArray
        Dim bOK As Boolean, iRet, iErr, i As Integer, sErr, spartnumber As String
        Dim bFirst, bFirstStage As Boolean, smsg As String
        Dim oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListPartAggregate, oProductListPartAggregateSegment, oProductListPartAggregateSegment1 As CIS_API.clsProductListPartAggregate
        Dim sItemCode, sCategory, s As String, dQuantity As Double
        Dim oProductListItem, oProductListItemSeg As CIS_API.clsProductListItem, sItemType As String, n, iStage, iStageEntry As Integer
        Dim ProductTreeStage As JsonObject, ProductTreeStages As JsonArray
        Dim ProductTreeLine, jsObj As JsonObject, ProductTreeLines As JsonArray
        Dim oProducListConfigContents() As CIS_API.clsProductListQuestion
        Dim oQuestion As New CIS_API.clsProductListQuestion
        Dim oQuestions() As CIS_API.clsProductListQuestion
        Dim sFieldName, sFieldValue As String
        Dim bCISNotInBOM As Boolean, bNewQuestion As Boolean
        Dim fieldData As CIS_API.T_FIELDDATA
        Dim sCISPrice As String, dCISPrice As Double, FNAME As String

        bFirst = True
        bFirstStage = True
        iStage = 0


        'Note for ANDERSON customization:
        'Items marked with JCSNotInBOM = true are exluded from BOM
        'And added at the end of the sales order. 

        If sCompanyCustomized = "ANDERSON" Or sCompanyCustomized = "PROCAMED" Or sCompanyCustomized = "LUXWALL" Or sBOMSmtPt = "DUPECHECK" Or bVndMkBuy Then
            jsBOM.Remove("ProductTreeLines")
            jsBOM.Remove("ProductTreeStages")
        End If

        'If the BOM Item List contains the BOM header item then it must be skipped.
        'If That is the only item then there is no BOM


        If bServiceLayer Then
            ProductTreeLines = New JsonArray
            ProductTreeStages = New JsonArray
            If bProductionOrder Then
                jsBOM.Add("ProductionOrderLines", ProductTreeLines)
                jsBOM.Add("ProductionOrdersStages", ProductTreeStages)
            Else
                jsBOM.Add("ProductTreeLines", ProductTreeLines)
                jsBOM.Add("ProductTreeStages", ProductTreeStages)
            End If

        Else
            Try
                If ProductTreeLines Is Nothing Then
                    ProductTreeLines = New JsonArray
                    jsBOM.Add("ProductTreeLines", ProductTreeLines)
                End If
            Catch ex As Exception
                ProductTreeLines = New JsonArray
                jsBOM.Add("ProductTreeLines", ProductTreeLines)
            End Try

            Try
                ProductTreeStages = jsBOM("ProductTreeStages")
                If ProductTreeStages Is Nothing Then
                    ProductTreeStages = New JsonArray
                    jsBOM.Add("ProductTreeStages", ProductTreeStages)
                End If
            Catch ex As Exception
                ProductTreeStages = New JsonArray
                jsBOM.Add("ProductTreeStages", ProductTreeStages)
            End Try

        End If


        If oContents Is Nothing Then
            'Question array from unexpanded product list
            oProducListConfigContents = oProducListConfig.Contents
        Else
            ''Question array from expanded product list - just one question in the array - already consolidated
            'ReDim oQuestions(0)
            'oQuestion.Type = CIS_API.ProductListItemType.QUESTION_TYPE
            'oQuestion.Contents = oContents
            'oQuestions(0) = oQuestion
            oProducListConfigContents = oContents
        End If

        For Each oProductListItem In oProducListConfigContents 'oProducListConfig.Contents

            oProductListPartAggregateSegment = Nothing

            Select Case oProductListItem.Type

                Case CIS_API.ProductListItemType.QUESTION_TYPE

                    oProducListQuestion = oProductListItem

                    If sCompanyCustomized = "Mariner" Then
                        'Get the segment answer in this question to use for the B1 item user fields
                        'The segment may come before or after the item 
                        For Each oProductListItemSeg In oProducListQuestion.Contents
                            If oProductListItemSeg.Type = CIS_API.ProductListItemType.AGGREGATE_TYPE Then
                                oProductListPartAggregateSegment1 = oProductListItemSeg
                                If oProductListPartAggregateSegment1.AggregateType = CIS_API.AggregateType.Segment Then
                                    oProductListPartAggregateSegment = oProductListPartAggregateSegment1
                                End If
                            End If
                        Next

                    End If

                    bNewQuestion = True
                    For Each oProductListItem2 In oProducListQuestion.Contents 'the item list for this question

                        If oProductListItem2 Is Nothing Then
                            GoTo Next_Bom_Item
                        End If
                        Select Case oProductListItem2.Type

                            Case CIS_API.ProductListItemType.AGGREGATE_TYPE

                                oProductListPartAggregate = oProductListItem2
                                sItemCode = oProductListPartAggregate.ItemName
                                dQuantity = oProductListPartAggregate.Quantity / dQtyDivide

                                sCategory = oProductListPartAggregate.Category


                                Try


                                    If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Stage Then


                                        Try
                                            iStageEntry = GetStageEntry(sItemCode, oCompany)


                                            ProductTreeStage = New JsonObject
                                            ProductTreeStage.Add("StageEntry", iStageEntry.ToString)

                                            'If bProductionOrder Then
                                            '    ProductTreeStages = jsBOM("ProductionOrdersStages")
                                            'Else
                                            '    ProductTreeStages = jsBOM("ProductTreeStages")
                                            'End If

                                            'If IsNothing(ProductTreeStages) Then
                                            '    ProductTreeStages = New JsonArray
                                            '    jsBOM.Add("ProductTreeStages", ProductTreeStages)
                                            'End If

                                            ProductTreeStages.Add(ProductTreeStage)
                                            iStage += 1
                                        Catch ex As Exception
                                            Dim ex1 As New Exception("Route Error " & ex.Message)
                                            Throw ex1
                                        End Try



                                    ElseIf oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Item Then

                                        If dQuantity = 0 Then
                                            GoTo Next_Bom_Item
                                        End If

                                        Dim jsNotInBOM As JsonArray, dQty, dPrice As Double
                                        bCISNotInBOM = CheckIfNotInBOM(oProductListPartAggregate, False, jsNotInBOM, sItemCode, dQty, dPrice)
                                        If bCISNotInBOM Then
                                            GoTo Next_Bom_Item
                                        End If

                                        If bVndMkBuy Then
                                            'omit the series item from the BOM
                                            If sItemCode.Trim = sFirstItemCode Then
                                                GoTo Next_Bom_Item
                                            End If
                                        End If

                                        If sItemCode.Trim <> "" Then
                                            ProductTreeLine = New JsonObject
                                            ProductTreeLine("ItemCode") = sItemCode.Trim
                                            ProductTreeLine("Quantity") = CStr(dQuantity)
                                            If IsNumeric(sBomDfltPrc) Then
                                                ProductTreeLine("PriceList") = sBomDfltPrc.ToString
                                            End If

                                            If sCompanyCustomized = "Mariner" Then
                                                ProductTreeLine("U_MA_CISSegment") = sItemCode.Trim
                                            End If

                                            Try
                                                For Each fieldData In oProductListPartAggregate.ExtraFieldData
                                                    FNAME = UCase(fieldData.Name)
                                                    Select Case FNAME

                                                        Case UCase("JC1_Comments")
                                                            ProductTreeLine("U_JC1_Comments") = fieldData.Value.ToString

                                                        Case UCase("Price")
                                                            sCISPrice = "0"

                                                            dCISPrice = 0
                                                            Try
                                                                If IsNumeric(fieldData.Value) Then
                                                                    dCISPrice = CDbl(fieldData.Value)
                                                                    If dCISPrice > 0 Then
                                                                        sCISPrice = dCISPrice.ToString
                                                                    End If
                                                                End If
                                                            Catch ex As Exception

                                                            End Try


                                                            ProductTreeLine("U_JC1_CISPrice") = sCISPrice

                                                    'Custom Fields for REMAX
                                                        Case UCase("REM_CutQty")
                                                            ProductTreeLine("U_REM_CutQty") = fieldData.Value.ToString
                                                        Case UCase("REM_CutLength")
                                                            ProductTreeLine("U_REM_CutLength") = fieldData.Value.ToString
                                                        Case UCase("REM_CutHeight")
                                                            ProductTreeLine("U_REM_CutHeight") = fieldData.Value.ToString
                                                        Case UCase("REM_CutWidth")
                                                            ProductTreeLine("U_REM_CutWidth") = fieldData.Value.ToString
                                                        Case UCase("REM_HideProdOrder")
                                                            ProductTreeLine("U_REM_HideProdOrder") = fieldData.Value.ToString
                                                        Case UCase("REM_ShowLoadMan")
                                                            ProductTreeLine("U_REM_ShowLoadMan") = fieldData.Value.ToString
                                                        Case UCase("REM_ShortDesc")
                                                            ProductTreeLine("U_REM_ShortDesc") = fieldData.Value.ToString


                                                    End Select


                                                Next

                                                If sItemCode = "127027" Then
                                                    sFieldName = ""
                                                End If

                                                If sCompanyCustomized = "Mariner" And bNewQuestion = True Then
                                                    If Not IsNothing(oProductListPartAggregateSegment) Then
                                                        'Custom Fields for Mariner
                                                        'These fields are being copied to all items in the question and they need to be copied only to one!
                                                        ProductTreeLine("U_MA_CISSegment") = oProductListPartAggregateSegment.ItemDescription
                                                        For Each fieldData In oProductListPartAggregateSegment.ExtraFieldData
                                                            FNAME = UCase(fieldData.Name)
                                                            Select Case FNAME
                                                                Case UCase("Partnerpreisliste_CHF")
                                                                    If fieldData.Value.ToString <> "" Then
                                                                        ProductTreeLine("U_MA_Price1") = fieldData.Value.ToString
                                                                    End If
                                                                Case UCase("Partnerpreisliste_EUR")
                                                                    If fieldData.Value.ToString <> "" Then
                                                                        ProductTreeLine("U_MA_Price2") = fieldData.Value.ToString
                                                                    End If
                                                                Case UCase("Endkundenpreisliste_CHF")
                                                                    If fieldData.Value.ToString <> "" Then
                                                                        ProductTreeLine("U_MA_Price3") = fieldData.Value.ToString
                                                                    End If
                                                                Case UCase("Comments")
                                                                    If fieldData.Value.ToString <> "" Then
                                                                        ProductTreeLine("U_JC1_Comments") = fieldData.Value.ToString
                                                                    End If
                                                            End Select
                                                        Next

                                                    End If
                                                End If
                                                bNewQuestion = False

                                            Catch ex As Exception
                                                Throw ex
                                            End Try

                                            If bIntegration = True Then
                                                If sIntegration = "ProductionOne" Then
                                                    ProductTreeLine("U_NBS_MatlQty") = CStr(dQuantity)
                                                    ProductTreeLine("U_NBS_WrkInstr") = ""
                                                    ProductTreeLine("U_NBS_OpSeq") = ""
                                                    ProductTreeLine("U_NBS_OpType") = ""
                                                    ProductTreeLine("U_NBS_OpSeq") = "0"
                                                    ProductTreeLine("U_NBS_Icon") = "MATERIAL.png"
                                                    ProductTreeLine("U_NBS_MedFile") = ""
                                                    ProductTreeLine("U_NBS_ReqSuffix") = "0"
                                                    ProductTreeLine("U_NBS_LineNum") = "0"
                                                End If
                                            End If

                                            If iStage <> 0 Then
                                                ProductTreeLine("StageID") = iStage.ToString
                                            End If
                                            If IsNumeric(sBomDfltPrc) Then
                                                ProductTreeLine("PriceList") = sBomDfltPrc
                                            End If
                                            If sCategory.Trim = "B1_Resources" Then 'This is for backwards compatibility - some customers may still be using this.
                                                ProductTreeLine("ItemType") = ProductionItemType.pit_Resource.ToString
                                            Else
                                                ProductTreeLine("ItemType") = ProductionItemType.pit_Item.ToString
                                            End If

                                            ProductTreeLines.Add(ProductTreeLine)

                                        End If


                                    ElseIf oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Resource Then

                                        If sItemCode.Trim <> "" Then

                                            If sCompanyCustomized = "ANDERSON" Then
                                                GoTo Next_Bom_Item
                                            End If


                                            ProductTreeLine = New JsonObject

                                            ProductTreeLine("ItemCode") = sItemCode
                                            ProductTreeLine("ItemType") = ProductionItemType.pit_Resource.ToString
                                            ProductTreeLine("Quantity") = CStr(dQuantity)
                                            If iStage <> 0 Then
                                                ProductTreeLine("StageID") = iStage.ToString
                                            End If
                                            ProductTreeLines.Add(ProductTreeLine)

                                            'If bFirst = True Then
                                            '    bFirst = False
                                            'Else
                                            '    oBOM.Items.Add()
                                            'End If
                                            'oBOM.Items.ItemCode = sItemCode.Trim
                                            'oBOM.Items.Quantity = dQuantity
                                            'oBOM.Items.ItemType = ProductionItemType.pit_Resource
                                            'If iStage <> 0 Then
                                            '    oBOM.Items.StageID = iStage
                                            'End If

                                        End If

                                    ElseIf oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Segment Then
                                        'Do nothing

                                    Else
                                        GoTo Next_Bom_Item
                                    End If


                                Catch ex As Exception
                                    s = ex.Message
                                    Throw ex
                                End Try


                        End Select
Next_Bom_Item:

                    Next
                    bNewQuestion = False
            End Select

        Next



        If bProductionOrder Then
            '"ProductionOrderLines"
            jsBOM("ProductionOrderLines") = ProductTreeLines
            jsBOM("ProductionOrdersStages") = ProductTreeStages
        Else
            jsBOM("ProductTreeLines") = ProductTreeLines
            jsBOM("ProductTreeStages") = ProductTreeStages
        End If


        Return ProductTreeLines


    End Function
    Public Function GetStageEntry(sCode As String, oCompany As SAPbobsCOM.Company) As Integer
        Dim iStageEntry As Integer, sCommand As String, jsObj, jsObj2 As JsonObject, jsArray As JsonArray, s As String

        If bServiceLayer = True Then
            'RouteStages()?$select=InternalNumber&$filter=Code eq 'Stage2'
            'RouteStages()?$select=InternalNumber&$filter=Code eq 'Stage2'
            sCommand = "RouteStages()?$select=InternalNumber&$filter=Code eq '" & sCode & "'"
            jsObj = Get_PostJson("GET", sCommand)
            jsArray = jsObj("")
            Try
                jsArray = jsObj("value")
                jsObj2 = jsArray(0)
                s = jsObj2("InternalNumber").ToString
            Catch ex As Exception
                Dim ex1 As New Exception("GetStageEntry: Stage Not Found: " & sCode)
                Throw ex1
            End Try
            iStageEntry = CInt(s)
        Else

            Dim rs As SAPbobsCOM.Recordset, sSQL As String
            rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)

            sSQL = "Select ""AbsEntry"" from ORST Where ""Code"" = '" & sCode.Trim & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                iStageEntry = rs.Fields.Item(0).Value

            Else
                Dim ex As New Exception("GetStageEntry: Stage Not Found: " & sCode)
                Throw ex
            End If

        End If

        Return iStageEntry

    End Function
    Public Sub ParseItemList(arItems() As String, j As Integer, ByRef sItemCode As String, ByRef dQty As Double)
        Dim s As String
        Dim arOneItem()

        s = arItems(j)
        arOneItem = s.Split(":")
        If arOneItem.Length = 2 Then
            sItemCode = arOneItem(1)
            s = arItems(j + 1)
        Else '3
            sItemCode = arOneItem(1) & ":" & arOneItem(2)
            s = arItems(j + 1)
        End If
        arOneItem = s.Split(":")
        dQty = arOneItem(1)


    End Sub
    Public Sub SetQASeparator(ByRef sAnswerSeparator As String)
        Dim ar() As String

        Try
            ar = sAnswerSeparator.Split("|")
        Catch
            Exit Sub
        End Try
        If ar.Length <= 1 Then
            'Do nothing - sAnswerSeparator is OK and sQASeparator is blank
        Else
            sAnswerSeparator = ar(0)
            sQASeparator = ar(1)
        End If


    End Sub
    Public Function GetVendorSmartPart(oCompany As SAPbobsCOM.Company, VendorID As String, ModelCode As String, SmartPart As String, ItemList As String, ByRef VendorSmartPart As String, ByRef dVendCost As Double, ByRef ErrMsg As String) As Boolean
        Dim rs As SAPbobsCOM.Recordset, sSQL, sCode As String, bFound As Boolean
        Dim oGeneralData, oMappingData As SAPbobsCOM.GeneralData, oGeneralService As SAPbobsCOM.GeneralService, oMapping As SAPbobsCOM.GeneralDataCollection
        Dim sCategory, sCategoryVnd, sSmartPartTemplate, sVendorTemplate As String, i, iTableIndex, iSourceIndex, iVendorSPIndex As Integer
        Dim ArVendorTemplate(), ArSmartPart(), arNewVendSmartPart(), arSourceSmartPart(), sInternalSegment, sTargetSegment, ar1() As String
        Dim sSString, sVSS, sType As String, sDash, sNewVendSmartPart, sItemCode, sItemCodeInTable As String, dUnitCost, dCost, dTotCost, dQty As Double
        Dim arItem(), arOneItem(), sOneItem, sMissingItemList As String, bReturn As Boolean, sSeq As String

        'CGES-AC-CX-R-U-WH-CL-CW-US
        'TLX-AC-R-U-W-DK-C1-C2-C3
        sDash = "-"

        Try
            bReturn = True
            rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)
            'Look up the Code for the Vendor Smart Part Record

            sSQL = "  Select ""Code"" from ""@JC1_VENDOR_ID_MAST"""
            sSQL &= " Where ""U_VCODE"" = '" & VendorID.Trim & "'"
            sSQL &= " and ""U_MName"" = '" & ModelCode.Trim & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount < 1 Then
                ErrMsg = "GetVendorSmartPart. No Vendor Smart Part Found for Vendor: " & VendorID & " & Model: " & ModelCode.Trim
                Return False
            End If

            sCode = rs.Fields.Item(0).Value

            '"JC1_VENDOR_ID_MAST"
            bFound = GETUDOData("JC1_VENDOR_ID_MAST", "Code", sCode.Trim, oGeneralData, oGeneralService, oCompany)
            If bFound = False Then
                ErrMsg = "GetVendorSmartPart. No Vendor Smart Part Found for Code: " & sCode.Trim
                Return False
            End If


            'Map it here and return the value
            sSmartPartTemplate = oGeneralData.GetProperty("U_SMT")
            sVendorTemplate = oGeneralData.GetProperty("U_SPT")
            ArSmartPart = sSmartPartTemplate.Split("{")
            ArVendorTemplate = sVendorTemplate.Split("{")
            If ArSmartPart.Length < ArVendorTemplate.Length Then
                ErrMsg = "Vendor Template Has Too Many Segments " & sVendorTemplate & ".....>....... " & sSmartPartTemplate
                Return False
            End If

            For i = 0 To ArVendorTemplate.Length - 1
                ArVendorTemplate(i) = ArVendorTemplate(i).Replace("}", "")
            Next
            ReDim arNewVendSmartPart(ArVendorTemplate.Length - 1)
            For i = 0 To arNewVendSmartPart.Length - 1
                arNewVendSmartPart(i) = "??"
            Next
            For i = 0 To ArSmartPart.Length - 1
                ArSmartPart(i) = ArSmartPart(i).Replace("}", "")
            Next
            arSourceSmartPart = SmartPart.Split("-")
            'If arSourceSmartPart.Length <> ArSmartPart.Length Then
            '    ErrMsg = "Smart Part Segment Count Mismatch: " & SmartPart & " " & sSmartPartTemplate
            '    Return False
            'End If

            oMapping = oGeneralData.Child("JC1_VENDOR_ID_ROW")


            For iVendorSPIndex = 1 To ArVendorTemplate.Length - 1
                'Get the category for this segment
                sCategory = ArVendorTemplate(iVendorSPIndex)
                'Get the Index for the source smart part
                iSourceIndex = Array.IndexOf(ArSmartPart, sCategory.Trim)
                'Retrieve the Source value
                sInternalSegment = arSourceSmartPart(iSourceIndex - 1)
                sTargetSegment = ""

                sVSS = GetSmartPartValue(oMappingData, oMapping, sCategory, sInternalSegment, ErrMsg)
                If ErrMsg.Trim <> "" Then
                    Return False
                End If

                arNewVendSmartPart(iVendorSPIndex) = sVSS.Trim
                ar1 = arNewVendSmartPart

            Next 'Vendor Data

            sNewVendSmartPart = ""
            For i = 1 To arNewVendSmartPart.Length - 1
                sSeq = arNewVendSmartPart(i).Trim
                If sSeq <> "$" Then
                    If sNewVendSmartPart <> "" Then
                        sNewVendSmartPart = sNewVendSmartPart & sDash
                    End If
                    sNewVendSmartPart = sNewVendSmartPart & arNewVendSmartPart(i).Trim
                End If

            Next


            VendorSmartPart = sNewVendSmartPart

            'Return True

            'Tally Up the Cost
            sMissingItemList = ""
            dTotCost = 0
            arItem = ItemList.Split(";")
            For i = 1 To arItem.Length - 1 Step 2

                ParseItemList(arItem, i, sItemCode, dQty)

                sSQL = " Select ""U_Cost"" from ""@JC1_VENDOR_ID_ROW"" "
                sSQL &= " Where ""Code"" = '" & sCode.Trim & "'"
                sSQL &= " and ""U_Type"" = 'Item' and ""U_ItemCode"" = '" & sItemCode.Trim & "'"
                rs.DoQuery(sSQL)

                If rs.RecordCount > 0 Then
                    dUnitCost = rs.Fields.Item(0).Value
                    dCost = dUnitCost * dQty
                    dTotCost = dTotCost + dCost
                Else
                    sMissingItemList = sMissingItemList & ";" & sItemCode
                End If

                'This code sometimes trims off ending zero: e.g. 'SIG110 X630' returns as 'SIG110 X63' !!!!!
                ' Problem with the General Object?
                'For iTableIndex = 0 To oMapping.Count - 1
                'oMappingData = oMapping.Item(iTableIndex)
                'sType = oMappingData.GetProperty("U_Type")
                'If sType.Trim = "Item" Then
                '    sItemCodeInTable = oMappingData.GetProperty("U_SString")
                '    If sItemCode.Trim = sItemCodeInTable.Trim Then
                '        dUnitCost = oMappingData.GetProperty("U_Cost")
                '    End If
                'End If
                'Next 'Source Data

            Next

            dVendCost = Math.Round(dTotCost, 2)

            If InStr(VendorSmartPart, "??") Then
                ErrMsg = "Invalid segment in Vendor Smart Part! " & VendorSmartPart
                bReturn = False
            End If

            If sMissingItemList.Trim <> "" Then
                ErrMsg = ErrMsg & " Items missing in Vendor Cost list: " & sMissingItemList
                bReturn = False
            End If

            Return bReturn

        Catch ex As Exception
            ErrMsg = "GetVendorSmartPart" & ex.Message
            Return False

        End Try

    End Function
    Private Function GetSmartPartValue(oMappingData As SAPbobsCOM.GeneralData, oMapping As SAPbobsCOM.GeneralDataCollection, sCategory As String, sValue As String, ByRef ErrMsg As String) As String
        Dim sType, sCategoryVnd, sSString, sVSS As String

        ErrMsg = ""

        Try

            If sValue = "$" Then
                Return sValue
            End If


            'Convert using the Table
            For iTableIndex = 0 To oMapping.Count - 1
                oMappingData = oMapping.Item(iTableIndex)
                sType = oMappingData.GetProperty("U_Type")
                If sType.Trim = "Segment" Then
                    sCategoryVnd = oMappingData.GetProperty("U_Cat")
                    sSString = oMappingData.GetProperty("U_SString") 'Internal
                    sVSS = oMappingData.GetProperty("U_VSS") 'External
                    If sCategoryVnd.Trim = sCategory.Trim Then
                        If sValue.Trim = sSString.Trim Then
                            'Return the new Value
                            Return sVSS.Trim
                        End If
                    End If
                End If
            Next 'Source Data

            Return "??"

        Catch ex As Exception
            ErrMsg = "GetVendorSmartPart" & ex.Message
            Return False

        End Try


    End Function
    Public Function GETUDOData(sUDO As String, sKeyField As String, sKey As String, ByRef oGeneralData As SAPbobsCOM.GeneralData, ByRef oGeneralService As SAPbobsCOM.GeneralService, oCompany As SAPbobsCOM.Company) As Boolean

        Dim oGeneralParams As SAPbobsCOM.GeneralDataParams
        Dim s As String
        Dim sCmp As SAPbobsCOM.CompanyService

        Try

            sCmp = oCompany.GetCompanyService

            'Get a handle to the UDO
            oGeneralService = sCmp.GetGeneralService(sUDO)

            'Get UDO record
            oGeneralParams = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralDataParams)
            oGeneralParams.SetProperty(sKeyField, sKey)
            Try

                oGeneralData = oGeneralService.GetByParams(oGeneralParams)
            Catch
                oGeneralService = sCmp.GetGeneralService(sUDO)
                oGeneralData = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData)
                Return False
            End Try


            Return True

        Catch ex As Exception
            s = ex.Message
            Throw ex
        End Try



    End Function
    Public Function GetGroupFromSmartPart(oCompany As SAPbobsCOM.Company, ModelCode As String, SmartPart As String) As Integer
        Dim rs As SAPbobsCOM.Recordset, sSQL, sCode As String, bFound As Boolean
        Dim ErrMsg, sSegments, arSegments(), arSmartPart(), sSeries As String, i, iItmsGrpCod As Integer

        rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)

        Try

            'Assume Series is always first segment
            arSmartPart = SmartPart.Split("-")
            sSeries = arSmartPart(0)

            If bServiceLayer Then

                Dim ex As New Exception("Vendor Smart Part not supported for Service Layer!")
                Throw ex



            Else


                sSQL = "  Select t2.""ItmsGrpCod"" from ""@JC1_VENDOR_ID_MAST"" T0"
                sSQL &= " inner join ""@JC1_VENDOR_ID_ROW"" t1 on t1.""Code"" = t0.""Code"""
                sSQL &= " inner join ""OITM"" T2 on T2.""ItemCode"" = t1.""U_ItemCode"" "
                sSQL &= " WHERE T0.""U_MName"" = '" & ModelCode.Trim & "'"
                sSQL &= " and T1.""U_Type"" = 'Segment'"
                sSQL &= " and T1.""U_Cat"" = 'Series'"
                sSQL &= " and t1.""U_SString"" = '" & sSeries.Trim & "'"
                rs.DoQuery(sSQL)
                If rs.RecordCount < 1 Then
                    ErrMsg = " Smartpart Not Found! Model:" & ModelCode & " & Smartpart: " & SmartPart
                    Dim ex1 As New Exception(ErrMsg)
                    Throw ex1
                End If

                iItmsGrpCod = rs.Fields.Item(0).Value
                Return iItmsGrpCod


            End If


            Return iItmsGrpCod

        Catch ex As Exception
            ErrMsg = "GetGroupFromSmartPart: " & ex.Message
            Dim ex2 As New Exception(ErrMsg)
            Throw ex2
        End Try


    End Function
    Public Sub CreateOrUpdateBOM_OITM(oCompany As SAPbobsCOM.Company, sItemCode As String, oSmartPart As Object, sDescription As String, sFirstItemGroup As String, sPlanningSystem As String,
                         ManageSerial As SAPbobsCOM.BoYesNoEnum, ManageBatch As SAPbobsCOM.BoYesNoEnum, sJC1BOM As String, bIntegration As Boolean, sIntegration As String, sBOMType As String, sBOMWhse As String, sAnswerText As String, jsUDFArray As JsonArray, bUpdate As Boolean, UOMGroup As String, ByRef sUOM As String, sSmartPartDesc As String, oProducListConfig As CIS_API.clsProductListConfig)
        Dim jsOITM As JsonObject, jsObj As JsonObject, i As Integer, s, msg, sSmartPart As String
        Dim bOK As Boolean
        Dim iUOMGroup As Integer, sItemGroup As String, sJC1ConfigID As String
        Dim sBin, sBinWhs, sPath, ar(), arSmtPt() As String, iBin As Integer, jsBin As JsonObject, jsBinArray As JsonArray
        Dim sMethod, sCommand As String, oWhsArray As JsonArray, oWhsInfo, jsItemPatch, jsBinItem As JsonObject
        Dim sUOMName As String = "", FirstSegment, TranslatedDescription As String
        Dim oneCustomDataItem As CIS_API.clsConfigCustomData

        msg = "1.2.7"

        If IsNothing(sAnswerText) Then
            sAnswerText = ""
        End If

        If IsNothing(sSmartPartDesc) Then
            sSmartPartDesc = ""
        End If

        If IsNothing(oProducListConfig.ConfigId) Then
            sJC1ConfigID = ""
        Else
            sJC1ConfigID = oProducListConfig.ConfigId
        End If


        If (sCompanyCustomized = "ANDERSON" Or sCompanyCustomized = "LUXWALL") And sItemCode = "" Then
            'no BOM to create
            Exit Sub
        End If

        'Create the BOM item
        If IsNothing(oSmartPart) Then
            sSmartPart = ""
        Else
            Try
                sSmartPart = CStr(oSmartPart)
            Catch ex As Exception
                sSmartPart = ""
            End Try
        End If

        Try

            msg = "1.0"
            If IsNothing(jsUDFArray) Then
                jsUDFArray = New JsonArray
            End If

            If bServiceLayer Then
                msg = "1.1"
                s = jsUDFArray.ToString

                jsOITM = New JsonObject
                jsOITM("ItemCode") = sItemCode
                'Create the BOM item

                If sFirstItemGroup <> "" Then
                    sItemGroup = sFirstItemGroup
                ElseIf sCompanyCustomized = "RAZ" Then
                    'RAZ does not create a BOM item so this code will probably not be executed.
                    sItemGroup = ""
                ElseIf IsNumeric(sB1ItemGroup) Then
                    sItemGroup = sB1ItemGroup
                ElseIf oProducListConfig.ModelTag1 <> "" Then
                    sItemGroup = sModelTag
                End If
                If IsNumeric(sItemGroup) Then
                    'If the modeltag1 has a numeric value it will be used as the itemgroup. This is standard for CIS.
                    jsOITM("ItemsGroupCode") = sItemGroup
                End If


                If Not IsNothing(oProducListConfig.ModelTag2) Then
                    If oProducListConfig.ModelTag2 <> "" Then
                        sModelTag2 = oProducListConfig.ModelTag2
                    End If

                    If sModelTag2 <> "" Then
                        'Get the id for the BIN
                        sBin = ""
                        ar = sModelTag2.Split("-")
                        sBinWhs = ar(0)

                        sPath = "BinLocations?$select=AbsEntry&$filter=BinCode eq '" & sModelTag2 & "'"
                        jsBin = Get_PostJson("GET", sPath)
                        jsBinArray = jsBin("value")
                        If jsBin.Count > 0 Then
                            jsBinItem = jsBinArray(0)
                            sBin = jsBinItem("AbsEntry").ToString
                            If Not IsNumeric(sBin) Then
                                sBin = ""
                            Else
                                oWhsInfo = New JsonObject
                                oWhsInfo("WarehouseCode") = sBinWhs
                                oWhsInfo("DefaultBin") = sBin
                                oWhsArray = New JsonArray
                                oWhsArray.Add(oWhsInfo)
                                jsItemPatch = New JsonObject
                                jsItemPatch("DefaultWarehouse") = sBinWhs
                                jsItemPatch("ItemWarehouseInfoCollection") = oWhsArray
                            End If
                        End If

                    End If

                End If

                'description = oProducListConfig.ModelName & " - " & sItem as string

                If Not IsNothing(sDescription) Then
                    jsOITM("ItemName") = Left(sDescription, 200)
                End If
                'If sCompanyCustomized = "Mariner" Then
                '    TranslatedDescription = GetTranslatedDescription(sItemCode)
                '    If TranslatedDescription <> "" Then
                '        jsOITM("ItemName") = TranslatedDescription
                '    End If
                'End If


                If bUpdate = False Then
                    If bBuy Then
                        jsOITM("ProcurementMethod") = SAPbobsCOM.BoProcurementMethod.bom_Buy.ToString
                    Else
                        jsOITM("ProcurementMethod") = SAPbobsCOM.BoProcurementMethod.bom_Make.ToString
                    End If

                    If sPlanningSystem.Trim = "0" Then
                        jsOITM("PlanningSystem") = SAPbobsCOM.BoPlanningSystem.bop_MRP.ToString
                    Else
                        jsOITM("PlanningSystem") = SAPbobsCOM.BoPlanningSystem.bop_None.ToString
                    End If
                    'sPlanningSystem.Trim
                    jsOITM("ManageSerialNumbers") = ManageSerial
                    jsOITM("ManageBatchNumbers") = ManageBatch
                    jsOITM("Mainsupplier") = sMainSupplier
                End If

                jsOITM("U_JC1BOM") = sJC1BOM
                jsOITM("U_JC1Synch") = "N"
                jsOITM("U_JC1SMTPT") = sSmartPart
                jsOITM("U_JC1_ModelID") = oProducListConfig.ModelId


                jsOITM("U_JC1MDLDSC") = oProducListConfig.ModelDescription
                If sCompanyCustomized = "ANDERSON" Then
                    'SKIP U_JC1MDLNAME
                Else
                    jsOITM("U_JC1MDLNAME") = oProducListConfig.ModelName
                End If

                jsOITM("U_JC1SMTPTDESC") = sSmartPartDesc
                If sCompanyCustomized = "ESPEN" Then
                    jsOITM("U_GenericModel") = oProducListConfig.SmartPart
                    jsOITM("U_Enh_Desc") = sSmartPartDesc
                End If

                jsOITM("User_Text") = sAnswerText
                jsOITM("U_JC1Answr") = sAnswerText
                If sCompanyCustomized = "USTC" Then
                    jsOITM("User_Text") = LTrim(sAnswerText2)
                    jsOITM("U_JC1Answr") = LTrim(sAnswerText2)
                ElseIf sCompanyCustomized = "ANDERSON" Then
                    If sAnswerText2 = "" Then
                        sAnswerText2 = sAnswerText
                    End If
                    jsOITM("User_Text") = LTrim(sAnswerText2)
                    jsOITM("U_JC1Answr") = LTrim(sAnswerText2)

                End If

                If sCompanyCustomized = "ANDERSON" Or sCompanyCustomized = "USTC" Then
                    For Each jsObj In jsUDFArray
                        jsOITM(jsObj("UDFName")) = jsObj("Value")
                    Next

                End If

                Dim sUserFieldVal As String
                If sCompanyCustomized = "REMAX" Then
                    arSmtPt = oProducListConfig.SmartPart.Split("-")
                    FirstSegment = ""
                    If arSmtPt.Length > 0 Then
                        FirstSegment = arSmtPt(0)
                    End If
                    If FirstSegment.Trim <> "" Then
                        'Look up the gl group in the segment item user field
                        'populate to the BOM item user field U_REM_GLGroup
                        sUserFieldVal = GetItemUserField(oCompany, FirstSegment, "U_REM_GLGroup")
                        jsOITM("U_REM_GLGroup") = sUserFieldVal
                    End If

                End If



                If bCISUFields = True Then
                    getCustomDataItems(jsOITM)
                End If
                jsOITM("U_JC1ConfigID") = sJC1ConfigID



                If IsNumeric(sFirstItemGroup) And sUOM = "" Then
                    sUOM = sFirstItemUOM
                End If
                'If sUOM.Trim <> "" Then
                '    jsOITM("SalesUnit") = sUOM
                '    jsOITM("PurchaseUnit") = sUOM
                '    jsOITM("InventoryUOM") = sUOM
                'End If


                If bIntegration = True And sIntegration = "BXP" Then
                    Try
                        ''''jsOITM("U_BXPMTOPl = "Y"
                    Catch ex As Exception
                    End Try
                End If
                'For SED/Valogix integration
                Try
                    ''''jsOITM("U_VLGX_VIV = "N"
                Catch
                    'Just Skip
                End Try

                'oItem.

                If sBOMWhse.Trim <> "" Then
                    jsOITM("DefaultWarehouse") = sBOMWhse
                End If
                jsOITM("SalesItem") = BoYesNoEnum.tYES.ToString
                'jsOITM("ManageSerialNumbers") = BoYesNoEnum.tNO.ToString
                'jsOITM("ManageBatchNumbers") = BoYesNoEnum.tNO.ToString
                Select Case sBOMType
                    Case "Sales", "Assembly", "Template"
                        jsOITM("InventoryItem") = BoYesNoEnum.tNO.ToString
                        jsOITM("PurchaseItem") = BoYesNoEnum.tNO.ToString
                    Case "None"
                        jsOITM("InventoryItem") = BoYesNoEnum.tNO.ToString
                        jsOITM("PurchaseItem") = BoYesNoEnum.tYES.ToString
                    Case "SmartPart"
                        jsOITM("InventoryItem") = BoYesNoEnum.tYES.ToString
                        jsOITM("PurchaseItem") = BoYesNoEnum.tYES.ToString
                    Case Else 'Production
                        jsOITM("InventoryItem") = BoYesNoEnum.tYES.ToString
                        If bVndMkBuy = True Then
                            jsOITM("PurchaseItem") = BoYesNoEnum.tYES.ToString
                        Else
                            jsOITM("PurchaseItem") = BoYesNoEnum.tNO.ToString
                        End If

                End Select

                If ManageSerial = BoYesNoEnum.tYES Or ManageBatch = BoYesNoEnum.tYES Then
                    jsOITM("InventoryItem") = BoYesNoEnum.tYES
                End If

                jsOITM("PurchaseItem") = BoYesNoEnum.tNO.ToString
                If bIntegration And sIntegration = "PPSONE" Then
                    jsOITM("PurchaseItem") = BoYesNoEnum.tYES.ToString
                End If

                If UCase(sCompanyCustomized) = "VISION33" Then
                    jsOITM("WarrantyTemplate") = "Bronze Warranty"
                    jsOITM("PurchaseItem") = BoYesNoEnum.tYES.ToString
                End If

                If bUpdate Then
                    sMethod = "PATCH"
                    sCommand = "Items('" & sItemCode & "')"
                Else
                    sMethod = "POST"
                    sCommand = "Items"
                    If sBin <> "" Then

                    End If
                End If

                Try
                    Get_PostJson(sMethod, sCommand, jsOITM.ToString)
                Catch ex As Exception
                    Dim ex1 As New Exception("Error posting Item: " & ex.Message & " " & ex.StackTrace)
                    Throw ex1
                End Try

                If sBin <> "" Then
                    'Patch the warehouse with the Default Bin
                    Try
                        sCommand = "Items('" & sItemCode & "')"
                        Get_PostJson("PATCH", sCommand, jsItemPatch.ToString)
                    Catch ex As Exception
                        Dim ex1 As New Exception("Error patching Bin: " & ex.Message & " " & ex.StackTrace)
                        Throw ex1
                    End Try

                End If



            Else 'Service Layer = false

                msg = "1.2"
                Dim oItem, oItemDefault As SAPbobsCOM.Items, iRet, iErr As Integer, sErr As String

                oItem = oCompany.GetBusinessObject(BoObjectTypes.oItems)
                oItemDefault = oCompany.GetBusinessObject(BoObjectTypes.oItems)


                If bUpdate Then
                    msg = "1.2.3"
                    bOK = oItem.GetByKey(sItemCode)
                    If bOK = False Then
                        Dim ex As New Exception("CreateBOM_OITM. Item to Update not found: " & sItemCode)
                        Throw ex
                    End If
                Else
                    msg = "1.2.4"
                    oItem.ItemCode = sItemCode
                    oItem.ProcurementMethod = SAPbobsCOM.BoProcurementMethod.bom_Make
                    If sPlanningSystem.Trim = "0" Then
                        oItem.PlanningSystem = SAPbobsCOM.BoPlanningSystem.bop_MRP
                    Else
                        oItem.PlanningSystem = SAPbobsCOM.BoPlanningSystem.bop_None
                    End If
                    oItem.ManageSerialNumbers = ManageSerial
                    oItem.ManageBatchNumbers = ManageBatch
                    If IsNumeric(sItemGroup) Then
                        oItem.ItemsGroupCode = CInt(sItemGroup)
                    End If

                    oItem.SalesItem = BoYesNoEnum.tYES
                    Select Case sBOMType
                        Case "Sales", "Assembly", "Template"
                            oItem.InventoryItem = BoYesNoEnum.tNO
                            oItem.PurchaseItem = BoYesNoEnum.tNO
                            oItem.ManageSerialNumbers = BoYesNoEnum.tNO
                            oItem.ManageBatchNumbers = BoYesNoEnum.tNO
                        Case "None"
                            oItem.InventoryItem = BoYesNoEnum.tNO
                            oItem.PurchaseItem = BoYesNoEnum.tYES
                            oItem.ManageSerialNumbers = BoYesNoEnum.tNO
                            oItem.ManageBatchNumbers = BoYesNoEnum.tNO
                        Case "SmartPart"
                            oItem.InventoryItem = BoYesNoEnum.tYES
                            oItem.PurchaseItem = BoYesNoEnum.tYES
                        Case Else 'Production
                            oItem.InventoryItem = BoYesNoEnum.tYES
                            oItem.PurchaseItem = BoYesNoEnum.tNO
                    End Select

                    If IsNumeric(sFirstItemGroup) And sUOM = "" Then
                        If sCompanyCustomized = "EVENLITE" Then
                            sUOM = "pcs"
                        End If
                    End If


                    oItem.UserFields.Fields.Item("U_JC1_Standalone").Value = "N"

                    msg = "1.2.5"

                    If bIntegration And sIntegration = "PPSONE" Then
                        oItem.PurchaseItem = BoYesNoEnum.tYES
                    End If

                    If UCase(sCompanyCustomized) = "VISION33" Then
                        oItem.WarrantyTemplate = "Bronze Warranty"
                        oItem.PurchaseItem = BoYesNoEnum.tYES
                    End If
                End If

                msg = "1.2.5.1"
                Dim ModelDescription As String

                If IsNothing(sSmartPartDesc) Then
                    sSmartPartDesc = ""
                End If
                If String.IsNullOrEmpty("") Then

                End If
                msg = "1.2.5.2"
                oItem.UserFields.Fields.Item("U_JC1SMTPTDESC").Value = sSmartPartDesc
                msg = "1.2.5.3.1"
                oItem.UserFields.Fields.Item("U_JC1_ModelID").Value = oProducListConfig.ModelId
                If sCompanyCustomized = "ESPEN" Then
                    oItem.UserFields.Fields.Item("U_GenericModel").Value = oProducListConfig.SmartPart
                    oItem.UserFields.Fields.Item("U_Enh_Desc").Value = sSmartPartDesc
                End If
                msg = "1.2.5.3"
                oItem.UserFields.Fields.Item("U_JC1MDLDSC").Value = oProducListConfig.ModelDescription
                msg = "1.2.5.4"
                oItem.User_Text = sAnswerText
                msg = "1.2.5.5"
                oItem.UserFields.Fields.Item("U_JC1BOM").Value = sJC1BOM
                msg = "1.2.5.6"
                oItem.UserFields.Fields.Item("U_JC1Synch").Value = "N"
                msg = "1.2.5.7"
                oItem.UserFields.Fields.Item("U_JC1SMTPT").Value = sSmartPart
                msg = "1.2.5.8"
                oItem.UserFields.Fields.Item("U_JC1Answr").Value = sAnswerText
                msg = "1.2.5.9"
                oItem.UserFields.Fields.Item("U_JC1ConfigID").Value = sJC1ConfigID

                msg = "1.2.6"

                If bVndMkBuy Then
                    'try to  look up series item for defaults
                    If sFirstItemCode.Trim <> "" Then
                        If oItemDefault.GetByKey(sFirstItemCode) Then
                            oItem.Manufacturer = oItemDefault.Manufacturer
                            oItem.Mainsupplier = oItemDefault.Mainsupplier
                            oItem.ItemsGroupCode = oItemDefault.ItemsGroupCode
                            oItem.PlanningSystem = oItemDefault.PlanningSystem
                            oItem.ProcurementMethod = oItemDefault.ProcurementMethod
                            oItem.SalesItem = BoYesNoEnum.tYES
                            oItem.PurchaseItem = oItemDefault.PurchaseItem
                            oItem.InventoryItem = BoYesNoEnum.tYES
                            oItem.ManageBatchNumbers = oItemDefault.ManageBatchNumbers
                            oItem.ManageSerialNumbers = oItemDefault.ManageSerialNumbers
                            oItem.ManageSerialNumbersOnReleaseOnly = oItemDefault.ManageSerialNumbersOnReleaseOnly
                            oItem.UoMGroupEntry = oItemDefault.UoMGroupEntry
                            'oItem.SalesUnit = oItemDefault.SalesUnit
                            oItem.DefaultPurchasingUoMEntry = oItemDefault.DefaultPurchasingUoMEntry
                            oItem.DefaultSalesUoMEntry = oItemDefault.DefaultSalesUoMEntry
                            Try
                                oItem.UserFields.Fields.Item("U_ShipRules").Value = oItemDefault.UserFields.Fields.Item("U_ShipRules").Value
                            Catch ex As Exception
                            End Try
                            getUOMInfo(sFirstItemCode, sUOM, sUOMName)
                        Else
                            Dim ex As New Exception("Series item: " & sFirstItemCode & " not found in B1")
                            Throw ex
                        End If
                    Else
                        Dim ex As New Exception("Series item: missing from configuration")
                        Throw ex
                    End If
                End If

                msg = "1.2.8"



                'description = oProducListConfig.ModelName & " - " & sItem as string
                oItem.ItemName = sDescription

                msg = "1.2.9"


                If bIntegration = True And sIntegration = "BXP" Then
                    Try
                        oItem.UserFields.Fields.Item("U_BXPMTOPl").Value = "Y"
                    Catch ex As Exception
                    End Try
                End If
                'For SED/Valogix integration
                Try
                    oItem.UserFields.Fields.Item("U_VLGX_VIV").Value = "N"
                Catch
                    'Just Skip
                End Try
                If sBOMWhse.Trim <> "" Then
                    oItem.DefaultWarehouse = sBOMWhse
                End If

                If sCompanyCustomized = "ANDERSON" Then
                    UpdateAndersonItemUDF(oItem, jsUDFArray)

                ElseIf sCompanyCustomized = "USTC" Then
                    UpdateUSTC_UDF(oItem, jsUDFArray)
                End If

                'oItem.PriceList.Price = dTotPrice.ToString

                If bUpdate Then
                    msg = "1.2.10"
                    iRet = oItem.Update
                Else
                    msg = "1.2.11"
                    iRet = oItem.Add
                End If

                If iRet <> 0 Then
                    oCompany.GetLastError(iErr, sErr)
                    Dim ex As New Exception(sErr)
                    Throw ex
                End If
            End If

        Catch ex As Exception

            Dim ex1 As New Exception("CreateOrUpdateBOM_OITM: " & msg & " " & ex.Message & " | " & ex.StackTrace)
            Throw ex1

        End Try


    End Sub
    Private Sub getCustomDataItems(jsOITM)
        Dim oneCustomDataItem As CIS_API.clsConfigCustomData
        Dim sFieldName, sValue As String, oReturn, oneObject As JsonObject, itemList As JsonArray


        oReturn = Get_PostJson("GET", "Items?$top=1")
        itemList = oReturn("value")
        oneObject = itemList(0)


        For Each oneCustomDataItem In customDataResponse.customData.customData
            sFieldName = oneCustomDataItem.Field
            If DoesItemFieldExist(oneObject, sFieldName) = True Then
                sValue = oneCustomDataItem.Value.ToString
                If sFieldName = "GLMethod" Then
                    sValue = "C"
                End If

                jsOITM(sFieldName) = sValue
                End If

        Next

    End Sub
    Private Function DoesItemFieldExist(oneObject As JsonObject, sFieldName As String) As Boolean
        Dim oneMember As JsonMember

        For Each oneMember In oneObject
            If sFieldName = oneMember.Name Then

                Return True

            End If


        Next


        Return False

    End Function

    Private Function IsPrimitive(value As Object) As Boolean
        If value Is Nothing Then Return True ' JSON null
        If TypeOf value Is String Then Return True
        If TypeOf value Is Integer Then Return True
        If TypeOf value Is Long Then Return True
        If TypeOf value Is Double Then Return True
        If TypeOf value Is Single Then Return True
        If TypeOf value Is Decimal Then Return True
        If TypeOf value Is Boolean Then Return True
        Return False
    End Function


    Private Function GetTranslatedDescription(sItemCode As String) As String
        Dim TranslationsArray As JsonArray, sRequest, sMsg, sQueryOption, ThisItem, ThisTranslation As String
        Dim oJsonReturn, oOneItemTranslation, oBody, obj1 As JsonObject
        'Need to update 

        Try
            ThisTranslation = ""
            oBody = New JsonObject
            oBody("QueryPath") = "$crossjoin(MultiLanguageTranslations,MultiLanguageTranslations/TranslationsInUserLanguages)"
            sQueryOption = "$expand=MultiLanguageTranslations($select=TableName,FieldAlias,PrimaryKeyofobject)"
            sQueryOption &= ",MultiLanguageTranslations/TranslationsInUserLanguages($select=LanguageCodeOfUserLanguage,Translationscontent)"
            sQueryOption &= "&$filter=MultiLanguageTranslations/Numerator eq MultiLanguageTranslations/TranslationsInUserLanguages/KeyFromHeaderTable "
            sQueryOption &= " and MultiLanguageTranslations/TableName eq 'OITM' and MultiLanguageTranslations/FieldAlias eq 'ItemName' and MultiLanguageTranslations/TranslationsInUserLanguages/LanguageCodeOfUserLanguage eq " & iLangCode.ToString
            sQueryOption &= " and MultiLanguageTranslations/PrimaryKeyofobject eq '" & sItemCode & "'"
            oBody("QueryOption") = sQueryOption
            '
            sRequest = "QueryService_PostQuery"
            oJsonReturn = Get_PostJson("POST", sRequest, oBody.ToString)
            TranslationsArray = oJsonReturn("value")
            If TranslationsArray.Count > 0 Then
                oOneItemTranslation = TranslationsArray(0)
                obj1 = oOneItemTranslation("MultiLanguageTranslations/TranslationsInUserLanguages")
                ThisTranslation = obj1("Translationscontent")
            End If

            Return ThisTranslation

        Catch ex As Exception
            sMsg = "UpdateItemDescriptions Error: " & ex.Message
            Dim ex1 As New Exception(sMsg)
            Throw ex1
        End Try

    End Function
    Public Sub getUOMInfo(sItemCode As String, ByRef UOMCode As String, ByRef UOMName As String)
        Dim rs As SAPbobsCOM.Recordset, iUOMGroup As Integer, sSQL As String
        rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)

        UOMCode = ""
        UOMName = ""

        sSQL = "SELECT T0.""ItemCode"", T2.""UomCode"", T2.""UomName"" FROM ""OITM""  T0 INNER JOIN ""OUGP""  T1 ON T0.""UgpEntry"" = T1.""UgpEntry"" INNER JOIN OUOM T2 ON T1.""BaseUom"" = T2.""UomEntry"" WHERE T0.""ItemCode"" = '" & UCase(sItemCode) & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            UOMCode = rs.Fields.Item(1).Value
            UOMName = rs.Fields.Item(2).Value
        End If



    End Sub
    Public Sub UpdateAndersonItemUDF(oOITM As SAPbobsCOM.Items, jsUDFArray As JsonArray)
        Dim i As Integer, sFieldName As String, sFieldValue As String, sUDFValue As String, jsOITM, sPrefix As String
        For i = 0 To oOITM.UserFields.Fields.Count - 1
            sFieldName = oOITM.UserFields.Fields.Item(i).Name
            sFieldValue = oOITM.UserFields.Fields.Item(i).Value.ToString
            If sFieldName.Length >= 9 Then
                sPrefix = sFieldName.Substring(5, 4)
                Select Case UCase(sPrefix)
                    Case "_BD_", "_UC_", "_UG_", "_DI_", "_RD_"
                        oOITM.UserFields.Fields.Item(i).Value = ""

                        For Each jsObj In jsUDFArray

                            If UCase(jsObj("UDFName")) = UCase(sFieldName) Then

                                oOITM.UserFields.Fields.Item(i).Value = jsObj("Value")

                            End If
                        Next
                End Select

            End If
        Next

    End Sub
    Public Sub UpdateUSTC_UDF(oOITM As SAPbobsCOM.Items, jsUDFArray As JsonArray)
        For Each jsObj In jsUDFArray
            oOITM.UserFields.Fields.Item(jsObj("UDFName")).Value = jsObj("Value")
        Next
    End Sub

    Public Sub CreateBOM(oProducListConfig As CIS_API.clsProductListConfig, oContents As CIS_API.clsProductListQuestion(), sBom As String, oCompany As SAPbobsCOM.Company, bIntegration As Boolean, sIntegration As String, sBomType As String, dQtyDivide As Decimal, sFirstItemCode As String)
        Dim bOK As Boolean, iRet, iErr, i, cCount As Integer, sErr, sBody, spartnumber As String
        Dim oBOM As SAPbobsCOM.ProductTrees, bFirst As Boolean, smsg As String
        Dim oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim sItemCode, sCategory, s As String, dQuantity As Double, FirstSegment As String
        Dim jsBom As JsonObject, ar() As String, sErrMsg As String
        Dim jsresult As JsonObject
        If bBuy = True Then
            Exit Sub
        End If

        Try
            sErrMsg = "10"
            ar = oProducListConfig.SmartPart.Split("-")
            FirstSegment = ""
            If ar.Length > 0 Then
                FirstSegment = ar(0)
            End If
            If bVndMkBuy And sFirstItemCode = sBom Then
                Exit Sub 'NO BOM - only the SERIES ITEM
                'Else the first item must be exluded from the BOM below
            End If

            If sBom = "" Then
                'No BOM to create
                Exit Sub
            End If

            If bServiceLayer Then

                sErrMsg = "20" & sBom

                jsBom = New JsonObject
                jsBom("TreeCode") = sBom
                sErrMsg = "20.1"
                jsBom("Quantity") = 1
                jsBom("TreeType") = SAPbobsCOM.BoItemTreeTypes.iProductionTree.ToString
                If IsNumeric(sBomDfltPrc) Then
                    jsBom("PriceList") = sBomDfltPrc.ToString
                End If
                jsBom("U_JC1CfgID") = oProducListConfig.ConfigId
                sErrMsg = "20.2"
                jsBom("U_JC1Answr") = sQuestionsAnswers
                sErrMsg = "20.3"
                If sCompanyCustomized = "PLASTPRO" Then
                    jsBom("U_JC1Hash") = sQuestionsHash.Substring(0, 254)
                    jsBom("U_JC1Answr") = sQuestionsAnswersEnc
                    sErrMsg = "20.4"
                End If

                Select Case sBomType
                    Case "Sales"
                        jsBom("TreeType") = SAPbobsCOM.BoItemTreeTypes.iSalesTree.ToString
                    Case "Assembly"
                        jsBom("TreeType") = SAPbobsCOM.BoItemTreeTypes.iAssemblyTree.ToString
                    Case "Template"
                        jsBom("TreeType") = SAPbobsCOM.BoItemTreeTypes.iTemplateTree.ToString
                    Case Else 'Production
                        jsBom("TreeType") = SAPbobsCOM.BoItemTreeTypes.iProductionTree.ToString
                End Select

                sErrMsg = "20.5"

                If bIntegration = True Then
                    If sIntegration = "ProductionOne" Then
                        jsBom("U_NBS_Lot") = "N"
                        jsBom("U_NBS_OutDays") = "0"
                        jsBom("U_NBS_DwgFile") = ""
                        jsBom("U_NBS_ECNRev") = ""
                        jsBom("U_NBS_MaxLineNum") = ""
                    End If
                End If

                sErrMsg = "21"

                If bBOMDebug Then SetStatusBarMessage(oApplication, "HandleBOMItemsSL ")
                HandleBOMItemsSL(jsBom, oProducListConfig, oContents, bIntegration, sIntegration, oCompany, dQtyDivide, False)


                sErrMsg = "22"
                sErr = jsBom.ToString
                sBody = jsBom.ToString


                If sCompanyCustomized = "LUXWALL" Then
                    'sBody = sBody.Replace("pit_Item", "itItems")
                End If

                'IF BOM exists then patch else Post
                sErrMsg = "23"

                Try
                    sErrMsg = "24"
                    jsresult = Get_PostJson("POST", "ProductTrees", sBody)

                Catch ex As Exception
                    sErrMsg = "25"
                    'Probably already exists so PATCH
                    jsresult = Get_PostJson("PATCH", "ProductTrees('" & sBom & "')", sBody)
                End Try

            Else

                sErrMsg = "30"
                CreateBOMHeader(oBOM, sBom)
                oBOM = oCompany.GetBusinessObject(BoObjectTypes.oProductTrees)
                oBOM.Quantity = 1
                oBOM.TreeCode = sBom
                oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iProductionTree
                oBOM.UserFields.Fields.Item("U_JC1CfgID").Value = oProducListConfig.ConfigId
                If IsNumeric(sBomDfltPrc) Then
                    Try
                        oBOM.PriceList = CInt(sBomDfltPrc)
                    Catch ex As Exception

                    End Try

                End If


                Select Case sBomType
                    Case "Sales"
                        oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iSalesTree
                    Case "Assembly"
                        oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iAssemblyTree
                    Case "Template"
                        oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iTemplateTree
                    Case Else 'Production
                        oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iProductionTree
                End Select

                If bIntegration = True Then
                    If sIntegration = "ProductionOne" Then
                        oBOM.UserFields.Fields.Item("U_NBS_Lot").Value = "N"
                        oBOM.UserFields.Fields.Item("U_NBS_OutDays").Value = "0"
                        oBOM.UserFields.Fields.Item("U_NBS_DwgFile").Value = ""
                        oBOM.UserFields.Fields.Item("U_NBS_ECNRev").Value = ""
                    End If
                End If

                bFirst = True

                If bBOMDebug Then SetStatusBarMessage(oApplication, "HandleBOMItems ")
                HandleBOMItems(oBOM, oProducListConfig, oContents, bIntegration, sIntegration, oCompany, dQtyDivide)


                s = oBOM.GetAsXML

                If bBOMDebug Then SetStatusBarMessage(oApplication, "oBOM.Add ")

                iRet = oBOM.Add()
                If iRet <> 0 Then
                    oCompany.GetLastError(iErr, sErr)
                    SetStatusBarMessage(oApplication, sErr)
                    If iErr = -2028 Then
                        smsg = CheckForInvalidPartNumber(oBOM, oCompany)
                        Dim ex As New Exception(smsg)
                        Throw ex
                    Else
                        Dim ex As New Exception(sErr & " : " & s)
                        Throw ex
                    End If
                    Trace.WriteLine(" BOM XML:" & s)
                End If

            End If

        Catch ex As Exception
            If IsNothing(sBomDfltPrc) Then
                sBomDfltPrc = "00"
            End If

            Dim ex1 As New Exception("Error in CreateBOM: " & sErrMsg & " " & sBomDfltPrc.ToString & " " & ex.Message & " " & ex.StackTrace)
            Throw ex1

        End Try


    End Sub
    Public Sub CreateBOMHeader(ByRef oBOM As SAPbobsCOM.ProductTrees, sBOM As String)

        oBOM = oCompany.GetBusinessObject(BoObjectTypes.oProductTrees)
        oBOM.Quantity = 1
        oBOM.TreeCode = sBOM
        oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iProductionTree
        If IsNumeric(sBomDfltPrc) Then
            oBOM.PriceList = sBomDfltPrc.ToString
        End If


        Select Case sBomType
            Case "Sales"
                oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iSalesTree
            Case "Assembly"
                oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iAssemblyTree
            Case "Template"
                oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iTemplateTree
            Case Else 'Production or SPOrder
                'For SPOrder create regular Bom to store data but create as special production order in B1 
                oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iProductionTree
        End Select

        If bIntegration = True Then
            If sIntegration = "ProductionOne" Then
                oBOM.UserFields.Fields.Item("U_NBS_Lot").Value = "N"
                oBOM.UserFields.Fields.Item("U_NBS_OutDays").Value = "0"
                oBOM.UserFields.Fields.Item("U_NBS_DwgFile").Value = ""
                oBOM.UserFields.Fields.Item("U_NBS_ECNRev").Value = ""
            End If
        End If

    End Sub

    Public Sub HandleOneDealer(sCardCode As String, sUpdateShipTo As String, oCompany As SAPbobsCOM.Company)
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CIS_API.clsLocationFilter
        Dim oqryResponse As CIS_API.clsDealerQueryResponse
        Dim oCreateDealersResponse As CIS_API.clsCreateDealerResponse
        Dim oUpdateDealerResponse As CIS_API.clsUpdateDealerResponse
        Dim oResponse As CIS_API.clsGetDealerResponse
        Dim oDealer As CIS_API.clsDealer, iErr, iRet As Integer, sCISDealerId, sCISEntityID, sErr As String
        Dim bfound As Boolean, oBP As SAPbobsCOM.BusinessPartners, bOK As Boolean
        Dim IDList() As Integer
        Dim sYN, CISKey, CISPwd, CIS_APIUrl, CISUser, sMSG, sErrMsg, s, s2 As String
        sCISDealerId = "0"

        Try

            'If sCardType.Trim <> "C" Then
            ' Exit Sub
            ' End If

            oBP = oCompany.GetBusinessObject(BoObjectTypes.oBusinessPartners)
            bOK = oBP.GetByKey(sCardCode)


            If bOK = False Then
                Dim ex As New Exception("HandleOneBP. BP not found: " & sCardCode)
                Throw ex
            End If

            Dim sCISCurrencyLocale = GetCISCurrencyLocale(oCompany, oBP.Currency)

            If oBP.CardType <> SAPbobsCOM.BoCardTypes.cCustomer Then
                Exit Sub 'Sync customers only
            End If

            'If oBP.Valid = BoYesNoEnum.tNO Then
            '    Exit Sub
            'End If

            'sCISDealerId = oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value.ToString.Trim 'oBP.CardCode.Trim
            'If sCISDealerId = "" Then
            '    sCISDealerId = "-99" 'To force insertion of new customer record in CIS
            'End If

            'oResponse = oCIS_API.GetCustomer(sCISDealerId)


            bfound = CISDealerQuery(oCIS_API, oBP.CardCode, oDealer, IDList)

            If bfound = True Then
                'Update Existing
                sCISDealerId = oDealer.DealerId '
                CISDealerFields(oDealer, oBP, oCompany)
                oUpdateDealerResponse = oCIS_API.UpdateDealer(oDealer, Nothing)
                If oUpdateDealerResponse.success = True Then
                    'OK - Do Nothing
                Else
                    Dim ex As New Exception("Failed to update Dealer " & oBP.CardCode & " " & oUpdateDealerResponse.message)
                    Throw ex
                End If

                s = oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value
                s2 = oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value
                If Not IsNumeric(s) Then
                    s = "0"
                End If
                If Not IsNumeric(s2) Then
                    s2 = "0"
                End If


                If s.ToString.Trim = sCISDealerId.ToString.Trim _
                    And s2.ToString.Trim = oDealer.DealerId Then
                    'Do nothing
                Else
                    'This causes a multi user conflict if called by the form - modified by another user - not needed most of the time, however.
                    If UCase(sLinkBP).Trim <> "CARDCODE" Then
                        oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value = sCISDealerId.ToString.Trim
                        oBP.UserFields.Fields.Item("U_JC1_CIS_Num").Value = oDealer.DealerId
                        iRet = oBP.Update
                        If iRet <> 0 Then
                            oCompany.GetLastError(iErr, sErr)
                            Dim ex As New Exception(" Error updating BP " & oBP.CardCode & " " & sErr)
                            'Throw ex
                        End If
                    End If
                End If

            Else

                'Create New
                If oBP.Valid = BoYesNoEnum.tYES Then
                    'no need to create invalid dealers

                    oDealer = New CIS_API.clsDealer
                    CISDealerFields(oDealer, oBP, oCompany)
                    oDealer.AccountNumber = oBP.CardCode
                    '
                    oCreateDealersResponse = oCIS_API.CreateDealer(oDealer, Nothing)

                    If oCreateDealersResponse.success = True Then
                        sCISDealerId = oCreateDealersResponse.DealerId.ToString
                        oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value = sCISDealerId
                        oResponse = oCIS_API.GetDealer(sCISDealerId, Nothing)
                        If UCase(sLinkBP).Trim <> "CARDCODE" Then
                            oDealer = oResponse.Dealer
                            oBP.UserFields.Fields.Item("U_JC1_CIS_Num").Value = sCISDealerId
                            iRet = oBP.Update
                            If iRet <> 0 Then
                                oCompany.GetLastError(iErr, sErr)
                                Dim ex As New Exception(sErr)
                                Throw ex
                            End If
                        End If
                    Else
                        Dim ex As New Exception("Failed to create Dealer" & oBP.CardCode & " " & oCreateDealersResponse.message)
                        Throw ex
                    End If

                End If

            End If



            If sUpdateShipTo = "Y" Then

                HandleShipTo(oBP, sCISDealerId, True, sCISCurrencyLocale)

            End If


            If sCompanyCustomized = "BOGEN" Then

                'This adds an extra customer to the dealer in CIS
                HandleOneBP(sCardCode, sUpdateShipTo, oCompany, sCISDealerId, sErrMsg)

            ElseIf bCISSyncd = True Then

                'This adds a "customer" for the dealer with no shiptos
                'May not be correct if shipto is needed.
                HandleOneBP(sCardCode, "N", oCompany, sCISDealerId, sErrMsg)

            End If


        Catch ex As Exception

            GetOneConfigRec("CISAPIKey", sYN, CISKey, oCompany)
            GetOneConfigRec("CISAPIUser", sYN, CISUser, oCompany)
            GetOneConfigRec("CISAPIPwd", sYN, CISPwd, oCompany)
            GetOneConfigRec("CISAPIUrl", sYN, CIS_APIUrl, oCompany)

            sMSG = "CIS API Parameters: " & CISKey & " " & CISUser & " " & CISPwd & " " & CIS_APIUrl
            Trace.WriteLine(sMSG)

            Dim ex1 As New Exception("Error in HandleOneDealer. " & ex.Message) '& " " & oCIS_API
            Throw ex1

        End Try

    End Sub
    Public Sub HandleOneBP(sCardCode As String, sUpdateShipTo As String, oCompany As SAPbobsCOM.Company, sCISDealerID As String, ByRef sErrMsg As String, Optional bSyncOne As Boolean = False)
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CIS_API.clsLocationFilter
        Dim oqryResponse As CIS_API.clsCustomerQueryResponse
        Dim oCreateCustomerResponse As CIS_API.clsCreateCustomerResponse
        Dim oUpdateCustomerResponse As CIS_API.clsUpdateCustomerResponse
        Dim oResponse As CIS_API.clsGetCustomerResponse
        Dim oCustomer As CIS_API.clsCustomer, iErr, iRet As Integer, sCISCustId, sCISEntityID, sErr As String
        Dim bfound As Boolean, oBP As SAPbobsCOM.BusinessPartners, bOK As Boolean
        Dim IDList() As Integer, sCIS_BP_Updt As String
        Dim sYN, CISKey, CISPwd, CIS_APIUrl, CISUser, CIS_Synch, sMSG As String, sCISCurrencyLocale As String
        Dim sVatCode As String, dVatRate As Double

        Try

            'If sCardType.Trim <> "C" Then
            ' Exit Sub
            ' End If

            oBP = oCompany.GetBusinessObject(BoObjectTypes.oBusinessPartners)
            bOK = oBP.GetByKey(sCardCode)
            sErrMsg = ""

            If bOK = False Then
                Dim ex As New Exception(" BP not found: " & sCardCode)
                Throw ex
            End If

            'If oBP.Valid = BoYesNoEnum.tNO Then
            '    Exit Sub
            'End If


            CIS_Synch = oBP.UserFields.Fields.Item("U_JC1_CISSynch").Value
            If UCase(CIS_Synch.Trim) = "N" Then
                Exit Sub
            End If



            If oBP.CardType = SAPbobsCOM.BoCardTypes.cSupplier Then
                Exit Sub 'Sync customers and leads only
            End If

            sCISCurrencyLocale = GetCISCurrencyLocale(oCompany, oBP.Currency)


            bfound = CISCustomerQuery(oCIS_API, oBP.CardCode, oCustomer, IDList)



            If bfound = True Then
                'Update Existing
                sCISCustId = oCustomer.CustomerId

                '
                CISCustomerFields(oCustomer, oBP, oCompany, sCISCurrencyLocale, sCISDealerID, sErrMsg)
                oUpdateCustomerResponse = oCIS_API.UpdateCustomer(oCustomer, Nothing)
                If oUpdateCustomerResponse.success = True Then
                    'OK - Do Nothing
                Else
                    Dim ex As New Exception("Failed to update Customer " & oBP.CardCode & " " & oUpdateCustomerResponse.message)
                    Throw ex
                End If

                If oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value.ToString.Trim = sCISCustId.ToString.Trim _
                    And oBP.UserFields.Fields.Item("U_JC1_CIS_Num").Value.ToString.Trim = oCustomer.CustomerNumber.Trim Then
                    'Do nothing
                Else
                    'This causes a multi user conflict if called by the form - modified by another user - not needed most of the time, however.
                    If UCase(sLinkBP).Trim <> "CARDCODE" Then
                        oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value = sCISCustId.ToString.Trim
                        oBP.UserFields.Fields.Item("U_JC1_CIS_Num").Value = oCustomer.CustomerNumber.Trim
                        iRet = oBP.Update
                        If iRet <> 0 Then
                            oCompany.GetLastError(iErr, sErr)
                            Dim ex As New Exception(" Error updating BP " & oBP.CardCode & " " & sErr)
                            'Throw ex
                        End If
                    End If
                End If

            Else

                If oBP.Valid = BoYesNoEnum.tNO Then
                    'No need to create an invalid customer in CIS
                    Exit Sub
                End If

                'Create New
                oCustomer = New CIS_API.clsCustomer
                CISCustomerFields(oCustomer, oBP, oCompany, sCISCurrencyLocale, sCISDealerID, sErrMsg)
                oCustomer.CustomerNumber = oBP.CardCode
                '
                oCreateCustomerResponse = oCIS_API.CreateCustomer(oCustomer, Nothing)
                If oCreateCustomerResponse.success = True Then
                    sCISCustId = oCreateCustomerResponse.CustomerId.ToString
                    oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value = sCISCustId
                    oResponse = oCIS_API.GetCustomer(sCISCustId, Nothing)
                    If UCase(sLinkBP).Trim <> "CARDCODE" Then
                        oCustomer = oResponse.Customer
                        oBP.UserFields.Fields.Item("U_JC1_CIS_Num").Value = oCustomer.CustomerNumber.Trim
                        iRet = oBP.Update
                        If iRet <> 0 Then
                            oCompany.GetLastError(iErr, sErr)
                            Dim ex As New Exception(sErr)
                            Throw ex
                        End If
                    End If
                Else
                    Dim ex As New Exception("Failed to create Customer" & oBP.CardCode & " " & oCreateCustomerResponse.message)
                    Throw ex
                End If

            End If



            If sUpdateShipTo = "Y" Then
                HandleShipTo(oBP, sCISCustId, False, sCISCurrencyLocale, bSyncOne)
            End If

            If bCISSynCn = True Then
                HandleBPContacts(oBP, sCISCustId)
            End If

        Catch ex As Exception

            GetOneConfigRec("CISAPIKey", sYN, CISKey, oCompany)
            GetOneConfigRec("CISAPIUser", sYN, CISUser, oCompany)
            GetOneConfigRec("CISAPIPwd", sYN, CISPwd, oCompany)
            GetOneConfigRec("CISAPIUrl", sYN, CIS_APIUrl, oCompany)

            sMSG = "CIS API Parameters: " & CISKey & " " & CISUser & " " & CISPwd & " " & CIS_APIUrl
            Trace.WriteLine(sMSG)

            Dim ex1 As New Exception("Error in HandleOneBP. " & ex.Message) '& " " & oCIS_API
            Throw ex1

        End Try

    End Sub
    Private Sub CISCustomerFields(ByRef oCustomer As CIS_API.clsCustomer, oBP As SAPbobsCOM.BusinessPartners, oCompany As SAPbobsCOM.Company, sCurrency As String, sCISDealerID As String, ByRef sErrMsg As String)
        Dim s As String
        Dim Address As String, BillToBuildingFloorRoom As String, City As String, BillToState As String, MailZipCode As String, Country As String, FreeText As String,
                                     ContactPerson As String, DiscountPercent As Double, EmailAddress As String, Fax As String, Frozen As SAPbobsCOM.BoYesNoEnum, CardName As String,
                                     Phone1 As String, ReferenceDetails As String, SalesPersonCode As Integer, ShippingType As Integer, ExternalReference1, ExternalReference2, ExternalReference3 As String, sYN As String,
                                     iPayterms As Integer, bAllowMultipleBillTos As Boolean


        ExternalReference1 = ""
        ExternalReference2 = ""
        ExternalReference3 = ""

        'ExternalReference1
        Try
            ExternalReference1 = GetShipName(oCompany, oBP.ShippingType)
        Catch
        End Try

        'ExternalReference2
        iPayterms = 0
        Try
            iPayterms = oBP.PayTermsGrpCode
            ExternalReference2 = GetPaymentTerms(iPayterms, oCompany)
        Catch ex As Exception
        End Try


        'ExternalReference3
        Try
            ExternalReference3 = oBP.UserFields.Fields.Item("U_JC1_PORequired").Value
        Catch
        End Try
        Try
            If UCase(sCompanyCustomized) = "RAZ" Or bFrtCostZn Then

                Dim sFreightCode As String
                sFreightCode = oBP.UserFields.Fields.Item("U_JC1_FrtStatus").Value
                If sFreightCode = "S" Then
                    ExternalReference3 = "Standard"
                ElseIf sFreightCode = "E" Then
                    ExternalReference3 = "Exempt"
                End If
            End If

        Catch
        End Try

        If UCase(sCompanyCustomized) = "ONRITE" Then

            ExternalReference2 = oBP.UserFields.Fields.Item("U_CON_SHPNOTE").Value
            Try
                sYN = oBP.UserFields.Fields.Item("U_JC1_HidePrice").Value
            Catch ex As Exception
                sYN = "N"
            End Try

            If sYN = "Y" Then
                ExternalReference3 = "Y" 'Hide price in CIS
            Else
                ExternalReference3 = "N"
            End If
        ElseIf UCase(sCompanyCustomized) = "BOGEN" Then

            If ExternalReference3 <> "N" Then
                ExternalReference3 = "Y"
            End If

        ElseIf UCase(sCompanyCustomized) = "FRANKE" Then

            ExternalReference1 = oBP.ChannelBP

        ElseIf UCase(sCompanyCustomized) = "RAZ" Then
            Try
                ExternalReference1 = GetPriceListName(oCompany, oBP.PriceListNum.ToString)
            Catch ex As Exception
            End Try
        End If

        CardName = oBP.CardName
        If IsNothing(CardName) Then
            CardName = ""
        End If
        If CardName.Trim = "" Then
            CardName = oBP.CardCode
        End If


        If oBP.Frozen = BoYesNoEnum.tYES Then
            Frozen = BoYesNoEnum.tYES
        ElseIf oBP.Valid = BoYesNoEnum.tNO Then
            Frozen = BoYesNoEnum.tYES
        Else
            Frozen = BoYesNoEnum.tNO
        End If

        bAllowMultipleBillTos = False
        Try
            If oBP.UserFields.Fields.Item("U_JC1_AllowMultipleBillTos").Value = "Y" Then
                bAllowMultipleBillTos = True
            End If
        Catch ex As Exception
        End Try

        CISCustomerFieldsUpdate(oCompany, oCustomer, oBP.Address, oBP.Block, oBP.City, oBP.BillToState, oBP.ZipCode, oBP.Country, oBP.FreeText, oBP.ContactPerson, oBP.DiscountPercent, oBP.EmailAddress, oBP.Fax, Frozen, CardName, oBP.Phone1, oBP.ReferenceDetails, oBP.SalesPersonCode, ExternalReference1, ExternalReference2, ExternalReference3, sCurrency, sCISDealerID, sErrMsg, bAllowMultipleBillTos)

    End Sub
    Private Sub CISCustomerFieldsUpdate(oCompany As SAPbobsCOM.Company, ByRef oCustomer As CIS_API.clsCustomer, Address As String, Block As String, City As String, BillToState As String, MailZipCode As String, Country As String, FreeText As String,
                                         ContactPerson As String, DiscountPercent As Double, EmailAddress As String, Fax As String, Frozen As SAPbobsCOM.BoYesNoEnum, CardName As String, Phone1 As String, ReferenceDetails As String, SalesPersonCode As Integer, ExternalReference1 As String, ExternalReference2 As String, ExternalReference3 As String, sCurrency As String, sCISDealerID As String, ByRef sErrMsg As String, bAllowMultipleBillTos As Boolean)
        Dim s As String, CISUser, iCISDealerID As Integer, bFound As Boolean

        oCustomer.Address1 = Address
        oCustomer.Address2 = Block

        oCustomer.City = City
        oCustomer.State = BillToState
        oCustomer.Zip = Left(MailZipCode, 10)
        oCustomer.Country = Country

        'oCustomer.Comment = FreeText

        oCustomer.Contact = ContactPerson
        'oCustomer.CSRId = OwnerIDNumber 
        'oCustomer.CustomerId 'Not Editable
        'oCustomer.CustomerNumber 'Not Editable
        'oCustomer.DealerId '?
        'oCustomer.DefaultLineItemAdjustment '?
        oCustomer.DiscountPct = DiscountPercent
        oCustomer.Email = EmailAddress
        'oCustomer.ExternalReference2 = '??
        oCustomer.Fax = Fax
        If Frozen = SAPbobsCOM.BoYesNoEnum.tYES Then
            oCustomer.IsActive = False
        Else
            oCustomer.IsActive = True
        End If
        oCustomer.Name = CardName
        oCustomer.Phone = Phone1
        oCustomer.Reference = ReferenceDetails '?

        Try
            oCustomer.DealerId = 1
        Catch
        End Try

        If UCase(sCompanyCustomized) = "RAZ" Or UCase(sCompanyCustomized) = "BOGEN" Then
            CISUser = HandleSalesRep(SalesPersonCode, oCompany)
            oCustomer.SalesRepId = CISUser

            If UCase(sCompanyCustomized) = "BOGEN" Then
                Try
                    iCISDealerID = CInt(sCISDealerID)
                    If iCISDealerID > 1 Then 'not 0 or 1
                        oCustomer.DealerId = iCISDealerID
                    End If
                Catch
                End Try
            End If
        Else
            sErrMsg = ""
            'Get CIS user id for the default sales rep
            '1. Has it been set up in B1

            If bSlsRepCk = False Then
                oCustomer.SalesRepId = 0
            ElseIf SalesPersonCode = "-1" Then
                'Not in set in B1 so must be zero
                oCustomer.SalesRepId = 0
            Else
                '2. Is it set up in CIS
                bFound = CISB1SalesmanQuery(SalesPersonCode, CISUser)
                If bFound Then
                    'No Problem - Just use it
                    oCustomer.SalesRepId = CISUser
                Else
                    'Try to look up by Name in CIS
                    'not in CIS so must be set to zero -oCustomer.SalesRepId = 0
                    'ignore - this customer will not have a default

                    oCustomer.SalesRepId = 0
                    If bSlsRepCk Then

                        'issue an error
                        sErrMsg = "Salesperson User not found in CIS! B1 SP Code: " & SalesPersonCode
                        sErrMsg = sErrMsg & " " & ValidateCISDefaultSalesID(oCustomer)

                    Else

                        'Is the current value in oCustomer.SalesRepId a valid CIS User?
                        'If not then set to zero
                        'Dim sCISB1ExternalKey, sResponse As String
                        'If oCustomer.SalesRepId <> 0 Then

                        '    Try
                        '        sResponse = CISUserQuery(oCustomer.SalesRepId.ToString, sCISB1ExternalKey)
                        '    Catch ex As Exception
                        '        sResponse = ""
                        '    End Try


                        '    If sResponse.Trim = "" Then
                        '        'this is not a valid CIS User
                        '        'Issue error
                        '        'sErrMsg = "CIS Customer Default Salesperson User not found! B1 SP Code: "
                        '        'This will set the default to 0 so it does not error when updating customer
                        '        sErrMsg = sErrMsg & " " & ValidateCISDefaultSalesID(oCustomer)
                        '        'bSlsRepCk is false so don't issue error
                        '        sErrMsg = ""

                        '    End If

                        'End If

                    End If

                End If


            End If

        End If

        oCustomer.ExternalReference1 = ExternalReference1
        oCustomer.ExternalReference2 = ExternalReference2
        oCustomer.ExternalReference3 = ExternalReference3


        Try
            oCustomer.AllowMultipleBillTos = bAllowMultipleBillTos
        Catch ex As Exception
            s = s
        End Try


        oCustomer.CurrencyLocale = sCurrency




    End Sub
    Private Function ValidateCISDefaultSalesID(oCustomer As CIS_API.clsCustomer) As String
        Dim sCISB1ExternalKey, sCISResponse, sResponse As String

        'Is the current value in oCustomer.SalesRepId a valid CIS User?
        'If not then issue message and set to zero

        sResponse = ""

        If 1 = 2 Then
            oCustomer.SalesRepId = 77
        End If

        If oCustomer.SalesRepId = 0 Then
            sResponse = "" 'Just return a blank to signal no problem

        Else

            Try
                'If sCISResponse blank then the user does not exist
                sCISResponse = CISUserQuery(oCustomer.SalesRepId.ToString, sCISB1ExternalKey)
            Catch ex As Exception
                sResponse = ex.Message 'error in CIS so issue error
            End Try


            If sCISResponse.Trim = "" Then
                'this is not a valid CIS User
                'Issue error
                sResponse = " | CIS Customer Default Salesperson  not found! B1 SP Code: " & oCustomer.SalesRepId.ToString & " Set to Zero"
                'This will correct the bad data in CIS
                oCustomer.SalesRepId = 0
            Else
                'A valid CIS User so no problem
                sResponse = ""
            End If

        End If

        Return sResponse

    End Function
    Public Function GetShipName(oCompany As SAPbobsCOM.Company, sShipCode As String) As String

        Dim oShip As SAPbobsCOM.ShippingTypes, bFound As Boolean

        oShip = oCompany.GetBusinessObject(BoObjectTypes.oShippingTypes)

        bFound = oShip.GetByKey(sShipCode)

        If bFound = True Then

            Return oShip.Name

        Else

            Return ""

        End If

    End Function
    Public Function HandleSalesRep(iSalesRepId As Integer, oCompany As SAPbobsCOM.Company) As Integer
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, iCISUser As Integer, sSlpName As String

        rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)
        iCISUser = 0

        'Get the Sales Rep Name
        sSQL = "Select ""SlpName"" from OSLP where ""SlpCode"" = " & iSalesRepId.ToString
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            'Try to look up default sales rep in CIS by Name
            sSlpName = rs.Fields.Item(0).Value
            CISUserQuery(sSlpName, iCISUser)
            Return iCISUser
        Else
            Return 0
        End If


        'else - handle standard sales rep logic

        Return 0


    End Function
    Public Function GetSalesRep(sCISKey As String, oCompany As SAPbobsCOM.Company) As Integer
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, SlpCode As Integer, sSlpName, sCommand, s, sReference As String
        Dim objJson, objItem As Jayrock.Json.JsonObject, arJson As Jayrock.Json.JsonArray


        Try



            If IsNumeric(sCISKey) Then
                'get the name
                sSlpName = CISUserQuery(sCISKey, sReference)
                If sSlpName.Trim = "" Then
                    Return -1
                Else
                    'Get the Sales Rep Name
                    If bServiceLayer = True Then

                        sCommand = "SalesPersons()?$filter=SalesEmployeeName eq '" & sSlpName.Trim & "'&$select=SalesEmployeeCode"
                        objJson = Get_PostJson("GET", sCommand)
                        'objJson = currentOdataService.Get_PostJson(sCommand, "GET")
                        arJson = objJson("value")
                        If arJson.Count < 1 Then
                            Return -1
                        Else
                            objItem = arJson(0)
                            s = objItem("SalesEmployeeCode").ToString
                            Return CInt(s)
                        End If


                    Else
                        'Get the Sales Rep Name
                        rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)
                        sSQL = "Select ""SlpCode"" from OSLP where ""SlpName"" = '" & sSlpName & "'"
                        rs.DoQuery(sSQL)
                        If rs.RecordCount > 0 Then
                            'Try to look up default sales rep in CIS by Name
                            SlpCode = rs.Fields.Item(0).Value
                            Return SlpCode
                        Else
                            Return -1
                        End If

                    End If


                End If

            Else
                Return -1
            End If


        Catch ex As Exception
            Throw ex
        End Try


    End Function
    Private Function GetPaymentTerms(iPayterms As Integer, oCompany As SAPbobsCOM.Company) As String
        Dim sSQL, sPayTerms As String, rs As SAPbobsCOM.Recordset

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sPayTerms = ""

        If iPayterms <> 0 Then
            sSQL = "Select ""PymntGroup""  from OCTG where ""GroupNum"" = " & iPayterms.ToString
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sPayTerms = rs.Fields.Item(0).Value
            End If

        End If

        Return sPayTerms

    End Function
    Public Function CISCustomerQuery(oCIS_API As CIS_API.CIS_API5, sKey As String, ByRef oCustomer As CIS_API.clsCustomer, ByRef IDList() As Integer, Optional LocationField As CIS_API.LocationField = CIS_API.LocationField.CUSTNUMBER) As Boolean
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CIS_API.clsLocationFilter
        Dim s As String
        Dim oqryResponse As CIS_API.clsCustomerQueryResponse

        Try

            FilterList(0) = New CIS_API.clsLocationFilter
            FilterList(0).Field = LocationField
            FilterList(0).PredValue = sKey
            FilterList(0).Relation = CIS_API.QueryRelation.EQ
            qryInput.FilterList = FilterList
            oqryResponse = oCIS_API.QueryCustomers(qryInput, Nothing)
            If oqryResponse.success = True Then
                If oqryResponse.NumberFound > 0 Then
                    Try
                        oCustomer = oqryResponse.Customers(0)
                    Catch
                    End Try
                    IDList = oqryResponse.CustomerIDs
                Else
                    Return False
                End If
                Return True
            Else
                Dim ex As New Exception(oqryResponse.message)
                Throw ex
            End If


        Catch ex As Exception
            s = "CISCustomerQuery " & ex.Message
            Dim ex1 As New Exception(s)
            Throw ex1

        End Try

    End Function
    Public Function GetCISCurrencyLocale(oCompany As SAPbobsCOM.Company, sB1CurrencyCode As String) As String
        Dim sSQL, sCISLocale, ar() As String, rs As SAPbobsCOM.Recordset


        Try

            If sB1CurrencyCode = "##" Then
                If sCompanyCustomized = "LECO" Then
                    sCISLocale = "en-AU"
                    Return sCISLocale
                Else
                    sCISLocale = ""
                    Return sCISLocale
                End If


            End If

            sCISLocale = "en-US"
            If sB1CurrencyCode = "EUR" Or sB1CurrencyCode = "€" Or sB1CurrencyCode = "£" Then

                If EURLocale.Trim = "" Then
                    sCISLocale = "en-IE"
                Else
                    sCISLocale = EURLocale
                End If

            ElseIf diCurrency.ContainsKey(sB1CurrencyCode) Then

                sCISLocale = diCurrency(sB1CurrencyCode)

            Else

                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

                If sB1CurrencyCode = "$" Then
                    sSQL = " Select  "
                    sSQL &= " Case "
                    sSQL &= " when Substring(""CurrName"", 1, 2) = 'Ca' then 'en-CA' "
                    sSQL &= " when Substring(""CurrName"", 1, 2) = 'US' then 'en-US' "
                    sSQL &= " when Substring(""CurrName"", 1, 2) = 'AU' then 'en-AU'"
                    sSQL &= " when Substring(""CurrName"", 1, 2) = 'Ne' then 'en-NZ'"
                    sSQL &= " when Substring(""CurrName"", 1, 2) = 'Si' then 'zh-SG'"
                    sSQL &= " when Substring(""CurrName"", 1, 2) = 'Ho' then 'zh-HK'"
                    sSQL &= " when Substring(""CurrName"", 1, 2) = 'Ta' then 'zh-TW'"
                    sSQL &= " else ""CurrCode"" "
                    sSQL &= " End"
                    sSQL &= " from OCRN "
                    sSQL &= " Where ""CurrCode"" = '$'"
                    rs.DoQuery(sSQL)
                    If rs.RecordCount > 0 Then
                        sCISLocale = rs.Fields.Item(0).Value
                        Return sCISLocale
                    Else
                        Dim ex As New Exception
                        Throw ex
                    End If
                Else
                    Select Case sB1CurrencyCode

                        Case "EUR", "€", "DKK", "SEK", "£"
                            If EURLocale.Trim = "" Then
                                sCISLocale = "en-IE"
                            Else
                                sCISLocale = EURLocale
                            End If
                        Case "AUD"
                            sCISLocale = "en-AU"
                        Case "CAD", "CAN" 'Note: customer Hydmech uses non-standard code "CAN" for CAD
                            sCISLocale = "en-CA"
                        Case "GBP"
                            sCISLocale = "en-GB"
                        Case "USD"
                            sCISLocale = "en-US"
                        Case "ZAR"
                            sCISLocale = "en-ZA"
                        Case "NZD"
                            sCISLocale = "en-NZ"
                        Case Else
                            Dim ex As New Exception
                            Throw ex
                    End Select

                End If

            End If

            Return sCISLocale


        Catch ex As Exception

            Dim ex1 As New Exception("GetCISCurrencyLocale Error! " & ex.Message & " Code: " & sB1CurrencyCode)

            Throw ex1


        End Try

    End Function
    Private Sub HandleBPContacts(oBP As SAPbobsCOM.BusinessPartners, sCISCustId As String)
        Dim i As Integer, oContact As CIS_API.clsContact
        Dim oCreateContactResponse As CIS_API.clsCreateContactResponse
        Dim oContactResponse As CIS_API.clsGetContactResponse
        Dim sContactID As String, oUpdateContactResponse As CIS_API.clsUpdateContactResponse
        Dim iErr, iRet As Integer, sErr, s, s2, sName As String, schar, sInternalCode As String

        schar = Chr(34)

        Try

            For i = 0 To oBP.ContactEmployees.Count - 1
                oBP.ContactEmployees.SetCurrentLine(i)

                sName = oBP.ContactEmployees.Name
                If sName.Trim = "" Then
                    GoTo Next_For
                End If

                sInternalCode = oBP.ContactEmployees.InternalCode
                If sInternalCode.Trim = "" Then
                    GoTo Next_For
                End If

                sContactID = CISContactQuery(oCIS_API, sCISCustId, sInternalCode)

                If sContactID.Trim = "" Then
                    'Try to look up by name
                    sContactID = CISContactQueryByName(oCIS_API, sCISCustId, oBP.ContactEmployees.Name)
                End If

                If sContactID.Trim <> "" Then

                    'Update Existing
                    oContactResponse = oCIS_API.GetContact(sContactID, Nothing)
                    oContact = oContactResponse.Contact
                    CISContactFields(oContact, oBP, sCISCustId)
                    oUpdateContactResponse = oCIS_API.UpdateContact(oContact, Nothing)
                    If oUpdateContactResponse.success = True Then
                        'OK - Do Nothing
                    Else
                        Dim ex As New Exception("Failed to update Contact  for Customer" & oBP.CardCode & " " & oUpdateContactResponse.message & " Contact Name: " & sName)
                        Throw ex
                    End If

                Else
                    'AddNew
                    oContact = New CIS_API.clsContact
                    CISContactFields(oContact, oBP, sCISCustId)
                    Try
                        oCreateContactResponse = oCIS_API.CreateContact(oContact, Nothing)
                    Catch ex As Exception
                        s = ex.Message
                        Throw ex
                    End Try

                    If oCreateContactResponse.success = True Then
                        sContactID = oCreateContactResponse.ContactId
                    Else
                        s = oCreateContactResponse.message
                        Dim ex As New Exception("Failed to add Contact for Customer" & oBP.CardCode & " " & oCreateContactResponse.message & " Contact: " & oBP.ContactEmployees.Name)
                        Throw ex
                    End If

                End If

Next_For:

            Next

        Catch ex As Exception
            Dim ex1 As New Exception("Error in HandleBPContacts. " & ex.Message)
            Throw ex1
        End Try

    End Sub
    Private Sub HandleShipTo(oBP As SAPbobsCOM.BusinessPartners, sCISCustId As String, bIsDealer As Boolean, sCurrencyLocale As String, Optional bSyncOne As Boolean = False)
        Dim i As Integer, oShipTo As CIS_API.clsShipTo
        Dim oCreateShipToResponse As CIS_API.clsCreateShipToResponse
        Dim oGetShipToResponse As CIS_API.clsGetShipToResponse
        Dim sShipToID As String, oUpdateShipToResponse As CIS_API.clsUpdateShipToResponse
        Dim iErr, iRet As Integer, sErr, s, s2, sName As String, schar As String, dVatRate As Double
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sLoc As String

        schar = Chr(34)

        Try

            sLoc = "1.0"

            'get the vat rate if needed
            dVatRate = 0
            If bVAT And oBP.VatGroup.Trim <> "" Then
                rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)
                sSQL = "SELECT ""Rate"" FROM OVTG where ""Code"" = '" & oBP.VatGroup.Trim & "'"
                rs.DoQuery(sSQL)
                If rs.RecordCount > 0 Then
                    dVatRate = rs.Fields.Item(0).Value
                    If dVatRate <> 0 Then
                        dVatRate = dVatRate / 100
                        dVatRate = Math.Round(dVatRate, 2)
                    End If
                End If
            End If

            'sCISCustId = oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value.ToString.Trim

            sLoc = "2"

            For i = 0 To oBP.Addresses.Count - 1
                oBP.Addresses.SetCurrentLine(i)
                If oBP.Addresses.AddressType = SAPbobsCOM.BoAddressType.bo_ShipTo Then

                    sName = oBP.Addresses.AddressName
                    If sName.Trim = "" Then
                        GoTo Next_For
                    End If

                    sLoc = "2." & i.ToString & " Name: " & s

                    sName = oBP.Addresses.AddressName
                    s2 = sName.Substring(0, 1)
                    If s2 = schar Then
                        sName = sName.Substring(1)
                    End If

                    sShipToID = CISShipToQuery(oCIS_API, sCISCustId, sName, bIsDealer)

                    sLoc = "2." & i.ToString & " Name: " & sName & " " & sShipToID

                    If sShipToID.Trim <> "" Then

                        sLoc = "2." & i.ToString & " Name: " & sName & " " & sShipToID & " Update"

                        'Update Existing
                        oGetShipToResponse = oCIS_API.GetShipTo(sShipToID, Nothing)
                        oShipTo = oGetShipToResponse.ShipTo
                        CISShipToFields(oShipTo, oBP, sCISCustId, sCurrencyLocale, dVatRate)
                        oUpdateShipToResponse = oCIS_API.UpdateShipTo(oShipTo, Nothing)
                        If oUpdateShipToResponse.success = True Then
                            'OK - Do Nothing
                        Else
                            Dim ex As New Exception("Failed to update ShipTo for Customer" & oBP.CardCode & " " & oUpdateShipToResponse.message & " ShipToName: " & sName)
                            Throw ex
                        End If

                    Else
                        sLoc = "2." & i.ToString & " Name: " & sName & " " & sShipToID & " Add"
                        'AddNew
                        oShipTo = New CIS_API.clsShipTo
                        CISShipToFields(oShipTo, oBP, sCISCustId, sCurrencyLocale, dVatRate)
                        oShipTo.IsDealer = bIsDealer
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
                            s = oCreateShipToResponse.message
                            Dim ex As New Exception("Failed to add ShipTo for Customer" & oBP.CardCode & " " & oCreateShipToResponse.message & " ShipToName: " & sName)
                            Throw ex
                        End If

                    End If

                End If
Next_For:

            Next

            sLoc = "3.0"

            If bSyncOne = True Then
                'only for single update from form
                'could cause bulk sync to run slow           
                'Causes a lock up in CIS
                'CheckCustomerShiptos(oCIS_API, oBP.Addresses, sCISCustId, bIsDealer)
            End If


        Catch ex As Exception
            Dim ex1 As New Exception("Error in HandleShipto. " & sLoc & " " & ex.Message & " Stacktrace: " & ex.StackTrace)
            Throw ex1
        End Try

    End Sub
    Private Function CISContactQueryByName(oCIS_API As CIS_API.CIS_API5, sCISCustId As String, sName As String) As String
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CIS_API.clsLocationFilter
        Dim sContactID As String, i As Integer
        Dim oqryResponse As CIS_API.clsContactQueryResponse, oContact As CIS_API.clsContact

        FilterList(0) = New CIS_API.clsLocationFilter

        FilterList(0).Field = CIS_API.LocationField.ENTITYID
        FilterList(0).PredValue = sCISCustId
        FilterList(0).Relation = CIS_API.QueryRelation.EQ

        sContactID = ""
        qryInput.FilterList = FilterList
        oqryResponse = oCIS_API.QueryContacts(qryInput, Nothing)
        If oqryResponse.success = True Then
            If oqryResponse.NumberFound > 0 Then

                For i = 0 To oqryResponse.Contacts.Count - 1
                    oContact = oqryResponse.Contacts(i)
                    If oContact.ContactNameRaw.Trim = sName.Trim Then
                        sContactID = oContact.ContactId.ToString
                        Exit For
                    End If

                Next

            End If
        End If

        Return sContactID
    End Function
    Private Function CISContactQuery(oCIS_API As CIS_API.CIS_API5, sCISCustId As String, sInternalCode As String) As String
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(1) As CIS_API.clsLocationFilter
        Dim sContactID As String
        Dim oqryResponse As CIS_API.clsContactQueryResponse, oContact As CIS_API.clsContact

        If 1 = 2 Then
            ReDim FilterList(0)
        End If


        FilterList(0) = New CIS_API.clsLocationFilter

        FilterList(0).Field = CIS_API.LocationField.ENTITYID
        FilterList(0).PredValue = sCISCustId
        FilterList(0).Relation = CIS_API.QueryRelation.EQ

        FilterList(1) = New CIS_API.clsLocationFilter
        FilterList(1).Field = CIS_API.LocationField.EXTREFERENCE1
        FilterList(1).PredValue = sInternalCode
        FilterList(1).Relation = CIS_API.QueryRelation.EQ

        qryInput.FilterList = FilterList
        oqryResponse = oCIS_API.QueryContacts(qryInput, Nothing)
        If oqryResponse.success = True Then
            If oqryResponse.NumberFound > 0 Then
                oContact = oqryResponse.Contacts(0)
                If 1 = 2 Then
                    oContact = oqryResponse.Contacts(1)
                End If
                sContactID = oContact.ContactId
            Else
                sContactID = ""
            End If
        Else
            sContactID = ""
        End If

        Return sContactID
    End Function
    Private Function CISShipToQueryByID(oCIS_API As CIS_API.CIS_API5, sCISId As String) As CIS_API.clsShipTo
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(2) As CIS_API.clsLocationFilter
        Dim s As String
        Dim oqryResponse As CIS_API.clsGetShipToResponse, oShipTo As CIS_API.clsShipTo


        oqryResponse = oCIS_API.GetShipTo(sCISId, Nothing)

        If oqryResponse.success = True Then

            oShipTo = oqryResponse.ShipTo

        End If

        Return oShipTo
    End Function
    'Public Sub SyncShiptos(sCardCode As String)
    '    Dim sCardCode2, sCISCustId As String, bFound As Boolean
    '    Dim oCustomer As CIS_API.clsCustomer, IDList() As Integer

    '    oCIS_API = Init_CIS_API_SL()

    '    bFound = CISCustomerQuery(oCIS_API, sCardCode, oCustomer, IDList)

    '    If bFound Then
    '        sCardCode2 = oCustomer.CustomerNumber
    '        sCISCustId = IDList(0).ToString
    '        CheckCustomerShiptos(oCIS_API, sCISCustId, sCardCode)

    '    End If

    'End Sub
    Public Sub CheckCustomerShiptos(oCIS_API As CIS_API.CIS_API5, oBPAddresses As SAPbobsCOM.BPAddresses, sCISCustId As String, bIsDealer As Boolean)
        'Set any ShipTos in CIS that are not in B1 to inactive

        Try


            Dim qryInput As New CIS_API.clsLocationQueryInput
            Dim FilterList(2) As CIS_API.clsLocationFilter
            Dim sShipName As String
            Dim oqryResponse As CIS_API.clsShipToQueryResponse, oShipTo As CIS_API.clsShipTo
            Dim sShipto As String, bFound As Boolean
            Dim oUpdateShipToResponse As CIS_API.clsUpdateShipToResponse
            Dim sCardCode As String
            Dim oCustomer As CIS_API.clsCustomer, IDList(), i As Integer


            FilterList(0) = New CIS_API.clsLocationFilter
            If sCISCustId <> "" Then
                FilterList(0).Field = CIS_API.LocationField.ENTITYID
                FilterList(0).PredValue = sCISCustId
                FilterList(0).Relation = CIS_API.QueryRelation.EQ
            End If

            FilterList(1) = New CIS_API.clsLocationFilter
            If sCISCustId <> "" Then
                FilterList(1).Field = CIS_API.LocationField.ISACTIVE
                FilterList(1).PredValue = True
                FilterList(1).Relation = CIS_API.QueryRelation.EQ
            End If

            FilterList(2) = New CIS_API.clsLocationFilter
            If sCISCustId <> "" Then
                FilterList(2).Field = CIS_API.LocationField.ISDEALER
                FilterList(2).PredValue = bIsDealer
                FilterList(2).Relation = CIS_API.QueryRelation.EQ
            End If

            qryInput.FilterList = FilterList
            oqryResponse = oCIS_API.QueryShipTos(qryInput, Nothing)
            If oqryResponse.success = True Then
                For Each oShipTo In oqryResponse.ShipTos
                    sShipName = oShipTo.ShipName
                    'If exists in B1 then no problem
                    bFound = False
                    For i = 0 To oBPAddresses.Count - 1
                        oBPAddresses.SetCurrentLine(i)
                        If sShipName = oBPAddresses.AddressName And oBPAddresses.AddressType = BoAddressType.bo_ShipTo Then
                            bFound = True
                        End If
                    Next

                    If bFound = False Then
                        'Update To Inactive
                        oShipTo.IsActive = False
                        oUpdateShipToResponse = oCIS_API.UpdateShipTo(oShipTo, Nothing)
                        If oUpdateShipToResponse.success = True Then
                            'OK - Do Nothing
                        Else
                            ''Just do nothing it just means that the shipto will continue to show in the drop down in CIS
                            ''Not worth interuppting the process
                            'Dim ex As New Exception("CheckCustomerShiptos: Failed to update ShipTo for Customer" & sCardCode & " " & oUpdateShipToResponse.message & " ShipToName: " & sShipName)
                            'Throw ex
                        End If
                    End If

                Next

            End If


        Catch ex As Exception

            Dim ex1 As New Exception("CheckCustomerShiptos: " & ex.Message & " " & ex.StackTrace)
            Throw ex1

        End Try


    End Sub

    Private Function CISShipToQuery(oCIS_API As CIS_API.CIS_API5, sCISCustId As String, sShipTo As String, bIsDealer As Boolean) As String
        Dim qryInput As New CIS_API.clsLocationQueryInput
        Dim FilterList(2) As CIS_API.clsLocationFilter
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

        FilterList(2) = New CIS_API.clsLocationFilter
        FilterList(2).Field = CIS_API.LocationField.ISDEALER
        FilterList(2).PredValue = bIsDealer
        FilterList(2).Relation = CIS_API.QueryRelation.EQ

        'FilterList(3) = New CIS_API.clsLocationFilter
        'FilterList(3).Field = CIS_API.LocationField.ISACTIVE
        'FilterList(3).PredValue = True
        'FilterList(3).Relation = CIS_API.QueryRelation.EQ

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

    Private Sub CISContactFields(oContact As CIS_API.clsContact, oBP As SAPbobsCOM.BusinessPartners, sCISCustID As String)
        Dim s As String

        oContact.EntityId = sCISCustID 'B1 Customer
        oContact.ExternalReference1 = oBP.ContactEmployees.InternalCode.ToString

        If oBP.ContactEmployees.Active = BoYesNoEnum.tYES Then
            oContact.IsActive = True
        Else
            oContact.IsActive = False
        End If

        oContact.ContactNameRaw = oBP.ContactEmployees.Name
        oContact.FormattedAddressRaw = oBP.ContactEmployees.Address

        Try
            oContact.ContactEmail = oBP.ContactEmployees.E_Mail
        Catch
        End Try

        Try
            oContact.ContactPhone = oBP.ContactEmployees.Phone1
        Catch
        End Try

        Try
            oContact.ContactFirstName = oBP.ContactEmployees.FirstName
        Catch ex As Exception
        End Try

        Try
            oContact.ContactLastName = oBP.ContactEmployees.LastName
        Catch ex As Exception
        End Try

    End Sub
    Private Sub CISShipToFields(oShipTo As CIS_API.clsShipTo, oBP As SAPbobsCOM.BusinessPartners, sCISCustId As String, sCurrencyLocale As String, dVatRate As Double)
        Dim sShipName, sZone As String, dTaxRate As Double

        sZone = ""

        oShipTo.EntityId = sCISCustId
        oShipTo.IsActive = True
        'oShipTo.IsDealer = False 
        If oBP.Addresses.AddressName = oBP.ShipToDefault Then
            oShipTo.IsDefault = True
        Else
            oShipTo.IsDefault = False
        End If
        oShipTo.ShipAddress1 = oBP.Addresses.Street
        oShipTo.ShipAddress2 = oBP.Addresses.Block
        'oShipTo.ShipAddress3 
        oShipTo.ShipCity = oBP.Addresses.City
        'oShipTo.ShipComment 
        oShipTo.ShipCompany = oBP.CardName
        oShipTo.ShipContact = oBP.ContactPerson
        oShipTo.ShipCountry = oBP.Addresses.Country
        'oShipTo.ShipEmail
        'oShipTo.ShipFax 
        sShipName = oBP.Addresses.AddressName.Replace(",", "")
        sShipName = oBP.Addresses.AddressName.Replace("'", "")
        sShipName = oBP.Addresses.AddressName.Replace("""", "")
        oShipTo.ShipName = sShipName.Trim
        'oShipTo.ShipPhone 
        oShipTo.ShipState = oBP.Addresses.State
        'oShipTo.ShipToId
        oShipTo.ShipZip = Left(oBP.Addresses.ZipCode, 10)

        Try
            sZone = oBP.Addresses.UserFields.Fields.Item("U_JC1_CIS_ZN").Value
        Catch ex As Exception

        End Try
        oShipTo.ExternalReference1 = sZone

        If bVAT Then
            oShipTo.TaxRate = dVatRate
        Else
            oShipTo.TaxRate = GetTaxRate(oBP.Addresses.TaxCode)
        End If


    End Sub
    Private Function GetTaxRate(sTaxCode As String) As Double
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, dTaxRate As Double

        rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)
        dTaxRate = 0

        sSQL = "Select  ""OSTC"".""Rate"" from ""OSTC"" where ""OSTC"".""Code"" = '" & sTaxCode.Trim & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            dTaxRate = rs.Fields.Item(0).Value
        End If

        Return dTaxRate

    End Function
    Private Sub CISDealerFields(ByRef oDealer As CIS_API.clsDealer, oBP As SAPbobsCOM.BusinessPartners, oCompany As SAPbobsCOM.Company)
        Dim s As String
        Dim Address As String, BillToBuildingFloorRoom As String, City As String, BillToState As String, MailZipCode As String, Country As String, FreeText As String,
                                     ContactPerson As String, DiscountPercent As Double, EmailAddress As String, Fax As String, Frozen As SAPbobsCOM.BoYesNoEnum, CardName As String,
                                     Phone1 As String, ReferenceDetails As String, SalesPersonCode As Integer, ShippingType As Integer, ExternalReference2, ExternalReference3 As String, sYN As String

        'If UCase(sCompanyCustomized) = "ONRITE" Then

        '    ExternalReference2 = oBP.UserFields.Fields.Item("U_CON_SHPNOTE").Value
        '    Try
        '        sYN = oBP.UserFields.Fields.Item("U_JC1_HidePrice").Value
        '    Catch ex As Exception
        '        sYN = "N"
        '    End Try

        '    If sYN = "Y" Then
        '        ExternalReference3 = "Y" 'Hide price in CIS
        '    Else
        '        ExternalReference3 = "N"
        '    End If
        'Else

        ExternalReference2 = ""
        ExternalReference3 = ""
        'End If

        CISDealerFieldsUpdate(oCompany, oDealer, oBP.Address, oBP.Block, oBP.City, oBP.BillToState, oBP.ZipCode, oBP.Country, oBP.FreeText, oBP.ContactPerson, oBP.DiscountPercent, oBP.EmailAddress, oBP.Fax, oBP.Frozen, oBP.CardName, oBP.Phone1, oBP.ReferenceDetails, oBP.SalesPersonCode, oBP.ShippingType, ExternalReference2, ExternalReference3)


    End Sub
    Private Sub CISDealerFieldsUpdate(oCompany As SAPbobsCOM.Company, ByRef oDealer As CIS_API.clsDealer, Address As String, Block As String, City As String, BillToState As String, MailZipCode As String, Country As String, FreeText As String,
                                    ContactPerson As String, DiscountPercent As Double, EmailAddress As String, Fax As String, Frozen As SAPbobsCOM.BoYesNoEnum, CardName As String, Phone1 As String, ReferenceDetails As String, SalesPersonCode As Integer, ShippingType As Integer, ExternalReference2 As String, ExternalReference3 As String)
        Dim s As String, iCISDealerID

        oDealer.Address1 = Address
        oDealer.Address2 = Block
        oDealer.City = City
        oDealer.State = BillToState
        oDealer.Zip = Left(MailZipCode, 10)
        oDealer.Country = Country


        'oDealer.Comment = FreeText

        oDealer.Contact = ContactPerson
        'oDealer.CSRId = OwnerIDNumber 
        'oDealer.CustomerId 'Not Editable
        'oDealer.CustomerNumber 'Not Editable
        'oDealer.DealerId '?
        'oDealer.DefaultLineItemAdjustment '?
        oDealer.DiscountPct = DiscountPercent
        oDealer.Email = EmailAddress
        'oDealer.ExternalReference2 = '??
        oDealer.Fax = Fax
        If Frozen = SAPbobsCOM.BoYesNoEnum.tYES Then
            oDealer.IsActive = False
        Else
            oDealer.IsActive = True
        End If
        oDealer.Name = CardName
        oDealer.Phone = Phone1
        oDealer.Reference = ReferenceDetails '?
        'oDealer.SalesRepId = SalesPersonCode
        'oDealer.ExternalReference1 = ClsB1CIS.GetShipName(oCompany, ShippingType)

        If UCase(sCompanyCustomized) = "ONRITE" Then

            'oDealer.ExternalReference2 = ExternalReference2
            'oDealer.ExternalReference3 = ExternalReference3


        End If

    End Sub
    Public Sub HandleBOMItems(oBOM As SAPbobsCOM.ProductTrees, oProducListConfig As CIS_API.clsProductListConfig, oContents As CIS_API.clsProductListQuestion(), bIntegration As Boolean, sIntegration As String, oCompany As SAPbobsCOM.Company, dQtyDivide As Decimal)
        Dim bOK As Boolean, iRet, iErr, i As Integer, sErr, spartnumber As String
        Dim bFirst, bFirstStage As Boolean, smsg As String
        Dim oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim sItemCode, sCategory, s, sCISPrice As String, dQuantity, dCISPrice As Double
        Dim oProductListItem As CIS_API.clsProductListItem, sItemType As String, n, iStage, iStageEntry As Integer
        bFirst = True
        bFirstStage = True
        iStage = 0
        'Dim oProducListConfigContents() As CIS_API.clsProductListQuestion
        'Dim oQuestion As New CIS_API.clsProductListQuestion
        'Dim oQuestions() As CIS_API.clsProductListQuestion

        Dim oProducListConfigContents() As CIS_API.clsProductListQuestion
        Dim oQuestion As New CIS_API.clsProductListQuestion
        Dim oQuestions() As CIS_API.clsProductListQuestion
        Dim sTrace As String
        Dim mmInches, mmFeet, mmPieces As Double, iNotInBOM As Integer
        Dim bCISNotInBOM As Boolean, dQty As Double, dPrice As Double, jsNotInBOM As JsonArray

        Try

            If oContents Is Nothing Then
                'Question array from unexpanded product list
                oProducListConfigContents = oProducListConfig.Contents
                sTrace = "1"
            Else
                ''Question array from expanded product list - just one question in the array - already consolidated
                'ReDim oQuestions(0)
                'oQuestion.Type = CIS_API.ProductListItemType.QUESTION_TYPE
                'oQuestion.Contents = oContents
                'oQuestions(0) = oQuestion
                oProducListConfigContents = oContents
                sTrace = "2"
            End If

            If bBOMDebug Then SetStatusBarMessage(oApplication, "For Each oProductListItem " & sTrace)

            For Each oProductListItem In oProducListConfigContents 'oProducListConfig.Contents


                If bBOMDebug Then SetStatusBarMessage(oApplication, "oProductListItem.Type =  " & oProductListItem.Type.ToString)

                Select Case oProductListItem.Type

                    Case CIS_API.ProductListItemType.QUESTION_TYPE

                        oProducListQuestion = oProductListItem
                        For Each oProductListItem2 In oProducListQuestion.Contents 'the item list for this question

                            If oProductListItem2 Is Nothing Then
                                GoTo Next_Bom_Item
                            End If
                            Select Case oProductListItem2.Type

                                Case CIS_API.ProductListItemType.AGGREGATE_TYPE

                                    oProductListPartAggregate = oProductListItem2
                                    If bBOMDebug Then SetStatusBarMessage(oApplication, "Aggregate " & oProductListPartAggregate.ItemName)


                                    sItemCode = oProductListPartAggregate.ItemName
                                    If bVndMkBuy Then
                                        'omit the series item from the BOM
                                        If sItemCode.Trim = sFirstItemCode Then
                                            GoTo Next_Bom_Item
                                        End If
                                    End If

                                    'sItemCode = "TESTItem"
                                    dQuantity = oProductListPartAggregate.Quantity / dQtyDivide
                                    GetMetalMaxQty(oProductListPartAggregate, dQuantity, mmPieces, mmFeet, mmInches)


                                    sCategory = oProductListPartAggregate.Category

                                    Try

                                        If bBOMDebug Then SetStatusBarMessage(oApplication, "AggregateType " & oProductListPartAggregate.AggregateType.ToString)

                                        If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Stage Then
                                            iStageEntry = GetStageEntry(sItemCode, oCompany)

                                            n = oBOM.Stages.Count
                                            If bFirstStage Then
                                                bFirstStage = False
                                                iStage = 1
                                            Else
                                                oBOM.Stages.Add()
                                                iStage += 1
                                            End If
                                            oBOM.Stages.StageEntry = iStageEntry

                                        ElseIf oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Item Then

                                            If bBOMDebug Then SetStatusBarMessage(oApplication, "Item " & sItemCode.Trim)

                                            'Check JC1_NotInBOM flag and skip if true

                                            bCISNotInBOM = CheckIfNotInBOM(oProductListPartAggregate, False, jsNotInBOM, sItemCode, dQty, dPrice)
                                            If bCISNotInBOM Then
                                                GoTo Next_Bom_Item
                                            End If

                                            If dQuantity = 0 Then
                                                GoTo Next_Bom_Item
                                            End If





                                            If sItemCode.Trim <> "" Then

                                                If bBOMDebug Then SetStatusBarMessage(oApplication, "bFirst  " & bFirst.ToString)

                                                If bFirst = True Then
                                                    bFirst = False
                                                Else
                                                    oBOM.Items.Add()
                                                End If




                                                If bBOMDebug Then SetStatusBarMessage(oApplication, "sIntegration  " & sIntegration.Trim)
                                                oBOM.Items.ItemCode = sItemCode.Trim
                                                oBOM.Items.Quantity = dQuantity
                                                If IsNumeric(sBomDfltPrc) Then
                                                    oBOM.Items.PriceList = sBomDfltPrc.ToString
                                                End If
                                                For Each fieldData In oProductListPartAggregate.ExtraFieldData
                                                    Select Case fieldData.Name
                                                        Case "JC1_Comments"
                                                            oBOM.Items.UserFields.Fields.Item("U_JC1_Comments").Value = fieldData.Value.ToString
                                                        Case "Price"
                                                            sCISPrice = "0"
                                                            If IsNumeric(fieldData.Value) Then
                                                                dCISPrice = CDbl(fieldData.Value)
                                                                If dCISPrice > 0 Then
                                                                    sCISPrice = dCISPrice.ToString
                                                                End If
                                                            End If

                                                            oBOM.Items.UserFields.Fields.Item("U_JC1_CISPrice").Value = sCISPrice
                                                    End Select
                                                Next

                                                If bIntegration = True Then
                                                    If sIntegration = "ProductionOne" Then
                                                        oBOM.Items.UserFields.Fields.Item("U_NBS_MatlQty").Value = dQuantity
                                                        oBOM.Items.UserFields.Fields.Item("U_NBS_WrkInstr").Value = ""
                                                        oBOM.Items.UserFields.Fields.Item("U_NBS_OpSeq").Value = ""
                                                        oBOM.Items.UserFields.Fields.Item("U_NBS_OpType").Value = ""
                                                        oBOM.Items.UserFields.Fields.Item("U_NBS_OpSeq").Value = "0"
                                                        oBOM.Items.UserFields.Fields.Item("U_NBS_Icon").Value = "MATERIAL.png"
                                                        oBOM.Items.UserFields.Fields.Item("U_NBS_MedFile").Value = ""
                                                        oBOM.Items.UserFields.Fields.Item("U_NBS_ReqSuffix").Value = "0"
                                                        oBOM.Items.UserFields.Fields.Item("U_NBS_LineNum").Value = "0"
                                                        '
                                                        'U_NBS_ScrapQty
                                                        'U_NBS_RunTime
                                                        'U_NBS_WaitTime
                                                        '
                                                        'U_NBS_ScrapPct
                                                        'U_NBS_DL_Cost
                                                        'U_NBS_OH_Cost
                                                        '
                                                        '
                                                        'U_NBS_Setup
                                                        '
                                                        '
                                                        'U_NBS_BaseValue
                                                        '
                                                    Else
                                                        If sCategory.Trim = "B1_Resources" Then 'This is for backwards compatibility - some customers may still be using this.
                                                            oBOM.Items.ItemType = ProductionItemType.pit_Resource
                                                        Else
                                                            oBOM.Items.ItemType = ProductionItemType.pit_Item
                                                        End If
                                                    End If
                                                End If

                                                If UCase(sCompanyCustomized) = "METALMAX" Then
                                                    'Populate Bom Line inches, feet, pieces
                                                    oBOM.Items.UserFields.Fields.Item("U_Pieces").Value = mmPieces
                                                    oBOM.Items.UserFields.Fields.Item("U_Feet").Value = mmFeet
                                                    oBOM.Items.UserFields.Fields.Item("U_Inches").Value = mmInches

                                                End If
                                                If bBOMDebug Then SetStatusBarMessage(oApplication, "iStage  " & iStage.ToString)
                                                If iStage <> 0 Then
                                                    oBOM.Items.StageID = iStage
                                                End If


                                                If IsNumeric(sBomDfltPrc) Then
                                                    oBOM.Items.PriceList = CInt(sBomDfltPrc)
                                                End If

                                            End If

                                        ElseIf oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Resource Then

                                            If sCompanyCustomized = "ANDERSON" Then
                                                GoTo Next_Bom_Item
                                                'resources skipped for ANDERSON
                                            End If

                                            If sItemCode.Trim <> "" Then
                                                If dQuantity = 0 Then
                                                    GoTo Next_Bom_Item
                                                End If
                                                If bFirst = True Then
                                                    bFirst = False
                                                Else
                                                    oBOM.Items.Add()
                                                End If
                                                oBOM.Items.ItemCode = sItemCode.Trim
                                                oBOM.Items.Quantity = dQuantity
                                                oBOM.Items.ItemType = ProductionItemType.pit_Resource
                                                If iStage <> 0 Then
                                                    oBOM.Items.StageID = iStage
                                                End If
                                            End If
                                        Else
                                            GoTo Next_Bom_Item
                                        End If


                                    Catch ex As Exception
                                        s = ex.Message
                                        Throw ex
                                    End Try

                            End Select
Next_Bom_Item:

                        Next

                End Select

            Next 'items product list

            If bBOMDebug Then SetStatusBarMessage(oApplication, "HandleBomItems end ")

        Catch ex As Exception
            s = "HandleBomItems " & ex.Message & " " & ex.StackTrace
            SetStatusBarMessage(oApplication, s)

            Throw ex
        End Try

    End Sub
    Private Function CheckForInvalidPartNumber(oBOM As SAPbobsCOM.ProductTrees, oCompany As SAPbobsCOM.Company) As String

        Dim i As Integer, spartnumber As String, bOK As Boolean, sPartList As String, sThisItemGroup, sThisItemUOM As String

        For i = 0 To oBOM.Items.Count - 1
            oBOM.Items.SetCurrentLine(i)
            spartnumber = oBOM.Items.ItemCode
            bOK = ValidateItemCode(spartnumber, oCompany, sThisItemGroup, sThisItemUOM)
            If bOK = False Then
                sPartList &= spartnumber & ";"

            End If

        Next

        Return "Missing Part Numbers for BOM: " & sPartList



    End Function
    Private Function ValidateItemCode(ByVal sItemCode As String, oCompany As SAPbobsCOM.Company, ByRef sThisItemGroup As String, ByRef sThisItemUOM As String) As Boolean
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String, iCount As Integer
        Dim sCommand As String, jsObj, jsItem As JsonObject, jsArr As JsonArray, sBomItemGrp, sUOM As String

        Try

            sThisItemGroup = ""
            sBomItemGrp = ""
            sThisItemUOM = ""

            If bServiceLayer = False Then

                oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

                ssql = "select ""ItemCode"", ""ItmsGrpCod"", ""U_JC1_BOMItmGrp"", ""InvntryUom"" from oitm where ""ItemCode"" =  '" & sItemCode & "'"
                oRecset.DoQuery(ssql)
                iCount = oRecset.RecordCount

                If iCount > 0 Then
                    sThisItemGroup = oRecset.Fields.Item(1).Value
                    sBomItemGrp = oRecset.Fields.Item(2).Value
                    sUOM = oRecset.Fields.Item(3).Value
                Else
                    Return False
                End If

            Else
                sCommand = "Items('" & sItemCode & "')?$select=ItemCode,ItemsGroupCode, U_JC1_BOMItmGrp, InventoryUOM "
                jsItem = Get_PostJson("GET", sCommand)
                'jsArr = jsObj("value")
                'If jsArr.Count = 0 Then
                '    sItemCode = ""
                '    sThisItemGroup = ""
                '    Return False
                'Else
                '    jsItem = jsArr(0)
                sItemCode = jsItem("ItemCode")
                sThisItemGroup = jsItem("ItemsGroupCode").ToString
                sUOM = jsItem("InventoryUOM")
                sThisItemUOM = sUOM
                sBomItemGrp = jsItem("U_JC1_BOMItmGrp")
                If IsNothing(sBomItemGrp) Then
                    sBomItemGrp = ""
                End If

                'End If

            End If

            If sItemGroup = FIRSTITEMGROUP Then
                If IsNumeric(sBomItemGrp) Then
                    If CInt(sBomItemGrp) <> 0 Then
                        sThisItemGroup = sBomItemGrp

                    End If
                End If
            End If

            Return True

        Catch ex As Exception

            Dim ex1 As New Exception("ValidateItemCode " & sItemCode)
            Throw ex

        Finally

            'If Not bServiceLayer Then
            '    System.Runtime.InteropServices.Marshal.ReleaseComObject(oRecset)
            '    GC.Collect()
            'End If

        End Try

    End Function
    Public Function AddNewOrder_1(ByVal oOrderJS As Jayrock.Json.JsonObject, bUpdate As Boolean, bB1Quote As Boolean, ByRef sDocEntry As String, jsBP As JsonObject, oQuoteHeader As CIS_API.clsQuote) As String
        Dim oJsonOrder, oOneDocLine As Jayrock.Json.JsonObject, sBody, sDocNum As String, i, j, iLineCount As Integer, iLineQty, iNewLineQty As Integer
        Dim oThisOrder, oThisOrderBase, oThisDocLine As Jayrock.Json.JsonObject, oThisArray, oDocumentLines, oDocumentAdditionalExpenses As JsonArray
        Dim oMember As Jayrock.Json.JsonMember, sKey As String, sCreateDraft As String = ""
        Dim aList As New ArrayList, oArray, oNewDocumentLines As Jayrock.Json.JsonArray, b1Draft As Boolean = False
        Dim sNextSerialNbr As String, iNextSerialNbr As Integer, sIncrementedNbr As String, iIncrementedNbr As Integer, iBulkB1QTY As Integer
        Dim sDocType As String, dDocTotal, dLineGross, dNewLineGross As Double, sSingleItem As String
        Dim sGroupOrder As String, bPartsOK, bEngineeringDocOK, bEngineeringCustom, bFabrication, bSewing As Boolean
        Dim aJsonArray, ProdWkOrders As JsonArray, oJsonObj As JsonObject, sRequest, sData, sWhs
        Dim oJsonBody, oneSmartPart As JsonObject


        Try
            b1Draft = False
            sSingleItem = "N"
            ProdWkOrders = New JsonArray
            'Serialize the object to a string
            If bB1Quote Then
                'quotes are never draft
                b1Draft = False
            Else
                sCreateDraft = jsBP("U_JC1_CreateDraft")
                If IsNothing(sCreateDraft) Then
                    sCreateDraft = "N"
                    b1Draft = False
                ElseIf sCreateDraft = "Y" Then
                    'This customer always gets a draft
                    b1Draft = True
                End If

                If b1Draft = False Then
                    'check the customer's credit
                    If CheckB1CreditOK(oOrderJS, oQuoteHeader) Then
                        b1Draft = False
                    Else
                        b1Draft = True
                    End If
                End If
            End If

            If sCompanyCustomized = "RAZ" Then

                oThisOrderBase = New JsonObject(oOrderJS)
                oThisOrderBase("U_OT_Eng") = "N"
                oThisOrderBase("U_OT_Seat") = "N"
                oThisOrderBase("U_OT_Fab") = "N"
                oThisOrderBase("U_OT_Sew") = "N"
                oThisOrderBase("U_OT_Sub") = "N"
                oThisOrderBase("U_OT_Workable") = "N"
                oThisOrderBase("U_OT_Unsch") = "Y"
                oThisOrderBase("U_OT_PrtShort") = "N"
                oThisOrderBase("U_JC1SMTPT") = sHeaderSmartPart
                If bRAZChair Then
                    oThisOrderBase("U_OrderType") = "C"
                Else
                    oThisOrderBase("U_OrderType") = "P"
                End If

                If bRAZChair = True Then
                    oThisOrderBase("U_OrderType") = "C"
                Else
                    oThisOrderBase("U_OrderType") = "P"
                End If

                Try
                    iBulkB1QTY = CInt(sBulkB1QTY)
                    If iBulkB1QTY = 0 Then
                        iBulkB1QTY = 1
                    End If
                Catch ex As Exception
                    iBulkB1QTY = 1
                End Try
                iNextSerialNbr = IncrementSerNbr(iBulkB1QTY)

                If b1Draft Then
                    'Not Approved
                    'oThisOrderBase("Confirmed") = "N"
                    oThisOrderBase("U_OT_Acc") = "Y"
                Else
                    'Approved
                    'oThisOrderBase("Confirmed") = "Y"
                    'CheckPartsShortage
                    oThisOrderBase("U_OT_Acc") = "N"
                    bPartsOK = CheckPartsShortage(oOrderJS)
                    If bPartsOK Then
                        oThisOrderBase("U_OT_PrtShort") = "N"
                    Else
                        oThisOrderBase("U_OT_PrtShort") = "Y"
                    End If
                End If

                bEngineeringCustom = CheckIfZCUSTOM(oThisOrderBase)
                If bEngineeringCustom Then
                    'Engineering is always required for Custom Seating
                    oThisOrderBase("U_OT_Eng") = "Y"
                    oThisOrderBase("U_OT_Workable") = "N"
                    oThisOrderBase("U_OT_Unsch") = "Y"
                End If

                'Set Order Tracer Flags
                SetOrderTrackerFlags(oThisOrderBase, iBulkB1QTY, bEngineeringCustom)

                If Not bPartsOK Then
                    oThisOrderBase("U_OT_Unsch") = "N"
                End If

                oNewDocumentLines = oThisOrderBase("DocumentLines")
                oDocumentAdditionalExpenses = oThisOrderBase("DocumentAdditionalExpenses")

                For iLineCount = 0 To oNewDocumentLines.Count - 1

                    oOneDocLine = oNewDocumentLines(iLineCount)
                    If Not IsNothing(oOneDocLine("U_JC1_SINGLEITEM")) Then
                        sSingleItem = oOneDocLine("U_JC1_SINGLEITEM")
                    End If
                    'If sSingleItem <> "Y" Then
                    iLineQty = oOneDocLine("Quantity")
                    iNewLineQty = iLineQty / iBulkB1QTY
                    If iNewLineQty = 0 Then
                        iNewLineQty = 1
                    End If
                    oOneDocLine("Quantity") = iNewLineQty
                    'If zItemCode = oOneDocLine("ItemCode") Then
                    '    oOneDocLine("U_JC1SMTPT") = sHeaderSmartPart
                    'End If
                    'End If

                Next

                'The quantities are multiplied and must be divided.
                If iBulkB1QTY > 1 Then

                    For iLineCount = 0 To oDocumentAdditionalExpenses.Count - 1
                        oOneDocLine = oDocumentAdditionalExpenses(iLineCount)
                        dLineGross = oOneDocLine("LineGross")
                        If dLineGross > 0 Then
                            dNewLineGross = dLineGross / iBulkB1QTY
                            oOneDocLine("LineGross") = dNewLineGross
                        End If

                    Next

                End If

                ReDim sBulkDocentry(iBulkB1QTY - 1)
                ReDim sBulkDocNum(iBulkB1QTY - 1)
                Dim i2 As Integer, sBatchID As String, sBatch, sContentType, strBatchRequest, strBodySeg As String
                Dim sb As StringBuilder, oJsonReturn As JsonObject

                sBatchID = "batch_36522ad7-fc75-4b56-8c71-56071383e77c"
                sBatch = "--" & sBatchID
                sb = New StringBuilder(sBatch)
                sb.AppendLine(sBatch)
                sb.AppendLine("Content-Type: multipart/mixed; boundary=changesetresponse_x2NWhfNA-ltac-ya2C-t0wB-PIuv3zxopaaw")

                sBatch = sBatch & "--"
                sb.AppendLine()

                For i = 1 To iBulkB1QTY
                    'Makes one order for each serialized item based on the quantity on the quote
                    sb.AppendLine("--changeset_77162fcd-b8da-41ac-a9f8-9357efbbd")
                    sb.AppendLine("Content-Type: application/http")
                    sb.AppendLine("Content-Transfer-Encoding:binary")
                    sb.AppendLine("Content-ID: " & i.ToString)
                    sb.AppendLine()
                    sb.AppendLine("POST Orders")
                    sb.AppendLine()
                    sb.AppendLine()

                    sGroupOrder = i.ToString & " of " & iBulkB1QTY.ToString
                    oThisOrder = New JsonObject(oThisOrderBase)
                    oThisOrder("U_JC1_SerNbr") = sModelTag & iNextSerialNbr.ToString
                    oThisOrder("U_JC1_GroupOrder") = sGroupOrder
                    strBodySeg = oThisOrder.ToString
                    sb.AppendLine(strBodySeg)
                    sb.AppendLine()


                    i2 = i - 1
                    iNextSerialNbr += 1
                Next

                sb.AppendLine("--changeset_77162fcd-b8da-41ac-a9f8-9357efbbd--")
                sb.AppendLine(sBatch)
                sb.AppendLine()

                strBatchRequest = sb.ToString
                sContentType = "multipart/mixed; boundary=" & sBatchID
                oJsonReturn = Get_PostJson("POST", "$batch", strBatchRequest, sContentType)
                sData = oJsonReturn("data")
                If InStr(sData, "Bad Request") Then
                    Dim ex1 As New Exception(sData)
                    Throw ex1
                End If


                oJsonObj = HandleRAZProductionOrders(oQuoteHeader.QuoteId, sHeaderSmartPart, iBulkB1QTY)



                'Set Flags Here?
                'oThisOrderBase("U_OT_Eng") = "N"
                'oThisOrderBase("U_OT_Seat") = "N"
                'oThisOrderBase("U_OT_Fab") = "N"
                'oThisOrderBase("U_OT_Sew") = "N"
                'oThisOrderBase("U_OT_Sub") = "N"
                'oThisOrderBase("U_OT_Workable") = "Y"
                'oThisOrderBase("U_OT_Unsch") = "N"
                'oThisOrderBase("U_OT_PrtShort") = "N"

                aJsonArray = oJsonObj("value")

                For i2 = 0 To sBulkDocentry.Count - 1
                    oJsonOrder = aJsonArray(i2)
                    sBulkDocentry(i2.ToString) = oJsonOrder("DocEntry").ToString
                    sBulkDocNum(i2.ToString) = oJsonOrder("DocNum").ToString
                Next

                oJsonOrder = aJsonArray(0)
                oOrderJS = oJsonOrder

            Else 'Not RAZ 
                'oThisOrderBase = New JsonObject(oOrderJS)

                sBody = oOrderJS.ToString
                'sBody = JsonConvert.SerializeoThisect(oOrderJS, Formatting.Indented)

                If b1Draft Then
                    If bUpdate Then
                        'Probably won't happen or might not work right - updating a draft from CIS
                        oJsonOrder = Get_PostJson("ThenPUT", "Drafts(" & sDocEntry.Trim & ")", sBody)
                    Else
                        oOrderJS("DocType") = "dDocument_Items"
                        oOrderJS("DocObjectCode") = "oOrders"
                        oJsonOrder = Get_PostJson("POST", "Drafts", sBody)
                    End If

                ElseIf bB1Quote Then
                    If bUpdate Then
                        oJsonOrder = Get_PostJson("PUT", "Quotations(" & sDocEntry.Trim & ")", sBody)
                    Else
                        oJsonOrder = Get_PostJson("POST", "Quotations", sBody)
                    End If

                Else
                    If bUpdate Then
                        oJsonOrder = Get_PostJson("PUT", "Orders(" & sDocEntry.Trim & ")", sBody)
                    Else
                        If bUnapproved Then
                            oOrderJS("Confirmed") = "tNO"
                        End If
                        oJsonOrder = Get_PostJson("POST", "Orders", oOrderJS.ToString)
                    End If

                End If

            End If

            If bOrdrDraft Then
                sDocNum = UNAPPROVED
                sDocEntry = 0
            Else 'Or bUnapproved
                If bUpdate Then
                    sDocNum = oOrderJS("DocNum").ToString
                    sDocEntry = oOrderJS("DocEntry").ToString
                Else
                    sDocNum = oJsonOrder("DocNum").ToString
                    sDocEntry = oJsonOrder("DocEntry").ToString
                End If

            End If

            Return sDocNum


        Catch ex As Exception
            Dim ex1 As New Exception(" AddNewOrder_1 " & ex.Message & " " & sBody)
            Throw ex1

        End Try

    End Function
    'Private Sub TranslateItemDescriptions(ByRef oThisOrderBase As JsonObject, jsBP As JsonObject, ByRef sOrStatmentAccesories As String)
    '    Dim TranslationsArray, DocumentLines As JsonArray, sORstatement, sRequest, sMsg, sQueryOption, ThisItem, ThisTranslation As String
    '    Dim oJsonReturn, oOneItemTranslation, oBody, obj1, obj2, DocumentLine As JsonObject, iLanguageCode As Integer
    '    'Need to update 

    '    Try
    '        iLanguageCode = CInt(jsBP("LanguageCode").ToString)

    '        sORstatement = GetOrStatmentLanguage(oThisOrderBase, "MultiLanguageTranslations/PrimaryKeyofobject", sOrStatmentAccesories)
    '        oBody = New JsonObject
    '        oBody("QueryPath") = "$crossjoin(MultiLanguageTranslations,MultiLanguageTranslations/TranslationsInUserLanguages)"
    '        sQueryOption = "$expand=MultiLanguageTranslations($select=TableName,FieldAlias,PrimaryKeyofobject)"
    '        sQueryOption &= ",MultiLanguageTranslations/TranslationsInUserLanguages($select=LanguageCodeOfUserLanguage,Translationscontent)"
    '        sQueryOption &= "&$filter=MultiLanguageTranslations/Numerator eq MultiLanguageTranslations/TranslationsInUserLanguages/KeyFromHeaderTable "
    '        sQueryOption &= " and MultiLanguageTranslations/TableName eq 'OITM' and MultiLanguageTranslations/FieldAlias eq 'ItemName' and MultiLanguageTranslations/TranslationsInUserLanguages/LanguageCodeOfUserLanguage eq " & iLanguageCode.ToString
    '        sQueryOption &= " and (" & sORstatement & ")"

    '        sRequest = "QueryService_PostQuery"
    '        oJsonReturn = Get_PostJson("POST", sRequest)
    '        TranslationsArray = oJsonReturn("value")
    '        DocumentLines = oThisOrderBase("DocumentLines")
    '        For Each oOneItemTranslation In TranslationsArray
    '            obj1 = oOneItemTranslation("MultiLanguageTranslations")
    '            ThisItem = obj1("PrimaryKeyofobject")
    '            obj2 = oOneItemTranslation("MultiLanguageTranslations/TranslationsInUserLanguages")
    '            ThisTranslation = oOneItemTranslation("Translationscontent")
    '            For Each DocumentLine In DocumentLines
    '                If DocumentLine("ItemCode") = ThisItem Then
    '                    DocumentLine("ItemDescription") = ThisTranslation
    '                End If
    '            Next
    '        Next

    '    Catch ex As Exception
    '        sMsg = "UpdateItemDescriptions Error: " & ex.Message
    '        Dim ex1 As New Exception(sMsg)
    '        Throw ex1
    '    End Try

    'End Sub
    Private Function HandleRAZProductionOrders(QuoteId As Integer, sHeaderSmartPart As String, iBulkB1QTY As Integer) As JsonObject
        Dim sRequest, sQueryOption, smartPart, prodType As String, oJsonBody, oJsonObj, oJsonReturn, oneOrder, oJsonCount, oOneWO, JsParams As JsonObject, PWOArray, aOrderArray, aWOArray, aSubAssembliesArray As JsonArray, onePWO As JsonObject
        Dim iDocEntry, iDocNum As Integer, bFound As Boolean, OnHand, IsCommited, Quantity, Available As Double, sProdType As String

        Try

            PWOArray = New JsonArray
            aWOArray = New JsonArray

            'Get all the B1 order numbers
            sRequest = "Orders?$filter= U_JC1_CIS_Id eq '" & QuoteId.ToString & "'&$select=DocEntry,DocNum &$orderby=DocEntry&$select=DocEntry,DocNum&$top=" & sBulkDocentry.Count.ToString
            'Save ids for use with attachments later 
            oJsonCount = Get_PostJson("Get", sRequest, Nothing, "", sBulkDocentry.Count)

            JsParams = New JsonObject

            JsParams("ParamList") = "docID=" & QuoteId.ToString.ToString '"ParamList": "docID=28"
            oJsonReturn = Get_PostJson("POST", "SQLQueries('JC1ProdWOs')/List", JsParams.ToString, "", 200, False)
            PWOArray = oJsonReturn("value")
            For Each oOneWO In PWOArray

                smartPart = ""
                sProdType = ""
                If Not IsNothing(oOneWO("U_JC1SMTPT")) Then
                    smartPart = oOneWO("U_JC1SMTPT")
                End If
                If Not IsNothing(oOneWO("U_ProdType")) Then
                    sProdType = oOneWO("U_ProdType")
                End If
                If smartPart <> "" Then
                    'always add smartpart PWO
                    'Regardless of whether engineering doc exists
                    aWOArray.Add(oOneWO)
                Else
                    If iBulkB1QTY > 1 Then
                        'create production work orders for bulk regardless of on hand
                        aWOArray.Add(oOneWO)
                    ElseIf Left(sProdType, 6) = "Custom" Then
                        'Always create work orders for Custom
                        aWOArray.Add(oOneWO)
                    Else
                        'Check on hand qty before creating production work order
                        Quantity = CDbl(oOneWO("Quantity").ToString)
                        OnHand = CDbl(oOneWO("OnHand").ToString)
                        IsCommited = CDbl(oOneWO("IsCommited").ToString)
                        Available = OnHand - IsCommited
                        Available = 3
                        If Available <= 0 Then
                            aWOArray.Add(oOneWO)
                        ElseIf Quantity > Available Then
                            aWOArray.Add(oOneWO)
                        End If
                    End If

                End If

            Next

            'Create and Post Batch of Production WOs for RAZ
            If aWOArray.Count > 0 Then
                oJsonReturn = CreateProdWOs(aWOArray)
            End If


            Return oJsonCount

        Catch ex As Exception
            Throw ex
        End Try

    End Function

    Private Function CreateProdWOs(PWOArray As JsonArray) As JsonObject
        Dim oOrder, ProdWkOrder As JsonObject, sDocNum, sDocEntry, sBatch, sBatchID As String, sb As StringBuilder
        Dim i As Integer, jsonBody As JsonObject, strBodySeg As String, ItemCodes As String


        sBatchID = "batch_36522ad7-fc75-4b56-8c71-56071383e77c"
        sBatch = "--" & sBatchID
        sb = New StringBuilder(sBatch)
        sb.AppendLine(sBatch)
        sb.AppendLine("Content-Type: multipart/mixed; boundary=changeset_77162fcd-b8da-41ac-a9f8-9357efbbd")
        sBatch &= "--"
        sb.AppendLine()

        i = 1

        For Each ProdWkOrder In PWOArray

            'Add the work orders
            sb.AppendLine("--changeset_77162fcd-b8da-41ac-a9f8-9357efbbd")
            sb.AppendLine("Content-Type: application/http")
            sb.AppendLine("Content-Transfer-Encoding:binary")
            sb.AppendLine("Content-ID: " & i.ToString)
            sb.AppendLine()
            sb.AppendLine("POST ProductionOrders")
            sb.AppendLine()
            sb.AppendLine()

            jsonBody = ProdWOJson(ProdWkOrder)
            ItemCodes &= jsonBody("ItemNo")
            ItemCodes &= ", "

            strBodySeg = jsonBody.ToString
            sb.AppendLine(strBodySeg)
            sb.AppendLine()

            i += 1
        Next

        'Next

        sb.AppendLine("--changeset_77162fcd-b8da-41ac-a9f8-9357efbbd--")
        sb.AppendLine(sBatch)
        sb.AppendLine()

        Dim strBatchRequest, sContentType, sData As String, oJsonReturn As JsonObject

        strBatchRequest = sb.ToString
        sContentType = "multipart/mixed; boundary=" & sBatchID
        oJsonReturn = Get_PostJson("POST", "$batch", strBatchRequest, sContentType)
        sData = oJsonReturn("data")
        If InStr(sData, "Bad Request") Or InStr(sData, "Err") Then
            Dim ex1 As New Exception("CreateProdWOs - ItemCodes: " & ItemCodes & " - " & sData)
            Throw ex1
        End If

        Return oJsonReturn

    End Function
    Private Function ProdWOJson(ProdWkOrder As JsonObject) As JsonObject
        Dim dBody As JsonObject, oJsonReturn, oText, oOrderLine, oProductionOrderLine As JsonObject, sMsg, sItemCode As String, oProductionOrderLines, oOrderLines, jsResultsArray As JsonArray
        Dim Order, Line, Item, JsParams As JsonObject, sText, sText1, arrayText(), linebreak, itemCode, JC1Answr As String
        linebreak = Chr(13)

        Try
            JC1Answr = ""
            If Not IsNothing(ProdWkOrder("U_JC1Answr")) Then
                JC1Answr = ProdWkOrder("U_JC1Answr")
            End If
            dBody = New JsonObject
            itemCode = ProdWkOrder("ItemCode")
            dBody("ItemNo") = itemCode
            dBody("PlannedQuantity") = ProdWkOrder("Quantity").ToString
            If Not IsNothing(ProdWkOrder("U_JC1SMTPT")) Then
                dBody("U_JC1_SmartPart") = ProdWkOrder("U_JC1SMTPT").ToString
            End If
            dBody("ProductionOrderType") = "bopotStandard"
            dBody("ProductionOrderStatus") = "boposPlanned"
            dBody("DueDate") = Now.ToString("yyyyMMdd")
            dBody("PostingDate") = Now.ToString("yyyyMMdd")
            dBody("ProductionOrderOrigin") = "bopooSalesOrder"
            dBody("ProductionOrderOriginNumber") = ProdWkOrder("DocNum").ToString
            dBody("ProductionOrderOriginEntry") = ProdWkOrder("DocEntry").ToString
            dBody("Warehouse") = sBomWhse
            'U_JC1Answr
            If JC1Answr <> "" Then
                oProductionOrderLines = New JsonArray
                dBody("U_JC1Answr") = JC1Answr
                'Break out answer and add as Text lines.
                sText = JC1Answr.ToString
                arrayText = sText.Split(linebreak)
                If arrayText.Count > 0 Then 'Create the BOM in detail
                    oProductionOrderLines = New JsonArray
                    For Each sText1 In arrayText
                        oProductionOrderLine = New JsonObject
                        oProductionOrderLine("ItemType") = "pit_Text"
                        oProductionOrderLine("LineText") = sText1
                        oProductionOrderLines.Add(oProductionOrderLine)
                    Next
                    'Get the BOM Detail Items
                    JsParams = New JsonObject
                    JsParams("ParamList") = "itemCode='" & itemCode & "'"
                    oJsonReturn = Get_PostJson("POST", "SQLQueries('JC1BOMDet')/List", JsParams.ToString, "", 200, False)
                    jsResultsArray = oJsonReturn("value")
                    For Each Item In jsResultsArray
                        oProductionOrderLine = New JsonObject
                        oProductionOrderLine("ItemType") = "pit_Item"
                        oProductionOrderLine("ItemNo") = Item("Code")
                        oProductionOrderLine("BaseQuantity") = Item("Quantity")
                        oProductionOrderLine("PlannedQuantity") = Item("Quantity")
                        oProductionOrderLines.Add(oProductionOrderLine)
                    Next
                End If
                dBody("ProductionOrderLines") = oProductionOrderLines
            End If
            '
            oOrderLine = New JsonObject
            oOrderLine("BaseNumber") = ProdWkOrder("DocNum").ToString
            oOrderLine("BaseAbsEntry") = ProdWkOrder("DocEntry").ToString
            oOrderLine("BaseLine") = ProdWkOrder("LineNum").ToString
            oOrderLines = New JsonArray
            oOrderLines.Add(oOrderLine)
            dBody("ProductionOrdersSalesOrderLines") = oOrderLines

            Return dBody

        Catch ex As Exception
            sMsg = "ProdWOJson: " & ex.Message
            Dim ex1 As New Exception(sMsg)
            Throw ex1
        End Try

    End Function
    Private Function SetOrderTrackerFlags(ByRef oThisOrderBase As JsonObject, iBulkB1Qty As Integer, bEngineeringCustom As Boolean) As JsonArray
        Dim DocumentLines As JsonArray, DocumentLine As JsonObject, i As Integer
        Dim sItemCode, sORstatement, sORstatement2, sRequest, sTreeType, sProdType, sMsg, sORStatementSubAssemblies, sQuoteProductId As String
        Dim oJsonReturn, oJsonWO, oJsBody, oJSSubAssembly, oJsItem, oneWO, oItem, oProducTree, oneSmartPart, oneProductTree, oneResult As JsonObject, iRecCount As Integer
        Dim oItemArray, oProducTreeArray, oJSAssemblyArray, jsResultsArray As JsonArray, j, k, iDraftDocEntry As Integer, bEngineeringDoc, bCustomSeating As Boolean
        Dim ThisSmartPart, TheseNotes As String, iNextLine, iNextSmartPart As Integer, oThisOrderLine, OneSmartPartItem, JsParams As JsonObject

        'The smart part code is still messed up
        'The for seats the smartpart must be populated and the notes
        'For stand alone items only the notes need to be populated


        Try

            iNextSmartPart = 0
            iNextLine = 0
            DocumentLines = oThisOrderBase("DocumentLines")

            'Post the order as a draft to do queries against
            oThisOrderBase("DocObjectCode") = "17"
            'oJsonReturn = Get_PostJson("POST", "Drafts", oThisOrderBase.ToString, 0, False, Nothing)
            oJsonReturn = Get_PostJson("POST", "Drafts", oThisOrderBase.ToString, "", 200)
            iDraftDocEntry = CInt(oJsonReturn("DocEntry").ToString)
            oThisOrderBase.Remove("DocObjectCode")

            'Get the custom item
            JsParams = New JsonObject
            JsParams("ParamList") = "docID=" & iDraftDocEntry.ToString '"ParamList": "docID=28"
            oJsonReturn = Get_PostJson("POST", "SQLQueries('JC1OrderTracker')/List", JsParams.ToString, "", 200, False)
            jsResultsArray = oJsonReturn("value")
            ThisSmartPart = ""
            For Each oneResult In jsResultsArray
                sItemCode = oneResult("ItemCode")
                sTreeType = oneResult("TreeType")
                sQuoteProductId = oneResult("U_JC1_CIS_Id")
                'Find the correct document line
                DocumentLine = Nothing
                For k = iNextLine To DocumentLines.Count - 1
                    DocumentLine = DocumentLines(k)
                    If sQuoteProductId = DocumentLine("U_JC1_CIS_Id") Then
                        DocumentLine = DocumentLines(k)
                    End If
                Next
                If IsNothing(DocumentLine) Then
                    GoTo nextItem
                    Dim ex1 As New Exception(" No Document Line Found for CIS quoteproductid: " & sQuoteProductId)
                    Throw ex1
                End If
                oneSmartPart = getSmartOnePart(sQuoteProductId)
                If IsNothing(sTreeType) Then
                    sTreeType = ""
                End If
                sProdType = oneResult("U_ProdType")
                If IsNothing(sProdType) Then
                    sProdType = ""
                End If
                If sProdType = "Custom Fab" Then
                    oThisOrderBase("U_OT_Fab") = "Y"
                ElseIf sProdType = "Custom Sewing" Then
                    oThisOrderBase("U_OT_Sew") = "Y"
                ElseIf sProdType = "Custom Sub" Then
                    oThisOrderBase("U_OT_Sub") = "Y"
                ElseIf sProdType = "Custom Accessory" Then
                    oThisOrderBase("U_OT_Sub") = "Y"
                ElseIf sProdType.StartsWith("Custom Seat") Then
                    oThisOrderBase("U_OT_Seat") = "Y"
                    If Not IsNothing(oneSmartPart) Then
                        ThisSmartPart = oneSmartPart("SmartPart")
                        DocumentLine("U_JC1SMTPT") = ThisSmartPart
                        bEngineeringDoc = CheckEngineeringDoc(ThisSmartPart)
                        If bEngineeringDoc Then
                            'if no engineering doc then wo
                        Else
                            oThisOrderBase("U_OT_Eng") = "Y"
                        End If
                    End If


nextItem:
                        iNextSmartPart += 1
                        iNextLine = k + 1

                    End If

                    'Handle this item   notes
                    If Not IsNothing(oneSmartPart) Then
                    TheseNotes = oneSmartPart("Notes")
                    DocumentLine("U_JC1Answr") = TheseNotes
                End If
            Next


            If oThisOrderBase("U_OT_Eng") = "Y" Then
                oThisOrderBase("U_OT_Seat") = "N"
                oThisOrderBase("U_OT_Fab") = "N"
                oThisOrderBase("U_OT_Sew") = "N"
                oThisOrderBase("U_OT_Sub") = "N"
                oThisOrderBase("U_OT_Unsch") = "N"
            ElseIf oThisOrderBase("U_OT_Seat") = "Y" Then
                oThisOrderBase("U_OT_Unsch") = "N"
            ElseIf oThisOrderBase("U_OT_Fab") = "Y" Then
                oThisOrderBase("U_OT_Unsch") = "N"
            ElseIf oThisOrderBase("U_OT_Sew") = "Y" Then
                oThisOrderBase("U_OT_Unsch") = "N"
            ElseIf oThisOrderBase("U_OT_Sub") = "Y" Then
                oThisOrderBase("U_OT_Unsch") = "N"
            End If


            'link the smart parts to the correct sale line
            'This populates the smartpart field of the docment line
            'For each config - get the smart part in allSmartParts
            'DocumentLines = oThisOrderBase("DocumentLines")
            '            iNextLine = 0
            '            For Each OneSmartPartItem In allSmartParts

            '                'Find the first custom seating item after  - e.g. ZCSeatP  if it exists and update it
            '                For k = iNextLine To DocumentLines.Count - 1
            '                    DocumentLine = DocumentLines(k)
            '                    bCustomSeating = CheckIfCustomSeating(jsCustomSeatingArray, DocumentLine, OneSmartPartItem, oThisOrderBase, WOList, iNextLine)
            '                    If bCustomSeating Then
            '                        GoTo Next_SmartPart
            '                    End If

            '                Next
            'Next_SmartPart:
            '            Next


            'SELECT T0.[DocNum], T1.[ItemCode], T1.[LineNum], U_ProdType, T1.[U_JC1SMTPT] FROM ODRF T0  INNER JOIN DRF1 T1 ON T0.[DocEntry] = T1.[DocEntry] INNER JOIN OITM T2 ON T1.[ItemCode] = T2.[ItemCode] WHERE T0.[DocEntry] = 28 and T2.[U_ProdType] like 'Custom%' ORDER BY T1.[DocEntry], T1.[LineNum]

            'Check the product type of the items to set order tracker flags


            '            'sORstatement = GetOrStatment(oThisOrderBase, "ItemCode", sORStatementSubAssemblies)
            '            If sORstatement <> "" Then
            '                sRequest = "Items/?$select=ItemCode,U_ProdType&$filter=(U_ProdType eq 'Custom Sewing'  or U_ProdType eq 'Custom Fab' or U_ProdType eq 'Custom Sub') and (" & sORstatement & ")"
            '                oJsonReturn = Get_PostJson("GET", sRequest)
            '                WOList = oJsonReturn("value")
            '                'set the Order Tracker flags
            '                For Each oJsonWO In WOList
            '                    Select Case oJsonWO("U_ProdType")
            '                    'Case "Custom Seat" (handled below)

            '                        Case "Custom Fab"
            '                            oThisOrderBase("U_OT_Fab") = "Y"
            '                            oThisOrderBase("U_OT_Unsch") = "Y"
            '                        Case "Custom Sewing"
            '                            oThisOrderBase("U_OT_Sew") = "Y"
            '                            oThisOrderBase("U_OT_Unsch") = "Y"
            '                        Case "Custom Sub"
            '                            oThisOrderBase("U_OT_Sub") = "Y"
            '                            oThisOrderBase("U_OT_Unsch") = "Y"
            '                    End Select

            '                Next

            '                'Are there any custom seating items
            '                sORstatement2 = sORstatement.Replace("ItemCode", "Items/ItemCode")
            '                sRequest = "QueryService_PostQuery"
            '                oJsBody = New JsonObject
            '                oJsBody("QueryPath") = "$crossjoin(Items, ProductTrees)"
            '                oJsBody("QueryOption") = "$expand=Items($select=ItemCode, U_ProdType),ProductTrees($select=TreeType)&$filter=ProductTrees/TreeCode eq Items/ItemCode and startswith(Items/U_ProdType,'Custom Seat') and (" & sORstatement2 & ")"
            '                oJsonReturn = Get_PostJson("POST", sRequest, oJsBody.ToString)
            '                jsCustomSeatingArray = oJsonReturn("value")
            '                j = 0



            '            End If

            'j = 0

            ''Get all the "-A' items
            'If sORStatementSubAssemblies <> "" Then

            '    sRequest = "QueryService_PostQuery"
            '    oJsBody = New JsonObject
            '    oJsBody("QueryPath") = "$crossjoin(ProductTrees, Items)"
            '    oJsBody("QueryOption") = "$expand=Items($select=ItemCode, U_ProdType),ProductTrees($select=TreeType)&$filter=ProductTrees/TreeCode eq Items/ItemCode And (" & sORStatementSubAssemblies & ")"

            '    oJSSubAssembly = Get_PostJson("POST", sRequest, oJsBody.ToString)
            '    oJSAssemblyArray = oJSSubAssembly("value")

            '    For Each oJsItem In oJSAssemblyArray
            '        oneWO = New JsonObject

            '        oItem = oneWO("Items")
            '        oProducTree = oneWO("ProductTrees")

            '        oneWO("ItemCode") = oItem("ItemCode")
            '        oneWO("U_ProdType") = oItem("U_ProdType")

            '        If oItem("U_ProdType") = "Seating" Then
            '            'Seating will be added to the list later with all smart part items
            '        End If

            '        If IsNothing(oProducTree("U_TreeType")) Then
            '            sTreeType = ""
            '        Else
            '            sTreeType = oProducTree("U_TreeType")
            '        End If
            '        If sTreeType = "P" Or sTreeType = "iProductionTree" Then
            '            'Add to the work order list
            '            WOList.Add(oneWO)
            '            oThisOrderBase("U_OT_Unsch") = "Y"
            '        End If
            '        '

            '    Next

            'End If

            'Return WOList

        Catch ex As Exception
            sMsg = "SetOrderTrackerFlags Error: " & ex.Message
            Dim ex1 As New Exception(sMsg)
            Throw ex1
        End Try

    End Function
    Private Function getSmartOnePart(sQuoteProductId As String) As JsonObject
        Dim smartPartArray As JsonArray, oneSmartPart As JsonObject, i As Integer
        i = 0

        If IsNothing(sQuoteProductId) Then
            oneSmartPart = Nothing
            Return oneSmartPart
        End If

        smartPartArray = allSmartParts("Value")
        For Each oneSmartPart In smartPartArray
            If oneSmartPart("Key") = sQuoteProductId Then
                Return oneSmartPart
            End If
        Next


        oneSmartPart = Nothing

        Return oneSmartPart

    End Function
    Private Function CheckIfCustomSeating(jsCustomSeatingArray As JsonArray, DocumentLine As JsonObject, OneSmartPartItem As JsonObject, ByRef oThisOrderBase As JsonObject, ByRef WOList As JsonArray, ByRef iNextLine As Integer) As Boolean
        Dim bReturn, bEngineeringDoc As Boolean, oneProductTree, oItem As JsonObject, sTreeType, sItemCode As String, oneWO As JsonObject
        Dim thisSmartPart, thisText As String

        Try

            bReturn = False
            iNextLine += 1

            thisSmartPart = OneSmartPartItem("SmartPart")

            sItemCode = DocumentLine("ItemCode")
            For Each oJsItem In jsCustomSeatingArray

                'Check smart part
                oneProductTree = oJsItem("ProductTrees")
                oItem = oJsItem("Items")
                sTreeType = oneProductTree("TreeType")
                thisText = ""
                If oItem("ItemCode") = DocumentLine("ItemCode") Then

                    If sTreeType = "P" Or sTreeType = "iProductionTree" Then
                        'Add to the work order list
                        If Not IsNothing(OneSmartPartItem("Notes")) Then

                            thisText = (OneSmartPartItem("Notes"))
                        End If
                        bEngineeringDoc = CheckEngineeringDoc(thisSmartPart)
                        If bEngineeringDoc Then
                            'create PWO
                            oneWO = New JsonObject
                            oneWO("ItemCode") = oItem("ItemCode")
                            oneWO("U_ProdType") = "Custom Seat"
                            oneWO("U_JC1_SmartPart") = thisSmartPart
                            oneWO("U_JC1_Answr") = thisText
                            WOList.Add(oneWO)
                            oThisOrderBase("U_OT_Seat") = "Y"  '???
                        Else
                            'Send to engineering ?
                            oThisOrderBase("U_OT_Eng") = "Y"
                        End If
                        oThisOrderBase("U_OT_Unsch") = "Y"
                        'ElseIf sTreeType = "T" Or sTreeType = "iTemplateTree" Then

                    End If
                    DocumentLine("U_JC1SMTPT") = thisSmartPart
                    DocumentLine("U_JC1Answr") = thisText
                    '"U_JC1Answr" thisText

                    Return True
                End If

            Next

            Return bReturn

        Catch ex As Exception
            Throw ex
        End Try

    End Function


    Private Function GetOrStatment(oThisOrderBase As JsonObject, sField As String, ByRef sORStatementSubAssemblies As String) As String
        Dim DocumentLines As JsonArray, sORstatement As String, sItemCode As String
        Dim DocumentLine As JsonObject

        DocumentLines = oThisOrderBase("DocumentLines")
        sORstatement = ""
        For i = 0 To DocumentLines.Count - 1
            DocumentLine = DocumentLines(i)
            sItemCode = DocumentLine("ItemCode")
            If i > 0 Then
                sORstatement &= " or "
            End If
            sORstatement &= sField & " eq '" & sItemCode & "'"
        Next

        sORStatementSubAssemblies = ""
        For i = 0 To DocumentLines.Count - 1
            DocumentLine = DocumentLines(i)
            sItemCode = DocumentLine("ItemCode")
            If Right(sItemCode, 2) = "-A" Then
                If i > 0 Then
                    sORStatementSubAssemblies &= " or "
                End If
                sORStatementSubAssemblies &= sField & " eq '" & sItemCode & "'"
            End If

        Next

        Return sORstatement
    End Function
    Private Function GetOrStatmentBOM(oThisOrderBase As JsonObject, sField As String) As String
        Dim DocumentLines As JsonArray, sORstatement As String, sItemCode As String
        Dim DocumentLine As JsonObject

        DocumentLines = oThisOrderBase("DocumentLines")
        sORstatement = ""
        For i = 0 To DocumentLines.Count - 1
            DocumentLine = DocumentLines(i)
            sItemCode = DocumentLine("ItemCode")
            If i > 0 Then
                sORstatement &= " or "
            End If
            sORstatement &= sField & " eq '" & sItemCode & "'"
        Next

        Return sORstatement
    End Function
    Private Function CheckIfZCUSTOM(oThisOrderBase As JsonObject) As Boolean
        Dim DocumentLines As JsonArray, DocumentLine As JsonObject, i As Integer, sItemCode As String

        DocumentLines = oThisOrderBase("DocumentLines")
        For i = 0 To DocumentLines.Count - 1
            DocumentLine = DocumentLines(i)
            sItemCode = DocumentLine("ItemCode")
            If sItemCode.StartsWith("ZCUSTOM") Then
                Return True
            End If
        Next

        Return False

    End Function
    Public Function CheckEngineeringDoc(sSmartPart As String) As Boolean
        Dim sRequest As String, DocumentLines, aJsonArray As JsonArray, DocumentLine, oJsonObj As JsonObject

        sRequest = "JC1_ENGINEER1?$select=U_SmartPart&$filter=U_SmartPart eq '" & sSmartPart & "'"
        oJsonObj = Get_PostJson("Get", sRequest, Nothing)
        aJsonArray = oJsonObj("value")
        If aJsonArray.Count = 0 Then
            Return False
        Else
            Return True
        End If

    End Function
    Public Function CheckPartsShortage(oOrderJS As Jayrock.Json.JsonObject) As Boolean
        Dim oDocumentLines As JsonArray, oLine, oJsonReturn As JsonObject, i As Integer
        Dim sItemCode, sBatch, sBatchDelim, sBatchID, sQuery, strBatchRequest, sContentType As String, sb As StringBuilder
        Dim al As ArrayList, nextStart, iStart As Integer, arJson As JsonArray, oJson As JsonObject
        Dim b1ItemCode, InventoryItem, ProcurementMethod As String, QuantityOnStock, QuantityOrderedByCustomers, CurrentOrderQty, CalcQty As Double
        'Create batch request to check on hand minus commited minus current order qty for all items.
        'If negative for any line then return false

        Try

            sb = New StringBuilder()
            sBatchID = "batch_36522ad7-fc75-4b56-8c71-56071383e77c"
            sBatch = "--" & sBatchID
            sb.AppendLine(sBatch)

            sBatchDelim = sBatch & "--"

            oDocumentLines = oOrderJS("DocumentLines")
            For i = 0 To oDocumentLines.Count - 1

                oLine = oDocumentLines(i)
                sItemCode = oLine("ItemCode")
                sb.AppendLine("Content-Type: application/http")
                sb.AppendLine("Content-Transfer-Encoding:binary")
                sb.AppendLine()
                sQuery = "GET /b1s/v1/Items('" & sItemCode & "')?$select=ItemCode,QuantityOnStock,QuantityOrderedByCustomers,InventoryItem,ProcurementMethod"
                sb.AppendLine(sQuery)
                sb.AppendLine()
                sb.AppendLine()
                sb.AppendLine(sBatchDelim)
                sb.AppendLine()

            Next

            strBatchRequest = sb.ToString
            sContentType = "multipart/mixed; boundary=" & sBatchID
            oJsonReturn = Get_PostJson("POST", "$batch", strBatchRequest, sContentType)

            arJson = splitBatchResult(oJsonReturn)

            For i = 0 To arJson.Count - 1
                oJson = arJson(i)
                oLine = oDocumentLines(i)
                b1ItemCode = oJson("ItemCode")
                sItemCode = oLine("ItemCode")
                CurrentOrderQty = oLine("Quantity")
                If b1ItemCode <> sItemCode Then
                    Dim ex As New Exception("Error! Mismatched Inventory Codes!")
                    Throw ex
                End If

                InventoryItem = oJson("InventoryItem")
                ProcurementMethod = oJson("ProcurementMethod")
                If InventoryItem = "tYES" And ProcurementMethod = "bom_Buy" Then
                    'check the inventory quantity - if not inventory then skip
                    QuantityOnStock = CDbl(oJson("QuantityOnStock").ToString)
                    QuantityOrderedByCustomers = CDbl(oJson("QuantityOrderedByCustomers").ToString)
                    CalcQty = QuantityOnStock - QuantityOrderedByCustomers - CurrentOrderQty
                    If CalcQty < 0 Then
                        Return False
                    End If
                End If

            Next

            Return True 'OK

        Catch ex As Exception
            Dim ex1 As New Exception("CheckPartsShortage " & ex.Message)
            Throw ex1
        End Try


    End Function
    Public Shared Function splitBatchResult(oJsonReturn As JsonObject) As JsonArray
        Dim sData As String, firstline As String, sr As StringReader
        Dim al As ArrayList, nextStart, iStart, iEnd, iStart2, iEnd2, iLength As Integer, sResponse As String
        Dim arParse(), sJson As String, oJson As JsonObject, arJson As JsonArray

        Try

            sData = oJsonReturn("data")
            sr = New StringReader(sData)
            arJson = New JsonArray

            firstline = sr.ReadLine 'the first line is the delimiter of the responses
            'If the first line is blank try the second
            If firstline.Trim = "" Then
                firstline = sr.ReadLine 'the first line is the delimiter of the responses
            End If
            'splitting responses did not work for the long delimiter
            'scan through the string and split into an array

            al = New ArrayList
            nextStart = 1
            iStart = -1
            Do Until iStart = 0
                iStart = InStr(nextStart, sData, firstline, CompareMethod.Text)
                al.Add(iStart)
                nextStart = iStart + firstline.Length
            Loop

            'result list has two extra elements at end
            'ignore them
            'also subract one more for reference zero - thus al.Count - 3
            ReDim arParse(al.Count - 3)
            For i = 0 To al.Count - 3
                iStart = CInt(al(i) - 1)
                iEnd = CInt(al(i + 1)) - 2
                iLength = iEnd - iStart
                sResponse = sData.Substring(iStart, iLength)
                'strip out the JSON
                iStart2 = InStr(sResponse, "{")
                iEnd2 = InStr(sResponse, "}")
                sJson = sResponse.Substring(iStart2 - 1)
                oJson = Conversion.JsonConvert.Import(sJson)
                arJson.Add(oJson)

            Next

            Return arJson


        Catch ex As Exception
            Dim ex1 As New Exception("splitBatchResult " & ex.Message)
            Throw ex1
        End Try

    End Function
    Public Shared Function ConvertJsonStringToObject(jsonString As String) As JsonObject
        Try
            ' Create a JsonTextReader from the string
            Using reader As JsonTextReader = New JsonTextReader(New StringReader(jsonString))
                ' Parse the JSON string into a JsonObject
                Dim jsonObject As New JsonObject
                jsonObject.Import(reader)

                Return jsonObject
            End Using
        Catch ex As Exception
            ' Handle any parsing errors
            Console.WriteLine($"Error parsing JSON:  {ex.Message}")
            Return Nothing
        End Try
    End Function

    Public Shared Function ExtractJsonOrders(httpResponse As String) As List(Of String)
        ' List to store extracted JSON order documents
        Dim extractedOrders As New List(Of String)()

        ' Regex pattern to match the batch separator and JSON content
        Dim pattern As String
        'pattern = "--batch_[0-9a-f-]+\r\nContent-Type: application/http\r\nContent-Transfer-Encoding:binary\r\nPOST Orders\r\n({.*?})\r\n--"
        pattern = "DocNum"
        ' Create a regex to find all matching JSON orders
        Dim matches As MatchCollection = Regex.Matches(httpResponse, pattern, RegexOptions.Singleline)

        ' Extract and validate each matched JSON order
        For Each match As Match In matches
            If match.Groups.Count > 0 Then
                Dim jsonOrder As String = match.Groups(1).Value

                ' Optional: Validate the JSON (you can add more specific validation)
                'Try
                '    ' Attempt to parse the JSON to ensure it's valid
                '    Dim parsedJson As Object = JsonConvert.DeserializeObject(jsonOrder)
                '    extractedOrders.Add(jsonOrder)
                'Catch ex As Exception
                '    ' Log or handle invalid JSON if needed
                '    Console.WriteLine($"Invalid JSON found: {ex.Message}")
                'End Try
            End If
        Next

        Return extractedOrders
    End Function

    Public Function CheckB1CreditOK(jsOrd As JsonObject, oQuoteHeader As CIS_API.clsQuote) As Boolean
        Dim jsObj, jsLine As JsonObject, sCommand As String, jsArray, documentLines As JsonArray
        Dim CreditLimit, CurrentAccountBalance, OpenDeliveryNotesBalance, OpenOrdersBalance, dDocTotal As Double
        Dim DocTotal As Double, sCardCode, PayTermsGrpCode, SkipCreditCheck As String, i As Integer
        Try

            If bCreditCheck = False Then
                Return True
            End If

            sCardCode = jsOrd("CardCode")
            'documentLines = jsOrd("DocumentLines")
            'i = documentLines.Count
            'DocTotal = 0

            'For i = 0 To documentLines.Count - 1
            '    jsLine = documentLines(i)
            '    dLineTotal = jsLine("LineTotal")
            '    DocTotal += dLineTotal
            'Next

            DocTotal = oQuoteHeader.CustomerBasePriceNonTaxable + oQuoteHeader.CustomerBasePriceTaxable

            '/BusinessPartners('C20000')?$select=CurrentAccountBalance, OpenDeliveryNotesBalance, OpenOrdersBalance
            sCommand = "BusinessPartners('" & sCardCode & "')?$select=CreditLimit, CurrentAccountBalance, OpenDeliveryNotesBalance, OpenOrdersBalance,PayTermsGrpCode,U_JC1_SkipCreditCheck"
            jsObj = Get_PostJson("GET", sCommand)
            CreditLimit = CDbl(jsObj("CreditLimit").ToString)
            CurrentAccountBalance = CDbl(jsObj("CurrentAccountBalance").ToString)
            OpenDeliveryNotesBalance = CDbl(jsObj("OpenDeliveryNotesBalance").ToString)
            OpenOrdersBalance = CDbl(jsObj("OpenOrdersBalance").ToString)
            PayTermsGrpCode = jsObj("PayTermsGrpCode").ToString
            SkipCreditCheck = "N"
            If Not IsNothing(jsObj("U_JC1_SkipCreditCheck")) Then
                SkipCreditCheck = jsObj("U_JC1_SkipCreditCheck").ToString
                If SkipCreditCheck = "Y" Then
                    Return True
                End If
            End If

            If PayTermsGrpCode = sCreditCheck Then
                'Credit Card
                Return False
            End If

            If CreditLimit = 0 Then
                Return False
            End If


            If (DocTotal + CurrentAccountBalance + OpenDeliveryNotesBalance + OpenOrdersBalance) > CreditLimit Then
                Return False
            End If

            sCommand = "Invoices?$select=CardCode,DocNum,DocDueDate&$filter=DocumentStatus eq 'bost_Open' and CardCode eq '" & sCardCode & "' and DocDueDate le '" & Now.ToString("yyyy-MM-dd") & "'"
            jsObj = Get_PostJson("GET", sCommand)
            jsArray = jsObj("value")
            If jsArray.Count > 0 Then
                Return False
            End If
            'Invoices?$select=CardCode,DocNum,DocDueDate&$filter=CardCode eq '" & "'C50000'" "' and DocDueDate le '2024-05-02' 
            Return True

        Catch ex As Exception
            Dim ex1 As New Exception("CheckB1CreditOK: " & ex.Message)
            Throw ex1
        End Try

    End Function

    Public Function IncrementSerNbr(iQty As Integer) As Integer
        Dim sCommand As String, jsResult As JsonObject, sNextSrNbr As String, iNextNbr, iIncremented As Integer
        Dim oBody As Jayrock.Json.JsonObject

        Try
            sCommand = "U_JC1_SERIALNBR('ORDER')?$select=U_Value"
            jsResult = Get_PostJson("GET", sCommand)
            sNextSrNbr = jsResult("U_Value")
            iNextNbr = CInt(sNextSrNbr)
            iIncremented = iNextNbr + iQty
            sCommand = "U_JC1_SERIALNBR('ORDER')"
            oBody = New JsonObject
            oBody("U_Value") = iIncremented.ToString
            jsResult = Get_PostJson("PATCH", sCommand, oBody.ToString)
            Return iNextNbr

        Catch ex As Exception

            Dim ex1 As New Exception("IncrementSerNbr: " & ex.Message)
            Throw ex1

        End Try

    End Function

    Sub PopulateB1Object(oOrderJS As Jayrock.Json.JsonObject, ByRef oOrdr As SAPbobsCOM.Documents, bUpdate As Boolean, bB1Quote As Boolean)
        Dim o As Object, s As String
        Dim DocumentLine As Jayrock.Json.JsonObject, bFirst As Boolean
        Dim DocumentSpecialLine, DocumentAdditionalExpense As Jayrock.Json.JsonObject
        Dim UFieldName As String, jsItem As Jayrock.Json.JsonMember, iPayterms, iShippingType As Integer
        Dim iShippingMethod, iBranch As Integer, iContactCode As Integer

        Try

            If bUpdate Then
                s = oOrdr.DocEntry.ToString
            Else
                If bB1Quote Then
                    oOrdr = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oQuotations)
                Else
                    oOrdr = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)
                End If

                'Do not change dates on update
                oOrdr.DocDate = oOrderJS("DocDate")
                Try
                    oOrdr.DocDueDate = oOrderJS("DocDueDate")
                Catch ex As Exception
                    oOrdr.DocDueDate = oOrdr.DocDate
                End Try
            End If

            oOrdr.CardCode = oOrderJS("CardCode")

            oOrdr.Comments = oOrderJS("Comments")
            Dim sShipToCode = oOrderJS("ShipToCode")
            If Not String.IsNullOrEmpty(sShipToCode) Then
                oOrdr.ShipToCode = sShipToCode
            End If

            oOrdr.NumAtCard = oOrderJS("NumAtCard")

            If UCase(sCompanyCustomized) = "ONRITE" Then
                'Do nothing - skip slsper
            Else
                oOrdr.SalesPersonCode = oOrderJS("SalesPersonCode")
            End If

            oOrdr.DocCurrency = oOrderJS("DocCurrency")

            Try
                iContactCode = oOrderJS("ContactPersonCode")
            Catch ex As Exception
                iContactCode = 0
            End Try
            If iContactCode > 0 Then
                oOrdr.ContactPersonCode = iContactCode
            End If

            If IsNumeric(oOrderJS("PaymentGroupCode")) Then
                iPayterms = oOrderJS("PaymentGroupCode")
            Else
                iPayterms = 0
            End If
            If iPayterms <> 0 Then
                oOrdr.PaymentGroupCode = iPayterms
            End If

            Try
                iBranch = oOrderJS("BPL_IDAssignedToInvoice")
                oOrdr.BPL_IDAssignedToInvoice = iBranch
            Catch ex As Exception
                'just skip if not numeric
            End Try

            Try
                iShippingType = CInt(oOrderJS("TransportationCode"))
                If iShippingType <> 0 Then
                    oOrdr.TransportationCode = iShippingType
                End If



                'If oOrderJS("TransportationCode").trim = "" Then
                '    ' do nothing
                'Else
                '    If oOrderJS("TransportationCode") <> 0 Then
                '        oOrdr.TransportationCode = oOrderJS("TransportationCode")
                '    End If
                'End If

            Catch
                Dim ex1 As New Exception("Error - Shipping Method!")
                Throw ex1
            End Try


            '"TotalDiscount"
            'oOrdr.TotalDiscount = oOrderJS("TotalDiscount") 'Read only - wont work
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

            bFirst = True
            If bUpdate Then
                If sCompanyCustomized = "ONRITE" Then
                    'OnRite just splits out items so the qantities will always be 1.
                    'The price is always the same
                    'If the Quantity has changed then there will be a different number of lines
                    'The there are additional line items then add them and increment the unique id
                    Dim iOrderLines As Integer = oOrdr.Lines.Count, QuoteLineArray As JsonArray, sCarton, sUniqueID As String
                    QuoteLineArray = oOrderJS("DocumentLines")
                    Dim iQuoteLines As Integer = QuoteLineArray.Count, iLoops, iToDelete, iStartDelete, iEndDelete, i, j As Integer
                    If iQuoteLines > iOrderLines Then
                        iLoops = iOrderLines
                        'copy then add the extra

                    ElseIf iOrderLines > iQuoteLines Then
                        'delete the extra order lines
                        iLoops = iQuoteLines
                        iToDelete = iOrderLines - iQuoteLines '3
                        iStartDelete = iOrderLines - 1 'The last line index: 4 - 1 = 3
                        iEndDelete = iStartDelete - iToDelete + 1 'The Last Line to delete = 1: 3 - 3 + 1

                        For j = iStartDelete To iEndDelete Step -1
                            oOrdr.Lines.SetCurrentLine(j)
                            oOrdr.Lines.Delete()
                        Next

                    Else 'they are the same
                        iLoops = iOrderLines
                    End If



                    For i = 0 To iLoops - 1
                        oOrdr.Lines.SetCurrentLine(i)
                        DocumentLine = QuoteLineArray(i)
                        oOrdr.Lines.UnitPrice = DocumentLine("UnitPrice")
                        oOrdr.Lines.DiscountPercent = DocumentLine("DiscountPercent")
                        If Not IsNothing(DocumentLine("ItemDescription")) Then
                            If DocumentLine("ItemDescription").Trim <> "" Then
                                oOrdr.Lines.ItemDescription = DocumentLine("ItemDescription")
                            End If
                        End If
                        oOrdr.Lines.Quantity = DocumentLine("Quantity")

                        sCarton = DocumentLine("U_JC1_Carton")

                    Next

                    sUniqueID = oOrdr.Lines.UserFields.Fields.Item("U_JC1_UniqID").Value
                    sCarton = oOrdr.Lines.UserFields.Fields.Item("U_JC1_Carton").Value


                    If iQuoteLines > iOrderLines Then
                        DocumentLine = QuoteLineArray(i - 1)
                        Dim arU() As String, sSuffix, sPrefix, sNewSuffix, sNewUniqueID As String, iNum As Integer
                        arU = sUniqueID.Split("-")
                        sPrefix = arU(0)
                        sSuffix = arU(1)
                        iNum = CInt(sSuffix)
                        For j = 1 To iQuoteLines - iOrderLines

                            'Add the new lines here
                            oOrdr.Lines.Add()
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
                            ElseIf sTaxExemptCode.Trim <> "" Then
                                oOrdr.Lines.TaxCode = sTaxExemptCode.Trim
                            End If

                            Try
                                iShippingMethod = CInt(DocumentLine("ShippingMethod"))
                                If iShippingMethod <> 0 Then
                                    oOrdr.Lines.ShippingMethod = iShippingMethod
                                End If
                            Catch ex As Exception
                            End Try

                            Try
                                oOrdr.Lines.ShipDate = DocumentLine("ShipDate")
                            Catch ex As Exception
                            End Try
                            oOrdr.Lines.Quantity = DocumentLine("Quantity")



                            For Each jsItem In DocumentLine
                                If Left(jsItem.Name, 2) = "U_" Then
                                    If jsItem.Name = "U_JC1_UniqID" Then
                                        iNum = iNum + 1

                                        sNewSuffix = Microsoft.VisualBasic.Format(iNum, "000")
                                        sNewUniqueID = sPrefix + "-" + sNewSuffix
                                        oOrdr.Lines.UserFields.Fields.Item("U_JC1_UniqID").Value = sNewUniqueID
                                    Else
                                        Try
                                            oOrdr.Lines.UserFields.Fields.Item(jsItem.Name).Value = jsItem.Value
                                        Catch ex As Exception
                                            o = o
                                        End Try
                                    End If
                                End If
                            Next

                        Next

                    End If


                End If 'Onrite




            Else

                For Each DocumentLine In oOrderJS("DocumentLines")

                    If bFirst = True Then
                        bFirst = False
                    Else
                        oOrdr.Lines.Add()
                    End If


                    oOrdr.Lines.LineType = BoDocLineType.dlt_Regular
                    Try
                        If DocumentLine("LineType") = BoDocLineType.dlt_Alternative.ToString Then
                            oOrdr.Lines.LineType = BoDocLineType.dlt_Alternative
                        End If
                    Catch ex As Exception
                        'do nothing
                    End Try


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
                    ElseIf sTaxExemptCode.Trim <> "" Then
                        oOrdr.Lines.TaxCode = sTaxExemptCode.Trim
                    End If


                    Try
                        iShippingMethod = CInt(DocumentLine("ShippingMethod"))
                        If iShippingMethod <> 0 Then
                            oOrdr.Lines.ShippingMethod = iShippingMethod
                        End If

                    Catch ex As Exception
                        'Try
                        '    iShippingMethod = iShippingType
                        '    oOrdr.Lines.ShippingMethod = iShippingMethod
                        'Catch ex1 As Exception
                        '    Dim ex2 As New Exception("Error in populating line shipping type!")
                        '    Throw ex2
                        'End Try

                    End Try

                    Try
                        oOrdr.Lines.ShipDate = DocumentLine("ShipDate")
                    Catch ex As Exception
                    End Try

                    oOrdr.Lines.Quantity = DocumentLine("Quantity")



                    For Each jsItem In DocumentLine
                        If Left(jsItem.Name, 2) = "U_" Then
                            Try
                                oOrdr.Lines.UserFields.Fields.Item(jsItem.Name).Value = jsItem.Value
                            Catch ex As Exception
                                o = o
                            End Try
                        End If
                    Next
                Next

            End If



            bFirst = True
            If bUpdate Then
                For i = 1 To oOrdr.SpecialLines.Count
                    oOrdr.SpecialLines.SetCurrentLine(0)
                    oOrdr.SpecialLines.Delete()
                Next
            End If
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

            bFirst = True

            If bUpdate Then

                'THIS WON'T WORK - THERE IS NO DELETE METHOD FOR EXPENSES
                'For i = 1 To oOrdr.Expenses.Count
                '    oOrdr.Expenses.SetCurrentLine(0)
                '    oOrdr.Expenses.Delete
                'Next



            Else

                'For Add only

                For Each DocumentAdditionalExpense In oOrderJS("DocumentAdditionalExpenses")


                    If bFirst = True Then
                        bFirst = False
                    Else
                        oOrdr.Expenses.Add()
                    End If

                    oOrdr.Expenses.ExpenseCode = DocumentAdditionalExpense("ExpenseCode")
                    oOrdr.Expenses.LineTotal = DocumentAdditionalExpense("LineGross")
                    oOrdr.Expenses.TaxCode = sTaxExemptCode

                    'oOrdr.Expenses.TaxLiable = DocumentAdditionalExpense("TaxLiable")
                    '???? oOrdr.Document_LinesAdditionalExpenses.TaxLiable = DocumentSpecialLine("DistributionMethod")
                Next

            End If



        Catch ex As Exception
            Dim ex1 As New Exception("PopulateB1Object: " & ex.Message & " " & ex.StackTrace)
            Throw ex1

        End Try

    End Sub
    Private Sub GetQuoteAttachments(oQuotePackage As CIS_API.clsQuotePackage, AttachmentList As List(Of Byte()))
        Dim oQuoteHeader As CIS_API.clsQuote
        Dim oQuoteProductList As CIS_API.clsProductList
        Dim oQuoteResponse As CIS_API.clsGetQuoteResponse
        Dim oAttachment As CIS_API.clsAttachmentRecord
        Dim oAttachmentResponse As CIS_API.clsGetQuoteAttachmentResponse
        Dim arBytes As Byte(), sr As StreamWriter
        Dim br As BinaryWriter, i As Integer
        Dim sNewPath As String, oJson As Jayrock.Json.JsonObject
        Dim sFilePrefix, sFileExtension As String, sb As StringBuilder, al As ArrayList
        Dim oAttach2Lines As SAPbobsCOM.Attachments2_Lines
        Dim iRet, iErr As Integer, sErr As String, sQuoteID As String, arSubTypes() As String, lSubTypes As List(Of String)


        Try


            sQuoteID = oQuotePackage.quote.QuoteId.ToString

            lSubTypes = New List(Of String)

            arSubTypes = sCISGetAt.Split(",")
            For i = 0 To arSubTypes.Length - 1
                lSubTypes.Add(arSubTypes(i))
            Next

            For Each oAttachment In oQuotePackage.attachments


                'Do we want this one?


                If UCase(oAttachment.FileExtension) = "PDF" And lSubTypes.Contains(oAttachment.SubType) Then

                    'Download it 
                    oAttachmentResponse = oCIS_API.GetQuoteAttachment(sQuoteID, oAttachment.AttachmentId, Nothing)


                    arBytes = Convert.FromBase64String(oAttachmentResponse.Attachment)

                    AttachmentList.Add(arBytes)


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



                        'sFilePrefix = "JC1PO" & sQuoteID '& "_" & oAttachmentResponse.attachmentId.ToString
                        'sFileExtension = oAttachmentResponse.FileExtension
                        'AddOneAttachmentDIAPI(sFilePrefix, sFileExtension, arBytes, oAttach2, bAddNewAttachMent)

                        'If bFirst Then
                        '    oAttach2 = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oAttachments2)
                        '    bFirst = False
                        'Else
                        '    oAttach2.Lines.Add()
                        'End If


                        'If String.IsNullOrEmpty(sTempFld) Then
                        '    sTempFld = "C:\CIS\"
                        'End If

                        'sFileName = "JC1PO" & sQuoteID & "_" & oAttachmentResponse.attachmentId.ToString
                        'sFileExtension = oAttachmentResponse.FileExtension

                        'sNewPath = sTempFld & sFileName & "." & sFileExtension


                        'WriteByteArrayToFile(arBytes, sNewPath)


                        'oAttach2Lines = oAttach2.Lines
                        'oAttach2Lines.FileName = sFileName
                        'oAttach2Lines.FileExtension = sFileExtension
                        'oAttach2Lines.Override = SAPbobsCOM.BoYesNoEnum.tYES
                        'oAttach2Lines.SourcePath = sAttachmentPath
                    End If


                End If


            Next

            'If bFirst = False Then
            '    iRet = oAttach2.Add
            '    If iRet <> 0 Then
            '        oCompany.GetLastError(iErr, sErr)
            '        Dim ex As New Exception(sErr)
            '        Throw ex
            '    End If

            '    oCompany.GetNewObjectCode(sAbs)


            'End If

            'Return sAbs


        Catch ex As Exception

            Trace.WriteLine("GetQuoteAttachments " & ex.Message & " " & ex.StackTrace)
            Dim ex1 As New Exception("GetQuoteAttachments " & ex.Message & " " & ex.StackTrace)
            Throw ex1

        End Try


    End Sub
    Public Shared Function WriteByteArrayToFile(arBytes() As Byte, sFullPath As String) As Boolean

        ' Create a file and write the byte data to a file.
        Dim oFileStream As System.IO.FileStream
        oFileStream = New System.IO.FileStream(sFullPath, System.IO.FileMode.Create)
        oFileStream.Write(arBytes, 0, arBytes.Length)
        oFileStream.Close()


        Return True


    End Function
    Private Sub UpdateOnriteLinesSL(jsOrd As JsonObject)
        If SAPDBName = sTestCompany Then
            Exit Sub
        End If

        Dim sCartonID As String
        Dim sConfirmation, sConfirmationLine, sEndCust As String, i As Integer
        Dim arDocLines As JsonArray, jsLine As JsonObject
        sCartonID = jsOrd("U_JC1_Carton").ToString
        sConfirmation = jsOrd("U_JC1_UniqID").ToString
        sEndCust = jsOrd("U_JC1_EndCust").ToString
        arDocLines = jsOrd("DocumentLines")

        For i = 0 To arDocLines.Length - 1
            jsLine = arDocLines(i)


            jsLine("U_JC1_Carton") = sCartonID
            sConfirmationLine = sConfirmation & "-" & Microsoft.VisualBasic.Format((i + 1), "000")
            jsLine("U_JC1_UniqID") = sConfirmationLine
            jsLine("ShipToCode") = jsOrd("ShipToCode").ToString

            jsLine("U_JC1_EndCust") = sEndCust

        Next

    End Sub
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
    Private Function GetDocnumByQuoteId(ByRef sQuoteId As String, bB1Quote As Boolean) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sDocnum As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        If bB1Quote Then
            sSQL = "select ""DocNum"", ""DocEntry"" from OQUT "
        Else
            sSQL = "select ""DocNum"", ""DocEntry"" from ORDR "
        End If

        sSQL &= " where  ""U_JC1_CIS_Id"" =  '" & sQuoteId & "' Order By ""DocEntry"" DESC"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sDocnum = rs.Fields.Item(0).Value
            Return sDocnum
        Else
            Dim ex As New Exception("GetDocnumByQuoteId - Order not found for quote: " & sQuoteId)
            Throw ex
        End If

    End Function
    Public Function UpdateCarton(sCode As String) As String
        Dim sSQL, sCommand, s As String, rs As SAPbobsCOM.Recordset, iWeekOfYear, iYear As Integer
        Dim iOrders, i, j As Integer, iUnits As Integer, jsORD, jsLine, jsBody As JsonObject
        Dim jsDocLines, jsValue As JsonArray, dQty As Double

        Try

            If bServiceLayer Then

                'Count the orders for this carton
                sCommand = "Orders?$inlinecount=allpages&$filter=U_JC1_Carton eq '" & sCode & "'"
                jsORD = Get_PostJson("GET", sCommand)
                Try
                    s = jsORD("@odata.count").ToString()
                Catch ex As Exception
                    s = jsORD("odata.count").ToString()
                End Try
                iOrders = CInt(s)

                'Count the units for this carton
                iUnits = 0
                jsValue = jsORD("value")
                For i = 0 To jsValue.Length - 1
                    jsORD = jsValue(i)
                    jsDocLines = jsORD("DocumentLines")
                    For j = 0 To jsDocLines.Length - 1
                        jsLine = jsDocLines(j)
                        s = jsLine("Quantity").ToString
                        If IsNumeric(s) Then
                            iUnits = iUnits + CInt(s)
                        End If
                    Next
                Next


                'Update the record for this carton
                jsBody = New JsonObject
                jsBody("Code") = sCode
                jsBody("U_CON_Orders") = iOrders.ToString
                jsBody("U_CON_Units") = iUnits.ToString
                sCommand = "U_CON_CIS_CARTON('" & sCode & "')"
                jsORD = Get_PostJson("PATCH", sCommand, jsBody.ToString)

            Else
                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)



                Dim bHANA As Boolean 'Where is this?
                If oCompany.CompanyName = sTestCompany Then
                    bHANA = True
                End If

                If bHANA Then
                    sSQL = "Select IFNULL(count(*),0) from ordr  where ordr.""U_JC1_Carton"" = '" & sCode & "'"
                Else
                    sSQL = "Select isnull(count(*),0) from ordr  with(NOLOCK)  where ordr.U_JC1_Carton = '" & sCode & "'"
                End If

                rs.DoQuery(sSQL)
                iOrders = rs.Fields.Item(0).Value
                If bHANA Then
                    sSQL = "Select IFNULL(Sum(""Quantity""),0)  from rdr1  where rdr1.""U_JC1_Carton"" = '" & sCode & "'"
                Else
                    sSQL = "select isnull(Sum(Quantity),0) from rdr1  with(NOLOCK) where rdr1.U_JC1_Carton = '" & sCode & "'"
                End If



                rs.DoQuery(sSQL)
                Try
                    iUnits = rs.Fields.Item(0).Value
                Catch ex As Exception
                    iUnits = 0
                End Try


                If bHANA Then
                    sSQL = "UPDATE ""@CON_CIS_CARTON"""
                    sSQL &= " SET "
                    sSQL &= "       ""U_CON_Orders"" = " & iOrders.ToString
                    sSQL &= "       ,""U_CON_Units"" = " & iUnits.ToString
                    sSQL &= "  WHERE ""Code"" = '" & sCode & "'"
                Else

                    sSQL = "UPDATE [@CON_CIS_CARTON]"
                    sSQL &= " SET "
                    sSQL &= "       [U_CON_Orders] = " & iOrders.ToString
                    sSQL &= "       ,[U_CON_Units] = " & iUnits.ToString
                    sSQL &= "  WHERE Code = '" & sCode & "'"
                End If


                rs.DoQuery(sSQL)
            End If

            Return ("UpdateCarton: " & iUnits.ToString)

        Catch ex As Exception
            Dim ex1 As New Exception("UpdateCarton " & ex.Message & ex.StackTrace)
            Throw ex1
        End Try

    End Function
    Private Sub HandleOneLinePartCustom(oOrderSL As Jayrock.Json.JsonObject, ByRef oThisLine As Jayrock.Json.JsonObject, oProductListPartCustom As CIS_API.clsProductListPartCustom, ByRef bFirstLine As Boolean, sTaxCode As String, sWarehouse As String, dHdrDiscPct As Double, oQuoteHeader As CIS_API.clsQuote)
        Dim dAdjustment As Double, blinefound As Boolean, sItemDescription, sItem As String

        If sCustCISItm.Trim = "" Then
            Dim ex As New Exception("B1 Configuration item CustCISItm must be set up to use custom items!")
            Throw ex
        End If

        If sCustCISItm = "@CBM" Then
            sItem = CreateBOM_Id(oCompany)
        Else
            sItem = sCustCISItm
        End If

        sItemDescription = RemoveHTMLTags(oProductListPartCustom.ItemDescription)

        dAdjustment = oProductListPartCustom.ItemAdjustmentPercent

        blinefound = SetCurrentLineSL(oOrderSL, oProductListPartCustom.QuoteProductId, oThisLine)

        If blinefound Then
            UpdateLineFieldsSL(oOrderSL, oThisLine, sItem, sItemDescription, oProductListPartCustom.Quantity, oProductListPartCustom.BaseCost, oProductListPartCustom.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartCustom.Taxable, dHdrDiscPct, "", "", "", "", oQuoteHeader, oProductListPartCustom.ItemName, Nothing)
        Else

            AddOneLineSL(oOrderSL, oThisLine, bFirstLine, sItem.Trim, sItemDescription, oProductListPartCustom.Quantity, oProductListPartCustom.BaseCost, oProductListPartCustom.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartCustom.Taxable, dHdrDiscPct, "", "", "", oQuoteHeader, oProductListPartCustom.ItemName, Nothing, False, Nothing)
        End If

    End Sub
    Private Function RemoveHTMLTags(ByVal HTMLCode As String) As String
        Return System.Text.RegularExpressions.Regex.Replace(
          HTMLCode, "<[^>]*>", "")
    End Function
    Private Sub HandleOneLineExtraItemSL(oOrderSL As Jayrock.Json.JsonObject, ByRef oThisLine As Jayrock.Json.JsonObject, oProductListPartAggregate As CIS_API.clsProductListPartAggregate, ByRef bFirstLine As Boolean, sTaxCode As String, sWarehouse As String, dHdrDiscPct As Double, oQuoteHeader As CIS_API.clsQuote, Optional bAlternate As Boolean = False)
        Dim dAdjustment As Double, blinefound As Boolean

        dAdjustment = oProductListPartAggregate.ItemAdjustmentPercent

        blinefound = SetCurrentLineSL(oOrderSL, oProductListPartAggregate.QuoteProductId, oThisLine)

        If blinefound Then
            UpdateLineFieldsSL(oOrderSL, oThisLine, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, oProductListPartAggregate.Quantity, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, "", "", "", "", oQuoteHeader, oProductListPartAggregate.ItemName, Nothing, bAlternate)
        Else
            AddOneLineSL(oOrderSL, oThisLine, bFirstLine, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, oProductListPartAggregate.Quantity, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, "", "", "", oQuoteHeader, oProductListPartAggregate.ItemName, Nothing, bAlternate, Nothing)
        End If

    End Sub
    Private Sub HandleOneLineAggregateSL(oOrderSL As Jayrock.Json.JsonObject, ByRef oThisLine As Jayrock.Json.JsonObject, oProductListPartAggregate As CIS_API.clsProductListPartAggregate, ByRef bFirstLine As Boolean, sTaxCode As String, sWarehouse As String, dHdrDiscPct As Double, oQuoteHeader As CIS_API.clsQuote, Optional bAlternate As Boolean = False)
        Dim dAdjustment As Double, blinefound As Boolean, bSingleItem As Boolean, sDescription As String

        If oProductListPartAggregate.ExpandedSubItemParentId = 0 Then
            bSingleItem = True
        Else
            bSingleItem = False
        End If

        sDescription = oProductListPartAggregate.ItemDescription

        dAdjustment = oProductListPartAggregate.ItemAdjustmentPercent

        blinefound = SetCurrentLineSL(oOrderSL, oProductListPartAggregate.QuoteProductId, oThisLine)

        If blinefound Then
            UpdateLineFieldsSL(oOrderSL, oThisLine, oProductListPartAggregate.ItemName, sDescription, oProductListPartAggregate.Quantity, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, "", "", "", "", oQuoteHeader, oProductListPartAggregate.ItemName, Nothing, bAlternate, bSingleItem)
        Else
            AddOneLineSL(oOrderSL, oThisLine, bFirstLine, oProductListPartAggregate.ItemName, sDescription, oProductListPartAggregate.Quantity, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, "", "", "", oQuoteHeader, oProductListPartAggregate.ItemName, Nothing, bAlternate, Nothing, "", bSingleItem)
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

            If oOrdr.TransportationCode > 0 Then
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

            If bCompanyCustomized = "PLASTPRO" Then
                sAnswerText = sQuestionsAnswersEnc
            ElseIf IsNothing(sAnswerText) Then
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
    Public Sub checkTemplateLines(oOrdersJS As JsonObject, oProductListPartAggregate As CIS_API.clsProductListPartAggregate)
        'templates get expanded by B1. Text lines must be placed after the expanded items
        Dim jsResult, jsResult2, jsLine, jsArrayline As JsonObject, jsLines, jsArray, jsLinesArray As JsonArray, sItemCode, sText, sText2, sCrLF, sPath, ar() As String, i, j, k, iSubLines As Integer, sFilter As String


        sItemCode = oProductListPartAggregate.ItemName
        sCrLF = Chr(13) & Chr(10)
        iNewTemplateLines = 0

        If sCompanyCustomized = "RAZ" Then

            If oProductListPartAggregate.ItemComment <> "" Then
                sText = CleanCISText(oProductListPartAggregate.ItemComment)

                'sText = oProductListPartAggregate.ItemComment
                'sText = sText.Replace("<p>", "")
                'sText = sText.Replace(";", "")
                'sText = sText.Replace("&nbsp", "</p>")
                'sText = sText.Replace("</p>", Chr(13))

                ar = sText.Split(Chr(13))
                For i = 0 To ar.Length - 1
                    sText2 = ar(i)
                    If sText2 <> "" Then
                        AddOneTextLineSL(oOrdersJS, sText2)
                    End If
                Next
            End If


            sFilter = ""
            iSubLines = 0

            jsResult = Get_PostJson("GET", "ProductTrees('" & sItemCode & "')")
            If IsNothing(jsResult) Then
                Exit Sub
            Else
                If IsNothing(jsResult("error")) Then
                    If jsResult("TreeType") = "iTemplateTree" Then
                        jsLines = jsResult("ProductTreeLines")
                        iNewTemplateLines = jsLines.Length
                        iTotalTemplateLines += iNewTemplateLines
                        'How many of the child lines are also templates?
                        If jsLines.Length > 0 Then
                            For Each jsLine In jsLines
                                If sFilter = "" Then
                                    sFilter = "?$filter=("
                                Else
                                    sFilter &= " or "
                                End If
                                sFilter &= "TreeCode eq '" & jsLine("ItemCode") & "'"
                            Next
                            sFilter &= ") and TreeType eq 'iTemplateTree'&$select=TreeCode,ProductTreeLines"
                            'Get the sub templates and add up the lines.
                            sPath = "ProductTrees" & sFilter
                            jsResult2 = Get_PostJson("GET", "ProductTrees" & sFilter)
                            If Not IsNothing(jsResult2) Then
                                jsArray = jsResult2("value")
                                For j = 0 To jsArray.Length - 1
                                    jsArrayline = jsArray(j)
                                    jsLinesArray = jsArrayline("ProductTreeLines")
                                    iSubLines += jsLinesArray.Length
                                Next

                                iNewTemplateLines += iSubLines
                                iTotalTemplateLines += iSubLines

                            End If

                        End If
                    Else
                        Exit Sub 'Not a template 
                    End If
                End If
            End If

        End If

    End Sub
    Public Function CleanCISText(sTextIn As String) As String
        Dim sText As String = ""

        If Not IsNothing(sTextIn) Then
            sText = sTextIn
            sText = sText.Replace("<p>", "")
            sText = sText.Replace(";", "")
            sText = sText.Replace("&nbsp", "</p>")
            sText = sText.Replace("</p>", Chr(13))
        End If

        Return sText

    End Function
    Public Sub CreateItem(oCompany As SAPbobsCOM.Company, sItemCode As String, sDescription As String, ManageSerial As SAPbobsCOM.BoYesNoEnum, ManageBatch As SAPbobsCOM.BoYesNoEnum,
                       sJC1BOM As String, SmartPart As String, sBomWhse As String, HeaderFields As clsPPSOne.clsHeaderFields, ModelDescription As String, AnswerText As String, Optional PurchaseItem As SAPbobsCOM.BoYesNoEnum = BoYesNoEnum.tNO)
        Dim oItem As SAPbobsCOM.Items
        Dim iRet, ierr As Integer, serr As String


        'Create the BOM item
        oItem = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems)
        oItem.ItemCode = sItemCode



        If HeaderFields.HDItemGroup.Trim <> "" Then
            oItem.ItemsGroupCode = oPPSOne.GetItemGroup(HeaderFields.HDItemGroup.Trim, oCompany)
        End If
        oItem.ItemName = sDescription
        oItem.ProcurementMethod = SAPbobsCOM.BoProcurementMethod.bom_Make
        oItem.ManageSerialNumbers = ManageSerial
        oItem.ManageBatchNumbers = ManageBatch
        oItem.LeadTime = HeaderFields.HDLeadTime
        oItem.PurchaseItem = PurchaseItem
        If HeaderFields.HDUniqueCBM <> "1" Then
            oItem.UserFields.Fields.Item("U_JC1BOM").Value = sJC1BOM
        End If
        oItem.UserFields.Fields.Item("U_JC1Synch").Value = "N"
        oItem.UserFields.Fields.Item("U_JC1SMTPT").Value = SmartPart
        oItem.UserFields.Fields.Item("U_JC1MDLDSC").Value = ModelDescription
        oItem.UserFields.Fields.Item("U_JC1Answr").Value = AnswerText

        'JC1MDLDSC
        'JC1Answr
        If HeaderFields.HDUoM.Trim = "" Then
            oItem.InventoryUOM = "EA"
            oItem.PurchaseUnit = "EA"
            oItem.SalesUnit = "EA"
        Else
            oItem.InventoryUOM = HeaderFields.HDUoM.Trim
            oItem.PurchaseUnit = HeaderFields.HDUoM.Trim
            oItem.SalesUnit = HeaderFields.HDUoM.Trim
        End If

        If sBomWhse.Trim <> "" Then
            oItem.DefaultWarehouse = sBomWhse
        End If
        oItem.PlanningSystem = SAPbobsCOM.BoPlanningSystem.bop_MRP
        'JC1Synch
        'oItem.PriceList.Price = dTotPrice.ToString
        iRet = oItem.Add
        If iRet <> 0 Then
            oCompany.GetLastError(ierr, serr)
            Dim ex As New Exception(serr)
            Throw ex
        End If


    End Sub
    Private Function GetLineDiscount(dAdjustment As Double) As Double
        Dim sLineDiscount As String, dLineDiscount As Double


        If dAdjustment = 0 Then
            dLineDiscount = 0
        Else
            dLineDiscount = (100 - dAdjustment)
        End If



        'dLineDiscount = dAdjustment * -100

        'If dAdjustment >= 100 Then
        '    dLineDiscount = "0"
        'ElseIf dAdjustment <= 0 Then
        '    dLineDiscount = "0"
        'Else
        '    dLineDiscount = 100 - dAdjustment
        'End If

        'If 1 = 2 Then
        '    dLineDiscount = 10
        'End If

        Return dLineDiscount

    End Function
    Private Sub UpdateLineFieldsSL(oOrderJS As Jayrock.Json.JsonObject, ByRef oThisLine As Jayrock.Json.JsonObject, sItemCode As String, sLineDescription As String, dQty As Double, dPrice As Double, iQuoteProductID As Integer, sTaxCode As String, sWarehouse As String, dAdjustment As Double, sAnswerText As String, bTaxable As Boolean, dHdrDiscpct As Double, sUniqueID As String, sCartonID As String, sSmartPart As String, sSmartDesc As String, oQuoteHeader As CIS_API.clsQuote, sJC1CISItm As String, oProducListConfig As CIS_API.clsProductListConfig, Optional bAlternate As Boolean = False, Optional bSingleItem As Boolean = False, Optional sProductSpecs As String = "", Optional oContents As CIS_API.clsProductListItem() = Nothing)
        Dim dDiscPct As Double, sEndCust, sPO As String, dtShip As Date, iShippingCode As Integer, dPreTaxAdjTotal, dPreTaxTotal, dMarginRatio, dCalcPrice As Double
        Dim sItemComment As String

        Try

            dMarginRatio = 1.0

            If bSingleItem Then
                oThisLine.Add("U_JC1_SINGLEITEM", "Y")
            Else
                oThisLine.Add("U_JC1_SINGLEITEM", "N")
            End If

            If bPreTaxLineAdj = True Then
                dPreTaxAdjTotal = oQuoteHeader.PreTaxAdjustmentTotal
                dPreTaxTotal = oQuoteHeader.CustomerBasePriceTaxable + oQuoteHeader.CustomerBasePriceNonTaxable
                If dPreTaxAdjTotal <> 0 Then
                    dMarginRatio = (dPreTaxAdjTotal / dPreTaxTotal) + 1
                End If
                'End If
            End If

            dCalcPrice = dMarginRatio * dPrice

            If bAlternate = True Then
                oThisLine.Add("LineType", BoDocLineType.dlt_Alternative.ToString)
            End If

            oThisLine.Add("TaxCode", "")

            oThisLine.Add("ItemCode", sItemCode)
            If IsNothing(sLineDescription) Then
                sLineDescription = ""
            End If


            oThisLine.Add("UnitPrice", dCalcPrice)
            If sTaxCode.Trim <> "" Then
                oThisLine("TaxCode") = sTaxCode
            End If
            oThisLine.Add("Quantity", dQty)
            If sWarehouse.Trim <> "" Then
                oThisLine.Add("WarehouseCode", sWarehouse)
            End If

            If bTaxable = False Then ' oThisLine("TaxCode") = sTaxExemptCode
                If sCompanyCustomized = "ANDERSON" Then
                    If sTaxCode.Trim = "" Then
                        oThisLine("TaxCode") = sTaxExemptCode
                    Else
                        oThisLine("TaxCode") = sTaxCode
                    End If
                Else
                    oThisLine("TaxCode") = sTaxExemptCode
                End If

            Else
                If sTaxCode.Trim = "" Then
                    oThisLine("TaxCode") = sTaxExemptCode
                Else
                    oThisLine("TaxCode") = sTaxCode
                End If
            End If

            If IsNumeric(oOrderJS("TransportationCode")) Then
                iShippingCode = CInt(oOrderJS("TransportationCode"))
                If iShippingCode > 0 Then
                    oThisLine.Add("ShippingMethod", iShippingCode.ToString)
                End If
            End If

            oThisLine.Add("U_JC1_CIS_Id", iQuoteProductID.ToString)
            oThisLine.Add("U_JC1CISItm", sJC1CISItm)

            If IsNothing(sSmartPart) Then
                'do nothing
            ElseIf sSmartPart.Trim = "" Then
                'Do nothing
            Else
                Try
                    oThisLine.Add("U_JC1SMTPT", sSmartPart)
                Catch
                    'Just skip if smartpart does not exist
                End Try
            End If

            If IsNothing(sSmartDesc) Then
                'do nothing
            ElseIf sSmartDesc.Trim = "" Then
                'Do nothing
            Else
                Try
                    oThisLine.Add("U_JC1SMTPTDESC", sSmartDesc)
                    If sCompanyCustomized = "ESPEN" Then
                        oThisLine.Add("U_Enh_Desc", sSmartDesc)
                    End If
                Catch
                    'Just skip if sSmartDesc does not exist
                End Try
            End If

            If IsNothing(sAnswerText) Then
                'do nothing
            Else

                sAnswerText = ""
            End If

            If sCompanyCustomized = "PLASTPRO" Then
                oThisLine.Add("U_JC1Answr", LTrim(sQuestionsAnswersEnc))
            ElseIf sCompanyCustomized = "ANDERSON" Or sCompanyCustomized = "LUXWALL" Or sCompanyCustomized = "PLASTPRO" Then
                oThisLine.Add("U_JC1Answr", LTrim(sAnswerText2))

            Else
                oThisLine.Add("U_JC1Answr", sAnswerText)
            End If


            If UCase(sCompanyCustomized) = "ONRITE" Then


                oThisLine.Add("U_JC1_UniqID", sUniqueID)


                sEndCust = oOrderJS("U_JC1_ShortDesc")
                sPO = oOrderJS("NumAtCard")


                If UCase(sCompanyCustomized) = "ONRITE" Then

                    If sPO.Trim = "CUSTOM" Then
                        oThisLine.Add("ItemDescription", sEndCust)
                    Else
                        oThisLine.Add("ItemDescription", sEndCust & " " & sPO)
                    End If
                Else
                    If sLineDescription.Trim <> "" Then
                        oThisLine.Add("ItemDescription", Left(sLineDescription, 100))
                    End If

                End If

                Try
                    oThisLine.Add("ShipDate", oQuoteHeader.DeliveryDueDate)
                Catch

                End Try

                dDiscPct = dCISHdrDiscountPct

                'newline.UserFields.Fields.Item("U_JC1_Carton").Value = sCartonID
            Else
                dDiscPct = GetLineDiscount(dAdjustment)
            End If

            oThisLine.Add("DiscountPercent", dDiscPct)

            If Not IsNothing(oProducListConfig) Then

                If Not IsNothing(oProducListConfig.SmartPart) Then
                    oThisLine.Add("U_JC1SMTP", oProducListConfig.SmartPart)
                End If

                If Not IsNothing(oProducListConfig.ModelName) Then
                    oThisLine.Add("U_JC1Model", oProducListConfig.ModelName)
                End If

                If Not IsNothing(oProducListConfig.ConfigId) Then
                    oThisLine.Add("U_JC1CfgID", oProducListConfig.ConfigId)
                End If

                If Not IsNothing(oProducListConfig.ItemComment) Then
                    If sCompanyCustomized <> "RAZ" Then
                        sItemComment = CleanCISText(oProducListConfig.ItemComment)
                        'sItemComment = sItemCode
                        oThisLine.Add("U_JC1_CISComment", sItemComment)
                    End If
                End If

            End If

            oThisLine.Add("U_JC1_ProductSpecs", sProductSpecs)

            If sCompanyCustomized = "ESPEN" Then
                oThisLine.Add("U_HotSheetPriceApproval", "-")
            End If


        Catch ex As Exception
            Dim ex1 As New Exception("UpdateLineFieldsSL: " & ex.Message)
            Throw ex1

        End Try

    End Sub
    Private Sub AddOneLineSL(oOrderJS As Jayrock.Json.JsonObject, ByRef newLine As Jayrock.Json.JsonObject, ByRef bFirstLine As Boolean, sItemCode As String, sLineDescription As String, dQty As Double, dPrice As Double, iQuoteProductID As Integer, sTaxCode As String, sWarehouse As String, dAdjustment As Double, sAnswerText As String, bTaxable As Boolean, dDiscountPct As Double, sUniqueID As String, sCartonID As String, sSmartPart As String, oQuoteHeader As CIS_API.clsQuote, sJC1CISItm As String, jsNotInBOM As JsonArray, bAlternate As Boolean, oProducListConfig As CIS_API.clsProductListConfig, Optional sSmartPartDesc As String = "", Optional bSingleItem As Boolean = False, Optional sProductSpecs As String = "", Optional oContents As CIS_API.clsProductListItem() = Nothing)
        Dim DocumentLines As Jayrock.Json.JsonArray, bUpdate As Boolean, sDocentry, sLineID As String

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

            UpdateLineFieldsSL(oOrderJS, newLine, sItemCode, sLineDescription, dQty, dPrice, iQuoteProductID, sTaxCode, sWarehouse, dAdjustment, sAnswerText, bTaxable, dDiscountPct, sUniqueID, sCartonID, sSmartPart, sSmartPartDesc, oQuoteHeader, sJC1CISItm, oProducListConfig, bAlternate, bSingleItem, sProductSpecs)

            bUpdate = False
            If Not IsNothing(oOrderJS("DocEntry")) Then
                sDocentry = oOrderJS("DocEntry").ToString
            End If

            DocumentLines = oOrderJS("DocumentLines")

            If bUpdate Then
                'Add LineNum so PUT will work
                sLineID = DocumentLines.Count.ToString
                newLine.Add("LineNum", sLineID)

            End If

            DocumentLines.Add(newLine)

        Catch ex As Exception

            Dim ex1 As New Exception("Error in AddOneLineSL: " & ex.Message & " " & sItemCode)
            Throw ex

        End Try


    End Sub

    Private Sub InitializeItemContents(ByRef sConfigParent As String, ByRef sConfigItemCode As String, ByRef dConfigLineTotal As Double, ByRef dConfigTotalPrice As Double, ByRef dConfigTotalQty As Double, ByRef oBomContents As CIS_API.clsProductListQuestion(), ByRef sBOMTypeCIS As String)
        Dim oQuestion As New CIS_API.clsProductListQuestion
        'oBomContents(0) is an array of 

        sConfigParent = ""
        sConfigItemCode = ""
        dConfigLineTotal = 0
        dConfigTotalPrice = 0
        dConfigTotalQty = 0
        sBOMTypeCIS = ""

        ReDim arExtraFieldData(0)

        ReDim oBomContents(0)
        oQuestion.Type = CIS_API.ProductListItemType.QUESTION_TYPE
        oBomContents(0) = oQuestion


    End Sub
    Private Sub AddOneTextLineSL(oOrderSL As Jayrock.Json.JsonObject, sText As String)
        Dim newTextLine As Jayrock.Json.JsonObject
        Dim DocumentLines, DocumentSpecialLines As Jayrock.Json.JsonArray, iAfterLine, iAfterLine2 As Integer

        If bAddTextLine = False Then
            Exit Sub
        End If

        newTextLine = New Jayrock.Json.JsonObject
        DocumentSpecialLines = oOrderSL("DocumentSpecialLines")
        DocumentLines = oOrderSL("DocumentLines")

        'iAfterLine = DocumentSpecialLines.Count - 1 '?
        iAfterLine = DocumentLines.Count - 1
        If sCompanyCustomized = "RAZ" Then
            'If iNewTemplateLines <> 0 Then
            iAfterLine = iAfterLine + iTotalTemplateLines - iNewTemplateLines
            If iAfterLine < 0 Then
                iAfterLine = 0
            End If
            'End If
        End If

        newTextLine.Add("AfterLineNumber", iAfterLine)
        newTextLine.Add("LineText", sText)
        newTextLine.Add("LineType", SAPbobsCOM.BoDocSpecialLineType.dslt_Text.ToString)
        'newTextLine.LineNum = oOrderSL.DocumentSpecialLines.Count

        DocumentSpecialLines = oOrderSL("DocumentSpecialLines")

        DocumentSpecialLines.Add(newTextLine)


    End Sub
    Private Sub ExpandItemsSL(oOrderSL As Jayrock.Json.JsonObject, oProducListConfig As CIS_API.clsProductListConfig, ByRef bFirstLine As Boolean, sTaxCode As String, sWarehouse As String, ByRef sFactory As String, oQuoteHeader As CIS_API.clsQuote, oBomContents As CIS_API.clsProductListQuestion())

        Dim dAdjustment, dUprice As Double, i As Integer, sb As StringBuilder
        Dim dt As DataTable
        Dim oCIS_API As CIS_API.CIS_API5, oConfigResponse As CIS_API.clsGetProductListResponse
        '
        Dim oProductList As CIS_API.clsProductList, oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListAggregate As CIS_API.clsProductListPartAggregate
        Dim oProducListCustomPart As CIS_API.clsProductListPartCustom
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProducListQuestionPart As CIS_API.clsProductListPartQuestion, dPrice As Double
        Dim oProductListPartQuestion As CIS_API.clsProductListPartQuestion
        Dim oCAnswerText As CIS_API.CAnswerText
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim sItemCode, s As String, dQuantity As Double
        Dim oProducListConfigContents As CIS_API.clsProductListQuestion()

        If oBomContents Is Nothing Then
            'Question array from unexpanded product list
            oProducListConfigContents = oProducListConfig.Contents
        Else
            oProducListConfigContents = oBomContents
        End If


        Try

            i = 0
            For Each oProductListItem In oProducListConfigContents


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
                GetItemDesc(oCompany, oProductListPartAggregate.ItemName, sFactory, sSalesItem)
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
                    AddOneLineSL(oOrderSL, newline, bFirstLine, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, 1, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, sUniqueID, sCartonID, "", oQuoteHeader, oProductListPartAggregate.ItemName, Nothing, False, Nothing)
                Next
            Else
                'For OnRite only the first line of the quote gets put on the B1 Order. The rest are ommitted
            End If

        Else
            'Regular Handling - all qty on one line
            AddOneLineSL(oOrderSL, newline, bFirstLine, oProductListPartAggregate.ItemName, oProductListPartAggregate.ItemDescription, oProductListPartAggregate.Quantity, oProductListPartAggregate.BaseCost, oProductListPartAggregate.QuoteProductId, sTaxCode, sWarehouse, dAdjustment, "", oProductListPartAggregate.Taxable, dHdrDiscPct, "", "", "", oQuoteHeader, oProductListPartAggregate.ItemName, Nothing, False, Nothing)

        End If

    End Sub
    Public Function GetItemUserField(oCompany As SAPbobsCOM.Company, sItemCode As String, sUserField As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL, sUserFieldValue As String
        Dim sCommand As String, jsObj As JsonObject


        If bServiceLayer Then

            sCommand = "Items('" & sItemCode & "')?$select=" & sUserField
            jsObj = Get_PostJson("GET", sCommand)
            Try
                sUserFieldValue = jsObj(sUserField)
                Return sUserFieldValue
            Catch ex As Exception
                Return ""
            End Try


        Else
            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            sSQL = "select " & sUserField & " from OITM where ""ItemCode"" = '" & sItemCode & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sUserFieldValue = rs.Fields.Item(0).Value
                Return sUserFieldValue

            Else

                Return ""
            End If
        End If


    End Function
    Public Function GetItemDesc(oCompany As SAPbobsCOM.Company, sItemCode As String, ByRef sCardCode As String, ByRef sSalesItem As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL, sItemName As String
        Dim sCommand As String, jsObj As JsonObject

        sSalesItem = ""
        sCardCode = ""
        sItemName = ""

        If bServiceLayer Then

            sCommand = "Items('" & sItemCode & "')?$select=ItemName,Mainsupplier,SalesItem"
            jsObj = Get_PostJson("GET", sCommand)
            Try
                sItemName = jsObj("ItemName")
                sCardCode = jsObj("Mainsupplier")
                sSalesItem = jsObj("SalesItem")
                If sSalesItem = "tYES" Then
                    sSalesItem = "Y"
                Else
                    sSalesItem = "N"
                End If
                Return sItemName
            Catch ex As Exception
                Return ""
            End Try


        Else
            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            sSQL = "select ""ItemName"", ""CardCode"", ""SellItem""  from OITM where ""ItemCode"" = '" & sItemCode & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sCardCode = rs.Fields.Item(1).Value
                sSalesItem = rs.Fields.Item(2).Value
                Return rs.Fields.Item(0).Value

            Else

                Return ""
            End If
        End If


    End Function

    Public Function CreateBOM_Id(oCompany As SAPbobsCOM.Company) As String
        Dim sSQL As String, iSuffix As Integer, rs As SAPbobsCOM.Recordset, sResult, sBOM, sMaxBOM As String
        Dim sFilter, sSelect, sApply As String

        Try

            If bServiceLayer Then

                sResult = GetNextBOMID_SL()
                If sResult.Trim = "" Then
                    sResult = "CBM1000000"
                End If

            Else

                rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)
                'Create 50 Character or less BOM ID.

                If oCompany.DbServerType = BoDataServerTypes.dst_HANADB Then
                    sSQL = "Select ifnull(MAX(""ItemCode""),'CBM1000000') from OITM where length(""ItemCode"") = 10 and (""ItemCode"" > 'CBM1000000') and (""ItemCode"" < 'CBM9999999')"
                Else
                    sSQL = "Select isnull(MAX(""ItemCode""),'CBM1000000') from OITM where len(""ItemCode"") = 10 and (""ItemCode"" > 'CBM1000000') and (""ItemCode"" < 'CBM9999999')"
                End If

                'sSQL = SQLHANA(sSQL, oCompany)
                rs.DoQuery(sSQL)
                sResult = rs.Fields.Item(0).Value

            End If


            iSuffix = sResult.Substring(3)
            iSuffix += 1
            sBOM = "CBM" & iSuffix.ToString
            Return sBOM


        Catch ex As Exception
            Dim ex1 As New Exception("CreateBOM_Id: " & ex.Message)
            Throw ex1

        End Try


    End Function
    Private Class clsHttpInfo

        Public inlinecount As Boolean
        Public skip As Integer
        Public maxrecs As Integer
        Public odatacount As Integer
        Public nextskip As Integer


    End Class
    Public Function GetNextBOMID_SL() As String
        Dim sCommand As String, jsObj, jsItem As JsonObject, jsArr As JsonArray, sItemCode As String

        sCommand = "Items?$filter=startswith(ItemCode, 'CBM')&$select=ItemCode&$orderby=ItemCode desc&$top=1"
        jsObj = Get_PostJson("GET", sCommand)
        jsArr = jsObj("value")
        If jsArr.Count = 0 Then
            sItemCode = ""
        Else
            jsItem = jsArr(0)
            sItemCode = jsItem("ItemCode")
        End If

        Return sItemCode

    End Function
    Public Sub IsItABuyItem(ByRef bBuy As Boolean, sSeries As String)
        Dim rs As SAPbobsCOM.Recordset, sSQL, s, sCommand As String
        Dim jsObj As JsonObject

        Try
            If bVndMkBuy = False Or sSeries = "" Then
                'No change to bBuy
                Exit Sub
            Else
                If bServiceLayer Then
                    'Service Layer
                    sCommand = "/Items('" & sSeries & "')?$select=ProcurementMethod"
                    jsObj = Get_PostJson("GET", sCommand)
                    If IsNothing(jsObj) Then
                        Dim ex As New Exception("Invalid Series: " & sSeries)
                        Throw ex
                    End If
                    If jsObj("ProcurementMethod") = "bom_Buy" Then
                        bBuy = True
                    ElseIf jsObj("ProcurementMethod") = "bom_Make" Then
                        bBuy = False
                    End If

                    Exit Sub
                Else
                    'DIAPI
                    'Get make or buy flag from OITM
                    rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)
                    sSQL = "SELECT T0.""PrcrmntMtd"" FROM OITM T0 WHERE T0.""ItemCode"" = '" & sSeries & "'"
                    rs.DoQuery(sSQL)
                    If rs.RecordCount > 0 Then
                        s = rs.Fields.Item(0).Value
                        If s = "B" Then
                            bBuy = True
                        End If
                    Else
                        Dim ex As New Exception("Series not found: " & sSeries)
                        Throw ex

                    End If
                End If
            End If

        Catch ex As Exception
            Dim ex1 As New Exception("IsItABuyItem: " & ex.Message)
            Throw ex1
        End Try

    End Sub

    Private _clientCertificate As X509Certificate = Nothing
    Public Property ClientCertificate As X509Certificate2
        Get
            Return _clientCertificate
        End Get
        Set(value As X509Certificate2)
            If value Is Nothing Then

                _clientCertificate = X509Certificate.CreateFromCertFile("C:\Download\GitLocal\cis_source1\B1ToCIS_WCF\bin\server.crt")
            Else
                _clientCertificate = value

            End If
        End Set
    End Property

    Private Function GetCertificateByThumbprint(ByVal thumbprint As String) As X509Certificate2
        Dim certificate As X509Certificate2

        For Each name In {StoreName.My, StoreName.Root}

            For Each location In {StoreLocation.CurrentUser, StoreLocation.LocalMachine}
                certificate = FindThumbprintInStore(thumbprint, name, location)

                If certificate IsNot Nothing Then
                    Return certificate
                End If
            Next
        Next

        Throw New Exception(String.Format("The certificate with thumbprint {0} was not found", thumbprint))
    End Function

    Private Function FindThumbprintInStore(ByVal thumbprint As String, ByVal name As StoreName, ByVal location As StoreLocation) As X509Certificate2
        Dim certStore = New X509Store(name, location)
        certStore.Open(OpenFlags.[ReadOnly])
        Dim certCollection = certStore.Certificates.Find(X509FindType.FindByThumbprint, thumbprint, False)
        certStore.Close()

        If certCollection.Count > 0 Then
            Return certCollection(0)
        Else
            Return Nothing
        End If
    End Function
    Private Function ValidateServerCertficate(ByVal sender As Object, ByVal cert As X509Certificate, ByVal chain As X509Chain, ByVal sslPolicyErrors As SslPolicyErrors) As Boolean

        Return True

        'If sslPolicyErrors = sslPolicyErrors.None Then
        '    Return True
        'End If

        'log.DebugFormat("SSL certificate error: {0}", sslPolicyErrors)
        'Dim certMatch As Boolean = False
        'Dim certHash As Byte() = cert.GetCertHash()

        'If certHash.Length = apiCertHash.Length Then
        '    certMatch = True

        '    For idx As Integer = 0 To certHash.Length - 1

        '        If certHash(idx) <> apiCertHash(idx) Then
        '            certMatch = False
        '            Exit For
        '        End If
        '    Next
        'End If

        'Return certMatch


    End Function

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


End Class
