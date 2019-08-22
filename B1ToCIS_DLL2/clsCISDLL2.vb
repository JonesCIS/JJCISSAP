Imports System.Text
Imports System.IO
Imports System.Security.Cryptography
Imports System.Security.Cryptography.X509Certificates
Imports System.Net.Security
Imports System.Collections.Generic
Imports System.Linq
Imports System.Runtime.Serialization
Imports System.ComponentModel
Imports System.Xml
Imports System.Xml.Serialization
Imports System.Collections
Imports System.Diagnostics
Imports System.Data
Imports System.Net
Imports System.Object
Imports System.Web
Imports Jayrock
Imports Jayrock.Json
Imports Jayrock.Json.Conversion
Imports SAPbobsCOM
Public Class clsCISDLL2
    Public strCurrentServiceURL, strB1Session As String
    Public SetCookieStr As String
    Public strCurrentRouteID, sExtKey, strCompanyDB As String
    Private sItemGroup, sBomWhse, ManageSerial, ManageBatch As String
    Private sPriceList, sCostList, sMsrpPriceList
    Private Shared logfile As TextWriterTraceListener
    Public bIncludeQuestion As Boolean
    Public sAnswerSeparator As String
    Public sQASeparator As String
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
    Public oCompany As SAPbobsCOM.Command
    Public bServiceLayer As Boolean
    Public oCIS_API As CIS_API.CIS_API4
    Public oPPSOne As clsPPSOne
    Public Enum PPSTranType
        Material
        Operation
        Header
        Skip
    End Enum
    Public Sub New(_CurrentServiceURL As String, _sExtKey As String)

        strCurrentServiceURL = _CurrentServiceURL
        If strCurrentServiceURL.Trim <> String.Empty Then
            bServiceLayer = True
        Else
            bServiceLayer = False
        End If

        sExtKey = _sExtKey
        oPPSOne = New clsPPSOne(oCompany)


        ServicePointManager.ServerCertificateValidationCallback = New System.Net.Security.RemoteCertificateValidationCallback(AddressOf Me.ValidateServerCertficate)
        '
        ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls Or SecurityProtocolType.Ssl3 Or CType(3072, SecurityProtocolType) Or CType(768, SecurityProtocolType)


        'ClientCertificate = Nothing

    End Sub
    Public Function POST_LogInOut(sMethod As String, strCommandType As String, Optional body As String = Nothing) As Jayrock.Json.JsonObject
        Dim listAdmininfo As ArrayList = New ArrayList(), s As String
        Dim lenBody As Integer = 0, thisSession, strError As String
        Dim responseStream As Stream, streamRdr As StreamReader
        Dim data_in As String, oJsonReturn As Jayrock.Json.JsonObject
        Dim request As HttpWebRequest
        Dim httpResponse As HttpWebResponse
        Dim webResponse As WebResponse, strmBody As System.IO.Stream
        Dim webClient As New WebClient

        If Not IsNothing(body) Then
            lenBody = body.Length
        End If

        Try

            Try
                Dim cmdQuery As Uri = New Uri(strCurrentServiceURL & strCommandType)

                request = DirectCast(WebRequest.Create(cmdQuery), HttpWebRequest)
                request.Method = sMethod
                request.ContentType = "text/plain" '"application/json;odata=minimalmetadata;charset=utf8"
                request.ContentLength = lenBody

                request.Accept = "application/json;odata=minimalmetadata"
                request.KeepAlive = True
                request.ServicePoint.Expect100Continue = False
                request.AllowAutoRedirect = True
                request.Timeout = 10000000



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

                    Dim Headers As System.Net.WebHeaderCollection

                    Headers = httpResponse.Headers
                    SetCookieStr = httpResponse.Headers("Set-Cookie")


                Else  'Logout
                    oJsonReturn = New Jayrock.Json.JsonObject
                    strB1Session = ""
                    SetCookieStr = ""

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
    Public Function GetItemInfo(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal obj As JsonObject)
        Dim dPrice As Double, s, itemcode, cardcode As String, dDate As Date, currency As String, sData As String
        Dim objparameters, objItem As JsonObject, iCount As Integer, objitems As JsonArray, dB1Price As Double
        Dim quoteid, customerid, customernumber, dealeraccount, currencycode, itemid, dealerid, clientid As String, quantity As Double, sQuantity As String
        Dim description, PricelistToUse, sCustomerTaxable As String, dCost As Double, sTaxable, taxable As String, discount, dealerprice As Double
        Dim customdata, ar(), cardcodeToUse As String
        Dim EvalSystem, VATLiable As String, LstEvlPric, AvgPrice As Double, oJsonReturn As Jayrock.Json.JsonObject
        Dim ItemPriceReturnParams As New Jayrock.Json.JsonObject, sB1Currency As String, sb As StringBuilder
        Dim jsBP, jsObj, jsOITM As JsonObject, sCommand As String
        Dim dtstart, dtend, dtdiff As Date
        dtstart = Now

        Try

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

            sCustomerTaxable = "N"
            sCommand = "BusinessPartners('" & cardcode & "')"
            jsBP = Get_PostJson("GET", sCommand)
            If jsBP("VatLiable") = "vLiable" Then
                sCustomerTaxable = "Y"
            End If


            sCommand = "U_JC1_CONFIG('PriceLst')"
            jsObj = Get_PostJson("GET", sCommand)
            sPriceList = jsObj("U_Value")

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


            sB1Currency = GetB1Currency(currency, oCompany)

            sb = New StringBuilder("--batch_36522ad7-fc75-4b56-8c71-56071383e77c")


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
                sCommand = "Items('" & itemid & "')?$select=ItemCode,CostAccountingMethod,VatLiable,AvgStdPrice"
                jsOITM = Get_PostJson("GET", sCommand)

                '"EvalSystem","VATLiable", "LstEvlPric", "AvgPrice"
                sTaxable = GetTaxable(jsOITM("VatLiable"))
                EvalSystem = jsOITM("CostAccountingMethod")

                Dim ItemParamObject = New Jayrock.Json.JsonObject
                Dim ItemParams = New Jayrock.Json.JsonObject

                ItemParams("ItemCode") = itemid
                ItemParams("CardCode") = cardcode
                ItemParams("Date") = dDate.ToString("yyyyMMdd")
                ItemParams("Currency") = sB1Currency
                'ItemPriceParams.UoMEntry = "" 'if different from Inventory UOM and available
                ItemParams("UoMQuantity") = quantity 'This will discount by the quantity/price break if any
                'ItemPriceParams.InventoryQuantity = Quantity this bill cause quantity to be muliplied by price
                ItemParams("PriceList") = "0" 'non-zero price list will overwrite customer default price list
                ItemParamObject("ItemPriceParams") = ItemParams


                ItemPriceReturnParams = Get_PostJson("POST", "CompanyService_GetItemPrice", ItemParamObject.ToString)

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

                    ItemPriceReturnParams = Get_PostJson("POST", "CompanyService_GetItemPrice", ItemParamObject.ToString)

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

                    ItemPriceReturnParams = Get_PostJson("POST", "CompanyService_GetItemPrice", ItemParamObject.ToString)

                    '''sb.AppendLine("POST /B1s/b1s/v1/CompanyService_GetItemPrice")
                    '''sb.AppendLine()
                    '''sb.AppendLine(ItemParamObject.ToString)
                    '''sb.AppendLine()

                    dCost = CDbl(ItemPriceReturnParams("Price").ToString)
                Else
                    'Just use the average or standard in OITM
                    'This is then same lookup again but keeps the data in the return batch consistent.
                    sCommand = "Items('" & itemid & "')?$select=ItemCode,CostAccountingMethod,VatLiable,AvgStdPrice"
                    jsOITM = Get_PostJson("GET", sCommand)
                    dCost = CDbl(jsOITM("AvgStdPrice").ToString)
                End If




                WriteOneItem(w, clientid, itemid, False, quantity, description, dPrice, dCost, sTaxable, dealerprice)



            Next i

            '''sb.AppendLine("--changeset_myChangeset001")
            '''sb.AppendLine("--batch_36522ad7-fc75-4b56-8c71-56071383e77c--")



            'currentOdataService.Get_PostJson("POST", "$batch", '''sb.ToString, "multipart/mixed;boundary=batch_36522ad7-fc75-4b56-8c71-56071383e77c")



            w.WriteEndArray() ' Array of Items

            dtend = Now
            Dim dDiff As Double
            Dim lDiff As Long = dtend.Ticks - dtstart.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            w.WriteMember("seconds")
            w.WriteNumber(dDiff) ' Return the B1 Order Docnum

            w.WriteEndObject() ' results


            Return w.ToString

        Catch ex As Exception
            Throw ex
        End Try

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
    Public Function GetB1Currency(sCurrencyLocale As String, oCompany As SAPbobsCOM.Company) As String
        Dim sCurrency, sCurrName As String, sfilter As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset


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
            Case Else
                sCurrency = "USD"
        End Select

        If sCurrency = "EUR" Then
            sSQL = " Select ""CurrCode"" from OCRN where ""CurrName"" = 'EURO'"
            'rs.DoQuery(sSQL)
            'If rs.RecordCount > 0 Then
            '    sCurrency = rs.Fields.Item(0).Value
            'End If
            sfilter = "Name eq 'EURO'"
            sCurrency = FetchB1Currency(oCompany, sfilter, sSQL, "Euro")  '"Euro"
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
                sCurrency = FetchB1Currency(oCompany, sfilter, sSQL, sCurrName.Trim)
            End If


        End If


        Return sCurrency.Trim


    End Function
    Public Function FetchB1Currency(oCompany As SAPbobsCOM.Company, sFilter As String, sSQL As String, sCurrName As String) As String
        Dim sCurrency As String = ""
        Dim rs As SAPbobsCOM.Recordset, jsObj, jsItem As JsonObject, jsArr As JsonArray, sCommand As String

        Try


            If bServiceLayer = True Then
                'sCurrency = GetCurrencyCode(sFilter, sCurrName)

                sCommand = "Currencies?$filter=" & sFilter
                jsObj = Get_PostJson("GET", sCommand)
                jsArr = jsObj("value")
                jsItem = jsArr(0)
                sCurrency = jsItem("Code")


            Else

                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
                'sSQL = " Select ""CurrCode"" from OCRN where ""CurrName"" = '" & CurrName & "'"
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
    Public Function GetShipToInfo(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal obj As JsonObject) As String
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

            dTaxRate = GetShipToTaxRate(customernumber, shipToName)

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
    Public Function GetShipToTaxRate(CardCode As String, Address As String) As Double
        Dim listCodes As ArrayList = New ArrayList()
        Dim ShipCode, sFilter, s, taxcode As String, response As Object, taxrate As Double = 0
        'Dim bp As BusinessPartner, BPAddress As BPAddress
        Dim jsBPs, jsBP, jsObj, jsAddr As JsonObject, jsBPAddresses As JsonArray, sCommand As String, jsBPArray As JsonArray


        If Not String.IsNullOrEmpty(strB1Session) Then

            Try
                sCommand = "BusinessPartners('" & CardCode & "')"
                jsBP = Get_PostJson("GET", sCommand)


                If IsNothing(jsBP) Then
                    Dim ex As New Exception("BP not found: " & CardCode)
                    Throw ex
                End If

                jsBPAddresses = jsBP("BPAddresses")

                taxcode = String.Empty
                For Each jsAddr In jsBPAddresses
                    If jsAddr("AddressType") = "bo_ShipTo" Then
                        If jsAddr("AddressName") = Address Then
                            taxcode = jsAddr("TaxCode")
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
                    taxrate = CDbl(jsObj("Rate"))
                Catch ex As Exception
                    taxrate = 0
                End Try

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
    Public Function Get_PostJson(sMethod As String, strCommandType As String, Optional body As String = Nothing, Optional ContentType As String = "", Optional iMaxRecs As Integer = 0) As Jayrock.Json.JsonObject
        Dim listAdmininfo As ArrayList = New ArrayList(), s, strError As String
        'Dim interRsltAdmininfo As DataServiceQuery(Of AdminInfo)
        Dim responseStream As Stream, streamRdr As StreamReader
        Dim data_in As String, oJsonReturn As Jayrock.Json.JsonObject
        Dim request As HttpWebRequest
        Dim httpResponse As HttpWebResponse
        Dim webResponse As WebResponse, lenBody As Integer
        Dim dfltContenType As String = "application/json;odata=minimalmetadata;charset=utf8"
        Dim thisSession, thisCompany, sSize, sPrefer As String

        If Not IsNothing(body) Then
            lenBody = body.Length
        End If

        Try

            If Not String.IsNullOrEmpty(strB1Session) Then

                Try
                    Dim strRequstCmd As String = strCurrentServiceURL & strCommandType
                    Dim cmdQuery As Uri = New Uri(strRequstCmd)

                    request = DirectCast(WebRequest.Create(cmdQuery), HttpWebRequest)
                    request.Method = sMethod
                    If ContentType.Trim = String.Empty Then
                        request.ContentType = dfltContenType
                    Else
                        request.ContentType = ContentType
                    End If
                    request.ContentLength = lenBody
                    request.Accept = "application/json;odata=minimalmetadata"
                    request.KeepAlive = True
                    request.ServicePoint.Expect100Continue = False
                    request.AllowAutoRedirect = True

                    request.Timeout = 10000000
                    If iMaxRecs <> 0 Then
                        sSize = "odata.maxpagesize=" & iMaxRecs.ToString
                        sPrefer = CreateHeaderItem("Prefer", sSize)
                        sPrefer = "Prefer:" & sSize
                        request.Headers.Add(sPrefer)
                    End If

                    'thisSession = "CompanyDB=" & strCompanyDB.Trim & ";B1SESSION=" & strB1Session
                    'If Not String.IsNullOrEmpty(strCurrentRouteID) Then
                    '    thisSession += "; " & strCurrentRouteID
                    'End If
                    'request.Headers.Add("Cookie", thisSession)
                    request.Headers.Add("Cookie", SetCookieStr)

                    'Add the body content
                    If Not IsNothing(body) Then
                        Dim requestWriter As New StreamWriter(request.GetRequestStream())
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

                    If dfltContenType = request.ContentType Then
                        Try
                            oJsonReturn = CType(Jayrock.Json.Conversion.JsonConvert.Import(data_in), Jayrock.Json.JsonObject)
                        Catch ex As Exception
                            Dim ex1 As New Exception(" Get_Admininfo - Invalid JSON Data")

                            Throw ex1
                        End Try
                    Else 'multipart/mixed;boundary=batch_36522ad7-fc75-4b56-8c71-56071383e77c
                        'Parse out batch response here
                        Dim ex1 As New Exception(" Get_Admininfo - Parse batch response")

                        Throw ex1

                    End If




                    'webClient.BaseAddress = strCurrentServerURL & "CompanyService_GetAdminInfo"



                    'response = currentServiceContainer.Execute(Of AdminInfo)(cmdQuery, strCommandType, True, queryOptions)
                    'strCurrentSessionGUID = String.Empty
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

                    Catch ex2 As Exception
                        Throw ex 'the original error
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
            s = "Get_PostJson: " & ex.Message & " " & sMethod & " " & strError
            Dim ex1 As New Exception(s)
            Throw ex1
        End Try


    End Function
    Private Function CreateHeaderItem(ByVal strName As String, ByVal strValue As String) As String
        Dim strFormat As String = "{0} : {1}" & vbLf
        Return String.Format(strFormat, strName, strValue)
    End Function
    Public Sub InitConstantsSL()
        'Retrieve the B1 Configurator Setup table.
        Dim listConfigItems, listBatchItems As ArrayList, Code As String, sYN, s, sValue As String, o As Object
        Dim Admininfo As Jayrock.Json.JsonObject
        Dim PathAdmin As Jayrock.Json.JsonObject
        Dim Config, ConfigItem As JsonObject, ConfigItems As JsonArray


        Try

            sGenericItemGroup = ""
            sDfltBrch = ""

            Admininfo = Get_PostJson("POST", "CompanyService_GetAdminInfo")
            sGenericItemGroup = ""
            sDfltBrch = ""

            sYN = Admininfo("EnableBranches")
            bBranchHandling = SetTrueFalse(sYN)
            sDfltBrch = Admininfo("DefaultBranch")
            If sDfltBrch Is Nothing Then
                sDfltBrch = ""
            End If

            PathAdmin = Get_PostJson("POST", "CompanyService_GetPathAdmin")
            sAttachmentPath = PathAdmin("AttachmentsFolderPath")

            Config = Get_PostJson("GET", "U_JC1_CONFIG()", Nothing, "", 100)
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


            SetBatchManagement(sMngSerBt)

            CreateAlState()


        Catch ex As Exception

            Dim ex1 As New Exception("Error in InitContstants: " & ex.Message & " " & ex.StackTrace)

            Throw ex1

        End Try



    End Sub
    Private Sub CreateAlState()
        Dim stateList, oneState As Jayrock.Json.JsonObject, arStateList As Jayrock.Json.JsonArray

        Try
            alState = New ArrayList

            stateList = Get_PostJson("POST", "StatesService_GetStateList")


            arStateList = stateList("StatesParams")
            If arStateList Is Nothing Then
                arStateList = stateList("value")
            End If

            For Each oneState In arStateList
                alState.Add(oneState("Code"))
            Next

        Catch ex As Exception

            Throw ex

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
    Private Function SetTrueFalse(sYN As String) As Boolean

        Dim bBool As Boolean

        If sYN = "Y" Or sYN = "tYES" Or sYN = "1" Then
            bBool = True
        Else
            bBool = False
        End If

        Return bBool

    End Function
    Public Function PlaceOrder(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject, Optional ByVal sTestData As String = "") As String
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
        Dim tMsg As String = " t0", jsBP As JsonObject

        Dim dtstart, dtend, dtdiff As Date
        dtstart = Now




        sCRNL = Chr(13) & Chr(10)
        sTAb = Chr(9)
        sCartonID = ""

        Try



            If bServiceLayer = True And bVndSmtPt = True Then

                Dim ex As New Exception("Vendor Smartpart not supported for HANA Service Layer")
                Throw ex

            End If

            InitConstantsSL()
            sQuoteID = data("quoteid")
            bProdMode = data("prodmode")
            oCIS_API = Init_CIS_API_SL()

            'First Get the Quote data by calling CIS API Web service here. 
            GetCIS_Quote_SL(sQuoteID, oQuoteResponse, oQuotePackage, oQuoteHeader, oQuoteProductList)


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

                    End If

                    If UCase(sCompanyCustomized) = "ONRITE" Then 'update the CISFields

                        If bServiceLayer = False Then
                            ValidateCISCustomer(oQuoteHeader, oOCRD, oCIS_API, jsBP)
                            UpdateOnriteFields(oOrdr, sQuoteID, oCIS_API, oOCRD)
                        End If

                    End If
                    sDocnum = oOrderJS("DocNum").ToString
                    GoTo return_success

                Else
                    Dim ex As New Exception("Order already exists  and not open for Quote: " & sQuoteID)
                    Throw ex
                End If


            End If

            'oCIS_API = ClsB1CIS.GetCIS_Quote(oCompany, sQuoteID, oQuoteResponse, oQuotePackage, oQuoteHeader, oQuoteProductList)


            If UCase(sCompanyCustomized) = "ONRITE" And Not bServiceLayer Then
                oCompany.StartTransaction()
                Trace.WriteLine("Transaction Started: " & Now.ToString("yyyyMMdd:hh-mm:ss"))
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

            'OrdrCommonFields(oQuoteHeader, oOrdr, oOCRD, bQuoteChanged, True, dDiscountPct)
            OrdrCommonFieldsSL(oQuoteHeader, oOrderJS, jsBP, bQuoteChanged, True, dDiscountPct)

            '''OrdrCommonFieldsSL(oQuoteHeader, oOrderSL, bp, bQuoteChanged, True, dDiscountPct)

            sItemCodeCEC = ""
            bFirstLine = True
            sFactory = ""
            sConfigParent = ""

            'Process the lines

            ProcessOrderLinesSL(oQuoteProductList, oOrderJS, sConfigItemCode, dConfigTotalQty, "", "", 0, True, dDiscountPct, oQuoteHeader, jsBP)


            If bServiceLayer Then


                'oOrderSL = currentOdataService.AddNewOrder(oOrderSL)
                sDocnum = AddNewOrder_1(oOrderJS)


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
            dtend = Now
            Dim dDiff As Double
            Dim lDiff As Long = dtend.Ticks - dtstart.Ticks
            dDiff = lDiff / 10000000
            dDiff = Math.Round(dDiff, 2)
            '
            w = New Jayrock.Json.JsonTextWriter
            w.WriteStartObject()
            w.WriteMember("success")
            w.WriteBoolean(True)
            w.WriteMember("results")
            w.WriteStartObject()
            w.WriteMember("orderid")
            w.WriteString(sDocnum) ' Return the B1 Order Docnum
            w.WriteMember("seconds")
            w.WriteNumber(dDiff) ' Return the B1 Order Docnum
            w.WriteEndObject()
            w.WriteEndObject()
            tMsg = " t4"
            Return w.ToString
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

    End Function
    Public Function Init_CIS_API_SL() As CIS_API.CIS_API4
        Dim sYN As String
        Dim Msg As String = ""
        'Dim CISKey, CISUser, CISPwd, CIS_APIUrl As String
        Dim creds As New CIS_API.UserCredentials
        Dim CISUserEncrypted As String, CISPwdEncrypted As String
        'Dim oCompanyService As SAPbobsCOM.CompanyService
        'Dim oPathAdmin As SAPbobsCOM.PathAdmin, sValue As String

        Try

            CISUserEncrypted = Encrypt(CISKey, CISUser)
            CISPwdEncrypted = Encrypt(CISKey, CISPwd)
            creds.userName = CISUserEncrypted
            creds.password = CISPwdEncrypted

            oCIS_API = New CIS_API.CIS_API4
            oCIS_API.Url = CIS_APIUrl
            oCIS_API.UserCredentialsValue = creds


            Return oCIS_API

        Catch ex As Exception
            Dim ex1 As New Exception("Error in Init_CIS_API: " & ex.Message & " " & CIS_APIUrl)
            Throw ex1
        End Try

    End Function


    Public Function GetCIS_Quote_SL(iQuote As Integer, ByRef oQuoteResponse As CIS_API.clsGetQuoteResponse, ByRef oQuotePackage As CIS_API.clsQuotePackage, ByRef oQuoteHeader As CIS_API.clsQuote, ByRef oQuoteProductList As CIS_API.clsProductList) As CIS_API.CIS_API4
        Dim sStr As String
        Dim Msg As String = ""
        'Dim oClientFieldValues() As CIS_API.DictionaryEntry


        'Call the Web Service Here
        Try

            Try
                oQuoteResponse = oCIS_API.GetQuote(iQuote, Nothing)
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



            Catch ex As Exception
                sStr = ex.Message
                Dim ex1 As New Exception(sStr)
                Throw ex1
            End Try


            Return oCIS_API

        Catch ex As Exception
            sStr = ex.Message
            Dim ex1 As New Exception("GetCIS_Quote Error! " & sStr)
            Throw ex1
        End Try



    End Function

    Private Function DoesOrderExist(ByVal QuoteNum As String, ByRef sDocentry As String, ByRef oOrderJS As Jayrock.Json.JsonObject, ByRef oOrdr As SAPbobsCOM.Documents) As Boolean


        Dim rs As SAPbobsCOM.Recordset, sSQL As String
        'Dim oOrdr As SAPbobsCOM.Documents
        oOrderJS = New Jayrock.Json.JsonObject

        sDocentry = ""

        If bServiceLayer = True Then

            Try
                oOrderJS = GetOrderWithQuoteNum(QuoteNum)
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
    Public Function GetOrderWithQuoteNum(ByVal QuoteNum As String) As Jayrock.Json.JsonObject
        Dim oOrderJS, jsObj As Jayrock.Json.JsonObject, jsArr As JsonArray, sCommand As String

        Try

            sCommand = "Orders?$filter=U_JC1_CIS_Num eq '" & QuoteNum.Trim & "'&$select=DocEntry,DocumentStatus,U_JC1_CIS_Id"
            jsObj = Get_PostJson("GET", sCommand)
            jsArr = jsObj("value")
            Try
                oOrderJS = jsArr(0)
            Catch ex As Exception
                oOrderJS = Nothing
            End Try


            Return oOrderJS

        Catch ex As Exception
            Throw ex
        End Try

    End Function
    Private Sub UpdateOrderQuoteID(oOrderJS As Jayrock.Json.JsonObject, oOrdr As SAPbobsCOM.Documents, sQuoteID As String)
        Dim iret, ierr As Integer, serr, s, sCommand, sBody As String, oJson, oBody As Jayrock.Json.JsonObject, iDocentry As Integer, dDocEntry As Double


        If bServiceLayer Then
            'Update B1 Order with QuoteID
            s = oOrderJS("DocEntry").ToString
            iDocentry = CInt(s)

            oBody = New Jayrock.Json.JsonObject
            oBody.Add("U_JC1_CIS_Id", sQuoteID)
            sBody = oBody.ToString

            'sBody = Newtonsoft.Json.JsonConvert.SerializeObject(oBody, Newtonsoft.Json.Formatting.Indented)
            sCommand = "Orders(" & iDocentry.ToString & ")"
            oJson = Get_PostJson("PATCH", sCommand, sBody)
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
    Private Function ValidateCISCustomer(oQuoteHeader As CIS_API.clsQuote, ByRef oOCRD As SAPbobsCOM.BusinessPartners, oCIS_API As CIS_API.CIS_API4, ByRef jsBP As JsonObject) As Boolean
        Dim sCardCode As String, bFound, bFoundShipTo As Boolean, sShipToName As String, i As Integer
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, iRet, iErr As Integer, sErr, sCommand As String
        Dim IDList() As Integer, oDealer As CIS_API.clsDealer, bShiptoFound As Boolean, jsBPAddresses As JsonArray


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

                'Validate the Shipto?
                sShipToName = oQuoteHeader.ShipName.Trim
                bShiptoFound = False
                jsBPAddresses = jsBP("BPAddresses")
                For Each jsAddr In jsBPAddresses
                    If jsAddr("AddressType") = "bo_ShipTo" Then
                        If jsAddr("AddressName") = sShipToName Then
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

                    jsBP = New JsonObject

                    jsBP("CardCode") = oOCRD.CardCode
                    jsBP("ContactPerson") = oOCRD.oOCRD.ContactPerson
                    jsBP("VatLiable") = oOCRD.VatLiable.ToString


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

        UpdateCISFields(sCartonID, sConfirmation, sQuoteID, sEmailFlag.ToString, oCIS_API)

    End Sub
    Public Shared Sub UpdateCISFields(sCartonID As String, sConfirmationNumber As String, sQuoteID As String, sEmailFlag As String, oCIS_API As CIS_API.CIS_API4)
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
    Public Shared Function CISDealerQuery(oCIS_API As CIS_API.CIS_API4, sKey As String, ByRef oDealer As CIS_API.clsDealer, ByRef IDList() As Integer, Optional LocationField As CIS_API.LocationField = CIS_API.LocationField.ACCOUNTNUM) As Boolean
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
    Private Sub OrdrCommonFieldsSL(oQuoteHeader As CIS_API.clsQuote, ByRef oOrderJS As Jayrock.Json.JsonObject, jsBP As JsonObject, ByRef bQuoteChanged As Boolean, bAdd As Boolean, ByRef dDiscountPct As Double)
        Dim oEntry As CIS_API.DictionaryEntry
        Dim sShipType, sTranspCode, sOrderType, sIntlDirect, sCartonID As String, iContactCode As Integer, dDiscountAmt, dOrderTotal As Double
        Dim arBytes As Byte(), sFileName As String, sFullPath, sReceivedDate As String, dtReceived As Date, sCurrency As String
        Dim oClientFieldValues() As CIS_API.DictionaryEntry, oClientFieldValue As CIS_API.DictionaryEntry, sB1_UFieldName As String
        Dim iSlsPerId As Integer, s As String
        Dim DocumentLines, DocumentSpecialLines As Jayrock.Json.JsonArray


        oClientFieldValues = oQuoteHeader.ClientFieldValues

        Try

            oOrderJS = New Jayrock.Json.JsonObject
            oOrderJS.Add("CardCode", jsBP("CardCode"))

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
            oOrderJS.Add("Confirmed", SAPbobsCOM.BoYesNoEnum.tYES.ToString)


            oOrderJS.Add("U_JC1_QNOTES", oQuoteHeader.Notes1) '
            oOrderJS.Add("U_JC1_ShortDesc", Left(oQuoteHeader.ShortDescription, 254))
            oOrderJS.Add("ShipToCode", oQuoteHeader.ShipName)
            'oOrderJS.Add("ShipToCode", oQuoteHeader.ShipCompany)
            oOrderJS.Add("NumAtCard", oQuoteHeader.ReferenceNumber)

            iSlsPerId = -1
            If UCase(sCompanyCustomized) = "RAZ" Or UCase(sCompanyCustomized) = "BOGEN" Then
                'RAZ/Bogen Customization 
                iSlsPerId = GetSalesRep(oQuoteHeader.SalesrepUserId, oCompany)
            Else
                'Handle logic here if CIS passes name instead of CIS User ID
            End If
            oOrderJS.Add("SalesPersonCode", iSlsPerId)

            'Currency
            sCurrency = GetB1Currency(oQuoteHeader.CurrencyLocale, oCompany)
            oOrderJS.Add("DocCurrency", sCurrency)

            'set contact person to default
            iContactCode = GetContactPersonCode(jsBP("CardCode"), jsBP("ContactPerson"), jsBP)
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

                    End Select



                Next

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
    Public Function GetSalesRep(sCISKey As String, oCompany As SAPbobsCOM.Company) As Integer
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, SlpCode As Integer, sSlpName, sCommand As String
        Dim objJson As Jayrock.Json.JsonObject, arJson As Jayrock.Json.JsonArray

        If IsNumeric(sCISKey) Then
            'get the name
            sSlpName = CISUserNameQuery(sCISKey)
            If sSlpName.Trim = "" Then
                Return -1
            Else
                'Get the Sales Rep Name
                If bServiceLayer = True Then

                    sCommand = "SalesPersons()?$filter=SalesEmployeeName eq '" & sSlpName.Trim & "'&$select=SalesEmployeeCode"
                    objJson = Get_PostJson(sCommand, "GET")
                    arJson = objJson("value")
                    If arJson.Count < 1 Then
                        Return -1
                    Else
                        Return CInt(arJson(0))
                    End If


                Else
                    'Get the Sales Rep Name
                    rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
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


    End Function
    Public Function CISUserNameQuery(sCISKey As String) As String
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
    Private Function GetContactPersonCode(sCardCode As String, sContactName As String, Optional jsBP As JsonObject = Nothing) As Integer
        Dim sSQL As String, rs As SAPbobsCOM.Recordset, sErrorMsg As String, iCode As Integer, sName As String
        Dim jsArr As JsonArray, jsItem, jsArrayItem As JsonObject


        Try

            iCode = -1

            If bServiceLayer Then
                If Not IsNothing(jsBP) Then
                    '''!!!This is not working???


                    'jsArr = jsBP("ContactEmployees")
                    'For Each jsItem In jsArr
                    '    If jsItem("Name") = sContactName Then
                    '        iCode = jsItem("InternalCode")
                    '    End If
                    'Next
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
    Public Function GetBusinessShippingCode(sShipname As String) As String
        Dim listCodes As ArrayList = New ArrayList()
        Dim ShipCode As String
        Dim jsObj, jsItem As JsonObject, sCommand As String, jsArr As JsonArray

        Try

            sCommand = "ShippingTypes?$filter=Name eq '" & sShipname.Trim & "'"
            ShipCode = ""

            jsObj = Get_PostJson("GET", sCommand)
            jsArr = jsObj("value")
            If jsArr.Count > 0 Then
                jsItem = jsArr(0)
                ShipCode = jsItem("Code")
            End If

            Return ShipCode

        Catch ex As Exception
            Dim ex1 As New Exception("GetBusinessShippingCode" & ex.Message)
            Throw ex1
        End Try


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
    Private Sub ProcessOrderLinesSL(oQuoteProductList As CIS_API.clsProductList, oOrderJS As Jayrock.Json.JsonObject, ByRef sConfigItemCode As String, ByRef dConfigTotalQty As Double, sTaxCode As String, sWarehouse As String, dAdjustment As Double, bAdd As Boolean, dHdrDiscountPct As Double, oQuoteHeader As CIS_API.clsQuote, jsBP As JsonObject)
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate, bFirstLine As Boolean
        Dim sCartonID, sConfirmation, sConfirmationLine, sConfigParent, sComments As String, dConfigTotalPrice, dConfigLineTotal As Double
        Dim sAnswerText, sLineDescription As String, oProducListConfig As CIS_API.clsProductListConfig, s, sFactory, sSalesItem, sBOM As String
        Dim dPrice, dCost, dTotPrice As Double, oProducListItem As CIS_API.clsProductListItem, bTaxLiable As Boolean
        Dim sOrdType, sQuoteNbr, sUniqueID As String, dQty, dLinePrice As Double, i As Integer, lPrices As List(Of Double)
        Dim oBomContents As CIS_API.clsProductListQuestion(), DescriptionOverwrite As String
        Dim oQuestions As CIS_API.clsProductListQuestion()
        Dim oQuestionPart As CIS_API.clsProductListPartQuestion
        Dim oThisLine As Jayrock.Json.JsonObject, DocumentLines As Jayrock.Json.JsonArray


        Try

            bFirstLine = True
            sFactory = ""
            sConfigParent = ""
            sConfigItemCode = ""
            dConfigTotalQty = 0
            s = ""
            i = 0


            ValidateShipTo(oOrderJS("CardCode"), oOrderJS("ShipToCode"), sTaxCode, bTaxLiable, jsBP)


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
                                        sBOM = GetOrCreateBOM_API(oProducListConfig, Nothing, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, 1, DescriptionOverwrite)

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
                                    'Dim oQuestion As New CIS_API.clsProductListQuestion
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

                                sBOM = GetOrCreateBOM_API(oProducListConfig, Nothing, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId, DescriptionOverwrite)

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
                    ' ''Dim oQuestion As New CIS_API.clsProductListQuestion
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


                If bFound Then
                    sTaxCode = ShipAddress("TaxCode").Trim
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
    Private Sub CreateNewBomAndAddToOrderSL(ByRef sBOM As String, oProducListConfig As CIS_API.clsProductListConfig, oContents As CIS_API.clsProductListQuestion(), _
                                      ByRef dTotPrice As Double, ByRef dCost As Double, ByRef sLineDescription As String, lPrices As List(Of Double), oQuoteHeader As CIS_API.clsQuote, _
                                      oOrderJS As Jayrock.Json.JsonObject, ByRef bFirstLine As Boolean, sTaxCode As String)
        Dim thisLine As Jayrock.Json.JsonObject, sAnswerText, DescriptionOverwrite As String


        sBOM = GetOrCreateBOM_API(oProducListConfig, oContents, dTotPrice, dCost, sAnswerText, oCompany, sItemGroup, sBomWhse, ManageSerial, ManageBatch, bIntegration, sIntegration, sBomType, True, bIncludeQuestion, sAnswerSeparator, sPlanningSystem, lPrices, oQuoteHeader.DealerId, DescriptionOverwrite)

        AddOneLineSL(oOrderJS, thisLine, bFirstLine, sBOM, sLineDescription, oProducListConfig.Quantity, dTotPrice, oProducListConfig.QuoteProductId, sTaxCode, "", 100, sAnswerText, bBomTaxable, 0, "", "", oProducListConfig.SmartPart, oQuoteHeader)


    End Sub
    Public Function GetOrCreateBOM_API(oProducListConfig As CIS_API.clsProductListConfig, oBomContents As CIS_API.clsProductListQuestion(), ByRef dTotPrice As Double, ByRef dTotCost As Double, ByRef sAnswerText As String, oCompany As SAPbobsCOM.Company, sItemGroup As String, sBomWhse As String, ManageSerial As String, ManageBatch As String, bIntegration As Boolean, sIntegration As String, sBomType As String, bQuoteBuilder As Boolean, bIncludeQuestion As Boolean, sAnswerSeparator As String, sPlanningSystem As String, ByRef lPrices As List(Of Double), iDealerId As Integer, ByRef DescriptionOverwrite As String) As String
        Dim oProductListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim oProductListPartQuestion As CIS_API.clsProductListPartQuestion
        Dim oCAnswerText As CIS_API.CAnswerText
        Dim OneExtraField As CIS_API.T_FIELDDATA, sFieldName As String, sFieldValue As String
        Dim iFieldValue As Integer, dFieldValue As Double
        Dim ePPSTrantype As PPSTranType
        Dim i, j, iSuffix As Integer, s, sMsg As String
        Dim sJC1BOM As String, sSeg, sLineSeg As String, dPrice, dCost, dQty, dLineTot As Double
        Dim sSQL, sBOM, sResult As String, rs As SAPbobsCOM.Recordset
        Dim iErr, iRet As Integer, serr, description As String
        'Dim oItem As SAPbobsCOM.Items
        Dim sDescription, sSmartPartItemCode As String
        Dim CRLF As String, bCreate, bFound As Boolean
        Dim ar() As String
        Dim oProducListConfigContents() As CIS_API.clsProductListQuestion
        Dim oQuestion As New CIS_API.clsProductListQuestion
        Dim oQuestions() As CIS_API.clsProductListQuestion
        Dim bBomFound, bBomExists As Boolean
        CRLF = Chr(13) & Chr(10)


        If oBomContents Is Nothing Then
            'Question array from unexpanded product list
            oProducListConfigContents = oProducListConfig.Contents
        Else
            oProducListConfigContents = oBomContents
        End If


        'Loop through the "Contents" of the productlist to get the items in the BOM
        'If the item is a question get the Question contents.


        Try

            If bServiceLayer = False Then
                rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
            End If

            sJC1BOM = ""
            sSeg = ""

            i = 0
            dTotPrice = 0.0
            DescriptionOverwrite = ""

            lPrices = New List(Of Double)
            For Each oProductListItem In oProducListConfigContents 'oProducListConfig.Contents 'oContents

                i = i + 1
                j = 0

                Select Case oProductListItem.Type

                    Case CIS_API.ProductListItemType.QUESTION_TYPE

                        oProductListQuestion = oProductListItem
                        For Each oProductListItem2 In oProductListQuestion.Contents 'the item list for this question 
                            If oProductListItem2 Is Nothing Then
                                GoTo next_item
                            End If

                            j = j + 1
                            sLineSeg = ""

                            Select Case oProductListItem2.Type

                                Case CIS_API.ProductListItemType.AGGREGATE_TYPE
                                    sFieldName = ""

                                    oProductListPartAggregate = oProductListItem2

                                    'Determine if this is a material or operation

                                    ePPSTrantype = PPSTranType.Skip

                                    If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Item Then
                                        ePPSTrantype = PPSTranType.Material
                                    Else
                                        'segments not used in standard B1 yet
                                        'If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Segment Then
                                        '    ePPSTrantype = PPSTranType.Operation
                                        'End If
                                        If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Stage Or oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Resource Then
                                            sSeg = ";ItemId:" & oProductListPartAggregate.ItemName.Trim
                                            sJC1BOM &= sSeg
                                            sSeg = ";Quantity:" & oProductListPartAggregate.Quantity.ToString
                                            sJC1BOM &= sSeg
                                        End If
                                    End If

                                    If ePPSTrantype = PPSTranType.Material Then 'material

                                        sSeg = ";ItemId:" & oProductListPartAggregate.ItemName.Trim
                                        sJC1BOM &= sSeg
                                        sSeg = ";Quantity:" & oProductListPartAggregate.Quantity.ToString
                                        sJC1BOM &= sSeg

                                        dQty = oProductListPartAggregate.Quantity

                                        If bQuoteBuilder Then 'Quotebuilder

                                            dPrice = oProductListPartAggregate.BaseCost

                                            If iDealerId <> 1 Then
                                                For Each OneExtraField In oProductListPartAggregate.ExtraFieldData
                                                    sFieldName = OneExtraField.Name
                                                    sFieldValue = OneExtraField.Value
                                                    If sFieldName = "dealerprice" Then
                                                        dPrice = sFieldValue
                                                    End If
                                                Next
                                            End If


                                            dLineTot = dPrice * dQty
                                            dTotPrice = dTotPrice + dLineTot

                                        Else 'Configurator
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

                                    End If

                                Case CIS_API.ProductListItemType.QUESTIONPART_TYPE

                                    oProductListPartQuestion = oProductListItem2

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

                                        sAnswerText = " " & sAnswerText & oCAnswerText.Description & sAnswerSeparator & " "

                                    Next

                                    sAnswerText = sAnswerText & CRLF

                            End Select

                            sFieldName = ""

next_item:
                        Next

                End Select

            Next


            If bBOMSmtPt = True Then
                If 1 = 2 Then
                    sSmartPartItemCode = "CBM1000002"
                    sBOM = "CBM1000008"
                    sJC1BOM = "ItemId:Z300;Quantity:1;ItemId:Z405;Quantity:1;ItemId:Z506T;Quantity:1;ItemId:Z7MFX12;Quantity:1"
                End If

                If bVndSmtPt Then
                    sSmartPartItemCode = ""
                    ar = oProducListConfig.SmartPart.Trim.Split("-")
                    For i = 0 To ar.Length - 1
                        If ar(i) <> "$" Then
                            If i > 0 Then
                                sSmartPartItemCode = sSmartPartItemCode & "-"
                            End If
                            sSmartPartItemCode = sSmartPartItemCode & ar(i)
                        End If
                    Next
                    ''''

                    bBomFound = GetItemByItemCode(oCompany, sSmartPartItemCode.Trim, sBOM)
                Else
                    bBomFound = GetItemByItemCode(oCompany, oProducListConfig.SmartPart.Trim, sBOM)
                End If
            Else
                bBomFound = GetItemByJC1BOM(oCompany, sJC1BOM, sBOM)
            End If


            If bBomFound = True Then

                If bBOMSmtPt = True Then
                    'Check if the product list has changed
                    If bVndSmtPt Then
                        CheckSmartPartProductList(sSmartPartItemCode.Trim, sJC1BOM, oCompany, oProducListConfig, oProducListConfigContents, bIntegration, sIntegration, sBomType)
                    Else
                        CheckSmartPartProductList(oProducListConfig.SmartPart.Trim, sJC1BOM, oCompany, oProducListConfig, oProducListConfigContents, bIntegration, sIntegration, sBomType)
                    End If

                End If
                bCreate = False
            Else 'not found
                bCreate = True
            End If
            '
            If bVndSmtPt Then
                'Do nothing - not a B1 BOM - not supported for Service Layer
                sBOM = oProducListConfig.SmartPart.Trim
                sDescription = oProducListConfig.ModelName & " - " & sBOM
                sItemGroup = GetGroupFromSmartPart(oCompany, oProducListConfig.ModelName, sSmartPartItemCode)
                If bCreate = True Then
                    CreateBOM_OITM(oCompany, sSmartPartItemCode.Trim, sBOM, sDescription, sItemGroup, sPlanningSystem, ManageSerial, ManageBatch, sJC1BOM, bIntegration, sIntegration, sBomType, sBomWhse)
                End If

            ElseIf bCreate = False Then
                'BOM could exist but if not then create it
                'sSQL = "select * from oitt where  Code = '" & sBOM & "'"

                ''''Not sure this section would ever be executed

                If bServiceLayer Then
                    bBomExists = True
                    s = "ProductTrees('" & sBOM & "')?$select=TreeCode"
                    Dim jso As JsonObject = Get_PostJson("GET", s)
                    Try
                        Dim sTreeCode As String = jso("TreeCode")
                    Catch ex As Exception
                        bBomExists = False
                    End Try
                Else
                    sSQL = "select * from oitt where  ""Code"" = '" & sBOM & "'"
                    rs.DoQuery(sSQL)

                    If rs.RecordCount > 0 Then
                        bBomExists = True
                    End If
                End If

                If bBomExists = False Then
                    CreateBOM(oProducListConfig, oProducListConfigContents, sBOM, oCompany, bIntegration, sIntegration, sBomType)
                End If

            Else
                If bBOMSmtPt = True Then
                    sBOM = oProducListConfig.SmartPart.Trim
                    If sBOM.Trim = "" Then
                        sMsg = "Smart Part Item Number Blank in Configuration! " & sBOM
                        Dim ex1 As New Exception("GetOrCreateBOM_API: " & sMsg & " " & sFieldName)
                        Throw ex1
                    End If
                    If sBOM.Length > 50 Then
                        'too long to be an ItemCode
                        sMsg = "Smart Part Item Code too long. Must be <= 50.  " & sBOM
                        Dim ex1 As New Exception("GetOrCreateBOM_API: " & sMsg & " " & sFieldName)
                        Throw ex1
                    End If
                Else
                    'Create 50 Character or less BOM ID.

                    sBOM = CreateBOM_Id(oCompany)

                End If


                'Create the BOM item
                'If DescriptionOverwrite = "" And bBomAnsDesc = False Then
                '    sDescription = oProducListConfig.ModelName & " - " & sBOM
                'Else
                '    sDescription = sAnswerText
                'End If

                sDescription = oProducListConfig.ModelName & " - " & sBOM

                CreateBOM_OITM(oCompany, sBOM, oProducListConfig.SmartPart, sDescription, sItemGroup, sPlanningSystem, ManageSerial, ManageBatch, sJC1BOM, bIntegration, sIntegration, sBomType, sBomWhse)

                'Create the BOM
                CreateBOM(oProducListConfig, oProducListConfigContents, sBOM, oCompany, bIntegration, sIntegration, sBomType)
            End If

            If bVndSmtPt Then
                Return sSmartPartItemCode
            Else
                Return sBOM
            End If



        Catch ex As Exception
            sMsg = "GetOrCreateBOM_API: " & ex.Message & " "
            Trace.WriteLine(sMsg)
            Trace.WriteLine("Stacktrace: " & ex.StackTrace)
            Trace.Flush()
            Dim ex1 As New Exception(sMsg & " " & sFieldName)
            Throw ex1

        End Try


    End Function
    Public Function GetItemByItemCode(oCompany As SAPbobsCOM.Company, sItemCode As String, ByRef sBOM As String) As Boolean
        Dim sSQL, sResult As String, rs As SAPbobsCOM.Recordset, sCommand As String

        If bServiceLayer = True Then

            Dim jsItem As JsonObject
            sCommand = "Items('" & sItemCode & "')?$select=ItemCode"
            jsItem = Get_PostJson("GET", sCommand)
            Try
                sBOM = jsItem("ItemCode")
                Return True
            Catch ex As Exception
                sBOM = ""
                Return False
            End Try

        Else
            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            sSQL = "Select ""ItemCode"", ""U_JC1BOM"" from OITM where ""ItemCode"" = '" & sItemCode.Trim & "'"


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
    End Function
    Public Function GetItemByJC1BOM(oCompany As SAPbobsCOM.Company, sJC1BOM As String, ByRef sBOM As String, Optional sItemCode As String = "") As Boolean
        Dim sSQL As String, rs As SAPbobsCOM.Recordset


        If bServiceLayer = True Then
            Dim sCommand As String, jsObj, jsItem As JsonObject, jsItems As JsonArray

            'Items?$select=ItemCode&$filter=startswith(U_JC1BOM,';ItemId:A00004;Quantity:1') and ItemCode eq 'CBM1000001'

            sCommand = "Items?$select=ItemCode&$filter=startswith(U_JC1BOM,'" & sJC1BOM.Trim & "')"
            If sItemCode.Trim <> "" Then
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
            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            sSQL = "Select ""ItemCode"", ""U_JC1BOM"" from OITM where cast(""U_JC1BOM"" as nvarchar(4000)) = cast('" & sJC1BOM & "' as nvarchar(4000)) "
            If sItemCode.Trim <> "" Then

                sSQL &= " and  ""ItemCode"" = '" & sItemCode.Trim & "'"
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
    End Function
    Private Sub CheckSmartPartProductList(sItemCode As String, sJC1BOM As String, oCompany As SAPbobsCOM.Company, oProducListConfig As CIS_API.clsProductListConfig, oContents As CIS_API.clsProductListQuestion(), bIntegration As Boolean, sIntegration As String, sBOMType As String)
        Dim sSQL, sJC1BOMNew As String, rs As SAPbobsCOM.Recordset, sBOM
        Dim iRet, ierr As Integer, sErr As String, bFound As Boolean, i As Integer
        Dim bBOM_OK As Boolean, sBody As String
        Dim oOITM As SAPbobsCOM.Items, oBOM As SAPbobsCOM.ProductTrees
        Dim jsItem, jsBOM, ProductTreeStage As JsonObject, ProductTreeStages, ProductTreeLines As JsonArray



        Try
            If sBOMType = "None" Then
                Exit Sub
            End If

            bBOM_OK = GetItemByJC1BOM(oCompany, sJC1BOM, sBOM, sItemCode)
            If bBOM_OK Then
                Exit Sub
            End If



            sJC1BOMNew = ""

            jsBOM = GetOneBOM(oCompany, sItemCode, oBOM)

            HandleBOMItemsSL(jsBOM, oProducListConfig, oContents, bIntegration, sIntegration, oCompany)

            Dim ProductTreeLine As JsonObject
            Dim sSeg As String

            'Re-calc JC1BOM
            ProductTreeLines = jsBOM("ProductTreeLines")
            For Each ProductTreeLine In ProductTreeLines
                If ProductTreeLine("ItemType") = ProductionItemType.pit_Item.ToString Then
                    sSeg = ";ItemId:" & ProductTreeLine("ItemCode").Trim
                    sJC1BOMNew &= sSeg
                    sSeg = ";Quantity:" & ProductTreeLine("Quantity").ToString
                    sJC1BOMNew &= sSeg
                End If
            Next


            '
            If bServiceLayer Then

                'PUT the new BOM for overwrite
                Dim oJson As JsonObject
                oJson = Get_PostJson("PUT", "ProductTrees('CBM1000001'", jsBOM.ToString)


            Else

                ''''Copy the lines to the Bom
                ProductTreeStages = jsBOM("ProductTreeStages")
                For Each ProductTreeStage In ProductTreeStages

                    oBOM.Stages.Add()
                    oBOM.Stages.SetCurrentLine(ProductTreeStages.Count - 1)
                    oBOM.Stages.StageEntry = ProductTreeStage("StageEntry")

                Next

                ProductTreeLines = jsBOM("ProductTreeLines")
                For Each ProductTreeLine In ProductTreeLines


                    If ProductTreeLine("ItemType") = ProductionItemType.pit_Item.ToString Then

                        oBOM.Items.Add()
                        oBOM.Items.SetCurrentLine(oBOM.Items.Count - 1)
                        oBOM.Items.ItemCode = ProductTreeLine("ItemCode")
                        oBOM.Items.Quantity = ProductTreeLine("Quantity")
                        oBOM.Items.StageID = ProductTreeLine("StageID")
                        oBOM.Items.ItemType = ProductionItemType.pit_Item

                    ElseIf ProductTreeLine("ItemType") = ProductionItemType.pit_Resource.ToString Then

                        oBOM.Items.Add()
                        oBOM.Items.SetCurrentLine(oBOM.Items.Count - 1)
                        oBOM.Items.ItemCode = ProductTreeLine("ItemCode")
                        oBOM.Items.Quantity = ProductTreeLine("Quantity")
                        oBOM.Items.StageID = ProductTreeLine("StageID")
                        oBOM.Items.ItemType = ProductionItemType.pit_Resource

                    ElseIf ProductTreeLine("ItemType") = ProductionItemType.pit_Text.ToString Then

                        oBOM.Items.Add()
                        oBOM.Items.SetCurrentLine(oBOM.Items.Count - 1)
                        oBOM.Items.ItemType = ProductionItemType.pit_Text
                        oBOM.Items.LineText = ProductTreeLine("LineText")

                    End If

                Next


                'Update the BOM
                iRet = oBOM.Update
                If iRet <> 0 Then
                    oCompany.GetLastError(ierr, sErr)
                    Dim ex As New Exception(sErr)
                    Throw ex
                End If

                bFound = oOITM.GetByKey(sItemCode.Trim)
                If bFound = False Then
                    Dim ex As New Exception(" Item Not Found: " & sItemCode.Trim & " ")
                    Throw ex
                End If

                'Update the Item
                oOITM.UserFields.Fields.Item("U_JC1BOM").Value = sJC1BOMNew.Trim
                iRet = oOITM.Update
                If iRet <> 0 Then
                    oCompany.GetLastError(ierr, sErr)
                    Dim ex As New Exception(sErr)
                    Throw ex
                End If

            End If



        Catch ex As Exception
            Dim ex1 As New Exception("Error in CheckSmartPartProductList: " & ex.Message)
            Throw ex1

        End Try

    End Sub
    Public Function GetOneBOM(oCompany As SAPbobsCOM.Company, sBOM As String, ByRef oBOM As SAPbobsCOM.ProductTrees) As JsonObject
        Dim oOITM As SAPbobsCOM.Items, rs As SAPbobsCOM.Recordset
        Dim jsBOM As Jayrock.Json.JsonObject, bFound As Boolean, sCommand, sTreeCode As String


        If bServiceLayer = True Then
            'oBOM_SL = currentOdataService.GetOneBOM(sBOM, "TreeCode,ProductTreeLines,ProductTreeStages") '"TreeCode, ProductTreeLines"
            'oBOM_SL.ProductTreeStages = New System.Collections.ObjectModel.ObservableCollection(Of B1ServiceLayer_1.SAPB1.ProductTreeStage)
            'oBOM_SL.ProductTreeLines = New System.Collections.ObjectModel.ObservableCollection(Of B1ServiceLayer_1.SAPB1.ProductTreeLine)

            'ProductTrees('CBM1000001')?$select=TreeCode,ProductTreeLines
            sCommand = "ProductTrees('" & sBOM & "')?$select=TreeCode,ProductTreeLines,ProductTreeStages"
            jsBOM = Get_PostJson("GET", sCommand)
            Try
                sTreeCode = jsBOM("TreeCode")
            Catch ex As Exception
                Dim ex1 As New Exception(" BOM Not Found: " & sBOM.Trim & " ")
                Throw ex1
            End Try

        Else
            oBOM = oCompany.GetBusinessObject(BoObjectTypes.oProductTrees)
            oOITM = oCompany.GetBusinessObject(BoObjectTypes.oItems)
            rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)

            '' Get The BOM and clear the items
            bFound = oBOM.GetByKey(sBOM.Trim)
            If bFound = False Then
                Dim ex As New Exception(" BOM Not Found: " & sBOM.Trim & " ")
                Throw ex
            End If
            For i = 0 To oBOM.Items.Count - 1
                oBOM.Items.SetCurrentLine(0)
                oBOM.Items.Delete()
            Next

            jsBOM = New JsonObject
            jsBOM.Add("TreeCode", oBOM.TreeCode)
            jsBOM.Add("ProductDescription", oBOM.ProductDescription)
            'Other fields as needed
        End If

        Return jsBOM


    End Function
    Public Sub HandleBOMItemsSL(ByRef jsBOM As JsonObject, oProducListConfig As CIS_API.clsProductListConfig, oContents As CIS_API.clsProductListQuestion(), bIntegration As Boolean, sIntegration As String, oCompany As SAPbobsCOM.Company)
        Dim bOK As Boolean, iRet, iErr, i As Integer, sErr, spartnumber As String
        Dim bFirst, bFirstStage As Boolean, smsg As String
        Dim oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim sItemCode, sCategory, s As String, dQuantity As Double
        Dim oProductListItem As CIS_API.clsProductListItem, sItemType As String, n, iStage, iStageEntry As Integer
        Dim ProductTreeStage As JsonObject, ProductTreeStages As JsonArray
        Dim ProductTreeLine, jsObj As JsonObject, ProductTreeLines As JsonArray
        Dim oProducListConfigContents() As CIS_API.clsProductListQuestion
        Dim oQuestion As New CIS_API.clsProductListQuestion
        Dim oQuestions() As CIS_API.clsProductListQuestion

        bFirst = True
        bFirstStage = True
        iStage = 0

        Try
            ProductTreeLines = jsBOM("ProductTreeLines")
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
            If ProductTreeStage Is Nothing Then
                ProductTreeStages = New JsonArray
                jsBOM.Add("ProductTreeStages", ProductTreeStages)
            End If
        Catch ex As Exception
            ProductTreeStages = New JsonArray
            jsBOM.Add("ProductTreeStages", ProductTreeStages)
        End Try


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
                                sItemCode = oProductListPartAggregate.ItemName
                                dQuantity = oProductListPartAggregate.Quantity

                                sCategory = oProductListPartAggregate.Category

                                Try


                                    If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Stage Then
                                        iStageEntry = GetStageEntry(sItemCode, oCompany)


                                        ProductTreeStage = New JsonObject
                                        ProductTreeStage.Add("StageEntry", iStageEntry.ToString)
                                        ProductTreeStages = jsBOM("ProductTreeStage")
                                        ProductTreeStages.Add(ProductTreeStage)


                                        iStage += 1


                                    ElseIf oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Item Then

                                        If dQuantity = 0 Then
                                            GoTo Next_BOM_Item
                                        End If

                                        If sItemCode.Trim <> "" Then
                                            ProductTreeLine = New JsonObject
                                            ProductTreeLine("ItemCode") = sItemCode.Trim
                                            ProductTreeLine("Quantity") = CStr(dQuantity)
                                            If bIntegration = True Then
                                                If sIntegration = "ProductionOne" Then
                                                    ProductTreeLine("U_NBS_MatlQty") = CStr(dQuantity)
                                                End If
                                            End If
                                            If iStage <> 0 Then
                                                ProductTreeLine("StageID") = iStage.ToString
                                            End If
                                            ProductTreeLine("PriceList") = -2
                                            If sCategory.Trim = "B1_Resources" Then 'This is for backwards compatibility - some customers may still be using this.
                                                ProductTreeLine("ItemType") = ProductionItemType.pit_Resource.ToString
                                            Else
                                                ProductTreeLine("ItemType") = ProductionItemType.pit_Item.ToString
                                            End If

                                            ProductTreeLines = jsBOM("ProductTreeLines")
                                            ProductTreeLines.Add(ProductTreeLine)

                                        End If


                                    ElseIf oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Resource Then

                                        If sItemCode.Trim <> "" Then




                                            ProductTreeLine = New JsonObject

                                            ProductTreeLine("ItemCode") = sItemCode
                                            ProductTreeLine("ItemType") = ProductionItemType.pit_Resource.ToString
                                            ProductTreeLine("Quantity") = CStr(dQuantity)
                                            If iStage <> 0 Then
                                                ProductTreeLine("StageID") = iStage.ToString
                                            End If
                                            ProductTreeLines = jsBOM("ProductTreeLines")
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
                                    Else
                                        GoTo Next_BOM_Item
                                    End If


                                Catch ex As Exception
                                    s = ex.Message
                                    Throw ex
                                End Try


                        End Select
Next_Bom_Item:

                    Next


            End Select

        Next





    End Sub
    Public Function GetStageEntry(sCode As String, oCompany As SAPbobsCOM.Company) As Integer
        Dim iStageEntry As Integer, sCommand As String, jsObj As JsonObject, s As String

        If bServiceLayer = True Then
            'RouteStages()?$select=InternalNumber&$filter=Code eq 'Stage2'
            sCommand = "RouteStages()?$select=InternalNumber&$filter=Code eq '" & sCode & "'"
            jsObj = Get_PostJson("GET", sCommand)
            Try
                s = jsObj("InternalNumber")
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
    Public Sub CreateBOM_OITM(oCompany As SAPbobsCOM.Company, sItemCode As String, sSmartPart As String, sDescription As String, sItemGroup As String, sPlanningSystem As String, _
                         ManageSerial As SAPbobsCOM.BoYesNoEnum, ManageBatch As SAPbobsCOM.BoYesNoEnum, sJC1BOM As String, bIntegration As Boolean, sIntegration As String, sBOMType As String, sBOMWhse As String)
        Dim jsOITM As JsonObject

        'Create the BOM item

        If bServiceLayer Then

            jsOITM = New JsonObject
            jsOITM("ItemCode") = sItemCode
            'Create the BOM item

            If IsNumeric(sItemGroup) Then
                jsOITM("ItemsGroupCode") = sItemGroup
            End If

            'description = oProducListConfig.ModelName & " - " & sItem as string
            jsOITM("ItemName") = sDescription
            jsOITM("ProcurementMethod") = SAPbobsCOM.BoProcurementMethod.bom_Make.ToString
            If sPlanningSystem.Trim = "0" Then
                jsOITM("PlanningSystem") = SAPbobsCOM.BoPlanningSystem.bop_MRP.ToString
            Else
                jsOITM("PlanningSystem") = SAPbobsCOM.BoPlanningSystem.bop_None.ToString
            End If
            'sPlanningSystem.Trim
            jsOITM("ManageSerialNumbers") = ManageSerial
            jsOITM("ManageBatchNumbers") = ManageBatch
            jsOITM("U_JC1BOM") = sJC1BOM
            jsOITM("U_JC1Synch") = "N"
            jsOITM("U_JC1SMTPT") = sSmartPart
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
            jsOITM("InventoryUOM") = "EA"
            jsOITM("PurchaseUnit") = "EA"
            jsOITM("SalesUnit") = "EA"
            If sBOMWhse.Trim <> "" Then
                jsOITM("DefaultWarehouse") = sBOMWhse
            End If
            jsOITM("SalesItem") = BoYesNoEnum.tYES.ToString
            jsOITM("ManageSerialNumbers") = BoYesNoEnum.tNO.ToString
            jsOITM("ManageBatchNumbers") = BoYesNoEnum.tNO.ToString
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
                    jsOITM("PurchaseItem") = BoYesNoEnum.tNO.ToString
            End Select

            jsOITM("PurchaseItem") = BoYesNoEnum.tNO.ToString
            If bIntegration And sIntegration = "PPSONE" Then
                jsOITM("PurchaseItem") = BoYesNoEnum.tYES.ToString
            End If

            If UCase(sCompanyCustomized) = "VISION33" Then
                jsOITM("WarrantyTemplate") = "Bronze Warranty"
                jsOITM("PurchaseItem") = BoYesNoEnum.tYES.ToString
            End If


            Try
                Get_PostJson("POST", "Items", jsOITM.ToString)
            Catch ex As Exception
                Dim ex1 As New Exception("CreateBOM_OITM " & ex.Message & " " & ex.StackTrace)
                Throw ex1
            End Try

        Else
            Dim oItem As SAPbobsCOM.Items, iRet, iErr As Integer, sErr As String

            oItem = oCompany.GetBusinessObject(BoObjectTypes.oItems)
            oItem.ItemCode = sItemCode
            If IsNumeric(sItemGroup) Then
                oItem.ItemsGroupCode = sItemGroup
            End If

            'description = oProducListConfig.ModelName & " - " & sItem as string
            oItem.ItemName = sDescription
            oItem.ProcurementMethod = SAPbobsCOM.BoProcurementMethod.bom_Make
            oItem.PlanningSystem = sPlanningSystem.Trim
            oItem.ManageSerialNumbers = ManageSerial
            oItem.ManageBatchNumbers = ManageBatch
            oItem.UserFields.Fields.Item("U_JC1BOM").Value = sJC1BOM
            oItem.UserFields.Fields.Item("U_JC1Synch").Value = "N"
            oItem.UserFields.Fields.Item("U_JC1SMTPT").Value = sSmartPart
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

            'oItem.
            oItem.InventoryUOM = "EA"
            oItem.PurchaseUnit = "EA"
            oItem.SalesUnit = "EA"
            If sBOMWhse.Trim <> "" Then
                oItem.DefaultWarehouse = sBOMWhse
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

            If bIntegration And sIntegration = "PPSONE" Then
                oItem.PurchaseItem = BoYesNoEnum.tYES
            End If

            If UCase(sCompanyCustomized) = "VISION33" Then
                oItem.WarrantyTemplate = "Bronze Warranty"
                oItem.PurchaseItem = BoYesNoEnum.tYES
            End If

            'oItem.PriceList.Price = dTotPrice.ToString
            iRet = oItem.Add
            If iRet <> 0 Then
                oCompany.GetLastError(iErr, sErr)
                Dim ex As New Exception(sErr)
                Throw ex
            End If
        End If

    End Sub
    Public Sub CreateBOM(oProducListConfig As CIS_API.clsProductListConfig, oContents As CIS_API.clsProductListQuestion(), sBom As String, oCompany As SAPbobsCOM.Company, bIntegration As Boolean, sIntegration As String, sBomType As String)
        Dim bOK As Boolean, iRet, iErr, i As Integer, sErr, spartnumber As String
        Dim oBOM As SAPbobsCOM.ProductTrees, bFirst As Boolean, smsg As String
        Dim oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim sItemCode, sCategory, s As String, dQuantity As Double
        Dim jsBom As JsonObject

        Try


            jsBom = New JsonObject
            jsBom("TreeCode") = sBom
            jsBom("Quantity") = 1
            jsBom("TreeType") = SAPbobsCOM.BoItemTreeTypes.iProductionTree.ToString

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

            HandleBOMItemsSL(jsBom, oProducListConfig, oContents, bIntegration, sIntegration, oCompany)

            If bServiceLayer Then

                sErr = jsBom.ToString

                Get_PostJson("POST", "ProductTrees", jsBom.ToString)
            Else

                oBOM = oCompany.GetBusinessObject(BoObjectTypes.oProductTrees)
                oBOM.Quantity = 1
                oBOM.TreeCode = sBom
                oBOM.TreeType = SAPbobsCOM.BoItemTreeTypes.iProductionTree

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

                bFirst = True


                HandleBOMItems(oBOM, oProducListConfig, oContents, bIntegration, sIntegration, oCompany)


                s = oBOM.GetAsXML

                iRet = oBOM.Add()
                If iRet <> 0 Then
                    oCompany.GetLastError(iErr, sErr)
                    If iErr = -2028 Then
                        smsg = CheckForInvalidPartNumber(oBOM, oCompany)
                        Dim ex As New Exception(smsg)
                        Throw ex
                    Else
                        Dim ex As New Exception(sErr)
                        Throw ex
                    End If
                    Trace.WriteLine(" BOM XML:" & s)
                End If

            End If

        Catch ex As Exception

            Dim ex1 As New Exception("Error in CreateBOM: " & ex.Message & " " & ex.StackTrace)
            Throw ex1

        End Try


    End Sub
    Public Sub HandleBOMItems(oBOM As SAPbobsCOM.ProductTrees, oProducListConfig As CIS_API.clsProductListConfig, oContents As CIS_API.clsProductListQuestion(), bIntegration As Boolean, sIntegration As String, oCompany As SAPbobsCOM.Company)
        Dim bOK As Boolean, iRet, iErr, i As Integer, sErr, spartnumber As String
        Dim bFirst, bFirstStage As Boolean, smsg As String
        Dim oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim sItemCode, sCategory, s As String, dQuantity As Double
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
                                sItemCode = oProductListPartAggregate.ItemName
                                dQuantity = oProductListPartAggregate.Quantity

                                sCategory = oProductListPartAggregate.Category

                                Try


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

                                        If dQuantity = 0 Then
                                            GoTo Next_BOM_Item
                                        End If

                                        If sItemCode.Trim <> "" Then
                                            If bFirst = True Then
                                                bFirst = False
                                            Else
                                                oBOM.Items.Add()
                                            End If
                                            oBOM.Items.ItemCode = sItemCode.Trim
                                            oBOM.Items.Quantity = dQuantity
                                            If bIntegration = True Then
                                                If sIntegration = "ProductionOne" Then
                                                    oBOM.Items.UserFields.Fields.Item("U_NBS_MatlQty").Value = dQuantity
                                                End If
                                            End If
                                            If iStage <> 0 Then
                                                oBOM.Items.StageID = iStage
                                            End If
                                            oBOM.Items.PriceList = -2
                                            If sCategory.Trim = "B1_Resources" Then 'This is for backwards compatibility - some customers may still be using this.
                                                oBOM.Items.ItemType = ProductionItemType.pit_Resource
                                            Else
                                                oBOM.Items.ItemType = ProductionItemType.pit_Item
                                            End If

                                        End If


                                    ElseIf oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Resource Then

                                        If sItemCode.Trim <> "" Then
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
                                        GoTo Next_BOM_Item
                                    End If


                                Catch ex As Exception
                                    s = ex.Message
                                    Throw ex
                                End Try





                        End Select
Next_Bom_Item:

                    Next


            End Select

        Next
    End Sub
    Private Function CheckForInvalidPartNumber(oBOM As SAPbobsCOM.ProductTrees, oCompany As SAPbobsCOM.Company) As String

        Dim i As Integer, spartnumber As String, bOK As Boolean, sPartList As String

        For i = 0 To oBOM.Items.Count - 1
            oBOM.Items.SetCurrentLine(i)
            spartnumber = oBOM.Items.ItemCode
            bOK = ValidateItemCode(spartnumber, oCompany)
            If bOK = False Then
                sPartList &= spartnumber & ";"

            End If

        Next

        Return "Missing Part Numbers for BOM: " & sPartList



    End Function
    Private Function ValidateItemCode(ByVal sItemCode As String, oCompany As SAPbobsCOM.Company) As Boolean
        Dim oRecset As SAPbobsCOM.Recordset, ssql As String, iCount As Integer
        oRecset = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        ssql = "select ""ItemCode"" from oitm where ""ItemCode"" =  '" & sItemCode & "'"
        oRecset.DoQuery(ssql)
        iCount = oRecset.RecordCount
        System.Runtime.InteropServices.Marshal.ReleaseComObject(oRecset)
        GC.Collect()
        If iCount > 0 Then
            Return True
        Else
            Return False
        End If
    End Function
    Public Function AddNewOrder_1(ByVal oOrderJS As Jayrock.Json.JsonObject) As String
        Dim oJsonOrder As Jayrock.Json.JsonObject, sBody, sDocNum As String
        Dim objOrder As Jayrock.Json.JsonObject, oMember As Jayrock.Json.JsonMember, sKey As String
        Dim aList As New ArrayList, oArray As Jayrock.Json.JsonArray


        Try


            'Serialize the object to a string
            sBody = oOrderJS.ToString
            'sBody = JsonConvert.SerializeObject(oOrderJS, Formatting.Indented)

            oJsonOrder = Get_PostJson("POST", "Orders", sBody)

            sDocNum = oJsonOrder("DocNum").ToString


            Return sDocNum


        Catch ex As Exception
            Dim ex1 As New Exception("AddNewOrder_1 " & ex.Message)
            Throw ex1

        End Try

    End Function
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


                        WriteByteArrayToFile(arBytes, sNewPath)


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
    Public Shared Function WriteByteArrayToFile(arBytes() As Byte, sFullPath As String) As Boolean

        ' Create a file and write the byte data to a file.
        Dim oFileStream As System.IO.FileStream
        oFileStream = New System.IO.FileStream(sFullPath, System.IO.FileMode.Create)
        oFileStream.Write(arBytes, 0, arBytes.Length)
        oFileStream.Close()


        Return True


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

    Private Sub InitializeItemContents(ByRef sConfigParent As String, ByRef sConfigItemCode As String, ByRef dConfigLineTotal As Double, ByRef dConfigTotalPrice As Double, ByRef dConfigTotalQty As Double, ByRef oBomContents As CIS_API.clsProductListQuestion())
        Dim oQuestion As New CIS_API.clsProductListQuestion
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
        Dim oCAnswerText As CIS_API.CAnswerText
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
    Public Function GetItemDesc(oCompany As SAPbobsCOM.Company, sItemCode As String, ByRef sCardCode As String, ByRef sSalesItem As String) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        sSQL = "select ""ItemName"", ""CardCode"", ""SellItem""  from OITM where ""ItemCode"" = '" & sItemCode & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then
            sCardCode = rs.Fields.Item(1).Value
            sSalesItem = rs.Fields.Item(2).Value
            Return rs.Fields.Item(0).Value

        Else
            sSalesItem = ""
            sCardCode = ""
            Return ""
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

End Class
