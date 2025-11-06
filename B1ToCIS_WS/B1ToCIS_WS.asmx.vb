Imports System.Web.Services
Imports System.Web.Services.Protocols
Imports System.IO
Imports System.ComponentModel
Imports Jayrock
Imports Jayrock.Json
Imports Jayrock.Json.Conversion
Imports System.Xml.Serialization
Imports System.Security.Cryptography
Imports CISDLL2
Imports System.Diagnostics
'Imports CISDLL
'Imports SAPbobsCOM.BoDocumentTypes
'Imports B1ToCIS_WS

' To allow this Web Service to be called from script, using ASP.NET AJAX, uncomment the following line.
<System.Web.Script.Services.ScriptService()> _
<System.Web.Services.WebService(Namespace:="http://CISBuilder/CIS")> _
<System.Web.Services.WebServiceBinding(ConformsTo:=WsiProfiles.BasicProfile1_1)> _
<ToolboxItem(False)> _
Public Class B1ToCIS_WS

    Inherits System.Web.Services.WebService

    Private Const OP_GETCUSTOMERINFO As String = "GETCUSTOMERINFO"
    Private Const OP_GETFREIGHTCOST As String = "GETFREIGHTCOST"
    Private Const OP_VALIDATEADDRESS As String = "VALIDATEADDRESS"
    Private Const OP_GETMARKETINFO As String = "GETMARKETINFO"
    Private Const OP_GETITEMINFO As String = "GETITEMINFO"
    Private Const OP_ELEMENTSTATUS As String = "GETELEMENTSTATUS"
    Private Const OP_PLACEORDER As String = "PLACEORDER"
    Private Const OP_UPDATEORDER As String = "UPDATEORDER"
    Private Const OP_COMPLETEORDER As String = "COMPLETEORDER"
    Private Const OP_UPDATEBOMS As String = "UPDATEBOMS"
    Private Const OP_B1Test As String = "TEST"
    Private Const OP_B1SQLTest As String = "SQLTEST"
    Private Const OP_UPDATECUSTOMER As String = "UPDATECUSTOMER"
    Private Const OP_SHIPTOINFO As String = "SHIPTOINFO"
    Private Const OP_SYNCITEMS As String = "SYNCITEMS"
    Private Const OP_SUBMITQUOTE As String = "SUBMITQUOTE"
    Private Const OP_UPDATESUBMITTED As String = "UPDATESUBMITTED"
    Private Const OP_UNITTEST As String = "UNITTEST"
    Private Const OP_GETCONFIGUREDLINE As String = "GETCONFIGUREDLINE"
    Private Const OP_PROVISIONORDER As String = "PROVISIONORDER"
    Private Const OP_UPDATEONEMFO As String = "UPDATEONEMFO"
    Private Const OP_COPYCONFIGURATION = "COPYCONFIGURATION"
    Private Const OP_GETDELIVERYDATE As String = "GETDELIVERYDATE"
    Private Const OP_UpdateVndPrices = "UPDATEVNDPRICES"
    'UpdateVndMkBuyPricesAPI
    'Private Const OP_SPECIALPRICING = "SPECIALPRICING"
    Private ConnectionString_B1 As String
    Private company As String
    Private bHANA As Boolean
    Private sPriceList, sPriceWH, sCostWH, sCostType, sCostList As String
    Private bDetailLog, bSERVICE_LAYER As Boolean
    Private bSPECIAL_PRICING As Boolean
    Private bAHI_PRICING As Boolean
    Private iAHI_PRICELIST As Integer
    Private iMSRP_PRICELIST As Integer
    Private bUSECOST As Boolean
    Private sExtKey As String
    Private oB1ToCISAPI As B1ToCISAPI_WCF.WCFServiceClient
    Private sw As System.IO.StreamWriter
    Private bDetailForceFile As Boolean
    Private sSessionCookie As String
    Private oCISDLL2 As clsCISDLL2
    Public dtCallStart As Date
    Private slCreds As Dictionary(Of String, String)
    Private bPLACEORDER, bUPDATEORDER, bSUBMITQUOTE, bUPDATESUBMITTED
    Private LocalFolder As String = ""
                    Dim lDiff2 As Long
    'Private oPerform As clsPerform
    'Private Shared logfile As New TextWriterTraceListener("C:\Users\Mel\Documents\2013\CIS\CIS_VB\B1ToCIS_WS\LogFile.txt")

    <WebMethod(Description:="Perform Operation")> _
    Public Function Perform(ByVal handshake As String, ByVal source As String, ByVal operation As String, ByVal data As String) As String
        Dim w As New JsonTextWriter, s, s2, sh, sUnencrypted As String, bOK As Boolean
        Dim sLogFilePath, sHandshake As String, logfile As TextWriterTraceListener
        'Dim sw As System.IO.StreamWriter '"C:\Users\Mel\Documents\2013\CIS\CIS_VB\B1ToCIS_WS\LogFile.txt")
        Dim obj As JsonObject = Nothing, sConfig As String, sMsg As String
        Dim objParameters As JsonObject, companyparam, sqllogon, sqluser, sqlpassword, sqlarray(), sql As String
        Dim sb As StringBuilder, parameters, ar(), customdata As String, FileName As String, bSuccess As Boolean
        Dim dtEnd, dtStart2, dtEnd2 As Date, sTime As String = ""
        Dim dDiff As Double, lDiff As Long
        Dim oBody As Jayrock.Json.JsonObject
        Dim sMessages As List(Of String)
        Dim sPFDetails As String
        Dim lDiff2 As Long

        sMessages = New List(Of String)
        dtCallStart = Now

        If handshake.Trim = "" Then
            Dim ex1 As New Exception("ERROR_UNSUPPORTED (-1) " & operation & " Blank handshake in System Options - Company Index")
            Throw ex1
        End If


        If UCase(handshake) = "BROWSETO" Then
            Dim oYourWebForm As New YourWebForm

            Dim port As Integer = HttpContext.Current.Request.Url.Port
            Dim myUrl As String = $"http://localhost:{port}/YourWebPage.aspx"
            oYourWebForm.OpenWebPage(myUrl)
            AddHandler oYourWebForm.MessageReceived, AddressOf OnMessageReceived

            Dim sUrl, sUrlFull, sParameters As String
            sUrl = operation
            If sUrl = "" Then
                sUrl = "http://ciscfg.evans-textiles.com/Configurator.aspx?cid=JC1-2024-06-24-16-08-19-1000664-1&theme=default&crcyloc=en-GB&mid=e8638aed-c50b-4641-99a2-b62ae506dafd"
            End If
            If data = "" Then
                data = "&data=VvrukYXj52Xl4%2bwFNU9NcKhktK9hvRLXh0Gw97rHlctMWvYPt0gLkeBq0puXGgFJofhLB6PpmBZZWC2bBq0TKv7UUXAD1SJp2ySir7PuCVBjZ6UtkdYwGAe2reXvy1CAhfb45gl2A9ZijZqS3EtCYhyTUJKZut%2bFGVHb2uPqSRbIne5YTN%2fcKpzmORlSkmgikhv9y3ZGhMEvwfvFsMHIjX%2bqEEzPB4S9q18VofElrUY%3d"
            End If
            sParameters = data
            sUrlFull = sUrl & data
            sParameters = data
            Try
                Process.Start(New ProcessStartInfo(sUrlFull) With {
            .UseShellExecute = True
        })
            Catch ex As Exception
                ' Handle any errors, e.g. invalid URL or no default browser
            End Try

            'Process.Start(sUrl)
            Return "Pages Loaded"

        End If

        '

        If UCase(handshake) = "DECRYPT" Then
            Dim sDataDecoded As String, objItems As JsonArray
            Dim btKey, btAuth As Byte(), ReturnJSON As JsonObject, sDataDecrypted As String

            btAuth = Encryption.AESThenHMAC.HexStringToBytes(source)
            btKey = Encryption.AESThenHMAC.HexStringToBytes(operation)

            sDataDecoded = HttpUtility.UrlDecode(data)
            sDataDecrypted = Encryption.AESThenHMAC.SimpleDecrypt(sDataDecoded, btKey, btAuth)
            If IsNothing(sDataDecrypted) Then
                sDataDecrypted = "Decryption Failed!"
            End If
            Return sDataDecrypted

        End If

        If UCase(handshake) = "ENCRYPT" Then
            Dim sDataEncoded As String, objItems As JsonArray
            Dim btKey, btAuth As Byte(), ReturnJSON As JsonObject, sDataEncrypted As String

            btAuth = Encryption.AESThenHMAC.HexStringToBytes(source)
            btKey = Encryption.AESThenHMAC.HexStringToBytes(operation)


            sDataEncrypted = Encryption.AESThenHMAC.SimpleEncrypt(data, btKey, btAuth)
            sDataEncoded = HttpUtility.UrlEncode(sDataEncrypted)
            Return sDataEncoded

        End If

        Try


            Try
                bDetailForceFile = False
                sConfig = System.Configuration.ConfigurationManager.AppSettings("DetailForceFile")
                If sConfig Is Nothing Then
                    sConfig = ""

                End If

                ar = sConfig.Split(";")

                If UCase(ar(0)) = "TRUE" Then
                    bDetailForceFile = True

                    FileName = ar(1).Trim & Now.ToString("yyyyMMddhhmmssfff") & operation & ".txt"

                    sw = New System.IO.StreamWriter(FileName, True)
                    sw.WriteLine(operation & " " & data)
                    sw.WriteLine()
                    sw.Flush()
                    'sw.Close()

                End If



            Catch ex As Exception

                Throw ex

            End Try

            Try
                bSERVICE_LAYER = False
                sConfig = System.Configuration.ConfigurationManager.AppSettings("SERVICE_LAYER")
                If sConfig Is Nothing Then
                    sConfig = ""
                End If

                If UCase(sConfig.Trim) = "TRUE" Then
                    bSERVICE_LAYER = True


                End If
            Catch ex As Exception
                Throw ex
            End Try



            Try
                sConfig = System.Configuration.ConfigurationManager.AppSettings("DetailForce")
                If sConfig Is Nothing Then
                    sConfig = ""
                End If

                If sConfig.Trim = "" Then
                    'Do Nothing
                Else
                    'Force log entry
                    ar = sConfig.Split(";")
                    ConnectionString_B1 = BuildConnectionString(ar(0), ar(1), ar(2), ar(3), ar(4))

                    InsertJC1Log(operation, data, "FORCE")

                End If
            Catch ex As Exception
                Throw ex
            End Try






            If UCase(operation) = OP_B1Test Then

                Try

                    company = data

                    If bSERVICE_LAYER Then



                        sMsg = "Service Layer OK. " & company
                        bSuccess = True

                        Try
                            ParseServiceLayerCreds()
                            InitializeServiceLayer(dtCallStart)
                        Catch ex As Exception
                            sMsg = ex.Message
                            bSuccess = False
                        End Try

                        w = New JsonTextWriter
                        w.WriteStartObject()
                        w.WriteMember("company")
                        w.WriteString(company)
                        w.WriteEndObject()
                        sMsg = sMsg
                        EmitErrorBlock(w, sMsg, bSuccess)
                        Return w.ToString

                    Else

                        oCISDLL2 = New clsCISDLL2("")
                        SetConnectionData("", oCISDLL2) 'put B1 company name in data for test

                        InsertJC1Log(operation, company, "Test")
                        sMsg = "Web service OK. "

                        w = New JsonTextWriter
                        w.WriteStartObject()
                        w.WriteMember("company")
                        w.WriteString(company)
                        w.WriteEndObject()

                        oB1ToCISAPI = New B1ToCISAPI_WCF.WCFServiceClient
                        s = oB1ToCISAPI.Perform(operation, w.ToString, source) 'Data contains db name only
                        sMsg = sMsg & "  " & s
                        EmitErrorBlock(w, sMsg, True)
                        Return w.ToString

                    End If


                Catch ex As Exception

                    EmitErrorBlock(w, sMsg & " " & ex.Message & " " & ex.StackTrace & " Connection: " & ConnectionString_B1)
                    Return w.ToString

                End Try

            ElseIf UCase(operation) = OP_B1SQLTest Then

                Try

                    ar = data.Split("|")

                    company = ar(0)
                    sql = ar(1)

                    If sql.Trim = "" Then
                        sql = "Select UserName, Password from usr_User"
                    End If


                    SetConnectionData(sql) 'put company name in data for test

                    w = New JsonTextWriter
                    'w.WriteStartObject()
                    'w.WriteMember("company")
                    'w.WriteString(company)
                    'w.WriteEndObject()

                    bOK = SQLExecute(sql, w, sMsg)

                    Return w.ToString

                Catch ex As Exception

                    EmitErrorBlock(w, sMsg & " " & ex.Message & " " & ex.StackTrace & " Connection2: " & ConnectionString_B1)
                    Return w.ToString

                End Try


            End If

            sConfig = System.Configuration.ConfigurationManager.AppSettings("DetailLog")
            If sConfig Is Nothing Then
                sConfig = ""
            End If
            If UCase(sConfig) = "TRUE" Then
                bDetailLog = True
            Else
                bDetailLog = False
            End If

            ''
            'sConfig = System.Configuration.ConfigurationManager.AppSettings("SPECIAL_PRICING")
            'If UCase(sConfig) = "TRUE" Then
            '    bSPECIAL_PRICING = True
            'Else
            '    bSPECIAL_PRICING = False
            'End If

            sConfig = System.Configuration.ConfigurationManager.AppSettings("AHI_PRICING")
            If UCase(sConfig) = "TRUE" Then
                bAHI_PRICING = True
                Try
                    iAHI_PRICELIST = System.Configuration.ConfigurationManager.AppSettings("AHI_PRICELIST")
                Catch ex As Exception
                    Dim ex1 As New Exception("Invalid AHI_PRICELIST in web.config")
                    Throw ex1
                End Try
            Else
                bAHI_PRICING = False
            End If

            Try
                iMSRP_PRICELIST = System.Configuration.ConfigurationManager.AppSettings("MSRP_PRICELIST")
            Catch ex As Exception
                iMSRP_PRICELIST = -1
            End Try


            '*Handshake no longer required in web.config. Now is index to company for Multi-Tenant support
            ''sHandshake = System.Configuration.ConfigurationManager.AppSettings("handshake")
            ''Try
            ''    sh = sHandshake.Trim
            ''Catch ex As Exception
            ''    Dim ex2 As New Exception("Invalid Handshake:" & handshake)
            ''    Throw ex2
            ''End Try



            If operation = OP_B1Test Then

                operation = "GETCUSTOMERINFO"
                data = "{""customerid"":""53""}"
                handshake = sHandshake.Trim
            Else

            End If


            '********************Handshake is now index to company for Multi-Tenant support and required. Will be checked later. Cannot Be Blank


            ''If (handshake = sh) Then

            ''    If data.Substring(0, 1) = Chr(34) Then
            ''        data = data.Substring(2, data.Length - 4)

            ''    End If

            ''    Try
            ''        obj = CType(JsonConvert.Import(data), JsonObject)
            ''    Catch ex As Exception
            ''        Try
            ''            s = HttpUtility.UrlDecode(data)
            ''            obj = CType(JsonConvert.Import(s), JsonObject)

            ''        Catch

            ''            Dim ex2 As New Exception("Invalid JSON Data: " & data)
            ''            Throw ex2
            ''        End Try

            ''    End Try


            ''Else
            ''    Dim ex2 As New Exception("Invalid Handshake:" & handshake)
            ''    Throw ex2
            ''End If

            '
            If 1 = 2 Then
                operation = OP_VALIDATEADDRESS

                s = "{""parameters"":""%7b%22quoteid%22%3a100001%2c%22customerid%22%3a46%2c%22customernumber%22%3a%22C000001%22%2c%22date%22%3a%222013-10-17%22%2c%22customdata%22%3a%22CISUAT%2c26%22%7d"",""items"":[{""clientid"":""1"",""itemid"":""1000001"",""quantity"":1},{""clientid"":""2"",""itemid"":""1000002"",""quantity"":1}]}"
                obj = CType(JsonConvert.Import(s), JsonObject)

                operation = OP_GETITEMINFO


                s = "{""parameters"":""%7b%22quoteid%22%3a10005%2c%22customerid%22%3a2%2c%22customernumber%22%3a%22%22%2c%22pricelist%22%3a%22%22%2c%22date%22%3a%222019-07-24%22%2c%22customdata%22%3a%22JCS_SBOTESTUS%2c1%22%2c%22currencycode%22%3a%22USD%22%7d"",""items"":[{""clientid"":""0"",""itemid"":""A00001"",""quantity"":1},{""clientid"":""1"",""itemid"":""A00002"",""quantity"":2}]}"

                s = "{""parameters"":""%7b%22quoteid%22%3a10005%2c%22customerid%22%3a2%2c%22customernumber%22%3a%22C20000%22%2c%22pricelist%22%3a%22%22%2c%22date%22%3a%222019-07-24%22%2c%22customdata%22%3a%22SBOTESTUS%2c1%22%2c%22currencycode%22%3a%22USD%22%%2c%22IncludeQuantityPricingData%22%3a%22true%22%7d}"",""items"":[{""clientid"":""0"",""itemid"":""A00001"",""quantity"":1},{""clientid"":""1"",""itemid"":""A00002"",""quantity"":2}]}"

                s = "{""parameters"": {""quoteid"":11044,""dealerid"":5376,""dealeraccountnumber"":""C0008521"",""customerid"":5308,""customernumber"":""C0008521"",""pricelist"":"""",""date"":""2020-03-05"",""p.o. required"":""Y"",""customdata"":""BOGEN_DEV1,1"",""currencycode"":""USD""},""items"":[{""clientid"":""52"",""itemid"":""NQ-A2060"",""quantity"":1},{""clientid"":""53"",""itemid"":""NQ-A2120"",""quantity"":1},{""clientid"":""54"",""itemid"":""NQ-A2300"",""quantity"":1}]}"

                'AES encrypted - JCS_SBOTESTUS
                '{"parameters":{"quoteid":10076,"customerid":2,"customernumber":"C20000","pricelist":"","date":"2020-11-03","customdata":"JCS_SBOTESTUS,1","currencycode":"USD","IncludeQuantityPricingData":false},"items":[{"clientid":"0","itemid":"C00005","quantity":1}]}
                s = "yU4gzM1NvAHhjQNCNQEV%2bZUy8QSn8Rhyc%2fuQ85oB%2bz3maGvm9M8YSDMDc3JZWu4uF%2fcL7xYMAb2BEf2upry4Gawmev1hI7JpmIPnPTtDLj9xVofZRuv0%2bFC7A1x%2b1N72LrII4f9tSAoyBPNS%2frpznj%2bDdj9ibfo4VGZqLHHYdIF79eWxrvN%2ftkXlx4MWKiqLw0KNYJx3b%2bf03Cs3IdGbdu377ns7%2brBkJJvaiT%2b2uZymxflsOgKjWGjwkZ9ClRwiQcpmEmEQpliUiI4rwzQb5b0Rt9iCQ3PUC3WpdIz76a4zuqH96bJq2cgf1vEa%2fKgx3B81ZMxj9HtZHkH9hlbgE4pc8MHp7DLqJagZ4hV9SOU5hKhEzzMtm7yQzP8clvCM84d1dm7KIM3SfJETOfXjrQ%3d%3d"

                s = "{""parameters"":{""quoteid"":10071,""customerid"":2,""customernumber"":""C20000"",""pricelist"":"""",""date"":""2020-12-04"",""customdata"":""JCS_SBOTESTUS"",""currencycode"":""USD"",""IncludeQuantityPricingData"":false},""items"":[{""clientid"":""0"",""itemid"":""80901"",""quantity"":1}]}"

                obj = CType(JsonConvert.Import(s), JsonObject)

                'objParameters = ExtractParameters(obj, "")

                operation = OP_GETCUSTOMERINFO
                s = "{""customerid"":""53""}"
                obj = CType(JsonConvert.Import(s), JsonObject)

                operation = OP_GETMARKETINFO '
                s = "{""jobsubclass"":""WH-HD"",""jurisdiction"":""NVBFAQ-00000127"",""postalcode"":""89400""}"
                obj = CType(JsonConvert.Import(s), JsonObject)

                operation = OP_ELEMENTSTATUS

                s = "{""parameters"":{""quoteid"":13671,""date"":""2013-06-23"",""jobtype"":""WH-HD-TK"",""pricelevel"":""CO-C-00031"",""jurisdiction"":""NVBFDN-00010600""},""elements"":[{""type"":""question"",""identifier"":""Exp_Device"",""clientid"":""11""}, {""type"":""question"",""identifier"":""PMT-WH-TK-EL-0001"",""clientid"":""12""}]}"
                obj = CType(JsonConvert.Import(s), JsonObject)


                operation = OP_PLACEORDER

                s = "{""parameters"":""r1uXMLvn80ha5Uup2kqdvWdrm21Z+BW44EwCnzZIT/fUey6XJNVpkgt8i1KijvJua8duGo4LttUaTiXpGCBOnHkUnc97nt9UDOjotnHK4XJw9UdEjoLxl3h/RhoYZaKuuOOYBcGeFMk69AqqbFneQChAk80oQnSs+2KIoiXqHzF27u5Nw2HjVNFS8KO/QIpdPvlB+AU/XtXPXJS2mFJNEGnb3sUpTwZnq8ALCSBbDNRDDWMcSIK4Kqsy/51FjjVO2nIMCli9ar3zVlgpe9mVaIYVleO/mUUhk/6/+Ie1wtw="",""quoteid"":""10003"",""prodmode"":true,""debug"":false}"
                s = "{""parameters"":""%7b%22quoteid%22%3a10104%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22JCS_SBOTESTUS%2c1%22%7d"",""quoteid"":""10104"",""prodmode"":true,""debug"":false}"
                '{"parameters":{"quoteid":10104,"customerid":2,"customernumber":"C50000","pricelist":"","date":"2022-01-19","customdata":"JCS_SBOTESTUS","currencycode":"USD","IncludeQuantityPricingData":false},"customerid":2,"customernumber":"C50000","shiptoid":2,"shiptoname":"Ship to"}


                'Bogen Production
                s = "{""parameters"":""%7b%22quoteid%22%3a10118%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22BOGEN_BOGEN_PROD%2c1%22%7d"",""quoteid"":""10118"",""prodmode"":true,""debug"":false}"


                'Bogen UAT
                's = "{""parameters"":""%7b%22quoteid%22%3a20113%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22BOGEN_BOGEN_DEV1%2c1%22%7d"",""quoteid"":""20113"",""prodmode"":true,""debug"":false}"


                'Muzo

                s = "{""parameters"":{""quoteid"":10656,""customerid"":7,""date"":""2014-02-21"",""customdata"":""MUZO_MUZO_LIVE,1""},""quoteid"":""10656"",""prodmode"":true,""debug"":false}"



                'JCS_SBOTESTUS
                s = "{""parameters"":""%7b%22quoteid%22%3a10097%2c%22customerid%22%3a7%2c%22date%22%3a%222014-02-21%22%2c%22customdata%22%3a%22JCS_SBOTESTUS%2c1%22%7d"",""quoteid"":""10097"",""prodmode"":true,""debug"":false}"
                s = "{""parameters"":{""quoteid"":10108,""customerid"":7,""date"":""2014-02-21"",""customdata"":""JCS_SBOTESTUS,1""},""quoteid"":""10108"",""prodmode"":true,""debug"":false}"


                obj = CType(JsonConvert.Import(s), JsonObject)

                'GoTo process

                operation = OP_UPDATECUSTOMER
                s = "{""parameters"":{""customdata"":""ONRITE_TEST_09,1""} ,""cardcode"":""1130641""}"
                obj = CType(JsonConvert.Import(s), JsonObject)
                data = s

                operation = OP_SHIPTOINFO
                'AES
                s = ""

                s = "{""parameters"":""r1uXMLvn80ha5Uup2kqdveoc8iPBVTbZNjKQJ78eerLLhpXK/ySHrsqkRpBxsUzyXqpVHYIEgsx52YuPimNDcVhDkN/hU2xALYytyc8VdETsfJqfET7gU1Hel9qjJOx4DoW1P/xMbXU4kjHEXy9Dl3OzreEmOi75M1Ay/lteCuBba8PLOQxNpOfUa4JhttDlJFuBnWWQm7+QNHfxQ+DaKQfrRQX7CAjUBA/j8hwBiDJrkpb/gEYpwTXGP9Sx0po7viwRpNDUTO3qsg97Zh/AQ6yfO709OJ1RBp3KAyS/nafy7XzzcBRPQXAwc07EIYTQz/1ZvqV1RldMxmLsjtnpMlOPDCUTpkwn32MCSeg2HXKi00AERDbe3h9dMaT2xXDY6ebynLHHJqjJS6pzuANah2SQuhevrRQTU9Etx5VtPpyKqaNgajsy6mq5BtzTnc7SuYNLLk7sMSxtmSb6uDyTdfXSnYHdtrKYIIEFVvKC6qjysR7VAbURlSm5BB4eFi0E"", ""customerid"":270,""customernumber"":""1130641"",""shiptoid"":100,""shiptoname"":""Dennis Hair Styling""}"
                s = "{""parameters"":""%7b%22quoteid%22%3a100001%2c%22customerid%22%3a46%2c%22customernumber%22%3a%221003747%22%2c%22date%22%3a%222013-10-17%22%2c%22customdata%22%3a%22ONRITE_TEST_09%2c26%22%7d"", ""customerid"":270,""customernumber"":""1130641"",""shiptoid"":100,""shiptoname"":""Dennis Hair Styling""}"


                s = "{""parameters"":""%7b%22quoteid%22%3a100001%2c%22customerid%22%3a46%2c%22customernumber%22%3a%221003747%22%2c%22date%22%3a%222013-10-17%22%2c%22customdata%22%3a%22raz_sandbox2%2c26%22%7d"", ""customerid"":270,""customernumber"":""C00292"",""shiptoid"":100,""shiptoname"":""Harrington Surgical""}"

                s = "{""parameters"":""%7b%22quoteid%22%3a100001%2c%22customerid%22%3a46%2c%22customernumber%22%3a%22C%22%2c%22date%22%3a%222013-10-17%22%2c%22customdata%22%3a%22LECO_UAT%2c26%22%7d"", ""customerid"":270,""customernumber"":""C-011"",""shiptoid"":100,""shiptoname"":""Physical""}"

                s = "{""parameters"":""%7b%22quoteid%22%3a10062%2c%22customerid%22%3a46%2c%22customernumber%22%3a%22C20000%22%2c%22date%22%3a%222013-10-17%22%2c%22customdata%22%3a%22JCS_SBOTESTUS%2c26%22%7d"", ""customerid"":270,""customernumber"":""C20000"",""shiptoid"":100,""shiptoname"":""Ship to""}"
                s = "%7b%22parameters%22%3a%7b%22quoteid%22%3a0%2c%22customerid%22%3a2%2c%22customernumber%22%3a%22C20000%22%2c%22pricelist%22%3a%22%22%2c%22date%22%3a%222020-10-13%22%2c%22customdata%22%3a%22JCS_SBOTESTUS%2c1%22%2c%22currencycode%22%3a%22USD%22%2c%22IncludeQuantityPricingData%22%3afalse%7d%2c%22customerid%22%3a2%2c%22customernumber%22%3a%22C20000%22%2c%22shiptoid%22%3a1%2c%22shiptoname%22%3a%22Ship+to%22%7d"
                '{"parameters":{"quoteid":0,"customerid":2,"customernumber":"C20000","pricelist":"","date":"2022-01-19","customdata":"JCS_SBOTESTUS","currencycode":"USD","IncludeQuantityPricingData":false},"customerid":2,"customernumber":"C20000","shiptoid":2,"shiptoname":"Ship to"}

                '%2c%22customdata%22%3a%22raz_sandbox2%2c1%22%2c
                obj = CType(JsonConvert.Import(s), JsonObject)
                'data = s


            End If

process:

            '******* Index to company is now in handshake *******
            company = handshake.Trim


            ''objParameters = ExtractParameters(obj, sExtKey)


            ''If bDetailForceFile Then
            ''    sw.WriteLine("parameters: " & objParameters.ToString)
            ''    sw.WriteLine()
            ''    sw.Flush()
            ''End If

            ''If CISAPIEncr = clsCISDLL2.CISAPIEncrType.NONE Then

            ''ElseIf CISAPIEncr = clsCISDLL2.CISAPIEncrType.DES Then

            ''Else 'If CISAPIEncr = clsCISDLL2.CISAPIEncrType.AES Then

            ''End If

            ''Try
            ''    company = objParameters("company").ToString
            ''Catch ex As Exception
            ''    Try
            ''        customdata = objParameters("customdata").ToString
            ''        ar = customdata.Split(",")
            ''        company = ar(0)

            ''    Catch ex1 As Exception
            ''        Dim ex2 As New Exception("Company must be set up in Data Field in CIS System Options for Third Party Integration.")
            ''        Throw ex2
            ''    End Try

            ''End Try

            ''If company.Trim = "" Then
            ''    Dim ex As New Exception("Invalid company parameter - blank!")
            ''    Throw ex
            ''End If

            If operation = "REVERTSTATUS" Then
                Dim ex1 As New Exception("Illegal operation - REVERTSTATUS not supported!")
                Throw ex1
            End If


            If bSERVICE_LAYER = False Then


                oCISDLL2 = New clsCISDLL2("")
                oCISDLL2.dtCallStart = dtCallStart
                SetConnectionData("", oCISDLL2)
                oCISDLL2.TestOperationEnabled(operation)
                oCISDLL2.strCompanyDB = company


                InsertJC1Log(operation, data, "SUBMIT")

                obj = clsCISDLL2.DecryptData(data, oCISDLL2, source)
                If bDetailForceFile Then
                    sw.Write("Decrypted: ")
                    sw.WriteLine(obj.ToString)
                End If

                objParameters = obj("parameters")

                If operation = OP_GETITEMINFO Then

                    s = GetItemInfo(source, w, obj, objParameters, company, bHANA)

                ElseIf operation = OP_SHIPTOINFO Then

                    s = GetShipToInfo(source, w, obj, objParameters, company, bHANA)

                ElseIf operation = OP_PLACEORDER Or operation = OP_UPDATEORDER Or operation = OP_SUBMITQUOTE Or operation = OP_UPDATESUBMITTED Then

                    oB1ToCISAPI = New B1ToCISAPI_WCF.WCFServiceClient

                    s = oB1ToCISAPI.Perform(operation, obj.ToString, source)

                    dtEnd = Now
                    lDiff = dtEnd.Ticks - dtCallStart.Ticks
                    dDiff = lDiff / 10000000
                    dDiff = Math.Round(dDiff, 2)
                    sTime = "Secs: " & dDiff.ToString

                Else

                    Dim ex1 As New Exception("ERROR_UNSUPPORTED (-1) " & operation & " Invalid Method")
                    Throw ex1

                End If

            Else 'Service Layer = True

                ParseServiceLayerCreds()
                dtStart2 = Now
                InitializeServiceLayer(dtCallStart)
                LogSeconds(dtStart2, "InitializeServiceLayer: ")

                dtStart2 = Now
                oCISDLL2.InitConstantsSL()
                LogSeconds(dtStart2, "InitConstants: ")

                dtStart2 = Now
                oCISDLL2.TestOperationEnabled(operation)
                'LogSeconds(dtStart2, "TestOperationEnabled: ")

                oCISDLL2.strCompanyDB = slCreds("SAPDBName")

                LocalFolder = System.Configuration.ConfigurationManager.AppSettings("LocalFolder")
                If IsNothing(LocalFolder) Then
                    oCISDLL2.LocalFolder = ""
                Else
                    oCISDLL2.LocalFolder = LocalFolder
                End If

                dtStart2 = Now
                obj = clsCISDLL2.DecryptData(data, oCISDLL2, source)
                LogSeconds(dtStart2, "DecryptData: ")

                If bDetailForceFile Then
                    sw.Write("Decrypted: ")
                    sw.WriteLine(obj.ToString)
                End If

                If operation = OP_GETITEMINFO Then



                    If oCISDLL2.bCISIncQtyBr Then
                        Dim ex1 As New Exception("ERROR_UNSUPPORTED (-1) CISIncQtyBr - Price Breaks for Service Layer" & operation & " Invalid request")
                        Throw ex1
                        'To support check for specific customer pricing first
                        'https://hanab1vm2:50000/b1s/v1/SpecialPrices(ItemCode='A00001' ,CardCode='C20000' )
                        'if SpecialPriceDataAreas is null then check using customers price list.   *5 fetches price list intead of customer specific pricing.
                        'https://hanab1vm2:50000/b1s/v1/SpecialPrices(ItemCode='A00001' ,CardCode='*5' )
                        'See commented code in GetItemInfoSL

                    End If


                    dtStart2 = Now
                    s = oCISDLL2.GetItemInfoSL(source, w, obj, iMSRP_PRICELIST)
                    LogSeconds(dtStart2, "GETITEMINFO : ")

                ElseIf operation = OP_SHIPTOINFO Then

                    s = oCISDLL2.GetShipToInfo(source, w, obj)

                ElseIf operation = OP_PLACEORDER Then

                    s = oCISDLL2.PlaceOrder(source, w, obj, False, False, operation)

                ElseIf operation = OP_UPDATEORDER Then

                    s = oCISDLL2.PlaceOrder(source, w, obj, True, False, operation)

                ElseIf operation = OP_SUBMITQUOTE Then

                    s = oCISDLL2.PlaceOrder(source, w, obj, False, True, operation)

                ElseIf operation = OP_UPDATESUBMITTED Then

                    s = oCISDLL2.PlaceOrder(source, w, obj, True, True, operation)

                ElseIf operation = OP_PROVISIONORDER Then


                    sPFDetails = System.Configuration.ConfigurationManager.AppSettings("ProcessForce")
                    s = oCISDLL2.ProvisionOrder(source, w, obj, slCreds, sPFDetails)


                ElseIf operation = OP_UPDATEONEMFO Then

                    sPFDetails = System.Configuration.ConfigurationManager.AppSettings("ProcessForce")
                    s = oCISDLL2.UpdateOneMFO(source, w, obj, slCreds, sPFDetails)

                ElseIf operation = OP_COPYCONFIGURATION Then

                    s = oCISDLL2.CopyCISConfigurationSL(source, w, obj, slCreds)

                ElseIf operation = OP_GETCONFIGUREDLINE Then

                    '
                    s = oCISDLL2.GetConfiguredLine(source, w, obj)

                ElseIf operation = OP_GETFREIGHTCOST Then
                    '
                    s = oCISDLL2.GetFreightCost(source, w, obj)

                ElseIf operation = OP_UNITTEST Then

                    s = oCISDLL2.UpdateCarton("01")
                    Return s

                ElseIf operation = OP_UpdateVndPrices Then
                    s = oCISDLL2.UpdateVndPrices(source, w, obj)
                    Return s

                Else

                    Dim ex1 As New Exception("ERROR_UNSUPPORTED (-1) " & operation & " Invalid Method")
                    Throw ex1

                End If


                'Logout

                If 1 = 2 Then
                    oCISDLL2.POST_LogInOut("POST", "Logout")
                End If


            End If


            If bDetailLog Then
                InsertJC1Log(operation, s, "RESULT")
            End If

            s2 = HandleReturnString(s, sw, source, sTime)
            Return s2

        Catch ex As Exception

            EmitErrorBlock(w, ex.Message)

            Try

                If bDetailForceFile Then

                    sw.WriteLine(ex.Message & " " & ex.StackTrace)
                    sw.Flush()
                    'Else
                    '    FileName = "C:/TEMP/ERROR_" & Now.ToString("yyyyMMddhhmmssfff") & operation & ".txt"
                    '    sw = New System.IO.StreamWriter(FileName, True)
                    '    sw.WriteLine(ex.Message & " " & ex.StackTrace)
                    '    sw.Flush()

                End If
                'InsertJC1Log(operation, ex.Message, "ERROR")
                s = HandleReturnString(w.ToString, sw, source, sTime)
                Return s

            Catch ex1 As Exception
                EmitErrorBlock(w, ex1.Message)
                Return w.ToString
            End Try
        Finally
            Try
                sw.Close()
            Catch ex As Exception

            End Try

        End Try


    End Function
    Private Sub OnMessageReceived(sender As Object, message As String)
        Dim s As String
        ' Handle the received message here
        s = "Message received: " & message
    End Sub

    Private Sub LogSeconds(dtStart As Date, sMsg As String)
        Dim dtEnd As Date, lDiff As Long, dDiff As Double

        If bDetailForceFile = False Then Return

        dtEnd = Now
        lDiff = dtEnd.Ticks - dtStart.Ticks
        dDiff = lDiff / 10000000
        dDiff = Math.Round(dDiff, 2)
        If bDetailForceFile Then
            sw.Write(sMsg & ":")
            sw.WriteLine(dDiff.ToString)
        End If


    End Sub



    Private Function HandleReturnString(s As String, sw As StreamWriter, source As String, sTime As String) As String
        Dim sUnencrypted As String = "", CISAPIEncr As clsCISDLL2.CISAPIEncrType

        Try
            CISAPIEncr = oCISDLL2.CISAPIEncr
        Catch ex As Exception
            CISAPIEncr = clsCISDLL2.CISAPIEncrType.NONE
        End Try

        Try
            sUnencrypted = s
            s = clsCISDLL2.EncryptAES(s, oCISDLL2.ExtKeyCrypt, oCISDLL2.ExtKeyAuth)
        Catch ex As Exception
            sUnencrypted = ""
            'no encryption
        End Try
        If CISAPIEncr = clsCISDLL2.CISAPIEncrType.AES Then

            s = HttpUtility.UrlEncode(s)
        End If


        If bDetailForceFile Then
            If bSERVICE_LAYER Then
                Try
                    If oCISDLL2.BatchCode.Trim <> "" Then
                        sw.WriteLine("BATCH CODE:")
                        sw.WriteLine(oCISDLL2.BatchCode)
                        sw.WriteLine()
                        sw.WriteLine("BATCH DATA:")
                        sw.WriteLine(oCISDLL2.BatchData)
                        sw.WriteLine()
                    End If
                Catch ex As Exception
                End Try

            End If

            sw.WriteLine(s)
            If sUnencrypted.Trim <> "" Then
                sw.WriteLine("Decrypted: ")
                sw.WriteLine(sUnencrypted)
            End If
            If sTime.Trim <> "" Then
                sw.WriteLine(sTime)
            End If
            sw.Flush()
        End If

        If UCase(source) = "DEBUG" Or UCase(source) = "TEST" Then
            If sUnencrypted = "" Then
                Return s
            Else
                Return sUnencrypted
            End If
        Else
            Return s
        End If
    End Function
    Private Sub InitializeServiceLayer(dtCallStart As Date)

        Dim SAPDBName, SAPUser, SAPPassword, url As String
        Dim oBody As JsonObject
        Dim sSession, CISAuthKey As String

        CISAuthKey = ""

        Try

            url = slCreds("url")
            SAPDBName = slCreds("SAPDBName")
            SAPUser = slCreds("SAPUser")
            SAPPassword = slCreds("SAPPassword")
            Try
                CISAuthKey = slCreds("CISAuthKey")
            Catch
                CISAuthKey = ""
            End Try

            sSession = ""

            'Login
            oCISDLL2 = New clsCISDLL2(url)
            oCISDLL2.dtCallStart = dtCallStart
            oCISDLL2.sExtKey = sExtKey
            oCISDLL2.strCompanyKey = company
            oCISDLL2.SetCookieStr = sSession
            oCISDLL2.SAPDBName = SAPDBName
            oCISDLL2.CISAuthKey = CISAuthKey

            oBody = New Jayrock.Json.JsonObject
            oBody.Add("CompanyDB", SAPDBName)
            oBody.Add("UserName", SAPUser)
            oBody.Add("Password", SAPPassword)


            If sSession = "" Then
                Dim dtStart, dtEnd As Date

                oCISDLL2.POST_LogInOut("POST", "Login", oBody.ToString)

            Else
                'test session here
                Try
                    Dim Admininfo As Json.JsonObject = oCISDLL2.Get_PostJson("POST", "CompanyService_GetAdminInfo")
                Catch ex As Exception
                    're-init if needed
                    oCISDLL2.POST_LogInOut("POST", "Login", oBody.ToString)
                End Try
            End If

        Catch ex As Exception
            Dim ex1 As New Exception("InitializeServiceLayer: " & company & " " & ex.Message)
            Throw ex1

        End Try

    End Sub
    Private Sub ParseServiceLayerCreds()
        Dim sCredentials, sOneConfig, sOneSplit() As String, sCreds() As String

        'Get the service Layer info based on the company data key
        Try
            sCredentials = System.Configuration.ConfigurationManager.AppSettings(company)

            sCreds = sCredentials.Split(";")


            slCreds = New Dictionary(Of String, String)
            For i = 0 To sCreds.Length - 1
                sOneConfig = sCreds(i)
                sOneSplit = sOneConfig.Split("=")
                slCreds.Add(sOneSplit(0), sOneSplit(1))
            Next



        Catch ex As Exception
            Dim ex1 As New Exception("Check Service Layer company credentials in web.config " & company)
            Throw ex1
        End Try


    End Sub
    Private Function GetShipToInfo(ByVal source As String, ByRef w As JsonTextWriter, ByVal data As JsonObject, ByVal objParameters As JsonObject, company As String, bHANA As Boolean) As String

        ' data = {"parameters":{}, "customerid":10008,"shiptoid":100,"shiptoname":"Default"}
        Dim dTaxRate As Double
        Dim shipToId As Integer
        Dim shipToName As String
        Dim customernumber As String

        Try

            Try
                shipToId = data("shiptoid").ToInt32

                shipToName = data("shiptoname")

                customernumber = data("customernumber")
            Catch ex As Exception
                Dim ex1 As New Exception("Error in JSON parameters.")
            End Try



            dTaxRate = GetShipToTaxRate(customernumber, shipToName)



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

            w.WriteEndObject()

            Return w.ToString

        Catch ex As Exception

            Dim ex1 As New Exception("GetShipToInfo: " & ex.Message)
            Throw ex1

        End Try

    End Function
    Private Function GetShipToTaxRate(sCardCode As String, sShipToName As String) As Double
        Dim sSQL, sTaxCode As String, bOK As Boolean, ar() As String, dTaxRate As Double, bVat As Boolean, iCount As Integer

        Try

            'is this a VAT Tax localization?
            sSQL = "SELECT COUNT(*) FROM OVTG"
            bOK = ExecuteReader(sSQL, ar, 2)
            If bOK Then
                iCount = ar(0)
                If iCount > 0 Then
                    bVat = True
                Else
                    bVat = False
                End If
            End If

            If bVat Then

                sSQL = " Select t1.""Rate"" from OCRD t0"
                sSQL &= " Inner Join OVTG t1 on t0.""ECVatGroup"" = t1.""Code"""
                sSQL &= " Where t0.""CardCode"" = '" & sCardCode & "'"
                bOK = ExecuteReader(sSQL, ar, 2)
                If bOK Then
                    Try
                        dTaxRate = ar(0)
                        dTaxRate = dTaxRate / 100
                        dTaxRate = Math.Round(dTaxRate, 2)
                    Catch ex As Exception
                        dTaxRate = 0
                    End Try

                Else
                    dTaxRate = 0
                End If

            Else
                sSQL = " Select CASE WHEN ""CRD1"".""TaxCode"" = '' THEN "
                sSQL &= " CASE WHEN ""OADM"".""DflTaxCode"" = '' THEN ""@JC1_CONFIG"".""U_Value"" ELSE ""OADM"".""DflTaxCode"" END"
                sSQL &= " ELSE ""CRD1"".""TaxCode"" END ""TAXCODE"""
                sSQL &= " from ""CRD1"""
                sSQL &= " Inner Join ""OADM"" On 1 = 1"
                sSQL &= " Inner Join ""@JC1_CONFIG"" on ""@JC1_CONFIG"".""Code"" = 'TaxExCde'"
                sSQL &= " where ""AdresType"" = 'S'"
                sSQL &= " and "
                sSQL &= " ""CRD1"".""CardCode""  = '" & sCardCode & "'"
                sSQL &= " and ""CRD1"".""Address"" = '" & sShipToName.Replace("'", "''") & "'"

                bOK = ExecuteReader(sSQL, ar, 2)
                If bOK Then
                    sTaxCode = ar(0)
                    sSQL = "Select  ""OSTC"".""Rate"" from ""OSTC"" where ""OSTC"".""Code"" = '" & sTaxCode.Trim & "'"
                    bOK = ExecuteReader(sSQL, ar, 2)
                    If bOK Then
                        dTaxRate = ar(0)
                        dTaxRate = dTaxRate / 100
                        dTaxRate = Math.Round(dTaxRate, 2)
                    Else
                        Dim ex1 As New Exception("TaxCode: " & sTaxCode & " " & "Customer: " & sCardCode & " ShipTo: '" & sShipToName & "' Not Found!")
                        Throw ex1
                        dTaxRate = 0
                    End If
                Else
                    Dim ex1 As New Exception("Customer: " & sCardCode & " ShipTo: '" & sShipToName & "' Not Found!")
                    Throw ex1
                End If
            End If



            Return dTaxRate


        Catch ex As Exception

            Dim ex1 As New Exception("GetShipToTaxRate: " & ex.Message)
            Throw ex1

        End Try


    End Function
    Private Sub SetConnectionData(Optional sSQL As String = "", Optional oCISDLL2 As clsCISDLL2 = Nothing)
        Dim sqllogon, sqlarray(), sqluser, sqlpassword, sqlserver, sCode, sValue As String
        Dim sb As StringBuilder, al As ArrayList, HANA As String, DBNAME As String
        Dim ar() As String, s, sYN As String

        If bSERVICE_LAYER = True Then
            Exit Sub
        End If

        Try

            sqllogon = System.Configuration.ConfigurationManager.AppSettings(company.Trim)
            If sqllogon.Trim = "" Then
                Dim ex As New Exception("Invalid sql login company in web.config!")
                Throw ex
            End If

            sqlarray = sqllogon.Split(";")
            sqluser = sqlarray(0)
            sqlpassword = sqlarray(1)
            sqlserver = sqlarray(2)
            Try
                HANA = sqlarray(3)
            Catch
                HANA = ""
            End Try
            Try
                DBNAME = sqlarray(5)
            Catch ex As Exception
                DBNAME = company
            End Try



            ''"server=;initial catalog=;user id=;password=;Connect Timeout=3600; persist security info=True;packet size=4096;max pool size=1000;"
            sb = New StringBuilder(sqlserver)



            ConnectionString_B1 = BuildConnectionString(sqluser, sqlpassword, sqlserver, DBNAME, HANA)


            If sSQL.Trim <> "" Then
                'Use the passed in SQL
            ElseIf bHANA Then
                sSQL = " select ""Code"", ""U_Value"", ""U_OnOff"" from ""@JC1_CONFIG"" where ""Code"" in ('PriceLst', 'PriceWH', 'CostList', 'CostType', 'CostWH', 'mPlaceOr','mSUBQuot','mUpdQuot','mUpdtOrd','CISIncQtyBr','CISAPIEncr', 'ExtKeyCrypt','ExtKeyAuth', 'CADCode')"
            Else
                sSQL = "select Code, U_Value, U_OnOff from [@JC1_CONFIG] where Code in ('PriceLst', 'PriceWH', 'CostList', 'CostType', 'CostWH', 'mPlaceOr','mSUBQuot','mUpdQuot','mUpdtOrd','CISIncQtyBr','CISAPIEncr', 'ExtKeyCrypt','ExtKeyAuth', 'CADCode')"
            End If

            al = ExecuteReaderList(sSQL, 3)

            For i = 0 To al.Count - 1
                ar = al(i)

                sCode = ar(0)
                sValue = ar(1)
                sYN = ar(2)

                Select Case sCode
                    Case "CostList"
                        sCostList = sValue
                    Case "CostWH"
                        sCostWH = sValue
                    Case "CostType"
                        sCostType = sValue
                    Case "PriceLst"
                        sPriceList = sValue
                    Case "PriceWH"
                        sPriceWH = sValue
                    Case "mPlaceOr"
                        oCISDLL2.bPLACEORDER = oCISDLL2.SetTrueFalse(sYN)
                    Case "mSUBQuot"
                        oCISDLL2.bSUBMITQUOTE = oCISDLL2.SetTrueFalse(sYN)
                    Case "mUpdQuot"
                        oCISDLL2.bUPDATESUBMITTED = oCISDLL2.SetTrueFalse(sYN)
                    Case "mUpdtOrd"
                        oCISDLL2.bUPDATEORDER = oCISDLL2.SetTrueFalse(sYN)
                    Case "CISIncQtyBr"
                        oCISDLL2.bCISIncQtyBr = oCISDLL2.SetTrueFalse(sYN)
                    Case "CISAPIEncr"
                        oCISDLL2.CISAPIEncr = sValue
                    Case "ExtKeyCrypt"
                        oCISDLL2.ExtKeyCrypt = sValue
                    Case "ExtKeyAuth"
                        oCISDLL2.ExtKeyAuth = sValue
                    Case "CADCode"
                        oCISDLL2.CADCode = sValue

                End Select

            Next

            If IsNothing(oCISDLL2.CADCode) Then
                oCISDLL2.CADCode = ""
            End If

            If sPriceList = "USECOST" Then
                bUSECOST = True
                sPriceList = ""
            Else
                bUSECOST = False
            End If

        Catch ex As Exception

            Dim ex1 As New Exception("SetConnectionData " & ex.Message & " " & ex.StackTrace)
            Throw ex1

        End Try

    End Sub
    Private Function BuildConnectionString(sqluser As String, sqlpassword As String, sqlserver As String, company As String, HANA As String) As String
        Dim sb As New System.Text.StringBuilder

        If HANA.Trim <> "" Then
            bHANA = True
        Else
            bHANA = False
        End If

        '"server=;initial catalog=;user id=;password=;Connect Timeout=3600; persist security info=True;packet size=4096;max pool size=1000;"
        sb = New StringBuilder(sqlserver)
        If bHANA Then
            sb.Append(";")
            sb.Append(HANA)
            'sb.Append(";Current Schema=")
        Else

        End If
        sb.Append(";initial catalog=")
        sb.Append(company)
        sb.Append(";")
        sb.Append(sqluser)
        sb.Append(";")
        sb.Append(sqlpassword)
        If bHANA = False Then
            sb.Append(";Connect Timeout=3600; persist security info=True;packet size=4096;max pool size=1000;")
        End If


        Return sb.ToString

    End Function





    Private Function GetElementStatus(ByVal source As String, ByRef w As JsonTextWriter, ByVal data As JsonObject) As String
        ' data sample
        '{"parameters":{"quoteid":10002,"date":"2012-12-19","pricelevel":"HD-131","jurisdiction":"GA-ATL","jobtype":"HD Tank W/H"},"elements":[{"type":"question","identifier":"Exp_Device","clientid":"122"},{"type":"question","identifier":"WH_Stand_Gas","clientid":"123"},{"type":"question","identifier":"WH_Stand_Elec","clientid":"124"},{"type":"question","identifier":"Drip_Pan","clientid":"125"}]}
        Dim sTaxCode, type As String
        Dim objItem, objParameters As JsonObject, sIdentifier, sClientId, sQuoteId As String
        Dim iCount, i As Integer, EnUS As System.Globalization.CultureInfo
        Dim bHide As Boolean, bSelect As Boolean, bRequired As Boolean, sErrorStr, sPriceLevel, sData As String, bOK As Boolean


        'objParameters = data("parameters")
        sTaxCode = objParameters("jurisdiction")
        sPriceLevel = objParameters("pricelevel")
        sQuoteId = objParameters("quoteid").ToString

        iCount = data("elements").length
        w.WriteStartObject()
        w.WriteMember("success")
        w.WriteBoolean(True)
        w.WriteMember("results")
        w.WriteStartArray()
        For i = 0 To iCount - 1
            objItem = data("elements")(i)
            type = objItem("type")
            sIdentifier = objItem("identifier")
            sClientId = objItem("clientid")
            w.WriteStartObject()
            w.WriteMember("type")
            w.WriteString(type)
            w.WriteMember("identifier")
            w.WriteString(sIdentifier)
            w.WriteMember("clientid")
            w.WriteString(sClientId)
            '
            bOK = B1_Requirement(sTaxCode, sIdentifier, sPriceLevel, bHide, bSelect, bRequired, sErrorStr)
            '
            w.WriteMember("hidden")
            w.WriteBoolean(bHide)
            w.WriteMember("selected")
            w.WriteBoolean(bSelect)
            w.WriteMember("required")
            w.WriteBoolean(bRequired)
            w.WriteEndObject()
        Next

        w.WriteEndArray()
        w.WriteEndObject()

        Return w.ToString
    End Function
    Private Function B1_Requirement(ByVal sTaxCode As String, ByVal sRequirement As String, ByVal sCardCode As String, ByRef bHide As Boolean, ByRef bSelect As Boolean, ByRef bRequired As Boolean, ByRef sErrorMsg As String) As Boolean

        Dim sSQL As String
        Dim Command1 As New SqlClient.SqlCommand
        Dim sRequired As String, price As Double
        Dim sPermitRefId, ar(), ar1() As String
        Dim state, city, county, sItemCode, sTaxable, dPermitCost, sPermitDescr As String, bOK As Boolean

        Try

            ar1 = sTaxCode.Split("-")
            sPermitRefId = ar1(1)

            Try
                'Check for items with price of zero

                'If this is a permit item get the price from the permit list
                sSQL = "select U_ItemCode, U_Price, U_Taxable from [@SCR_PERMITLIST]  where U_ItemCode = '" & sRequirement & "'"
                bOK = ExecuteReader(sSQL, ar, 3)
                If bOK Then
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
            bOK = ExecuteReader(sSQL, ar, 1)
            If bOK Then
                sRequired = ar(0)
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


    Private Function GetMarketInfo(ByVal source As String, ByRef w As JsonTextWriter, ByVal data As JsonObject) As String
        Dim sJobSubClass, sJurisdiction, sPostalCode, sSQL, sSQL1, sSQL2, sSQL3, sErrorMsg, sJobClass, sJobOriginator, sMarket, sStoreNumber, sStoreName As String, dTaxRate As Double, iCount As Integer
        Dim sStoreCardCode, sDfltStoreCardCode As String, bOK As Boolean
        Dim DBConnectionB1 As System.Data.SqlClient.SqlConnection, Command1 As System.Data.SqlClient.SqlCommand, SQLReader As System.Data.SqlClient.SqlDataReader
        Dim sZipServiced As String = "", sTaxCode As String, sPriceLevel, ar(), ar1(), sPermitRefId, state, County, city As String, bAllStores As Boolean
        Dim al As ArrayList


        ' data sample
        '{"jobsubclass":"WH-HD","jurisdiction":"GAAMYJ","postalcode":"30097"}
        ' data =  {"jobsubclass":"HD Water Heaters","jurisdiction":"GA-ATL","postalcode":"30097"}
        '{“field”:”Store”,”value”:[{“storeid”:”12-34”,”name”:”Home Depot Livermore”,”isdefault”:false},{“storied”:”13-476”,”name”:”Home Depot Dublin”,”isdefault”:true}]}

        sJobSubClass = data("jobsubclass")
        sJurisdiction = data("jurisdiction")
        sPostalCode = data("postalcode")

        ar1 = sJurisdiction.Split("-")
        sTaxCode = ar1(0)
        sPermitRefId = ar1(1)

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
        bAllStores = False
        sSQL = "Select  U_Market,  U_Store  from [@SCR_STOREZIP] where U_JobOrig = '" & sJobOriginator & "'"
        sSQL &= " and U_PostalCode  = '" & sPostalCode & "'"
        bOK = ExecuteReader(sSQL, ar, 2)
        If bOK Then
            sMarket = ar(0)
            sStoreNumber = ar(1)
        Else
            bAllStores = True

            'sSQL = "Select  U_Market,  U_Store  from [@SCR_STOREZIP] where U_JobOrig = '" & sJobOriginator & "'"
            ''sSQL &= " and U_PostalCode  >= '" & sPostalCode & "'"
            ''sSQL &= " order by U_PostalCode"
            'bOK = ExecuteReader(sSQL, ar, 2)
            'If bOK Then
            '    sMarket = ar(0)
            '    sStoreNumber = ar(1)
            'Else
            '    ' Select distinct t0.U_Market from [@SCR_STOREZIP] t0
            '    '	inner join ocrd t1 on t0.U_Store = t1.U_SCR_StoreCode
            '    '		and t0.U_JobOrig = t1.U_SCR_JobOrig
            '    '		and t1.State1 = 'NV' 
            '    '	Where t1.U_SCR_JobOrig  = 'HD'


            '    bAllStores = True
            '    If state.Trim = "" Then
            '        sErrorMsg = "Error - No Markets/Stores Found near PostalCode: "
            '        Dim ex As New Exception(sErrorMsg & sPostalCode)
            '        Throw ex
            '    Else
            '        'Continue
            '    End If

            'End If

        End If

        sStoreCardCode = ""
        sStoreName = ""
        sDfltStoreCardCode = ""
        If bAllStores = False Then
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

        Dim sStoreMarket, sStoreTaxCode As String, dStoreTaxRate As Double

        sSQL = "Select CardCode, CardName, U_MarketNumber, isnull(U_SCR_TaxCode,'') U_SCR_TaxCode from ocrd Where CardType = 'C' and isnull(U_SCR_CIS_Id, '') = '' and  U_SCR_JobOrig  = '" & sJobOriginator & "'"
        If bAllStores = True Then
            'sSQL &= " and state1 = '" & state & "'"
        Else
            sSQL &= " and U_MarketNumber = '" & sMarket & "'"
        End If
        'sSQL &= " and U_SCR_StoreCode <> '" & sStoreNumber & "'"
        sSQL &= " order by cast(isnull(U_SCR_StoreCode,'0') as integer)"

        al = ExecuteReaderList(sSQL, 4)

        For i = 0 To al.Count - 1
            ar = al(i)

            sStoreCardCode = ar(0)
            sStoreName = ar(1)
            sStoreMarket = ar(2)
            sStoreTaxCode = ar(3)
            w.WriteStartObject()
            w.WriteMember("storeid")
            w.WriteString(sStoreCardCode)
            w.WriteMember("name")
            w.WriteString(sStoreName)
            w.WriteMember("market")
            w.WriteString(sStoreMarket)
            If sStoreTaxCode.Trim <> "" Then
                dStoreTaxRate = GetTaxRate(sStoreTaxCode)
            Else
                dStoreTaxRate = dTaxRate
            End If
            w.WriteMember("taxrate")
            w.WriteNumber(dStoreTaxRate)
            w.WriteMember("default")
            If sStoreCardCode = sDfltStoreCardCode Then
                w.WriteBoolean(True)
            Else
                w.WriteBoolean(False)
            End If
            w.WriteEndObject()
        Next

        iCount = al.Count

        w.WriteEndArray()   ' End the Store Array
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

        Return w.ToString


    End Function
    Private Function GetCardCode(CardCode As String, ByRef sCustomerTaxable As String, ByRef iCustomerPriceList As Integer) As String
        Dim sSQL, sCardCode As String
        Dim Command1 As New SqlClient.SqlCommand, bOK As Boolean, ar() As String

        Try

            If CardCode.Trim = "" Then
                Return ""
            End If

            iCustomerPriceList = 0

            sSQL = "Select ""CardCode"", ""VatStatus"", ""ListNum"" from ocrd Where ""CardCode"" = '" & CardCode & "'"
            bOK = ExecuteReader(sSQL, ar, 3)
            If bOK Then
                sCardCode = ar(0)
                sCustomerTaxable = ar(1)
                iCustomerPriceList = ar(2)
            Else
                sCardCode = ""
                sCustomerTaxable = "N"
            End If

            Return sCardCode

        Catch ex As Exception
            Dim ex1 As New Exception("GetCardCodebyCISID Error: " & ex.Message)
            Throw ex1
        End Try


    End Function

    Private Function GetCardCodebyCISID(customerid As String, ByRef sCustomerTaxable As String, company As String, bHANA As Boolean) As String
        Dim sSQL, sCardCode As String
        Dim Command1 As New SqlClient.SqlCommand, bOK As Boolean, ar() As String

        Try

            If customerid.Trim = "" Then
                Return ""
            End If


            sSQL = "Select ""CardCode"", ""VatStatus""  from OCRD Where ""U_JC1_CIS_Id"" = '" & customerid & "'"

            bOK = ExecuteReader(sSQL, ar, 2)
            If bOK Then
                sCardCode = ar(0)
                sCustomerTaxable = ar(1)
            Else
                sCardCode = ""
                sCustomerTaxable = ""
            End If

            Return sCardCode

        Catch ex As Exception
            Dim ex1 As New Exception("GetCardCodebyCISID Error: " & ex.Message)
            Throw ex1
        End Try


    End Function

    Private Function GetDefaultStore(ByVal sJobOrig As String, ByVal sStoreNumber As String, ByRef sSToreName As String, ByRef sStoreCardCode As String, ByRef sErrorMsg As String) As Boolean
        Dim sSQL As String
        Dim Command1 As New SqlClient.SqlCommand, bOK As Boolean, ar() As String

        Try
            sSQL = "Select CardCode, CardName from ocrd Where isnull(U_SCR_CIS_Id, '') = '' and U_SCR_JobOrig  = '" & sJobOrig & "'"
            sSQL &= " and U_SCR_StoreCode = '" & sStoreNumber & "'"
            bOK = ExecuteReader(sSQL, ar, 2)
            If bOK Then
                sStoreCardCode = ar(0)
                sSToreName = ar(1)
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

    Private Sub GetJobClass(ByVal sJobSubClass As String, ByRef sJobClass As String, ByRef sJobOriginator As String)
        Dim sSQL As String, sErrorMsg As String
        Dim bOK As Boolean, ar() As String




        'JobClass and Originator
        sSQL = "Select case when (charindex('-', PrcCode) - 1)> 0 then"
        sSQL &= " Substring(PrcCode, 1, (charindex('-', PrcCode) - 1)) "
        sSQL &= " else '' end [JobClass],"
        sSQL &= " case when (charindex('-', PrcCode) - 1)> 0 then"
        sSQL &= " Substring(PrcCode, (charindex('-', PrcCode) + 1), 100)"
        sSQL &= " else '' end [JobOrig] "
        sSQL &= " from oprc where  DimCode = 3 "
        sSQL &= " and PrcCode = '" & sJobSubClass & "'"

        bOK = ExecuteReader(sSQL, ar, 2)
        If bOK Then
            sJobClass = ar(0)
            sJobOriginator = ar(1)

        Else
            sErrorMsg = "Error - Job SubClass not found " & sJobClass
            Dim ex As New Exception(sErrorMsg)
            Throw ex
        End If

    End Sub
    Private Function GetJobSubClass(ByVal sJobType As String) As String
        Dim sSQL, sErrorMsg, sValue As String
        Dim bOK As Boolean, ar() As String



        sSQL = "Select U_SCR_JobSubClass from OPRC where DimCode = 5 and PrcCode = '" & sJobType & "'"
        bOK = ExecuteReader(sSQL, ar, 1)
        If bOK Then
            sValue = ar(0)
            Return sValue
        Else
            sErrorMsg = "Error - JobSubClass not found " & sJobType
            Dim ex As New Exception(sErrorMsg)
            Throw ex
        End If


    End Function
    Private Function GetCustomerInfo(ByVal source As String, ByRef w As JsonTextWriter, ByVal data As JsonObject) As String
        Dim bFound As Boolean, customerid, sCardCode, sErrorMsg As String
        ' data sample
        ' data = {"customerid":"1"}

        customerid = data("customerid")
        bFound = B1_Customer(customerid, sCardCode, sErrorMsg)

        If (bFound = False) Then
            w = New JsonTextWriter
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

        Return w.ToString
    End Function
    Private Function B1_Customer(ByVal sID As String, ByRef sCardCode As String, ByRef sErrorMsg As String) As Boolean

        Dim sSQL As String, DBConnectionB1 As SqlClient.SqlConnection, SQLReader As SqlClient.SqlDataReader
        Dim Command1 As New SqlClient.SqlCommand
        Dim sValue, sDescription As String, bOK As Boolean, ar() As String
        Try


            sSQL = "select cardcode from OCRD with(NOLOCK) where U_SCR_CIS_Id = '" & sID & "'"
            bOK = ExecuteReader(sSQL, ar, 1)
            If bOK Then
                sCardCode = ar(0)
                Return True
            Else
                sErrorMsg = "Error GETCUSTOMERINFO - Customer Not Found:  " & sCardCode
                Return False
            End If


        Catch ex As Exception
            Throw ex

        End Try


    End Function
    Private Function B1_EquipmentCards(ByRef w As JsonTextWriter, ByVal sCardCode As String, ByRef sErrorMsg As String) As Boolean

        Dim sSQL As String, DBConnectionB1 As SqlClient.SqlConnection, SQLReader As SqlClient.SqlDataReader
        Dim Command1 As New SqlClient.SqlCommand
        Dim sCardID, sDescr As String, bOK As Boolean, ar() As String, i As Integer
        Dim price As Double, al As New ArrayList

        Try

            sSQL = "Select Itemcode + ':' + internalSN, itemName  from oins with(NOLOCK) where customer = '" & sCardCode & "'"
            al = ExecuteReaderList(sSQL, 2)

            w.WriteStartObject()
            For i = 0 To al.Count - 1
                ar = al(i)
                sCardID = ar(0)
                sDescr = ar(1)
                w.WriteMember("value")
                w.WriteString(sCardID)
                w.WriteMember("description")
                w.WriteString(sCardID)
            Next

            w.WriteEndObject()
        Catch ex As Exception
            Throw ex

        End Try


    End Function
    Private Function SQLExecute(sSQL As String, ByRef w As JsonTextWriter, ByRef sErrorMsg As String) As Boolean

        Dim DBConnectionB1 As SqlClient.SqlConnection, SQLReader As SqlClient.SqlDataReader
        Dim Command1 As New SqlClient.SqlCommand
        Dim s1, s2 As String, bOK As Boolean, ar() As String, i As Integer
        Dim price As Double, al As New ArrayList

        Try

            al = ExecuteReaderList(sSQL, 2)
            w.WriteStartObject()

            For i = 0 To al.Count - 1
                ar = al(i)
                s1 = ar(0)
                s2 = ar(1)
                w.WriteMember("value")
                w.WriteString(s1)
                w.WriteMember("description")
                w.WriteString(s2)

            Next
            w.WriteEndObject()

        Catch ex As Exception
            Throw ex

        End Try


    End Function
    Private Function GetItemInfo(ByVal source As String, ByRef w As JsonTextWriter, ByVal data As JsonObject, ByVal objParameters As JsonObject, company As String, bHANA As Boolean) As String
        Dim dtDate As Date, sDate, customerid, CardCode, jurisdiction, jobtype, jobtype_det, itemid, taxable, description, PriceListToUse, customdata As String
        Dim quantity, price, commission, deltacut, deltapct, discount, dCost As Double, icustomerid As Integer
        Dim clientid, sErrorMsg, quoteid, sStr As String, bPermits, sTaxable As String
        Dim objItem, objItems As JsonObject, ar() As String, sCustomerTaxable, spricelist, dealerid, dealeraccountnumber As String
        Dim iCount, i As Integer, EnUS As System.Globalization.CultureInfo, dealerprice As Double, s, sIncludeQuantityPricingData As String, newdata As JsonObject
        Dim dtend, dtstart As Date, bIncludeQuantityPricingData As Boolean, dSinglePrice As Double, oPriceBreaks As JsonObject, sCurrency As String
        Dim iCustomerPriceList As Integer, sSQL As String, al As ArrayList, sLoc As String


        dtstart = Now

        EnUS = System.Globalization.CultureInfo.CreateSpecificCulture("en-US")
        PriceListToUse = ""
        dCost = 0


        Try

            Try
                quoteid = objParameters("quoteid").ToString
                sDate = objParameters("date").ToString
                dtDate = Date.Parse(sDate, EnUS)
            Catch ex As Exception
                Dim ex1 As New Exception("Error in JSON parameters.")
                Throw ex1
            End Try


            'sLoc = "1"

            'If String.IsNullOrEmpty(objParameters("dealerid")) Then
            '    dealerid = "1"
            'Else
            '    Try
            '        dealerid = CInt(objParameters("dealerid"))
            '    Catch ex As Exception
            '        dealerid = objParameters("dealerid").ToString
            '    End Try


            'End If

            'sLoc = "1"

            If IsNothing(objParameters("dealerid")) Then
                dealerid = ""
            Else
                dealerid = objParameters("dealerid").ToString()
            End If
            If dealerid.Trim = "" Then
                dealerid = "1"
            End If


            'Try
            '    dealerid = objParameters("dealerid").ToString
            'Catch ex As Exception

            'End Try

            sCurrency = objParameters("currencycode").ToString

            'Special Handling when B1 Currency if non-standar "CAN" for "CAD"
            If oCISDLL2.CADCode.Trim <> "" Then
                    If sCurrency.Trim = "CAD" Then
                        sCurrency = oCISDLL2.CADCode.Trim
                    End If
                End If


                sSQL = " Select ""CurrCode"" from OCRN where ""DocCurrCod"" = '" & sCurrency & "'"
                al = ExecuteReaderList(sSQL, 3)

                If al.Count > 0 Then
                    'No Problem - It exists in both systems
                Else

                    'If not a dollar currency then it must exist
                    Select Case sCurrency
                        Case "USD", "AUD", "NZD", "CAD", "CAN", "SGD", "TWD", "HKD"
                            sCurrency = "$"
                        Case ""
                            'blank - not a problem
                        Case Else
                        Dim ex1 As New Exception("Invalid Currency: " & sCurrency)
                        Throw ex1
                    End Select
                End If

                sIncludeQuantityPricingData = ""
            bIncludeQuantityPricingData = False
            If oCISDLL2.bCISIncQtyBr Then
                Try
                    sIncludeQuantityPricingData = objParameters("IncludeQuantityPricingData").ToString
                Catch ex As Exception
                    sIncludeQuantityPricingData = ""
                End Try
                If UCase(sIncludeQuantityPricingData) = "TRUE" Then
                    bIncludeQuantityPricingData = True
                End If
            End If



            If String.IsNullOrEmpty(objParameters("dealeraccountnumber")) Then
                dealeraccountnumber = ""
            Else

                dealeraccountnumber = objParameters("dealeraccountnumber").ToString
            End If

            CardCode = oCISDLL2.GetCardCodeAndPriceList(objParameters, PriceListToUse)

            Try
                icustomerid = CInt(customerid)
            Catch ex As Exception
                icustomerid = 0
            End Try


            iCount = data("items").length

            If bSERVICE_LAYER Then

                Dim ex1 As New Exception("Not Service Layer!")
                Throw ex1

            Else

                icustomerid = 0
                If CardCode.Trim = "" Then
                    'Try to look up by CIS ID
                    Try
                        customerid = objParameters("customerid").ToString
                    Catch ex As Exception
                        customerid = ""
                    End Try
                    If customerid <> "" Then
                        CardCode = GetCardCodebyCISID(customerid, sCustomerTaxable, company, bHANA)
                    End If
                Else
                    s = GetCardCode(CardCode, sCustomerTaxable, iCustomerPriceList)
                    If s.Trim = "" And dealerid = 1 Then
                        Dim ex1 As New Exception("Customer not Found! " & CardCode)
                        Throw ex1
                    End If


                End If


                w.WriteStartObject()
                w.WriteMember("success")
                w.WriteBoolean(True)
                w.WriteMember("resultcode")
                w.WriteNumber(0)
                w.WriteMember("results")
                w.WriteStartArray()

                For i = 0 To iCount - 1
                    objItem = data("items")(i)
                    itemid = objItem("itemid")
                    clientid = objItem("clientid").ToString
                    quantity = objItem("quantity").ToDouble


                    ', dealerid, dealeraccountnumber, dealerprice
                    If dealerid = 1 Then 'Normal Pricing
                        'User Customers price or PriceListToUse overrride
                        B1_GetItemInfo(CardCode, itemid, quantity, price, dtDate, description, PriceListToUse, dCost, sTaxable, discount, sCurrency)
                        dealerprice = price
                    Else 'Dealer Handling
                        'Get the dealer's price and use MSRP for customer price
                        PriceListToUse = ""
                        B1_GetItemInfo(dealeraccountnumber, itemid, quantity, price, dtDate, description, PriceListToUse, dCost, sTaxable, discount, sCurrency)
                        dealerprice = price

                        If iMSRP_PRICELIST > 0 Then
                            price = GetPriceByListNum("", itemid, iMSRP_PRICELIST)
                        Else
                            'do nothing - dealer price and MSRP are the same
                        End If


                    End If


                    If sCustomerTaxable <> "Y" Then
                        sTaxable = "N" 'If customer is tax exempt then items will have no tax.
                    End If
                    sTaxable = GetTaxable(sTaxable)

                    oPriceBreaks = Nothing
                    If bIncludeQuantityPricingData Then
                        'check and see if this item has quantity Breaks

                        'If it does then populate the JSON object
                        oPriceBreaks = GetQtyBreaks(itemid, sCurrency, price, quantity, CardCode, iCustomerPriceList)

                    End If

                    oCISDLL2.WriteOneItem(w, clientid, itemid, False, quantity, description, price, dCost, sTaxable, dealerprice, oPriceBreaks)

                Next


                w.WriteEndArray() ' Array of Items
                dtend = Now
                Dim dDiff As Double, lDiff As Long
                lDiff = dtend.Ticks - dtstart.Ticks
                dDiff = lDiff / 10000000
                dDiff = Math.Round(dDiff, 2)
                w.WriteMember("ovhd_secs")
                w.WriteNumber(dDiff) ' 
                lDiff = dtend.Ticks - dtCallStart.Ticks
                dDiff = lDiff / 10000000
                dDiff = Math.Round(dDiff, 2)
                w.WriteMember("tot_secs")
                w.WriteNumber(dDiff) ' 
                w.WriteEndObject() ' results




            End If

        Catch ex As Exception

            sErrorMsg = "GetItemInfo " & ex.Message & " " & ex.StackTrace
            Dim ex1 As New Exception(sErrorMsg)
            Throw ex1

        End Try


        Return w.ToString
    End Function
    Private Function GetQtyBreaks(sItemCode As String, sCurrencyCode As String, dItemPrice As Double, quantity As Double, CardCode As String, iCustomerPriceList As Integer) As JsonObject
        Dim oPriceBreaks, oBreakItem As JsonObject, sSQL As String, bOK As Boolean, ar() As String, oBreaks As JsonArray
        Dim dBreakQty, dPrice, dDiscount As Double, al As ArrayList, i As Integer, dSelectedValue As Double, sPriceCode As String

        '"Price" : {"SelectedValue":858.92, "Table":[{"quantity":1,"value":858.92 },{"quantity":10,"value":798.22},{"quantity":50,"value":745.55},….]}


        'First check for customer specific pricing
        sSQL = "Select ""Amount"", ""Price"", ""Discount"" from spp2 where ""ItemCode"" = '" & sItemCode.Trim & "'"
        sSQL &= " and ""CardCode"" = '" & CardCode.Trim & "'"
        sSQL &= " and ""Currency"" = '" & sCurrencyCode.Trim & "'"
        al = ExecuteReaderList(sSQL, 3)

        If al.Count > 0 Then
            'Use this record
        Else
            'else check using customers price list.
            sPriceCode = "*" & iCustomerPriceList.ToString
            sSQL = "Select ""Amount"", ""Price"", ""Discount"" from spp2 where ""ItemCode"" = '" & sItemCode.Trim & "'"
            sSQL &= " and ""CardCode"" = '" & sPriceCode.Trim & "'"
            sSQL &= " and ""Currency"" = '" & sCurrencyCode.Trim & "'"
            al = ExecuteReaderList(sSQL, 3)
        End If

        If al.Count > 0 Then

            oBreaks = New JsonArray

            oBreakItem = New JsonObject
            oBreakItem.Add("quantity", 0)
            oBreakItem.Add("value", dItemPrice)
            oBreakItem.Add("discount", 0)
            oBreaks.Add(oBreakItem)

            dSelectedValue = dItemPrice

            For i = 0 To al.Count - 1
                oBreakItem = New JsonObject

                ar = al(i)

                dBreakQty = ar(0)
                dPrice = ar(1)
                dDiscount = ar(2)

                If dDiscount <> 0 Then
                    dPrice = Math.Round(((100 - dDiscount) / 100 * dItemPrice), 2)
                End If


                oBreakItem.Add("quantity", dBreakQty)
                oBreakItem.Add("value", dPrice)
                oBreakItem.Add("discount", dDiscount)
                oBreaks.Add(oBreakItem)

                If quantity >= dBreakQty Then
                    dSelectedValue = dPrice
                End If

            Next

            oPriceBreaks = New JsonObject
            oPriceBreaks.Add("selectedvalue", dSelectedValue)
            oPriceBreaks.Add("table", oBreaks)

        Else
            'Just return a null object - no price breaks found
            oPriceBreaks = Nothing
        End If

        Return oPriceBreaks
    End Function
    Private Function B1_GetItemInfo(ByVal sCardCode As String, ByVal sItemCode As String, ByVal quantity As Double, ByRef price As Double, ByVal dtDate As Date, ByRef description As String, PricelistToUse As String, ByRef dCost As Double, ByRef sTaxable As String, ByRef discount As Double, ByRef Currency As String) As Boolean
        Dim sSQL, sErrorMsg, sEvalType As String, iPricelist As Integer
        Dim Command1 As New SqlClient.SqlCommand, sData, sReturn, ItmsGrpCod As String
        Dim ar() As String, bOK As Boolean, sCostTypeLocal, GroupCode As String, sResponse As String
        Dim w As Jayrock.Json.JsonTextWriter
        Dim obj As JsonObject, SpecialPrice, xrate, PrimaryPrice, DiscGroupPrice, DiscGroupXrate As Double
        Dim sCurrency1, sCurrency2 As String
        Dim MainCurncy As String, AddPrice1 As Double, Currency0, Currency1 As String, AddPrice2 As Double, Currency2 As String

        Try

            description = ""
            discount = 0

            'Check the item type

            sSQL = "select ""EvalSystem"",""VATLiable"", ""ItmsGrpCod""  from oitm where ""ItemCode"" = '" & sItemCode & "'"

            'If bHANA Then
            '    sSQL = "select ""EvalSystem"",""VATLiable"", ""ItmsGrpCod""  from oitm where ""ItemCode"" = '" & sItemCode & "'"
            'Else
            '    sSQL = "select ""EvalSystem"",""VatLiable"", ""ItmsGrpCod""   from oitm where ""ItemCode"" = '" & sItemCode & "'"
            'End If

            bOK = ExecuteReader(sSQL, ar, 3)
            If bOK Then
                sEvalType = ar(0)
                sTaxable = ar(1)
                ItmsGrpCod = ar(2)
            Else
                Dim ex As New Exception(" Item not found: " & sItemCode)
                Throw ex
            End If

            sCostTypeLocal = sCostType
            If sEvalType = "S" Then
                sCostTypeLocal = "Standard" 'This is a standard cost item so use the price list
            End If

            If sCostType = "Price List" Then
                sCostTypeLocal = "Standard" 'Use the standard cost price list for cost of all items
            End If


            Select Case sCostTypeLocal
                Case "LastEval"
                    sSQL = "select ""LstEvlPric""  from OITM where ""ItemCode"" = '" & sItemCode & "'"
                Case "Standard"
                    'iNNER JOIN AND TABLE ALIAS COULD BE A PROBLEM
                    sSQL = " SELECT ""Price"" "
                    sSQL &= " FROM ITM1 t0 "
                    sSQL &= "     INNER JOIN OPLN t1 ON t0.""PriceList"" = t1.""ListNum"" "
                    sSQL &= " WHERE t1.""ListNum"" = '" & sCostList.Trim & "' "
                    sSQL &= " AND t0.""ItemCode"" = '" & sItemCode.Trim & "'"

                    'sSQL = "select Price from itm1 t0 Inner join OPLN t1 on t0.PriceList = t1.ListNum "
                    'sSQL &= " where t1.ListNum = '" & sCostList.Trim & "' and t0.ItemCode = '" & sItemCode.Trim & "'"
                Case "AvgPrice" 'Average Cost
                    If sCostWH.Trim <> "" Then
                        sSQL = "select ""AvgPrice"" from oitw where ""ItemCode"" = '" & sItemCode.Trim & "'"
                        sSQL &= " and WhsCode = '" & sCostWH.Trim & "'"
                    Else
                        sSQL = "Select top 1 ""AvgPrice"" from OITW where ""ItemCode"" = 'avgitem'" '?????????What is avgitem?????
                        sSQL &= " and ""AvgPrice"" <> 0 "
                        sSQL &= " Order by ""AvgPrice"" desc"
                    End If
                Case Else
                    Dim ex As New Exception("Default Cost type must be set up in B1 CIS Configuration! ")
                    Throw ex
            End Select

            bOK = ExecuteReader(sSQL, ar, 2)
            If bOK Then
                dCost = ar(0)
                dCost = Math.Round(dCost, 2)
            Else
                dCost = 0
            End If

            If bUSECOST = True Then ' Pass Cost back as price to CIS

                price = dCost
                Return True

            End If


            'Try to get the Price


            If bAHI_PRICING = True Then

                bOK = GetAHIPrice(sCardCode, sItemCode, price)
                Return bOK

            ElseIf sPriceList.Trim = "AvgPrice" Then 'Get the last average price
                sSQL = "select ""AvgPrice"" from oitw where ""ItemCode"" = '" & sItemCode.Trim & "'"
                sSQL &= " and WhsCode = '" & sPriceWH & "'"
            ElseIf sPriceList.Trim = "LastEval" Then 'Get the last evaluated price
                sSQL = "Select ""LstEvlPric"" from OITM where ""ItemCode"" = '" & sItemCode.Trim & "'"
            ElseIf sPriceList.Trim <> "" Then
                Try
                    iPricelist = CInt(sPriceList)
                Catch ex As Exception
                    sErrorMsg = "Invalid Price List in web.config. Must be blank or a valid price list! "
                    Dim ex1 As New Exception(sErrorMsg)
                    Throw ex1
                End Try

                sSQL = "select ""Price"" from itm1 where ""PriceList"" = " & sPriceList.Trim & " and ""ItemCode"" = '" & sItemCode.Trim & "'"

            Else

                If sCardCode.Trim = "" Then
                    If PricelistToUse = "" Then
                        PricelistToUse = "1"
                    End If

                    sSQL = "select ""Price"" from itm1 where ""PriceList"" = " & PricelistToUse & " and ""ItemCode"" = '" & sItemCode.Trim & "'"

                Else



                    'Currency = ""
                    If PricelistToUse = "" Or PricelistToUse = "0" Then

                        'Get Pricelist for Customer
                        sSQL = "Select ""ListNum"", ""GroupCode"", ""Currency"" from ocrd where ""CardCode"" = '" & sCardCode & "'"
                        bOK = ExecuteReader(sSQL, ar, 3)
                        If bOK Then
                            PricelistToUse = ar(0)
                            GroupCode = ar(1)
                            If Currency = "" Then
                                'Do not overwrite with default if not blank
                                Currency = ar(2)
                            End If


                        Else
                            sErrorMsg = "B1_GetItemInfo. Business Partner not found: " & sCardCode
                            Dim ex As New Exception(sErrorMsg)
                            Throw ex
                        End If

                        'Look up the exchange Rate
                        xrate = GetExchangeRate(Currency, dtDate)
                        PrimaryPrice = GetPrimaryPrice(PricelistToUse, sItemCode, Currency0, AddPrice1, Currency1, AddPrice2, Currency2)
                        If Currency = Currency0 Then
                            xrate = 1
                        End If

                        'Check for Special Pricing
                        Dim sSP As String
                        sSQL = " Select ""ApyBsActSP"" from OADM "
                        bOK = ExecuteReader(sSQL, ar, 1)
                        sSP = ar(0).Trim

                        If sSP = "Y" Then
                            sSQL = " Select ""Price"", ""Discount"" from OSPP where "
                            'sSQL &= " (""ListNum"" = 0 or ""ListNum"" = " & PricelistToUse.Trim & ") and "
                            sSQL &= " (""ItemCode"" = '" & sItemCode.Trim & "'"
                            sSQL &= " and ""CardCode"" =  '" & sCardCode & "'"
                            sSQL &= ") order by ""ListNum"""
                            bOK = ExecuteReader(sSQL, ar, 2)
                        Else
                            bOK = False
                        End If

                        If bOK Then ' A Special override price has been found so use it
                            SpecialPrice = ar(0) 'Discounted - caution - price in ospp may not be up to date
                            'discount = ar(1)
                            'SpecialPrice = PrimaryPrice * ((100 - discount) / 100)
                            price = SpecialPrice / xrate
                            price = Math.Round(price, 2)
                            Return True
                        Else 'Check for a discount customer group override - or use default price from itm1

                            sSQL = " Select ""MainCurncy"" from OADM "
                            bOK = ExecuteReader(sSQL, ar, 1)
                            MainCurncy = ar(0).Trim

                            'Specific Customer -Item Group
                            If MainCurncy = Currency Then
                                DiscGroupPrice = PrimaryPrice
                                DiscGroupXrate = 1
                            ElseIf Currency = Currency1 Then
                                DiscGroupPrice = AddPrice1
                                DiscGroupXrate = 1
                            ElseIf Currency = Currency2 Then
                                DiscGroupPrice = AddPrice2
                                DiscGroupXrate = 1
                            Else
                                DiscGroupPrice = PrimaryPrice
                                DiscGroupXrate = xrate 'use the system price and convert by rate.
                            End If

                            ''EDG1 discount no longer supported for DI-API - 
                            bOK = GetEDG1_Discount(sCardCode.Trim, GroupCode.Trim, sItemCode.Trim, ItmsGrpCod.Trim, DiscGroupPrice, DiscGroupXrate, price)
                            If bOK Then Return True 'bOK will always return true - either normal or discounted price

                        End If
                    Else
                        sSQL = "select ""Price"" from itm1 where ""PriceList"" = " & PricelistToUse & " and ""ItemCode"" = '" & sItemCode.Trim & "'"
                    End If

                    '        'code to handle additional currencies if no special pricing
                    '        sSQL = " Select "
                    '        sSQL &= " case '" & Currency.Trim & "'"
                    '        sSQL &= "   when t1.""MainCurncy"" then t0.""Price"" "
                    '        sSQL &= "   when  t0.""Currency1"" then t0.""AddPrice1"" "
                    '        sSQL &= " 	when t0.""Currency2"" then t0.""AddPrice2"" "
                    '        sSQL &= " 	else t0.""Price"""
                    '        sSQL &= " End"
                    '        sSQL &= " from ITM1 T0"
                    '        sSQL &= " inner join ""OADM"" t1 on 1 = 1 "
                    '        sSQL &= " where t0.""ItemCode"" = '" & sItemCode.Trim & "'"
                    '        sSQL &= " and t0.""PriceList"" = " & PricelistToUse.Trim


                End If



            End If


            bOK = ExecuteReader(sSQL, ar, 1)
            If bOK Then
                price = ar(0)
                price = Math.Round(price, 2)
                Return True

            Else

                sErrorMsg = "Price Data Not Found. Business Partner: " & sCardCode & " Item Code: " & sItemCode
                Dim ex As New Exception(sErrorMsg)
                Throw ex

            End If



        Catch ex As Exception
            sErrorMsg = "B1_GetItemInfo - Error GETITEMINFO " & ex.Message & " STACKTRACE: " & ex.StackTrace & " CardCode: " & sCardCode
            Dim ex1 As New Exception(sErrorMsg)
            Throw ex1

        End Try



    End Function
    Private Function GetEDG1_Discount(CardCode As String, GroupCode As String, ItemCode As String, ItmGrpCod As String, PrimaryPrice As Double, xrate As Double, ByRef price As Double) As Boolean
        Dim sSQL, ar() As String, bOK As Boolean, discount, SpecialPrice As Double


        'This routine deprecated and just returns price calculated divided by price rate
        'these special prices only supported in service layer


        't0."Type"  ---(Customer Group,Specific, All,Vendor)
        't0.ObjType --  (10 = Customer Group, 2 = BP Customer)
        't0."ObjCode"  --(if Customer Group then Code for Group ocrg, if Specific then OCRD)
        't1."ObjType" --(4 is Item, 52 is Item Group)
        't1."ObjKey"  --(specific key)

        'If there is more than one Discount this returns the lowest one.

        discount = 0

        'sSQL = " Select MIN(T1.""Discount"") from OEDG T0 "
        'sSQL &= " inner join EDG1 T1 on T1.""AbsEntry"" = T0.""AbsEntry"""
        'sSQL &= " where "
        'sSQL &= " (t0.""Type"" = 'A' and t0.""ObjCode"" = '0' " 'All Customers
        'sSQL &= " 	and ((t1.""ObjType"" = '52' "
        'sSQL &= " 		and t1.""ObjKey"" = '" & ItmGrpCod & "')" 'Item Group
        'sSQL &= " 	or (t1.""ObjType"" = '4' "
        'sSQL &= " 		and t1.""ObjKey"" = '" & ItemCode & "')))" 'ItemCode

        'sSQL &= " or"
        'sSQL &= " (t0.""Type"" = 'S' and t0.""ObjCode"" = '" & CardCode.Trim & "'" 'Specific Customer
        'sSQL &= " 	and ((t1.""ObjType"" = '52' "
        'sSQL &= " 		and t1.""ObjKey"" = '" & ItmGrpCod & "')" 'Item Group
        'sSQL &= " 	or (t1.""ObjType"" = '4' "
        'sSQL &= " 		and t1.""ObjKey"" = '" & ItemCode & "')))" 'ItemCode

        'sSQL &= " or"
        'sSQL &= " (t0.""Type"" = 'C' and t0.""ObjCode"" = '" & GroupCode.Trim & "'" 'Customer Group
        'sSQL &= " and ((t1.""ObjType"" = '52' "
        'sSQL &= " 	and t1.""ObjKey"" = '" & ItmGrpCod & "')" 'Item Group
        'sSQL &= " 	or (t1.""ObjType"" = '4' "
        'sSQL &= " 		and t1.""ObjKey"" = '" & ItemCode & "')))" 'ItemCode

        'bOK = ExecuteReader(sSQL, ar, 1)
        'If bOK = True Then
        '    Try
        '        discount = ar(0)
        '    Catch ex As Exception
        '        discount = 0
        '    End Try
        'End If

        SpecialPrice = Math.Round(PrimaryPrice * ((100 - discount) / 100), 2)
        price = SpecialPrice / xrate
        price = Math.Round(price, 2)
        Return True


    End Function
    Private Function GetPrimaryPrice(sPriceList As String, sItemCode As String, ByRef Currency0 As String, ByRef AddPrice1 As Double, ByRef Currency1 As String, ByRef AddPrice2 As Double, ByRef Currency2 As String) As Double
        Dim s, sSQL As String, bOK As Boolean, ar() As String, Price As Double


        Try

            sSQL = "select ""Price"",  ""AddPrice1"", ""Currency1"", ""AddPrice2"", ""Currency2"", ""Currency"" from ""ITM1"" where ""PriceList"" = " & sPriceList.Trim & " and ""ItemCode"" = '" & sItemCode.Trim & "'"

            bOK = ExecuteReader(sSQL, ar, 6)

            Price = 0
            AddPrice1 = 0
            Currency1 = ""
            AddPrice2 = 0
            Currency2 = ""

            If bOK Then
                Try
                    Price = ar(0)
                Catch
                End Try
                Try
                    AddPrice1 = ar(1)
                Catch
                End Try
                Currency1 = ar(2)
                Try
                    AddPrice2 = ar(3)
                Catch
                End Try

                Currency2 = ar(4)
                Currency0 = ar(5)
            End If

            Return Price

        Catch ex As Exception

            Dim ex1 As New Exception("GetPrimaryPrice: " & ex.Message & " SQL: " & sSQL)
            Throw ex1

        End Try

    End Function
    Private Function GetExchangeRate(sCurrency As String, dtDate As Date) As Double
        Dim s, sMainCurncy As String
        Dim sSQL As String, bOK As Boolean, ar() As String, rate As Double


        Try

            rate = 1.0

            sSQL = " Select ""MainCurncy"" from OADM"
            bOK = ExecuteReader(sSQL, ar, 1)
            sMainCurncy = ar(0)

            If sMainCurncy <> sCurrency Then
                'Look up the exchange rate for this currency


                sSQL = " Select ""Rate"" from ORTT"
                sSQL &= " Where ""RateDate"" = '" & dtDate.ToString("yyyy-MM-dd") & "'"
                sSQL &= " and ""Currency"" = '" & sCurrency & "'"

                bOK = ExecuteReader(sSQL, ar, 1)
                If bOK Then
                    rate = ar(0)
                    'rate = Math.Round(rate, 2)
                    Return rate

                Else


                    s = "Exchange rate not found! Currency: " & sCurrency & " Date: " & dtDate.ToString("yyyy-MM-dd")
                    Dim ex As New Exception(s)
                    Throw ex

                End If

            End If

            Return rate


        Catch ex As Exception
            s = "Error in GetExchangeRate: " & ex.Message
            Dim ex1 As New Exception(s)
            Throw ex1
        End Try




    End Function

    Private Function GetPriceByListNum(sCardCode As String, sItemCode As String, ilistnum As Integer) As Double
        Dim sSQL As String, bOK As Boolean, price As Double, ar() As String, sErrorMsg As String

        sSQL = "select ""Price"" from ""ITM1"" where ""PriceList"" = " & ilistnum.ToString & " and ""ItemCode"" = '" & sItemCode.Trim & "'"

        bOK = ExecuteReader(sSQL, ar, 1)
        If bOK Then
            price = ar(0)
            price = Math.Round(price, 2)
            Return price

        Else

            Return 0

            'sErrorMsg = "Price Data Not Found. SQL: " & sSQL
            'Dim ex As New Exception(sErrorMsg)
            'Throw ex

        End If


    End Function

    Private Function GetAHIPrice(sCardCode As String, sItemCode As String, ByRef price As Double) As Boolean

        Dim dFactor As Double, sCurrency, sc1, sc2, sc3 As String, dPrice1, dPrice2, dPrice3 As Double
        Dim sSQL As String, ar() As String, bOK As Boolean

        Try


            'Get the base price list factor and the currencies

            sSQL = " Select T0.""ListNum"", T0.""Currency"",T1.""Factor"", T1.""PrimCurr"", T1.""AddCurr1"", T1.""AddCurr2"" "
            sSQL &= " , Case when T0.""Currency"" = T1.""PrimCurr"" then 'Price'"
            sSQL &= "   When  T0.""Currency"" = T1.""AddCurr1"" then 'AddPrice1'"
            sSQL &= "   when  T0.""Currency"" = T1.""AddCurr2"" then 'AddPrice2'"
            sSQL &= "   else 'Price' end"
            sSQL &= " from OCRD T0 "
            sSQL &= " inner join OPLN T1 on T0.""ListNum"" = T1.""ListNum"" "
            sSQL &= " where T0.""CardCode"" = '" & sCardCode.Trim & "'"
            bOK = ExecuteReader(sSQL, ar, 6)

            sCurrency = ar(1)
            dFactor = ar(2)
            sc1 = ar(3)
            sc2 = ar(4)
            sc3 = ar(5)

            sSQL = " Select ""Price"", ""AddPrice1"", ""AddPrice2""  from ITM1 where ""PriceList"" =  " & iAHI_PRICELIST.ToString
            sSQL &= " and ""ItemCode"" = '" & sItemCode & "'"
            bOK = ExecuteReader(sSQL, ar, 3)
            dPrice1 = ar(0)
            dPrice2 = ar(1)
            dPrice3 = ar(2)

            'Calculate the price using the factor here
            If sCurrency.Trim = sc1.Trim Then
                price = dPrice1 * dFactor
            ElseIf sCurrency.Trim = sc2.Trim Then
                price = dPrice2 * dFactor
            ElseIf sCurrency.Trim = sc3.Trim Then
                price = dPrice3 * dFactor
            Else
                price = dPrice1 * dFactor
            End If

            price = Math.Round(price, 2)
            Return True

        Catch ex As Exception
            Dim ex1 As New Exception("GetAHIPrice :" & ex.Message)

        End Try

    End Function
    'Private Sub WriteOneItem(ByRef w As JsonTextWriter, ByVal clientid As String, ByVal itemid As String, ByVal replacement As Boolean, ByVal quantity As String, description As String, Price As Double, dCost As Double, sTaxable As String, dealerprice As Double)
    '    Dim iTaxable As Integer

    '    w.WriteStartObject()
    '    ' The uniqueid is required to be passed back to the client.  It has value to the client only
    '    '   but helps to identify the unique product record since itemid may be duplicated
    '    w.WriteMember("clientid")
    '    w.WriteString(clientid)
    '    ' The itemid is required.
    '    w.WriteMember("itemid")
    '    w.WriteString(itemid)
    '    w.WriteMember("description")
    '    w.WriteString(description)
    '    ' replacement is optional - if omitted assume false
    '    w.WriteMember("replacement")
    '    w.WriteBoolean(replacement)
    '    ' quantity is optional - if omitted the existing quantity will be used
    '    w.WriteMember("quantity")
    '    w.WriteString(quantity)
    '    w.WriteMember("taxable")
    '    w.WriteString(sTaxable)
    '    w.WriteMember("fields")
    '    w.WriteStartObject()
    '    '
    '    w.WriteMember("Price")
    '    w.WriteNumber(Price)
    '    'w.WriteMember("Markup")
    '    'w.WriteNumber(markup)
    '    'w.WriteMember("Base Price")
    '    'w.WriteNumber(dbaseprice)
    '    w.WriteMember("Item Cost")
    '    w.WriteNumber(dCost)
    '    w.WriteMember("DealerPrice")
    '    w.WriteNumber(dealerprice)
    '    ' w.WriteMember("Commission")
    '    ' w.WriteNumber(commission)
    '    ' w.WriteMember("Delta Cut")
    '    'w.WriteNumber(deltacut)
    '    'w.WriteMember("Delta Pct")
    '    'w.WriteNumber(deltapct)
    '    w.WriteMember("RubberPrice")
    '    w.WriteNumber(Price)
    '    w.WriteEndObject() ' fields
    '    w.WriteEndObject() ' item array object

    'End Sub
    Private Function GetPermitPrice(RefPermitID As String, sItemCode As String, ByRef sTaxable As String, ByRef dPermitCost As Double, ByRef sPermitDescr As String) As Double

        Dim sSQL As String, dPrice, dCityPrice, dCountyPrice, dCityCost, dCountyCost As Double
        Dim city As String, state As String, County As String
        Dim sTaxCity, sTaxCounty As String, bOk As Boolean, ar() As String

        GetStateCountyCity(RefPermitID, state, County, city)

        'Get County Price
        dCountyPrice = 0
        dCountyCost = 0
        sTaxCounty = "N"
        sSQL = "Select isnull(U_price, '0'), isnull(U_Taxable, ''), isnull(U_Cost,0)   from [@SCR_PERMITLIST] "
        sSQL &= " Where U_State = '" & state & "'"
        sSQL &= " and U_County = '" & County & "'"
        sSQL &= " and U_ItemCode = '" & sItemCode & "'"
        sSQL &= " and U_City = ''"
        bOk = ExecuteReader(sSQL, ar, 3)
        If bOk = True Then
            dCountyPrice = ar(0)
            sTaxCounty = ar(1)
            dCountyCost = ar(2)
        End If

        'Get City Price
        sTaxCity = "N"
        dCityPrice = 0
        dCityCost = 0
        If city <> "" Then
            sSQL = "Select isnull(U_price, '0'), isnull(U_Taxable, ''), isnull(U_Cost,0)   from [@SCR_PERMITLIST] "
            sSQL &= " Where U_State = '" & state & "'"
            sSQL &= " and U_County = '" & County & "'"
            sSQL &= " and U_City = '" & city & "'"
            sSQL &= " and U_ItemCode = '" & sItemCode & "'"
            bOk = ExecuteReader(sSQL, ar, 3)
            If bOk = True Then
                dCityPrice = ar(0)
                sTaxCity = ar(1)
                dCityCost = ar(2)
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
            sPermitDescr = "Permit: " & County & " County " & state
        Else
            sPermitDescr = "Permit: " & city & ", " & County & " County " & state
        End If

        sTaxable = GetTaxable(sTaxable)

        Return dPrice


    End Function
    Private Sub GetStateCountyCity(sCode As String, ByRef state As String, ByRef county As String, ByRef city As String)

        Dim sSQL As String, dPrice As Double, bOK As Boolean, ar() As String

        sSQL = "Select U_State, U_County, U_City  from [@SCR_PERMITLIST] Where Code = '" & sCode & "'"
        bOK = ExecuteReader(sSQL, ar, 3)
        If bOK = True Then
            state = ar(0)
            county = ar(1)
            city = ar(2)
        Else
            Dim ex As New Exception("GetPermitPrice - Not Found: " & sCode)
            Throw ex
        End If

    End Sub
    Public Function GetItemPrice(ByVal cardCode As String, ByVal itemCode As String, ByVal amount As Double, ByVal refDate As Date) As Double
        Dim dPrice As Double
        Dim strResult As String
        Dim errResult As String
        Dim bOK As Boolean, ar(), sSQL As String

        If itemCode.Trim = "" Then
            dPrice = 0
            Return dPrice
        End If

        Try
            If bHANA = True Then
                sSQL = "  SELECT IFNULL(t1.""Price"", '0') "
                sSQL &= " FROM OCRD t0 "
                sSQL &= "     INNER JOIN ITM1 t1 ON t1.""PriceList"" = t0.""ListNum"" AND ""ItemCode"" = '" & itemCode.Trim & "'"
                sSQL &= " WHERE t0.""CardCode"" = '" & cardCode & ""

            Else
                sSQL = "Select isnull(t1.price,'0') from OCRD t0"
                sSQL &= " inner join ITM1 t1 on t1.PriceList = t0.ListNum  and ItemCode = '" & itemCode & "'"
                sSQL &= " Where t0.CardCode = '" & cardCode & ""
            End If
            '"
            bOK = ExecuteReader(sSQL, ar, 1)
            If bOK = True Then
                dPrice = ar(0)
            Else
                Dim ex As New Exception("Price not found - look in requirements table.")
                Throw ex
            End If

            Return dPrice

        Catch ex As Exception
            Dim ex1 As New Exception("GetItemPrice " & ex.Message)
            Throw ex1
        End Try


    End Function
    Private Function GetDeltaCut(sJobType As String) As Double
        Dim sSQL As String, taxrate As Double, dDeltaCut As Double, bOK As Boolean, ar() As String

        sSQL = "Select isnull(U_SCRDeltaPct,0)  from OPRC where DimCode = 5 and PrcCode = '" & sJobType & "'"
        bOK = ExecuteReader(sSQL, ar, 1)
        If bOK = True Then
            dDeltaCut = ar(0)
        Else
            dDeltaCut = 0
        End If

        Return dDeltaCut

    End Function
    Private Function GetTaxable(ByVal sTaxable As String) As String
        If sTaxable = "Y" Or sTaxable = "1" Then
            Return "1"
        Else
            Return "0"
        End If

    End Function
    Private Function ExecuteReader(ByVal sSQL As String, ByRef ar() As String, ByVal iCount As Integer, Optional bCommand As Boolean = False) As Boolean
        Dim DBConnectionB1 As SqlClient.SqlConnection
        Dim Command1 As New SqlClient.SqlCommand, i, j As Integer, s As String
        Dim SQLReader As SqlClient.SqlDataReader
        Dim ODBCommand As New Odbc.OdbcCommand, ODBCConnection As Odbc.OdbcConnection
        Dim ODBCReader As Odbc.OdbcDataReader
        Dim sSetSchema, DBNAME, ar2(), ar3() As String


        Try

            ReDim ar(iCount)

            If bHANA = False Then

                DBConnectionB1 = New System.Data.SqlClient.SqlConnection(ConnectionString_B1)
                DBConnectionB1.Open()

                Command1.Connection = DBConnectionB1
                Command1.CommandType = System.Data.CommandType.Text
                Command1.CommandText = sSQL


                If bCommand Then
                    j = Command1.ExecuteNonQuery()
                    If j > 0 Then
                        Return True
                    Else
                        Return False
                    End If
                Else
                    SQLReader = Command1.ExecuteReader
                    If SQLReader.HasRows Then
                        SQLReader.Read()
                        For i = 0 To iCount - 1
                            Try
                                s = SQLReader.GetValue(i)
                            Catch ex As Exception
                                s = ""
                            End Try

                            ar(i) = s
                        Next
                        Return True
                    Else
                        Return False
                    End If

                End If

            Else 'HANA
                ODBCConnection = New Odbc.OdbcConnection(ConnectionString_B1)
                ODBCConnection.Open()
                '
                'Get the schema from the Connection String and set it
                ar2 = ConnectionString_B1.Split(";")
                ar3 = ar2(2).Split("=")
                DBNAME = ar3(1)
                sSetSchema = "Set Schema " & DBNAME
                '
                ODBCommand = New Odbc.OdbcCommand
                ODBCommand.Connection = ODBCConnection
                ODBCommand.CommandType = CommandType.Text
                ODBCommand.CommandText = sSetSchema
                ODBCommand.ExecuteNonQuery()
                '
                ODBCommand = New Odbc.OdbcCommand
                ODBCommand.Connection = ODBCConnection
                ODBCommand.CommandType = CommandType.Text
                If bCommand Then

                    ODBCommand.CommandText = sSQL
                    j = ODBCommand.ExecuteNonQuery()
                    If j > 0 Then
                        Return True
                    Else
                        Return False
                    End If

                Else

                    ODBCommand.CommandText = sSQL
                    ODBCReader = ODBCommand.ExecuteReader
                    If ODBCReader.HasRows Then
                        Do While ODBCReader.Read() = True
                            ReDim ar(iCount)
                            For i = 0 To iCount - 1
                                Try
                                    s = ODBCReader.GetValue(i)
                                Catch ex As Exception
                                    s = ""
                                End Try
                                ar(i) = s
                            Next
                            Return True
                        Loop
                    End If


                End If


            End If


        Catch ex As Exception
            Dim ex1 As New Exception("ExecuteReader - SQL: " & sSQL & " " & ex.Message)
            Throw ex1
        Finally
            Try
                If bHANA Then
                    ODBCReader.Close()
                    ODBCConnection.Close()
                    ODBCConnection.Dispose()
                End If

            Catch ex As Exception
            End Try
            Try
                If Not bHANA Then
                    SQLReader.Close()
                    DBConnectionB1.Close()
                    DBConnectionB1.Dispose()
                End If

            Catch ex As Exception
            End Try

        End Try

    End Function
    Private Function ExecuteReaderList(ByVal sSQL As String, ByVal iCount As Integer) As ArrayList
        Dim DBConnectionB1 As SqlClient.SqlConnection
        Dim Command1 As New SqlClient.SqlCommand, i As Integer, s As String
        Dim SQLReader As SqlClient.SqlDataReader, ar() As String
        Dim ODBCommand As New Odbc.OdbcCommand, ODBCConnection As Odbc.OdbcConnection
        Dim ODBCReader As Odbc.OdbcDataReader
        Dim sSetSchema, DBNAME As String, ar2() As String

        Dim al As New ArrayList
        DBNAME = company
        ar2 = ConnectionString_B1.Split(";")
        Try
            s = ar2(2)
            ar2 = s.Split("=")
            DBNAME = ar2(1)
        Catch ex As Exception
            DBNAME = company
        End Try



        Try

            ReDim ar(iCount)

            If bHANA = False Then
                DBConnectionB1 = New System.Data.SqlClient.SqlConnection(ConnectionString_B1)
                DBConnectionB1.Open()

                Command1.Connection = DBConnectionB1
                Command1.CommandType = System.Data.CommandType.Text
                Command1.CommandText = sSQL
                SQLReader = Command1.ExecuteReader
                If SQLReader.HasRows Then
                    Do While SQLReader.Read() = True
                        ReDim ar(iCount)
                        For i = 0 To iCount - 1
                            Try
                                s = SQLReader.GetValue(i)
                            Catch ex As Exception
                                s = ""
                            End Try
                            ar(i) = s
                        Next

                        al.Add(ar)
                    Loop
                End If
            Else
                ODBCConnection = New Odbc.OdbcConnection(ConnectionString_B1)
                ODBCConnection.Open()
                '
                sSetSchema = "Set Schema " & DBNAME
                ODBCommand = New Odbc.OdbcCommand
                ODBCommand.Connection = ODBCConnection
                ODBCommand.CommandType = CommandType.Text
                ODBCommand.CommandText = sSetSchema
                ODBCommand.ExecuteNonQuery()
                '
                ODBCommand = New Odbc.OdbcCommand
                ODBCommand.Connection = ODBCConnection
                ODBCommand.CommandType = CommandType.Text
                ODBCommand.CommandText = sSQL
                ODBCReader = ODBCommand.ExecuteReader
                If ODBCReader.HasRows Then
                    Do While ODBCReader.Read() = True
                        ReDim ar(iCount)
                        For i = 0 To iCount - 1
                            Try
                                s = ODBCReader.GetValue(i)
                            Catch ex As Exception
                                s = ""
                            End Try
                            ar(i) = s
                        Next

                        al.Add(ar)
                    Loop
                End If

            End If

            Return al

        Catch ex As Exception
            s = ex.Message
            Throw ex
        Finally
            Try
                If bHANA = True Then
                    ODBCReader.Close()
                    ODBCConnection.Close()
                    ODBCConnection.Dispose()
                End If

            Catch ex As Exception
            End Try
            Try
                If bHANA = False Then
                    SQLReader.Close()
                    DBConnectionB1.Close()
                    DBConnectionB1.Dispose()
                End If

            Catch ex As Exception
            End Try

        End Try

    End Function

    Private Function LookupTaxCode(ByVal state As String, ByVal city As String, ByRef county As String, ByRef taxrate As Double) As String
        Dim sSQL As String, dRate As Double, sTaxCode As String
        Dim DBConnectionB1 As SqlClient.SqlConnection, SQLReader As SqlClient.SqlDataReader
        Dim Command1 As New SqlClient.SqlCommand


        Try

            DBConnectionB1 = New System.Data.SqlClient.SqlConnection(ConnectionString_B1)
            DBConnectionB1.Open()

            sSQL = " select code, rate, U_SCR_County from ostc"
            sSQL &= " where U_SCR_State = '" & state & "'"
            sSQL &= " and U_SCR_city = '" & city & "'"
            Command1.Connection = DBConnectionB1
            Command1.CommandType = System.Data.CommandType.Text
            Command1.CommandText = sSQL
            SQLReader = Command1.ExecuteReader
            If SQLReader.HasRows Then
                SQLReader.Read()
                sTaxCode = SQLReader.GetValue(0)
                'taxrate = SQLReader.GetValue(1)
                county = SQLReader.GetValue(2)
            Else
                Dim ex As New Exception("TaxCode - not found: " & state & "-" & city)
                Throw ex
            End If

            taxrate = 0

            taxrate = GetTaxRate(sTaxCode)


            Return sTaxCode

        Catch ex As Exception
            Throw ex
        Finally
            Try
                DBConnectionB1.Close()
            Catch ex As Exception
            End Try

        End Try

    End Function
    Private Function GetTaxRate(ByVal sJurisdiction As String) As Double
        Dim sSQL As String, dRate As Double, sTaxCode As String
        Dim DBConnectionB1 As SqlClient.SqlConnection, SQLReader As SqlClient.SqlDataReader
        Dim Command1 As New SqlClient.SqlCommand, ar() As String, bOk As Boolean

        Try

            DBConnectionB1 = New System.Data.SqlClient.SqlConnection(ConnectionString_B1)
            DBConnectionB1.Open()

            sSQL = "Select sum(isnull(t1.Rate,0))"
            sSQL &= " from stc1 T0 inner join OSTA t1 on t1.Code = t0.STACode "
            sSQL &= " where STCCode = '" & sJurisdiction & "'"

            bOk = ExecuteReader(sSQL, ar, 1)
            If bOk Then
                dRate = ar(0)
                Return dRate
            Else
                Return 0
            End If


        Catch ex As Exception
            Throw ex
        Finally
            Try
                DBConnectionB1.Close()
            Catch ex As Exception
            End Try

        End Try
    End Function
    Private Function GetRefPermitID(ByVal sState As String, ByRef sCounty As String, ByVal sCity As String) As String
        Dim sSQL As String, dPrice As Double, sRefPermitId As String, bOK As Boolean, SQLReader As SqlClient.SqlDataReader
        Dim ar() As String


        If sCity.Trim = "" And sCounty.Trim = "" Then
            Dim ex As New Exception("GetRefPermitID State, County, City - not found: " & sState & "-" & sCounty & "-" & sCity)
            Throw ex
        End If


        sSQL = "Select Code, U_County from [@SCR_PERMITLIST]"
        sSQL &= " Where U_ItemCode = 'PMT-WH-TK-GAS-0001'"
        sSQL &= " and U_state = '" & sState & "'"
        If sCounty <> "" Then
            sSQL &= " and U_County = '" & sCounty & "'"
        End If
        If sCity.Trim <> "" Then
            sSQL &= " and U_City like  '" & sCity & "%'"
        End If
        bOK = ExecuteReader(sSQL, ar, 2)
        If bOK = False Then
            sSQL = "Select Code, U_County from [@SCR_PERMITLIST]"
            sSQL &= " Where U_ItemCode = 'PMT-WH-TK-GAS-0001'"
            sSQL &= " and U_state = '" & sState & "'"
            If sCounty <> "" Then
                sSQL &= " and U_County = '" & sCounty & "'"
            Else
                'need at least a county an state
                Dim ex As New Exception("GetRefPermitID  State, County, City - not found: " & sState & "-" & sCounty & "-" & sCity)
                Throw ex
            End If
            bOK = ExecuteReader(sSQL, ar, 2)
            If bOK = False Then
                'Dim ex As New Exception("GetRefPermitID  State, County, City - not found: " & sState & "-" & sCounty & "-" & sCity)
                'Throw ex
                'Insert the  [@SCR_PERMITLIST] record
                ar(0) = InsertPermitRecord("PMT-WH-TK-GAS-0001", "", "0", sState, sCounty, "", "N", "", "N", False)
                ar(1) = sCounty

            End If

        End If

        sRefPermitId = ar(0)

        If sCounty = "" Then
            sCounty = ar(1)
        End If

        Return sRefPermitId

    End Function
    Private Function CheckPermitList(ByVal sState As String, ByRef sCounty As String, ByVal sCity As String) As Boolean
        Dim sSQL As String, ar() As String, bOK As Boolean

        sSQL = "Select Code, U_County from [@SCR_PERMITLIST]"
        sSQL &= " Where U_ItemCode <> 'PMT-WH-TK-GAS-0001'"
        sSQL &= " and U_state = '" & sState & "'"
        sSQL &= " and U_County = '" & sCounty & "'"
        sSQL &= " and U_City like  '" & sCity & "%'"
        bOK = ExecuteReader(sSQL, ar, 2)
        Return bOK



    End Function
    Private Function InsertPermitRecord(sItemCode As String, sVendor As String, sPrice As String, sState As String, sCounty As String, sCity As String, sMunicipal As String, sTaxCode As String, sTaxableIn As String, bCost As Boolean) As String
        Dim sSQL As String, sCode, sTaxable As String, bOk As Boolean, ar() As String, iCode As Integer

        Try

            If sTaxableIn = "1" Then
                sTaxable = "Y"
            Else
                sTaxable = "N"
            End If

            'if Permit exists then update
            sSQL = "Select ""Code"" from ""@SCR_PERMITLIST"""
            sSQL &= " where ""U_State"" = '" & sState & "'"
            sSQL &= " and U_City = '" & sCity & "'"
            sSQL &= " and U_County = '" & sCounty & "'"
            'sSQL &= " and U_Municipl = '" & sMunicipal & "'"
            sSQL &= " and U_ItemCode = '" & sItemCode & "'"
            bOk = ExecuteReader(sSQL, ar, 3)
            If bOk = True Then
                'It exists so do not update - just insert if not
                'sCode = ar(0)
                'sSQL = "UPDATE ""@SCR_PERMITLIST"""
                'If bCost Then
                '    sSQL &= "   set U_Cost = '" & sPrice & "'"
                '    sSQL &= "   , U_Vendor = '" & sVendor & "'"
                'Else
                '    sSQL &= "   set U_Price = '" & sPrice & "'"
                '    sSQL &= "   , U_Taxable = '" & sTaxable & "'"
                'End If
                'sSQL &= "   , U_TaxCode = '" & sTaxCode & "'"
                'sSQL &= " Where Code = '" & sCode & "'"
                'bOk = ExecuteReader(sSQL, ar, 3, True)
            Else

                iCode = GetCode1("""@SCR_PERMITLIST""")
                iCode += 1
                sCode = iCode.ToString
                sCode = sCode.PadLeft(8, "0")
                sSQL = "INSERT INTO ""@SCR_PERMITLIST"""
                sSQL &= "(""Code"""
                sSQL &= ",""Name"""
                sSQL &= ",""U_TaxCode"""
                If bCost Then
                    sSQL &= ",""U_Cost"""
                    sSQL &= ",""U_Vendor"""
                Else
                    sSQL &= ",""U_Price"""
                    sSQL &= ",""U_Taxable"""
                End If
                sSQL &= ",""U_City"""
                sSQL &= ",""U_State"""
                sSQL &= ",""U_County"""
                sSQL &= ",""U_Municipl"""
                sSQL &= ",""U_ItemCode"""
                sSQL &= ")"
                sSQL &= " VALUES"
                sSQL &= "('" & sCode & "'"
                sSQL &= ",'" & sCode & "'"
                sSQL &= ",'" & sTaxCode & "'"
                sSQL &= ",'" & sPrice & "'"
                If bCost Then
                    sSQL &= ",'" & sVendor & "'"
                Else
                    sSQL &= ",'" & sTaxable & "'"
                End If
                sSQL &= ",'" & sCity & "'"
                sSQL &= ",'" & sState & "'"
                sSQL &= ",'" & sCounty & "'"
                sSQL &= ",'" & sMunicipal & "'"
                sSQL &= ",'" & sItemCode & "'"

                sSQL &= ")"

                bOk = ExecuteReader(sSQL, ar, 3, True)

            End If

            Return sCode

        Catch ex As Exception
            Dim ex1 As New Exception("Error in InsertPermitList " & ex.Message)
            Throw ex1
        End Try


    End Function
    Private Function InsertJC1Log(ByVal operation As String, ByVal indata As String, message As String)
        Dim sSQL As String
        Dim OneQuote, TwoQuote, sTrace, sCode, s, ar() As String, bOK As Boolean, iCode As Integer
        Dim sb As New System.Text.StringBuilder
        Dim Command1 As New System.Data.SqlClient.SqlCommand, DBConnection As System.Data.SqlClient.SqlConnection, data As String
        Dim ODBCommand As New Odbc.OdbcCommand, ODBCConnection As Odbc.OdbcConnection
        Dim ODBCReader As Odbc.OdbcDataReader
        OneQuote = Chr(34)
        TwoQuote = Chr(34) & Chr(34)


        Exit Function


        data = HttpUtility.UrlEncode(indata)




        Try

            If bDetailLog = False And message <> "FORCE" Then
                Exit Function
            End If


            If bHANA Then
                sSQL = "SELECT Top 1 ""Code"" FROM ""@JC1_LOG"" ORDER BY ""Code"" desc"
            Else
                sSQL = "SELECT Top 1 ""Code"" FROM ""@JC1_LOG"" ORDER BY Convert(Int,""Code"") desc"
            End If

            bOK = ExecuteReader(sSQL, ar, 1)
            If bOK Then
                iCode = ar(0)
            Else
                iCode = 0
            End If

            iCode = iCode + 1
            sCode = iCode.ToString.PadLeft(8, "0")


            ODBCConnection = New Odbc.OdbcConnection(ConnectionString_B1)
            ODBCConnection.Open()

            DBConnection = New System.Data.SqlClient.SqlConnection(ConnectionString_B1)
            DBConnection.Open()
            Command1 = New System.Data.SqlClient.SqlCommand
            Command1.Connection = DBConnection
            Command1.CommandType = CommandType.Text


            sSQL = "INSERT INTO ""@JC1_LOG"""
            sSQL &= "(""U_Created"""
            sSQL &= ",""Code"""
            sSQL &= ",""Name"""
            sSQL &= ",""U_Oper"""
            sSQL &= ",""U_Data"""
            sSQL &= ",""U_Message"")"
            sSQL &= "      VALUES"
            sSQL &= "(SYSDATETIME()"
            sSQL &= ",'" & sCode & "'"
            sSQL &= ",'" & sCode & "'"
            sSQL &= ",'" & operation & "'"
            sSQL &= ",'" & data & "'" '& data.Replace(OneQuote, TwoQuote) & "'"
            sSQL &= ",'" & message & "'"
            sSQL &= ")"
            '
            Command1.CommandText = sSQL
            Command1.ExecuteNonQuery()


        Catch ex As Exception
            Dim ex1 As New Exception(message & " " & data & " Error in InsertJC1Log: " & ex.Message)
            s = ex1.Message
            Throw ex1
        Finally
            Try
                Command1.Dispose()
                DBConnection.Close()
                DBConnection.Dispose()
            Catch
            End Try

        End Try


    End Function
    Private Function WriteToEventLog(ByVal Entry As String, Optional ByVal AppName As String = "VB.NET Application", _
    Optional ByVal EventType As EventLogEntryType = EventLogEntryType.Information, Optional ByVal LogName As String = _
    "Application") As Boolean

        Dim sSQL As String

        Dim objEventLog As New EventLog


        Try
            'Register the App as an Event Source
            If Not objEventLog.SourceExists(AppName) Then

                objEventLog.CreateEventSource(AppName, LogName)
            End If

            objEventLog.Source = AppName

            'WriteEntry is overloaded; this is one
            'of 10 ways to call it
            objEventLog.WriteEntry(Entry, EventType)
            Return True
        Catch Ex As Exception
            Return False

        End Try
    End Function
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
    Protected Sub EmitErrorBlock(ByRef w As JsonTextWriter, ByVal msgText As String, Optional bSuccess As Boolean = False)
        Dim jsArray As JsonArray, jsObject As JsonObject, istart, iend As Integer, strObj As String



        w = New JsonTextWriter
        w.WriteStartObject()
        w.WriteMember("success")
        w.WriteBoolean(bSuccess)
        w.WriteMember("resultcode")
        If msgText.StartsWith("ERROR_GENERAL (-100)") Then
            w.WriteNumber(-100)
        ElseIf msgText.StartsWith("ERROR_UNSUPPORTED (-1)") Then
            w.WriteNumber(-1)
        Else
            w.WriteNumber(-100)
        End If

        Try
            istart = InStr(msgText, "{")
            iend = InStr(msgText, "Method:")
            strObj = msgText.Substring(istart - 1, iend - istart - 1)

            jsObject = CType(JsonConvert.Import(strObj), JsonObject)

            msgText = CStr(jsObject("error")("message")("value"))

        Catch ex As Exception

        End Try


        w.WriteMember("messages")
        w.WriteStartArray()
        w.WriteString(msgText)
        w.WriteEndArray()
        w.WriteEndObject()

    End Sub
    Function DecryptData(ByRef data As String, oCISDLL2 As clsCISDLL2, Optional source As String = "") As JsonObject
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
                    sParametersJson = Decrypt(sKey, sParametersJson)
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
    ''Function ExtractParameters(ByRef data As JsonObject, skey As String) As JsonObject
    ''    Dim sParametersJson As String = String.Empty, sParametersDecoded As String = String.Empty, s As String
    ''    Dim sDataDecoded As String, objData As JsonObject, strData As String
    ''    Try


    ''        If CISAPIEncr = clsCISDLL2.CISAPIEncrType.DES Then

    ''            If (Not String.IsNullOrEmpty(skey)) Then
    ''                sParametersJson = data("parameters")
    ''                sParametersJson = Decrypt(skey, sParametersJson)
    ''            Else
    ''                sParametersJson = JsonConvert.ExportToString(data("parameters"))
    ''                If sParametersJson.Substring(0, 1) = "[" Or sParametersJson.Substring(0, 1) = "'" Then
    ''                    sParametersJson = sParametersJson.Substring(2, sParametersJson.Length - 4)
    ''                End If
    ''                If sParametersJson.Substring(0, 3) = "%22" Then
    ''                    sParametersJson = sParametersJson.Substring(3, sParametersJson.Length - 6)
    ''                End If

    ''            End If
    ''            sParametersDecoded = HttpUtility.UrlDecode(sParametersJson)
    ''            Return CType(JsonConvert.Import(sParametersDecoded), JsonObject)

    ''        ElseIf CISAPIEncr = clsCISDLL2.CISAPIEncrType.AES Then


    ''        Else  'CISAPIEncr = clsCISDLL2.CISAPIEncrType.NONE

    ''            sDataDecoded = HttpUtility.UrlDecode(data.ToString)
    ''            'objData = 
    ''            Return CType(JsonConvert.Import(sDataDecoded), JsonObject)

    ''        End If




    ''        Return CType(JsonConvert.Import(sParametersDecoded), JsonObject)
    ''    Catch ex As Exception
    ''        s = ex.Message
    ''        Dim ex1 As New Exception("Error in ExtractParameters: " & s)
    ''        Throw ex1
    ''        Return Nothing
    ''    End Try
    ''End Function

    Public Function GetCode1(ByVal sTableName As String) As String
        'Dim oRecSet As SAPbobsCOM.Recordset
        'Dim sQuery As String
        'oRecSet = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        'sQuery = "SELECT Top 1 Code FROM " & sTableName + " ORDER BY Convert(Int,Code) desc"
        'oRecSet.DoQuery(sQuery)
        'If Not oRecSet.EoF Then
        '    GetCode1 = Convert.ToInt32(oRecSet.Fields.Item(0).Value.ToString()) + 1
        'Else
        '    GetCode1 = "1"
        'End If
    End Function



    Public Sub New()

    End Sub
End Class