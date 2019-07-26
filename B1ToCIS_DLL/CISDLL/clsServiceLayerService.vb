Imports System
Imports System.Collections
Imports System.Collections.Generic
Imports System.Linq
Imports System.Linq.Expressions
Imports System.Text
Imports System.Data
Imports System.Data.Linq
Imports System.Data.Services.Client
Imports System.Threading.Tasks
Imports System.Data.Services
Imports System.Data.Services.Common
Imports System.Data.Services.ClientfGUID
Imports System.Net
Imports System.Net.Http
Imports System.Net.Security
Imports System.Net.Cache
Imports System.Web
Imports System.IO
Imports System.Windows
Imports System.Windows.Forms
Imports System.Security
Imports System.Security.Cryptography
Imports System.Security.Cryptography.X509Certificates
Imports Microsoft.Data
Imports Microsoft.Data.Edm
Imports Microsoft.Data.OData
Imports Microsoft.Data.Spatial
Imports Newtonsoft
Imports Newtonsoft.Json
Imports Newtonsoft.Json.Linq
Imports CISDLL.B1ServiceLayer_1
Imports CISDLL.B1ServiceLayer_1.SAPB1


'Namespace CISDLL_SL
Public Class clsCISDLL_SL
    Class SboCred
        Public Sub New()
        End Sub

        Public Sub New(ByVal user As String, ByVal pass As String, ByVal company As String)
            UserName = user
            Password = pass
            CompanyDB = company
        End Sub

        Public Function IsValid() As Boolean
            Return (Not String.IsNullOrEmpty(UserName) AndAlso Not String.IsNullOrEmpty(Password) AndAlso Not String.IsNullOrEmpty(CompanyDB))
        End Function

        Public Function GetJsonString() As String
            Return JsonConvert.SerializeObject(Me, Formatting.Indented)
        End Function
        Public UserName As String = String.Empty
        Public Password As String = String.Empty
        Public CompanyDB As String = String.Empty
    End Class
    Class ItemParamObject
        Public ItemPriceParams As ItemParams
    End Class
    Class ItemParams
        Public CardCode As String = String.Empty
        Public ItemCode As String = String.Empty
        Public Currency As String = String.Empty
        Public sDate As String = String.Empty
        Public UOMQuantity As Double
        Public InventoryQuantity As Double
        Public PriceList As String
    End Class
    Class CIS_SHIPTO
        Public CardCode As String = String.Empty
        Public Address As String = String.Empty
        Public TaxCode As String = String.Empty
        Public Rate As Double
        Public id_ As Integer
        Public Sub New()
        End Sub
        Public value() As CIS_SHIPTO_ITEM

    End Class
    Class CIS_SHIPTO_ITEM
        Public CardCode As String = String.Empty
        Public Address As String = String.Empty
        Public TaxCode As String = String.Empty
        Public Rate As Double
        Public id_ As Integer
    End Class
    Enum DocActiontType
        Close = 1
        Cancel = 2
    End Enum
    Enum PropertyType
        SimpleEdmx = 0
        ComplexType = 1
        Collection = 2
    End Enum

    Enum UpdateSemantics
        PUT = 0
        PATCH = 1
    End Enum

    Class PageLinks
        Public currentLink As DataServiceQueryContinuation(Of Document) = Nothing
        Public prevLink As DataServiceQueryContinuation(Of Document) = Nothing
        Public nextLink As DataServiceQueryContinuation(Of Document) = Nothing

        Public Sub New(ByVal cLink As DataServiceQueryContinuation(Of Document), ByVal pLink As DataServiceQueryContinuation(Of Document), ByVal nLink As DataServiceQueryContinuation(Of Document))
            currentLink = cLink
            prevLink = pLink
            nextLink = nLink
        End Sub
    End Class
    Class ServiceLayerService
        Public Shared Function GetInstance() As ServiceLayerService
            If s_Instance Is Nothing Then
                s_Instance = New ServiceLayerService()
            End If

            Return s_Instance
        End Function

        Private _clientCertificate As X509Certificate = Nothing
        Public Property ClientCertificate As X509Certificate
            Get
                Return _clientCertificate
            End Get
            Set(value As X509Certificate)
                If value Is Nothing Then

                    _clientCertificate = X509Certificate.CreateFromCertFile("C:\Download\GitLocal\cis_source1\B1ToCIS_WCF\bin\server.crt")
                Else
                    _clientCertificate = value

                End If
            End Set
        End Property
        Private Sub New()

            'ClientCertificate = X509Certificate.CreateFromCertFile("C:\Download\GitLocal\cis_source1\B1ToCIS_WCF\bin\server.crt")
        End Sub

        Private Shared s_Instance As ServiceLayerService = Nothing
        Private strCurrentServerURL As String = String.Empty
        Private strCurrentSessionGUID As String = String.Empty
        Private strCurrentRouteIDString As String = String.Empty
        Private currentServiceContainer As B1ServiceLayer_1.SAPB1.ServiceLayer = Nothing
        Private currentDefaultPagingSizing As Integer = 10
        Private sbHttpRequestHeaders As StringBuilder = New StringBuilder()
        Private sbHttpResponseHeaders As StringBuilder = New StringBuilder()
        Private currentPage As Integer = -1
        Private pageLinksList As Hashtable = New Hashtable()


        Public Function GetCurrentPagingSize() As Integer
            Return currentDefaultPagingSizing
        End Function

        Private Function GetPropertyType(ByVal prop As ODataProperty) As PropertyType
            Dim retType As PropertyType = PropertyType.SimpleEdmx

            If prop.Value IsNot Nothing Then
                Dim propType As Type = prop.Value.[GetType]()

                Select Case propType.Name
                    Case "ODataComplexValue"
                        retType = PropertyType.ComplexType
                    Case "ODataCollectionValue"
                        retType = PropertyType.Collection
                    Case Else
                End Select
            End If

            Return retType
        End Function
        Private Function RebuildComplexValue(ByVal source As ODataComplexValue) As ODataComplexValue
            Dim newVal As ODataComplexValue = New ODataComplexValue()
            newVal.TypeName = source.TypeName
            Dim complexSons As List(Of ODataProperty) = source.Properties.ToList()
            Dim filteredSons As List(Of ODataProperty) = New List(Of ODataProperty)()

            For Each prop As ODataProperty In complexSons
                Dim retType As PropertyType = GetPropertyType(prop)

                Select Case retType
                    Case PropertyType.SimpleEdmx

                        If prop.Value IsNot Nothing Then

                            If prop.Value.[GetType]().Name = "Int32" Then
                                Dim bInclude As Boolean = False

                                Try
                                    Dim val As Integer = Convert.ToInt32(prop.Value)
                                    bInclude = (0 <> val)
                                Catch __unusedException1__ As Exception
                                End Try

                                If bInclude Then filteredSons.Add(prop)
                            Else
                                filteredSons.Add(prop)
                            End If
                        End If

                    Case PropertyType.ComplexType
                        Dim comx As ODataComplexValue = RebuildComplexValue(CType(prop.Value, ODataComplexValue))

                        If comx.Properties.Count() > 0 Then
                            prop.Value = comx
                            filteredSons.Add(prop)
                        End If

                    Case PropertyType.Collection
                        Dim coll As ODataCollectionValue = RebuildCollectionValue(CType(prop.Value, ODataCollectionValue))
                        Dim listSubs As List(Of ODataComplexValue) = CType(coll.Items, List(Of ODataComplexValue))

                        If listSubs.Count > 0 Then
                            prop.Value = coll
                            filteredSons.Add(prop)
                        End If

                    Case Else
                End Select
            Next

            newVal.Properties = filteredSons
            Return newVal
        End Function

        Private Function RebuildCollectionValue(ByVal source As ODataCollectionValue) As ODataCollectionValue
            Dim newVal As ODataCollectionValue = New ODataCollectionValue()
            newVal.TypeName = source.TypeName
            Dim listComplexValues As List(Of ODataComplexValue) = New List(Of ODataComplexValue)()

            For Each complex As ODataComplexValue In source.Items
                Dim comx As ODataComplexValue = RebuildComplexValue(complex)
                listComplexValues.Add(comx)
            Next

            newVal.Items = listComplexValues
            Return newVal
        End Function

        Private Function FilterNullValues(ByVal listSource As List(Of ODataProperty), Optional ByVal bIgnore As Boolean = False) As List(Of ODataProperty)
            Dim listResults As List(Of ODataProperty) = New List(Of ODataProperty)()

            If bIgnore Then

                For Each prop As ODataProperty In listSource
                    Dim retType As PropertyType = GetPropertyType(prop)

                    Select Case retType
                        Case PropertyType.SimpleEdmx
                            If prop.Value IsNot Nothing Then listResults.Add(prop)
                        Case PropertyType.ComplexType
                            Dim complex As ODataComplexValue = RebuildComplexValue(CType(prop.Value, ODataComplexValue))

                            If complex.Properties.Count() > 0 Then
                                prop.Value = complex
                                listResults.Add(prop)
                            End If

                        Case PropertyType.Collection
                            Dim coll As ODataCollectionValue = RebuildCollectionValue(CType(prop.Value, ODataCollectionValue))
                            Dim listSubs As List(Of ODataComplexValue) = CType(coll.Items, List(Of ODataComplexValue))

                            If listSubs.Count > 0 Then
                                prop.Value = coll
                                listResults.Add(prop)
                            End If

                        Case Else
                    End Select
                Next
            Else
                listResults.AddRange(listSource)
            End If

            Return listResults
        End Function
        Public Function TestConnection() As Boolean
            Dim oAdminfo As Jayrock.Json.JsonObject, bConnected As Boolean

            If currentServiceContainer Is Nothing Then
                Return False
            Else
                'Test Connection here

                Try
                    oAdminfo = Get_PostJson("POST", "")
                    If IsNothing(oAdminfo) Then
                        bConnected = False
                    Else
                        bConnected = True
                    End If
                Catch ex As Exception
                    bConnected = False
                End Try


                Return bConnected
            End If

        End Function

        Public Sub InitServiceContainer(ByVal strServerURL As String)


            If strServerURL.EndsWith("/") Then
                strCurrentServerURL = strServerURL
            Else
                strCurrentServerURL = strServerURL & "/"
            End If

            If currentServiceContainer Is Nothing Then
                Dim service As Uri = New Uri(strCurrentServerURL)
                currentServiceContainer = New B1ServiceLayer_1.SAPB1.ServiceLayer(service)

                If currentServiceContainer IsNot Nothing Then
                    currentServiceContainer.Format.UseJson()
                    currentServiceContainer.Format.UseJson()
                    currentServiceContainer.IgnoreMissingProperties = True
                    currentServiceContainer.Configurations.RequestPipeline.OnEntryStarting(Function(arg)

                                                                                               If Not (TypeOf arg.Entity Is BusinessPartner) Then
                                                                                                   arg.Entry.Properties = FilterNullValues(arg.Entry.Properties.ToList(), True)
                                                                                               End If
                                                                                           End Function)
                    'Attach or revise the headers for carring the sesssion id, or set the paging size.


                    'currentServiceContainer.SendingRequest += AddressOf currentServiceContainer_SendingRequest 
                    AddHandler currentServiceContainer.SendingRequest, AddressOf currentServiceContainer_SendingRequest
                    'currentServiceContainer.ReceivingResponse += AddressOf currentServiceContainer_ReceivingResponse
                    AddHandler currentServiceContainer.ReceivingResponse, AddressOf currentServiceContainer_ReceivingResponse


                    currentServiceContainer.MergeOption = MergeOption.OverwriteChanges
                    'SSL, TLS certificate
                    'AddHandler ServicePointManager.ServerCertificateValidationCallback, AddressOf RemoteSSLTLSCertificateValidate
                    ServicePointManager.ServerCertificateValidationCallback = AddressOf RemoteSSLTLSCertificateValidate




                    'ServicePointManager.SecurityProtocol = ServicePointManager.SecurityProtocol Or SecurityProtocolType.Tls 'Or SecurityProtocolType.Tls11 Or SecurityProtocolType.Tls12
                    'ServicePointManager.ServerCertificateValidationCallback = New RemoteCertificateValidationCallback(AddressOf RemoteSSLTLSCertificateValidate) 'AddressOf AllwaysGoodCertificate
                    'ServicePointManager.Expect100Continue = False 'default is true




                End If
            End If
        End Sub
        Private Sub currentServiceContainer_ReceivingResponse(ByVal sender As Object, ByVal e As ReceivingResponseEventArgs)
            If e.ResponseMessage Is Nothing Then Return
            Dim strMessage As String = e.ResponseMessage.GetHeader("Set-Cookie")

            If False = String.IsNullOrEmpty(strMessage) Then
                Dim idx As Integer = strMessage.IndexOf("ROUTEID=")

                If idx > 0 Then
                    Dim strSubString As String = strMessage.Substring(idx)
                    Dim idxSplitter As Integer = strSubString.IndexOf(";")

                    If idxSplitter > 0 Then
                        strCurrentRouteIDString = strSubString.Substring(0, idxSplitter)
                    Else
                        strCurrentRouteIDString = String.Empty
                    End If
                End If
            End If

            BuildResponseStringContent(e.ResponseMessage)
        End Sub

        Private Function CreateHeaderItem(ByVal strName As String, ByVal strValue As String) As String
            Dim strFormat As String = "{0} : {1}" & vbLf
            Return String.Format(strFormat, strName, strValue)
        End Function

        Private Sub BuildResponseStringContent(ByVal response As IODataResponseMessage)
            Try


                sbHttpResponseHeaders.Clear()

                If response IsNot Nothing Then
                    sbHttpResponseHeaders.Append(CreateHeaderItem("StatusCode", response.StatusCode.ToString()))
                    If response.GetHeader("DataServiceVersion") <> "" Then sbHttpResponseHeaders.Append(CreateHeaderItem("DataServiceVersion", response.GetHeader("DataServiceVersion")))
                    If response.GetHeader("Date") <> "" Then sbHttpResponseHeaders.Append(CreateHeaderItem("Date", response.GetHeader("Date")))
                    sbHttpResponseHeaders.Append(vbLf & vbLf)
                End If


                Dim s As String = response.StatusCode
                If s = "502" Or s = "500" Or s = "400" Then
                    Dim ex As New Exception("BuildResponseStringContent status: " & response.StatusCode)
                    Throw ex

                End If


            Catch ex As Exception

                Throw ex

            End Try

        End Sub

        Private Sub BuildRequestStringContent(ByVal request As HttpWebRequest)
            sbHttpRequestHeaders.Clear()

            If request IsNot Nothing Then
                sbHttpRequestHeaders.Append(CreateHeaderItem("Method", request.Method.ToString()))
                sbHttpRequestHeaders.Append(CreateHeaderItem("RequestUri", request.RequestUri.ToString()))
                sbHttpRequestHeaders.Append(CreateHeaderItem("Accept", request.Accept))
                sbHttpRequestHeaders.Append(CreateHeaderItem("Keep-Alive", request.KeepAlive.ToString()))
                sbHttpRequestHeaders.Append(CreateHeaderItem("ContentType", request.ContentType))
                sbHttpRequestHeaders.Append(CreateHeaderItem("ContentLength", request.ContentLength.ToString()))
                sbHttpRequestHeaders.Append(CreateHeaderItem("Connection", request.Connection))
                sbHttpRequestHeaders.Append(CreateHeaderItem("UserAgent", request.UserAgent))
                sbHttpRequestHeaders.Append(CreateHeaderItem("Timeout", request.Timeout.ToString()))
                sbHttpRequestHeaders.Append(CreateHeaderItem("ProtocolVersion", request.ProtocolVersion.ToString()))
                sbHttpRequestHeaders.Append(CreateHeaderItem("Cookie", request.Headers("Cookie")))
                sbHttpRequestHeaders.Append(CreateHeaderItem("Prefer", request.Headers("Prefer")))
                sbHttpRequestHeaders.Append(vbLf & vbLf)


            End If
        End Sub

        Public Function GetRequestHeaders() As String
            Return sbHttpRequestHeaders.ToString()
        End Function

        Public Function GetResponsetHeaders() As String
            Return sbHttpResponseHeaders.ToString()
        End Function
        Private Sub currentServiceContainer_SendingRequest(ByVal sender As Object, ByVal e As System.Data.Services.Client.SendingRequestEventArgs)
            Dim request As HttpWebRequest = CType(e.Request, HttpWebRequest)
            Dim s As String

            Try


                If request IsNot Nothing Then
                    request.Accept = "application/json;odata=minimalmetadata"
                    request.KeepAlive = True
                    request.ServicePoint.Expect100Continue = False
                    request.AllowAutoRedirect = True
                    request.ContentType = "application/json;odata=minimalmetadata;charset=utf8"
                    request.Timeout = 10000000

                    If False = String.IsNullOrEmpty(strCurrentSessionGUID) Then
                        Dim strB1Session As String = "B1SESSION=" & strCurrentSessionGUID
                        If Not String.IsNullOrEmpty(strCurrentRouteIDString) Then strB1Session += "; " & strCurrentRouteIDString
                        e.RequestHeaders.Add("Cookie", strB1Session)
                    End If

                    e.RequestHeaders.Add("Prefer", "odata.maxpagesize=" & currentDefaultPagingSizing.ToString())
                    BuildRequestStringContent(request)

                Else
                    Throw New Exception("Failed to intercept the sending request")
                End If


            Catch ex As Exception
                s = "currentServiceContainer_SendingRequest" & ex.Message & " " & ex.StackTrace
                Trace.WriteLine(s)
                Dim ex1 As New Exception(s)

            End Try
        End Sub
        Private Shared Function RemoteSSLTLSCertificateValidate(ByVal sender As Object, ByVal cert As X509Certificate, ByVal chain As X509Chain, ByVal ssl As SslPolicyErrors) As Boolean

            Return True
        End Function
        Public Sub ReinitPages()
            currentPage = -1
            pageLinksList = New Hashtable()
        End Sub

        Public Function GetCurrentPage() As Integer
            Return currentPage
        End Function
        Public Function LoginServer_1(ByVal cred As SboCred) As B1Session
            Dim session As B1Session = Nothing, s As String, obj, objBody As Jayrock.Json.JsonObject

            Try
                s = " - before session"

                strCurrentSessionGUID = String.Empty
                Dim login As Uri = New Uri(strCurrentServerURL & "Login")

                objBody = New Jayrock.Json.JsonObject
                objBody.Add("UserName", cred.UserName)
                objBody.Add("Password", cred.Password)
                objBody.Add("CompanyDB", cred.CompanyDB)

                Try

                    s = "session: " & cred.UserName & " " & cred.CompanyDB & " " & login.ToString

                    obj = POST_Login("POST", strCurrentServerURL & "Login", objBody.ToString)


                Catch ex As Exception
                    Dim ex1 As New Exception(s & " " & ex.Message & " " & ex.StackTrace)
                    Throw ex1
                End Try


                If session IsNot Nothing Then
                    strCurrentSessionGUID = obj("SessionId")
                End If

            Catch ex As Exception
                'strCurrentSessionGUID = String.Empty
                Dim ex1 As New Exception("LoginServer: Verify Case Sensitive B1 Credentials - " & ex.Message & " " & ex.StackTrace)
                Throw ex1
            End Try

            Return session
        End Function
        Public Function LoginServer(ByVal cred As SboCred) As B1Session
            Dim session As B1Session = Nothing, s As String, obj, objBody As Jayrock.Json.JsonObject, o As Object

            Try
                s = " - before session"

                strCurrentSessionGUID = String.Empty
                Dim login As Uri = New Uri(strCurrentServerURL & "Login")
                Dim body As BodyOperationParameter() = New BodyOperationParameter(2) {}
                body(0) = New BodyOperationParameter("UserName", cred.UserName)
                body(1) = New BodyOperationParameter("Password", cred.Password)
                body(2) = New BodyOperationParameter("CompanyDB", cred.CompanyDB)
                Try

                    s = "session: " & cred.UserName & " " & cred.CompanyDB & " " & login.ToString

                    session = CType(currentServiceContainer.Execute(Of B1Session)(login, "POST", True, body).SingleOrDefault(), B1Session)



                Catch ex As Exception
                    Dim ex1 As New Exception(s & " " & ex.Message & " " & ex.StackTrace)
                    Throw ex1
                End Try


                If session IsNot Nothing Then
                    strCurrentSessionGUID = session.SessionId
                End If

            Catch ex As Exception
                'strCurrentSessionGUID = String.Empty
                Dim ex1 As New Exception("LoginServer: Verify Case Sensitive B1 Credentials - " & ex.Message & " " & ex.StackTrace)
                Throw ex1
            End Try

            Return session
        End Function

        Public Sub LogoutServer()
            If Not String.IsNullOrEmpty(strCurrentSessionGUID) Then

                Try
                    Dim strRequstCmd As String = strCurrentServerURL & "Logout"
                    Dim cmdQuery As Uri = New Uri(strRequstCmd)
                    Dim strCommandType As String = "POST"
                    Dim queryOptions As UriOperationParameter() = Nothing
                    currentServiceContainer.Execute(cmdQuery, strCommandType, queryOptions)
                    strCurrentSessionGUID = String.Empty
                Catch ex As Exception
                End Try
            End If
        End Sub

        Public Sub SetPagingSize(ByVal pgSize As Integer)
            currentDefaultPagingSizing = pgSize
        End Sub

        Public Function GetOrdersCount() As Integer
            Return currentServiceContainer.Orders.Count()
        End Function
        Public Function GetShipToTaxRate(CardCode As String, Address As String) As Double
            Dim listCodes As ArrayList = New ArrayList()
            Dim ShipCode, sFilter, s, taxcode As String, response As Object, taxrate As Double = 0
            Dim bp As BusinessPartner, BPAddress As BPAddress

            sFilter = "?$filter=CardCode eq '" & CardCode.Trim & "' and Address eq '" & Address & "'"


            If Not String.IsNullOrEmpty(strCurrentSessionGUID) Then

                Try

                    bp = GetBP(CardCode)
                    taxcode = String.Empty
                    For Each BPAddress In bp.BPAddresses
                        If BPAddress.AddressType = "bo_ShipTo" Then
                            If BPAddress.AddressName = Address Then
                                If IsNothing(BPAddress.TaxCode) Then
                                    'Do Nothing
                                Else
                                    taxcode = BPAddress.TaxCode
                                    Exit For
                                End If
                            End If
                        End If
                    Next

                    If taxcode = String.Empty Then
                        taxrate = 0
                        Return taxrate
                    End If

                    taxrate = GetSalesTaxRate(taxcode)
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

                    s = "GetShipToTaxRate - Execute: " & ex.Message & " " & ex.InnerException.Message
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
        Public Function GetBusinessShippingCode(sShipname As String) As String
            Dim listCodes As ArrayList = New ArrayList()
            Dim ShipCode, sFilter As String

            sFilter = "Name eq '" & sShipname.Trim & "'"

            Try
                Dim interRsltCodes As DataServiceQuery(Of ShippingType) = currentServiceContainer.ShippingTypes
                interRsltCodes = interRsltCodes.AddQueryOption("$select", "Code")
                interRsltCodes = interRsltCodes.AddQueryOption("$filter", sFilter)
                Dim rsltCodes As List(Of ShippingType) = interRsltCodes.ToList()

                For Each st As ShippingType In rsltCodes
                    listCodes.Add(st.Code)
                Next

                ShipCode = listCodes(0)

            Catch ex As Exception
                Throw ex
            End Try

            Return ShipCode
        End Function
        Public Function GetBusinessPartnerCardCodeList() As ArrayList
            Dim listCardCodes As ArrayList = New ArrayList()

            Try
                Dim interRsltBPs As DataServiceQuery(Of BusinessPartner) = currentServiceContainer.BusinessPartners
                interRsltBPs = interRsltBPs.AddQueryOption("$select", "CardCode")
                interRsltBPs = interRsltBPs.AddQueryOption("$filter", "CardType eq 'cCustomer'")
                currentDefaultPagingSizing = currentServiceContainer.BusinessPartners.Count()
                Dim rsltBPs As List(Of BusinessPartner) = interRsltBPs.ToList()

                For Each bp As BusinessPartner In rsltBPs
                    listCardCodes.Add(bp.CardCode)
                Next

            Catch ex As Exception
                Throw ex
            End Try

            Return listCardCodes
        End Function
        Public Function Get_Branch_BPLId(BPLName As String) As Integer
            Dim listBranchItems As ArrayList = New ArrayList(), s As String
            Dim interRsltBranch As DataServiceQuery(Of Branch)
            Dim sFilter As String, iBPLId As Integer

            sFilter = "BPLName eq '" & BPLName.Trim & "'"

            Try
                interRsltBranch = currentServiceContainer.Branches '
                interRsltBranch = interRsltBranch.AddQueryOption("$select", "BPLId") 'This proccesses the call to SL?
                interRsltBranch = interRsltBranch.AddQueryOption("$filter", sFilter)
                currentDefaultPagingSizing = currentServiceContainer.Branches.Count()
                Dim rsltBranch As List(Of Branch) = interRsltBranch.ToList()


                Try
                    'iBPLId = rsltBranch(0)

                Catch ex As Exception

                End Try



            Catch ex As Exception
                s = "Get_Branch_BPLId: " & ex.Message
                Dim ex1 As New Exception(s)
                Throw ex1
            End Try


        End Function
        Public Function Get_Branch_Items() As ArrayList
            Dim listBranchItems As ArrayList = New ArrayList(), s As String
            Dim interRsltBranch As DataServiceQuery(Of Branch)

            Try
                interRsltBranch = currentServiceContainer.Branches '.Branches is already populated somehow.
                interRsltBranch = interRsltBranch.AddQueryOption("$select", "Code") 'This proccesses the call to SL?
                currentDefaultPagingSizing = currentServiceContainer.Branches.Count()
                Dim rsltBranch As List(Of Branch) = interRsltBranch.ToList()

                For Each item As Branch In rsltBranch
                    listBranchItems.Add(item)
                Next


                Return listBranchItems

            Catch ex As Exception
                s = "Get_Branch_Items: " & ex.Message
                Dim ex1 As New Exception(s)


                Throw ex1
            End Try


        End Function
        Public Function Get_States() As ArrayList
            Dim listStates As ArrayList = New ArrayList()

            Try
                Dim queryStates As DataServiceQuery(Of State) = currentServiceContainer.States


                'queryStates = queryStates.AddQueryOption("$select", "Code")
                currentDefaultPagingSizing = 500
                Dim rsltQueryStates As List(Of State) = queryStates.ToList

                For Each item As State In rsltQueryStates
                    listStates.Add(item.Code)
                Next

            Catch ex As Exception
                Throw ex
            End Try

            Return listStates
        End Function
        Public Function Get_JC1_CONFIG_Items() As ArrayList
            Dim listConfigItems As ArrayList = New ArrayList()

            Try
                Dim interRsltConfig As DataServiceQuery(Of JC1_CONFIG) = currentServiceContainer.U_JC1_CONFIG
                'interRsltConfig = interRsltConfig.AddQueryOption("$select", "ItemCode")
                currentDefaultPagingSizing = currentServiceContainer.U_JC1_CONFIG.Count()
                Dim rsltConfig As List(Of JC1_CONFIG) = interRsltConfig.ToList()

                For Each cfg As JC1_CONFIG In rsltConfig
                    listConfigItems.Add(cfg)
                Next

            Catch ex As Exception
                Throw ex
            End Try

            Return listConfigItems
        End Function
        Public Function GetStageID(sCode As String) As String

            Dim sSelect, StageID As String, sFilter As String
            Dim oStage As SAPB1.RouteStage
            Dim interRsltStage As DataServiceQuery(Of RouteStage)

            Try


                sSelect = "InternalNumber"
                sFilter = "Code eq '" & sCode.Trim & "'"


                'interRsltStage = interRsltStage.AddQueryOption("$select", sSelect)
                interRsltStage = currentServiceContainer.RouteStages()
                interRsltStage = interRsltStage.AddQueryOption("$select", sSelect)
                interRsltStage = interRsltStage.AddQueryOption("$filter", sFilter)
                'currentDefaultPagingSizing = currentServiceContainer.Items.Count()
                Dim rsltStage As List(Of RouteStage) = interRsltStage.ToList()

                Try
                    oStage = rsltStage(0)
                    StageID = oStage.Code
                Catch ex As Exception
                    StageID = ""
                End Try

                Return StageID


            Catch ex As Exception
                Dim ex1 As New Exception("GetStageID: " & ex.Message)
                Throw ex1
            End Try


        End Function
        Public Function GetSalesTaxRate(sTaxCode As String) As Double

            Dim sSelect As String, taxrate As Double, sFilter As String
            Dim oSalesTaxCode As SAPB1.SalesTaxCode
            Dim interRsltSalesTaxCode As DataServiceQuery(Of SalesTaxCode)

            Try
                sSelect = "Code,Rate"
                sFilter = "Code eq '" & sTaxCode & "'"


                'interRsltSalesTaxCode = interRsltSalesTaxCode.AddQueryOption("$select", sSelect)
                interRsltSalesTaxCode = currentServiceContainer.SalesTaxCodes()
                interRsltSalesTaxCode = interRsltSalesTaxCode.AddQueryOption("$select", sSelect)
                interRsltSalesTaxCode = interRsltSalesTaxCode.AddQueryOption("$filter", sFilter)
                'currentDefaultPagingSizing = currentServiceContainer.Items.Count()
                Dim rsltSalesTaxCode As List(Of SalesTaxCode) = interRsltSalesTaxCode.ToList()

                Try
                    oSalesTaxCode = rsltSalesTaxCode(0)
                    taxrate = oSalesTaxCode.Rate
                Catch ex As Exception
                    taxrate = 0
                End Try

                Return taxrate


            Catch ex As Exception
                Dim ex1 As New Exception("GetSalesTaxRate: " & ex.Message)
                Throw ex1
            End Try


        End Function


        Public Function GetCurrencyCode(sFilter As String, sCurrName As String) As String

            Dim sSelect, sCode As String
            Dim oCurrency As SAPB1.Currency
            Dim interRsltCurrency As DataServiceQuery(Of Currency)

            Try


                sSelect = "Code,Name"


                'interRsltCurrency = interRsltCurrency.AddQueryOption("$select", sSelect)
                interRsltCurrency = currentServiceContainer.Currencies()
                interRsltCurrency = interRsltCurrency.AddQueryOption("$select", sSelect)
                interRsltCurrency = interRsltCurrency.AddQueryOption("$filter", sFilter)
                'currentDefaultPagingSizing = currentServiceContainer.Items.Count()
                Dim rsltCurrency As List(Of Currency) = interRsltCurrency.ToList()

                Try
                    oCurrency = rsltCurrency(0)
                    sCode = oCurrency.Code
                Catch ex As Exception
                    sCode = ""
                End Try

                Return sCode


            Catch ex As Exception
                Dim ex1 As New Exception("GetCurrencyCode: " & ex.Message)
                Throw ex1
            End Try


        End Function
        Public Function GetNextBOMID_SL() As String

            Dim oItem As SAPB1.Item, sMaxBOM As String
            Dim rsltItems As List(Of Item)
            Dim sFilter, sSelect, sOrderby, Top As String

            Try

                sFilter = "startswith(ItemCode, 'CBM')"
                sSelect = "ItemCode"
                sOrderby = "ItemCode desc"
                Top = "1"


                Dim interRsltItems As DataServiceQuery(Of Item) = currentServiceContainer.Items

                interRsltItems = interRsltItems.AddQueryOption("$filter", sFilter)
                interRsltItems = interRsltItems.AddQueryOption("$select", sSelect)
                interRsltItems = interRsltItems.AddQueryOption("$orderby", sOrderby)
                interRsltItems = interRsltItems.AddQueryOption("$top", Top)

                'currentDefaultPagingSizing = currentServiceContainer.Items.Count()

                rsltItems = interRsltItems.ToList()
                If interRsltItems.Count = 0 Then
                    rsltItems = Nothing
                    sMaxBOM = ""
                Else
                    rsltItems = interRsltItems.ToList()
                    sMaxBOM = rsltItems(0).ItemCode
                End If

                Return sMaxBOM

            Catch ex As Exception
                Dim ex1 As New Exception("GetNextBOMID_SL: " & ex.Message)
                Throw ex1
            End Try


        End Function
        Public Function GetItemsByAggregate(sFilter As String, sApply As String) As String

            Dim oItem As SAPB1.Item, sMaxBOM As String
            Dim rsltItems As List(Of Item)

            ''''Couldn't get this to work. 
            ''''interRsltItems = interRsltItems.AddQueryOption("$apply", sApply) FAILS!!!!
            ''''The following works in Postman
            ''''https://hanab1vm2:50000/b1s/v1/Items?$apply=aggregate(ItemCode with max as MaxItemCode)&$filter=startswith(ItemCode,'CBM')


            Try

                'sFilter = "ItemCode eq '" & sItemCode.Trim & "'"
                'sSelect = "ItemCode" 


                Dim interRsltItems As DataServiceQuery(Of Item) = currentServiceContainer.Items
                If sApply <> "" Then
                    'interRsltItems = interRsltItems.AddQueryOption("$apply", sApply)
                End If
                'If sSelect.Trim <> "" Then
                '    interRsltItems = interRsltItems.AddQueryOption("$select", sSelect)
                'End If
                If sFilter.Trim <> "" Then
                    interRsltItems = interRsltItems.AddQueryOption("$filter", sFilter)
                End If

                'currentDefaultPagingSizing = currentServiceContainer.Items.Count()


                Try
                    rsltItems = interRsltItems.ToList()
                    If interRsltItems.Count = 0 Then
                        rsltItems = Nothing
                        sMaxBOM = ""
                    Else
                        rsltItems = interRsltItems.ToList()
                        sMaxBOM = ""

                    End If
                Catch ex As Exception
                    Return ""
                End Try

                Return sMaxBOM

            Catch ex As Exception
                Dim ex1 As New Exception("GetItemsByFilter: " & ex.Message)
                Throw ex1
            End Try


        End Function
        Public Function GetItemsByFilter(sFilter As String, sSelect As String, Optional sApply As String = "") As List(Of Item)

            Dim oItem As SAPB1.Item
            Dim rsltItems As List(Of Item)

            Try

                'sFilter = "ItemCode eq '" & sItemCode.Trim & "'"
                'sSelect = "ItemCode" 


                Dim interRsltItems As DataServiceQuery(Of Item) = currentServiceContainer.Items
                If sSelect.Trim <> "" Then
                    interRsltItems = interRsltItems.AddQueryOption("$select", sSelect)
                End If
                If sFilter.Trim <> "" Then
                    interRsltItems = interRsltItems.AddQueryOption("$filter", sFilter)
                End If
                If sApply <> "" Then
                    interRsltItems = interRsltItems.AddQueryOption("$apply", sApply)
                End If
                'currentDefaultPagingSizing = currentServiceContainer.Items.Count()



                If interRsltItems.Count = 0 Then
                    rsltItems = Nothing
                Else
                    rsltItems = interRsltItems.ToList()
                End If

                Return rsltItems



            Catch ex As Exception
                Dim ex1 As New Exception("GetItemsByFilter: " & ex.Message)
                Throw ex1
            End Try


        End Function
        Public Function GetOneBOM(sBOM As String, Optional sSelect As String = "") As SAPB1.ProductTree
            Dim sFilter As String
            Dim oBOM As SAPB1.ProductTree
            Try

                sFilter = "TreeCode eq '" & sBOM.Trim & "'"


                Dim interRsltItems As DataServiceQuery(Of ProductTree) = currentServiceContainer.ProductTrees
                If sSelect.Trim <> "" Then
                    interRsltItems = interRsltItems.AddQueryOption("$select", sSelect)
                End If
                interRsltItems = interRsltItems.AddQueryOption("$filter", sFilter)
                'currentDefaultPagingSizing = currentServiceContainer.Items.Count()
                Dim rsltItems As List(Of ProductTree) = interRsltItems.ToList

                If rsltItems.Count = 0 Then
                    Dim ex1 As New Exception("GetOneBOM: BOM not found - " & sBOM)
                    Throw ex1

                Else
                    oBOM = rsltItems(0)
                End If

            Catch ex As Exception
                Dim ex1 As New Exception("GetOneBOM: " & ex.Message)
                Throw ex1
            End Try

            Return oBOM
        End Function
        Public Function GetOneBP(sCardCode As String, Optional sSelect As String = "") As SAPB1.BusinessPartner

            Dim listItemCodes As ArrayList = New ArrayList(), sFilter
            Dim oBP As SAPB1.BusinessPartner
            Try

                sFilter = "CardCode eq '" & sCardCode.Trim & "'"


                Dim interRsltItems As DataServiceQuery(Of BusinessPartner) = currentServiceContainer.BusinessPartners
                If sSelect.Trim <> "" Then
                    interRsltItems = interRsltItems.AddQueryOption("$select", sSelect)
                End If
                interRsltItems = interRsltItems.AddQueryOption("$filter", sFilter)
                'currentDefaultPagingSizing = currentServiceContainer.Items.Count()
                Dim rsltItems As List(Of BusinessPartner) = interRsltItems.ToList()

                If rsltItems.Count > 0 Then
                    oBP = rsltItems(0)
                Else
                    oBP = Nothing
                End If


            Catch ex As Exception
                Dim ex1 As New Exception("GetOneItem: " & ex.Message)
                Throw ex1
            End Try

            Return oBP
        End Function
        Public Function GetOneItem(sItemCode As String, Optional sSelect As String = "") As SAPB1.Item

            Dim sFilter As String
            Dim oItem As SAPB1.Item
            Try

                sFilter = "ItemCode eq '" & sItemCode.Trim & "'"


                Dim interRsltItems As DataServiceQuery(Of Item) = currentServiceContainer.Items
                If sSelect.Trim <> "" Then
                    interRsltItems = interRsltItems.AddQueryOption("$select", sSelect)
                End If
                interRsltItems = interRsltItems.AddQueryOption("$filter", sFilter)
                'currentDefaultPagingSizing = currentServiceContainer.Items.Count()
                Dim rsltItems As List(Of Item) = interRsltItems.ToList()

                If rsltItems.Count > 0 Then
                    oItem = rsltItems(0)
                Else
                    oItem = Nothing
                End If


            Catch ex As Exception
                Dim ex1 As New Exception("GetOneItem: " & ex.Message)
                Throw ex1
            End Try

            Return oItem
        End Function
        Public Function GetItemsItemCodeList() As ArrayList
            Dim listItemCodes As ArrayList = New ArrayList()

            Try
                Dim interRsltItems As DataServiceQuery(Of Item) = currentServiceContainer.Items
                interRsltItems = interRsltItems.AddQueryOption("$select", "ItemCode")
                currentDefaultPagingSizing = currentServiceContainer.Items.Count()
                Dim rsltItems As List(Of Item) = interRsltItems.ToList()

                For Each itm As Item In rsltItems
                    listItemCodes.Add(itm.ItemCode)
                Next

            Catch ex As Exception
                Throw ex
            End Try

            Return listItemCodes
        End Function
        Public Function GetTaxCodeList() As ArrayList
            Dim listTaxCodes As ArrayList = New ArrayList()

            Try
                currentDefaultPagingSizing = currentServiceContainer.SalesTaxCodes.Count()

                For Each tc As SalesTaxCode In currentServiceContainer.SalesTaxCodes
                    listTaxCodes.Add(tc.Code)
                Next

            Catch ex As Exception
                Throw ex
            End Try

            Return listTaxCodes
        End Function
        Public Function Get_PathAdmin() As CISDLL.B1ServiceLayer_1.SAPB1.PathAdmin
            Dim listAdmininfo As ArrayList = New ArrayList(), s As String
            'Dim interRsltAdmininfo As DataServiceQuery(Of AdminInfo)
            Dim response As QueryOperationResponse(Of PathAdmin) = Nothing


            Try

                If Not String.IsNullOrEmpty(strCurrentSessionGUID) Then

                    Try
                        Dim strRequstCmd As String = strCurrentServerURL & "CompanyService_GetPathAdmin"
                        Dim cmdQuery As Uri = New Uri(strRequstCmd)
                        Dim strCommandType As String = "POST"
                        Dim queryOptions As UriOperationParameter() = Nothing
                        response = currentServiceContainer.Execute(Of PathAdmin)(cmdQuery, strCommandType, True, queryOptions)
                        'strCurrentSessionGUID = String.Empty
                    Catch ex As Exception

                        s = "Get_Admininfo - Execute: " & ex.Message
                        Dim ex1 As New Exception(s)
                        Throw ex1
                    End Try

                Else

                    s = "Get_Admininfo: No B1 Session!"
                    Dim ex1 As New Exception(s)
                    Throw ex1

                End If

                Return response.Single


            Catch ex As Exception
                s = "Get_Admininfo: " & ex.Message
                Dim ex1 As New Exception(s)
                Throw ex1
            End Try


        End Function
        Public Function GetItemPrice(ItemPriceParams As SAPB1.ItemPriceParams) As CISDLL.B1ServiceLayer_1.SAPB1.ItemPriceReturnParams
            Dim listAdmininfo As ArrayList = New ArrayList(), s As String
            'Dim interRsltAdmininfo As DataServiceQuery(Of AdminInfo)
            Dim response As CISDLL.B1ServiceLayer_1.SAPB1.ItemPriceReturnParams


            Try

                If Not String.IsNullOrEmpty(strCurrentSessionGUID) Then

                    Try
                        Dim strRequstCmd As String = strCurrentServerURL & "CompanyService_GetItemPrice"
                        Dim cmdQuery As Uri = New Uri(strRequstCmd)

                        Dim body As BodyOperationParameter() = New BodyOperationParameter(0) {}
                        body(0) = New BodyOperationParameter("ItemPriceParams", ItemPriceParams)

                        Dim strCommandType As String = "POST"
                        'Dim queryOptions As UriOperationParameter() '= Nothing
                        response = currentServiceContainer.Execute(Of ItemPriceReturnParams)(cmdQuery, strCommandType, True, body).SingleOrDefault
                        'strCurrentSessionGUID = String.Empty
                    Catch ex As Exception

                        s = "GetItemPrice - Execute: " & ex.Message & " " & ex.InnerException.Message
                        Dim ex1 As New Exception(s)
                        Throw ex1
                    End Try

                Else

                    s = "Get_Admininfo: No B1 Session!"
                    Dim ex1 As New Exception(s)
                    Throw ex1

                End If

                Return response


            Catch ex As Exception
                s = "Get_Admininfo: " & ex.Message & " " & ex.InnerException.Message
                Dim ex1 As New Exception(s)
                Throw ex1
            End Try


        End Function
        Public Function POST_Login(sMethod As String, strCommandType As String, Optional body As String = Nothing) As Jayrock.Json.JsonObject
            Dim listAdmininfo As ArrayList = New ArrayList(), s As String
            'Dim interRsltAdmininfo As DataServiceQuery(Of AdminInfo)
            Dim response As QueryOperationResponse(Of AdminInfo) = Nothing
            Dim queryOptions As UriOperationParameter() = Nothing
            Dim queryOption As UriOperationParameter, lenBody As Integer = 0
            Dim responseStream As Stream, streamRdr As StreamReader
            Dim strB1Session, data_in As String, oJsonReturn As Jayrock.Json.JsonObject
            Dim request As HttpWebRequest
            Dim httpResponse As HttpWebResponse
            Dim webResponse As WebResponse, strmBody As System.IO.Stream

            If Not IsNothing(body) Then
                lenBody = body.Length
            End If

            Try



                Try
                    Dim cmdQuery As Uri = New Uri(strCurrentServerURL & strCommandType)
                    request = DirectCast(WebRequest.Create(cmdQuery), HttpWebRequest)
                    request.Method = sMethod
                    request.ContentType = "application/json;odata=minimalmetadata;charset=utf8"
                    request.ContentLength = lenBody
                    request.Accept = "application/json;odata=minimalmetadata"
                    request.KeepAlive = True
                    request.ServicePoint.Expect100Continue = False
                    request.AllowAutoRedirect = True
                    'strB1Session = "B1SESSION=" & strCurrentSessionGUID
                    request.Timeout = 10000000

                    If Not String.IsNullOrEmpty(strCurrentRouteIDString) Then strB1Session += "; " & strCurrentRouteIDString
                    request.Headers.Add("Cookie", strB1Session)



                    'Add the body content
                    If Not IsNothing(body) Then
                        strmBody = request.GetRequestStream()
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



                    Try
                        oJsonReturn = CType(Jayrock.Json.Conversion.JsonConvert.Import(data_in), Jayrock.Json.JsonObject)
                    Catch ex As Exception
                        Dim ex1 As New Exception(" POST_Login - Invalid JSON Data")

                        Throw ex
                    End Try


                    'webClient.BaseAddress = strCurrentServerURL & "CompanyService_GetAdminInfo"



                    'response = currentServiceContainer.Execute(Of AdminInfo)(cmdQuery, strCommandType, True, queryOptions)
                    'strCurrentSessionGUID = String.Empty
                Catch ex As Exception

                    s = "POST_Login - Execute: " & ex.Message
                    Dim ex1 As New Exception(s)
                    Throw ex1
                End Try


                Return oJsonReturn


            Catch ex As Exception
                s = "POST_Login: " & ex.Message & " " & sMethod
                Dim ex1 As New Exception(s)
                Throw ex1
            End Try


        End Function
        Public Function Get_PostJson(strCommandType As String, sMethod As String, Optional body As String = Nothing, Optional ContentType As String = "") As Jayrock.Json.JsonObject
            Dim listAdmininfo As ArrayList = New ArrayList(), s, strError As String
            'Dim interRsltAdmininfo As DataServiceQuery(Of AdminInfo)
            Dim response As QueryOperationResponse(Of AdminInfo) = Nothing
            Dim queryOptions As UriOperationParameter() = Nothing
            Dim queryOption As UriOperationParameter, lenBody As Integer = 0
            Dim responseStream As Stream, streamRdr As StreamReader
            Dim strB1Session, data_in As String, oJsonReturn As Jayrock.Json.JsonObject
            Dim request As HttpWebRequest
            Dim httpResponse As HttpWebResponse
            Dim webResponse As WebResponse
            Dim dfltContenType As String = "application/json;odata=minimalmetadata;charset=utf8"

            If Not IsNothing(body) Then
                lenBody = body.Length
            End If

            Try

                If Not String.IsNullOrEmpty(strCurrentSessionGUID) Then

                    Try
                        Dim strRequstCmd As String = strCurrentServerURL & sMethod
                        Dim cmdQuery As Uri = New Uri(strRequstCmd)

                        request = DirectCast(WebRequest.Create(cmdQuery), HttpWebRequest)
                        request.Method = strCommandType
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
                        strB1Session = "B1SESSION=" & strCurrentSessionGUID
                        request.Timeout = 10000000

                        If Not String.IsNullOrEmpty(strCurrentRouteIDString) Then strB1Session += "; " & strCurrentRouteIDString
                        request.Headers.Add("Cookie", strB1Session)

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
                            streamRdr.Close()
                        Catch ex2 As Exception
                            Throw ex2
                        End Try


                        s = "Get_PostJson - Execute: " & ex.Message & " " & strError
                        Dim ex1 As New Exception(s)
                        Throw ex1
                    End Try

                Else

                    s = "Get_PostJson: No B1 Session!"
                    Dim ex1 As New Exception(s)
                    Throw ex1

                End If

                Return oJsonReturn


            Catch ex As Exception
                s = "Get_PostJson: " & ex.Message & " " & sMethod
                Dim ex1 As New Exception(s)
                Throw ex1
            End Try


        End Function
        Public Function GET_CompanyInfo() As ArrayList
            Dim sUri As String
            Dim companyInfo As ArrayList = New ArrayList()
            Dim requestUri As System.Uri
            Dim response As QueryOperationResponse(Of CompanyInfo) = Nothing

            sUri = strCurrentServerURL & "CompanyService_GetCompanyInf"

            requestUri = New System.Uri(sUri)

            'POST https://localhost:50000/b1s/v1/CompanyService_GetCompanyInf

            Try
                response = currentServiceContainer.Execute(Of CompanyInfo)(requestUri)

                For Each item As CompanyInfo In response
                    companyInfo.Add(item)
                Next



            Catch ex As Exception

                Throw ex

            End Try

        End Function
        Public Function GetPrevOrdersPage() As ArrayList
            Dim ordersPage As ArrayList = New ArrayList()
            Dim response As QueryOperationResponse(Of Document) = Nothing

            Try

                If currentPage = 1 Then
                    response = CType(currentServiceContainer.Orders.Execute(), QueryOperationResponse(Of Document))
                Else
                    response = currentServiceContainer.Execute(Of Document)((CType(pageLinksList(currentPage - 1), PageLinks)).currentLink)
                End If

                currentPage -= 1

                For Each order As Document In response
                    ordersPage.Add(order)
                Next

            Catch ex As Exception
                Throw ex
            End Try

            Return ordersPage
        End Function
        Public Function GetNextOrdersPage() As ArrayList
            Dim ordersPage As ArrayList = New ArrayList()
            Dim response As QueryOperationResponse(Of Document) = Nothing
            Dim prevPageLinks As PageLinks = Nothing

            Try

                If currentPage = -1 Then
                    'Retrieve first Orders page
                    prevPageLinks = Nothing
                    response = CType(currentServiceContainer.Orders.Execute(), QueryOperationResponse(Of Document))
                Else
                    prevPageLinks = CType(pageLinksList(currentPage), PageLinks)
                    response = currentServiceContainer.Execute(Of Document)(prevPageLinks.nextLink)
                End If

                currentPage += 1

                For Each order As Document In response
                    ordersPage.Add(order)
                Next

                '// Save current page information
                '// Only available after going over the response
                '// Register next page available if not already saved

                If Not pageLinksList.ContainsKey(currentPage) Then pageLinksList.Add(currentPage, New PageLinks(If((prevPageLinks IsNot Nothing), prevPageLinks.nextLink, Nothing), If((prevPageLinks IsNot Nothing), prevPageLinks.currentLink, Nothing), response.GetContinuation()))
            Catch ex As Exception
                Throw ex
            End Try

            Return ordersPage
        End Function
        Public Function GetOrderWithQuoteNum(ByVal QuoteNum As String) As Jayrock.Json.JsonObject
            Dim order As Document = Nothing, oOrderJS As Jayrock.Json.JsonObject, data_In As String


            Try
                order = currentServiceContainer.Orders.Where(Function(cursor) cursor.U_JC1_CIS_Num = QuoteNum).SingleOrDefault()
            Catch ex As Exception
                Throw ex
            End Try

            'convert order to string
            data_In = JsonConvert.SerializeObject(order, Formatting.Indented)

            oOrderJS = CType(Jayrock.Json.Conversion.JsonConvert.Import(data_In), Jayrock.Json.JsonObject)

            Return oOrderJS
        End Function
        Public Function GetOrderWithDocEntry(ByVal docEntry As Integer) As Document
            Dim order As Document = Nothing

            Try
                order = currentServiceContainer.Orders.Where(Function(cursor) cursor.DocEntry = docEntry).SingleOrDefault()
            Catch ex As Exception
                Throw ex
            End Try

            Return order
        End Function

        Public Sub AppendNewOrderToBatch(ByVal order As Document)
            Try
                currentServiceContainer.AddToOrders(order)
            Catch ex As Exception
                currentServiceContainer.Detach(order)
                Throw ex
            End Try
        End Sub

        Public Function SaveChangesBatch() As Document
            Try
                Dim response As DataServiceResponse = currentServiceContainer.SaveChanges(SaveChangesOptions.Batch)

                If response IsNot Nothing Then
                End If

            Catch ex As Exception
                MessageBox.Show(ex.Message)
            End Try

            Return Nothing
        End Function
        Public Function AddNewItem(ByVal item As Item) As Item
            Dim newItem As Item = Nothing

            Try
                currentServiceContainer.AddToItems(item)
                Dim response As DataServiceResponse = currentServiceContainer.SaveChanges()

                If response IsNot Nothing Then
                    Dim opRes As ChangeOperationResponse = CType(response.SingleOrDefault(), ChangeOperationResponse)
                    Dim retDoc As Object = (CType((opRes.Descriptor), System.Data.Services.Client.EntityDescriptor)).Entity

                    If retDoc IsNot Nothing Then
                        newItem = CType(retDoc, Item)
                    End If
                End If

            Catch ex As Exception
                currentServiceContainer.Detach(item)
                Dim ex1 As New Exception("AddNewItem " & ex.Message & " " & ex.InnerException.ToString) '"AddNewItem " & ex.Message & " " & ex.InnerException
                Throw ex1

            End Try

            Return newItem
        End Function
        Public Function AddNewOrder_1(ByVal oOrderJS As Jayrock.Json.JsonObject) As String
            Dim oJsonOrder As Jayrock.Json.JsonObject, sBody, sDocNum As String
            Dim objOrder As Jayrock.Json.JsonObject, oMember As Jayrock.Json.JsonMember, sKey As String
            Dim aList As New ArrayList, oArray As Jayrock.Json.JsonArray


            Try


                'Serialize the object to a string
                sBody = JsonConvert.SerializeObject(oOrderJS, Formatting.Indented)



                oJsonOrder = Get_PostJson("POST", "Orders", sBody)

                sDocNum = oJsonOrder("DocNum").ToString


                Return sDocNum


            Catch ex As Exception
                Dim ex1 As New Exception("AddNewOrder_1 " & ex.Message)
                Throw ex1

            End Try

        End Function
        Public Function AddNewOrder(ByVal order As Document) As Document
            Dim newOrderDoc As Document = Nothing


            Try
                currentServiceContainer.AddToOrders(order)
                Dim response As DataServiceResponse = currentServiceContainer.SaveChanges()

                If response IsNot Nothing Then
                    Dim opRes As ChangeOperationResponse = CType(response.SingleOrDefault(), ChangeOperationResponse)
                    Dim retDoc As Object = (CType((opRes.Descriptor), System.Data.Services.Client.EntityDescriptor)).Entity

                    If retDoc IsNot Nothing Then
                        newOrderDoc = CType(retDoc, Document)
                    End If
                End If

            Catch ex As Exception
                currentServiceContainer.Detach(order)
                Dim ex1 As New Exception("" & ex.Message & " " & ex.InnerException.Message)
                Throw ex1
            End Try

            Return newOrderDoc
        End Function
        Public Sub UpdateOrderQuoteID(ByVal docUpdate As Document, ByVal semantics As UpdateSemantics)
            'Dim docUpdate As Document = Nothing

            Try
                'docUpdate = CType(currentServiceContainer.Orders.Where(Function(cursor) cursor.DocEntry = docEntry).SingleOrDefault(), Document)
                'If docUpdate Is Nothing Then Throw New Exception("No order with DocEntry=" & docEntry.ToString() & " can be found")

                'If bUpdateComments Then
                '    docUpdate.Comments = strDesc
                'Else
                '    newLine.DocEntry = docUpdate.DocEntry
                '    docUpdate.DocumentLines.Add(newLine)
                'End If

                currentServiceContainer.UpdateObject(docUpdate)
                Dim updateSemantics1 As SaveChangesOptions = SaveChangesOptions.ReplaceOnUpdate
                If semantics = UpdateSemantics.PATCH Then updateSemantics1 = SaveChangesOptions.PatchOnUpdate
                currentServiceContainer.SaveChanges(updateSemantics1)
            Catch ex As Exception
                'If docUpdate IsNot Nothing Then currentServiceContainer.Detach(docUpdate)
                'Dim strAction As String = If((semantics = UpdateSemantics.PATCH), "Patch", "Update")
                Dim ex1 As New Exception("Error UpdateOrderQuoteID: " & ex.Message)
                Throw ex1
            End Try
        End Sub
        Public Sub UpdateOrder(ByVal docEntry As Integer, ByVal semantics As UpdateSemantics, ByVal bUpdateComments As Boolean, ByVal strDesc As String, ByVal newLine As DocumentLine)
            Dim docUpdate As Document = Nothing

            Try
                docUpdate = CType(currentServiceContainer.Orders.Where(Function(cursor) cursor.DocEntry = docEntry).SingleOrDefault(), Document)
                If docUpdate Is Nothing Then Throw New Exception("No order with DocEntry=" & docEntry.ToString() & " can be found")

                If bUpdateComments Then
                    docUpdate.Comments = strDesc
                Else
                    newLine.DocEntry = docUpdate.DocEntry
                    docUpdate.DocumentLines.Add(newLine)
                End If

                currentServiceContainer.UpdateObject(docUpdate)
                Dim updateSemantics1 As SaveChangesOptions = SaveChangesOptions.ReplaceOnUpdate
                If semantics = UpdateSemantics.PATCH Then updateSemantics1 = SaveChangesOptions.PatchOnUpdate
                currentServiceContainer.SaveChanges(updateSemantics1)
            Catch ex As Exception
                If docUpdate IsNot Nothing Then currentServiceContainer.Detach(docUpdate)
                Dim strAction As String = If((semantics = UpdateSemantics.PATCH), "Patch", "Update")
                Throw ex
            End Try
        End Sub

        Public Sub DeleteOrder(ByVal docEntry As Integer)
            Dim docDel As Document = Nothing

            Try
                docDel = currentServiceContainer.Orders.Where(Function(cursor) cursor.DocEntry = docEntry).SingleOrDefault()

                If docDel IsNot Nothing Then
                    currentServiceContainer.DeleteObject(docDel)
                    currentServiceContainer.SaveChanges()
                End If

            Catch ex As Exception
                If docDel IsNot Nothing Then currentServiceContainer.Detach(docDel)
                Throw ex
            End Try
        End Sub
        Private Sub ExecuteCommand(ByVal action As DocActiontType, Optional ByVal docEntry As Integer = -1)
            Try
                Dim strFormat As String = "{0}/{1}({2})/{3}"
                Dim strURL As String = strCurrentServerURL
                If strCurrentServerURL.EndsWith("/") Then strURL = strURL.Remove(strURL.Length - 1)
                Dim strRequstCmd As String = String.Empty
                Dim strCommandType As String = "POST"
                Dim strAction As String = String.Empty

                Select Case action
                    Case DocActiontType.Close
                        strAction = "Close"
                    Case DocActiontType.Cancel
                        strAction = "Cancel"
                    Case Else
                End Select

                strRequstCmd = String.Format(strFormat, strURL, "Orders", docEntry.ToString(), strAction)
                Dim cmdQuery As Uri = New Uri(strRequstCmd)
                Dim queryOptions As UriOperationParameter() = Nothing
                currentServiceContainer.Execute(cmdQuery, strCommandType, queryOptions)
            Catch ex As Exception
                Throw ex
            End Try
        End Sub

        Public Sub CloseOrder(ByVal docEntry As Integer)
            ExecuteCommand(DocActiontType.Close, docEntry)
        End Sub

        Public Sub CancelOrder(ByVal docEntry As Integer)
            ExecuteCommand(DocActiontType.Cancel, docEntry)
        End Sub

        Public Sub BatchRequest(ByVal batchRequests As DataServiceRequest())
            Try
                Dim batchResponse As DataServiceResponse = Nothing
                currentServiceContainer.MergeOption = MergeOption.AppendOnly
                batchResponse = currentServiceContainer.ExecuteBatch(batchRequests)

                For Each res As QueryOperationResponse In batchResponse

                    Try

                        For Each order As Document In res.Cast(Of Document)()
                        Next

                    Catch __unusedException1__ As Exception
                    End Try

                    Try

                        For Each bp As BusinessPartner In res.Cast(Of BusinessPartner)()
                        Next

                    Catch __unusedException1__ As Exception
                    End Try

                    Try

                        For Each it As Item In res.Cast(Of Item)()
                        Next

                    Catch __unusedException1__ As Exception
                    End Try
                Next

            Catch ex As Exception
                Throw ex
            End Try
        End Sub
        Public Function GetOrdersViaQueryOptionsAndFilters(ByVal uriParams As UriOperationParameter()) As ArrayList
            Dim listOrders As ArrayList = New ArrayList()

            Try
                Dim interRsltDocs As DataServiceQuery(Of Document) = currentServiceContainer.Orders
                Dim idx As Integer = 0

                For Each uriOps As UriOperationParameter In uriParams
                    Dim para As UriOperationParameter = CType((uriParams(idx)), UriOperationParameter)
                    interRsltDocs = interRsltDocs.AddQueryOption(para.Name, para.Value)
                    idx += 1
                Next

                Dim rsltOrders As List(Of Document) = interRsltDocs.ToList()

                For Each doc As Document In rsltOrders
                    listOrders.Add(doc)
                Next

            Catch ex As Exception
                Throw ex
            End Try

            Return listOrders
        End Function

        Public Function AddUDT(ByVal userTable As UserTablesMD) As UserTablesMD
            Dim newTable As UserTablesMD = Nothing

            Try
                currentServiceContainer.AddToUserTablesMD(userTable)
                Dim response As DataServiceResponse = currentServiceContainer.SaveChanges()

                If response IsNot Nothing Then
                    Dim opRes As ChangeOperationResponse = CType(response.SingleOrDefault(), ChangeOperationResponse)
                    Dim retTable As Object = (CType((opRes.Descriptor), System.Data.Services.Client.EntityDescriptor)).Entity

                    If retTable IsNot Nothing Then
                        newTable = CType(retTable, UserTablesMD)
                    End If
                End If

            Catch ex As Exception
                currentServiceContainer.Detach(userTable)
            End Try

            Return newTable
        End Function

        Public Sub DeleteUDT(ByVal tableName As String)
            Dim tableDel As UserFieldMD = Nothing

            Try
                tableDel = currentServiceContainer.UserFieldsMD.Where(Function(cursor) cursor.TableName = tableName).SingleOrDefault()

                If tableDel IsNot Nothing Then
                    currentServiceContainer.DeleteObject(tableDel)
                    currentServiceContainer.SaveChanges()
                End If

            Catch ex As Exception
                If tableDel IsNot Nothing Then currentServiceContainer.Detach(tableDel)
                Throw ex
            End Try
        End Sub

        Public Function AddUDF(ByVal userField As UserFieldMD) As UserFieldMD
            Dim newField As UserFieldMD = Nothing

            Try
                currentServiceContainer.AddToUserFieldsMD(userField)
                Dim response As DataServiceResponse = currentServiceContainer.SaveChanges()

                If response IsNot Nothing Then
                    Dim opRes As ChangeOperationResponse = CType(response.SingleOrDefault(), ChangeOperationResponse)
                    Dim retField As Object = (CType((opRes.Descriptor), System.Data.Services.Client.EntityDescriptor)).Entity

                    If retField IsNot Nothing Then
                        newField = CType(retField, UserFieldMD)
                    End If
                End If

            Catch ex As Exception
                currentServiceContainer.Detach(userField)
            End Try

            Return newField
        End Function
        Public Function GetBP(ByVal cardCode As String) As BusinessPartner
            Dim bp As BusinessPartner = currentServiceContainer.BusinessPartners.Where(Function(cursor) cursor.CardCode = cardCode).SingleOrDefault()
            Return bp
        End Function

        Public Function AddBP(ByVal bp As BusinessPartner) As BusinessPartner
            Dim newBP As BusinessPartner = Nothing

            Try
                currentServiceContainer.AddToBusinessPartners(bp)
                Dim response As DataServiceResponse = currentServiceContainer.SaveChanges()

                If response IsNot Nothing Then
                    Dim opRes As ChangeOperationResponse = CType(response.SingleOrDefault(), ChangeOperationResponse)
                    Dim retObj As Object = (CType((opRes.Descriptor), System.Data.Services.Client.EntityDescriptor)).Entity

                    If retObj IsNot Nothing Then
                        newBP = CType(retObj, BusinessPartner)
                    End If
                End If

            Catch ex As Exception
                currentServiceContainer.Detach(bp)
                Throw ex
            End Try

            Return newBP
        End Function
        Public Sub UpdateItem(oOITM_SL As B1ServiceLayer_1.SAPB1.Item)
            Try
                currentServiceContainer.UpdateObject(oOITM_SL)
                Dim updateSemantics As SaveChangesOptions = SaveChangesOptions.ReplaceOnUpdate
                updateSemantics = SaveChangesOptions.PatchOnUpdate
                currentServiceContainer.SaveChanges(updateSemantics)
            Catch ex As Exception
                If oOITM_SL IsNot Nothing Then currentServiceContainer.Detach(oOITM_SL)
                Dim strAction As String = "Patch"
                Throw ex
            End Try
        End Sub
        Public Function AddNewBom(ByVal bom As ProductTree) As ProductTree
            Dim newBom As ProductTree = Nothing

            Try
                currentServiceContainer.AddToProductTrees(bom)
                Dim response As DataServiceResponse = currentServiceContainer.SaveChanges()

                If response IsNot Nothing Then
                    Dim opRes As ChangeOperationResponse = CType(response.SingleOrDefault(), ChangeOperationResponse)
                    Dim retDoc As Object = (CType((opRes.Descriptor), System.Data.Services.Client.EntityDescriptor)).Entity

                    If retDoc IsNot Nothing Then
                        newBom = CType(retDoc, ProductTree)
                    End If
                End If

            Catch ex As Exception
                currentServiceContainer.Detach(bom)
                Dim ex1 As New Exception("AddNewBom " & ex.Message & " " & ex.InnerException.Message)
                Throw ex1
            End Try

            Return newBom
        End Function

        Public Sub InsertBOM(ByVal BOM_SL As ProductTree)
            Try
                currentServiceContainer.UpdateObject(BOM_SL)
                Dim updateSemantics As SaveChangesOptions = SaveChangesOptions.ReplaceOnUpdate
                updateSemantics = SaveChangesOptions.ReplaceOnUpdate
                currentServiceContainer.SaveChanges(updateSemantics)
            Catch ex As Exception
                If BOM_SL IsNot Nothing Then currentServiceContainer.Detach(BOM_SL)
                Dim ex1 As New Exception("UpdateBOM: Error - 'PUT' changed BOM")
                Throw ex
            End Try
        End Sub

        Public Sub UpdateBOM_PUT(ByVal BOM_SL As ProductTree)
            Try
                currentServiceContainer.UpdateObject(BOM_SL)
                Dim updateSemantics As SaveChangesOptions = SaveChangesOptions.ReplaceOnUpdate
                updateSemantics = SaveChangesOptions.ReplaceOnUpdate
                currentServiceContainer.SaveChanges(updateSemantics)
            Catch ex As Exception
                If BOM_SL IsNot Nothing Then currentServiceContainer.Detach(BOM_SL)
                Dim ex1 As New Exception("UpdateBOM: Error - 'PUT' changed BOM")
                Throw ex
            End Try
        End Sub

        Public Sub UpdateBP(ByVal bpUpdate As BusinessPartner)
            Try
                currentServiceContainer.UpdateObject(bpUpdate)
                Dim updateSemantics As SaveChangesOptions = SaveChangesOptions.ReplaceOnUpdate
                updateSemantics = SaveChangesOptions.PatchOnUpdate
                currentServiceContainer.SaveChanges(updateSemantics)
            Catch ex As Exception
                If bpUpdate IsNot Nothing Then currentServiceContainer.Detach(bpUpdate)
                Dim strAction As String = "Patch"
                Throw ex
            End Try
        End Sub


    End Class
    Public Class NewOrder






    End Class



    'End Namespace
End Class