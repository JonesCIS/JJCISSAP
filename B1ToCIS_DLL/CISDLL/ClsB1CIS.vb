Imports System.Text
Imports System.IO
Imports System.Security.Cryptography
Imports SAPbobsCOM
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
'Imports B1ServiceLayer_1
Public Class ClsB1CIS
    Public Shared sAttachmentPath As String
    Public Shared sCustomerConfirmation As String
    Public Shared sVendorConfirmation As String
    Public Shared oCIS_API As CIS_API.CIS_API4
    Public Shared sCompanyCustomized As String
    Public Shared sPORequired As String
    Public Shared sLinkBP As String
    Public Shared sQASeparator As String
    Public Shared bBOMSmtPt As Boolean
    Public Shared bVndSmtPt As Boolean
    Public Shared bAltPrLst As Boolean
    Public Shared sAltPrLst As String
    Public Shared bBomAnsDesc As Boolean
    Public Shared bSlsRepCk As Boolean
    Public Shared currentOdataService As clsCISDLL_SL.ServiceLayerService
    Public Shared bServiceLayer As Boolean = False
    Public Shared strCurrentServiceURL As String
    Public Shared strB1Session, strCurrentRouteIDString As String

    Public Shared Function GetCIS_Configuration(oCompany As SAPbobsCOM.Company, sCID As String, ByRef oConfigResponse As CIS_API.clsGetProductListResponse) As CIS_API.CIS_API4
        Dim sStr As String
        Dim Msg As String = ""
        'Dim oCIS_API As CIS_API.CIS_API4

        Try

            oCIS_API = Init_CIS_API(oCompany)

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
    Public Enum PPSTranType
        Material
        Operation
        Header
        Skip
    End Enum
    Public Shared Function GetItemDesc(currentOdataService As clsCISDLL_SL.ServiceLayerService, sItemCode As String, ByRef sCardCode As String, ByRef sSalesItem As String) As String
        Dim oItem As B1ServiceLayer_1.SAPB1.Item

        oItem = currentOdataService.GetOneItem(sItemCode)

        If Not IsNothing(oItem) Then

            sCardCode = oItem.Mainsupplier
            sSalesItem = oItem.SalesItem
            Return oItem.ItemName
        Else
            sSalesItem = ""
            sCardCode = ""
            Return ""

        End If

    End Function
    
    Public Shared Function GetItemDesc(oCompany As SAPbobsCOM.Company, sItemCode As String, ByRef sCardCode As String, ByRef sSalesItem As String) As String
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
    Public Shared Function WriteByteArrayToFile(arBytes() As Byte, sFullPath As String) As Boolean

        ' Create a file and write the byte data to a file.
        Dim oFileStream As System.IO.FileStream
        oFileStream = New System.IO.FileStream(sFullPath, System.IO.FileMode.Create)
        oFileStream.Write(arBytes, 0, arBytes.Length)
        oFileStream.Close()


        Return True


    End Function
    Public Shared Function GetQuoteReport(iQuote As Integer, sReportType As String, ByRef arBytes() As Byte) As Boolean
        Dim oReportList As CIS_API.clsReportNameList
        Dim oQuoteReportResponse As CIS_API.clsGetQuoteReportResponse
        Dim s, s2 As String, bFound As Boolean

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

        Catch
            Return False
        End Try

        If bFound = False Then
            Dim ex As New Exception("GetQuoteReport. Report Type not found in CIS_API: " & sReportType)
            Throw ex
        End If

        oQuoteReportResponse = oCIS_API.GetQuoteReport(iQuote, sReportType, Nothing)
        If oQuoteReportResponse.success = True Then
            arBytes = Convert.FromBase64String(oQuoteReportResponse.Report)
            Return True
        Else
            Dim Ex As New Exception("GetQuoteReport. Error retrieving Report. " & oQuoteReportResponse.message & " " & sReportType & " For Quote: " & iQuote.ToString)
            Throw Ex
        End If

        Return bFound

    End Function
    Public Shared Function GetShipCode(oCompany As SAPbobsCOM.Company, sShipName As String) As String

        Dim rs As SAPbobsCOM.Recordset, sSQL As String

        rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)

        sSQL = "select ""TrnspCode"" from oshp where ""TrnspName"" = '" & sShipName & "'"

        rs.DoQuery(sSQL)

        If rs.RecordCount > 0 Then

            Return rs.Fields.Item(0).Value

        Else
            Return "0"

        End If

    End Function
    Public Shared Function FindClientFieldValue(oQuoteHeader As CIS_API.clsQuote, sEntryKey As String) As String
        Dim oEntry As CIS_API.DictionaryEntry, sValue As String = ""

        For Each oEntry In oQuoteHeader.ClientFieldValues
            If oEntry.Key.ToString.Trim = sEntryKey.Trim Then
                sValue = oEntry.Value.ToString.Trim
                Return sValue
            End If
        Next


        Return sValue

    End Function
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
    Public Shared Function GetShipName(oCompany As SAPbobsCOM.Company, sShipCode As String) As String

        Dim oShip As SAPbobsCOM.ShippingTypes, bFound As Boolean

        oShip = oCompany.GetBusinessObject(BoObjectTypes.oShippingTypes)

        bFound = oShip.GetByKey(sShipCode)

        If bFound = True Then

            Return oShip.Name

        Else

            Return ""

        End If

    End Function
    Public Shared Function GetCIS_Quote_SL(oPerform As clsPerform, iQuote As Integer, ByRef oQuoteResponse As CIS_API.clsGetQuoteResponse, ByRef oQuotePackage As CIS_API.clsQuotePackage, ByRef oQuoteHeader As CIS_API.clsQuote, ByRef oQuoteProductList As CIS_API.clsProductList) As CIS_API.CIS_API4
        Dim sStr As String
        Dim Msg As String = ""
        Dim oCIS_API As CIS_API.CIS_API4
        'Dim oClientFieldValues() As CIS_API.DictionaryEntry

        oCIS_API = oPerform.oCIS_API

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
    Public Shared Sub GetCIS_Quote(oCompany As SAPbobsCOM.Company, iQuote As Integer, ByRef oQuoteResponse As CIS_API.clsGetQuoteResponse, ByRef oQuotePackage As CIS_API.clsQuotePackage, ByRef oQuoteHeader As CIS_API.clsQuote, ByRef oQuoteProductList As CIS_API.clsProductList)
        Dim sStr As String
        Dim Msg As String = ""
        Dim oCIS_API As CIS_API.CIS_API4
        'Dim oClientFieldValues() As CIS_API.DictionaryEntry


        'Call the Web Service Here
        Try

            oCIS_API = Init_CIS_API_SL(oCompany)

            Try
                oQuoteResponse = oCIS_API.GetQuote(iQuote, Nothing)
                If oQuoteResponse.success = True Then
                    oQuotePackage = oQuoteResponse.quotePackage
                    oQuoteHeader = oQuotePackage.quote
                    oQuoteProductList = oQuotePackage.productList
                    'oClientFieldValues = oQuoteHeader.ClientFieldValues()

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



        Catch ex As Exception
            sStr = ex.Message
            Dim ex1 As New Exception("GetCIS_Quote Error! " & sStr)
            Throw ex1
        End Try



    End Sub

    Public Shared Function Init_CIS_API_SL(oPerform As clsPerform) As CIS_API.CIS_API4
        Dim sYN As String
        Dim Msg As String = ""
        Dim CISKey, CISUser, CISPwd, CIS_APIUrl As String
        Dim creds As New CIS_API.UserCredentials
        Dim CISUserEncrypted As String, CISPwdEncrypted As String
        Dim oCompanyService As SAPbobsCOM.CompanyService
        Dim oPathAdmin As SAPbobsCOM.PathAdmin, sValue As String

        Try

            '        oCompanyService = oCompany.GetCompanyService
            '        oPathAdmin = oCompanyService.GetPathAdmin()
            '        sAttachmentPath = oPathAdmin.AttachmentsFolderPath
            sAttachmentPath = oPerform.sAttachmentPath
            sValue = ""
            sYN = ""

            '        'JC1_CCustPth, JC1_CVendPth
            '        GetOneConfigRec("CCustPth", sCustomerConfirmation, sValue, oCompany)
            sCustomerConfirmation = oPerform.sCustomerConfirmation

            '        GetOneConfigRec("CVendPth", sVendorConfirmation, sValue, oCompany)
            sVendorConfirmation = oPerform.sVendorConfirmation

            '        GetOneConfigRec("Custom", sYN, sCompanyCustomized, oCompany)
            sCompanyCustomized = oPerform.sCompanyCustomized

            '        GetOneConfigRec("LinkBP", sYN, sLinkBP, oCompany)


            sLinkBP = oPerform.sLinkBP

            '        'Atlternate Price List
            '        GetOneConfigRec("AltPrLst", sYN, sAltPrLst, oCompany)
            sAltPrLst = oPerform.sAltPrLst
            bAltPrLst = oPerform.bAltPrLst
            '        If sYN = "Y" Then
            '            bAltPrLst = True
            '        Else
            '            bAltPrLst = False
            '        End If
            bBOMSmtPt = oPerform.bBOMSmtPt
            '        'Smart Part Flag
            '        GetOneConfigRec("BOMSmtPt", sYN, sValue, oCompany)
            '        If sYN = "Y" Then
            '            bBOMSmtPt = True
            '        Else
            '            bBOMSmtPt = False
            '        End If
            '        'Smart Part Flag

            bVndSmtPt = oPerform.bVndSmtPt
            '        GetOneConfigRec("VndSmtPt", sYN, sValue, oCompany)
            '        If sYN = "Y" Then
            '            bVndSmtPt = True
            '        Else
            '            bVndSmtPt = False
            '        End If

            bBomAnsDesc = oPerform.bBomAnsDesc
            '        'BomAnsDesc
            '        GetOneConfigRec("BomAnDsc", sYN, sValue, oCompany)
            '        If sYN = "Y" Then
            '            bBomAnsDesc = True
            '        Else
            '            bBomAnsDesc = False
            '        End If

            '        'CISKey, CISUser, CISPwd, CISUrl
            '        GetOneConfigRec("CISAPIKey", sYN, CISKey, oCompany)
            '        GetOneConfigRec("CISAPIUser", sYN, CISUser, oCompany)
            '        GetOneConfigRec("CISAPIPwd", sYN, CISPwd, oCompany)
            '        GetOneConfigRec("CISAPIUrl", sYN, CIS_APIUrl, oCompany)
            CISUserEncrypted = Encrypt(oPerform.CISKey, oPerform.CISUser)
            CISPwdEncrypted = Encrypt(oPerform.CISKey, oPerform.CISPwd)
            creds.userName = CISUserEncrypted
            creds.password = CISPwdEncrypted

            oCIS_API = New CIS_API.CIS_API4
            oCIS_API.Url = oPerform.CIS_APIUrl
            oCIS_API.UserCredentialsValue = creds


            Return oCIS_API

        Catch ex As Exception
            Dim ex1 As New Exception("Error in Init_CIS_API: " & ex.Message & " " & oPerform.CIS_APIUrl)
            Throw ex1
        End Try

    End Function
    Public Shared Function Init_CIS_API(oCompany As SAPbobsCOM.Company) As CIS_API.CIS_API4
        Dim sYN As String
        Dim Msg As String = ""
        Dim CISKey, CISUser, CISPwd, CIS_APIUrl As String
        Dim creds As New CIS_API.UserCredentials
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
            GetOneConfigRec("CISAPIUrl", sYN, CIS_APIUrl, oCompany)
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
    Public Shared Sub GetOneConfigRec(ByVal sCode As String, ByRef sYN As String, ByRef sValue As String, oCompany As SAPbobsCOM.Company)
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

    Public Shared Function Decrypt(ByVal sKey As String, ByVal pstrText As String) As String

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

    'Public Shared Function ConnectToB1(ByRef oCompanyOut As SAPbobsCOM.Company) As Boolean

    '    Dim SAPUser, ServerName, LicenseServer, SQLVersion, DBUser, DBPassword, SAPDBName, SAPPassword As String
    '    Dim sbConnection As New System.Text.StringBuilder, oCompany As SAPbobsCOM.Company

    '    Try
    '        oCompany = oCompanyOut

    '        ServerName = System.Configuration.ConfigurationManager.AppSettings("ServerName")
    '        LicenseServer = System.Configuration.ConfigurationManager.AppSettings("LicenseServer")
    '        SQLVersion = System.Configuration.ConfigurationManager.AppSettings("SQLVersion")
    '        DBPassword = System.Configuration.ConfigurationManager.AppSettings("DBPassword")
    '        DBUser = System.Configuration.ConfigurationManager.AppSettings("DBUser")
    '        SAPDBName = System.Configuration.ConfigurationManager.AppSettings("SAPDBName")
    '        SAPUser = System.Configuration.ConfigurationManager.AppSettings("SAPUser")
    '        SAPPassword = System.Configuration.ConfigurationManager.AppSettings("SAPPassword")
    '        Trace.WriteLine("Connecting B1")

    '        If Not ConnectCompany(ServerName, LicenseServer, SQLVersion, SAPDBName, DBUser, DBPassword, SAPUser, SAPPassword, oCompany) Then
    '            Return False
    '        End If

    '        'CreateSCRLog()



    '        Trace.WriteLine("B1 Connected")

    '        oCompanyOut = oCompany

    '        Return True

    '    Catch ex As Exception
    '        Trace.WriteLine(ex.Message)
    '        Trace.WriteLine("Connection to  B1 failed")

    '        Throw ex

    '    End Try


    'End Function

    Private Shared Function ConnectCompany(ByVal sServer As String, ByVal LicenseServer As String, ByVal SQLVersion As String, ByVal sDB As String, ByVal sDBUser As String, ByVal sDBPassword As String, ByVal sUser As String, ByVal sPassword As String, ByRef oCompany As SAPbobsCOM.Company) As Boolean
        Dim lRetCode As Long, lErrCode As Long, sErrMsg As String, bReturn As Boolean

        Try

            oCompany.Server = Trim$(sServer)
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
                Case "HANADB"
                    oCompany.DbServerType = BoDataServerTypes.dst_HANADB
            End Select
            oCompany.CompanyDB = Trim$(sDB)
            oCompany.DbUserName = sDBUser
            oCompany.DbPassword = sDBPassword
            oCompany.UserName = Trim$(sUser)
            oCompany.Password = Trim$(sPassword)
            oCompany.language = SAPbobsCOM.BoSuppLangs.ln_English
            oCompany.UseTrusted = False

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
    Public Shared Sub UpdateItemPrice(sItemCode As String, sPriceList As String, dPrice As Double, oCompany As SAPbobsCOM.Company)
        Dim oOITM As SAPbobsCOM.Items, bFound As Boolean, i, ierr, iret As Integer, serr As String


        If sPriceList.Trim = "" Then
            Exit Sub
        End If

        oOITM = oCompany.GetBusinessObject(BoObjectTypes.oItems)

        bFound = oOITM.GetByKey(sItemCode)

        If bFound = False Then
            Dim ex1 As New Exception("UpdateItemPrice Item not found: " & sItemCode)
            Throw ex1
        End If

        For i = 0 To oOITM.PriceList.Count - 1
            oOITM.PriceList.SetCurrentLine(i)
            If oOITM.PriceList.PriceList = sPriceList Then

                oOITM.PriceList.Price = dPrice

                iret = oOITM.Update()
                If iret <> 0 Then
                    oCompany.GetLastError(ierr, serr)
                    Dim ex1 As New Exception("UpdateItemPrice Error: " & serr)
                    Throw ex1
                End If

                Exit Sub

            End If
        Next

        Dim ex As New Exception("UpdateItemPrice Price list not found. Item: " & sItemCode & " List: " & sPriceList)
        Throw ex

    End Sub
    Public Shared Sub HandleOneDealer(sCardCode As String, sUpdateShipTo As String, oCompany As SAPbobsCOM.Company)
        Dim qryInput As New CISDLL.CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CISDLL.CIS_API.clsLocationFilter
        Dim oqryResponse As CISDLL.CIS_API.clsDealerQueryResponse
        Dim oCreateDealersResponse As CISDLL.CIS_API.clsCreateDealerResponse
        Dim oUpdateDealerResponse As CISDLL.CIS_API.clsUpdateDealerResponse
        Dim oResponse As CISDLL.CIS_API.clsGetDealerResponse
        Dim oDealer As CISDLL.CIS_API.clsDealer, iErr, iRet As Integer, sCISDealerId, sCISEntityID, sErr As String
        Dim bfound As Boolean, oBP As SAPbobsCOM.BusinessPartners, bOK As Boolean
        Dim IDList() As Integer
        Dim sYN, CISKey, CISPwd, CIS_APIUrl, CISUser, sMSG, s, s2 As String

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


            If oBP.CardType <> SAPbobsCOM.BoCardTypes.cCustomer Then
                Exit Sub 'Sync customers only
            End If

            If oBP.Valid = BoYesNoEnum.tNO Then
                Exit Sub
            End If

            'sCISDealerId = oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value.ToString.Trim 'oBP.CardCode.Trim
            'If sCISDealerId = "" Then
            '    sCISDealerId = "-99" 'To force insertion of new customer record in CIS
            'End If

            'oResponse = oCIS_API.GetCustomer(sCISDealerId)


            bfound = CISDealerQuery(ClsB1CIS.oCIS_API, oBP.CardCode, oDealer, IDList)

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
                oDealer = New CISDLL.CIS_API.clsDealer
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


            If sUpdateShipTo = "Y" Then

                HandleShipTo(oBP, sCISDealerId, True)


            End If


            If sCompanyCustomized = "BOGEN" Then

                HandleOneBP(sCardCode, sUpdateShipTo, oCompany, bSlsRepCk)


            End If


        Catch ex As Exception

            ClsB1CIS.GetOneConfigRec("CISAPIKey", sYN, CISKey, oCompany)
            ClsB1CIS.GetOneConfigRec("CISAPIUser", sYN, CISUser, oCompany)
            ClsB1CIS.GetOneConfigRec("CISAPIPwd", sYN, CISPwd, oCompany)
            ClsB1CIS.GetOneConfigRec("CISAPIUrl", sYN, CIS_APIUrl, oCompany)

            sMSG = "CIS API Parameters: " & CISKey & " " & CISUser & " " & CISPwd & " " & CIS_APIUrl
            Trace.WriteLine(sMSG)

            Dim ex1 As New Exception("Error in HandleOneDealer. " & ex.Message) '& " " & oCIS_API
            Throw ex1

        End Try

    End Sub
    Public Shared Sub HandleOneBP(sCardCode As String, sUpdateShipTo As String, oCompany As SAPbobsCOM.Company, bSlsRepCk_In As Boolean)
        Dim qryInput As New CISDLL.CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CISDLL.CIS_API.clsLocationFilter
        Dim oqryResponse As CISDLL.CIS_API.clsCustomerQueryResponse
        Dim oCreateCustomerResponse As CISDLL.CIS_API.clsCreateCustomerResponse
        Dim oUpdateCustomerResponse As CISDLL.CIS_API.clsUpdateCustomerResponse
        Dim oResponse As CISDLL.CIS_API.clsGetCustomerResponse
        Dim oCustomer As CISDLL.CIS_API.clsCustomer, iErr, iRet As Integer, sCISCustId, sCISEntityID, sErr As String
        Dim bfound As Boolean, oBP As SAPbobsCOM.BusinessPartners, bOK As Boolean
        Dim IDList() As Integer
        Dim sYN, CISKey, CISPwd, CIS_APIUrl, CISUser, CIS_Synch, sMSG As String, sCurrency As String

        Try

            'If sCardType.Trim <> "C" Then
            ' Exit Sub
            ' End If
            bSlsRepCk = bSlsRepCk_In

            oBP = oCompany.GetBusinessObject(BoObjectTypes.oBusinessPartners)
            bOK = oBP.GetByKey(sCardCode)


            If oBP.Valid = BoYesNoEnum.tNO Then
                Exit Sub
            End If

            If bOK = False Then
                Dim ex As New Exception("HandleOneBP. BP not found: " & sCardCode)
                Throw ex
            End If


            CIS_Synch = oBP.UserFields.Fields.Item("U_JC1_CISSynch").Value
            If UCase(CIS_Synch.Trim) = "N" Then
                Exit Sub
            End If

            If oBP.CardType <> SAPbobsCOM.BoCardTypes.cCustomer Then
                Exit Sub 'Sync customers only
            End If

            sCurrency = GetCISCurrency(oCompany, oBP.Currency)


            bfound = CISCustomerQuery(ClsB1CIS.oCIS_API, oBP.CardCode, oCustomer, IDList)



            If bfound = True Then
                'Update Existing
                sCISCustId = oCustomer.CustomerId

                '
                CISCustomerFields(oCustomer, oBP, oCompany, sCurrency)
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

                'Create New
                oCustomer = New CISDLL.CIS_API.clsCustomer
                CISCustomerFields(oCustomer, oBP, oCompany, sCurrency)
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

                HandleShipTo(oBP, sCISCustId, False)


            End If

        Catch ex As Exception

            ClsB1CIS.GetOneConfigRec("CISAPIKey", sYN, CISKey, oCompany)
            ClsB1CIS.GetOneConfigRec("CISAPIUser", sYN, CISUser, oCompany)
            ClsB1CIS.GetOneConfigRec("CISAPIPwd", sYN, CISPwd, oCompany)
            ClsB1CIS.GetOneConfigRec("CISAPIUrl", sYN, CIS_APIUrl, oCompany)

            sMSG = "CIS API Parameters: " & CISKey & " " & CISUser & " " & CISPwd & " " & CIS_APIUrl
            Trace.WriteLine(sMSG)

            Dim ex1 As New Exception("Error in HandleOneBP. " & ex.Message) '& " " & oCIS_API
            Throw ex1

        End Try

    End Sub
    Public Shared Function GetB1Currency(sCurrencyLocale As String, oCompany As SAPbobsCOM.Company) As String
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
                'rs.DoQuery(sSQL)
                'If rs.RecordCount > 0 Then
                '    sCurrency = rs.Fields.Item(0).Value
                'End If

                '"startwith(CurrName,'US')"
                sfilter = "startswith(Name,'" & sCurrName.Trim & "')"
                sCurrency = FetchB1Currency(oCompany, sfilter, sSQL, sCurrName.Trim)
            End If


        End If


        Return sCurrency.Trim


    End Function
    Public Shared Function FetchB1Currency(oCompany As SAPbobsCOM.Company, sFilter As String, sSQL As String, sCurrName As String)
        Dim sCurrency As String = ""
        Dim rs As SAPbobsCOM.Recordset

        If ClsB1CIS.bServiceLayer = True Then
            sCurrency = currentOdataService.GetCurrencyCode(sFilter, sCurrName)
        Else

            rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

            'sSQL = " Select ""CurrCode"" from OCRN where ""CurrName"" = '" & CurrName & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sCurrency = rs.Fields.Item(0).Value
            End If

        End If


        Return sCurrency

    End Function

    Public Shared Function GetCISCurrency(oCompany As SAPbobsCOM.Company, sCurrency As String) As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        If sCurrency = "$" Then
            sSQL = " Select  "
            sSQL &= " Case "
            sSQL &= " when Substring(""CurrName"", 1, 2) = 'Ca' then 'en-CA' "
            sSQL &= " when Substring(""CurrName"", 1, 2) = 'US' then 'en-US' "
            sSQL &= " when Substring(""CurrName"", 1, 2) = 'AU' then 'en-AU'"
            sSQL &= " when Substring(""CurrName"", 1, 2) = 'Ne' then 'en-NZ'"
            sSQL &= " else ""CurrCode"" "
            sSQL &= " End"
            sSQL &= " from OCRN "
            sSQL &= " Where ""CurrCode"" = '$'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sCurrency = rs.Fields.Item(0).Value
            Else
                sCurrency = "en-US"
            End If
        Else
            Select Case sCurrency

                Case "EUR", "€"
                    sCurrency = "en-IE"
                Case "AUD"
                    sCurrency = "en-AU"
                Case "CAD"
                    sCurrency = "en-CA"
                Case "GBP"
                    sCurrency = "en-GB"
                Case "USD"
                    sCurrency = "en-US"
                Case "ZAR"
                    sCurrency = "en-ZA"
                Case "NZD"
                    sCurrency = "en-NZ"
                Case Else
                    sCurrency = "en-US"
            End Select



        End If



        Return sCurrency

    End Function
    Private Shared Sub HandleShipTo(oBP As SAPbobsCOM.BusinessPartners, sCISCustId As String, bIsDealer As Boolean)
        Dim i As Integer, oShipTo As CISDLL.CIS_API.clsShipTo
        Dim oCreateShipToResponse As CISDLL.CIS_API.clsCreateShipToResponse
        Dim oGetShipToResponse As CISDLL.CIS_API.clsGetShipToResponse
        Dim sShipToID As String, oUpdateShipToResponse As CISDLL.CIS_API.clsUpdateShipToResponse
        Dim iErr, iRet As Integer, sErr, s, s2 As String, schar As String

        schar = Chr(34)

        Try

            'sCISCustId = oBP.UserFields.Fields.Item("U_JC1_CIS_Id").Value.ToString.Trim

            For i = 0 To oBP.Addresses.Count - 1
                oBP.Addresses.SetCurrentLine(i)
                If oBP.Addresses.AddressType = SAPbobsCOM.BoAddressType.bo_ShipTo Then

                    s = oBP.Addresses.AddressName
                    If s.Trim = "" Then
                        GoTo Next_For
                    End If

                    s = oBP.Addresses.AddressName
                    s2 = s.Substring(0, 1)
                    If s2 = schar Then
                        s = s.Substring(1)
                    End If

                    sShipToID = CISShipToQuery(oCIS_API, sCISCustId, s, bIsDealer)

                    If sShipToID.Trim <> "" Then

                        'Update Existing
                        oGetShipToResponse = oCIS_API.GetShipTo(sShipToID, Nothing)
                        oShipTo = oGetShipToResponse.ShipTo
                        CISShipToFields(oShipTo, oBP, sCISCustId)
                        oUpdateShipToResponse = oCIS_API.UpdateShipTo(oShipTo, Nothing)
                        If oUpdateShipToResponse.success = True Then
                            'OK - Do Nothing
                        Else
                            Dim ex As New Exception("Failed to update ShipTo for Customer" & oBP.CardCode & " " & oUpdateShipToResponse.message & " ShipToName: " & oBP.Addresses.AddressName)
                            Throw ex
                        End If

                    Else
                        'AddNew
                        oShipTo = New CISDLL.CIS_API.clsShipTo
                        CISShipToFields(oShipTo, oBP, sCISCustId)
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
                            Dim ex As New Exception("Failed to add ShipTo for Customer" & oBP.CardCode & " " & oCreateShipToResponse.message & " ShipToName: " & oBP.Addresses.AddressName)
                            Throw ex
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
    Private Shared Function CISShipToQuery(oCIS_API As CISDLL.CIS_API.CIS_API4, sCISCustId As String, sShipTo As String, bIsDealer As Boolean) As String
        Dim qryInput As New CISDLL.CIS_API.clsLocationQueryInput
        Dim FilterList(2) As CISDLL.CIS_API.clsLocationFilter
        Dim s As String
        Dim oqryResponse As CISDLL.CIS_API.clsShipToQueryResponse, oShipTo As CISDLL.CIS_API.clsShipTo

        FilterList(0) = New CISDLL.CIS_API.clsLocationFilter

        FilterList(0).Field = CIS_API.LocationField.ENTITYID
        FilterList(0).PredValue = sCISCustId
        FilterList(0).Relation = CIS_API.QueryRelation.EQ

        FilterList(1) = New CISDLL.CIS_API.clsLocationFilter
        FilterList(1).Field = CIS_API.LocationField.NAME
        FilterList(1).PredValue = sShipTo
        FilterList(1).Relation = CIS_API.QueryRelation.EQ

        FilterList(2) = New CISDLL.CIS_API.clsLocationFilter
        FilterList(2).Field = CIS_API.LocationField.ISDEALER
        FilterList(2).PredValue = bIsDealer
        FilterList(2).Relation = CIS_API.QueryRelation.EQ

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

    Private Shared Sub CISShipToFields(oShipTo As CISDLL.CIS_API.clsShipTo, oBP As SAPbobsCOM.BusinessPartners, sCISCustId As String)
        Dim sShipName, sZone As String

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
        'oShipTo.ShipCountry = oBP.Addresses.Country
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
        'oShipTo.TaxCode =oBP.Addresses.TaxCode()


    End Sub
    Public Shared Function CISDealerQuery(oCIS_API As CISDLL.CIS_API.CIS_API4, sKey As String, ByRef oDealer As CISDLL.CIS_API.clsDealer, ByRef IDList() As Integer, Optional LocationField As CIS_API.LocationField = CIS_API.LocationField.ACCOUNTNUM) As Boolean
        Dim qryInput As New CISDLL.CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CISDLL.CIS_API.clsLocationFilter
        Dim s As String
        Dim oqryResponse As CISDLL.CIS_API.clsDealerQueryResponse

        Try

            FilterList(0) = New CISDLL.CIS_API.clsLocationFilter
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
    Public Shared Function CISCustomerQuery(oCIS_API As CISDLL.CIS_API.CIS_API4, sKey As String, ByRef oCustomer As CISDLL.CIS_API.clsCustomer, ByRef IDList() As Integer, Optional LocationField As CIS_API.LocationField = CIS_API.LocationField.CUSTNUMBER) As Boolean
        Dim qryInput As New CISDLL.CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CISDLL.CIS_API.clsLocationFilter
        Dim s As String
        Dim oqryResponse As CISDLL.CIS_API.clsCustomerQueryResponse

        Try

            FilterList(0) = New CISDLL.CIS_API.clsLocationFilter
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
    Private Shared Sub CISDealerFields(ByRef oDealer As CISDLL.CIS_API.clsDealer, oBP As SAPbobsCOM.BusinessPartners, oCompany As SAPbobsCOM.Company)
        Dim s As String
        Dim Address As String, BillToBuildingFloorRoom As String, City As String, BillToState As String, MailZipCode As String, Country As String, FreeText As String, _
                                     ContactPerson As String, DiscountPercent As Double, EmailAddress As String, Fax As String, Frozen As SAPbobsCOM.BoYesNoEnum, CardName As String, _
                                     Phone1 As String, ReferenceDetails As String, SalesPersonCode As Integer, ShippingType As Integer, ExternalReference2, ExternalReference3 As String, sYN As String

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
        Else

            ExternalReference2 = ""
            ExternalReference3 = ""
        End If

        CISDealerFieldsUpdate(oCompany, oDealer, oBP.Address, oBP.Block, oBP.City, oBP.BillToState, oBP.ZipCode, oBP.Country, oBP.FreeText, oBP.ContactPerson, oBP.DiscountPercent, oBP.EmailAddress, oBP.Fax, oBP.Frozen, oBP.CardName, oBP.Phone1, oBP.ReferenceDetails, oBP.SalesPersonCode, oBP.ShippingType, ExternalReference2, ExternalReference3)

        'oCustomer.Address1 = oBP.Address
        'oCustomer.Address2 = oBP.BillToBuildingFloorRoom
        'oCustomer.City = oBP.City
        'oCustomer.State = oBP.BillToState
        'oCustomer.Zip = oBP.MailZipCode
        'oCustomer.Country = oBP.Country

        'oCustomer.Comment = oBP.FreeText

        'oCustomer.Contact = oBP.ContactPerson
        ''oCustomer.CSRId = oBP.OwnerIDNumber 
        ''oCustomer.CustomerId 'Not Editable
        ''oCustomer.CustomerNumber 'Not Editable
        ''oCustomer.DealerId '?
        ''oCustomer.DefaultLineItemAdjustment '?
        'oCustomer.DiscountPct = oBP.DiscountPercent
        'oCustomer.Email = oBP.EmailAddress
        ''oCustomer.ExternalReference2 = '??
        'oCustomer.Fax = oBP.Fax
        'If oBP.Frozen = SAPbobsCOM.BoYesNoEnum.tYES Then
        '    oCustomer.IsActive = False
        'Else
        '    oCustomer.IsActive = True
        'End If
        'oCustomer.Name = oBP.CardName
        'oCustomer.Phone = oBP.Phone1
        'oCustomer.Reference = oBP.ReferenceDetails '?
        'oCustomer.SalesRepId = oBP.SalesPersonCode
        'oCustomer.ExternalReference1 = ClsB1CIS.GetShipName(oCompany, oBP.ShippingType)






    End Sub
    Private Shared Sub CISCustomerFields(ByRef oCustomer As CISDLL.CIS_API.clsCustomer, oBP As SAPbobsCOM.BusinessPartners, oCompany As SAPbobsCOM.Company, sCurrency As String)
        Dim s As String
        Dim Address As String, BillToBuildingFloorRoom As String, City As String, BillToState As String, MailZipCode As String, Country As String, FreeText As String, _
                                     ContactPerson As String, DiscountPercent As Double, EmailAddress As String, Fax As String, Frozen As SAPbobsCOM.BoYesNoEnum, CardName As String, _
                                     Phone1 As String, ReferenceDetails As String, SalesPersonCode As Integer, ShippingType As Integer, ExternalReference2, ExternalReference3 As String, sYN As String, _
                                     iPayterms As Integer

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
        Else
            iPayterms = 0
            Try
                iPayterms = oBP.PayTermsGrpCode
            Catch ex As Exception
            End Try

            ExternalReference2 = GetPaymentTerms(iPayterms, oCompany)

            ExternalReference3 = ""
            Try
                ExternalReference3 = oBP.UserFields.Fields.Item("U_JC1_PORequired").Value
            Catch
            End Try

            If UCase(sCompanyCustomized) = "BOGEN" Then

                If ExternalReference3 <> "N" Then
                    ExternalReference3 = "Y"
                End If

            End If


        End If

        CardName = oBP.CardName
        If IsNothing(CardName) Then
            CardName = ""
        End If
        If CardName.Trim = "" Then
            CardName = oBP.CardCode
        End If




        CISCustomerFieldsUpdate(oCompany, oCustomer, oBP.Address, oBP.Block, oBP.City, oBP.BillToState, oBP.ZipCode, oBP.Country, oBP.FreeText, oBP.ContactPerson, oBP.DiscountPercent, oBP.EmailAddress, oBP.Fax, oBP.Frozen, CardName, oBP.Phone1, oBP.ReferenceDetails, oBP.SalesPersonCode, oBP.ShippingType, ExternalReference2, ExternalReference3, sCurrency)


    End Sub
    Public Shared Function HandleSalesRep(iSalesRepId As Integer, oCompany As SAPbobsCOM.Company) As Integer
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
    Public Shared Function GetSalesRep(sCISKey As String, oCompany As SAPbobsCOM.Company) As Integer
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
                    objJson = currentOdataService.Get_PostJson(sCommand, "GET")
                    arJson = objJson("value")
                    If arJson.Count < 1 Then
                        Return -1
                    Else
                        Return CInt(arJson(0))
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


    End Function
    Public Shared Function CISUserNameQuery(sCISKey As String) As String
        Dim qryInput As New CISDLL.CIS_API.clsLocationQueryInput
        Dim FilterList(0) As CISDLL.CIS_API.clsLocationFilter
        Dim s, sName, FIRSTNAME, LASTNAME As String
        Dim oqryResponse As CISDLL.CIS_API.clsQuoteBuilderUserQueryResponse
        Dim oUser As CISDLL.CIS_API.clsQuoteBuilderUser
        Dim LocationField1 As CIS_API.LocationField
        Dim oCIS_API As CISDLL.CIS_API.CIS_API4

        oCIS_API = ClsB1CIS.oCIS_API

        LocationField1 = CIS_API.LocationField.ID


        Try


            FilterList(0) = New CISDLL.CIS_API.clsLocationFilter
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
    Public Shared Function CISUserQuery(sKey As String, ByRef iCisUser As Integer) As Boolean
        Dim qryInput As New CISDLL.CIS_API.clsLocationQueryInput
        Dim FilterList(1) As CISDLL.CIS_API.clsLocationFilter
        Dim s, FIRSTNAME, LASTNAME, aName() As String
        Dim oqryResponse As CISDLL.CIS_API.clsQuoteBuilderUserQueryResponse
        Dim oUser As CISDLL.CIS_API.clsQuoteBuilderUser
        Dim LocationField1, LocationField2 As CIS_API.LocationField
        Dim oCIS_API As CISDLL.CIS_API.CIS_API4

        oCIS_API = ClsB1CIS.oCIS_API

        LocationField1 = CIS_API.LocationField.FIRSTNAME
        LocationField2 = CIS_API.LocationField.LASTNAME
        iCisUser = 0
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



            FilterList(0) = New CISDLL.CIS_API.clsLocationFilter
            FilterList(0).Field = LocationField1
            FilterList(0).PredValue = FIRSTNAME
            FilterList(0).Relation = CIS_API.QueryRelation.EQ
            '
            FilterList(1) = New CISDLL.CIS_API.clsLocationFilter
            FilterList(1).Field = LocationField2
            FilterList(1).PredValue = LASTNAME
            FilterList(1).Relation = CIS_API.QueryRelation.EQ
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


    Private Shared Function GetPaymentTerms(iPayterms As Integer, oCompany As SAPbobsCOM.Company) As String
        Dim sSQL, sPayTerms As String, rs As SAPbobsCOM.Recordset

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        sPayTerms = ""

        If iPayterms > 0 Then
            sSQL = "Select ""PymntGroup""  from OCTG where ""GroupNum"" = " & iPayterms.ToString
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                sPayTerms = rs.Fields.Item(0).Value
            End If

        End If

        Return sPayTerms

    End Function
    Private Shared Sub CISDealerFieldsUpdate(oCompany As SAPbobsCOM.Company, ByRef oDealer As CISDLL.CIS_API.clsDealer, Address As String, Block As String, City As String, BillToState As String, MailZipCode As String, Country As String, FreeText As String, _
                                     ContactPerson As String, DiscountPercent As Double, EmailAddress As String, Fax As String, Frozen As SAPbobsCOM.BoYesNoEnum, CardName As String, Phone1 As String, ReferenceDetails As String, SalesPersonCode As Integer, ShippingType As Integer, ExternalReference2 As String, ExternalReference3 As String)
        Dim s As String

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
    Private Shared Sub CISCustomerFieldsUpdate(oCompany As SAPbobsCOM.Company, ByRef oCustomer As CISDLL.CIS_API.clsCustomer, Address As String, Block As String, City As String, BillToState As String, MailZipCode As String, Country As String, FreeText As String, _
                                        ContactPerson As String, DiscountPercent As Double, EmailAddress As String, Fax As String, Frozen As SAPbobsCOM.BoYesNoEnum, CardName As String, Phone1 As String, ReferenceDetails As String, SalesPersonCode As Integer, ShippingType As Integer, ExternalReference2 As String, ExternalReference3 As String, sCurrency As String)
        Dim s As String, CISUser As Integer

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


        If UCase(sCompanyCustomized) = "RAZ" Or UCase(sCompanyCustomized) = "BOGEN" Then
            CISUser = HandleSalesRep(SalesPersonCode, oCompany)
            oCustomer.SalesRepId = CISUser
        End If

        oCustomer.ExternalReference1 = ClsB1CIS.GetShipName(oCompany, ShippingType)
        oCustomer.ExternalReference2 = ExternalReference2
        oCustomer.ExternalReference3 = ExternalReference3

        Try
            oCustomer.DealerId = 1
        Catch
        End Try
        oCustomer.CurrencyLocale = sCurrency


    End Sub

    Public Shared Sub GetHeaderValues(oProductListPartAggregate As CIS_API.clsProductListPartAggregate, ByRef sShortText As String)

        Dim OneExtraField As CIS_API.T_FIELDDATA, sFieldName As String, sFieldValue As String

        sShortText = ""

        For Each OneExtraField In oProductListPartAggregate.ExtraFieldData
            sFieldName = OneExtraField.Name
            sFieldValue = OneExtraField.Value
            If sFieldName = "Short Text" Then
                sShortText = sFieldValue.Trim
            End If

        Next

    End Sub
    Public Shared Function GetGroupFromSmartPart(oCompany As SAPbobsCOM.Company, ModelCode As String, SmartPart As String) As Integer
        Dim rs As SAPbobsCOM.Recordset, sSQL, sCode As String, bFound As Boolean
        Dim ErrMsg, sSegments, arSegments(), arSmartPart(), sSeries As String, i, iItmsGrpCod As Integer

        rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)

        Try

            'Assume Series is always first segment
            arSmartPart = SmartPart.Split("-")
            sSeries = arSmartPart(0)

            If bServiceLayer Then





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
    Public Shared Function GetVendorSmartPart(oCompany As SAPbobsCOM.Company, VendorID As String, ModelCode As String, SmartPart As String, ItemList As String, ByRef VendorSmartPart As String, ByRef dVendCost As Double, ByRef ErrMsg As String) As Boolean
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

                ClsB1CIS.ParseItemList(arItem, i, sItemCode, dQty)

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
    Private Shared Function GetSmartPartValue(oMappingData As SAPbobsCOM.GeneralData, oMapping As SAPbobsCOM.GeneralDataCollection, sCategory As String, sValue As String, ByRef ErrMsg As String) As String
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
    Public Shared Function GETUDOData(sUDO As String, sKeyField As String, sKey As String, ByRef oGeneralData As SAPbobsCOM.GeneralData, ByRef oGeneralService As SAPbobsCOM.GeneralService, oCompany As SAPbobsCOM.Company) As Boolean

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
    Public Shared Function GetOrCreateBOM_API(oProducListConfig As CIS_API.clsProductListConfig, oBomContents As CISDLL.CIS_API.clsProductListQuestion(), ByRef dTotPrice As Double, ByRef dTotCost As Double, ByRef sAnswerText As String, oCompany As SAPbobsCOM.Company, sItemGroup As String, sBomWhse As String, ManageSerial As String, ManageBatch As String, bIntegration As Boolean, sIntegration As String, sBomType As String, bQuoteBuilder As Boolean, bIncludeQuestion As Boolean, sAnswerSeparator As String, sPlanningSystem As String, ByRef lPrices As List(Of Double), iDealerId As Integer, ByRef DescriptionOverwrite As String) As String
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
        Dim oProducListConfigContents() As CISDLL.CIS_API.clsProductListQuestion
        Dim oQuestion As New CISDLL.CIS_API.clsProductListQuestion
        Dim oQuestions() As CISDLL.CIS_API.clsProductListQuestion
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
                rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)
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

                    bBomFound = ClsB1CIS.GetItemByItemCode(oCompany, sSmartPartItemCode.Trim, sBOM)
                Else
                    bBomFound = ClsB1CIS.GetItemByItemCode(oCompany, oProducListConfig.SmartPart.Trim, sBOM)
                End If
            Else
                bBomFound = ClsB1CIS.GetItemByJC1BOM(oCompany, sJC1BOM, sBOM)
            End If


            If bBomFound = True Then

                If ClsB1CIS.bBOMSmtPt = True Then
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
                sItemGroup = ClsB1CIS.GetGroupFromSmartPart(oCompany, oProducListConfig.ModelName, sSmartPartItemCode)
                If bCreate = True Then
                    CreateBOM_OITM(oCompany, sSmartPartItemCode.Trim, sBOM, sDescription, sItemGroup, sPlanningSystem, ManageSerial, ManageBatch, sJC1BOM, bIntegration, sIntegration, sBomType, sBomWhse)
                End If

            ElseIf bCreate = False Then
                'BOM could exist but if not then create it
                'sSQL = "select * from oitt where  Code = '" & sBOM & "'"

                ''''Not sure this section would ever be executed

                If bServiceLayer Then
                    bBomExists = True
                    Try
                        currentOdataService.GetOneBOM(sBOM, "TreeCode")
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
                If ClsB1CIS.bBOMSmtPt = True Then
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
    Public Shared Function CreateBOM_Id(oCompany As SAPbobsCOM.Company) As String
        Dim sSQL As String, iSuffix As Integer, rs As SAPbobsCOM.Recordset, sResult, sBOM, sMaxBOM As String, rsltItems As List(Of B1ServiceLayer_1.SAPB1.Item)
        Dim sFilter, sSelect, sApply As String, slItem As B1ServiceLayer_1.SAPB1.Item

        Try

            If bServiceLayer Then

                sResult = currentOdataService.GetNextBOMID_SL()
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
    Public Shared Function CreateBomItemIfMissing(sBOM As String)

        ''''???????

        Dim sSQL, sResult As String, rs As SAPbobsCOM.Recordset

        sSQL = "select * from oitt where  ""Code"" = '" & sBOM & "'"
        rs.DoQuery(sSQL)

        'If rs.RecordCount < 1 Then
        '    CreateBOM(oProducListConfig, oProducListConfigContents, sBOM, oCompany, bIntegration, sIntegration, sBomType)
        '    oItem = oCompany.GetBusinessObject(BoObjectTypes.oItems)
        'End If

    End Function
    Public Shared Function GetItemByJC1BOM(oCompany As SAPbobsCOM.Company, sJC1BOM As String, ByRef sBOM As String, Optional sItemCode As String = "") As Boolean
        Dim sSQL, sResult As String, rs As SAPbobsCOM.Recordset
        Dim sFilter, sSelect As String

        If bServiceLayer = True Then

            Dim oItem As B1ServiceLayer_1.SAPB1.Item
            Dim rsltItems As List(Of B1ServiceLayer_1.SAPB1.Item)


            'sFilter = "startswith(U_JC1BOM,'ItemId:Z300;Quantity:1;ItemId:Z405;Quantity:1;ItemId:Z506T;Quantity:1;ItemId:Z7MFX12;Quantity:1')"

            '" startswith(U_JC1BOM,'ItemId:Z300;Quantity:1;ItemId:Z405;Quantity:1;ItemId:Z506T;Quantity:1;ItemId:Z7MFX12;Quantity:1') and ItemCode eq 'CBM1000008'"

            sFilter = "startswith(U_JC1BOM,'" & sJC1BOM.Trim & "')"
            If sItemCode.Trim <> "" Then
                sFilter &= " and ItemCode eq '" & sItemCode.Trim & "'"
            End If
            sSelect = "ItemCode"


            rsltItems = currentOdataService.GetItemsByFilter(sFilter, sSelect)


            If rsltItems Is Nothing Then
                sBOM = ""
                Return False

            ElseIf rsltItems.Count = 0 Then
                sBOM = ""
                Return False


            Else
                sBOM = rsltItems(0).ItemCode
                Return True
            End If


        Else
            rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)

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
    Public Shared Function GetItemByItemCode(oCompany As SAPbobsCOM.Company, sItemCode As String, ByRef sBOM As String) As Boolean
        Dim sSQL, sResult As String, rs As SAPbobsCOM.Recordset




        If bServiceLayer = True Then

            Dim oItem As B1ServiceLayer_1.SAPB1.Item

            oItem = currentOdataService.GetOneItem(sItemCode, "ItemCode")

            If Not IsNothing(oItem) Then

                sBOM = oItem.ItemCode
                Return True
            Else
                sBOM = ""
                Return False
            End If

        Else
            rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)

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
    Public Shared Function UpdateSmartPart(oCompany As SAPbobsCOM.Company, sSmartPart As String, sItemList As String, ByRef bCreate As Boolean, ByRef ErrMsg As String) As Boolean
        Dim oItem As SAPbobsCOM.Items, bFound As Boolean
        Dim iRet, iErr As Integer, sErr As String

        Try

            'if the smart part already exists with a different BOM Configuration. Overwrite it!
            oItem = oCompany.GetBusinessObject(BoObjectTypes.oItems)
            bFound = oItem.GetByKey(sSmartPart.Trim)
            If bFound Then
                oItem.UserFields.Fields.Item("U_JC1BOM").Value = sItemList
                iRet = oItem.Update()
                If iRet <> 0 Then
                    oCompany.GetLastError(iErr, sErr)
                    ErrMsg = sErr
                    Return False
                End If
                bCreate = False
            Else
                bCreate = True
            End If
            Return True


        Catch ex As Exception
            ErrMsg = "GetOrCreateSmartPart: " & ex.Message
            Return False
        End Try

    End Function
    Public Shared Function GetAlternatePriceTotals(oCompany As SAPbobsCOM.Company, sItemList As String, ByRef dTotal1 As Double, ByRef dTotal2 As Double, ByRef dTotal3 As Double, ByRef ErrMsg As String) As Boolean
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
    Public Shared Sub ParseItemList(arItems() As String, j As Integer, ByRef sItemCode As String, ByRef dQty As Double)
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
    Public Shared Function GetPriceByListName(oCompany As SAPbobsCOM.Company, sPricelist As String, sItemCode As String) As Double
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
    Public Shared Sub CreateBOM_OITM(oCompany As SAPbobsCOM.Company, sItemCode As String, sSmartPart As String, sDescription As String, sItemGroup As String, sPlanningSystem As String, _
                             ManageSerial As SAPbobsCOM.BoYesNoEnum, ManageBatch As SAPbobsCOM.BoYesNoEnum, sJC1BOM As String, bIntegration As Boolean, sIntegration As String, sBOMType As String, sBOMWhse As String)
        Dim oItem_SL As B1ServiceLayer_1.SAPB1.Item

        'Create the BOM item

        If bServiceLayer Then


            oItem_SL = B1ServiceLayer_1.SAPB1.Item.CreateItem(sItemCode)
            'Create the BOM item

            If IsNumeric(sItemGroup) Then
                oItem_SL.ItemsGroupCode = sItemGroup
            End If

            'description = oProducListConfig.ModelName & " - " & sItem as string
            oItem_SL.ItemName = sDescription
            oItem_SL.ProcurementMethod = SAPbobsCOM.BoProcurementMethod.bom_Make.ToString
            If sPlanningSystem.Trim = "0" Then
                oItem_SL.PlanningSystem = SAPbobsCOM.BoPlanningSystem.bop_MRP.ToString
            Else
                oItem_SL.PlanningSystem = SAPbobsCOM.BoPlanningSystem.bop_None.ToString
            End If
            'sPlanningSystem.Trim
            oItem_SL.ManageSerialNumbers = ManageSerial
            oItem_SL.ManageBatchNumbers = ManageBatch
            oItem_SL.U_JC1BOM = sJC1BOM
            oItem_SL.U_JC1Synch = "N"
            oItem_SL.U_JC1SMTPT = sSmartPart
            If bIntegration = True And sIntegration = "BXP" Then
                Try
                    ''''oItem_SL.U_BXPMTOPl = "Y"
                Catch ex As Exception
                End Try
            End If
            'For SED/Valogix integration
            Try
                ''''oItem_SL.U_VLGX_VIV = "N"
            Catch
                'Just Skip
            End Try

            'oItem.
            oItem_SL.InventoryUOM = "EA"
            oItem_SL.PurchaseUnit = "EA"
            oItem_SL.SalesUnit = "EA"
            If sBOMWhse.Trim <> "" Then
                oItem_SL.DefaultWarehouse = sBOMWhse
            End If
            oItem_SL.SalesItem = BoYesNoEnum.tYES.ToString
            oItem_SL.ManageSerialNumbers = BoYesNoEnum.tNO.ToString
            oItem_SL.ManageBatchNumbers = BoYesNoEnum.tNO.ToString
            Select Case sBOMType
                Case "Sales", "Assembly", "Template"
                    oItem_SL.InventoryItem = BoYesNoEnum.tNO.ToString
                    oItem_SL.PurchaseItem = BoYesNoEnum.tNO.ToString
                Case "None"
                    oItem_SL.InventoryItem = BoYesNoEnum.tNO.ToString
                    oItem_SL.PurchaseItem = BoYesNoEnum.tYES.ToString
                Case "SmartPart"
                    oItem_SL.InventoryItem = BoYesNoEnum.tYES.ToString
                    oItem_SL.PurchaseItem = BoYesNoEnum.tYES.ToString
                Case Else 'Production
                    oItem_SL.InventoryItem = BoYesNoEnum.tYES.ToString
                    oItem_SL.PurchaseItem = BoYesNoEnum.tNO.ToString
            End Select

            oItem_SL.PurchaseItem = BoYesNoEnum.tNO.ToString
            If bIntegration And sIntegration = "PPSONE" Then
                oItem_SL.PurchaseItem = BoYesNoEnum.tYES.ToString
            End If

            If UCase(sCompanyCustomized) = "VISION33" Then
                oItem_SL.WarrantyTemplate = "Bronze Warranty"
                oItem_SL.PurchaseItem = BoYesNoEnum.tYES.ToString
            End If


            Try
                currentOdataService.AddNewItem(oItem_SL)
            Catch ex As Exception
                Dim ex1 As New Exception("CreateBOMItem" & ex.Message)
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
    Private Shared Sub CheckSmartPartProductList(sItemCode As String, sJC1BOM As String, oCompany As SAPbobsCOM.Company, oProducListConfig As CIS_API.clsProductListConfig, oContents As CISDLL.CIS_API.clsProductListQuestion(), bIntegration As Boolean, sIntegration As String, sBOMType As String)
        Dim sSQL, sJC1BOMNew As String, rs As SAPbobsCOM.Recordset, sBOM
        Dim iRet, ierr As Integer, sErr As String, bFound As Boolean, i As Integer
        Dim bBOM_OK As Boolean, sBody As String
        Dim oOITM As SAPbobsCOM.Items, oBOM As SAPbobsCOM.ProductTrees
        Dim oBOM_SL As B1ServiceLayer_1.SAPB1.ProductTree
        Dim oOITM_SL As B1ServiceLayer_1.SAPB1.Item

        Try
            If sBOMType = "None" Then
                Exit Sub
            End If

            bBOM_OK = GetItemByJC1BOM(oCompany, sJC1BOM, sBOM, sItemCode)
            If bBOM_OK Then
                Exit Sub
            End If



            sJC1BOMNew = ""

            oBOM_SL = GetOneBOM(oCompany, sItemCode, oBOM)

            HandleBOMItemsSL(oBOM_SL, oProducListConfig, oContents, bIntegration, sIntegration, oCompany)

            Dim ProductTreeLine As B1ServiceLayer_1.SAPB1.ProductTreeLine
            Dim sSeg As String

            'Re-calc JC1BOM
            For Each ProductTreeLine In oBOM_SL.ProductTreeLines
                If ProductTreeLine.ItemType = ProductionItemType.pit_Item.ToString Then
                    sSeg = ";ItemId:" & ProductTreeLine.ItemCode.Trim
                    sJC1BOMNew &= sSeg
                    sSeg = ";Quantity:" & ProductTreeLine.Quantity.ToString
                    sJC1BOMNew &= sSeg
                End If
            Next


            '
            If bServiceLayer Then

                'PUT the new BOM for overwrite
                currentOdataService.UpdateBOM_PUT(oBOM_SL)
                '''Update the Item
                oOITM_SL = currentOdataService.GetOneItem(oBOM_SL.TreeCode, "ItemCode, U_JC1BOM")
                oOITM_SL.ItemCode = oBOM_SL.TreeCode
                oOITM_SL.U_JC1BOM = sJC1BOMNew
                currentOdataService.UpdateItem(oOITM_SL)

            Else

                ''''Copy the lines to the Bom
                For Each ProductTreeStage In oBOM_SL.ProductTreeStages

                    oBOM.Stages.Add()
                    oBOM.Stages.SetCurrentLine(oBOM.Stages.Count - 1)
                    oBOM.Stages.StageEntry = ProductTreeStage.StageEntry

                Next

                For Each ProductTreeLine In oBOM_SL.ProductTreeLines


                    If ProductTreeLine.ItemType = ProductionItemType.pit_Item.ToString Then

                        oBOM.Items.Add()
                        oBOM.Items.SetCurrentLine(oBOM.Items.Count - 1)
                        oBOM.Items.ItemCode = ProductTreeLine.ItemCode
                        oBOM.Items.Quantity = ProductTreeLine.Quantity
                        oBOM.Items.StageID = ProductTreeLine.StageID
                        oBOM.Items.ItemType = ProductionItemType.pit_Item

                    ElseIf ProductTreeLine.ItemType = ProductionItemType.pit_Resource.ToString Then

                        oBOM.Items.Add()
                        oBOM.Items.SetCurrentLine(oBOM.Items.Count - 1)
                        oBOM.Items.ItemCode = ProductTreeLine.ItemCode
                        oBOM.Items.Quantity = ProductTreeLine.Quantity
                        oBOM.Items.StageID = ProductTreeLine.StageID
                        oBOM.Items.ItemType = ProductionItemType.pit_Resource

                    ElseIf ProductTreeLine.ItemType = ProductionItemType.pit_Text.ToString Then

                        oBOM.Items.Add()
                        oBOM.Items.SetCurrentLine(oBOM.Items.Count - 1)
                        oBOM.Items.ItemType = ProductionItemType.pit_Text
                        oBOM.Items.LineText = ProductTreeLine.LineText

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
    Public Shared Function UpdateBOM(oCompany As SAPbobsCOM.Company, oBOM_SL As B1ServiceLayer_1.SAPB1.ProductTree, oBOM As SAPbobsCOM.ProductTrees) As Boolean
        Dim bFound As Boolean, oOITM As SAPbobsCOM.Items, sSeg As String, sJC1BOMNew As String

        Dim ProductTreeLine As B1ServiceLayer_1.SAPB1.ProductTreeLine


        For Each ProductTreeLine In oBOM_SL.ProductTreeLines
            sSeg = ";ItemId:" & ProductTreeLine.ItemCode.Trim
            sJC1BOMNew &= sSeg
            sSeg = ";Quantity:" & ProductTreeLine.Quantity.ToString
            sJC1BOMNew &= sSeg
        Next



        If bServiceLayer = True Then
            'Update the BOM
            'Update the item

        Else
            Dim iret, ierr As Integer, serr As String

            iret = oBOM.Update
            If iret <> 0 Then
                oCompany.GetLastError(ierr, serr)
                Dim ex As New Exception(serr)
                Throw ex
            End If

            bFound = oOITM.GetByKey(oBOM_SL.TreeCode.Trim.Trim)
            If bFound = False Then
                Dim ex As New Exception(" Item Not Found: " & oBOM_SL.TreeCode.Trim & " ")
                Throw ex
            End If

            'Add the new lines

            For Each ProductTreeLine In oBOM_SL.ProductTreeLines



            Next


            'Update the Item
            oOITM.UserFields.Fields.Item("U_JC1BOM").Value = sJC1BOMNew.Trim
            iret = oOITM.Update
            If iret <> 0 Then
                oCompany.GetLastError(ierr, serr)
                Dim ex As New Exception(serr)
                Throw ex
            End If



        End If

    End Function
    Public Shared Function GetOneBOM(oCompany As SAPbobsCOM.Company, sBOM As String, ByRef oBOM As SAPbobsCOM.ProductTrees) As B1ServiceLayer_1.SAPB1.ProductTree
        Dim oOITM As SAPbobsCOM.Items, rs As SAPbobsCOM.Recordset
        Dim oBOM_SL As B1ServiceLayer_1.SAPB1.ProductTree, bFound As Boolean

        If bServiceLayer = True Then
            oBOM_SL = currentOdataService.GetOneBOM(sBOM, "TreeCode,ProductTreeLines,ProductTreeStages") '"TreeCode, ProductTreeLines"
            oBOM_SL.ProductTreeStages = New System.Collections.ObjectModel.ObservableCollection(Of B1ServiceLayer_1.SAPB1.ProductTreeStage)
            oBOM_SL.ProductTreeLines = New System.Collections.ObjectModel.ObservableCollection(Of B1ServiceLayer_1.SAPB1.ProductTreeLine)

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


            oBOM_SL = New B1ServiceLayer_1.SAPB1.ProductTree
            oBOM_SL.TreeCode = oBOM.TreeCode
            oBOM_SL.ProductDescription = oBOM.ProductDescription
            'Other fields as needed
        End If

        Return oBOM_SL


    End Function
    Public Shared Sub HandleBOMItemsSL(ByRef oBOM_SL As B1ServiceLayer_1.SAPB1.ProductTree, oProducListConfig As CIS_API.clsProductListConfig, oContents As CISDLL.CIS_API.clsProductListQuestion(), bIntegration As Boolean, sIntegration As String, oCompany As SAPbobsCOM.Company)
        Dim bOK As Boolean, iRet, iErr, i As Integer, sErr, spartnumber As String
        Dim bFirst, bFirstStage As Boolean, smsg As String
        Dim oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim sItemCode, sCategory, s As String, dQuantity As Double
        Dim oProductListItem As CIS_API.clsProductListItem, sItemType As String, n, iStage, iStageEntry As Integer
        Dim ProductTreeStage As B1ServiceLayer_1.SAPB1.ProductTreeStage
        Dim ProductTreeLine As B1ServiceLayer_1.SAPB1.ProductTreeLine
        Dim ProductResource As B1ServiceLayer_1.SAPB1.Resource
        bFirst = True
        bFirstStage = True
        iStage = 0
        'Dim oProducListConfigContents() As CISDLL.CIS_API.clsProductListQuestion
        'Dim oQuestion As New CISDLL.CIS_API.clsProductListQuestion
        'Dim oQuestions() As CISDLL.CIS_API.clsProductListQuestion


        Dim oProducListConfigContents() As CISDLL.CIS_API.clsProductListQuestion
        Dim oQuestion As New CISDLL.CIS_API.clsProductListQuestion
        Dim oQuestions() As CISDLL.CIS_API.clsProductListQuestion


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
                                        If 1 = 2 Then
                                            sItemCode = "2"
                                        End If
                                        iStageEntry = GetStageEntry(sItemCode, oCompany)

                                        ProductTreeStage = New B1ServiceLayer_1.SAPB1.ProductTreeStage
                                        ProductTreeStage.StageEntry = iStageEntry
                                        oBOM_SL.ProductTreeStages.Add(ProductTreeStage)
                                        iStage += 1


                                        'n = oBOM_SL.ProductTreeStages.Count
                                        'If n = 0 Then
                                        '    iStage = 1
                                        'Else
                                        '    iStage += 1
                                        'End If
                                        'If bFirstStage Then
                                        '    bFirstStage = False
                                        '    iStage = 1
                                        'Else
                                        '    ProductTreeStage = New B1ServiceLayer_1.SAPB1.ProductTreeStage
                                        '    oBOM_SL.ProductTreeStages.Add(ProductTreeStage)
                                        '    iStage += 1
                                        'End If
                                        'oBOM_SL.ProductTreeStages(iStage).StageEntry = iStageEntry

                                    ElseIf oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Item Then

                                        If dQuantity = 0 Then
                                            GoTo Next_BOM_Item
                                        End If

                                        If sItemCode.Trim <> "" Then
                                            ProductTreeLine = New B1ServiceLayer_1.SAPB1.ProductTreeLine
                                            ProductTreeLine.ItemCode = sItemCode.Trim
                                            ProductTreeLine.Quantity = dQuantity
                                            If bIntegration = True Then
                                                If sIntegration = "ProductionOne" Then
                                                    ''''ProductTreeLine.U_NBS_MatlQty = dQuantity
                                                End If
                                            End If
                                            If iStage <> 0 Then
                                                ProductTreeLine.StageID = iStage
                                            End If
                                            ProductTreeLine.PriceList = -2
                                            If sCategory.Trim = "B1_Resources" Then 'This is for backwards compatibility - some customers may still be using this.
                                                ProductTreeLine.ItemType = ProductionItemType.pit_Resource.ToString
                                            Else
                                                ProductTreeLine.ItemType = ProductionItemType.pit_Item.ToString
                                            End If
                                            oBOM_SL.ProductTreeLines.Add(ProductTreeLine)

                                        End If


                                    ElseIf oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Resource Then

                                        If sItemCode.Trim <> "" Then


                                            Dim ProductTreeResource As B1ServiceLayer_1.SAPB1.Resource

                                            ProductTreeLine = New B1ServiceLayer_1.SAPB1.ProductTreeLine

                                            ProductTreeLine.ItemCode = sItemCode
                                            ProductTreeLine.ItemType = ProductionItemType.pit_Resource.ToString
                                            ProductTreeLine.Quantity = dQuantity
                                            If iStage <> 0 Then
                                                ProductTreeLine.StageID = iStage
                                            End If
                                            oBOM_SL.ProductTreeLines.Add(ProductTreeLine)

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
    Public Shared Sub HandleBOMItems(oBOM As SAPbobsCOM.ProductTrees, oProducListConfig As CIS_API.clsProductListConfig, oContents As CISDLL.CIS_API.clsProductListQuestion(), bIntegration As Boolean, sIntegration As String, oCompany As SAPbobsCOM.Company)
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
        'Dim oProducListConfigContents() As CISDLL.CIS_API.clsProductListQuestion
        'Dim oQuestion As New CISDLL.CIS_API.clsProductListQuestion
        'Dim oQuestions() As CISDLL.CIS_API.clsProductListQuestion

        Dim oProducListConfigContents() As CISDLL.CIS_API.clsProductListQuestion
        Dim oQuestion As New CISDLL.CIS_API.clsProductListQuestion
        Dim oQuestions() As CISDLL.CIS_API.clsProductListQuestion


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
    Public Shared Function GetStageEntry(sCode As String, oCompany As SAPbobsCOM.Company) As Integer
        Dim iStageEntry As Integer

        If bServiceLayer = True Then

            iStageEntry = currentOdataService.GetStageID(sCode)

        Else

            Dim rs As SAPbobsCOM.Recordset, sSQL As String
            rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)

            sSQL = "Select ""AbsEntry"" from ORST Where ""Code"" = '" & sCode.Trim & "'"
            rs.DoQuery(sSQL)
            If rs.RecordCount > 0 Then
                iStageEntry = rs.Fields.Item(0).Value
                Return iStageEntry
            Else
                Dim ex As New Exception("GetStageEntry: Stage Not Found: " & sCode)
                Throw ex
            End If

        End If


    End Function
    Public Shared Function SQLHANA(sSQL As String, oCompany As SAPbobsCOM.Company) As String
        Dim sSQLOut As String

        If oCompany.DbServerType = BoDataServerTypes.dst_HANADB Then

            sSQLOut = sSQL.Replace(" isnull(", " ifnull(")
            sSQLOut = sSQLOut.Replace(" len(", " length(")
            Return sSQLOut
        Else
            Return sSQL

        End If

    End Function
    Public Shared Sub CreateBOM(oProducListConfig As CIS_API.clsProductListConfig, oContents As CISDLL.CIS_API.clsProductListQuestion(), sBom As String, oCompany As SAPbobsCOM.Company, bIntegration As Boolean, sIntegration As String, sBomType As String)
        Dim bOK As Boolean, iRet, iErr, i As Integer, sErr, spartnumber As String
        Dim oBOM As SAPbobsCOM.ProductTrees, bFirst As Boolean, smsg As String
        Dim oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProducListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim sItemCode, sCategory, s As String, dQuantity As Double
        Dim oBOM_SL As B1ServiceLayer_1.SAPB1.ProductTree

        Try


            oBOM_SL = B1ServiceLayer_1.SAPB1.ProductTree.CreateProductTree(sBom)
            oBOM_SL.Quantity = 1
            oBOM_SL.TreeType = SAPbobsCOM.BoItemTreeTypes.iProductionTree.ToString

            Select Case sBomType
                Case "Sales"
                    oBOM_SL.TreeType = SAPbobsCOM.BoItemTreeTypes.iSalesTree.ToString
                Case "Assembly"
                    oBOM_SL.TreeType = SAPbobsCOM.BoItemTreeTypes.iAssemblyTree.ToString
                Case "Template"
                    oBOM_SL.TreeType = SAPbobsCOM.BoItemTreeTypes.iTemplateTree.ToString
                Case Else 'Production
                    oBOM_SL.TreeType = SAPbobsCOM.BoItemTreeTypes.iProductionTree.ToString

            End Select

            HandleBOMItemsSL(oBOM_SL, oProducListConfig, oContents, bIntegration, sIntegration, oCompany)

            If bServiceLayer Then

                currentOdataService.AddNewBom(oBOM_SL)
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

            Dim ex1 As New Exception("Error in CreateBOM: " & ex.Message)
            Throw ex1

        End Try


    End Sub
    Public Shared Sub SetQASeparator(ByRef sAnswerSeparator As String)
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
            ClsB1CIS.sQASeparator = ar(1)
        End If


    End Sub
    Private Shared Function CheckForInvalidPartNumber(oBOM As SAPbobsCOM.ProductTrees, oCompany As SAPbobsCOM.Company) As String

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
    Private Shared Function ValidateItemCode(ByVal sItemCode As String, oCompany As SAPbobsCOM.Company) As Boolean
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
    Public Shared Sub CreateItem(oCompany As SAPbobsCOM.Company, sItemCode As String, sDescription As String, ManageSerial As SAPbobsCOM.BoYesNoEnum, ManageBatch As SAPbobsCOM.BoYesNoEnum, _
                          sJC1BOM As String, SmartPart As String, sBomWhse As String, HeaderFields As HeaderFields, ModelDescription As String, AnswerText As String, Optional PurchaseItem As SAPbobsCOM.BoYesNoEnum = BoYesNoEnum.tNO)
        Dim oItem As SAPbobsCOM.Items
        Dim iRet, ierr As Integer, serr As String


        'Create the BOM item
        oItem = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems)
        oItem.ItemCode = sItemCode



        If HeaderFields.HDItemGroup.Trim <> "" Then
            oItem.ItemsGroupCode = GetItemGroup(HeaderFields.HDItemGroup.Trim, oCompany)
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
    Public Shared Function GetItemGroup(sItemGroup As String, oCompany As SAPbobsCOM.Company) As Integer
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, ItmsGrpCod As Integer
        rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)


        sSQL = "Select ""ItmsGrpCod"" from OITB where ""ItmsGrpNam"" = '" & sItemGroup.Trim & "'"
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then

            ItmsGrpCod = rs.Fields.Item(0).Value
            Return ItmsGrpCod

        Else

            Dim ex As New Exception("GetItemGroup Error. Invalid Item Group: " & sItemGroup)
            Throw ex

        End If





    End Function
    Public Shared Function GetItmFromSmartpart(oCompany As SAPbobsCOM.Company, sSegment As String) As Integer


        'Select ""ItmsGrpCod""  from OITM Where ""ItemCode"" = '0020006PER'""


        Dim rs As SAPbobsCOM.Recordset, sSQL As String, ItmsGrpCod As Integer
        rs = oCompany.GetBusinessObject(BoObjectTypes.BoRecordset)






    End Function
    Public Shared Function POST_Login(sMethod As String, strCommandType As String, Optional body As String = Nothing) As Jayrock.Json.JsonObject
        Dim listAdmininfo As ArrayList = New ArrayList(), s As String
        'Dim interRsltAdmininfo As DataServiceQuery(Of AdminInfo)
        'Dim response As QueryOperationResponse(Of AdminInfo) = Nothing
        'Dim queryOptions As UriOperationParameter() = Nothing
        'Dim queryOption As UriOperationParameter, 
        Dim lenBody As Integer = 0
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
                Dim cmdQuery As Uri = New Uri(strCurrentServiceURL & strCommandType)
                request = DirectCast(WebRequest.Create(cmdQuery), HttpWebRequest)
                request.Method = sMethod
                request.ContentType = "application/json;odata=minimalmetadata;charset=utf8"
                request.ContentLength = lenBody
                request.Accept = "application/json;odata=minimalmetadata"
                request.KeepAlive = True
                request.ServicePoint.Expect100Continue = False
                request.AllowAutoRedirect = True

                request.Timeout = 10000000

                'strB1Session = "B1SESSION=" & strCurrentSessionGUID
                'If Not String.IsNullOrEmpty(strCurrentRouteIDString) Then strB1Session += "; " & strCurrentRouteIDString
                'request.Headers.Add("Cookie", strB1Session)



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


                strB1Session = oJsonReturn("SessionId")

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
    Public Class HeaderFields

        Public HDUniqueCBM As String
        Public HDItemGroup As String
        Public HDUoM As String
        Public HDLeadTime As Integer


        Public Sub New()

            HDUniqueCBM = ""
            HDItemGroup = ""
            HDUoM = ""
            HDLeadTime = 0

        End Sub

    End Class

    Public Sub New()


    End Sub
End Class
