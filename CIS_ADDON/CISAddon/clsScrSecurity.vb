Imports System.Security.Cryptography
Imports System.Text
Imports System.Management

Public Class clsScrSecurity

    Public Shared sTemp As String
    Private oUtils As Object
    Public Shared Function GetPublicPrivateKey(ByRef sPublicKey As String) As String
        Dim publicPrivate As [String], publicKeyOnly As [String]

        Using rsa = New RSACryptoServiceProvider()

            ' This String consists only Public Key Information

            publicKeyOnly = rsa.ToXmlString(False)

            ' This String consists both Private/Public Key information


            publicPrivate = rsa.ToXmlString(True)
        End Using


        sPublicKey = publicKeyOnly
        Return publicPrivate




    End Function
    Private Shared Function GetDecryptionKey() As String

        Dim sKey As String

        sKey = "<RSAKeyValue><Modulus>me+TCq/AwseDAhKbK0Om0g6PtgREj+RxHTCP1a00+MC+Q+DqVOLXAR6kMpZnPR/ZUV5a0kMvZtPUZV5d/s4TQEwnZG6z1NM54uz66hrVHt8dFVcM4tDwDwHLIjc8S/uBmqelcQXeJCn2me/m/vMFjxNRzhoVMLEV9VKnBqI1QGc=</Modulus><Exponent>AQAB</Exponent><P>2TPQyoQiXQz0Ba9ndHCmJdYLkCgMRQNR2XODzaifoj9o8If//RstE2XmaS5rALMQYvDbpkVqyybf/iaSZxMffw==</P><Q>tW64DG1kg47SWMmhPnI/HbBcYrSagFC4x2wjKJqAlPr4AlUDTLxnleiwQ6bZq+0rD9TaXNIzNsuqUoTgUl9TGQ==</Q><DP>cpGDW59xJNX1TZ5lGqVk7mZGOSb2udxzaxkkd/GvKnz6FI4YOGECWM4SSH7kkDzjstzLb5wEJd5+nmeoJ9iNbw==</DP><DQ>VDWJcysq5ezaMJ+VGXjJVqxOlPmiZEATI2xLfUMIvx0lE2AF4g3oPin79cpxaVzxCa4Pk9l0L9Cjwx0tSM45sQ==</DQ><InverseQ>YUs2UcYohHraq2fek6McXmLd9xDo1m7EzZpXhrFuG6VId7FZeKk2gM6MlAVvd88pF5mDqq5ppvE6Bbp2ne+1pg==</InverseQ><D>MhWTxvdWBUm6o1MAb3wsa83XDkanNBYEg5XIRqJ7SLAVd6pXM9U2VSPuEpOC9Y1GPMYxUJYRdyhWw8CHXp8X/eLVtkjTLF9S+EGZmogidIHd7X5afz7bvUT3ePuz1nyfG/Ro/eMeU1Rt1dndi7jZwPLMgg4A5Nfc8zUK8J3bu/E=</D></RSAKeyValue>"

        Return sKey

    End Function

    Private Shared Function GetEncryptionKey() As String

        Dim sKey As String

        sKey = "<RSAKeyValue><Modulus>me+TCq/AwseDAhKbK0Om0g6PtgREj+RxHTCP1a00+MC+Q+DqVOLXAR6kMpZnPR/ZUV5a0kMvZtPUZV5d/s4TQEwnZG6z1NM54uz66hrVHt8dFVcM4tDwDwHLIjc8S/uBmqelcQXeJCn2me/m/vMFjxNRzhoVMLEV9VKnBqI1QGc=</Modulus><Exponent>AQAB</Exponent></RSAKeyValue>"

        Return sKey

    End Function

    Public Shared Function EncryptData(ByVal sDataToBeEncrypted As String) As String
        Dim encryptedData As Byte(), encryptedString As String, ba As Byte()
        Dim Encoding As New System.Text.UTF8Encoding, iLen As Integer, i, iEnd, iBlockLen As Integer, sStringBlock As String
        Dim sb As New System.Text.StringBuilder
        Dim iBlockSize As Integer = 86

        Try

            'Break the string into blocks of 86 chars each to encrypt by block
            iLen = sDataToBeEncrypted.Length - 1
            For i = 0 To iLen Step iBlockSize
                iEnd = i + iBlockSize - 1
                If iEnd > iLen Then
                    iBlockLen = iLen - i + 1
                Else
                    iBlockLen = iBlockSize
                End If
                sStringBlock = sDataToBeEncrypted.Substring(i, iBlockLen)
                ba = Encoding.GetBytes(sStringBlock)
                Using rsaPublicOnly = New RSACryptoServiceProvider()

                    rsaPublicOnly.FromXmlString(GetEncryptionKey())

                    encryptedData = rsaPublicOnly.Encrypt(ba, True)

                End Using

                encryptedString = ConvertByteToHex(encryptedData)

                sb.Append(encryptedString)




            Next i




            Return sb.ToString

        Catch ex As Exception
            Dim smsg = ex.Message
            Throw ex

        End Try


    End Function

    Public Shared Function DecryptData(ByVal encryptedData As String) As String
        Dim decryptedData As Byte(), DecryptedString As String, encryptedBytes As Byte(), iLen As Integer, i, iEnd, iBlockLen As Integer
        Dim Encoding As New System.Text.UTF8Encoding, sStringBlock As String
        Dim sb As New System.Text.StringBuilder
        Dim iBlockSize As Integer = 256


        'Break the string into blocks of 256 chars each to decrypt by block
        iLen = encryptedData.Length - 1
        For i = 0 To iLen Step iBlockSize

            iEnd = i + iBlockSize - 1
            If iEnd > iLen Then
                iBlockLen = iLen - i + 1
            Else
                iBlockLen = iBlockSize
            End If

            sStringBlock = encryptedData.Substring(i, iBlockLen)


            encryptedBytes = ConvertHexToByte(sStringBlock)


            Using rsaPublicPrivate = New RSACryptoServiceProvider()
                ' Providing Private key information to RSA Object
                rsaPublicPrivate.FromXmlString(GetDecryptionKey())
                ' Decrypting the encrypted data by using RSA object "rsaPublicPrivate"
                decryptedData = rsaPublicPrivate.Decrypt(encryptedBytes, True)
            End Using

            DecryptedString = Encoding.GetString(decryptedData)
            sb.Append(DecryptedString)


        Next



        Return sb.ToString


    End Function
    Public Function GetSQLServerKey(ByVal oCompany As SAPbobsCOM.Company) As String

        Dim rs As SAPbobsCOM.Recordset, sSQL, sSQLKey1 As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        'Get Server Key
        If oUtils.bHANA = True Then
            sSQL = "SELECT ""HARDWARE_KEY"" FROM M_LICENSE"
        Else
            sSQL = "SELECT CONVERT(varchar(100),SERVERPROPERTY('ComputerNamePhysicalNetBIOS') )"
        End If
        rs.DoQuery(sSQL)
        sSQLKey1 = rs.Fields.Item(0).Value

        Return sSQLKey1

    End Function
    Public Function GetCompanyVersion(ByVal sVersion As String) As String
        Dim sSAPVersion As String

        sSAPVersion = Mid(sVersion, 1, 3)
        If Left(sSAPVersion, 2) = "90" Then
            sSAPVersion = "90"
        End If

        oUtils.bHandleBins = True

        Select Case sSAPVersion
            Case "80", "800"
                oUtils.bHandleBins = False
                Return "2007"
            Case "880"
                oUtils.bHandleBins = False
                Return "8.8"
            Case "881"
                oUtils.bHandleBins = False
                Return "8.81"
            Case "882"
                oUtils.bHandleBins = False
                Return "8.82"
            Case "90"
                'oUtils.bHandleBins = False
                Return "9.0"
            Case "910"
                Return "9.1"
            Case "920"
                Return "9.2"
            Case "930"
                Return "9.3"
            Case "940"
                Return "9.4"
            Case "950"
                Return "9.5"
            Case "100"
                Return "10.0"
            Case Else
                If sSAPVersion.Length = 3 And sSAPVersion.Substring(0, 1) = "1" Then
                    Return "10.0"
                Else
                    Dim ex As New Exception("GetCompanyVersion: Invalid Company Version " & sSAPVersion)
                    Throw ex
                End If

        End Select


    End Function
    Public Shared Function ConvertByteToHex(ByVal ba As Byte()) As String
        Dim sb As StringBuilder, b As Byte, s As String


        sb = New StringBuilder(ba.Length * 2)


        For Each b In ba

            sb.AppendFormat("{0:x2}", b)
        Next

        Return sb.ToString()

    End Function
    Public Shared Function ConvertHexToByte(ByVal sHex As String) As Byte()
        Dim i, j As Integer, l As Long, lHalf As Long, sDecimal As String
        Dim sStr As String
        Dim ba As Byte()

        l = sHex.Length
        lHalf = l / 2
        ReDim ba(lHalf - 1)

        j = 0
        For i = 0 To sHex.Length - 2 Step 2

            sStr = sHex.Substring(i, 2)
            sDecimal = CLng("&H" & sStr)
            ba(j) = CInt(sDecimal)

            j += 1

        Next

        Return ba

    End Function
    Public Shared Function BreakOutKeyFields(ByVal sDecryptedKey As String, ByRef sProductField As String, ByRef sLicenseeName As String, _
        ByRef sSAPCusNo As String, ByRef sControlNum As String, ByRef sSQLKey As String, ByRef sSAPVersion As String, _
        ByRef sFAMVers As String, ByRef dtSupThru As Date, ByRef dtKeyIssue As Date, ByRef dtKeyExpire As Date, ByRef sLicenseePerson As String, ByRef dtAccept As Date, ByRef sSAPUser As String)

        Dim sLicenseFields As String()

        'Break out fields from decrypted key
        sLicenseFields = sDecryptedKey.Split(Chr(9))
        sProductField = sLicenseFields(0)
        sLicenseeName = sLicenseFields(1)
        sSAPCusNo = sLicenseFields(2)
        sControlNum = sLicenseFields(3)
        sSQLKey = sLicenseFields(4)
        sSAPVersion = sLicenseFields(5)
        sFAMVers = sLicenseFields(6)
        dtSupThru = sLicenseFields(7)
        dtKeyIssue = sLicenseFields(8)
        dtKeyExpire = sLicenseFields(9)
        sLicenseePerson = sLicenseFields(10)
        dtAccept = sLicenseFields(11)
        sSAPUser = sLicenseFields(12)




    End Function
    Public Shared Function EncryptRequestKey(ByVal oForm As SAPbouiCOM.Form, ByVal sDecryptedKey As String, ByRef sProduct As String, ByRef sLicenseeName As String, _
        ByRef sSAPCusNo As String, ByRef sControlNum As String, ByRef sSQLKey As String, ByRef sSAPVersion As String, _
        ByRef sFAMVers As String, ByRef dtSupThru As Date, ByRef dtKeyIssue As Date, ByRef dtKeyExpire As Date, ByVal sLicenseePerson As String, ByVal dtAccept As Date, ByVal sUserName As String)
        Dim dtYesterday As Date, sNewKey As String, sNewLicensee As String, sNewSAPCusNo As String

        dtYesterday = DateAdd(DateInterval.Day, -1, Now)

        sNewKey = AssembleAndEncryptKey(sProduct, sLicenseeName, sSAPCusNo, sControlNum, sSQLKey, sSAPVersion, sFAMVers, dtSupThru, dtKeyIssue, dtYesterday, sLicenseePerson, dtAccept, sUserName)

        Return sNewKey
    End Function
   
 
  

    Public Shared Function GetMACAddress() As String
        Dim mc As New ManagementClass("Win32_NetworkAdapterConfiguration")
        Dim moc As ManagementObjectCollection = mc.GetInstances()
        Dim MACAddress As String = [String].Empty
        For Each mo As ManagementObject In moc
            'If MACAddress = [String].Empty Then
            ' only return MAC Address from first card
            If CBool(mo("IPEnabled")) = True Then
                MACAddress = mo("MacAddress").ToString()
                Debug.WriteLine(MACAddress)
            End If
            'End If
            mo.Dispose()
        Next

        MACAddress = MACAddress.Replace(":", "")
        Return MACAddress
    End Function
    Public Shared Function AssembleAndEncryptKey(ByVal sProduct As String, ByVal sLicensee As String, ByVal sSAPCustNo As String, _
        ByVal sControlNum As String, _
        ByVal sSQLKey As String, ByVal sSAPVers As String, ByVal sFAMVers As String, ByVal dtSuptThru As Date, _
        ByVal dtKeyIssue As Date, ByVal dtKeyExpire As Date, ByVal sLicenseePerson As String, ByVal dtAccept As Date, ByVal sUserName As String) As String

        Dim sb As New System.Text.StringBuilder
        Dim sTab As String, sKey As String, sEncryptedKey As String, sDateStr As String


        sTab = Chr(9)

        'Product
        sb.Append(sProduct)
        sb.Append(sTab)
        'Licensee
        sb.Append(sLicensee)
        sb.Append(sTab)
        'SAP Customer Number
        sb.Append(sSAPCustNo)
        sb.Append(sTab)
        'FAMe Control Number
        sb.Append(sControlNum)
        sb.Append(sTab)
        'SQL Key (Server Name)
        sb.Append(sSQLKey)
        sb.Append(sTab)
        'SAP Version
        sb.Append(sSAPVers)
        sb.Append(sTab)
        'Version
        sb.Append(sFAMVers)
        sb.Append(sTab)
        'Support Thru Date
        sDateStr = Microsoft.VisualBasic.Format(dtSuptThru, "yyyy-MM-dd")
        sb.Append(sDateStr)
        sb.Append(sTab)
        'Key Issue Date
        sDateStr = Microsoft.VisualBasic.Format(dtKeyIssue, "yyyy-MM-dd")
        sb.Append(sDateStr)
        sb.Append(sTab)
        'Key Expiry Date
        sDateStr = Microsoft.VisualBasic.Format(dtKeyExpire, "yyyy-MM-dd")
        sb.Append(sDateStr)
        sb.Append(sTab)
        'Licensee Person
        sb.Append(sLicenseePerson)
        sb.Append(sTab)
        'License Accept Date
        sDateStr = Microsoft.VisualBasic.Format(dtAccept, "yyyy-MM-dd")
        sb.Append(sDateStr)
        sb.Append(sTab)
        sb.Append(sUserName)


        sKey = sb.ToString

        'Debug.WriteLine(sKey.Length.ToString)

        sEncryptedKey = clsScrSecurity.EncryptData(sKey)

        Return sEncryptedKey

    End Function

    Public Sub New(oUtils_In As Object)
        oUtils = oUtils_In

    End Sub
End Class
