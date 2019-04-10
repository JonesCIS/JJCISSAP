Imports System.Data
Imports System.Net
Imports System.IO
Imports System.Text
Imports Jayrock
Imports Jayrock.Json
Imports Jayrock.Json.Conversion

Public Class ClsValidateGEO
    Public Function HandleUSGeoCoder(ByVal source As String, ByRef w As Jayrock.Json.JsonTextWriter, ByVal data As JsonObject) As Boolean
        Dim USGURl, USGAuthKey, sUrl, sResponse As String
        Dim myRequest As WebRequest
        Dim myResponse As WebResponse
        Dim stream As Stream, sr As StreamReader, XMLTextReader As System.Xml.XmlTextReader, bOK As Boolean

        Dim geoaddress, addresstype, adress1, address2, address3, city, state, postalcode, country As String
        Dim request_status_code, request_status_code_description, county_status, county_name, municipal_status, municipal_name As String
        'data = {"addresstype":"SHIPTO","adress1":"999 E Street","address2":"","address3":"","city":"Brentwood","state":"CA","postalcode":"30097","country":"USA","jurisdiction":"", "serviced":""}

        Try

            USGURl = System.Configuration.ConfigurationManager.AppSettings("USGUrl")
            USGAuthKey = System.Configuration.ConfigurationManager.AppSettings("USGAuthKey")

            addresstype = data("addresstype")
            adress1 = data("address1")
            address2 = data("address2")
            address3 = data("address3")
            'city = data("city")
            'state = data("state")
            postalcode = data("postalcode")
            country = data("country")


            geoaddress = "address="
            If adress1.Trim <> "" Then
                geoaddress &= adress1
            End If

            'If address2.Trim <> "" Then
            '    geoaddress &= address2
            'End If

            'If address3.Trim <> "" Then
            '    geoaddress &= address3
            'End If

            geoaddress &= "&zipcode="
            geoaddress &= postalcode



            '"address=1591 Williamsport Dr&zipcode=95131"


            sUrl = USGURl & geoaddress & "&authkey=" & USGAuthKey

            'sUrl = "https://usgeocoder.com/api/get_info.php?address=1591 Williamsport Dr&zipcode=95131&authkey=332e5bc390bb0bd0b08fc5268b1d00bb"


            myRequest = WebRequest.Create(sUrl)
            myResponse = myRequest.GetResponse

            stream = myResponse.GetResponseStream
            sr = New StreamReader(stream, Encoding.UTF8)
            sResponse = sr.ReadToEnd

            XMLTextReader = New System.Xml.XmlTextReader(New System.IO.StringReader(sResponse))


            bOK = XMLTextReader.ReadToFollowing("request_status_code")
            request_status_code = XMLTextReader.ReadString
            If bOK = False Then
                Dim ex As New Exception("HandleUSGeoCoder - Problem reading configuration XML!")
                Throw ex
            End If

            bOK = XMLTextReader.ReadToFollowing("request_status_code_description")
            request_status_code_description = XMLTextReader.ReadString
            If bOK = False Then
                Dim ex As New Exception("HandleUSGeoCoder - Problem reading configuration XML!")
                Throw ex
            End If

            If request_status_code <> "Success" Then
                EmitErrorBlock(w, request_status_code_description)
                Return False
            End If


            bOK = XMLTextReader.ReadToFollowing("city")
            city = XMLTextReader.ReadString
            If bOK = False Then
                Dim ex As New Exception("HandleUSGeoCoder - Problem reading configuration XML!")
                Throw ex
            End If

            bOK = XMLTextReader.ReadToFollowing("state")
            state = XMLTextReader.ReadString
            If bOK = False Then
                Dim ex As New Exception("HandleUSGeoCoder - Problem reading configuration XML!")
                Throw ex
            End If

            bOK = XMLTextReader.ReadToFollowing("county_status")
            county_status = XMLTextReader.ReadString
            If bOK = False Then
                Dim ex As New Exception("HandleUSGeoCoder - Problem reading configuration XML!")
                Throw ex
            End If

            If county_status = "Match Found" Then
                bOK = XMLTextReader.ReadToFollowing("county_name")
                county_name = XMLTextReader.ReadString
                If bOK = False Then
                    Dim ex As New Exception("HandleUSGeoCoder - Problem reading configuration XML!")
                    Throw ex
                End If
            End If

            bOK = XMLTextReader.ReadToFollowing("municipal_status")
            municipal_status = XMLTextReader.ReadString
            If bOK = False Then
                Dim ex As New Exception("HandleUSGeoCoder - Problem reading configuration XML!")
                Throw ex
            End If

            If municipal_status = "Match Found" Then
                bOK = XMLTextReader.ReadToFollowing("municipal_name")
                municipal_name = XMLTextReader.ReadString
                If bOK = False Then
                    Dim ex As New Exception("HandleUSGeoCoder - Problem reading configuration XML!")
                    Throw ex
                End If
            End If

            w = New Jayrock.Json.JsonTextWriter
            w.WriteStartObject()
            w.WriteMember("success")
            w.WriteBoolean(True)
            w.WriteMember("message")
            w.WriteString("Address Valid")
            w.WriteMember("city")
            w.WriteString(city)
            w.WriteMember("state")
            w.WriteString(state)
            w.WriteMember("postalcode")
            w.WriteString(postalcode)
            w.WriteMember("county_status")
            w.WriteString(county_status)
            w.WriteMember("county")
            w.WriteString(county_name)
            w.WriteMember("municipal_status")
            w.WriteString(municipal_status)
            w.WriteMember("municipal_name")
            w.WriteString(municipal_name)
            w.WriteEndObject()


            Return True
        Catch ex As Exception
            EmitErrorBlock(w, ex.Message)
            Return False
        End Try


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

        'Dim ex As New Exception(w.ToString)
        'Throw ex


    End Sub
End Class
