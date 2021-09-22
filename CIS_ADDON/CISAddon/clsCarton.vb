
Public Class clsCarton
    Public oCompany As SAPbobsCOM.Company
    Public oApplication As SAPbouiCOM.Application
    Public Function SBO_ItemEvent(ByVal oForm As SAPbouiCOM.Form, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim uds As SAPbouiCOM.UserDataSource, sFactory, sCartonCode As String, iRet As Integer, oEditText As SAPbouiCOM.EditText
        Dim oDBDS As SAPbouiCOM.DBDataSource, s As String, sYear As String

        Try



            'oDBDS = oForm.DataSources.DBDataSources.Item("@CON_CIS_CARTON")

            If pVal.Before_Action = True Then


            Else
                'If pVal.EventType <> SAPbouiCOM.BoEventTypes.et_FORM_ACTIVATE Then
                '    sFactory = sFactory

                'End If

                If pVal.EventType = SAPbouiCOM.BoEventTypes.et_VALIDATE Then

                    Select Case pVal.ItemUID
                        Case "Item_1"

                            oEditText = oForm.Items.Item("Item_1").Specific
                            sFactory = oEditText.Value
                            If sFactory.Trim = "" Then
                                Exit Function
                            End If
                            oEditText = oForm.Items.Item("Item_13").Specific
                            sYear = oEditText.Value
                            'If sYear.Trim = "" Then
                            ' sYear = Now.ToString("yyyy")
                            ' End If
                            sCartonCode = GetLastCartonCode(sFactory, sYear)
                            LoadCartonData(oForm, sCartonCode, sFactory)


                        Case "Item_11"

                            Try
                                HandleDateChange(oForm, "@CON_CIS_CARTON")
                            Catch ex As Exception
                                Exit Function 'do nothing if bad date
                            End Try

                            UpdateCarton(oForm)



                        Case "Item_26"

                            HandleDateChange(oForm, "@CON_CIS_CARTON2")



                    End Select

                End If


                If pVal.EventType = SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED Then

                    Select Case pVal.ItemUID

                        Case "Item_33"
                            iRet = oApplication.MessageBox("Create New Carton ID?", 1, "Yes", "No")
                            If iRet = 1 Then
                                uds = oForm.DataSources.UserDataSources.Item("CONFACTORY")
                                sFactory = uds.Value
                                If sFactory.Trim = "" Then
                                    Exit Function
                                End If
                                sCartonCode = SaveNewCarton(oForm)
                                LoadCartonData(oForm, sCartonCode, sFactory)
                            End If
                    End Select


                End If


                If pVal.EventType = SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST Then

                    If pVal.ItemUID = "Item_1" Then
                        clsORD.oOrd.ReturnChooseFromList(pVal, BubbleEvent, oForm, "CardCode")
                    End If

                End If

            End If



        Catch ex As Exception

            s = ex.Message

            Throw ex

        End Try
    End Function
    Private Function UpdateCarton(oForm As SAPbouiCOM.Form) As String
        Dim oDBDS As SAPbouiCOM.DBDataSource, sSQL As String
        Dim oUserTable As SAPbobsCOM.UserTable
        Dim iRet, iErr As Integer, serr, sCode, sFactory, sNotes, sDate As String, iNumber As Integer, sYear As String, bFound As Boolean

        Try


            oDBDS = oForm.DataSources.DBDataSources.Item("@CON_CIS_CARTON")

            oUserTable = oCompany.UserTables.Item("CON_CIS_CARTON")
            sCode = oDBDS.GetValue("Code", 0)
            bFound = oUserTable.GetByKey(sCode)
            If bFound = False Then
                Dim ex As New Exception("UpdateCarton Error - Not Found")
                Throw ex

            End If


            sDate = oDBDS.GetValue("U_CON_DATE", 0).ToString.Trim
            sDate = clsORD.oOrd.BOdate(sDate)
            oUserTable.UserFields.Fields.Item("U_CON_DATE").Value = sDate
            oUserTable.UserFields.Fields.Item("U_CON_Year").Value = oDBDS.GetValue("U_CON_Year", 0)
            oUserTable.UserFields.Fields.Item("U_CON_Week").Value = oDBDS.GetValue("U_CON_Week", 0)

            iRet = oUserTable.Update()
            If iRet <> 0 Then
                oCompany.GetLastError(iErr, serr)
                Dim ex As New Exception("UpdateCarton Error " & serr)
                Throw ex
            End If

            Return sCode



        Catch ex As Exception
            Dim ex1 As New Exception("Error in SaveNewCarton " & ex.Message)
            Throw ex1

        Finally

            oUserTable = Nothing


        End Try

    End Function

    Private Function SaveNewCarton(oForm As SAPbouiCOM.Form) As String
        Dim oDBDS, oDBDS2 As SAPbouiCOM.DBDataSource, sSQL, s As String
        Dim oUserTable As SAPbobsCOM.UserTable
        Dim iRet, iErr As Integer, serr, sCode, sFactory, sNotes, sDate As String, iNumber As Integer, sYear As String

        Try


            oDBDS = oForm.DataSources.DBDataSources.Item("@CON_CIS_CARTON")
            oDBDS2 = oForm.DataSources.DBDataSources.Item("@CON_CIS_CARTON2")

            sFactory = oForm.DataSources.UserDataSources.Item("CONFACTORY").Value
            iNumber = oDBDS2.GetValue("U_CON_Number", 0)
            sYear = oDBDS2.GetValue("U_CON_Year", 0)

            sCode = sFactory.Trim & "-" & sYear.Trim & "-" & Microsoft.VisualBasic.Format(iNumber, "000")

            oUserTable = oCompany.UserTables.Item("CON_CIS_CARTON")
            oUserTable.Code = sCode
            oUserTable.Name = sCode
            oUserTable.UserFields.Fields.Item("U_CON_Factory").Value = sFactory
            s = oDBDS2.GetValue("U_CON_Number", 0)
            oUserTable.UserFields.Fields.Item("U_CON_Number").Value = s
            sDate = oDBDS2.GetValue("U_CON_DATE", 0).ToString.Trim
            sDate = clsORD.oOrd.BOdate(sDate)
            oUserTable.UserFields.Fields.Item("U_CON_DATE").Value = sDate
            oUserTable.UserFields.Fields.Item("U_CON_Year").Value = oDBDS2.GetValue("U_CON_Year", 0)
            oUserTable.UserFields.Fields.Item("U_CON_Week").Value = oDBDS2.GetValue("U_CON_Week", 0)
            oUserTable.UserFields.Fields.Item("U_CON_Orders").Value = oDBDS2.GetValue("U_CON_Orders", 0)
            oUserTable.UserFields.Fields.Item("U_CON_Units").Value = oDBDS2.GetValue("U_CON_Units", 0)
            sNotes = oDBDS2.GetValue("U_CON_Notes", 0).ToString.Trim
            If sNotes <> "" Then
                oUserTable.UserFields.Fields.Item("U_CON_Notes").Value = sNotes
            End If


            iRet = oUserTable.Add()
            If iRet <> 0 Then
                oCompany.GetLastError(iErr, serr)
                Dim ex As New Exception("SaveNewCarton Error " & serr)
                Throw ex
            End If

            Return sCode



        Catch ex As Exception
            Dim ex1 As New Exception("Error in SaveNewCarton " & ex.Message)
            Throw ex1

        Finally

            oUserTable = Nothing


        End Try

    End Function
    Public Function InitJC1Carton(oForm As SAPbouiCOM.Form)


        clsORD.oOrd.AddOneCFL(oForm, "2", "cflVendor", "CardType", "S", "Item_1", "CardCode")



    End Function
    Private Function LoadCartonData(oForm As SAPbouiCOM.Form, sCarton As String, sFactory As String)
        Dim oDBDS, oDBDS2 As SAPbouiCOM.DBDataSource, sSQL, sOldYear, sThisYear As String
        Dim oConditions As SAPbouiCOM.Conditions, dtDate As Date
        Dim oCondition As SAPbouiCOM.Condition, iNumber As Integer, sCode, y, w As String

        sCarton = sCarton.Trim

        oDBDS = oForm.DataSources.DBDataSources.Item("@CON_CIS_CARTON")
        oDBDS.Clear()
        oConditions = New SAPbouiCOM.Conditions
        oCondition = oConditions.Add
        oCondition.Alias = "Code"
        oCondition.Operation = SAPbouiCOM.BoConditionOperation.co_EQUAL
        oCondition.CondVal = sCarton

        oDBDS.Query(oConditions)

        If oDBDS.Size > 0 Then
            If sCarton.Length >= 15 Then
                iNumber = 1
            Else
                iNumber = oDBDS.GetValue("U_CON_Number", 0)
                sOldYear = oDBDS.GetValue("U_CON_Year", 0).ToString.Trim
                sThisYear = Now.ToString("yyyy")
                If sOldYear = sThisYear Then
                    iNumber += 1
                Else
                    iNumber = 1
                End If
            End If
        Else

            iNumber = 1
            'oDBDS.SetValue("U_CON_DATE", 0, Now.ToString("yyyyMMdd"))
            'oDBDS.SetValue("U_CON_YEAR", 0, Now.ToString("yyyy"))
            'w = DatePart(DateInterval.WeekOfYear, Now)
            'oDBDS.SetValue("U_CON_Week", 0, w.ToString)

        End If

        PreprareNewCarton(oForm, sFactory, iNumber)

    End Function
    Private Sub HandleDateChange(oForm As SAPbouiCOM.Form, sDB As String)
        Dim oDBDS2 As SAPbouiCOM.DBDataSource, sCode As String, dtDate As Date, w, sDate As String
        oDBDS2 = oForm.DataSources.DBDataSources.Item(sDB)

        sDate = oDBDS2.GetValue("U_CON_DATE", 0)
        dtDate = clsORD.oOrd.BOdate(sDate)
        oDBDS2.SetValue("U_CON_Year", 0, dtDate.Year.ToString)
        w = DatePart(DateInterval.WeekOfYear, dtDate)
        oDBDS2.SetValue("U_CON_Week", 0, w.ToString)


    End Sub
    Private Sub PreprareNewCarton(oForm As SAPbouiCOM.Form, sFactory As String, iNumber As Integer)
        Dim oDBDS2 As SAPbouiCOM.DBDataSource, sCode As String, dtDate As Date, s, w As String

        sCode = sFactory.Trim & Microsoft.VisualBasic.Format(iNumber, "000000")
        dtDate = Now

        oDBDS2 = oForm.DataSources.DBDataSources.Item("@CON_CIS_CARTON2")
        oDBDS2.Clear()
        oDBDS2.InsertRecord(0)
        oDBDS2.SetValue("Code", 0, sCode)
        oDBDS2.SetValue("Name", 0, sCode)
        oDBDS2.SetValue("U_CON_Factory", 0, sFactory)
        oDBDS2.SetValue("U_CON_Number", 0, iNumber.ToString)
        oDBDS2.SetValue("U_CON_Number", 0, iNumber.ToString)
        oDBDS2.SetValue("U_CON_DATE", 0, dtDate.ToString("yyyyMMdd"))
        oDBDS2.SetValue("U_CON_Year", 0, dtDate.Year.ToString)
        w = DatePart(DateInterval.WeekOfYear, dtDate)
        oDBDS2.SetValue("U_CON_Week", 0, w.ToString)
        oDBDS2.SetValue("U_CON_Orders", 0, "0")
        oDBDS2.SetValue("U_CON_Units", 0, "0")
        s = ""
        oDBDS2.SetValue("U_CON_Notes", 0, s)


    End Sub
    Public Function GetLastCartonCode(sFactory As String, sYear As String) As String
        Dim uds As SAPbouiCOM.UserDataSource, sFCode, sCode As String
        Dim sSQL As String, rs As SAPbobsCOM.Recordset

        sFCode = ""
        sCode = ""

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        'Is there a carton with no 'F'
        sSQL = " select top 1 ""Code"" from ""@CON_CIS_CARTON"" "
        sSQL &= " where ""U_CON_Factory"" = '" & sFactory & "'"
        If sYear.Trim <> "" Then
            sSQL &= " and ""U_CON_Year"" = '" & sYear & "'"
        End If
        If clsORD.oOrd.bHANA Then
            sSQL &= " order by TO_INT(""U_CON_Year"") desc, TO_INT(""U_CON_Week"") desc, ""U_CON_DATE"" desc, ""Code"" Desc"
        Else
            sSQL &= " order by Convert(Int,U_CON_Year) desc, Convert(Int,U_CON_Week) desc, U_CON_DATE desc, Code Desc"
        End If
        rs.DoQuery(sSQL)
        If rs.RecordCount > 0 Then

            sCode = rs.Fields.Item(0).Value.ToString.Trim
            Return sCode
        Else
            Return ""
            ''Is there a carton with 'F'
            'sSQL = " select top 1 ""Code"" from ""@CON_CIS_CARTON"" "
            'sSQL &= " where ""U_CON_Factory"" = '" & sFactory & "'"
            'If sYear.Trim <> "" Then
            '    sSQL &= " and ""U_CON_Year"" = '" & sYear & "'"
            'End If
            'sSQL &= " And len(""Code"") >= 15"
            'sSQL &= " order by ""@CON_CIS_CARTON"".""Code"" desc"
            'rs.DoQuery(sSQL)
            'If rs.RecordCount > 0 Then
            '    sCode = rs.Fields.Item(0).Value.ToString.Trim
            '    Return sCode
            'Else
            '    Return ""

            'End If


        End If


    End Function


    Public Sub New(oCompany_ As SAPbobsCOM.Company, oApplication_ As SAPbouiCOM.Application)

        oCompany = oCompany_
        oApplication = oApplication_

    End Sub
End Class
