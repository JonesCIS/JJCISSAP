Public Class clsSmartPart
    Private WithEvents oApplication As SAPbouiCOM.Application
    Private oCompany As New SAPbobsCOM.Company

#Region "Declarations"
    Dim objGrid As SAPbouiCOM.Grid
    Dim objItem As SAPbouiCOM.Item
    Dim objNewItem As SAPbouiCOM.Item
    Dim objEdit As SAPbouiCOM.EditText
    Dim objCombo As SAPbouiCOM.ComboBox
    Dim objCheckBox As SAPbouiCOM.CheckBox
    Dim objMatrix As SAPbouiCOM.Matrix
    Private sPOFormUID, sContractFormUID As String
#End Region

#Region "Main Code"

    Public Function InitSmartPart(oForm As SAPbouiCOM.Form, ByRef BubbleEvent As Boolean) As SAPbouiCOM.Form

        oForm.DataBrowser.BrowseBy = "5"

        clsORD.oOrd.AddOneCFL(oForm, "2", "cflVendor", "CardType", "S", "9", "CardCode")

        Return oForm

    End Function


    Public Sub New(oCompany_In As SAPbobsCOM.Company, oApplication_In As SAPbouiCOM.Application)

        oCompany = oCompany_In
        oApplication = oApplication_In

    End Sub

#End Region

#Region "Form Event Handling"

    Public Sub SBO_FormDataEvent(ByRef BusinessObjectInfo As SAPbouiCOM.BusinessObjectInfo, ByVal oForm As SAPbouiCOM.Form, ByRef BubbleEvent As Boolean)
        Dim oMatrix As SAPbouiCOM.Matrix, oItem As SAPbouiCOM.Item, oDS As SAPbouiCOM.DBDataSource, sStatus As String, oCol As SAPbouiCOM.Column
        Dim sPO, sNumPmts As String, sSQL, sDocNum As String, rs As SAPbobsCOM.Recordset, oDBDS As SAPbouiCOM.DBDataSource, sCode As String

        If BusinessObjectInfo.BeforeAction = True Then


            If BusinessObjectInfo.EventType = SAPbouiCOM.BoEventTypes.et_FORM_DATA_ADD Then

                'oDBDS = oForm.DataSources.DBDataSources.Item("@B1FAM_FA_MTRTP")
                'sCode = oForm.Items.Item("5").Specific.Value
                'oDBDS.SetValue("Name", 0, sCode)

            End If



        Else 'BusinessObjectInfo.BeforeAction = False





        End If 'BusinessObjectInfo.BeforeAction = False

    End Sub

    Public Sub SBO_Appln_MenuEvent(ByRef pVal As SAPbouiCOM.MenuEvent, ByRef BubbleEvent As Boolean, oForm As SAPbouiCOM.Form)
        Dim oMatrix As SAPbouiCOM.Matrix, oItem As SAPbouiCOM.Item, oCol As SAPbouiCOM.Column
        Dim oDS As SAPbouiCOM.DBDataSource, oCheck As SAPbouiCOM.CheckBox



    End Sub
    Public Sub SBO_Appln_ItemEvent(ByVal oForm As SAPbouiCOM.Form, ByVal pval As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim oDBDS As SAPbouiCOM.DBDataSource, oEditText As SAPbouiCOM.EditText
        Dim oCheckBox As SAPbouiCOM.CheckBox, oLinkBtn As SAPbouiCOM.LinkedButton
        Dim oMatrix As SAPbouiCOM.Matrix, uds As SAPbouiCOM.UserDataSource
        Dim strKey As String, aStr() As String, sStr As String, oItem1 As SAPbouiCOM.Item, oItem2 As SAPbouiCOM.Item
        Dim oDialog As clsFileDialog, sCurrentPath As String
        Dim oCol As SAPbouiCOM.Column, sAssetid, sType, sKey As String, oGridcol As SAPbouiCOM.EditTextColumn
        Dim oPOForm As SAPbouiCOM.Form, sCardCode As String, objGrid As SAPbouiCOM.Grid, tblGrid As SAPbouiCOM.DataTable

        Dim strNew As String, strCode As String, rs As SAPbobsCOM.Recordset, strSQL As String

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        Try
            oDBDS = oForm.DataSources.DBDataSources.Item("@JC1_VENDOR_ID_ROW")
        Catch ex As Exception

        End Try

        Try


            If pVal.Before_Action = True Then


            ElseIf pval.Before_Action = False Then


                If pval.EventType = SAPbouiCOM.BoEventTypes.et_CHOOSE_FROM_LIST Then

                    If pval.ItemUID = "9" Then

                        clsORD.oOrd.ReturnChooseFromList(pval, BubbleEvent, oForm, "CardCode", "CardName", "Item_2")

                    End If

                End If


                If pval.EventType = SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED Then

                    Select Case pval.ItemUID

                        Case "btnAdd"

                            clsORD.oOrd.AddOneRow(oForm, "mItems", oDBDS)

                        Case "btnDel"

                            clsORD.oOrd.DeleteRow(oForm, "mItems", oDBDS)


                        Case "btnDupe"

                            DuplicateDocument(oForm)

                    End Select

                End If

                If pval.EventType = SAPbouiCOM.BoEventTypes.et_CLICK Then

                    Select Case pval.ItemUID

                        Case "mItems"

                            If pval.ColUID = "#" Then

                                clsORD.oOrd.SelectOneRow(oForm.UniqueID, "mItems", pval.Row)

                            End If

                    End Select

                End If

            End If

        Catch ex As Exception
            ex.Source = "clsSmartPart.SBO_Appln_ItemEvent"
            oform.Freeze(False)
            Throw ex
        End Try

    End Sub
    Private Sub DuplicateDocument(oForm As SAPbouiCOM.Form)
        Dim oDBDS, oDBDS_Row As SAPbouiCOM.DBDataSource, bFirst
        Dim sValue, ar(), ar2() As String, i, iRowCount As Integer
        Dim cRows As Collection, oMatrix As SAPbouiCOM.Matrix


        If oForm.Mode <> SAPbouiCOM.BoFormMode.fm_OK_MODE Then
            oApplication.MessageBox("Please add or update before duplicating!")
            Exit Sub
        End If

        oDBDS = oForm.DataSources.DBDataSources.Item("@JC1_VENDOR_ID_MAST")
        oDBDS_Row = oForm.DataSources.DBDataSources.Item("@JC1_VENDOR_ID_ROW")



        ReDim ar(oDBDS.Fields.Count - 1)
        StoreODBDS(oDBDS, 0, ar)

        cRows = New Collection
        iRowCount = oDBDS_Row.Size
        For i = 0 To iRowCount - 1
            ReDim ar2(oDBDS_Row.Fields.Count - 1)
            StoreODBDS(oDBDS_Row, i, ar2)
            cRows.Add(ar2)

        Next


        oForm.Mode = SAPbouiCOM.BoFormMode.fm_ADD_MODE

        CopyODBDS(oDBDS, 0, ar)

        For i = 0 To iRowCount - 1
            If i <> 0 Then
                oDBDS_Row.InsertRecord(i)
            End If
            ar2 = cRows(i + 1)
            CopyODBDS(oDBDS_Row, i, ar2)
        Next

        oMatrix = oForm.Items.Item("mItems").Specific
        oMatrix.LoadFromDataSource()

    End Sub
    Private Sub StoreODBDS(oDBDS_Source As SAPbouiCOM.DBDataSource, iIndex As Integer, ar() As String)

        Dim i As Integer, sFieldName, sValue As String



        For i = 0 To oDBDS_Source.Fields.Count - 1
            ar(i) = ""
            sFieldName = oDBDS_Source.Fields.Item(i).Name
            If Left(sFieldName, 2) = "U_" Then
                sValue = oDBDS_Source.GetValue(sFieldName, iIndex)
                ar(i) = sValue.Trim
            End If

        Next





    End Sub
    Private Sub CopyODBDS(oDBDS_Target As SAPbouiCOM.DBDataSource, iIndex As Integer, ar() As String)
        Dim i As Integer, sFieldName, sValue As String

        For i = 0 To oDBDS_Target.Fields.Count - 1
            sFieldName = oDBDS_Target.Fields.Item(i).Name
            If Left(sFieldName, 2) = "U_" Then
                sValue = ar(i)
                oDBDS_Target.SetValue(i, iIndex, sValue)
            End If

        Next

    End Sub

#End Region


End Class
