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
    Public Function InitSmartPart(oForm As SAPbouiCOM.Form, ByRef BubbleEvent As Boolean) As SAPbouiCOM.Form

        oForm.DataBrowser.BrowseBy = "5"

        clsORD.oOrd.AddOneCFL(oForm, "2", "cflVendor", "CardType", "S", "9", "CardCode")

        Return oForm

    End Function
    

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


#End Region

#Region "User Defined Objects For Meter Type"





#End Region

    Public Sub New(oCompany_In As SAPbobsCOM.Company, oApplication_In As SAPbouiCOM.Application)

        oCompany = oCompany_In
        oApplication = oApplication_In

    End Sub
End Class
