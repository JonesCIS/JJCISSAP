Imports CISDLL
'Register CISDLL.dll as a reference
'This file can be found in the addon folder. e.g. C:\Program Files\SAP\SAP Business One\AddOns\JC1\CIS Connector V.........
Public Class clsSmartPartTest
    Public Sub SmartPartTest(oCompany As SAPbobsCOM.Company)
        Dim VendId, ModelCode, SmartPart, ItemList As String
        Dim VendorSmartPart, ErrMsg, Msg As String, dVendCost, dTotal5, dTotal10, dTotal15 As Double
        Dim bOK As Boolean, bCreate As Boolean

        'Test Data
        VendId = "V1000"
        ModelCode = "CGES"
        SmartPart = "CGES-AC-CX-R-U-GR-CL-CW-US"
        ItemList = ";SIG110 X630,1;SIG201 X630,2;TL0725 X630,3"
        VendorSmartPart = ""
        ErrMsg = ""

        'Update Smart Part
        bOK = CISDLL.ClsB1CIS.UpdateSmartPart(oCompany, SmartPart.Trim, ItemList, bCreate, ErrMsg)
        If bOK = False Then
            'check ErrMsg and handle
            Msg = ErrMsg
        End If

        If bCreate = True Then 'Item Code needs to be created for this smart part
            bOK = CreateItem(oCompany, SmartPart, SmartPart, SmartPart, ItemList, "", "", ErrMsg)

            If bOK = False Then
                'check ErrMsg and handle
                Msg = ErrMsg
            End If
        End If


        bOK = CISDLL.ClsB1CIS.GetVendorSmartPart(oCompany, VendId, ModelCode, SmartPart, ItemList, VendorSmartPart, dVendCost, ErrMsg)
        If bOK = False Then
            'check ErrMsg and handle
            Msg = ErrMsg
        End If

        bOK = CISDLL.ClsB1CIS.GetAlternatePriceTotals(oCompany, ItemList, dTotal5, dTotal10, dTotal15, ErrMsg)
        If bOK = False Then
            'check ErrMsg and handle
            Msg = ErrMsg
        End If


    End Sub
    Private Function CreateItem(oCompany As SAPbobsCOM.Company, sItemCode As String, sSmartPart As String, sDescription As String, ItemList As String, sItemGroup As String, _
                                 sWhse As String, ByRef ErrMsg As String) As Boolean

        Dim oItem As SAPbobsCOM.Items, iRet, iErr As Integer, sErr As String

        Try

            'Create the smartpart item
            oItem = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems)
            oItem.ItemCode = sItemCode
            If sItemGroup.Trim <> "" Then
                oItem.ItemsGroupCode = sItemGroup
            End If
            oItem.ItemName = sDescription
            oItem.ProcurementMethod = SAPbobsCOM.BoProcurementMethod.bom_Buy
            oItem.PlanningSystem = SAPbobsCOM.BoPlanningSystem.bop_None
            oItem.ManageSerialNumbers = SAPbobsCOM.BoYesNoEnum.tNO
            oItem.ManageBatchNumbers = SAPbobsCOM.BoYesNoEnum.tNO
            oItem.UserFields.Fields.Item("U_JC1BOM").Value = ItemList
            oItem.UserFields.Fields.Item("U_JC1Synch").Value = "N"
            oItem.UserFields.Fields.Item("U_JC1SMTPT").Value = sSmartPart
            'oItem.
            oItem.InventoryUOM = "EA"
            oItem.PurchaseUnit = "EA"
            oItem.SalesUnit = "EA"
            If sWhse.Trim <> "" Then
                oItem.DefaultWarehouse = sWhse
            End If
            oItem.SalesItem = SAPbobsCOM.BoYesNoEnum.tYES
            oItem.InventoryItem = SAPbobsCOM.BoYesNoEnum.tNO
            oItem.PurchaseItem = SAPbobsCOM.BoYesNoEnum.tYES

            iRet = oItem.Add
            If iRet <> 0 Then
                oCompany.GetLastError(iErr, sErr)
                Dim ex As New Exception(sErr)
                Throw ex
            End If

            Return True

        Catch ex As Exception
            ErrMsg = "CreateItem: " & ex.Message
            Return False

        End Try
    End Function


End Class
