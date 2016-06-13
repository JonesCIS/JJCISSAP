Module Module1

    Public Sub CreateItem(oCompany As SAPbobsCOM.Company, sItemCode As String, sItemGroup As String, sDescription As String, ManageSerial As SAPbobsCOM.BoYesNoEnum, ManageBatch As SAPbobsCOM.BoYesNoEnum, _
                          sJC1BOM As String, SmartPart As String, sBomWhse As String)
        Dim oItem As SAPbobsCOM.Items
        Dim iRet, ierr As Integer, serr As String


        'Create the BOM item
        oItem = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oItems)
        oItem.ItemCode = sItemCode
        If sItemGroup.Trim <> "" Then
            oItem.ItemsGroupCode = sItemGroup.Trim
        End If
        oItem.ItemName = sDescription
        oItem.ProcurementMethod = SAPbobsCOM.BoProcurementMethod.bom_Make
        oItem.ManageSerialNumbers = ManageSerial
        oItem.ManageBatchNumbers = ManageBatch
        oItem.UserFields.Fields.Item("U_JC1BOM").Value = sJC1BOM
        oItem.UserFields.Fields.Item("U_JC1Synch").Value = "N"
        oItem.UserFields.Fields.Item("U_JC1SMTPT").Value = SmartPart
        oItem.InventoryUOM = "EA"
        oItem.PurchaseUnit = "EA"
        oItem.SalesUnit = "EA"
        If sBomWhse.Trim <> "" Then
            oItem.DefaultWarehouse = sBomWhse
        End If
        oItem.PlanningSystem = SAPbobsCOM.BoPlanningSystem.bop_MRP
        'JC1Synch
        'oItem.PriceList.Price = dTotPrice.ToString
        iRet = oItem.Add
        If iRet <> 0 Then
            oCompany.GetLastError(iErr, sErr)
            Dim ex As New Exception(sErr)
            Throw ex
        End If


    End Sub



End Module
