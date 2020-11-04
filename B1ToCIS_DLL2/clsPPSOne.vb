Option Strict Off
Option Explicit On
Imports SAPbouiCOM.BoEventTypes
Imports SAPbouiCOM.BoFormItemTypes
Imports SAPbouiCOM.BoDataType
Imports SAPbouiCOM.BoFormMode
Imports SAPbobsCOM.BoObjectTypes
Imports SAPbobsCOM.BoUTBTableType
Imports SAPbobsCOM.BoFieldTypes
Imports SAPbobsCOM.BoFldSubTypes
Imports SAPbouiCOM.BoAutoFormMode
Imports SAPbobsCOM.BoDocumentTypes
Imports CISDLL2

Public Class clsPPSOne

    Public JC1CfgId As String
    Public sJC1BOM As String
    Public ItemId As String
    Public DwgNo As String
    Public DwgIndex As String
    Public Materials As New Collection
    Public Operations As New Collection
    Public oGeneralService As SAPbobsCOM.GeneralService
    Public oGeneralData As SAPbobsCOM.GeneralData
    Public oCompany As SAPbobsCOM.Company
    Private dTotPrice As Double
    Private dTotSegPrice As Double
    Private dTotCost As Double
    Private SmarPart As String
    Public AnswerText As String
    Private ModelName As String
    Private ModelDescription As String
    Public AutoExpandItems As Boolean
    Public HeaderFields As clsHeaderFields
    Private sItemGroup, ManageSerial, ManageBatch, sBomWhse As String


    Public Sub New(oCompany_ As SAPbobsCOM.Company, sItemGroup_ As String, ManageSerial_ As String, ManageBatch_ As String, sBomWhse_ As String)


        oCompany = oCompany_

        sItemGroup = sItemGroup_
        ManageSerial = ManageSerial_
        ManageBatch = ManageBatch_
        sBomWhse = sBomWhse_


        HeaderFields = New clsHeaderFields

    End Sub

    Public Sub New(oCompany_ As SAPbobsCOM.Company)

        oCompany = oCompany_

    End Sub

    Public Sub Add()
        Dim oGeneralParams As SAPbobsCOM.GeneralDataParams
        Dim oMaterial As clsMaterial
        Dim oOperation As clsOperation
        Dim oChild As SAPbobsCOM.GeneralData
        Dim oChildren As SAPbobsCOM.GeneralDataCollection
        Dim oCompanyService As SAPbobsCOM.CompanyService
        Dim oItem As SAPbobsCOM.Items
        Dim description As String
        Dim iErr, iRet As Integer, sErr As String

        Try


            description = SmarPart.Trim & " " & ModelName
            description = Left(description, 100)
            CreateItem(oCompany, Me.ItemId, description, ManageSerial, ManageBatch, sJC1BOM, SmarPart.Trim, sBomWhse, HeaderFields, ModelDescription, AnswerText, SAPbobsCOM.BoYesNoEnum.tYES)

            ''Create the BOM item
            'oItem = oCompany.GetBusinessObject(oItems)
            'oItem.ItemCode = Me.ItemId
            'If sItemGroup.Trim <> "" Then
            '    oItem.ItemsGroupCode = sItemGroup.Trim
            'End If
            'description = ModelName & " - " & Me.ItemId
            'oItem.ItemName = description
            'oItem.ProcurementMethod = SAPbobsCOM.BoProcurementMethod.bom_Make
            'oItem.ManageSerialNumbers = ManageSerial
            'oItem.ManageBatchNumbers = ManageBatch
            'oItem.UserFields.Fields.Item("U_JC1BOM").Value = sJC1BOM
            'oItem.UserFields.Fields.Item("U_JC1Synch").Value = "N"
            'oItem.UserFields.Fields.Item("U_JC1SMTPT").Value = SmarPart.Trim
            'oItem.InventoryUOM = "EA"
            'oItem.PurchaseUnit = "EA"
            'oItem.SalesUnit = "EA"
            'If sBomWhse.Trim <> "" Then
            '    oItem.DefaultWarehouse = sBomWhse
            'End If
            'oItem.PlanningSystem = SAPbobsCOM.BoPlanningSystem.bop_MRP
            ''JC1Synch
            ''oItem.PriceList.Price = dTotPrice.ToString
            'iRet = oItem.Add
            'If iRet <> 0 Then
            '    oCompany.GetLastError(iErr, sErr)
            '    Dim ex As New Exception(sErr)
            '    Throw ex
            'End If

            'Get GeneralService 
            oCompanyService = oCompany.GetCompanyService

            oGeneralService = oCompanyService.GetGeneralService("JC1_UDO_PPS1")
            oGeneralData = oGeneralService.GetDataInterface(SAPbobsCOM.GeneralServiceDataInterfaces.gsGeneralData)



            oGeneralData.SetProperty("U_JC1CfgID", JC1CfgId) 'JC1CfgID
            oGeneralData.SetProperty("U_ItemId", ItemId)
            oGeneralData.SetProperty("U_DwgNo", DwgNo)
            oGeneralData.SetProperty("U_DwgIndex", DwgIndex)

            oChildren = oGeneralData.Child("JC1_PPS1_MAT")
            For Each oMaterial In Materials
                oChild = oChildren.Add
                oChild.SetProperty("U_ItemId", oMaterial.ItemId)
                oChild.SetProperty("U_Quantity", oMaterial.Quantity)
                oChild.SetProperty("U_PosNo", oMaterial.PosNo)
                oChild.SetProperty("U_RefFact", oMaterial.RefFact)
                oChild.SetProperty("U_RefOp", oMaterial.RefOp)
                oChild.SetProperty("U_RLAssign", oMaterial.RLAssign)
                oChild.SetProperty("U_RLName", oMaterial.RLName)
            Next

            oChildren = oGeneralData.Child("JC1_PPS1_OPER")
            For Each oOperation In Operations

                oChild = oChildren.Add

                oChild.SetProperty("U_ItemId", oOperation.ItemId)
                oChild.SetProperty("U_Quantity", oOperation.Quantity)
                oChild.SetProperty("U_PosNo", oOperation.PosNo)
                oChild.SetProperty("U_RefFact", oOperation.RefFact)
                oChild.SetProperty("U_WrkCenter", oOperation.WrkCenter)
                oChild.SetProperty("U_ShrtTxt", oOperation.ShrtTxt)
                oChild.SetProperty("U_StpTime", oOperation.StpTime)
                oChild.SetProperty("U_RunTime", oOperation.RunTime)
                oChild.SetProperty("U_UPrice", oOperation.UPrice)
                oChild.SetProperty("U_OTPrice", oOperation.OTPrice)
                oChild.SetProperty("U_ToolProg", oOperation.ToolProg)
                oChild.SetProperty("U_OvlpPct", oOperation.OvlpPct)
                oChild.SetProperty("U_OvlOp", oOperation.OvlOp)
                oChild.SetProperty("U_RLAssign", oOperation.RLAssign)
                oChild.SetProperty("U_RLName", oOperation.RLName)

            Next

            'Add the new row, including children, to database
            oGeneralParams = oGeneralService.Add(oGeneralData)

        Catch ex As Exception
            Dim s As String = ex.Message
            Dim ex1 As New Exception("Error in PPSOne.Add: " & s)
            Throw ex1

        End Try

    End Sub
    Public Function GetOrCreateArticle(oProducListConfig As CIS_API.clsProductListConfig, ByRef dPrice As Double, ByRef dCost As Double) As String
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, sItemCode As String, iSuffix As Integer, sResult As String, bCreateNewBom As Boolean

        Try

            rs = oCompany.GetBusinessObject(BoRecordset)
            'oCompany.StartTransaction()

            CreatePPSOneArticle(oProducListConfig)

            Me.SmarPart = oProducListConfig.SmartPart.Trim
            Me.ModelName = oProducListConfig.ModelName
            Me.ModelDescription = oProducListConfig.ModelDescription

            'VLT prices by totalling segments of Category "Price" 
            'dPrice = Me.dTotPrice
            dPrice = Me.dTotSegPrice


            dCost = Me.dTotCost

            bCreateNewBom = False
            If HeaderFields.HDUniqueCBM = "1" Then

                bCreateNewBom = True

            Else

                sSQL = "Select ItemCode, U_JC1BOM from OITM where cast(U_JC1BOM as nvarchar(max)) = cast('" & sJC1BOM & "' as nvarchar(max))"
                rs.DoQuery(sSQL)
                If rs.RecordCount > 0 Then
                    sItemCode = rs.Fields.Item(0).Value
                    bCreateNewBom = False
                Else
                    bCreateNewBom = True
                End If

            End If

            If bCreateNewBom = True Then
                'Create 20 Character or less BOM ID.
                sSQL = "Select isnull(MAX(ItemCode),'CBM1000000') from OITM where len(Itemcode) = 10 and (ItemCode > 'CBM1000000') and (ItemCode < 'CBM9999999')"
                rs.DoQuery(sSQL)
                sResult = rs.Fields.Item(0).Value
                iSuffix = sResult.Substring(3)
                iSuffix += 1
                sItemCode = "CBM" & iSuffix.ToString
                System.Runtime.InteropServices.Marshal.ReleaseComObject(rs)
                GC.Collect()

                Me.ItemId = sItemCode
                If Me.AutoExpandItems = False Then 'no need to create PPSOne data if items are exploded on the order.
                    Me.Add()
                End If

            End If

            'oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)

            Return sItemCode

        Catch ex As Exception

            Try
                oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_RollBack)
            Catch
            End Try

            Dim ex1 As New Exception("Error in GetOrCreateArticle: " & ex.Message)
            Throw ex1

        End Try

    End Function
    Private Sub CreatePPSOneArticle(oProducListConfig As CIS_API.clsProductListConfig)
        Dim oProductListQuestion As CIS_API.clsProductListQuestion
        Dim oProductListItem, oProductListItem2 As CIS_API.clsProductListItem
        Dim oProductListPartAggregate As CIS_API.clsProductListPartAggregate
        Dim oProductListPartQuestion As CIS_API.clsProductListPartQuestion
        Dim oCAnswerText As CIS_API.CAnswerText
        Dim OneExtraField As CIS_API.T_FIELDDATA, sFieldName As String, sFieldValue As String
        Dim dPrice, dCost, dLineTot, dQty, dFieldValueQuantity As Double
        Dim oMaterial As clsMaterial, oOperation As clsOperation, sMsg, sSeg, sLineSeq As String
        Dim iFieldValue As Integer, dFieldValue As Double
        Dim ePPSTrantype As PPSTranType
        Dim i, j As Integer, s, sWriteLine As String


        Try

            sJC1BOM = ""
            sSeg = ""

            i = 0
            dTotPrice = 0.0
            dTotCost = 0.0

            'PPS One Header
            Me.JC1CfgId = oProducListConfig.ConfigId
            Me.DwgIndex = 0
            Me.DwgNo = ""
            Me.AutoExpandItems = oProducListConfig.AutoExpandItems

            'The first part of the descriptor for the BOM/Article
            sSeg = "DwgNo:" & Me.DwgNo.ToString
            sJC1BOM = sSeg
            sSeg = ";DwgIndex:" & Me.DwgIndex.ToString
            sJC1BOM &= sSeg
            sSeg = ";SmartPart:" & oProducListConfig.SmartPart
            sJC1BOM &= sSeg

            For Each oProductListItem In oProducListConfig.Contents

                i = i + 1
                j = 0

                Select Case oProductListItem.Type

                    Case CIS_API.ProductListItemType.QUESTION_TYPE

                        oProductListQuestion = oProductListItem
                        For Each oProductListItem2 In oProductListQuestion.Contents 'the item list for this question
                            j = j + 1
                            sLineSeq = ""

                            Select Case oProductListItem2.Type

                                Case CIS_API.ProductListItemType.AGGREGATE_TYPE
                                    sFieldName = ""

                                    oProductListPartAggregate = oProductListItem2


                                    sWriteLine = oProductListPartAggregate.ItemName

                                    'Determine if this is a material or operation

                                    ePPSTrantype = PPSTranType.Skip

                                    If oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Item Then
                                        ePPSTrantype = PPSTranType.Material
                                    ElseIf oProductListPartAggregate.AggregateType = CIS_API.AggregateType.Segment Then
                                        If Left(oProductListPartAggregate.ItemName, 2) = "WC" Then
                                            ePPSTrantype = PPSTranType.Operation
                                        ElseIf Left(oProductListPartAggregate.ItemName, 2) = "HD" Then
                                            ePPSTrantype = PPSTranType.Header
                                        End If

                                        If UCase(oProductListPartAggregate.Category.Trim) = "PRICE" Then

                                            'This is used if segments are used to determine price. 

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

                                                        Try
                                                            dLineTot = dPrice * oProductListPartAggregate.Quantity
                                                            dTotSegPrice = dTotSegPrice + dLineTot
                                                        Catch ex As Exception
                                                            dTotSegPrice = dTotSegPrice
                                                        End Try

                                                End Select

                                            Next

                                        End If


                                    End If


                                    If ePPSTrantype = PPSTranType.Material Then 'material

                                        oMaterial = New clsMaterial

                                        oMaterial.ItemId = oProductListPartAggregate.ItemName
                                        sSeg = ";ItemId:" & oMaterial.ItemId.Trim
                                        sJC1BOM &= sSeg
                                        oMaterial.Quantity = oProductListPartAggregate.Quantity
                                        sSeg = ";Quantity:" & oMaterial.Quantity.ToString
                                        sJC1BOM &= sSeg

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

                                                    Try
                                                        dLineTot = dPrice * oMaterial.Quantity
                                                        dTotPrice = dTotPrice + dLineTot
                                                    Catch ex As Exception
                                                        dTotPrice = dTotPrice
                                                    End Try

                                                    sWriteLine = sWriteLine & " " & dLineTot

                                                Case "Item Cost"
                                                    Try
                                                        dCost = sFieldValue
                                                    Catch
                                                        dCost = 0
                                                    End Try

                                                    Try
                                                        dLineTot = dCost * oMaterial.Quantity
                                                        dTotCost = dTotCost + dLineTot
                                                    Catch ex As Exception
                                                        dTotCost = dTotCost
                                                    End Try

                                                    sWriteLine = sWriteLine & " " & dLineTot

                                                Case "Position Number"
                                                    Try
                                                        iFieldValue = sFieldValue
                                                    Catch
                                                        iFieldValue = 0
                                                    End Try
                                                    oMaterial.PosNo = iFieldValue
                                                    sSeg = ";PosNo:" & oMaterial.PosNo.ToString
                                                    sJC1BOM &= sSeg
                                                Case "Reference Factor"
                                                    Try
                                                        dFieldValue = sFieldValue
                                                    Catch
                                                        dFieldValue = 0.0
                                                    End Try
                                                    oMaterial.RefFact = dFieldValue
                                                    sSeg = ";RefFact:" & oMaterial.RefFact.ToString
                                                    sJC1BOM &= sSeg
                                                Case "Assign To Operation"
                                                    Try
                                                        iFieldValue = sFieldValue
                                                    Catch
                                                        iFieldValue = 0
                                                    End Try
                                                    oMaterial.RefOp = iFieldValue
                                                    sSeg = ";RefOp:" & oMaterial.RefOp.ToString
                                                    sJC1BOM &= sSeg
                                                Case "Resource List Assignment"
                                                    oMaterial.RLAssign = sFieldValue
                                                    sSeg = ";RLAssign:" & oMaterial.RLAssign.Trim
                                                    sJC1BOM &= sSeg
                                                Case "Resource List Name"
                                                    oMaterial.RLName = sFieldValue
                                                    sSeg = ";RLName:" & oMaterial.RLName.Trim
                                                    sJC1BOM &= sSeg
                                            End Select




                                        Next

                                        Me.Materials.Add(oMaterial)

                                        Debug.WriteLine(sWriteLine)

                                    ElseIf ePPSTrantype = PPSTranType.Operation Then 'Operation

                                        oOperation = New clsOperation

                                        oOperation.ItemId = oProductListPartAggregate.ItemName
                                        sSeg = ";ItemId:" & oOperation.ItemId.Trim
                                        sJC1BOM &= sSeg
                                        oOperation.Quantity = oProductListPartAggregate.Quantity
                                        sSeg = ";Quantity:" & oOperation.Quantity.ToString
                                        sJC1BOM &= sSeg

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

                                                    Try
                                                        dLineTot = dPrice * oOperation.Quantity
                                                        dTotPrice = dTotPrice + dLineTot
                                                    Catch ex As Exception
                                                        dTotPrice = dTotPrice
                                                    End Try

                                                    sWriteLine = sWriteLine & " " & dLineTot

                                                Case "Position Number"
                                                    Try
                                                        iFieldValue = sFieldValue
                                                    Catch
                                                        iFieldValue = 0
                                                    End Try
                                                    oOperation.PosNo = iFieldValue
                                                    sSeg = ";PosNo:" & oOperation.PosNo.ToString
                                                    sJC1BOM &= sSeg
                                                Case "Reference Factor"
                                                    Try
                                                        dFieldValue = sFieldValue
                                                    Catch
                                                        dFieldValue = 0.0
                                                    End Try
                                                    oOperation.RefFact = dFieldValue
                                                    sSeg = ";RefFact:" & oOperation.RefFact.ToString
                                                    sJC1BOM &= sSeg
                                                Case "Target Work Center"
                                                    Try
                                                        iFieldValue = sFieldValue
                                                    Catch
                                                        iFieldValue = 0
                                                    End Try
                                                    oOperation.WrkCenter = iFieldValue
                                                    sSeg = ";WrkCenter:" & oOperation.WrkCenter.ToString
                                                    sJC1BOM &= sSeg
                                                Case "Short Text"
                                                    oOperation.ShrtTxt = sFieldValue
                                                    sSeg = ";ShrtTxt:" & oOperation.ShrtTxt.Trim
                                                    sJC1BOM &= sSeg
                                                Case "Setup Time (Hr)"
                                                    Try
                                                        dFieldValue = sFieldValue
                                                    Catch
                                                        dFieldValue = 0.0
                                                    End Try
                                                    oOperation.StpTime = dFieldValue
                                                    sSeg = ";StpTime:" & oOperation.StpTime.ToString
                                                    sJC1BOM &= sSeg
                                                Case "Run Time (Hr)"
                                                    Try
                                                        dFieldValue = sFieldValue
                                                    Catch
                                                        dFieldValue = 0.0
                                                    End Try
                                                    oOperation.RunTime = dFieldValue
                                                    sSeg = ";RunTime:" & oOperation.RunTime.ToString
                                                    sJC1BOM &= sSeg
                                                Case "Price per Unit"
                                                    Try
                                                        dFieldValue = sFieldValue
                                                    Catch
                                                        dFieldValue = 0.0
                                                    End Try
                                                    oOperation.UPrice = dFieldValue
                                                    sSeg = ";UPrice:" & oOperation.UPrice.ToString
                                                    sJC1BOM &= sSeg
                                                Case "Price One-Time"
                                                    Try
                                                        dFieldValue = sFieldValue
                                                    Catch
                                                        dFieldValue = 0.0
                                                    End Try
                                                    oOperation.OTPrice = dFieldValue
                                                    sSeg = ";OTPrice:" & oOperation.OTPrice.ToString
                                                    sJC1BOM &= sSeg
                                                Case "Tool Program"
                                                    oOperation.ToolProg = sFieldValue
                                                    sSeg = ";ToolProg:" & oOperation.ToolProg.Trim
                                                    sJC1BOM &= sSeg
                                                Case "Overlapping %"
                                                    Try
                                                        dFieldValue = sFieldValue
                                                    Catch
                                                        dFieldValue = 0.0
                                                    End Try
                                                    oOperation.OvlpPct = dFieldValue
                                                    sSeg = ";OvlpPct:" & oOperation.OvlpPct.ToString
                                                    sJC1BOM &= sSeg
                                                Case "Overlap Operation"
                                                    Try
                                                        iFieldValue = sFieldValue
                                                    Catch
                                                        iFieldValue = 0
                                                    End Try
                                                    oOperation.OvlOp = iFieldValue
                                                    sSeg = ";OvlOp:" & oOperation.OvlOp.ToString
                                                    sJC1BOM &= sSeg
                                                Case "Resource List Assignment"
                                                    oOperation.RLAssign = sFieldValue
                                                    sSeg = ";RLAssign:" & oOperation.RLAssign.Trim
                                                    sJC1BOM &= sSeg
                                                Case "Resource List Name"
                                                    oOperation.RLName = sFieldValue
                                                    sSeg = ";RLName:" & oOperation.RLName.Trim
                                                    sJC1BOM &= sSeg
                                            End Select


                                        Next

                                        Me.Operations.Add(oOperation)


                                    ElseIf ePPSTrantype = PPSTranType.Header Then


                                        Select Case UCase(oProductListPartAggregate.ItemName.Trim)

                                            Case "HDDWGNO"

                                                GetHeaderValues(oProductListPartAggregate, Me.DwgNo)

                                            Case "HDDWGINDEX"

                                                GetHeaderValues(oProductListPartAggregate, Me.DwgIndex)

                                            Case "HDUNIQUECBM"

                                                GetHeaderValues(oProductListPartAggregate, HeaderFields.HDUniqueCBM)

                                            Case "HDITEMGROUP"

                                                GetHeaderValues(oProductListPartAggregate, HeaderFields.HDItemGroup)

                                            Case "HDUOM"

                                                GetHeaderValues(oProductListPartAggregate, HeaderFields.HDUoM)

                                            Case "HDLEADTIME"

                                                HeaderFields.HDLeadTime = oProductListPartAggregate.Quantity


                                        End Select


                                    End If


                                Case CIS_API.ProductListItemType.QUESTIONPART_TYPE


                                    oProductListPartQuestion = oProductListItem2

                                    AnswerText = AnswerText & oProductListPartQuestion.Label

                                    For Each oCAnswerText In oProductListPartQuestion.Answers

                                        AnswerText = AnswerText & oCAnswerText.Description

                                    Next



                            End Select

                            sFieldName = ""

next_item:
                        Next

                End Select

            Next



        Catch ex As Exception
            sMsg = ex.Message & " " & i.ToString & " " & j.ToString
            Dim ex1 As New Exception("CreatePPSOneArticle error: " & sMsg) ' & " " & sFieldName)

            Throw ex1

        End Try


    End Sub

    Private Function ValidateItemCode(ByVal sItemCode As String) As Boolean
        Dim rs As SAPbobsCOM.Recordset, ssql As String, iCount As Integer

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        ssql = "select itemcode from oitm  with (NOLOCK) where ItemCode =  '" & sItemCode & "' "
        rs.DoQuery(ssql)
        iCount = rs.RecordCount
        '
        System.Runtime.InteropServices.Marshal.ReleaseComObject(rs)
        GC.Collect()
        '
        If iCount > 0 Then
            Return True
        Else
            Return False
        End If
    End Function


    Public Sub GenPPSOneData()
        Dim oMainData As New List(Of KeyValuePair(Of String, String)), sChild1 As String, arChildData1() As List(Of KeyValuePair(Of String, String)), sChild2 As String, arChildData2() As List(Of KeyValuePair(Of String, String))
        Dim OnePair As KeyValuePair(Of String, String), sMainUDO As String
        Dim List1 As List(Of KeyValuePair(Of String, String))
        Dim oMaterial As clsMaterial
        Dim oOperation As clsOperation

        JC1CfgId = "Config1"
        ItemId = "PPSOneItem1"
        DwgNo = "VLT123x"
        DwgIndex = "Index1"

        oMaterial = New clsMaterial
        oMaterial.ItemId = "100004-01"
        oMaterial.Quantity = 3
        oMaterial.PosNo = 10
        oMaterial.RefFact = 1
        oMaterial.RefOp = 10
        oMaterial.RLAssign = ""
        oMaterial.RLName = ""
        Materials.Add(oMaterial)

        oMaterial = New clsMaterial
        oMaterial.ItemId = "100049"
        oMaterial.Quantity = 3
        oMaterial.PosNo = 20
        oMaterial.RefFact = 1
        oMaterial.RefOp = 30
        oMaterial.RLAssign = ""
        oMaterial.RLName = ""
        Materials.Add(oMaterial)

        oMaterial = New clsMaterial
        oMaterial.ItemId = "300008-01-58"
        oMaterial.Quantity = 9
        oMaterial.PosNo = 30
        oMaterial.RefFact = 1
        oMaterial.RefOp = 20
        oMaterial.RLAssign = "58"
        oMaterial.RLName = "Bin 58"
        Materials.Add(oMaterial)

        oMaterial = New clsMaterial
        oMaterial.ItemId = "300030-01-58"
        oMaterial.Quantity = 9
        oMaterial.PosNo = 30
        oMaterial.RefFact = 1
        oMaterial.RefOp = 20
        oMaterial.RLAssign = "58R"
        oMaterial.RLName = "Bin 58R"
        Materials.Add(oMaterial)

        oMaterial = New clsMaterial
        oMaterial.ItemId = "300008-01-67"
        oMaterial.Quantity = 9
        oMaterial.PosNo = 30
        oMaterial.RefFact = 1
        oMaterial.RefOp = 20
        oMaterial.RLAssign = "67"
        oMaterial.RLName = "Bin 67"
        Materials.Add(oMaterial)

        oMaterial = New clsMaterial
        oMaterial.ItemId = "300030-01-67"
        oMaterial.Quantity = 9
        oMaterial.PosNo = 30
        oMaterial.RefFact = 1
        oMaterial.RefOp = 20
        oMaterial.RLAssign = "67R"
        oMaterial.RLName = "Bin 67R"
        Materials.Add(oMaterial)

        oOperation = New clsOperation
        oOperation.ItemId = "WC0010"
        oOperation.Quantity = 1
        oOperation.PosNo = 10
        oOperation.RefFact = 1
        oOperation.WrkCenter = 10
        oOperation.ShrtTxt = ""
        oOperation.StpTime = 0.0
        oOperation.RunTime = 0.333
        oOperation.UPrice = 0.0
        oOperation.OTPrice = 0.0
        oOperation.ToolProg = ""
        oOperation.OvlpPct = 0.0
        oOperation.OvlOp = 0.0
        oOperation.RLAssign = ""
        oOperation.RLName = ""
        Operations.Add(oOperation)

        oOperation = New clsOperation
        oOperation.ItemId = "WC0020"
        oOperation.Quantity = 1
        oOperation.PosNo = 20
        oOperation.RefFact = 1
        oOperation.WrkCenter = 20
        oOperation.ShrtTxt = ""
        oOperation.StpTime = 0.0
        oOperation.RunTime = 0.187
        oOperation.UPrice = 0.0
        oOperation.OTPrice = 0.0
        oOperation.ToolProg = ""
        oOperation.OvlpPct = 0.0
        oOperation.OvlOp = 0.0
        oOperation.RLAssign = ""
        oOperation.RLName = ""
        Operations.Add(oOperation)

        oOperation = New clsOperation
        oOperation.ItemId = "WC0030"
        oOperation.Quantity = 1
        oOperation.PosNo = 30
        oOperation.RefFact = 1
        oOperation.WrkCenter = 30
        oOperation.ShrtTxt = ""
        oOperation.StpTime = 0.5
        oOperation.RunTime = 0.01
        oOperation.UPrice = 0.015
        oOperation.OTPrice = 0.0
        oOperation.ToolProg = ""
        oOperation.OvlpPct = 0.0
        oOperation.OvlOp = 0.0
        oOperation.RLAssign = ""
        oOperation.RLName = ""
        Operations.Add(oOperation)

        oOperation = New clsOperation
        oOperation.ItemId = "WC0040"
        oOperation.Quantity = 1
        oOperation.PosNo = 40
        oOperation.RefFact = 1
        oOperation.WrkCenter = 70
        oOperation.ShrtTxt = ""
        oOperation.StpTime = 0.75
        oOperation.RunTime = 0.25
        oOperation.UPrice = 0.0
        oOperation.OTPrice = 0.0
        oOperation.ToolProg = ""
        oOperation.OvlpPct = 0.0
        oOperation.OvlOp = 0.0
        oOperation.RLAssign = "58R"
        oOperation.RLName = "BIN 58R"
        Operations.Add(oOperation)

        oOperation = New clsOperation
        oOperation.ItemId = "WC0040"
        oOperation.Quantity = 1
        oOperation.PosNo = 40
        oOperation.RefFact = 1
        oOperation.WrkCenter = 70
        oOperation.ShrtTxt = ""
        oOperation.StpTime = 0.75
        oOperation.RunTime = 0.25
        oOperation.UPrice = 0.0
        oOperation.OTPrice = 0.0
        oOperation.ToolProg = ""
        oOperation.OvlpPct = 0.0
        oOperation.OvlOp = 0.0
        oOperation.RLAssign = "67R"
        oOperation.RLName = "BIN 67R"
        Operations.Add(oOperation)


        'OnePair = New KeyValuePair(Of String, String)("U_ItemId", "PPSOneItem1")
        'oMainData.Add(OnePair)
        'OnePair = New KeyValuePair(Of String, String)("U_DwgNo", "VLT123x")
        'oMainData.Add(OnePair)
        'OnePair = New KeyValuePair(Of String, String)("U_DwgIndex", "Index1")
        'oMainData.Add(OnePair)

        ''First Child
        'sChild1 = "JC1_PPS1_MAT"
        'List1 = New List(Of KeyValuePair(Of String, String))
        'OnePair = New KeyValuePair(Of String, String)("U_PosNo", "10")
        'List1.Add(OnePair)
        'OnePair = New KeyValuePair(Of String, String)("U_RefFact", "2.73")
        'List1.Add(OnePair)
        'ReDim arChildData1(0)
        'arChildData1(0) = List17

        ''Second Child
        'sChild2 = "JC1_PPS1_OPER"
        'List1 = New List(Of KeyValuePair(Of String, String))
        'OnePair = New KeyValuePair(Of String, String)("U_WrkCenter", "11")
        'List1.Add(OnePair)
        'OnePair = New KeyValuePair(Of String, String)("U_UPrice", "13.54")
        'List1.Add(OnePair)
        'ReDim arChildData2(0)
        'arChildData2(0) = List1

        'AddUDOData(sMainUDO, oMainData, sChild1, arChildData1, sChild2, arChildData2)

        Add()

    End Sub
    Public Sub PPSOneSetup()
        Dim sTname As String


        'addField("RDR1", "JC1_PPS1_Id", "Configuration ID", db_Alpha, 254, st_None, "", "", "")

        sTname = "JC1_PPS1_Hdr"
        CreateTable(sTname, "PPSOne Article Header", SAPbobsCOM.BoUTBTableType.bott_Document)
        sTname = "@" & sTname
        addField(sTname, "JC1CfgID", "Configuration ID", db_Alpha, 254, st_None, "", "", "")
        AddAlphaField(sTname, "ItemId", "PPSOne Item Id Article No.", 20)
        AddAlphaField(sTname, "DwgNo", "Drawing Number", 100)
        AddAlphaField(sTname, "DwgIndex", "Drawing Index", 100)


        sTname = "JC1_PPS1_Mat"
        CreateTable(sTname, "PPSOne Materials", SAPbobsCOM.BoUTBTableType.bott_DocumentLines)
        sTname = "@" & sTname
        AddAlphaField(sTname, "ItemId", "ItemCode", 20)
        addField(sTname, "Quantity", "Quantity", db_Float, 0, st_Quantity, "", "", "")
        addField(sTname, "PosNo", "Position Number", db_Numeric, 9, st_None, "", "", "")
        addField(sTname, "RefFact", "Reference Factor", db_Float, 0, st_Quantity, "", "", "")
        addField(sTname, "RefOp", "Assign To Operation", db_Numeric, 9, st_None, "", "", "")
        AddAlphaField(sTname, "RLAssign", "Resource List Assignment", 100)
        AddAlphaField(sTname, "RLName", "Resource List Name", 100)


        sTname = "JC1_PPS1_Oper"
        CreateTable(sTname, "PPSOne Operations", SAPbobsCOM.BoUTBTableType.bott_DocumentLines)
        sTname = "@" & sTname
        AddAlphaField(sTname, "ItemId", "ItemCode", 20)
        addField(sTname, "Quantity", "Quantity", db_Float, 0, st_Quantity, "", "", "")
        addField(sTname, "PosNo", "Position Number", db_Numeric, 9, st_None, "", "", "")
        addField(sTname, "RefFact", "Reference Factor", db_Float, 0, st_Quantity, "", "", "")
        addField(sTname, "WrkCenter", "Target Work Center", db_Numeric, 9, st_None, "", "", "")
        AddAlphaField(sTname, "ShrtTxt", "Short Text", 254)
        addField(sTname, "StpTime", "Setup Time (Hr)", db_Float, 0, st_Quantity, "", "", "")
        addField(sTname, "RunTime", "Run Time (Hr)", db_Float, 0, st_Quantity, "", "", "")
        addField(sTname, "UPrice", "Price Per Unit", db_Float, 0, st_Price, "", "", "")
        addField(sTname, "OTPrice", "Price One-Time", db_Float, 0, st_Price, "", "", "")
        AddAlphaField(sTname, "ToolProg", "Tool Program", 100)
        addField(sTname, "OvlpPct", "Overlapping %", db_Float, 0, st_Percentage, "", "", "")
        addField(sTname, "OvlOp", "Overlap Operation", db_Numeric, 9, st_None, "", "", "")
        AddAlphaField(sTname, "RLAssign", "Resource List Assignment", 100)
        AddAlphaField(sTname, "RLName", "Resource List Name", 100)

        UDOPPSOne()


    End Sub

    Private Function UDOPPSOne() As Boolean


        Dim oUserObjects As SAPbobsCOM.UserObjectsMD, strDesc, strUDO As String

        strUDO = "JC1_UDO_PPS1"
        strDesc = "JC1_PPS1_Hdr"

        Try
            oUserObjects = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserObjectsMD)

            If oUserObjects.GetByKey(strUDO) = 0 Then

                oUserObjects.CanCancel = SAPbobsCOM.BoYesNoEnum.tYES
                oUserObjects.CanClose = SAPbobsCOM.BoYesNoEnum.tYES
                oUserObjects.CanCreateDefaultForm = SAPbobsCOM.BoYesNoEnum.tNO
                oUserObjects.CanDelete = SAPbobsCOM.BoYesNoEnum.tYES
                oUserObjects.CanFind = SAPbobsCOM.BoYesNoEnum.tYES


                oUserObjects.CanLog = SAPbobsCOM.BoYesNoEnum.tNO
                oUserObjects.LogTableName = ""
                oUserObjects.CanYearTransfer = SAPbobsCOM.BoYesNoEnum.tNO
                oUserObjects.ExtensionName = ""

                oUserObjects.ManageSeries = SAPbobsCOM.BoYesNoEnum.tNO
                oUserObjects.Code = strUDO
                oUserObjects.Name = "PPS1 CIS Interface Data"
                oUserObjects.ObjectType = SAPbobsCOM.BoUDOObjType.boud_Document
                oUserObjects.TableName = "JC1_PPS1_Hdr"

                oUserObjects.ChildTables.TableName = "JC1_PPS1_Mat"
                oUserObjects.ChildTables.Add()
                oUserObjects.ChildTables.TableName = "JC1_PPS1_Oper"

                If oUserObjects.CanFind = 1 Then

                End If

                If oUserObjects.Add() <> 0 Then
                    Dim ex As New Exception("error adding object")
                    System.Runtime.InteropServices.Marshal.ReleaseComObject(oUserObjects)
                    oUserObjects = Nothing
                    Return False
                End If

                System.Runtime.InteropServices.Marshal.ReleaseComObject(oUserObjects)
                oUserObjects = Nothing

                Return True
            Else
                'Do nothing - object already exists
            End If
        Catch ex As Exception
            Dim ex1 As New Exception("Error in UDOPPSOne: " & ex.Message)
            Throw ex1
        Finally
            oUserObjects = Nothing
            GC.Collect()
        End Try

    End Function
    Public Function CreateTable(ByVal TableName As String, ByVal TableDescription As String, ByVal TableType As SAPbobsCOM.BoUTBTableType) As Boolean
        Dim intRetCode As Integer
        Dim nError As Integer, ierr As String, serr As String
        Dim strColname As String
        Dim objUserTableMD As SAPbobsCOM.UserTablesMD
        objUserTableMD = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserTables)
        Try
            If (Not objUserTableMD.GetByKey(TableName)) Then
                objUserTableMD.TableName = TableName
                objUserTableMD.TableDescription = TableDescription
                objUserTableMD.TableType = TableType
                intRetCode = objUserTableMD.Add()
                If (intRetCode = 0) Then
                    Return True
                Else
                    oCompany.GetLastError(ierr, serr)
                    Dim ex As New Exception("Addon Failure - Fixed Assets. CreateTable: " + serr)
                    Throw ex
                    Return False
                End If
            End If
        Catch ex As Exception
            Dim ex1 As New Exception("Error in CreateTable: " & TableName & " " & ex.Message)
            Throw ex1
        Finally
            System.Runtime.InteropServices.Marshal.ReleaseComObject(objUserTableMD)
            objUserTableMD = Nothing
            GC.Collect()
        End Try
    End Function
    Public Sub AddAlphaField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal Size As Integer, ByVal ValidValues As String, ByVal ValidDescriptions As String, ByVal SetValidValue As String)
        Try
            addField(TableName, ColumnName, ColDescription, SAPbobsCOM.BoFieldTypes.db_Alpha, Size, SAPbobsCOM.BoFldSubTypes.st_None, ValidValues, ValidDescriptions, SetValidValue)
        Catch ex As Exception
            Throw ex
        End Try
    End Sub

    Public Sub AddAlphaField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal Size As Integer)
        Try
            addField(TableName, ColumnName, ColDescription, SAPbobsCOM.BoFieldTypes.db_Alpha, Size, SAPbobsCOM.BoFldSubTypes.st_None, "", "", "")
        Catch ex As Exception
            Throw ex
        End Try
    End Sub
    Public Sub addField(ByVal TableName As String, ByVal ColumnName As String, ByVal ColDescription As String, ByVal FieldType As SAPbobsCOM.BoFieldTypes, ByVal Size As Integer, ByVal SubType As SAPbobsCOM.BoFldSubTypes, ByVal ValidValues As String, ByVal ValidDescriptions As String, ByVal SetValidValue As String)
        Dim intLoop As Integer
        Dim strValue, strDesc As Array
        Dim objUserFieldMD As SAPbobsCOM.UserFieldsMD
        Try
            strValue = ValidValues.Split(Convert.ToChar(","))
            strDesc = ValidDescriptions.Split(Convert.ToChar(","))
            If (strValue.GetLength(0) <> strDesc.GetLength(0)) Then
                Throw New Exception("Invalid Valid Values")
            End If
            objUserFieldMD = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oUserFields)
            If (Not isColumnExist(TableName, ColumnName)) Then
                objUserFieldMD.TableName = TableName
                objUserFieldMD.Name = ColumnName
                objUserFieldMD.Description = ColDescription
                objUserFieldMD.Type = FieldType
                If ColumnName = "CalCode" And TableName = "@B1FAM_FA_CLPER" Then
                    'objUserFieldMD.LinkedTable  = "B1FAM_FA_CLSET"
                End If
                If (FieldType <> SAPbobsCOM.BoFieldTypes.db_Numeric) Then
                    objUserFieldMD.Size = Size
                Else
                    objUserFieldMD.EditSize = Size
                End If
                objUserFieldMD.SubType = SubType
                objUserFieldMD.DefaultValue = SetValidValue
                For intLoop = 0 To strValue.GetLength(0) - 1
                    objUserFieldMD.ValidValues.Value = strValue(intLoop)
                    objUserFieldMD.ValidValues.Description = strDesc(intLoop)
                    objUserFieldMD.ValidValues.Add()
                Next
                If (objUserFieldMD.Add() <> 0) Then
                    Dim ex2 As New Exception("")
                    Throw ex2
                End If
            End If
        Catch ex As Exception
            Dim ex1 As New Exception("addField Error: " & ex.Message & " " & TableName & " " & ColumnName)
            Throw ex1
        Finally
            System.Runtime.InteropServices.Marshal.ReleaseComObject(objUserFieldMD)
            objUserFieldMD = Nothing
            GC.Collect()
        End Try
    End Sub
    Private Function isColumnExist(ByVal TableName As String, ByVal ColumnName As String) As Boolean
        Dim objRecordSet As SAPbobsCOM.Recordset
        objRecordSet = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)
        Try
            objRecordSet.DoQuery("SELECT COUNT(*) FROM CUFD WHERE TableID = '" & TableName & "' AND AliasID = '" & ColumnName & "'")
            Return (Convert.ToInt16(objRecordSet.Fields.Item(0).Value) <> 0)
        Catch ex As Exception
            Throw ex
        Finally
            System.Runtime.InteropServices.Marshal.ReleaseComObject(objRecordSet)
            GC.Collect()

        End Try



    End Function
    Public Sub CreateItem(oCompany As SAPbobsCOM.Company, sItemCode As String, sDescription As String, ManageSerial As SAPbobsCOM.BoYesNoEnum, ManageBatch As SAPbobsCOM.BoYesNoEnum, _
                        sJC1BOM As String, SmartPart As String, sBomWhse As String, HeaderFields As clsHeaderFields, ModelDescription As String, AnswerText As String, Optional PurchaseItem As SAPbobsCOM.BoYesNoEnum = SAPbobsCOM.BoYesNoEnum.tNO)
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
    Public Function GetItemGroup(sItemGroup As String, oCompany As SAPbobsCOM.Company) As Integer
        Dim rs As SAPbobsCOM.Recordset, sSQL As String, ItmsGrpCod As Integer
        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)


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
    Public Sub GetHeaderValues(oProductListPartAggregate As CIS_API.clsProductListPartAggregate, ByRef sShortText As String)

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
    Public Enum PPSTranType
        Material
        Operation
        Header
        Skip
    End Enum


    Public Class clsMaterial
        Public ItemId As String
        Public Quantity As Double
        Public PosNo As Integer
        Public RefFact As Double
        Public RefOp As Integer
        Public RLAssign As String
        Public RLName As String
        Public Price As Double

        Public Sub New()

            ItemId = ""
            RLAssign = ""
            RLName = ""

        End Sub
    End Class


    Public Class clsOperation
        Public ItemId As String
        Public Quantity As Double
        Public PosNo As Integer
        Public RefFact As Double
        Public WrkCenter As Integer
        Public ShrtTxt As String
        Public StpTime As Double
        Public RunTime As Double
        Public UPrice As Double
        Public OTPrice As Double
        Public ToolProg As String
        Public OvlpPct As Double
        Public OvlOp As Integer
        Public RLAssign As String
        Public RLName As String
        Public Sub New()

            ShrtTxt = ""
            ToolProg = ""
            RLAssign = ""
            RLName = ""

        End Sub

    End Class

    Public Class clsHeaderFields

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

End Class

