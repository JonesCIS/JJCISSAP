Module Module1

    Public oCompany As SAPbobsCOM.Company
    Public WithEvents oApplication As SAPbouiCOM.Application

    Public Sub Main()
        Dim bOK As Boolean

        Dim SboGuiApi As SAPbouiCOM.SboGuiApi

        Dim sConnectionString As String


        '// Create a new EventFilters object
        Dim oFilters As SAPbouiCOM.EventFilters
        Dim oFilter As SAPbouiCOM.EventFilter

        Try


            SboGuiApi = New SAPbouiCOM.SboGuiApi

            ' by following the steps specified above, the following
            ' statment should be suficient for either development or run mode

            sConnectionString = Environment.GetCommandLineArgs.GetValue(1)

            ' connect to a running SBO Application

            'SboGuiApi.AddonIdentifier = "5645523035446576656C6F706D656E743A4A31343439313831353335BAD0485DE5FE438EC8B053C6C90ED7AE7F7C2A41"


            SboGuiApi.Connect(sConnectionString)


            ' get an initialized application object

            oApplication = SboGuiApi.GetApplication()


            oCompany = oApplication.Company.GetDICompany

            'Debug.WriteLine(oCompany.Connected)


            oFilters = New SAPbouiCOM.EventFilters

            oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_FORM_LOAD)
            oFilter.AddEx("141")

            oFilter = oFilters.Add(SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED)
            oFilter.AddEx("141")

            oApplication.SetFilter(oFilters)

            System.Windows.Forms.Application.Run()


        Catch ex As Exception

            oApplication.SetStatusBarMessage(ex.Message, SAPbouiCOM.BoMessageTime.bmt_Short, True)
            End

        End Try


    End Sub

    Private Sub oApplication_ItemEvent(FormUID As String, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean) Handles oApplication.ItemEvent
        Dim oForm As SAPbouiCOM.Form, oItem, oitem2 As SAPbouiCOM.Item, oBtn As SAPbouiCOM.Button
        Dim oCol As SAPbouiCOM.Column, oCell As SAPbouiCOM.Cell, oPOMatrix As SAPbouiCOM.Matrix, sMSG As String
        Dim sAccount As String


        sAccount = "23720000"

        oForm = oApplication.Forms.Item(FormUID)

        If pVal.Before_Action = False Then



            If pVal.EventType = SAPbouiCOM.BoEventTypes.et_FORM_LOAD Then

                If oForm.TypeEx = "141" Then

                    oitem2 = oForm.Items.Item("2")

                    oItem = oForm.Items.Add("btnTest", SAPbouiCOM.BoFormItemTypes.it_BUTTON)
                    oBtn = oItem.Specific
                    oBtn.Caption = "Test"
                    oItem.Top = oitem2.Top
                    oItem.Left = oitem2.Left + 80
                    oItem.Width = oitem2.Width
                    oItem.Visible = True

                End If

            End If


            If pVal.EventType = SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED Then

                If pVal.ItemUID = "btnTest" Then

                    oPOMatrix = oForm.Items.Item("39").Specific

                    oCol = oPOMatrix.Columns.Item(1)
                    oCell = oCol.Cells.Item(1)
                    oCell.Specific.Value = "Test Line"
                    oCol = oPOMatrix.Columns.Item(94)
                    oCell = oCol.Cells.Item(1)
                    Try
                        oCell.Specific.Value = sAccount
                    Catch ex As Exception
                        sMSG = ex.Message
                    End Try


                End If


            End If


        End If


    End Sub
End Module
