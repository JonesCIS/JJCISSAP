Imports CISDLL
Imports RawPrinterHelper


Imports System.Collections.Generic

Imports System.Linq

Imports System.Text

Imports System.Drawing.Printing
Imports System.Runtime.InteropServices

Imports System.IO



Public Class clsPrintConf
    Public oCompany As SAPbobsCOM.Company
    Public oApplication As SAPbouiCOM.Application
    Private bCustomerConfirmation As Boolean
    Private bDateSort As Boolean = False
    Private oCISDLL2 As CISDLL2.clsCISDLL2

    Public Function SBO_ItemEvent(ByVal oForm As SAPbouiCOM.Form, ByRef pVal As SAPbouiCOM.ItemEvent, ByRef BubbleEvent As Boolean)
        Dim uds As SAPbouiCOM.UserDataSource
        Dim oChk As SAPbouiCOM.CheckBox

        If pVal.Before_Action = True Then

            If pVal.EventType = SAPbouiCOM.BoEventTypes.et_DOUBLE_CLICK Then

                If pVal.ItemUID = "grdOrders" Then
                    If pVal.ColUID = "ID" Then
                        bDateSort = False
                        LoadGrid(oForm)
                    ElseIf pVal.ColUID = "Date" Then
                        bDateSort = True
                        LoadGrid(oForm)
                    End If
                End If

            End If


        Else 'pVal.Before_Action = False

            If pVal.EventType = SAPbouiCOM.BoEventTypes.et_ITEM_PRESSED Then

                Select Case pVal.ItemUID

                    Case "bPrint"

                        PrintDocuments(oForm)

                    Case "bRePrint"
                        RePrintDocs(oForm)

                    Case "chkSelect"

                        oChk = oForm.Items.Item("chkSelect").Specific
                        uds = oForm.DataSources.UserDataSources.Item("Select")
                        SelectCol(oForm, uds.Value)

                End Select

               

            End If

        End If

    End Function
    Private Sub SelectCol(ByVal oForm As SAPbouiCOM.Form, ByVal sYN As String)
        Dim i As Integer
        Dim oGrid As SAPbouiCOM.Grid, oDT As SAPbouiCOM.DataTable

        oForm.Freeze(True)

        oGrid = oForm.Items.Item("grdOrders").Specific
        oDT = oGrid.DataTable

        For i = 0 To oDT.Rows.Count - 1
            oDT.SetValue("Select", i, sYN.Trim)

        Next


        oForm.Freeze(False)

    End Sub
    Public Function InitJC1PrintCConf(oForm As SAPbouiCOM.Form, sMenu As String)
        Dim sPrinter, sYN, sValue As String, oCombo As SAPbouiCOM.ComboBox


        If sMenu = "JC1_CIS_03" Then
            bCustomerConfirmation = True
        ElseIf sMenu = "JC1_CIS_04" Then
            bCustomerConfirmation = False
            oForm.Title = "Print Factory Confirmations"
        Else
            bCustomerConfirmation = True
        End If

        oCombo = oForm.Items.Item("cmbPrinter").Specific

        PopulateInstalledPrintersCombo(oForm)
        oCISDLL2.GetOneConfigRec("DfltPrtr", sYN, sValue, oCompany)

        If sValue.Trim <> "" Then
            Try
                oCombo.Select(sValue, SAPbouiCOM.BoSearchKey.psk_ByDescription)
            Catch
            End Try
        End If

        LoadGrid(oForm)


    End Function
    Private Sub LoadGrid(oForm As SAPbouiCOM.Form)
        Dim dtOrders As SAPbouiCOM.DataTable, sSQL As String
        Dim oGrid As SAPbouiCOM.Grid, i As Integer, oEditTextCol As SAPbouiCOM.EditTextColumn
        Dim uds As SAPbouiCOM.UserDataSource, oChk As SAPbouiCOM.CheckBox

        GetLastPrintJobNbr(oForm)

        dtOrders = oForm.DataSources.DataTables.Item("dtOrders")
        dtOrders.Clear()
        sSQL = "Select 'Y' ""Select"", ""OCRD"".""CardCode"" ""ID"" , ""OCRD"".""CardName"" ""Name"", ""DocNum"" ""Doc Number"", ""DocDate"" ""Date"", ""DocTotal"" ""Total"", ""ORDR"".""U_JC1_CIS_Num"" ""Quote"", ""ORDR"".""U_JC1_UniqID""  ""Confirmation Nbr"","
        sSQL &= " IFNULL(""OCRD"".""U_JC1_EmailConf"", 'N') ""Email Conf"" , ""ORDR"".""U_JC1_CIS_Id"" ""CIS ID"", ""@CON_CUSTREPTEAM"".""Name"" ""Team"", ""ORDR"".""U_CON_OrdKeyer"" ""Order Keyer"" , ""ORDR"".""DocEntry""    "
        sSQL &= " from ""ORDR"""

        If bCustomerConfirmation = True Then
            sSQL &= " inner join ""OCRD"" ON  ""OCRD"".""CardCode"" = ""ORDR"".""CardCode"""
            sSQL &= " Left Outer join ""@CON_CUSTREPTEAM"" ON  ""OCRD"".""U_CON_Cusreptm"" = ""@CON_CUSTREPTEAM"".""Code"" "
            sSQL &= " where ""U_JC1_CConfPrt"" <> 'Y'"
        Else
            sSQL &= " inner join ""OCRD"" ON  ""OCRD"".""CardCode"" = ""ORDR"".""U_JC1_Factory"""
            sSQL &= " Left Outer join ""@CON_CUSTREPTEAM"" ON  ""OCRD"".""U_CON_Cusreptm"" = ""@CON_CUSTREPTEAM"".""Code"" "
            sSQL &= " where ""U_JC1_FConfPrt"" <> 'Y'"
        End If
        sSQL &= " and ""DocStatus"" = 'O' "
        sSQL &= " and (""ORDR"".""U_JC1_CIS_Id"" IS NOT NULL)"
        If bDateSort = False Then
            sSQL &= " order by  ""ID"", ""DocDate"""
        Else
            sSQL &= " order by  ""DocDate"", ""ID"" "
        End If

        dtOrders.ExecuteQuery(sSQL)

        oGrid = oForm.Items.Item("grdOrders").Specific
        oGrid.DataTable = dtOrders

        For i = 1 To oGrid.Columns.Count - 1
            oGrid.Columns.Item(i).Editable = False
        Next

        oEditTextCol = oGrid.Columns.Item("Select")
        oEditTextCol.Type = SAPbouiCOM.BoGridColumnType.gct_CheckBox
        oEditTextCol.Editable = True

        oGrid.AutoResizeColumns()

        oChk = oForm.Items.Item("chkSelect").Specific
        oChk.Checked = True

    End Sub
    Private Sub GetLastPrintJobNbr(oForm As SAPbouiCOM.Form)
        Dim sSQL, sPrintJob As String, rs As SAPbobsCOM.Recordset

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        If bCustomerConfirmation = True Then
            sSQL = "Select MAX(""ORDR"".""U_JC1_PrintJob"") from ""ORDR"""
        Else
            sSQL = "Select MAX(""ORDR"".""U_JC1_PrintJbF"") from ""ORDR"""
        End If
        rs.DoQuery(sSQL)

        Try
            sPrintJob = rs.Fields.Item(0).Value
        Catch
            sPrintJob = ""
        End Try

        oForm.Items.Item("txtPrtJob").Specific.Value = sPrintJob



    End Sub
    Private Sub PrintDocuments(oForm As SAPbouiCOM.Form)
        Dim iRet As Integer, sPrinter As String
        Dim oCombo As SAPbouiCOM.ComboBox, i, iPrintJob As Integer, sYN As String
        Dim oGrid As SAPbouiCOM.Grid, oDT As SAPbouiCOM.DataTable, sValue As String
        Dim iQuoteId As Integer, iDocEntry, iNumRecs As Integer, sDocnum As String

        Try
            sPrinter = CheckPrinter(oForm)
            If sPrinter.Trim = "" Then
                Exit Sub 'printer not set
            End If


            oApplication.SetStatusBarMessage("Printing", SAPbouiCOM.BoMessageTime.bmt_Medium, False)
            oForm.Freeze(True)


            sDocnum = ""
            oGrid = oForm.Items.Item("grdOrders").Specific
            oDT = oGrid.DataTable

            'Get the next print job number
            oCompany.StartTransaction()
            oCISDLL2.GetOneConfigRec("LstPrtJb", sYN, sValue, oCompany)
            Try
                iPrintJob = CInt(sValue)
                iPrintJob = iPrintJob + 1
            Catch ex As Exception
                Dim ex1 As New Exception("Error in PrintDocuments: " & ex.Message & " Last Print Job: " & sValue)
                Throw ex1
            End Try
            sValue = iPrintJob.ToString
            clsORD.oOrd.UpdateOneConfigRec("LstPrtJb", sValue)

            oCompany.EndTransaction(SAPbobsCOM.BoWfTransOpt.wf_Commit)

            If 1 = 2 Then

                PrintOnePDF(oForm, 40021, 74, sPrinter, iPrintJob)

                Try
                    oForm.Freeze(False)
                Catch ex As Exception

                End Try

                Exit Sub

            End If

            For i = 0 To oDT.Rows.Count - 1
                Try
                    sYN = oDT.GetValue("Select", i)
                    If sYN = "Y" Then
                        iQuoteId = oDT.GetValue("CIS ID", i)
                        iDocEntry = oDT.GetValue("DocEntry", i)
                        sDocnum = oDT.GetValue("Doc Number", i)
                        PrintOnePDF(oForm, iQuoteId, iDocEntry, sPrinter, iPrintJob)
                        iNumRecs = iNumRecs + 1
                    End If
                Catch ex As Exception
                    Dim ex1 As New Exception("Error in PrintDocuments Loop: " & ex.Message & " Line: " & (i + 1).ToString & " Order: " & sDocnum)
                    Throw ex1
                End Try

            Next



            LoadGrid(oForm)




        Catch ex As Exception
            Dim ex1 As New Exception("Error in PrintDocuments: " & ex.Message & " Order: " & sDocnum)
            Throw ex1

        Finally

            oApplication.SetStatusBarMessage(iNumRecs.ToString + " Documents", SAPbouiCOM.BoMessageTime.bmt_Short, False)
            oForm.Freeze(False)


        End Try


    End Sub
    Private Sub RePrintDocs(oForm As SAPbouiCOM.Form)

        Dim iRet As Integer, sPrinter As String
        Dim oCombo As SAPbouiCOM.ComboBox, i, iPrintJob As Integer, sYN As String
        Dim sValue As String
        Dim iQuoteId As Integer, iDocEntry, iNumRecs As Integer, sDocnum As String
        Dim sSQL, sPrintJob As String, rs As SAPbobsCOM.Recordset

        rs = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.BoRecordset)

        Try

            sPrinter = CheckPrinter(oForm)
            If sPrinter.Trim = "" Then
                Exit Sub 'printer not set
            End If


            oApplication.SetStatusBarMessage("Re-Printing", SAPbouiCOM.BoMessageTime.bmt_Medium, False)
            oForm.Freeze(True)

            Try
                iPrintJob = oForm.Items.Item("txtPrtJob").Specific.Value
            Catch ex As Exception
                iPrintJob = 0
            End Try

            If iPrintJob = 0 Then
                iPrintJob = -1
            End If

            If bCustomerConfirmation = True Then
                sSQL = "Select ""ORDR"".""DocEntry"", ""ORDR"".""DocNum"", ""ORDR"".""U_JC1_CIS_Id""  from ORDR Where ""ORDR"".""U_JC1_PrintJob"" = " & iPrintJob.ToString
            Else
                sSQL = "Select ""ORDR"".""DocEntry"", ""ORDR"".""DocNum"", ""ORDR"".""U_JC1_CIS_Id""  from ORDR Where ""ORDR"".""U_JC1_PrintJbF"" = " & iPrintJob.ToString
            End If

            rs.DoQuery(sSQL)
            Do While Not rs.EoF

                iDocEntry = rs.Fields.Item(0).Value
                sDocnum = rs.Fields.Item(1).Value
                iQuoteId = rs.Fields.Item(2).Value
                PrintOnePDF(oForm, iQuoteId, iDocEntry, sPrinter, iPrintJob)
                iNumRecs = iNumRecs + 1

                rs.MoveNext()
            Loop


        Catch ex As Exception
            Dim ex1 As New Exception("Error in RePrintDocs: " & ex.Message & " Order: " & sDocnum)
            Throw ex1

        Finally

            oApplication.SetStatusBarMessage(iNumRecs.ToString + " Documents Re-Printed", SAPbouiCOM.BoMessageTime.bmt_Short, False)
            oForm.Freeze(False)


        End Try

    End Sub
    Private Function CheckPrinter(oForm As SAPbouiCOM.Form) As String
        Dim iRet As Integer, sPrinter As String
        Dim oCombo As SAPbouiCOM.ComboBox

        oCombo = oForm.Items.Item("cmbPrinter").Specific

        iRet = oApplication.MessageBox("Print Documents? ", 1, "Yes", "No")
        If iRet <> 1 Then
            Return ""
        End If

        Try
            sPrinter = oCombo.Selected.Description
        Catch ex As Exception
            oApplication.MessageBox("Please select a printer")
            Return ""
        End Try
        If sPrinter.Trim = "" Then
            oApplication.MessageBox("Please select a printer")
            Return sPrinter
        End If

        clsORD.oOrd.UpdateOneConfigRec("DfltPrtr", sPrinter)

        Return sPrinter

    End Function
    Private Sub PrintOnePDF(oForm As SAPbouiCOM.Form, iQuoteId As Integer, iDocEntry As Integer, sPrinter As String, iPrintJob As Integer)
        Dim uds As SAPbouiCOM.UserDataSource
        Dim arBytes, arBytesCropped As Byte(), bFound As Boolean, pUnmanagedBytes As IntPtr, nLength As Integer
        Dim oCombo As SAPbouiCOM.ComboBox, oOrd As SAPbobsCOM.Documents
        Dim ierr, iret As Integer, serr, sDocType As String, bOK As Boolean

        Try

            uds = oForm.DataSources.UserDataSources.Item("Printer")

            If bCustomerConfirmation = True Then
                sDocType = "CUSTOMERCONFIRMATION"
            Else
                sDocType = "FACTORYCONFIRMATION"

            End If


            bFound = oCISDLL2.GetQuoteReport(iQuoteId, sDocType, arBytes)
            nLength = arBytes.Length
            pUnmanagedBytes = New IntPtr
            pUnmanagedBytes = System.Runtime.InteropServices.Marshal.AllocCoTaskMem(nLength)
            System.Runtime.InteropServices.Marshal.Copy(arBytes, 0, pUnmanagedBytes, nLength)

            bOK = RawPrinterHelper.SendBytesToPrinter(sPrinter, pUnmanagedBytes, nLength, iPrintJob.ToString)

            'update the order
            oOrd = oCompany.GetBusinessObject(SAPbobsCOM.BoObjectTypes.oOrders)
            bFound = oOrd.GetByKey(iDocEntry)
            If bFound = False Then
                Dim ex As New Exception("Document not found for quote: " & iQuoteId.ToString)
            End If
            'Update as printed
            If bCustomerConfirmation = True Then
                oOrd.UserFields.Fields.Item("U_JC1_CConfPrt").Value = "Y"
                oOrd.UserFields.Fields.Item("U_JC1_PrintDt").Value = Now.ToString("MM/dd/yyyy")
                oOrd.UserFields.Fields.Item("U_JC1_PrintJob").Value = iPrintJob.ToString
            Else
                oOrd.UserFields.Fields.Item("U_JC1_FConfPrt").Value = "Y"
                oOrd.UserFields.Fields.Item("U_JC1_FPrintDt").Value = Now.ToString("yyyy-MM-dd")
                oOrd.UserFields.Fields.Item("U_JC1_PrintJbF").Value = iPrintJob.ToString
            End If

            iret = oOrd.Update()
            If iret <> 0 Then
                oCompany.GetLastError(ierr, serr)
                Dim ex As New Exception(serr)
                Throw ex
            End If


        Catch ex As Exception
            Dim ex1 As New Exception("Error in PrintOnePDF: " & ex.Message)
            Throw ex

        End Try

    End Sub

    ' SendBytesToPrinter()
    ' When the function is given a printer name and an unmanaged array
    ' of bytes, the function sends those bytes to the print queue.
    ' Returns true on success, false on failure.

    Private Sub PopulateInstalledPrintersCombo(oForm As SAPbouiCOM.Form)
        ' Add list of installed printers found to the combo box. 
        ' The pkInstalledPrinters string will be used to provide the display string. 
        Dim InstalledPrinters As System.Drawing.Printing.PrinterSettings.StringCollection, PrinterSettings As System.Drawing.Printing.PrinterSettings
        Dim i As Integer, oCombo As SAPbouiCOM.ComboBox
        Dim pkInstalledPrinters As String

        oCombo = oForm.Items.Item("cmbPrinter").Specific

        For i = 0 To PrinterSettings.InstalledPrinters.Count - 1
            pkInstalledPrinters = PrinterSettings.InstalledPrinters.Item(i)
            oCombo.ValidValues.Add(i.ToString, pkInstalledPrinters)
        Next

    End Sub


    Public Sub New(oCompany_ As SAPbobsCOM.Company, oApplication_ As SAPbouiCOM.Application, oCISDLL2_IN As CISDLL2.clsCISDLL2)

        oCompany = oCompany_
        oApplication = oApplication_
        oCISDLL2 = oCISDLL2_IN

    End Sub
End Class
