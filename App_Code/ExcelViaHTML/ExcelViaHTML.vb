Imports Microsoft.VisualBasic
Imports System.IO

Partial Public Class ExcelViaHTML
    Private RepPDfView As PDFReportFunction
    Public CommonFxn As CommonLayer.Common
    Public CommonHTML As New HTMLCommon

    Private ds As DataSet
    Dim dtColumn As DataTable

    Dim strDNHdrID, sOrderBy, strValue, strValue2, DuplicatePONo, DuplicateLastPONo, DuplicateComm, strReportType As String
    Dim intRow, intCol, intColCount, intDNAmtColumn, iSr As Integer
    Dim blnIsPODetails As Boolean
    Public Sub New(ByVal obj As PDFReportFunction, ByVal objCommon As CommonLayer.Common, ByVal DNHdrID As String, ByVal strRptType As String)
        RepPDfView = obj
        strDNHdrID = DNHdrID
        CommonFxn = objCommon
        ' ------ Load Columns ---------------------------------------------
        sOrderBy = ""
        dtColumn = RepPDfView.FrontObject.GetUserColumn(RepPDfView.strRptType, sOrderBy)
        blnIsPODetails = dtColumn.Select("IsDefault < 1").Length > 0
        intColCount = dtColumn.Rows.Count + 1
        If intColCount < 5 Then intColCount = 5
        strReportType = strRptType
        ' -----------------------------------------------------------------

        GenerateReport()

    End Sub

    Private Sub GenerateReport()

        If strReportType = "DNSHEET_XL" Then

            ' ------ Load Data ------------------------------------------------
            LoadData_CommissionNote()
            If IsNothing(ds) Then Exit Sub
            If ds.Tables.Count < 2 Then Exit Sub
            If ds.Tables(0).Rows.Count < 1 Then Exit Sub
            ' -----------------------------------------------------------------

            ' ------ Initialize HTML ------------------------------------------
            MakeExcelViaHTML_CommissionNote()
            ' -----------------------------------------------------------------

        ElseIf strReportType = "DNSHEET_PORTWISE" Then
            ' ------ Load Data ------------------------------------------------
            LoadData_PortWise()
            If IsNothing(ds) Then Exit Sub
            If ds.Tables.Count < 2 Then Exit Sub
            If ds.Tables(0).Rows.Count < 1 Then Exit Sub
            ' -----------------------------------------------------------------

            ' ------ Initialize HTML ------------------------------------------
            MakeExcelViaHTML_PortWise()
            ' -----------------------------------------------------------------
        End If
        ' -----------------------------------------------------------------

    End Sub

End Class
