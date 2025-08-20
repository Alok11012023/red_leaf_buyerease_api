Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class CashFlow
    Private MISReportFx As MISReports
    Private ds As DataSet
    Private dtTemp, dtCol, DtHeading, dtIntiCap, DtCollection, dtTotalIncom, DtExpence, DtTotalExpence As DataTable

    Private arrParamString(), arrParamText(), arrMoreParamInfo(), strRowDataString As String
    Private intReportLevel, intColumnCount As Int16
    Private blnIsAgent As Boolean

    Public Sub New(ByVal objMISRep As MISReports, Optional ByVal IsAgent As Boolean = False)
        MISReportFx = objMISRep
        blnIsAgent = IsAgent
        ' ---- Selection Criteria ------------------------------------
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
        arrParamText = MISReportFx.SelectionCriteriaText.Split("|")
        If arrParamText.Length < 40 Then ReDim Preserve arrParamText(39)
        Dim intLoop As Integer
        For intLoop = 81 To 119
            If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
            End If
        Next
        ' ------------------------------------------------------------

        ' ---- More Criteria -----------------------------------------
        arrMoreParamInfo = MISReportFx.MoreCriteria.Split("|")
        If arrMoreParamInfo.Length < 10 Then ReDim Preserve arrMoreParamInfo(9)
        ' ------------------------------------------------------------

    End Sub

    Public Sub GenerateMISReport()
        Dim strQry As String
        Dim dblOpeningBlnc As Double = 0
        strQry = ""
        

        ' ============== Fetch Data ======================================================================
        MISReportFx.ProcessMessage = "Retrieving Data.."

        

        ' -- Execute SP ----------------------------------------------
        Try
            Dim strParam As String
            If blnIsAgent Then
                dblOpeningBlnc = ClcAgent()
                strParam = "@AgentID=" & arrParamString(23) & "~" & "@FiscalYear=" & arrParamString(24) & "~" & "@MonthID=" & arrParamString(26)
                ds = MISReportFx.CommonFxn.GetDataFromSp("AgentCashFlow", strParam)
            Else
                dblOpeningBlnc = ClcComp()
                strParam = "@CompanyID=" & arrParamString(23) & "~" & "@FiscalYear=" & arrParamString(24) & "~" & "@MonthID=" & arrParamString(26)
                ds = MISReportFx.CommonFxn.GetDataFromSp("CmpCashFlow", strParam)
            End If
            
            Dim dtViewTbl As DataTable
            dtViewTbl = ds.Tables(0)
            'dtTemp = ds.Tables(0)

            '====== Total Income
            Dim drincome As DataRow = dtViewTbl.NewRow
            drincome.Item(0) = "12"
            drincome.Item(1) = "Total Income"
            For j = 2 To dtViewTbl.Columns.Count - 1
                drincome.Item(j) = IIf(IsDBNull(dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(j).ColumnName & ")", "pType='11'")), 0, dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(j).ColumnName & ")", "pType='11'"))
            Next
            dtViewTbl.Rows.Add(drincome)
            '============Total Expense
            Dim drExpence As DataRow = dtViewTbl.NewRow
            drExpence.Item(0) = "23"
            drExpence.Item(1) = "Total Expense"
            For k = 2 To dtViewTbl.Columns.Count - 1
                drExpence.Item(k) = IIf(IsDBNull(dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(k).ColumnName & ")", "pType='22'")), 0, dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(k).ColumnName & ")", "pType='22'"))
            Next
            dtViewTbl.Rows.Add(drExpence)
            '============Opning blance
            '============Daily Cash Flow
            Dim dblTincm, dblTexpense
            Dim drOpning As DataRow = dtViewTbl.NewRow
            Dim drCashFlow As DataRow = dtViewTbl.NewRow
            drOpning.Item(0) = "00"
            drOpning.Item(1) = "INTIAL CAPITAL"
            drCashFlow.Item(0) = "33"
            drCashFlow.Item(1) = "DAILY CASH FLOW"
            For L = 2 To dtViewTbl.Columns.Count - 1
                If L = 2 Then
                    drOpning.Item(L) = dblOpeningBlnc
                    dblTincm = IIf(IsDBNull(dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(L).ColumnName & ")", "pType='11'")), 0, dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(L).ColumnName & ")", "pType='11'"))
                    dblTexpense = IIf(IsDBNull(dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(L).ColumnName & ")", "pType='22'")), 0, dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(L).ColumnName & ")", "pType='22'"))
                    drCashFlow.Item(L) = dblOpeningBlnc + (dblTincm - dblTexpense)
                Else
                    dblTincm = IIf(IsDBNull(dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(L - 1).ColumnName & ")", "pType='11'")), 0, dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(L - 1).ColumnName & ")", "pType='11'"))
                    dblTexpense = IIf(IsDBNull(dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(L - 1).ColumnName & ")", "pType='22'")), 0, dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(L - 1).ColumnName & ")", "pType='22'"))
                    dblOpeningBlnc = dblOpeningBlnc + (dblTincm - dblTexpense)
                    drOpning.Item(L) = dblOpeningBlnc
                    '=====================================
                    dblTincm = IIf(IsDBNull(dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(L).ColumnName & ")", "pType='11'")), 0, dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(L).ColumnName & ")", "pType='11'"))
                    dblTexpense = IIf(IsDBNull(dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(L).ColumnName & ")", "pType='22'")), 0, dtViewTbl.Compute("Sum(" & dtViewTbl.Columns(L).ColumnName & ")", "pType='22'"))
                    drCashFlow.Item(L) = dblOpeningBlnc + (dblTincm - dblTexpense)
                End If
               
            Next
            dtViewTbl.Rows.Add(drOpning)
            dtViewTbl.Rows.Add(drCashFlow)

            Dim dataView As New DataView(dtViewTbl)
            dataView.Sort = "pType Asc"
            dtTemp = dataView.ToTable

        Catch ex As Exception
            MISReportFx.Status = MISReports.enumStatus.ErrorInProcessing
            MISReportFx.ProcessMessage = ex.Message
            Exit Sub
        End Try

        If dtTemp.Rows.Count < 1 Then
            MISReportFx.Status = MISReports.enumStatus.NoData
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================

        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------

        ' -- Generate Report --------------------------------------------
        GenerateCashFlowReport(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

    End Sub
#Region "Compute Opening Balance of company"
    Private Function ClcComp() As Double
        Dim strSQl, strParam, MonthID As String
        Dim tbl As DataTable
        Dim dbl1, dbl2, dbl3 As Double
        dbl1 = 0 : dbl2 = 0 : dbl3 = 0
        Dim Ddate, Dscmp, Dscmp2 As DataSet
        If Trim(arrParamString(26)) = "01" Then
            MonthID = "12"
        Else
            MonthID = arrParamString(26)
        End If
        strSQl = "Select Sum(vPaid) NetSale,CompanyID from InvoiceHdr " & _
              " where PayDt between (Select fromDate from FinancialYear where pRowId='" & Trim(arrParamString(24)) & "') and " & _
              " (Select top 1 Date from MothWiseDate((Select (Case When Datepart(mm,FromDate)<" & CInt(MonthID) & " then convert(varchar(10), " & _
              " Datepart(yyyy,fromDate),103)+'-'+'" & CInt(MonthID) - 1 & "'+'-'+'01' Else convert(varchar(10),Datepart(yyyy,Todate),103)+'-'+'" & CInt(MonthID) - 1 & "'+'-'+'01' end) " & _
              " from FinancialYear where pRowId='" & Trim(arrParamString(24)) & "')) order by Date Desc) " & _
              "and CompanyID='" & Trim(arrParamString(23)) & "' Group by CompanyID"


        'strSQl = "Select pRowID,FinYearId,NetSale,NetExpense  from (Select vwFYear.pRowID,FinYearID,MOnths,FromDate,ToDate " & _
        '      " ,NetSale,(CmpExp+Agent1+Agent2+Agent3+Agent4+Agent5) as NetExpense " & _
        '      " from dbo.MonthWiseFin vwFYear Inner Join FinancialYear fYear on fYear.pRowID=vwFYear.FinYearID " & _
        '      " where Months <" & CInt(arrParamString(26)) & " " & _
        '      " Union " & _
        '      " Select vwFYear.pRowID,FinYearID,MOnths,FromDate,ToDate " & _
        '      " ,NetSale,(CmpExp+Agent1+Agent2+Agent3+Agent4+Agent5) as NetExpense " & _
        '      " from dbo.MonthWiseFin vwFYear Inner Join FinancialYear fYear on fYear.pRowID=vwFYear.FinYearID " & _
        '      " where Months>=DatePart(mm,fromDate))tbl " & _
        '      " where FinYearId='" & Trim(arrParamString(24)) & "' and pRowID='" & Trim(arrParamString(23)) & "' order by convert(int,months) "
        Ddate = MISReportFx.CommonFxn.GetData(strSQl)
        strSQl = "Select Sum(NumVal1) NetExpeses from GenMst where genId='585' and dtVal1 between " & _
            " (Select fromDate from FinancialYear where pRowId='" & Trim(arrParamString(24)) & "') and " & _
            " (Select top 1 Date from MothWiseDate((Select (Case When Datepart(mm,FromDate)<" & CInt(MonthID) & " then " & _
            " convert(varchar(10),Datepart(yyyy,fromDate),103)+'-'+'" & CInt(MonthID) - 1 & "'+'-'+'01' Else convert(varchar(10),Datepart(yyyy,Todate),103)+'-'+'" & CInt(MonthID) - 1 & "'+'-'+'01' end) " & _
            " from FinancialYear where pRowId='" & Trim(arrParamString(24)) & "')) order by Date Desc) and chrVal3='" & Trim(arrParamString(23)) & "'"
        Dscmp = MISReportFx.CommonFxn.GetData(strSQl)
        Try
            dbl1 += IIf(Ddate Is Nothing, 0, IIf(IsDBNull(Ddate.Tables(0).Rows(0)("NetSale")), 0, Ddate.Tables(0).Rows(0)("NetSale")))
        Catch ex As Exception

        End Try

        dbl2 += IIf(Dscmp Is Nothing, 0, IIf(IsDBNull(Dscmp.Tables(0).Rows(0)("NetExpeses")), 0, Dscmp.Tables(0).Rows(0)("NetExpeses")))
        '------------------------Get Opning balance
        Dscmp2 = MISReportFx.CommonFxn.GetData("Select Isnull(max(numVal1),0) Amount from genMst where genId ='587'  and chrVal1='" & Trim(arrParamString(23)) & "' and chrVal2='" & Trim(arrParamString(24)) & "'")
        If Dscmp2 Is Nothing Then
            dbl3 = 0
        Else
            dbl3 = IIf(IsDBNull(Dscmp2.Tables(0).Rows(0)(0)), 0, Dscmp2.Tables(0).Rows(0)(0))
        End If
        '-----------------------------------------
        ClcComp = (dbl1 - dbl2) + dbl3
        Return ClcComp
    End Function
    Private Function ClcAgent() As Double
        Dim strSQl, strParam, MonthID As String
        Dim tbl As DataTable
        Dim dbl1, dbl2, dbl3 As Double
        dbl1 = 0 : dbl2 = 0 : dbl3 = 0
        Dim Ddate, Dscmp, Dscmp2 As DataSet
        If Trim(arrParamString(26)) = "01" Then
            MonthID = "12"
        Else
            MonthID = arrParamString(26)
        End If
        strSQl = "Select Sum(NumVal1) NetGet from GenMst where genId='585' and dtVal1 between " & _
            " (Select fromDate from FinancialYear where pRowId='" & Trim(arrParamString(24)) & "') and " & _
            " (Select top 1 Date from MothWiseDate((Select (Case When Datepart(mm,FromDate)<" & CInt(MonthID) & " then " & _
            " convert(varchar(10),Datepart(yyyy,fromDate),103)+'-'+'" & CInt(MonthID) - 1 & "'+'-'+'01' Else convert(varchar(10),Datepart(yyyy,Todate),103)+'-'+'" & CInt(MonthID) - 1 & "'+'-'+'01' end) " & _
            " from FinancialYear where pRowId='" & Trim(arrParamString(24)) & "')) order by Date Desc) and chrVal3='" & Trim(arrParamString(23)) & "'"


        'strSQl = "Select pRowID,FinYearId,NetSale,NetExpense  from (Select vwFYear.pRowID,FinYearID,MOnths,FromDate,ToDate " & _
        '      " ,NetSale,(CmpExp+Agent1+Agent2+Agent3+Agent4+Agent5) as NetExpense " & _
        '      " from dbo.MonthWiseFin vwFYear Inner Join FinancialYear fYear on fYear.pRowID=vwFYear.FinYearID " & _
        '      " where Months <" & CInt(arrParamString(26)) & " " & _
        '      " Union " & _
        '      " Select vwFYear.pRowID,FinYearID,MOnths,FromDate,ToDate " & _
        '      " ,NetSale,(CmpExp+Agent1+Agent2+Agent3+Agent4+Agent5) as NetExpense " & _
        '      " from dbo.MonthWiseFin vwFYear Inner Join FinancialYear fYear on fYear.pRowID=vwFYear.FinYearID " & _
        '      " where Months>=DatePart(mm,fromDate))tbl " & _
        '      " where FinYearId='" & Trim(arrParamString(24)) & "' and pRowID='" & Trim(arrParamString(23)) & "' order by convert(int,months) "
        Ddate = MISReportFx.CommonFxn.GetData(strSQl)
        strSQl = "Select Sum(NumVal1) NetExpeses from GenMst where genId='585' and dtVal1 between " & _
            " (Select fromDate from FinancialYear where pRowId='" & Trim(arrParamString(24)) & "') and " & _
            " (Select top 1 Date from MothWiseDate((Select (Case When Datepart(mm,FromDate)<" & CInt(MonthID) & " then " & _
            " convert(varchar(10),Datepart(yyyy,fromDate),103)+'-'+'" & CInt(MonthID) - 1 & "'+'-'+'01' Else convert(varchar(10),Datepart(yyyy,Todate),103)+'-'+'" & CInt(MonthID) - 1 & "'+'-'+'01' end) " & _
            " from FinancialYear where pRowId='" & Trim(arrParamString(24)) & "')) order by Date Desc) and chrVal2='" & Trim(arrParamString(23)) & "'"
        Dscmp = MISReportFx.CommonFxn.GetData(strSQl)

        dbl1 += IIf(Ddate Is Nothing, 0, IIf(IsDBNull(Ddate.Tables(0).Rows(0)("NetGet")), 0, Ddate.Tables(0).Rows(0)("NetGet")))
        dbl2 += IIf(Dscmp Is Nothing, 0, IIf(IsDBNull(Dscmp.Tables(0).Rows(0)("NetExpeses")), 0, Dscmp.Tables(0).Rows(0)("NetExpeses")))
        '------------------------Get Opning balance
        Dscmp2 = MISReportFx.CommonFxn.GetData("Select Isnull(max(numVal1),0) Amount from genMst where genId ='588'  and chrVal1='" & Trim(arrParamString(23)) & "' and chrVal2='" & Trim(arrParamString(24)) & "'")
        If Dscmp2 Is Nothing Then
            dbl3 = 0
        Else
            dbl3 = IIf(IsDBNull(Dscmp2.Tables(0).Rows(0)(0)), 0, Dscmp2.Tables(0).Rows(0)(0))
        End If
        '-----------------------------------------
        ClcAgent = (dbl1 - dbl2) + dbl3
        Return ClcAgent
    End Function
#End Region
#Region " Generate Report "
    Private Sub GenerateCashFlowReport(ByVal intMode As Integer)
        Dim sPOID, strAnchor As String

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table width='100%'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='" & dtTemp.Columns.Count & "' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        FormatReportColumn(intMode)


    End Sub

    Private Function GetAnchorString(ByVal ReplaceStringValue As String, Optional ByVal Periodic As Boolean = True, Optional ByVal Detail As Boolean = False) As String
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "7" & Chr(34) & ", " _
             & Chr(34) & "MIS_CashReq" & Chr(34) & ", " _
             & Chr(34) & "403015000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region

#Region " Generate Report Detailed"

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading, strValue, strCaptionID As String
        Dim dtSome1, dtSome2 As Date



        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        'Heading
        MISReportFx.PutValue(intMode, "<tr>")

        For Each column As DataColumn In dtTemp.Columns
            If Trim(column.ColumnName) = "pType" Then Continue For
            MISReportFx.PutValue(intMode, "<td width='2%'  align=center valign=middle class='silver BorderLeftSilver BorderTopSilver BorderRightSilver BorderBottom questext2 Bold'>&nbsp; " & column.ColumnName & "&nbsp;</td>")
        Next
        MISReportFx.PutValue(intMode, "</tr>")

        '' iNITIAL Capital
        For i = 0 To dtTemp.Rows.Count - 1
            If Trim(dtTemp.Rows(i).Item("pType")) <> "00" Then Continue For
            MISReportFx.PutValue(intMode, "<tr class='lightsilver'>")

            For j = 0 To dtTemp.Columns.Count - 1
                If j < 1 Then Continue For
                If j = 1 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;" & dtTemp.Rows(i).Item(j) & "&nbsp;</td>")
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class=' BorderRight BorderTop questext2 Bold'>&nbsp;" & Math.Round(dtTemp.Rows(i).Item(j), 2) & "&nbsp;</td>")
                End If

            Next

            MISReportFx.PutValue(intMode, "</tr>")
        Next




        '' income
        For i = 0 To dtTemp.Rows.Count - 1
            If Trim(dtTemp.Rows(i).Item("pType")) <> "11" Then Continue For
            MISReportFx.PutValue(intMode, "<tr>")

            For j = 0 To dtTemp.Columns.Count - 1
                If j < 1 Then Continue For
                If j = 1 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class=' BorderRight BorderTop questext2'>&nbsp;" & dtTemp.Rows(i).Item(j) & "&nbsp;</td>")
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class=' BorderRight BorderTop questext2'>&nbsp;" & Math.Round(dtTemp.Rows(i).Item(j), 2) & "&nbsp;</td>")
                End If

            Next

            MISReportFx.PutValue(intMode, "</tr>")
        Next
        '' Total income
        For i = 0 To dtTemp.Rows.Count - 1
            If Trim(dtTemp.Rows(i).Item("pType")) <> "12" Then Continue For
            MISReportFx.PutValue(intMode, "<tr class='lightsilver'>")
            For j = 0 To dtTemp.Columns.Count - 1
                If j < 1 Then Continue For
                If j = 1 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class='BorderRight BorderTop BorderBottom questext2 Bold'>&nbsp;" & dtTemp.Rows(i).Item(j) & "&nbsp;</td>")
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class='BorderRight BorderTop BorderBottom questext2 Bold'>&nbsp;" & Math.Round(dtTemp.Rows(i).Item(j), 2) & "&nbsp;</td>")
                End If

            Next

            MISReportFx.PutValue(intMode, "</tr>")
        Next
        '' Expence
        For i = 0 To dtTemp.Rows.Count - 1
            If Trim(dtTemp.Rows(i).Item("pType")) <> "22" Then Continue For
            MISReportFx.PutValue(intMode, "<tr>")

            For j = 0 To dtTemp.Columns.Count - 1
                If j < 1 Then Continue For
                If j = 1 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class=' BorderRight BorderTop questext2'>&nbsp;" & dtTemp.Rows(i).Item(j) & "&nbsp;</td>")
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class=' BorderRight BorderTop questext2'>&nbsp;" & Math.Round(dtTemp.Rows(i).Item(j), 2) & "&nbsp;</td>")
                End If
            Next

            MISReportFx.PutValue(intMode, "</tr>")
        Next
        '' Total Expense
        For i = 0 To dtTemp.Rows.Count - 1
            If Trim(dtTemp.Rows(i).Item("pType")) <> "23" Then Continue For
            MISReportFx.PutValue(intMode, "<tr class='lightsilver'>")

            For j = 0 To dtTemp.Columns.Count - 1
                If j < 1 Then Continue For

                If j = 1 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class='BorderRight BorderTop BorderBottom questext2 Bold'>&nbsp;" & dtTemp.Rows(i).Item(j) & "&nbsp;</td>")
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class='BorderRight BorderTop BorderBottom questext2 Bold'>&nbsp;" & Math.Round(dtTemp.Rows(i).Item(j), 2) & "&nbsp;</td>")
                End If
            Next

            MISReportFx.PutValue(intMode, "</tr>")
        Next

        '' Cash Flow
        For i = 0 To dtTemp.Rows.Count - 1
            If Trim(dtTemp.Rows(i).Item("pType")) <> "33" Then Continue For
            MISReportFx.PutValue(intMode, "<tr class='lightsilver'>")

            For j = 0 To dtTemp.Columns.Count - 1
                If j < 1 Then Continue For

                If j = 1 Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class='BorderRight BorderTop BorderBottom questext2 Bold'>&nbsp;" & dtTemp.Rows(i).Item(j) & "&nbsp;</td>")
                Else
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='left' nowrap valign='top' class='BorderRight BorderTop BorderBottom questext2 Bold'>&nbsp;" & Math.Round(dtTemp.Rows(i).Item(j), 2) & "&nbsp;</td>")
                End If
            Next

            MISReportFx.PutValue(intMode, "</tr>")
        Next
        MISReportFx.PutValue(intMode, "</table>")

    End Sub
 
#End Region



End Class
