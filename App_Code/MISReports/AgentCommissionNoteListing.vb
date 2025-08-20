Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class AgentCommissionNoteListing
    Private MISReportFx As MISReports

    Private ds As DataSet
    Public CommonFxn As CommonLayer.Common
    Private arrParamString(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strReportCaption, strJoinON, strValue, strXValueSelIdx(2), strRowDataString As String
    Private dtCYStart, dtCYMonth, dtLYStart, dtLYMonth As Date
    'Private strFinYearID, strFinYearName, strCYYearStart, strCYMonthEnd,  As String
    Private strCYYearStart, strCYMonthStart, strCYMonthEnd, strLYYearStart, strLYMonthStart, strLYMonthEnd, strFromDate, strToDate, strPeriod, strAction, strCutomer, strAgent As String
    Private strDateField, ReportQuery, strQry, strBaseQry, strTemp, strAgentDrillFilterValue As String
    Private strCheckdrillReport As Boolean

    Dim intReportLevel As Int16

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        ' ---- Selection Criteria ------------------------------------
        strCheckdrillReport = False
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length = 1 Then
            strCheckdrillReport = True
            strAgentDrillFilterValue = arrParamString(0)
        End If
        If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
       
        strAction = arrParamString(27)
      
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

        ' -- Date Range ----------------------------------------------
        Select Case Val(arrParamString(24))
            Case 1 : strDateField = "POMIS.OrdBookDt"
            Case 2 : strDateField = "POItemHdr.ConfirmDelDt"
            Case 3 : strDateField = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
            Case 4 : strDateField = " ISNULL(POItemHdr.DeliveryDt,POItemHdr.ConfirmDelDt)"
            Case Else : strDateField = "POMIS.Dt"
        End Select
        ' ------------------------------------------------------------

        ' -- Set Row Data --------------------------------------------
        strJoinON = SetRowData()
        ' ------------------------------------------------------------
    End Sub
    Public Sub GenerateMISReport()

        Dim colFinYr As Collection
        MISReportFx.ProcessMessage = "Retrieving Data.."

        ' -- Generate Report --------------------------------------------
        If InStr("--6--8--10--", Val(MISReportFx.OpenMode)) < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        End If

        ' Region Wise Comparison
        If MISReportFx.RepID = "MISACNL01" Then

            If strAction = "0" Then
                GenerateAgentCommissionNoteDetails()
            Else
                GenerateAgentCommissionNoteSummary()
            End If


        End If



        ' -- Build Selection Criteria String -------------------------------
        If Val(MISReportFx.OpenMode) <> 10 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            strValue = BuildSelectionCriteriaMIS()
            MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        End If
        ' ---------------------------------------------------------------


    End Sub

#Region " Agent Commission Note Details"
    Public Sub GenerateAgentCommissionNoteDetails()
        ' ============== Fetch Data ======================================================================
        Dim Currency As String
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateAgentCommissionNoteDetailsValue()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Dim dtTemp As DataTable
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)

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
        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================
        If dtTemp.Rows.Count > 0 Then
            Currency = dtTemp.Rows(0)("Currency").ToString()
        End If
        ' -- Format Report ----------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' align='center' valign='top'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")


        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%'  align=left valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Agent</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%'  align=Left valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>PO No</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=left valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Invoice No</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%'  align=left valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Invoice Date</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%'  align=left valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Customer</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' align=left valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Description</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%'  align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Order Value</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Shipped Value</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%'  align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Comm(%)</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='25%'  align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Comm " & Currency & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%'  align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>ETD Date</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' ---------------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='9' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        Dim i, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strPOpRowID, strDrillAnchor, strAnchor, strAgent, strPONo, strInvoiceNo, strInvoiceDate, strCustomer, strDescription, strOrderValue, strShippedValue, strCommPer, strCommdeductAmount, strETDDate As String


        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0


        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strPOpRowID = dtTemp.Rows(i).Item("pRowID")
            blnGroup1Printed = False
            intT1Count = 0



            blnGroup2Printed = False
            intT2Count = 0
            'intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' ").Length

            While i < dtTemp.Rows.Count     ' Detail Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While

                strPONo = Trim(dtTemp.Rows(i).Item("PONO"))
                strInvoiceNo = Trim(dtTemp.Rows(i).Item("InvNo"))
                strInvoiceDate = Trim(dtTemp.Rows(i).Item("InvDt"))
                strCustomer = Trim(dtTemp.Rows(i).Item("Customer"))
                strDescription = Trim(dtTemp.Rows(i).Item("CustomerItemDescr"))
                strOrderValue = Trim(dtTemp.Rows(i).Item("OrderValue"))
                strShippedValue = Trim(dtTemp.Rows(i).Item("ShippedValue"))
                strCommPer = Trim(dtTemp.Rows(i).Item("CommisionPer"))
                strCommdeductAmount = Trim(dtTemp.Rows(i).Item("CommissionAmount"))
                strETDDate = Trim(dtTemp.Rows(i).Item("ETD"))
                strAgent = Trim(dtTemp.Rows(i).Item("Agent"))

                ' ---- Get Values into Variables ------------------------------------------


                ' ---- Print Group Header 1 -----------------------------------------------
                If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

                    strAnchor = GetAnchorStringMISDrillWITHPO("" & strPOpRowID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strAgent & "</a></td>")


                    strAnchor = GetAnchorStringMISDrillWITHPO("" & strPOpRowID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strPONo & "</a></td>")

                    strAnchor = GetAnchorStringMISDrillWITHPO("" & strPOpRowID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strInvoiceNo & "</a></td>")


                    strAnchor = GetAnchorStringMISDrillWITHPO("" & strPOpRowID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strInvoiceDate & "</a></td>")


                    strAnchor = GetAnchorStringMISDrillWITHPO("" & strPOpRowID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCustomer & "</a></td>")


                    strAnchor = GetAnchorStringMISDrillWITHPO("" & strPOpRowID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strDescription & "</a></td>")


                    strAnchor = GetAnchorStringMISDrillWITHPO("" & strPOpRowID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strOrderValue & "</a></td>")


                    strAnchor = GetAnchorStringMISDrillWITHPO("" & strPOpRowID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strShippedValue & "</a></td>")


                    strAnchor = GetAnchorStringMISDrillWITHPO("" & strPOpRowID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCommPer & "</a></td>")



                    strAnchor = GetAnchorStringMISDrillWITHPO("" & strPOpRowID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCommdeductAmount & "</a></td>")



                    strAnchor = GetAnchorStringMISDrillWITHPO("" & strPOpRowID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strETDDate & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    blnGroup1Printed = True
                End If
                '' -------------------------------------------------------------------------



                i += 1 : intT2Count += 1
            End While       ' Detail Loop

            intT1Count += 1
            ' -------------------------------------------------------------------------

        End While       ' Group Loop



        strDrillAnchor = GetAnchorStringMISDrillWITHPO("")

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084A", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        '-----------------------------------------------------------------------
    End Sub
    Private Function GetNearestDateAgent(ByVal strdate As String, Optional ByVal DtFormat As Int16 = 0) As String
        Dim mSep As String, anarray() As String
        Dim mDate As Int16, mMonth As Int16, mYear As Int16
        Dim somedate As Date

        If Len(Trim(strdate)) < 1 Then Return "Null"

        mSep = ""
        If (strdate.IndexOf("/") > 0) Then
            mSep = "/"
        ElseIf (strdate.IndexOf("-") > 0) Then
            mSep = "-"
        ElseIf (strdate.IndexOf(".") > 0) Then
            mSep = "."
        ElseIf (strdate.IndexOf(" ") > 0) Then
            mSep = " "
        End If
        anarray = strdate.Split(mSep)

        If anarray.Length < 3 Then ReDim Preserve anarray(3)

        If DtFormat < 1 Then
            If anarray.Length < 3 Then Return "Null"
            Try
                somedate = CDate(strdate)
            Catch
                DtFormat = 1
            End Try
        End If
        If DtFormat >= 1 Then

            Select Case (DtFormat)
                Case 5 ' mm/dd
                    mMonth = Val(anarray(0))
                    mDate = Val(anarray(1))
                    mYear = 2003
                Case 4 ' dd/mm
                    mDate = Val(anarray(0))
                    mMonth = Val(anarray(1))
                    mYear = 2003
                Case 3 ' mm/yyyy
                    mDate = 1
                    mMonth = Val(anarray(0))
                    mYear = Val(anarray(1))

                Case 2 ' mm/dd/yyyy
                    mMonth = Val(anarray(0))
                    mDate = Val(anarray(1))
                    mYear = Val(anarray(2))

                Case Else 'dd/mm/yyyy
                    mDate = Val(anarray(0))
                    mMonth = Val(anarray(1))
                    mYear = Val(anarray(2))
            End Select
            If mDate = 0 Or mMonth = 0 Or mYear = 0 Then Return "Null"

            somedate = DateSerial(mYear, mMonth, mDate)
        End If
        Return Format(somedate, "dd/MMM/yyyy")

    End Function
    Private Function GetStr2DateToSaveAgent(ByVal strdate As String, Optional ByVal iDtFormat As Int16 = 0) As String
        strdate = GetNearestDateAgent(strdate, iDtFormat)
        If strdate = "Null" Then
            GetStr2DateToSaveAgent = "Null"
        Else
            GetStr2DateToSaveAgent = "'" & strdate & "'"
        End If
    End Function

    Private Function GetMultiSelectionHelpAgent(ByVal sField As String, ByVal sSelectedValue As String, Optional ByVal sOuter As String = "") As String
        Dim sSQL As String
        If Trim(sField) = "" Or Trim(sSelectedValue) = "" Then Return ""

        sSQL = " And  " & sField & " "
        If InStr(Trim(LCase(sSelectedValue)), "null") > 0 Then
            sSQL &= " is null "
        Else : sSQL &= " in(" & Trim(sSelectedValue) & ") "
        End If

        If Trim(sOuter) <> "" Then sSQL = " And " & Replace(sOuter, "##WHERE##", sSQL)

        Return sSQL
    End Function

    Public Function GenerateAgentCommissionNoteDetailsValue() As String
        Dim i As Int16
        Dim strSQL, strSequel, strValue As String
        strSQL = ""
        strValue = ""
        Select Case Val(arrParamString(24))
            Case 1        ' Date of PO
                strValue = "Hdr.BuyerPODt"
            Case 2       ' Date of Invoice
                strValue = "InvHdr.InvDt"

            Case 19         ' Commission Note Date
                strValue = "InvHdr.CommissionDt"
            Case 21         ' FCR Date
                strValue = "InvHdr.FCRDate"
            Case 22         ' Payment Due
                strValue = "InvHdr.PaymentDueDt"
            Case 23         ' Doc Sent Due
                strValue = "InvHdr.DocSentDt"
            Case 24         ' Confirm Rec Date
                strValue = "InvHdr.DocRcptDt"
            Case 25         ' Payment Receipt Date
                strValue = "InvHdr.PayDt"
            Case Else       ' ALL
                ' DO Nothing
        End Select



        If Trim(strValue) <> "" Then
            strSQL &= " And " & strValue & " >= " & GetStr2DateToSaveAgent(arrParamString(2), 1) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & GetStr2DateToSaveAgent(arrParamString(3), 1) & ""
        End If

        strSQL &= GetMultiSelectionHelpAgent("( ISNULL(InvHdr.CustomerID,''))", arrParamString(81))
        strSQL &= GetMultiSelectionHelpAgent("( ISNULL(CACS.LiasionAgency,''))", arrParamString(90))

        ' -- Finalize Query --------------------------------------
        strSequel = " select ROW_NUMBER() OVER (ORDER BY (SELECT NEWID())) AS GroupID1,hdr.pRowID AS pRowID,Hdr.BuyerPONo AS PONO,REPLACE(CONVERT(CHAR(15), Hdr.BuyerPODt, 106),' ','-') as PODt,InvHdr.InvNo, " & _
                    "REPLACE(CONVERT(CHAR(15), InvHdr.InvDt, 106),' ','-') as InvDt,AssHEx.Name As Customer,AssHExAgent.Name as Agent," & _
                    "ItemHdr.CustomerItemDescr,InvPoDt1.NetValue as OrderValue,NetValue as ShippedValue,CACS.AgentSalesCommission CommisionPer," & _
                     "GenMst.Abbrv as Currency,REPLACE(CONVERT(CHAR(15), ItemHdr.ETD, 106),' ','-') as ETD,AgentdeducteAmount CommissionAmount" & _
                    " FROM  Calculate_AgentCommissionSetup (NOLOCK) CACS" & _
                    " INNER Join InvoiceHdr (NOLOCK) InvHdr ON CACS.InvoiceHdrId=InvHdr.pRowID" & _
                    " INNER Join InvoicePoDtl (NOLOCK) InvPoDt1 ON InvPoDt1.POItemHdrID=CACS.POItemID " & _
                    " INNER Join PoHdr (NOLOCK) Hdr ON CACS.POHdrID=Hdr.pRowID" & _
                    " INNER Join POItemHdr (NOLOCK) ItemHdr ON ItemHdr.pRowID=CACS.POItemID " & _
                    " INNER Join AssoHeaderEx (NOLOCK) AssHEx ON AssHEx.pRowID=InvHdr.CustomerID" & _
                    " INNER Join AssoHeaderEx (NOLOCK) AssHExAgent ON AssHExAgent.pRowID=CACS.LiasionAgency" & _
                    " INNER Join GenMst (NOLOCK) GenMst ON GenMst.pGenRowID=Hdr.CurrencyID" & _
                    " Where  1=1 " & strSQL & ""
        ' ---------------------------------------------------------------
        Return strSequel
    End Function

    Private Function GetAnchorStringMISDrillWITHPO(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = False)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String
        Dim prowid As String = ""
        If MISReportFx.OpenMode > 5 Then Return ""
        prowid = ReplaceStringValue
        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        CommonFxn = HttpContext.Current.Session("CommonFxn")
        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)

        ' ---- Initialize Values for Drill ----------------------------------------


        strAnchorString = "<a class='questions' href=" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/PO/poentry.aspx?OptionId=301015000&Mode=&pRowID=" & prowid & "&Param="",' target='_blank''>"

        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

#End Region


#Region " Agent Commission Note Summary"
    Public Sub GenerateAgentCommissionNoteSummary()
        ' ============== Fetch Data ======================================================================
        Dim Currency As String
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateAgentCommissionNoteSummaryValue()
        ' ---------------------------------------------------------------

        ' -- Execute Query ----------------------------------------------
        Dim dtTemp As DataTable
        Try
            ds = MISReportFx.CommonFxn.GetData(strQry)
            dtTemp = ds.Tables(0)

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
        ' -- Generate XML -----------------------------------------------
        If MISReportFx.OpenMode = 10 Then
            MISReportFx.MakeFileXML(MISReportFx.OpenMode, dtTemp)
            MISReportFx.Status = MISReports.enumStatus.Completed
            Exit Sub
        End If
        ' ---------------------------------------------------------------
        ' ================================================================================================
        
        ' -- Format Report ----------------------------------------------
        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td colspan='2' align='center' valign='top'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")


        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='30%'  align=left valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Agent</td>")
       
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%'  align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Total Order Value</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%' align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Total Shipped Value</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='20%'  align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Commission Due</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        ' ---------------------------------------------------------------

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='9' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        Dim i, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strPOpRowID, strDrillAnchor, strAnchor, strAgent, strOrderValue, strShippedValue, strCommdeductAmount, strETDDate As String


        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0


        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")

            blnGroup1Printed = False
            intT1Count = 0



            blnGroup2Printed = False
            intT2Count = 0
            'intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' ").Length

            While i < dtTemp.Rows.Count     ' Detail Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While

                
                strOrderValue = Trim(dtTemp.Rows(i).Item("TotalOrderValue"))
                strShippedValue = Trim(dtTemp.Rows(i).Item("TotalShippedValue"))

                strCommdeductAmount = Trim(dtTemp.Rows(i).Item("TotalDeducteCommissionAmount"))
              
                ' ---- Get Values into Variables ------------------------------------------


                ' ---- Print Group Header 1 -----------------------------------------------
                If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")


                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strGroupID1 & "</a></td>")


                   

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strOrderValue & "</a></td>")



                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strShippedValue & "</a></td>")



                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strCommdeductAmount & "</a></td>")


                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    blnGroup1Printed = True
                End If
                '' -------------------------------------------------------------------------



                i += 1 : intT2Count += 1
            End While       ' Detail Loop

            intT1Count += 1
            ' -------------------------------------------------------------------------

        End While       ' Group Loop



        strDrillAnchor = GetAnchorStringMISDrillWITHPO("")

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084A", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        '-----------------------------------------------------------------------
    End Sub
   
    Public Function GenerateAgentCommissionNoteSummaryValue() As String
        Dim i As Int16
        Dim strSQL, strSequel, strValue As String
        strSQL = ""
        strValue = ""
        Select Case Val(arrParamString(24))
            Case 1        ' Date of PO
                strValue = "Hdr.BuyerPODt"
            Case 2       ' Date of Invoice
                strValue = "InvHdr.InvDt"

            Case 19         ' Commission Note Date
                strValue = "InvHdr.CommissionDt"
            Case 21         ' FCR Date
                strValue = "InvHdr.FCRDate"
            Case 22         ' Payment Due
                strValue = "InvHdr.PaymentDueDt"
            Case 23         ' Doc Sent Due
                strValue = "InvHdr.DocSentDt"
            Case 24         ' Confirm Rec Date
                strValue = "InvHdr.DocRcptDt"
            Case 25         ' Payment Receipt Date
                strValue = "InvHdr.PayDt"
            Case Else       ' ALL
                ' DO Nothing
        End Select



        If Trim(strValue) <> "" Then
            strSQL &= " And " & strValue & " >= " & GetStr2DateToSaveAgent(arrParamString(2), 1) & " " & _
                    " And DateAdd(d, -1, " & strValue & ") < " & GetStr2DateToSaveAgent(arrParamString(3), 1) & ""
        End If

        strSQL &= GetMultiSelectionHelpAgent("( ISNULL(InvHdr.CustomerID,''))", arrParamString(81))
        strSQL &= GetMultiSelectionHelpAgent("( ISNULL(CACS.LiasionAgency,''))", arrParamString(90))

        ' -- Finalize Query --------------------------------------
        strSequel = " select AssHExAgent.Name as GroupID1,Sum(NetValue)as TotalOrderValue,Sum(NetValue) as TotalShippedValue,SUM(AgentdeducteAmount) AS TotalDeducteCommissionAmount " & _
                    " FROM  Calculate_AgentCommissionSetup (NOLOCK) CACS" & _
                    " INNER Join InvoiceHdr (NOLOCK) InvHdr ON CACS.InvoiceHdrId=InvHdr.pRowID" & _
                    " INNER Join InvoicePoDtl (NOLOCK) InvPoDt1 ON InvPoDt1.POItemHdrID=CACS.POItemID " & _
                    " INNER Join PoHdr (NOLOCK) Hdr ON CACS.POHdrID=Hdr.pRowID" & _
                    " INNER Join POItemHdr (NOLOCK) ItemHdr ON ItemHdr.pRowID=CACS.POItemID " & _
                    " INNER Join AssoHeaderEx (NOLOCK) AssHEx ON AssHEx.pRowID=InvHdr.CustomerID" & _
                    " INNER Join AssoHeaderEx (NOLOCK) AssHExAgent ON AssHExAgent.pRowID=CACS.LiasionAgency" & _
                    " INNER Join GenMst (NOLOCK) GenMst ON GenMst.pGenRowID=Hdr.CurrencyID" & _
                    " Where  1=1 " & strSQL & " group by AssHExAgent.Name"
        ' ---------------------------------------------------------------
        Return strSequel
    End Function

#End Region


#Region " Support Functions "
    Private Function SetRowData() As String
        Dim strSRJoinON As String
        Dim colXValue As Collection

        strSRJoinON = ""
        ' -- Check for duplicacy -------------------------------------------
        If Val(arrParamString(35)) = Val(arrParamString(34)) Or Val(arrParamString(35)) = Val(arrParamString(33)) Then arrParamString(35) = 0
        If Val(arrParamString(34)) = Val(arrParamString(33)) Then arrParamString(34) = 0
        ' ------------------------------------------------------------------

        ' -- Shift None Value ----------------------------------------------
        strXValueIdx(2) = Val(arrParamString(35))     ' 14
        strXValueIdx(1) = Val(arrParamString(34))     ' 13
        strXValueIdx(0) = Val(arrParamString(33))     ' 12

        If Val(strXValueIdx(1)) <= 0 Then
            strXValueIdx(1) = Val(strXValueIdx(0))
            strXValueIdx(0) = 0
        End If
        If Val(strXValueIdx(2)) <= 0 Then
            strXValueIdx(2) = Val(strXValueIdx(1))
            strXValueIdx(1) = Val(strXValueIdx(0))
            strXValueIdx(0) = 0
        End If
        ' ------------------------------------------------------------------

        ' ---- Determine Report Level --------------------------------------
        intReportLevel = 3
        If strXValueIdx(0) <= 0 Then intReportLevel -= 1
        If strXValueIdx(1) <= 0 Then intReportLevel -= 1
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(0)), Val(strXValueIdx(1)), Val(strXValueIdx(2)), 0)
        strXCaption(0) = Trim(colXValue.Item("XValueCaption"))
        strXValue(0) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(0) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        ' ------------------------------------------------------------------

        ' -- Work on XValue 2 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(1)), Val(strXValueIdx(0)), Val(strXValueIdx(2)), 1)
        strXCaption(1) = Trim(colXValue.Item("XValueCaption"))
        strXValue(1) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(1) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(0) = MISReportFx.GetXValueMapping(Val(strXValueIdx(0)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 3 ----------------------------------------------
        colXValue = MISReportFx.GetXValue(Val(strXValueIdx(2)), Val(strXValueIdx(0)), Val(strXValueIdx(1)), 2)
        strXCaption(2) = Trim(colXValue.Item("XValueCaption"))
        strXValue(2) = Trim(colXValue.Item("XValueDs"))
        strXValueIDs(2) = Trim(colXValue.Item("XValueID"))
        strSRJoinON &= Trim(colXValue.Item("JoinON")) & " "
        strXValueSelIdx(1) = MISReportFx.GetXValueMapping(Val(strXValueIdx(1)))
        ' ------------------------------------------------------------------

        ' -- Work on XValue 1 ----------------------------------------------
        strReportCaption = ""
        If Trim(strXCaption(0)) <> "" Then strReportCaption &= IIf(Trim(strReportCaption) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strReportCaption &= IIf(Trim(strReportCaption) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strReportCaption &= IIf(Trim(strReportCaption) = "", "", ", ") & Trim(strXCaption(2))
        strXValueSelIdx(2) = MISReportFx.GetXValueMapping(Val(strXValueIdx(2)))
        ' ------------------------------------------------------------------

        ' -- Make Row Data String ------------------------------------------
        strRowDataString = ""
        If Val(strXValueIdx(0)) > 0 Then strRowDataString &= "__" & strXValueIdx(0) & "__"
        If Val(strXValueIdx(1)) > 0 Then strRowDataString &= "__" & strXValueIdx(1) & "__"
        If Val(strXValueIdx(2)) > 0 Then strRowDataString &= "__" & strXValueIdx(2) & "__"
        ' ------------------------------------------------------------------
        Return strSRJoinON
    End Function
    Private Function BuildSelectionCriteriaMIS() As String
        Dim strSelCriteria As String

        strSelCriteria = MISReportFx.SelectionCriteriaFullText
        If Trim(MISReportFx.URepID) <> "" And Trim(MISReportFx.ReportFooter) <> "" Then
            strSelCriteria = MISReportFx.ReportFooter
        End If

        ' --- Handling Special Criteria, if any ------------------------
        If Trim(MISReportFx.URepID) = "" Then

        End If
        ' --------------------------------------------------------------
        If InStr("--6--8--10--", "-" & Format(Val(MISReportFx.OpenMode), "0") & "-") < 1 Then
            strSelCriteria = "<p class='question'>" & strSelCriteria & "</p>"
        End If

        'Return strSelCriteria
    End Function
   
#End Region




End Class
