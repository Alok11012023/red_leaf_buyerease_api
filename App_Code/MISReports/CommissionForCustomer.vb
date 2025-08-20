Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class CommissionForCustomer
    Private MISReportFx As MISReports
    Private dtTemp As DataTable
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
        If MISReportFx.RepID = "MISCCL01" Then

            GenerateAgentCommissionNoteDetails()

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

        ' -- Generate Report --------------------------------------------
        ReportGenerateBussinessSummary(MISReportFx.OpenMode)
        ' ---------------------------------------------------------------

        ' -- Build Selection Criteria String -------------------------------
        strValue = BuildSelectionCriteriaMIS()
        MISReportFx.PutValue(MISReportFx.OpenMode, strValue)
        ' ------------------------------------------------------------------

       
    End Sub

    Public Sub FormatReportColumn(ByVal intMode As Integer)
        Dim strColumnHeading As String
        Dim Currency As String
        strColumnHeading = ""
        If Trim(strXCaption(0)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(0))
        If Trim(strXCaption(1)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(1))
        If Trim(strXCaption(2)) <> "" Then strColumnHeading &= IIf(Trim(strColumnHeading) = "", "", ", ") & Trim(strXCaption(2))
        If dtTemp.Rows.Count > 0 Then
            Currency = dtTemp.Rows(0)("Currency").ToString()
        End If
        MISReportFx.PutValue(intMode, "<table cellspacing='0' cellpadding='2' border='0' width='100%'>")
        MISReportFx.PutValue(intMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%'  align=left valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Invoice Date</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%'  align=Left valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Commission Invoice #</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=left valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Agent Name</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%'  align=left valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>At Home Agent #</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%'  align=left valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>At Home PO #</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=left valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Vendor Name</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%'  align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>At Home Vendor #</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%'align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>PO Cost " & Currency & "</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Commission Amount " & Currency & " </td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%'  align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Container #</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%'  align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Container Sailing Date</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='8%'  align=right valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>FCR Date</td>")

        MISReportFx.PutValue(intMode, "</tr>")
    End Sub
    Private Sub ReportGenerateBussinessSummary(ByVal intMode As Integer)
        Dim i, j, k, intT1Count, intT2Count, intGroup3Count As Integer
        Dim strGroupID1, strGroupName1, strGroupID2, strGroupName2, strGroupID3, strGroupName3, strValue, strDrillAnchor, strAnchor, strGroupString, strRaisedAgent, strPONo, strDebitNoteNo, strDebitNoteDate, strVendor, strVendorCode, strAgentCode, strContainerVesseelDate, strContainerNo, strFCRDate As String

        Dim dblGTotalOrderValue, dblTotalCommissionAmount, dblCommissionvalue, dblOrderValue As Double
        Dim blnGroup1Printed, blnGroup2Printed As Boolean
        '----------------------------------------------------------

        FormatReportColumn(intMode)

        ' ---- If No Data ---------------------------------------------------------
        If dtTemp.Rows.Count < 1 Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</table>")
            Exit Sub
        End If
        ' -------------------------------------------------------------------------

        i = 0 : j = 0 : dblGTotalOrderValue = 0 : dblTotalCommissionAmount = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")

            strGroupID2 = "" : strGroupName2 = "" : blnGroup1Printed = False
            intT1Count = 0


            While i < dtTemp.Rows.Count     ' Detail Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While


                ' ---- Get Values into Variables ------------------------------------------
                strDebitNoteDate = Trim(dtTemp.Rows(i).Item("Debit_Note_date"))
                strDebitNoteNo = Trim(dtTemp.Rows(i).Item("DEBIT_NOTE_NO"))
                strRaisedAgent = Trim(dtTemp.Rows(i).Item("Raised_To"))
                strAgentCode = Trim(dtTemp.Rows(i).Item("AgentCode"))
                strPONo = Trim(dtTemp.Rows(i).Item("PO_NO"))


                strVendor = Trim(dtTemp.Rows(i).Item("Party_"))
                strVendorCode = Trim(dtTemp.Rows(i).Item("VendorCode"))

                dblOrderValue = Trim(dtTemp.Rows(i).Item("POCOST"))
                dblCommissionvalue = Trim(dtTemp.Rows(i).Item("TOTALCOMMISSIONCOST"))

                strContainerNo = Trim(dtTemp.Rows(i).Item("Container_No"))
                strContainerVesseelDate = Trim(dtTemp.Rows(i).Item("Vessel_Sailed_out"))
                strFCRDate = Trim(dtTemp.Rows(i).Item("FCR_DATE"))
                If strFCRDate.ToString() = "01-01-1900" Then
                    strFCRDate = ""
                End If
                ' -------------------------------------------------------------------------
                dblGTotalOrderValue += Trim(dtTemp.Rows(i).Item("POCOST"))
                dblTotalCommissionAmount += Trim(dtTemp.Rows(i).Item("TOTALCOMMISSIONCOST"))
                ' ---- Print Details ------------------------------------------------------

                MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strDebitNoteDate & "</a></td>")



                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strDebitNoteNo & "</a></td>")


                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strRaisedAgent & "</a></td>")



                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAgentCode & "</a></td>")



                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='5%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strPONo & "</a></td>")



                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='15%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strVendor & "</a></td>")



                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strVendorCode & "</a></td>")



                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & dblOrderValue.ToString("0.00") & "</a></td>")



                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & dblCommissionvalue.ToString("0.00") & "</a></td>")


                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strContainerNo & "</a></td>")


                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strContainerVesseelDate & "</a></td>")




                MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strFCRDate & "</a></td>")
                MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                ' -------------------------------------------------------------------------

                i += 1 : intT2Count += 1
            End While       ' Detail Loop
            ' ---- Print Group 2 Footer - Totals --------------------------------------



            intT1Count += 1
            ' -------------------------------------------------------------------------

            ' ---- Print Group 1 Footer - Totals --------------------------------------

            ' -------------------------------------------------------------------------
        End While       ' Group Loop


        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='silver'>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='7' width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & strDrillAnchor & "Grand Total</a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td  width='40%' align='right' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & dblGTotalOrderValue.ToString("0.00") & " </a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td  width='40%' align='right' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'>" & dblTotalCommissionAmount.ToString("0.00") & " </a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td  width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'></a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td  width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'></a>&nbsp;</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td  width='40%' align='left' valign='top' class='BorderLeftSilver BorderTopSilver BorderBottomSilver BorderRightWhite questions Bold'> </a>&nbsp;</td>")


        MISReportFx.PutValue(MISReportFx.OpenMode, "</tr></table><br /><br /><br />")
        ' -------------------------------------------------------------------------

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
    Private Function PadZeros(ByVal Key As String, Optional ByVal PrefixLength As Integer = 2, Optional ByVal DesiredLength As Integer = 10) As String
        PadZeros = Left(Key, PrefixLength) & Right(Replace(Space(DesiredLength), " ", "0") & Mid(Key, PrefixLength + 1), DesiredLength - PrefixLength)
    End Function

    Public Function GenerateAgentCommissionNoteDetailsValue() As String
        Dim i As Int16
        'Dim strSQL, strSequel, strValue As String
        'strSQL = ""
        'strValue = ""
        'Select Case Val(arrParamString(24))
        '    Case 1        ' Date of PO
        '        strValue = "Hdr.BuyerPODt"
        '    Case 2       ' Date of Invoice
        '        strValue = "InvHdr.InvDt"

        '    Case 19         ' Commission Note Date
        '        strValue = "InvHdr.CommissionDt"
        '    Case 21         ' FCR Date
        '        strValue = "InvHdr.FCRDate"
        '    Case 22         ' Payment Due
        '        strValue = "InvHdr.PaymentDueDt"
        '    Case 23         ' Doc Sent Due
        '        strValue = "InvHdr.DocSentDt"
        '    Case 24         ' Confirm Rec Date
        '        strValue = "InvHdr.DocRcptDt"
        '    Case 25         ' Payment Receipt Date
        '        strValue = "InvHdr.PayDt"
        '    Case Else       ' ALL
        '        ' DO Nothing
        'End Select



        'If Trim(strValue) <> "" Then
        '    strSQL &= " And " & strValue & " >= " & GetStr2DateToSaveAgent(arrParamString(2), 1) & " " & _
        '            " And DateAdd(d, -1, " & strValue & ") < " & GetStr2DateToSaveAgent(arrParamString(3), 1) & ""
        'End If

        'strSQL &= GetMultiSelectionHelpAgent("( ISNULL(InvHdr.CustomerID,''))", arrParamString(81))
        'strSQL &= GetMultiSelectionHelpAgent("( ISNULL(CACS.LiasionAgency,''))", arrParamString(90))

        '' -- Finalize Query --------------------------------------
        'strSequel = " select ROW_NUMBER() OVER (ORDER BY (SELECT NEWID())) AS GroupID1,hdr.pRowID AS pRowID,Hdr.BuyerPONo AS PONO,REPLACE(CONVERT(CHAR(15), Hdr.BuyerPODt, 106),' ','-') as PODt,InvHdr.InvNo, " & _
        '            "REPLACE(CONVERT(CHAR(15), InvHdr.InvDt, 106),' ','-') as InvDt,AssHEx.Name As Customer,AssHExAgent.Name as Agent," & _
        '            "ItemHdr.CustomerItemDescr,InvPoDt1.NetValue as OrderValue,NetValue as ShippedValue,CACS.AgentSalesCommission CommisionPer," & _
        '             "GenMst.Abbrv as Currency,REPLACE(CONVERT(CHAR(15), ItemHdr.ETD, 106),' ','-') as ETD,AgentdeducteAmount CommissionAmount" & _
        '            " FROM  Calculate_AgentCommissionSetup (NOLOCK) CACS" & _
        '            " LEFT Join InvoiceHdr (NOLOCK) InvHdr ON CACS.InvoiceHdrId=InvHdr.pRowID" & _
        '            " LEFT Join InvoicePoDtl (NOLOCK) InvPoDt1 ON CACS.InvoiceHdrId=InvPoDt1.InvHdrID" & _
        '            " LEFT Join PoHdr (NOLOCK) Hdr ON CACS.POHdrID=Hdr.pRowID" & _
        '            " LEFT Join POItemHdr (NOLOCK) ItemHdr ON ItemHdr.pRowID=InvPoDt1.POItemHdrID" & _
        '            " LEFT Join AssoHeaderEx (NOLOCK) AssHEx ON AssHEx.pRowID=InvHdr.CustomerID" & _
        '            " LEFT Join AssoHeaderEx (NOLOCK) AssHExAgent ON AssHExAgent.pRowID=CACS.LiasionAgency" & _
        '            " LEFT Join GenMst (NOLOCK) GenMst ON GenMst.pGenRowID=Hdr.CurrencyID" & _
        '            " Where  1=1 " & strSQL & ""
        '' ---------------------------------------------------------------
        'Return strSequel




        Dim strSql, strValue As String
        Dim bShowPOItemDetails As Boolean
        Dim TaxStatus As Boolean = False


        ' '" isnull( (SELECT (case when (B.qty=0 OR b.Qty IS null) THEN 0 ELSE b.Qty end)/(case when (B.PPKQty=0 OR b.PPKQty IS null) THEN 1 ELSE b.PPKQty end)  FROM POHdr A,POItemHdr B WHERE a.pRowID =b.POID  AND a.BuyerPONo IN (PODtl.Buyer_PONo)),0) Pre_Pack_Qty, " & _
        strSql = " Select distinct " & strValue & "ISNULL(DNHdr.DNNo,'') As Debit_Note_No,  " & _
           " /*ISNULL ((SELECT DISTINCT TOP 1 ((case when (B.PPKQty=0 OR b.PPKQty IS null) THEN 0 ELSE b.qty end)/ (case when (B.PPKQty=0 OR b.PPKQty IS null) THEN 1 ELSE b.PPKQty end)) FROM POHdr A,POItemHdr B WHERE a.pRowID =b.POID  AND a.pRowID IN (PODtl.POHdrID)),0) Pre_Pack_Qty,*/" & _
            " ISNULL(DNHdr.DNDt,'') As Debit_Note_Date, " & _
            " ISNULL(AssoCompany.DisplayName, ' ') As Raised_To,isnull(AssoCompany.Abbrv,'') as AgentCode, " & _
            " ISNULL(gdCurr.MainDescr,'') AS CURRENCY, " & _
             " " & _
            " Party_ = ISNULL(AH.DisplayName,'') ,ISNULL(AH.Abbrv,'') As VendorCode ," & _
             " " & _
            " ISNULL(iHdr.InvNo,'') As Invoice_Number, iHdr.InvDt As Date_of_Invoice, " & _
            " " & _
            "    convert(varchar(10),ISNULL(VH.ActETD,''),105) As Vessel_Sailed_out,dbo.GetContainerStringFromInvoice(dn.InvHdrID) As Container_No, " & _
             " convert(varchar(10),ISNULL(iHdr.FCRDate,''),105) As FCR_Date, "



        strSql &= " isnull(POHdr.BuyerPONO,'') AS PO_NO,isnull(POHdr.BuyerPONO,'') AS GroupID1,SUM(iDtl.NetValue) AS POCOST,SUM(iDtl.NetValue)*((cast(POItemHdr.CommissionCustomerPage as decimal(18,2))*18)/100 + POItemHdr.CommissionCustomerPage)/100  AS TOTALCOMMISSIONCOST,Isnull(VTax.TaxFormulaValue,0) As TaxFormulaValue " & _
            " From DNHdr " & _
            " Inner Join sysData22 sys on sys.GenID='31' And sys.MainID='10' And sys.SubID = DNHdr.AssociateTypeID " & _
            " Inner Join AssoHeader Asso On Asso.pRowID = DNHdr.AssoID " & _
            " Inner Join AssoHeader AssoCompany On AssoCompany.pRowID = DNHdr.CompanyID " & _
            " Left Join AssoContact AssoBuy On AssoBuy.pRowID = DNHdr.AssoContactID " & _
            " Left Join AssoDepartment aDept On aDept.pRowID = DNHdr.DepartmentID " & _
            " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
            " Left Join GenMst gdCurr on gdCurr.pGenRowID = DNHdr.CurrencyID " & _
            " Left Join UserMaster umAdd On umAdd.pUserID = DNHdr.recAddUser " & _
            " Left Join UserMaster umRec On umRec.pUserID = DNHdr.recUser " & _
            " " & _
            " Left Join DNDtl on DNDtl.DNHdrID = DNHdr.pRowID " & _
            " Left Join DNInvoiceDtl dn on DNHdr.AssociateTypeID = dn.AssociateTypeID " & _
            "           And DNHdr.AssoID = dn.AssoID And DNDtl.InvHdrID = dn.InvHdrID " & _
            " Left Join InvoiceHdr iHdr on iHdr.pRowID=DNDtl.InvHdrID " & _
             " Inner Join InvoicePODtl iDtl On iDtl.InvHdrID = iHdr.pRowID " & _
              " Left Join CommisionNoteTaxCalculation VTax on VTax.InvoiceHdrID=DNDtl.InvHdrID " & _
            " Inner Join POItemHdr on POItemHdr.pRowID = iDtl.POItemHdrID " & _
            " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID  " & _
            " Left Join VesselAwbDtl vAWB on Vawb.pRowID=iHdr.AwbNo " & _
            " Left Join VesselHeader VH on VH.pRowID=Vawb.VesselHdrID " & _
            " Left Join AssoHeader AH on AH.pRowID=dn.AssoId2 " & _
            " Left Join SubTeamHeader umLR on umLR.pRowID=iHdr.LRID " & _
            " Left Join GenMst gdInvCurr on gdInvCurr.pGenRowID=dn.CurrencyID "
        ' Beacuse If Buyer Column Not Select then Show Error 13May15(DK)
        'If bShowPOItemDetails Then 
        'ALOK
        'strSql &= " Left Join DNPOItemDtl PODtl on PODtl.InvHdrID = iHdr.pRowID " & _
        '" Left Join GenMst gdPOContainer on gdPOContainer.pGenRowID = PODtl.ContainerID "

        'END COMENT
        'End If

        strSql &= " Where 1=1 "

        'If ContactType > 0 Then
        '    strSql &= " And Convert(int,DNHdr.AssociateTypeID) = " & ContactType & " " & _
        '        " And DNHdr.AssoID = '" & ContactID & "' "
        '    If Trim(AssoContactID) <> "" Then strSql &= " And DNHdr.AssoContactID = '" & Trim(AssoContactID) & "' "
        'End If
        ' ==============================================================================================

        ' == Advance Search ============================================================================
        ' -- Period ----------------------------------------------
        strValue = ""
        If InStr("__1__2__98__99__", "_" & Format(Val(arrParamString(24)), "0") & "_") > 0 Then
            ' 1 - Debit Note Date; 2 - Debit Note Due Date; 98 - Date of Modified; 99 - Date of Creation
            strValue = IIf(Val(arrParamString(24)) = 99, "DNHdr.recAddDt", IIf(Val(arrParamString(24)) = 98, "DNHdr.recDt", IIf(Val(arrParamString(24)) = 2, "ISNULL(DNHdr.DNDueDt,DNHdr.DNDt)", "DNHdr.DNDt")))

        ElseIf Val(arrParamString(24)) > 10 And Val(arrParamString(24)) < 40 Then
            If Val(arrParamString(24)) > 30 Then            ' 32 - FCR Date; 33 - Payment Due Date; 34 - Document Sent Date; 35 - Document Receiving Date; 36 - Payment Date
                strValue = IIf(Val(arrParamString(24)) = 36, "iHdr.PayDt", IIf(Val(arrParamString(24)) = 35, "iHdr.DocRcptDt", IIf(Val(arrParamString(24)) = 34, "iHdr.DocSentDt", IIf(Val(arrParamString(33)) = 33, "iHdr.PaymentDueDt", "iHdr.FCRDate"))))
            ElseIf Val(arrParamString(24)) > 20 Then        ' 21 - ETD; 22 - ETA; 23 - Sailed Out; 24 - In-store; 25 - AWB/BL Date
                strValue = IIf(Val(arrParamString(24)) = 25, "vAWB.AwbDate", IIf(Val(arrParamString(24)) = 24, "VH.ActETA", IIf(Val(arrParamString(24)) = 23, "VH.ActETD", IIf(Val(arrParamString(24)) = 22, "VH.ETA", "VH.ActETD"))))
            Else                                            ' 11 - Date of Invoice; 12 - Date of Good Received; 13 - Date of Document Received; 14 - Ex-factory Date
                strValue = IIf(Val(arrParamString(24)) = 14, "iHdr.ExFactoryDt", IIf(Val(arrParamString(24)) = 13, "iHdr.DcoumentRecDt", IIf(Val(arrParamString(24)) = 12, "iHdr.GoodRecDt", "iHdr.InvDt")))
            End If
        Else       ' ALL
            ' DO Nothing
        End If
        If Trim(strValue) <> "" Then
            strSql &= " And " & strValue & " >= " & GetStr2DateToSaveAgent(arrParamString(2), 1) & " " & _
                " And DateAdd(d, -1, " & strValue & ") < " & GetStr2DateToSaveAgent(arrParamString(3), 1) & " "
        End If
        ' -- End - Period ----------------------------------------

        ' -- Status ----------------------------------------------
        Select Case Val(arrParamString(26))
            Case 0                  ' 0 - Open or 20 - On Hold
                strSql &= " And DNHdr.Status in (0,20) "

            Case 20                  ' 20 - Hold
                strSql &= " And DNHdr.Status = 20 "

            Case 50                  ' 50 - Cancelled
                strSql &= " And DNHdr.Status = 50 "

            Case 65                  ' 65 - Closed
                strSql &= " And DNHdr.Status = 65 "

            Case Else       ' ALL
                ' DO Nothing
        End Select
        ' -- End - Status ----------------------------------------

        ' -- Search ----------------------------------------------
        strValue = Trim(arrParamString(47))
        If Trim(strValue) <> "" Then
            strSql &= " And ( DNHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or DNHdr.pRowID Like '%" & Replace(PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                " Or ISNULL(DNHdr.DNNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(DNHdr.DNRefNo,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(DNHdr.DNRemarks,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(Asso.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(sys.SubDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(GenDept.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(AssoBuy.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdCurr.Abbrv,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(gdCurr.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " Or ISNULL(umRec.UserName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                " ) "
        End If
        ' -- End - Search ----------------------------------------

        ' -- Selection Criteria ----------------------------------
        ' Customer; Buyer; Department; Customer Country

        strSql &= GetMultiSelectionHelpAgent("DNHdr.AssoID", Trim(arrParamString(81)), "Convert(int,DNHdr.AssociateTypeID) = 1 ##WHERE##")

        strSql &= GetMultiSelectionHelpAgent("DNHdr.AssoContactID", Trim(arrParamString(83)), "Convert(int,DNHdr.AssociateTypeID) = 1 ##WHERE##")
        strSql &= GetMultiSelectionHelpAgent("DNHdr.DepartmentID", Trim(arrParamString(84)), "Convert(int,DNHdr.AssociateTypeID) = 1 ##WHERE##")
        strSql &= GetMultiSelectionHelpAgent("aAddr.CountryID", Trim(arrParamString(85)), "Convert(int,DNHdr.AssociateTypeID) = 1 And DNHdr.AssoID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = DNHdr.AssoID And aAddr.AddrType = '01' ##WHERE## )")

        ' Vendor; Vendor Contact; Vendor Country; Vendor Zone
        strSql &= GetMultiSelectionHelpAgent("DNHdr.AssoID", Trim(arrParamString(82)), "Convert(int,DNHdr.AssociateTypeID) = 2 ##WHERE##")
        strSql &= GetMultiSelectionHelpAgent("DNHdr.AssoContactID", Trim(arrParamString(86)), "Convert(int,DNHdr.AssociateTypeID) = 2 ##WHERE##")
        strSql &= GetMultiSelectionHelpAgent("aAddr.CountryID", Trim(arrParamString(87)), "Convert(int,DNHdr.AssociateTypeID) = 2 And DNHdr.AssoID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = DNHdr.AssoID And aAddr.AddrType = '01' ##WHERE## )")
        strSql &= GetMultiSelectionHelpAgent("aAddr.ZoneID", Trim(arrParamString(88)), "Convert(int,DNHdr.AssociateTypeID) = 2 And DNHdr.AssoID in (Select aAddr.AssoID From AssoAddress aAddr " & _
            " Where aAddr.AssoID = DNHdr.AssoID And aAddr.AddrType = '01' ##WHERE## )")

        strSql &= GetMultiSelectionHelpAgent("DNHdr.CurrencyID", Trim(arrParamString(89)))
        ' -- End - Selection Criteria ----------------------------
        ' ==============================================================================================

        strSql = "Select " & _
              " tbl.* " & _
            " FROM (" & strSql & " group by POHdr.BuyerPONO,DNHdr.DNNo,DNHdr.DNDt,AssoCompany.DisplayName,AssoCompany.Abbrv,AH.Abbrv,gdCurr.MainDescr,AH.DisplayName,dn.AssoId2,iHdr.InvNo,iHdr.InvDt,VH.ActETD,iHdr.FCRDate,iHdr.InvContainerNo,iHdr.pRowID,POItemHdr.CommissionCustomerPage,dn.InvHdrID,VTax.TaxFormulaValue) tbl Where 1=1 "
        If Val(arrParamString(27)) > 0 Then     ' Payment Status
            Select Case Val(arrParamString(27))
                Case 1                  ' 1 - Payment Not Received
                    strSql &= " And (tbl._h_Received_Amount <= 0 And tbl._h_Received_Amount + tbl.Claims_Settled < tbl._h_Billed_Amount And tbl._h_Status < 50) "
                Case 2                  ' 2 - Part Payment Received
                    strSql &= " And (tbl._h_Received_Amount > 0 And tbl._h_Received_Amount + tbl.Claims_Settled < tbl._h_Billed_Amount And tbl._h_Status < 50)"
                Case 3                  ' 3 - Short Payment Received
                    strSql &= " And (tbl._h_Received_Amount > 0 And tbl._h_Received_Amount + tbl.Claims_Settled < tbl._h_Billed_Amount And tbl._h_Status >= 50)"
                Case 7                  ' 7 - Claims Settled
                    strSql &= " And (tbl.Claims_Settled > 0)"
                Case 9                  ' 9 - Full Payment Received
                    strSql &= " And (tbl._h_Received_Amount + tbl.Claims_Settled >= tbl._h_Billed_Amount OR (tbl._h_Received_Amount + tbl.Claims_Settled >= 0 And tbl._h_Status >= 50) )"
            End Select
        End If
        strSql &= " Order By GroupID1 Desc"
        Return strSql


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
