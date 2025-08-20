Imports Microsoft.VisualBasic
Imports System.Web.Mail
Imports System.Web
Imports System.Web.Configuration

Public Class AgentCommissionSnapshot
    Private MISReportFx As MISReports
    Private ds As DataSet
    Public CommonFxn As CommonLayer.Common
    Private arrParamString(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strAgentDrillProductFilterValue(), strAgentDrillRegionFilterValue(), SessionFilterValue(), strReportCaption, strJoinON, strValue, strXValueSelIdx(2), strRowDataString As String
    Private dtCYStart, dtCYMonth, dtLYStart, dtLYMonth As Date
    'Private strFinYearID, strFinYearName, strCYYearStart, strCYMonthEnd,  As String
    Private strCYYearStart, strCYMonthStart, strCYMonthEnd, strLYYearStart, strLYMonthStart, strLYMonthEnd As String
    Private strDateField, ReportQuery, strQry, strBaseQry, strTemp, strAgentDrillFilterValue, strAgentDrillRegionValue, stringFilterValueAgentCommission, SessionstringFilterValueAgentCommission As String
    Private strCheckdrillReport, strProductReport, strCustomerReport As Boolean

    Dim intReportLevel As Int16

    Public Sub New(ByVal objMISRep As MISReports)
        MISReportFx = objMISRep

        ' ---- Selection Criteria ------------------------------------
        strCheckdrillReport = False
        strProductReport = False
        strAgentDrillFilterValue = ""
        strAgentDrillRegionValue = ""
        arrParamString = MISReportFx.SelectionCriteria.Split("|")
        If arrParamString.Length = 2 Then
            strCheckdrillReport = True
            If arrParamString(0).Contains("R") = True Then
                strProductReport = True
                strAgentDrillRegionFilterValue = arrParamString(0).Split("~")
                If arrParamString.Length = 2 Then
                    SessionFilterValue = arrParamString(1).Split("~")
                    If SessionFilterValue.Length > 0 Then
                        stringFilterValueAgentCommission = SessionFilterValue(1)
                    End If
                End If

                If strAgentDrillRegionFilterValue.Length > 0 Then
                    strAgentDrillRegionValue = strAgentDrillRegionFilterValue(1)
                End If
            Else
                'strCustomerReport = True
                'strAgentDrillProductFilterValue = arrParamString(0).Split("~")
                'If strAgentDrillProductFilterValue.Length > 0 Then
                '    strAgentDrillFilterValue = strAgentDrillProductFilterValue(1)
                'End If
            End If

        End If

        If arrParamString(0).Contains("P") = True Then
            strProductReport = False
            strCustomerReport = True
            strAgentDrillProductFilterValue = arrParamString(0).Split("~")
            If arrParamString.Length = 2 Then
                SessionFilterValue = arrParamString(1).Split("~")
                If SessionFilterValue.Length > 0 Then
                    stringFilterValueAgentCommission = SessionFilterValue(1)
                End If
               
            End If
            If strAgentDrillProductFilterValue.Length > 0 Then
                strAgentDrillFilterValue = strAgentDrillProductFilterValue(1)
            End If
        End If

        If arrParamString.Length > 2 Then
            stringFilterValueAgentCommission = arrParamString(22)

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
        If MISReportFx.RepID = "MIS885" Then

            If stringFilterValueAgentCommission = 1 Then
                If strCheckdrillReport <> True Then
                    GenerateRegionWise()
                Else
                    If strProductReport <> False Then
                        GenerateRegionProductWise(strAgentDrillRegionValue)
                    Else
                        GenerateAgentCommissionPending(strAgentDrillFilterValue)
                    End If
                End If
            Else
                If strCheckdrillReport <> True Then
                    GenerateCompletedRegionWise()
                Else
                    If strProductReport <> False Then
                        GenerateCompleteRegionProductWise(strAgentDrillRegionValue)
                    Else
                        GenerateCompleteAgentCommissionPending(strAgentDrillFilterValue)
                    End If

                End If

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

#Region " Agent Commission Set "
    'PENDING
    Public Sub GenerateRegionWise()
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateRegionWisevalue()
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
        If MISReportFx.RepID = "MIS885" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='9' align=left valign=middle class=''>Region~Product~Customer</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Region</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Total Agent</td>")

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
        Dim strGroupID1, strGroupName1, strDrillAnchor, strAnchor, strPRowId, strAnchor1, strGroupString As String


        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            blnGroup1Printed = False
            intT1Count = 0

            blnGroup2Printed = False
            intT2Count = 0
            intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' ").Length

            While i < dtTemp.Rows.Count     ' Detail Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While
                strPRowId = dtTemp.Rows(i).Item("pGenRowID").ToString()
                strGroupName1 = dtTemp.Rows(i).Item("GroupName1").ToString()
                blnGroup1Printed = False
                ' ---- Get Values into Variables ------------------------------------------


                ' ---- Print Group Header 1 -----------------------------------------------
                If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")

                    strAnchor = GetAnchorStringMISRegion("" & strPRowId, stringFilterValueAgentCommission, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strGroupID1 & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    blnGroup1Printed = True
                End If
                '' -------------------------------------------------------------------------
                i += 1 : intT2Count += 1
            End While       ' Detail Loop

            intT1Count += 1
            ' -------------------------------------------------------------------------

        End While       ' Group Loop

        'strDrillAnchor = GetAnchorStringMISRegion("")

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084A", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        '-----------------------------------------------------------------------
    End Sub

    Public Function GenerateRegionWisevalue() As String
        Dim i As Int16
        Dim strSQL, strSequel As String



        ' -- Finalize Query --------------------------------------
        'strSequel = " Select COUNT( GM.pGenRowID )GroupID1,ISNULL(GM.MainDescr,'') As GroupName1,pGenRowID  " & _
        '    " From POHdr POHdr " & _
        '    " Left Join POItemHdr Hdr    on POHdr.pRowID=Hdr.POID " & _
        '    " Left Join SetAgentandCommissionForPO ACSM On ACSM.POID = Hdr.POID " & _
        '    " Left Join AssoHeader Agent on Agent.pRowID=POHdr.CustomerID " & _
        '    " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
        '     " Left Join GENMST GM On GM.pGenRowID = Cust.CountryID " & _
        '    " Where   GM.GENID='185' and Hdr.CommissionAgentPage=0 group by pGenRowID,GM.MainDescr  "

       
        strSequel = " Select COUNT( GM.pGenRowID )GroupID1,ISNULL(GM.MainDescr,'') As GroupName1,pGenRowID  " & _
           " From POHdr POHdr " & _
           " Left Join POItemHdr Hdr    on POHdr.pRowID=Hdr.POID " & _
           " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
           " Left Join SetAgentandCommissionForPO ACSM On ACSM.POID = Hdr.POID " & _
           " Left Join AssoHeader Agent on Agent.pRowID=POHdr.CustomerID " & _
           " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
            " Left Join GENMST GM On GM.pGenRowID = Cust.CountryID " & _
           " Where   GM.GENID='185' and Hdr.CommissionAgentPage=0 and POHdr.BuyerPONo<>'' and  Itm.ItemDescr Is Not Null  and ACSM.recEnable IS NULL group by pGenRowID,GM.MainDescr  "


        ' ---------------------------------------------------------------
        Return strSequel
    End Function




    Public Sub GenerateRegionProductWise(strregionCode As String)
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateRegionProductWisevalue(strregionCode)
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
        If MISReportFx.RepID = "MIS885" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='9' align=left valign=middle class=''>Product~Customer</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If

      

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Item</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Total</td>")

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
        Dim strGroupID1, strGroupName1, strDrillAnchor, strAnchor, strPRowId, strAnchor1, strGroupString As String


        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            blnGroup1Printed = False
            intT1Count = 0



            blnGroup2Printed = False
            intT2Count = 0
            intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' ").Length

            While i < dtTemp.Rows.Count     ' Detail Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While
                strPRowId = dtTemp.Rows(i).Item("pGenRowID").ToString()
                strGroupName1 = dtTemp.Rows(i).Item("GroupName1").ToString()
                blnGroup1Printed = False
                ' ---- Get Values into Variables ------------------------------------------


                ' ---- Print Group Header 1 -----------------------------------------------
                If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")

                    strAnchor = GetAnchorStringMISProduct("" & strPRowId, stringFilterValueAgentCommission, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strGroupID1 & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    blnGroup1Printed = True
                End If
                '' -------------------------------------------------------------------------

                i += 1 : intT2Count += 1
            End While       ' Detail Loop
            intT1Count += 1
            ' -------------------------------------------------------------------------

        End While       ' Group Loop

        'strDrillAnchor = GetAnchorStringMISRegion("")

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084A", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        '-----------------------------------------------------------------------
    End Sub

    Public Function GenerateRegionProductWisevalue(stRCode As String) As String
        Dim i As Int16
        Dim strSQL, strSequel As String


        ' -- Finalize Query --------------------------------------
        
        strSequel = " Select COUNT(Itm.pRowID )GroupID1,ISNULL(Itm.ItemDescr,'') As GroupName1,POHdr.pRowID as pGenRowID " & _
           " From POHdr POHdr " & _
           " Left Join POItemHdr Hdr    on POHdr.pRowID=Hdr.POID " & _
            " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
           " Left Join SetAgentandCommissionForPO ACSM On ACSM.POID = Hdr.POID " & _
           " Left Join AssoHeader Agent on Agent.pRowID=POHdr.CustomerID " & _
           " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
            " Left Join GENMST GM On GM.pGenRowID = Cust.CountryID " & _
           " Where   Hdr.CommissionAgentPage=0 and Agent.CountryId='" & stRCode & "' and POHdr.pRowID IS NOT NULL and  Itm.ItemDescr Is Not Null group by Itm.ItemDescr,POHdr.pRowID "
        ' ---------------------------------------------------------------
        Return strSequel
    End Function


    Public Sub GenerateAgentCommissionPending(strPending As String)
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateAgentCommissionPendingValue(strPending)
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
        If MISReportFx.RepID = "MIS884" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='9' align=left valign=middle class=''>Set Agent Commission Snapshot</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='3%' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Sr.No.</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Po No.</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Customer Name</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Address</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>City</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>State</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Country</td>")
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
        Dim strGroupID1, strGroupName1, strSRNO, strDrillAnchor, strAnchor, strPRowId, strPOID, strCustomers, strAddress, strCity, strState, strZip, strCountry, strZone, strAnchor1, strGroupString As String


        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("pRowID")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("PONO"))
            blnGroup1Printed = False
            intT1Count = 0

            blnGroup2Printed = False
            intT2Count = 0
            intGroup3Count = dtTemp.Select("pRowID = '" & strGroupID1 & "' ").Length

            While i < dtTemp.Rows.Count     ' Detail Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("pRowID") Then Exit While
                strPRowId = dtTemp.Rows(i).Item("pRowID").ToString()
                strPOID = dtTemp.Rows(i).Item("POID").ToString()
                strSRNO = dtTemp.Rows(i).Item("SRNO").ToString()
                strGroupName1 = dtTemp.Rows(i).Item("PONO").ToString()
                strCustomers = dtTemp.Rows(i).Item("CustomerName").ToString()
                strAddress = Trim(dtTemp.Rows(i).Item("Address"))
                strCity = Trim(dtTemp.Rows(i).Item("City"))
                strState = Trim(dtTemp.Rows(i).Item("State"))

                strCountry = Trim(dtTemp.Rows(i).Item("Country"))

                blnGroup1Printed = False
                ' ---- Get Values into Variables ------------------------------------------


                ' ---- Print Group Header 1 -----------------------------------------------
                If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & Trim(strSRNO) & "</td>")

                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & strAnchor & strGroupName1 & "</td>")

                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCustomers & "</a></td>")

                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strAddress & "</a></td>")


                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCity & "</a></td>")


                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strState & "</a></td>")





                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCountry & "</a></td>")



                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    blnGroup1Printed = True
                End If
                '' -------------------------------------------------------------------------



                i += 1 : intT2Count += 1
            End While       ' Detail Loop

            intT1Count += 1
            ' -------------------------------------------------------------------------

        End While       ' Group Loop



        strDrillAnchor = GetAnchorStringMIS084("")

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084A", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        '-----------------------------------------------------------------------
    End Sub
    Public Function GenerateAgentCommissionPendingValue(strAgentDrillFilterValue As String) As String
        Dim i As Int16
        Dim strSQL, strSequel As String



        ' -- Finalize Query --------------------------------------
        'strSequel = "select  ROW_NUMBER() OVER (ORDER BY (SELECT 1)) AS SRNO,Hdr.pRowID,Hdr.POID,ISNULL(POHdr.BuyerPONo,'') As PONO, ISNULL(POHdr.CustomerID,'') As CustomerID,ISNULL(Cust.DisplayName,'') As CustomerName,ISNULL(Cust.Address,'') As Address,ISNULL(Cust.City,'') As City,ISNULL(Cust.State,'') As State,ISNULL(GM.MainDescr,'') As Country " & _
        '    "From POHdr POHdr" & _
        '    " Left Join POItemHdr Hdr    on POHdr.pRowID=Hdr.POID  " & _
        '     "Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
        '      " Left Join SetAgentandCommissionForPO ACSM On ACSM.POID = Hdr.POID  " & _
        '       " Left Join AssoHeader Agent on Agent.pRowID=POHdr.CustomerID" & _
        '        " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID" & _
        '         " Left Join GENMST GM On GM.pGenRowID = Cust.CountryID" & _
        '         " Where Hdr.CommissionAgentPage=0 and itm.pRowID='" & strAgentDrillFilterValue & "'"

        strSequel = "select  ROW_NUMBER() OVER (ORDER BY (SELECT 1)) AS SRNO,Hdr.pRowID,Hdr.POID,ISNULL(POHdr.BuyerPONo,'') As PONO, ISNULL(POHdr.CustomerID,'') As CustomerID,ISNULL(Cust.DisplayName,'') As CustomerName,ISNULL(Cust.Address,'') As Address,ISNULL(Cust.City,'') As City,ISNULL(Cust.State,'') As State,ISNULL(GM.MainDescr,'') As Country " & _
           "From POHdr POHdr" & _
           " Left Join POItemHdr Hdr    on POHdr.pRowID=Hdr.POID  " & _
            "Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
             " Left Join SetAgentandCommissionForPO ACSM On ACSM.POID = Hdr.POID  " & _
              " Left Join AssoHeader Agent on Agent.pRowID=POHdr.CustomerID" & _
               " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID" & _
                " Left Join GENMST GM On GM.pGenRowID = Cust.CountryID" & _
                " Where Hdr.CommissionAgentPage=0 and POHdr.pRowID='" & strAgentDrillFilterValue & "'"

        ' ---------------------------------------------------------------
        Return strSequel
    End Function
    Private Function GetAnchorStringMIS088(ByVal ReplaceStringValue As String, ByVal POID As String, Optional ByVal Detail As Boolean = False)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String
        Dim prowid As String = ""
        If MISReportFx.OpenMode > 5 Then Return ""
        prowid = ReplaceStringValue
        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        '' ---- Replace Values -----------------------------------------------------
        'ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
        '    & "0~MIS884|24~0|25~1|26~|27~|28~|29~1|30~0" _
        '    & "|31~" & Val(arrParamString(27)) _
        '    & "|38~" & IIf(Detail, 7, 0)
        '' -------------------------------------------------------------------------

        '' ---- Replace Values -----------------------------------------------------
        'strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        '' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        'strAnchorString = "<a class='questions' href='/BuyerEaseV2/PO/Agentpoentry.aspx?OptionID=301015000&mode=&POID=" & POID & "&DtlID=" & ReplaceStringValue & "&ItemID=','_blank'>"
        'strAnchorString = "<a class='questions' href='/BuyerEaseV2/PO/Agentpoentry.aspx?OptionID=301015000&mode=&POID=" & POID & "&DtlID=" & ReplaceStringValue & "&pRowID=" & strAgentDrillFilterValue & "&ItemID=','_blank'>"
        strAnchorString = "<a class='questions' href='/BuyerEase/PO/Agentpoentry.aspx?OptionID=301015000&mode=&POID=" & POID & "&DtlID=" & ReplaceStringValue & "&pRowID=" & POID & "&ItemID=','_blank'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function




    Private Function GetAnchorStringMISRegion(ByVal ReplaceStringValue As String, ByVal FilterValueAgentCommission As String, Optional ByVal Detail As Boolean = False)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String
        Dim prowid As String = ""
        If MISReportFx.OpenMode > 5 Then Return ""
        prowid = ReplaceStringValue
        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
            & "0~MIS885|24~0|25~1|26~|27~|28~|29~1|30~0" _
            & "|31~" & Val(arrParamString(27)) _
            & "|38~" & IIf(Detail, 7, 0)

      
        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "7" & Chr(34) & ", " _
             & Chr(34) & "MIS885" & Chr(34) & ", " _
             & Chr(34) & "301041000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace("R~" + prowid + "|FI~" + FilterValueAgentCommission, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function



    Private Function GetAnchorStringMISProduct(ByVal ReplaceStringValue As String, ByVal FilterValueAgentCommission As String, Optional ByVal Detail As Boolean = False)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String
        Dim prowid As String = ""
        If MISReportFx.OpenMode > 5 Then Return ""
        prowid = ReplaceStringValue
        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
            & "0~MIS885|24~0|25~1|26~|27~|28~|29~1|30~0" _
            & "|31~" & Val(arrParamString(27)) _
            & "|38~" & IIf(Detail, 7, 0)
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "7" & Chr(34) & ", " _
             & Chr(34) & "MIS885" & Chr(34) & ", " _
             & Chr(34) & "301041000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace("P~" + prowid + "|FI~" + FilterValueAgentCommission, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function

    'END
    'Complete
    Public Sub GenerateCompletedRegionWise()
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateCompletedRegionWisevalue()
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
        If MISReportFx.RepID = "MIS885" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='9' align=left valign=middle class=''>Region~Product~Customer</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Region</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Total Agent</td>")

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
        Dim strGroupID1, strGroupName1, strDrillAnchor, strAnchor, strPRowId, strAnchor1, strGroupString As String


        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            blnGroup1Printed = False
            intT1Count = 0



            blnGroup2Printed = False
            intT2Count = 0
            intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' ").Length

            While i < dtTemp.Rows.Count     ' Detail Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While
                strPRowId = dtTemp.Rows(i).Item("pGenRowID").ToString()
                strGroupName1 = dtTemp.Rows(i).Item("GroupName1").ToString()
                blnGroup1Printed = False
                ' ---- Get Values into Variables ------------------------------------------


                ' ---- Print Group Header 1 -----------------------------------------------
                If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")

                    strAnchor = GetAnchorStringMISRegion("" & strPRowId, stringFilterValueAgentCommission, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strGroupID1 & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    blnGroup1Printed = True
                End If
                '' -------------------------------------------------------------------------



                i += 1 : intT2Count += 1
            End While       ' Detail Loop

            intT1Count += 1
            ' -------------------------------------------------------------------------

        End While       ' Group Loop



        'strDrillAnchor = GetAnchorStringMISRegion("")

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084A", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        '-----------------------------------------------------------------------
    End Sub

    Public Function GenerateCompletedRegionWisevalue() As String
        Dim i As Int16
        Dim strSQL, strSequel As String



        ' -- Finalize Query --------------------------------------
        strSequel = " Select COUNT( GM.pGenRowID )GroupID1,ISNULL(GM.MainDescr,'') As GroupName1,pGenRowID  " & _
            " From POHdr POHdr " & _
            " Left Join POItemHdr Hdr    on POHdr.pRowID=Hdr.POID " & _
            " inner Join SetAgentandCommissionForPO ACSM On ACSM.POID = Hdr.POID " & _
            " Left Join AssoHeader Agent on Agent.pRowID=POHdr.CustomerID " & _
            " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
             " Left Join GENMST GM On GM.pGenRowID = Cust.CountryID " & _
            " Where   GM.GENID='185' and Hdr.CommissionAgentPage=0 group by pGenRowID,GM.MainDescr  "
        ' ---------------------------------------------------------------
        Return strSequel
    End Function



    Public Sub GenerateCompleteRegionProductWise(strregionCode As String)
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateCompleteRegionProductWisevalue(strregionCode)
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
        If MISReportFx.RepID = "MIS885" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='9' align=left valign=middle class=''>Product~Customer</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If


        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='40%' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Item</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Total</td>")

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
        Dim strGroupID1, strGroupName1, strDrillAnchor, strAnchor, strPRowId, strAnchor1, strGroupString As String


        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            blnGroup1Printed = False
            intT1Count = 0



            blnGroup2Printed = False
            intT2Count = 0
            intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' ").Length

            While i < dtTemp.Rows.Count     ' Detail Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While
                strPRowId = dtTemp.Rows(i).Item("pGenRowID").ToString()
                strGroupName1 = dtTemp.Rows(i).Item("GroupName1").ToString()
                blnGroup1Printed = False
                ' ---- Get Values into Variables ------------------------------------------


                ' ---- Print Group Header 1 -----------------------------------------------
                If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & Trim(strGroupName1) & "</td>")

                    strAnchor = GetAnchorStringMISProduct("" & strPRowId, stringFilterValueAgentCommission, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strGroupID1 & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    blnGroup1Printed = True
                End If
                '' -------------------------------------------------------------------------

                i += 1 : intT2Count += 1
            End While       ' Detail Loop

            intT1Count += 1
            ' -------------------------------------------------------------------------

        End While       ' Group Loop



        'strDrillAnchor = GetAnchorStringMISRegion("")

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084A", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        '-----------------------------------------------------------------------
    End Sub

    Public Function GenerateCompleteRegionProductWisevalue(stRCode As String) As String
        Dim i As Int16
        Dim strSQL, strSequel As String


        ' -- Finalize Query --------------------------------------
        strSequel = " Select COUNT(Itm.pRowID )GroupID1,ISNULL(Itm.ItemDescr,'') As GroupName1,Itm.pRowID as pGenRowID " & _
            " From POHdr POHdr " & _
            " Left Join POItemHdr Hdr    on POHdr.pRowID=Hdr.POID " & _
             " Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
            " inner Join SetAgentandCommissionForPO ACSM On ACSM.POID = Hdr.POID " & _
            " Left Join AssoHeader Agent on Agent.pRowID=POHdr.CustomerID " & _
            " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
             " Left Join GENMST GM On GM.pGenRowID = Cust.CountryID " & _
            " Where   Hdr.CommissionAgentPage=0 and Agent.CountryId='" & stRCode & "' and itm.pRowID IS NOT NULL group by Itm.ItemDescr,Itm.pRowID "
        ' ---------------------------------------------------------------
        Return strSequel
    End Function



    Public Sub GenerateCompleteAgentCommissionPending(strPending As String)
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateCompleteAgentCommissionPendingValue(strPending)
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
        If MISReportFx.RepID = "MIS884" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='9' align=left valign=middle class=''>Set Agent Commission Snapshot</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='3%' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Sr.No.</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Po No.</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Customer Name</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Address</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>City</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>State</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Country</td>")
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
        Dim strGroupID1, strGroupName1, strSRNO, strDrillAnchor, strAnchor, strPRowId, strPOID, strCustomers, strAddress, strCity, strState, strZip, strCountry, strZone, strAnchor1, strGroupString As String


        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("pRowID")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("PONO"))
            blnGroup1Printed = False
            intT1Count = 0

            blnGroup2Printed = False
            intT2Count = 0
            intGroup3Count = dtTemp.Select("pRowID = '" & strGroupID1 & "' ").Length

            While i < dtTemp.Rows.Count     ' Detail Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("pRowID") Then Exit While
                strPRowId = dtTemp.Rows(i).Item("pRowID").ToString()
                strPOID = dtTemp.Rows(i).Item("POID").ToString()
                strSRNO = dtTemp.Rows(i).Item("SRNO").ToString()
                strGroupName1 = dtTemp.Rows(i).Item("PONO").ToString()
                strCustomers = dtTemp.Rows(i).Item("CustomerName").ToString()
                strAddress = Trim(dtTemp.Rows(i).Item("Address"))
                strCity = Trim(dtTemp.Rows(i).Item("City"))
                strState = Trim(dtTemp.Rows(i).Item("State"))

                strCountry = Trim(dtTemp.Rows(i).Item("Country"))

                blnGroup1Printed = False
                ' ---- Get Values into Variables ------------------------------------------


                ' ---- Print Group Header 1 -----------------------------------------------
                If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & Trim(strSRNO) & "</td>")

                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & strAnchor & strGroupName1 & "</td>")

                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCustomers & "</a></td>")

                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strAddress & "</a></td>")


                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCity & "</a></td>")


                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strState & "</a></td>")





                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCountry & "</a></td>")



                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    blnGroup1Printed = True
                End If
                '' -------------------------------------------------------------------------



                i += 1 : intT2Count += 1
            End While       ' Detail Loop

            intT1Count += 1
            ' -------------------------------------------------------------------------

        End While       ' Group Loop



        strDrillAnchor = GetAnchorStringMIS084("")

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084A", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        '-----------------------------------------------------------------------
    End Sub
    Public Function GenerateCompleteAgentCommissionPendingValue(strAgentDrillFilterValue As String) As String
        Dim i As Int16
        Dim strSQL, strSequel As String



        ' -- Finalize Query --------------------------------------
        strSequel = "select  ROW_NUMBER() OVER (ORDER BY (SELECT 1)) AS SRNO,Hdr.pRowID,Hdr.POID,ISNULL(POHdr.BuyerPONo,'') As PONO, ISNULL(POHdr.CustomerID,'') As CustomerID,ISNULL(Cust.DisplayName,'') As CustomerName,ISNULL(Cust.Address,'') As Address,ISNULL(Cust.City,'') As City,ISNULL(Cust.State,'') As State,ISNULL(GM.MainDescr,'') As Country " & _
            "From POHdr POHdr" & _
            " Left Join POItemHdr Hdr    on POHdr.pRowID=Hdr.POID  " & _
             "Left Join ItemMst Itm On Itm.pRowID = Hdr.ItemID " & _
              " inner Join SetAgentandCommissionForPO ACSM On ACSM.POID = Hdr.POID  " & _
               " Left Join AssoHeader Agent on Agent.pRowID=POHdr.CustomerID" & _
                " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID" & _
                 " Left Join GENMST GM On GM.pGenRowID = Cust.CountryID" & _
                 " Where Hdr.CommissionAgentPage=0 and itm.pRowID='" & strAgentDrillFilterValue & "'"
        ' ---------------------------------------------------------------
        Return strSequel
    End Function
    'END

#End Region


#Region " Agent Drill Report "
    Public Sub GenerateAgentCommissionCompleted()
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateAgentCommissionCompletedValue()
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
        If MISReportFx.RepID = "MIS884" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='9' align=left valign=middle class=''>Set Agent Commission Snapshot</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='3%' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Sr.No.</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' colspan='3' align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Po No.</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Customer Name</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Address</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>City</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>State</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Country</td>")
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
        Dim strGroupID1, strGroupName1, strPOID, strSRNO, strDrillAnchor, strAnchor, strPRowId, strCustomers, strAddress, strCity, strState, strZip, strCountry, strZone, strAnchor1, strGroupString As String


        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("pRowID")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("PONO"))
            blnGroup1Printed = False
            intT1Count = 0



            blnGroup2Printed = False
            intT2Count = 0
            intGroup3Count = dtTemp.Select("pRowID = '" & strGroupID1 & "' ").Length

            While i < dtTemp.Rows.Count     ' Detail Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("pRowID") Then Exit While
                strPRowId = dtTemp.Rows(i).Item("pRowID").ToString()
                strPOID = dtTemp.Rows(i).Item("POID").ToString()
                strSRNO = dtTemp.Rows(i).Item("SRNO").ToString()
                strGroupName1 = dtTemp.Rows(i).Item("PONO").ToString()
                strCustomers = dtTemp.Rows(i).Item("CustomerName").ToString()
                strAddress = Trim(dtTemp.Rows(i).Item("Address"))
                strCity = Trim(dtTemp.Rows(i).Item("City"))
                strState = Trim(dtTemp.Rows(i).Item("State"))

                strCountry = Trim(dtTemp.Rows(i).Item("Country"))

                blnGroup1Printed = False
                ' ---- Get Values into Variables ------------------------------------------


                ' ---- Print Group Header 1 -----------------------------------------------
                If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & Trim(strSRNO) & "</td>")


                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='3' align='left' valign='top' class='GroupBorderLeft BorderRight BorderTopSilver questions Bold'>" & strAnchor & strGroupName1 & "</td>")

                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCustomers & "</a></td>")

                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strAddress & "</a></td>")


                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCity & "</a></td>")


                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strState & "</a></td>")





                    strAnchor = GetAnchorStringMIS088(strPRowId, strPOID, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=left valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCountry & "</a></td>")



                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    blnGroup1Printed = True
                End If
                '' -------------------------------------------------------------------------



                i += 1 : intT2Count += 1
            End While       ' Detail Loop

            intT1Count += 1
            ' -------------------------------------------------------------------------

        End While       ' Group Loop



        strDrillAnchor = GetAnchorStringMIS084("")

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084A", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        '-----------------------------------------------------------------------
    End Sub
    Public Function GenerateAgentCommissionCompletedValue() As String
        Dim i As Int16
        Dim strSQL, strSequel As String



        ' -- Finalize Query --------------------------------------
        strSequel = "select   ROW_NUMBER() OVER (ORDER BY (SELECT 1)) AS SRNO,Hdr.pRowID,Hdr.POID,ISNULL(POHdr.BuyerPONo,'') As PONO, ISNULL(POHdr.CustomerID,'') As CustomerID,ISNULL(Cust.DisplayName,'') As CustomerName,ISNULL(Cust.Address,'') As Address,ISNULL(Cust.City,'') As City,ISNULL(Cust.State,'') As State,ISNULL(GM.MainDescr,'') As Country " & _
            "From POHdr POHdr " & _
            " Left Join POItemHdr Hdr    on POHdr.pRowID=Hdr.POID  " & _
             " Left Join AssoHeader Agent on Agent.pRowID=POHdr.AgentID   " & _
              " Left Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID   " & _
               " Left Join GENMST GM On GM.pGenRowID = Cust.CountryID  " & _
            " Where Hdr.CommissionAgentPage<>0 "
        ' ---------------------------------------------------------------
        Return strSequel
    End Function
    Private Function GetAnchorStringMISDrill088(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = False)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String
        Dim prowid As String = ""
        If MISReportFx.OpenMode > 5 Then Return ""
        prowid = ReplaceStringValue
        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
            & "0~MIS884|24~0|25~1|26~|27~|28~|29~1|30~0" _
            & "|31~" & Val(arrParamString(27)) _
            & "|38~" & IIf(Detail, 7, 0)
        ' -------------------------------------------------------------------------
        CommonFxn = HttpContext.Current.Session("CommonFxn")
        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='/Buyerease/Master/AssociateMaster/AssoEntry.aspx?GenTypeID=10&OptionId=301052000&AssociateTypeID=21&AssoType=21&AssoID=DEL0001525&Mode=2&Param=1','_blank'>"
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

        ' Return strSelCriteria
    End Function
    Private Function GetAnchorStringMIS084(ByVal ReplaceStringValue As String)
        Dim strAnchorString, strDrillParamInfo, strDrillParamText, strDrillFullText As String

        If MISReportFx.OpenMode > 5 Then Return ""

        ' ---- Initialize Values for Drill ----------------------------------------
        strDrillParamInfo = "" : strDrillParamText = "" : strDrillFullText = ""
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        If Val(strXValueIdx(0)) < 1 And Val(strXValueIdx(1)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~" & strXValueIdx(2) & "|34~$$NEXTLEVEL$$"
        ElseIf Val(strXValueIdx(0)) < 1 Then
            ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") _
                & "33~" & strXValueIdx(1) & "|34~" & strXValueIdx(2) & "|35~$$NEXTLEVEL$$"
        Else
            Return ""
        End If
        ReplaceStringValue &= IIf(Trim(ReplaceStringValue) = "", "", "|") & "0~" & MISReportFx.RepID
        ' -------------------------------------------------------------------------

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "0" & Chr(34) & ", " _
             & Chr(34) & MISReportFx.RepID & Chr(34) & ", " _
             & Chr(34) & MISReportFx.OptionID & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamInfo, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
#End Region




End Class
