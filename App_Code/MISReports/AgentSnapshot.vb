Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class AgentSnapshot
    Private MISReportFx As MISReports
    Private ds As DataSet
    Public CommonFxn As CommonLayer.Common
    Private arrParamString(), arrMoreParamInfo(), strXCaption(2), strXValue(2), strXValueIDs(2), strXValueIdx(2), strReportCaption, strJoinON, strValue, strXValueSelIdx(2), strRowDataString As String
    Private dtCYStart, dtCYMonth, dtLYStart, dtLYMonth As Date
    'Private strFinYearID, strFinYearName, strCYYearStart, strCYMonthEnd,  As String
    Private strCYYearStart, strCYMonthStart, strCYMonthEnd, strLYYearStart, strLYMonthStart, strLYMonthEnd As String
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
        If MISReportFx.RepID = "MIS884" Then
            If strCheckdrillReport <> True Then
                GenerateRegionWise()
            Else
                GenerateDrillDownRegionWise()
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

#Region " Agent Report "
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
        If MISReportFx.RepID = "MIS884" Then
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr class='GroupHead'>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='9' align=left valign=middle class=''>Agent Snapshot</td>")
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

                    strAnchor = GetAnchorStringMIS088("" & strPRowId, False)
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



        strDrillAnchor = GetAnchorStringMIS084("")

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
        strSequel = " Select COUNT(distinct pGenRowID) GroupID1,GM.MainDescr as GroupName1,pGenRowID " & _
            " From AssoHeader AH " & _
            " INNER JOIN AssoAddress AA ON AH.pRowID=AA.AssoID " & _
            " INNER JOIN GENMST GM ON GM.pGenRowID=AA.CountryID " & _
            " Where AssociateTypeID='21' and GM.GENID='185' group by pGenRowID,GM.MainDescr "
        ' ---------------------------------------------------------------
        Return strSequel
    End Function
    Private Function GetAnchorStringMIS088(ByVal ReplaceStringValue As String, Optional ByVal Detail As Boolean = False)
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

        ' ---- Replace Values -----------------------------------------------------
        strDrillParamInfo = MISReportFx.GetParamString2Drill(ReplaceStringValue, strDrillParamText)
        ' -------------------------------------------------------------------------

        ' ---- Initialize Values for Drill ----------------------------------------
        strAnchorString = "<a class='questions' href='javascript:DrillDown(" & Chr(34) & "7" & Chr(34) & ", " _
             & Chr(34) & "MIS884" & Chr(34) & ", " _
             & Chr(34) & "301041000" & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(prowid, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillParamText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strDrillFullText, "#", "%23"), "&", "%26") & Chr(34) & ", " _
             & Chr(34) & Replace(Replace(strRowDataString, "#", "%23"), "&", "%26") & Chr(34) & ")'>"
        ' -------------------------------------------------------------------------

        Return strAnchorString
    End Function
   
#End Region




#Region " Agent Drill Report "
    Public Sub GenerateDrillDownRegionWise()
        ' ============== Fetch Data ======================================================================
        ' ---- Build Query ----------------------------------------------
        strQry = GenerateRegionWiseDrillvalue()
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
            MISReportFx.PutValue(MISReportFx.OpenMode, "<td colspan='9' align=left valign=middle class=''>Agent  Snapshot with Region: " & dtTemp.Rows(0)("CountryName") & "</td>")
            MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
        End If

        MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%'  align=center valign=middle class='silver GroupBorderLeft GroupBorderTop BorderRightWhite questions Bold'>Name</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Address</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>City</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>State</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Zip</td>")

        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Country</td>")
        MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' align=center valign=middle class='silver GroupBorderTop BorderRightWhite questions Bold'>Zone</td>")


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
        Dim strGroupID1, strGroupName1, strAddress, strCity, strState, strZip, strCountry, strZone, strDrillAnchor, strAnchor, strPRowId, strAnchor1, strGroupString As String


        Dim blnGroup1Printed, blnGroup2Printed As Boolean

        i = 0

        While i < dtTemp.Rows.Count             ' Group 1 Loop
            strGroupID1 = dtTemp.Rows(i).Item("pRowID")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("Name"))
            blnGroup1Printed = False
            intT1Count = 0



            blnGroup2Printed = False
            intT2Count = 0
            'intGroup3Count = dtTemp.Select("GroupID1 = '" & strGroupID1 & "' ").Length

            While i < dtTemp.Rows.Count     ' Detail Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("pRowID") Then Exit While
                strPRowId = dtTemp.Rows(i).Item("pRowID").ToString()
                strGroupName1 = Trim(dtTemp.Rows(i).Item("Name"))
                strAddress = Trim(dtTemp.Rows(i).Item("Address"))
                strCity = Trim(dtTemp.Rows(i).Item("City"))
                strState = Trim(dtTemp.Rows(i).Item("State"))
                strZip = Trim(dtTemp.Rows(i).Item("Zip"))
                strCountry = Trim(dtTemp.Rows(i).Item("CountryName"))
                strZone = Trim(dtTemp.Rows(i).Item("Zone"))
             
                ' ---- Get Values into Variables ------------------------------------------


                ' ---- Print Group Header 1 -----------------------------------------------
                If Trim(strGroupID1) <> "" And Not blnGroup1Printed Then
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<tr>")

                    strAnchor = GetAnchorStringMISDrill088("" & strPRowId, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strGroupName1 & "</a></td>")

                    strAnchor = GetAnchorStringMISDrill088("" & strPRowId, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strAddress & "</a></td>")


                    strAnchor = GetAnchorStringMISDrill088("" & strPRowId, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCity & "</a></td>")


                    strAnchor = GetAnchorStringMISDrill088("" & strPRowId, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strState & "</a></td>")


                    strAnchor = GetAnchorStringMISDrill088("" & strPRowId, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strZip & "</a></td>")


                    strAnchor = GetAnchorStringMISDrill088("" & strPRowId, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strCountry & "</a></td>")


                    strAnchor = GetAnchorStringMISDrill088("" & strPRowId, False)
                    MISReportFx.PutValue(MISReportFx.OpenMode, "<td width='10%' nowrap align=right valign='top' class='" & IIf(intReportLevel < 3 And intGroup3Count < 2, "BorderTopSilver", "BorderTop") & " BorderRight questions'>" & strAnchor & strZone & "</a></td>")

                    MISReportFx.PutValue(MISReportFx.OpenMode, "</tr>")
                    blnGroup1Printed = True
                End If
                '' -------------------------------------------------------------------------



                i += 1 : intT2Count += 1
            End While       ' Detail Loop

            intT1Count += 1
            ' -------------------------------------------------------------------------

        End While       ' Group Loop



        strDrillAnchor = GetAnchorStringMISDrill088("")

        ' ----- Create Graph ---------------------------------------------------
        If MISReportFx.blnDownloadGraph AndAlso MISReportFx.OpenMode > 5 Then ' for download only
            Dim chart As MISChart
            chart = New MISChart("MIS084A", dtTemp, arrParamString)
            MISReportFx.PutValue(MISReportFx.OpenMode, "<tr><td>" & chart.GetImageTag() & "</td></tr>")
        End If
        '-----------------------------------------------------------------------
    End Sub
    Public Function GenerateRegionWiseDrillvalue() As String
        Dim i As Int16
        Dim strSQL, strSequel As String



        ' -- Finalize Query --------------------------------------
        strSequel = " Select AssH.pRowID, AssH.DisplayName, AssH.Name, " & _
            "  ISNULL(AssoCategory.SubDescr,'') as AssoCategory, ISNULL(Address.Address,'') As Address, ISNULL(Address.City,'') As City,ISNULL(Address.Zip,'') As Zip, ISNULL(Address.State,'') As State, " & _
            " ISNULL(Address.CountryID,'') As CountryID, ISNULL(GM.MainDescr,'') As CountryName,  ISNULL(Address.ZoneID,'') As ZoneID, ISNULL(Zone.MainDescr,'') as Zone, ISNULL(Address.PhoneNo1,'') As PhoneNo1, ISNULL(Address.PhoneNo2,'') As PhoneNo2,  ISNULL(Address.PhoneNo3,'') As PhoneNo3, ISNULL(Address.Fax,'') As Fax " & _
             " From AssoHeaderEx AssH  " & _
            "  Left join GenMst AssoCategory On AssoCategory.GenID='305' And AssoCategory.pGenRowID=AssH.CategoryID        And AssoCategory.MainID = '01'  " & _
            " Left join GenMst Currency On Currency.GenID='180' and Currency.pGenRowID=AssH.CurrencyId " & _
            " Left join GenMst PriceTerm On PriceTerm.GenID='165' and PriceTerm.pGenRowID=AssH.PriceTermID  " & _
            "  Left join GenMst PayTerm On PayTerm.GenID='170' and PayTerm.pGenRowID=AssH.PayTermID  " & _
            " Left join GenMst ShipMode On ShipMode.GenID='175' and ShipMode.pGenRowID=AssH.ShipViaID  " & _
            "  Left join AssoAddress Address On Address.AssoID = AssH.pRowID    and Address.AddrType='01'  " & _
            " Left join gdCountry gdCountry on gdCountry.pGenRowID = Address.CountryID" & _
            " Left join GenMst Zone on Zone.GenID = '205' And Zone.pGenRowID = Address.ZoneID  " & _
            " LEFT JOIN GENMST GM ON GM.pGenRowID=Address.CountryID  " & _
            " Where AssociateTypeID='21'  and GM.pGenRowID='" & strAgentDrillFilterValue & "'  "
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

        'Return strSelCriteria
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
