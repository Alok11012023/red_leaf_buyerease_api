Imports Microsoft.VisualBasic
Imports System.Web.mail
Imports System.Web
Imports System.Web.Configuration

Public Class PoStatusCompetitive
    Private CommonFxn As CommonLayer.Common
    Public FrontObject As BuyerEaseBH.FrontCommon
    Public POFxn As POClass
    Private fw1 As System.IO.StreamWriter

    Private strSelectionString, strSummary, strShipStatus As String
    Private ds As DataSet
    Private dt0, dt1, dt2, dt3 As DataTable
    Public strPath, strFIle As String
    Private strBaseQry, strFinYearID, strFinYearName, dtYearOpen, dtYearClose As String

    Private strRepID, strQry, strReportName, strMoreCriteriaNew, arrParamInfo(), _
        arrMoreParamInfo(), strQuery, strRptType, strURepID, strSelectionCriteria, _
        strMoreCriteria, strTemp, strReportFooter As String
    Private intDtFormat, intOpenmode As Int16

    Public Sub New(ByVal objCommon As CommonLayer.Common, Optional ByVal strRepID As String = "", Optional ByVal SelectionCriteria As String = "", Optional ByVal strMoreCriteria As String = "", Optional ByVal OpenMode As Integer = 0, Optional ByVal strFooter As String = "", Optional ByVal strRepName As String = "")
        CommonFxn = objCommon
        FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
        POFxn = New POClass(CommonFxn)
        intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

        strSelectionCriteria = SelectionCriteria
        strMoreCriteriaNew = strMoreCriteria
        strRptType = strRepID
        intOpenmode = OpenMode
        strURepID = strRepID
        strReportFooter = strFooter
        strReportName = strRepName
        ReportQuery()

    End Sub


    'Public Function ReportQuery() As String

    '    Dim strQry As String
    '    Dim strFinYearID, strFinYearName, dtYearOpen, dtYearClose As String
    '    Dim dtFrom As Collection

    '    strQry = "" : ReportQuery = ""

    '    arrParamInfo = strSelectionCriteria.Split("|")

    '    dtFrom = CommonFxn.GetFiscalYear(arrParamInfo(2))

    '    ' ---- Get Fiscal Tear ------------------------------------------

    '    strFinYearID = dtFrom.Item(1)
    '    strFinYearName = dtFrom.Item(2)
    '    dtYearOpen = dtFrom.Item(4)
    '    dtYearClose = dtFrom.Item(5)
    '    '-------------------------------------------------
    '    strQry = " Select tbl.CustomerID As GroupID" & IIf(arrParamInfo(33) = "1", "1", "2") & " , tbl.CustomerName As GroupName" & IIf(arrParamInfo(33) = "1", "1", "2") & ", tbl.VendorID As GroupID" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
    '             " tbl.VendorName As GroupName" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
    '             " /* IsNull(tbl.DeptID,'') As GroupID3, ISNull(tbl.DeptName, '') As GroupName3,  */ " & _
    '             " SUM(tbl.ClosedMTDValue) As ClosedMTDValue, " & _
    '             " SUM(tbl.ClosedYTDValue) As ClosedYTDValue, SUM(tbl.OpenOrderValue) As OpenOrderValue, SUM(tbl.ClosedYTDValue+tbl.OpenOrderValue) As TotalBusinessYTD, " & _
    '             " ISNULL(AssoProj.BusinessProjection,0) As BusinessProjection " & _
    '             " From ( Select POHdr.CustomerID, Cust.DisplayName As CustomerName, POHdr.VendorID, Vend.DisplayName As VendorName, POHdr.DeptID, ISNULL(GenDept.MainDescr,'') As DeptName, POItemHdr.ShipDt, " & _
    '             " ClosedMTDValue = (Case When POItemHdr.ShipDt is not null And (Month(POItemHdr.ShipDt) + (Year(POItemHdr.ShipDt) * 100)) = " & (Month(dtYearOpen) + (Year(dtYearOpen) * 100)) & " Then POItemHdr.ShippedValue / ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
    '             " ClosedYTDValue = (Case When POItemHdr.ShipDt is not null And POItemHdr.ShipDt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then POItemHdr.ShippedValue / ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
    '             " OpenOrderValue = (Case When (Convert(int,POHdr.Status) = 65 Or POItemHdr.Status = 65) Then 0  " & _
    '               "	        Else (Case When POItemHdr.Qty < ISNULL(POItemHdr.ShippedQty,0) Then 0 Else POItemHdr.Qty - ISNULL(POItemHdr.ShippedQty,0) End) * POItemHdr.Price / ISNULL(gdCurr.ConvUS,1)" & _
    '             "	        	End),  0 as ArchievePage " & _
    '             " From POHdr " & _
    '             " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
    '             " Inner Join AssoHeader Vend On Vend.pRowID = POHdr.VendorID " & _
    '             " Left Join AssoDepartment aDept On aDept.pRowID = POHdr.DeptID  " & _
    '             " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
    '             " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
    '             " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
    '             " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
    '             " Inner Join POItemHdr On POItemHdr.POID = POHdr.pRowID " & _
    '             " Where Convert(int,POHdr.Status) in (0, 20, 65) And POItemHdr.Status in (0, 20, 65) "

    '    If CommonFxn.User.ContactType = 1 Then          ' Customer
    '        strQry &= " And POHdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
    '    ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
    '        strQry &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' "
    '    Else
    '        strQry &= " AND ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
    '            "           Where (UserTeams.UserType = '05' " & _
    '            "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+POHdr.TeamID, '01|'+POHdr.MRTeam, '03|'+ISNULL(POHdr.QRID, ''), '04|'+ISNULL(POHdr.QPAID,''), '02|'+ISNULL(POHdr.LRID, '')) ) " & _
    '            "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') >= 0 "
    '    End If

    '    strQry &= " ) tbl " & _
    '        " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = tbl.CustomerID " & _
    '        "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(tbl.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
    '        "	    Where (tbl.OpenOrderValue + tbl.ClosedYTDValue) > 0 "

    '    If Trim(arrParamInfo(81)) <> "" Then strQry &= " And Tbl.CustomerID in('" & Trim(arrParamInfo(81)) & "') "
    '    If Trim(arrParamInfo(82)) <> "" Then strQry &= " And Tbl.VendorID in('" & Trim(arrParamInfo(82)) & "') "

    '    If Trim(arrParamInfo(33)) = "1" Then
    '        strQry &= "Group by tbl.CustomerID, tbl.CustomerName, tbl.VendorID, tbl.VendorName, AssoProj.BusinessProjection "
    '    Else
    '        strQry &= "Group by tbl.VendorID, tbl.VendorName, tbl.CustomerID, tbl.CustomerName, AssoProj.BusinessProjection "
    '    End If

    '    ' '' -----------------------------------------------------------------
    '    strQry &= "            " & Chr(253) & "            " & _
    '             " Select tbl.CustomerID As GroupID" & IIf(arrParamInfo(33) = "1", "1", "2") & " , tbl.CustomerName As GroupName" & IIf(arrParamInfo(33) = "1", "1", "2") & ", tbl.VendorID As GroupID" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
    '             " tbl.VendorName As GroupName" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
    '             " /* IsNull(tbl.DeptID,'') As GroupID3, ISNull(tbl.DeptName, '') As GroupName3,  */ " & _
    '             " SUM(tbl.ClosedMTDValue) As ClosedMTDValue, " & _
    '             " SUM(tbl.ClosedYTDValue) As ClosedYTDValue, SUM(tbl.OpenOrderValue) As OpenOrderValue, SUM(tbl.ClosedYTDValue+tbl.OpenOrderValue) As TotalBusinessYTD, " & _
    '             " ISNULL(AssoProj.BusinessProjection,0) As BusinessProjection " & _
    '             " From ( Select POHdr.CustomerID, Cust.DisplayName As CustomerName, POHdr.VendorID, Vend.DisplayName As VendorName, POHdr.DeptID, ISNULL(GenDept.MainDescr,'') As DeptName, POItemHdr.ShipDt, " & _
    '             " ClosedMTDValue = (Case When POItemHdr.ShipDt is not null And (Month(POItemHdr.ShipDt) + (Year(POItemHdr.ShipDt) * 100)) = " & (Month(dtYearOpen) + (Year(dtYearOpen) * 100)) & " Then POItemHdr.ShippedValue / ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
    '             " ClosedYTDValue = (Case When POItemHdr.ShipDt is not null And POItemHdr.ShipDt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then POItemHdr.ShippedValue / ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
    '             " OpenOrderValue = (Case When (Convert(int,POHdr.Status) = 65 Or POItemHdr.Status = 65) Then 0  " & _
    '             "	        Else (Case When POItemHdr.Qty < ISNULL(POItemHdr.ShippedQty,0) Then 0 Else POItemHdr.Qty - ISNULL(POItemHdr.ShippedQty,0) End) * POItemHdr.Price / ISNULL(gdCurr.ConvUS,1)" & _
    '             "	        	End),  0 as ArchievePage " & _
    '             " From POHdr " & _
    '             " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
    '             " Inner Join AssoHeader Vend On Vend.pRowID = POHdr.VendorID " & _
    '             " Left Join AssoDepartment aDept On aDept.pRowID = POHdr.DeptID  " & _
    '             " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
    '             " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
    '             " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
    '             " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
    '             " Inner Join POItemHdr On POItemHdr.POID = POHdr.pRowID " & _
    '             " Where Convert(int,POHdr.Status) in (0, 20, 65) And POItemHdr.Status in (0, 20, 65) "

    '    If CommonFxn.User.ContactType = 1 Then          ' Customer
    '        strQry &= " And POHdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
    '    ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
    '        strQry &= " And POHdr.VendorID = '" & CommonFxn.User.ContactID & "' "
    '    Else
    '        strQry &= " AND ISNULL((Select Min(Case UserTeams.UserType When '05' Then '00' Else UserTeams.UserType End) From UserTeams " & _
    '            "           Where (UserTeams.UserType = '05' " & _
    '            "               Or UserTeams.UserType+'|'+UserTeams.SubTeamID in ('00|'+POHdr.TeamID, '01|'+POHdr.MRTeam, '03|'+ISNULL(POHdr.QRID, ''), '04|'+ISNULL(POHdr.QPAID,''), '02|'+ISNULL(POHdr.LRID, '')) ) " & _
    '            "           And UserTeams.UserID = '" & CommonFxn.User.ID & "'),'-1') >= 0 "
    '    End If

    '    strQry &= " ) tbl " & _
    '        " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = tbl.CustomerID " & _
    '        "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(tbl.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
    '        "	    Where (tbl.OpenOrderValue + tbl.ClosedYTDValue) > 0 "

    '    If Trim(arrParamInfo(81)) <> "" Then strQry &= " And Tbl.CustomerID in('" & Trim(arrParamInfo(81)) & "') "
    '    If Trim(arrParamInfo(82)) <> "" Then strQry &= " And Tbl.VendorID in('" & Trim(arrParamInfo(82)) & "') "

    '    If Trim(arrParamInfo(33)) = "1" Then
    '        strQry &= "Group by tbl.CustomerID, tbl.CustomerName, tbl.VendorID, tbl.VendorName, AssoProj.BusinessProjection "
    '    Else
    '        strQry &= "Group by tbl.VendorID, tbl.VendorName, tbl.CustomerID, tbl.CustomerName, AssoProj.BusinessProjection "
    '    End If
    '    ' '' -----------------------------------------------------------------
    '    strQry &= "            " & Chr(253) & "            " & _
    '         " Select tbl.CustomerID As GroupID" & IIf(arrParamInfo(33) = "1", "1", "2") & " , tbl.CustomerName As GroupName" & IIf(arrParamInfo(33) = "1", "1", "2") & ", tbl.VendorID As GroupID" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
    '         " tbl.VendorName As GroupName" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
    '         " IsNull(tbl.DepartmentID,'') As GroupID3, ISNull(tbl.DeptName, '') As GroupName3,  " & _
    '         " SUM(tbl.CurrentYearValue) As CurrentYearValue, " & _
    '         " SUM(tbl.LastYearValue) As LastYearValue, SUM(tbl.CurrMonth) As CurrMonth, 0 As TotalBusinessYTD, " & _
    '         " ISNULL(AssoProj.BusinessProjection,0) As BusinessProjection  " & _
    '         " From ( Select ClaimHdr.CustomerID, Cust.DisplayName As CustomerName, ClaimHdr.VendorID, Vend.DisplayName As VendorName, ClaimHdr.DepartmentID, ISNULL(GenDept.MainDescr,'') As DeptName, ClaimHdr.ClaimDt, " & _
    '         " CurrentYearValue = (Case When ClaimHdr.ClaimDt is not null And (Month(ClaimHdr.ClaimDt) + (Year(ClaimHdr.ClaimDt) * 100)) = " & (Month(dtYearOpen) + (Year(dtYearOpen) * 100)) & " Then ClaimHdr.ClaimAmt / ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
    '         " LastYearValue = (Case When ClaimHdr.ClaimDt is not null And ClaimHdr.ClaimDt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then ClaimHdr.ClaimAmt / ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
    '         " CurrMonth = (Case When ClaimHdr.ClaimAmt = 0 Then 0 Else ClaimHdr.ClaimAmt / ISNULL(gdCurr.ConvUS,1) End), 0 as ArchievePage " & _
    '         " From ClaimHdr " & _
    '         " Inner Join AssoHeader Cust On Cust.pRowID = ClaimHdr.CustomerID " & _
    '         " Inner Join AssoHeader Vend On Vend.pRowID = ClaimHdr.VendorID " & _
    '         " Left Join AssoDepartment aDept On aDept.pRowID = ClaimHdr.DepartmentID " & _
    '         " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
    '         " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(ClaimHdr.Currency,'') " & _
    '         " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
    '         " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
    '         " Left Join claimInv On claimInv.ClaimHdrID = ClaimHdr.pRowID  " & _
    '         " Left Join ClaimPODtl On ClaimPODtl.ClaimHdrID = ClaimHdr.pRowID  "

    '    If CommonFxn.User.ContactType = 1 Then          ' Customer
    '        strQry &= " And Hdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
    '    ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
    '        strQry &= " And Hdr.VendorID = '" & CommonFxn.User.ContactID & "' "
    '    End If

    '    strQry &= " ) tbl " & _
    '        " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = tbl.CustomerID " & _
    '        "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(tbl.DepartmentID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' Where 1=1"

    '    If Trim(arrParamInfo(81)) <> "" Then strQry &= " And Tbl.CustomerID in('" & Trim(arrParamInfo(81)) & "') "
    '    If Trim(arrParamInfo(82)) <> "" Then strQry &= " And Tbl.VendorID in('" & Trim(arrParamInfo(82)) & "') "
    '    If Trim(arrParamInfo(84)) <> "" Then strQry &= " And Tbl.DepartmentID in('" & Trim(arrParamInfo(84)) & "') "

    '    If Trim(arrParamInfo(33)) = "1" Then
    '        strQry &= "Group by tbl.CustomerID, tbl.CustomerName, tbl.VendorID, tbl.VendorName, tbl.DepartmentID, tbl.DeptName, AssoProj.BusinessProjection  "
    '    Else
    '        strQry &= "Group by tbl.VendorID, tbl.VendorName, tbl.CustomerID, tbl.CustomerName, tbl.DepartmentID, tbl.DeptName, AssoProj.BusinessProjection "
    '    End If
    '    ' '' -----------------------------------------------------------------
    '    strQry &= "            " & Chr(253) & "            " & _
    '            " Select tbl.CustomerID As GroupID" & IIf(arrParamInfo(33) = "1", "1", "2") & " , tbl.CustomerName As GroupName" & IIf(arrParamInfo(33) = "1", "1", "2") & ", tbl.VendorID As GroupID" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
    '            " tbl.VendorName As GroupName" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
    '            " Sum(tbl.PassInspection) As PassInspection, " & _
    '            " Sum(tbl.FailInspection) As FailInspection, Sum(tbl.AbortedInspection) As AbortedInspection  " & _
    '            " From ( Select QRFeedbackhdr.CustomerID, Cust.DisplayName As CustomerName, QRFeedbackhdr.VendorID, Vend.DisplayName As VendorName, QRFeedbackhdr.InspectionDt, " & _
    '            " PassInspection = (Case When QRFeedbackhdr.Status in (40,45,50) Then 1 Else 0 End), " & _
    '            " FailInspection = (Case When QRFeedbackhdr.Status in (60,62) Then 1 Else 0 End), " & _
    '            " AbortedInspection = (Case When QRFeedbackhdr.Status = 20 Then 1 Else 0 End) " & _
    '            " From QRFeedbackhdr " & _
    '            " Inner Join AssoHeader Cust On Cust.pRowID = QRFeedbackhdr.CustomerID  " & _
    '            " Inner Join AssoHeader Vend On Vend.pRowID = QRFeedbackhdr.VendorID  " & _
    '            " Where QRFeedbackhdr.Status in (20,40,45,50,60,62) "

    '    If CommonFxn.User.ContactType = 1 Then          ' Customer
    '        strQry &= " And QRFeedbackhdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
    '    ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
    '        strQry &= " And QRFeedbackhdr.VendorID = '" & CommonFxn.User.ContactID & "' "
    '    Else
    '        strQry &= " AND ISNULL((" & POFxn.GetQRTeamMode("QRFeedbackhdr", CommonFxn.User.ID) & "),'-1') >= 0 "
    '    End If
    '    strQry &= " ) tbl Where 1=1"


    '    If Trim(arrParamInfo(81)) <> "" Then strQry &= " And Tbl.CustomerID in('" & Trim(arrParamInfo(81)) & "') "
    '    If Trim(arrParamInfo(82)) <> "" Then strQry &= " And Tbl.VendorID in('" & Trim(arrParamInfo(82)) & "') "

    '    If Trim(arrParamInfo(33)) = "1" Then
    '        strQry &= "Group by tbl.CustomerID, tbl.CustomerName, tbl.VendorID, tbl.VendorName "
    '    Else
    '        strQry &= "Group by tbl.VendorID, tbl.VendorName, tbl.CustomerID, tbl.CustomerName "
    '    End If

    '    ds = CommonFxn.GetData(strQry)

    '    ' -----------------------------------------------------------------------
    '    If intOpenmode > 5 Then MakeFile(intOpenmode)

    '    'If intOpenmode <> 10 Then
    '    If Val(arrParamInfo(61)) = 1 Then GenerateBussinessTurnOverReport(ds.Tables(0))
    '    If Val(arrParamInfo(62)) = 1 Then GenerateBussinessOnTimeDeliveryReport(ds.Tables(1))
    '    If Val(arrParamInfo(63)) = 1 Then GenerateClaimsComparisonReport(ds.Tables(2))
    '    If Val(arrParamInfo(64)) = 1 Then GenerateInspectionComparisonReport(ds.Tables(3))
    '    If intOpenmode > 5 Then fw1.Close()
    '    'End If
    '    ' '' -----------------------------------------------------------------
    'End Function

    Public Function ReportQuery() As String

        Dim strQry As String
        Dim strView, strAssoIDstring As String
        Dim dtFrom As Collection

        strQry = "" : ReportQuery = "" : strAssoIDstring = ""

        arrParamInfo = strSelectionCriteria.Split("|")

        dtFrom = CommonFxn.GetFiscalYear(arrParamInfo(2))

        ' ---- Get Fiscal Tear ------------------------------------------

        strFinYearID = dtFrom.Item(1)
        strFinYearName = dtFrom.Item(2)
        dtYearOpen = dtFrom.Item(4)
        dtYearClose = dtFrom.Item(5)
        '-------------------------------------------------
        strQry = " Select POHdr.CustomerID As GroupID" & IIf(arrParamInfo(33) = "1", "1", "2") & " , ISNULL(fk10.DisplayName,'') As GroupName" & IIf(arrParamInfo(33) = "1", "1", "2") & ", " & _
             " IsNull(POHdr.VendorID, '') As GroupID" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
             " ISNULL(fk20.DisplayName, '') As GroupName" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
             " ClosedMTDValue = SUM(Case When POMIS.Status = 65 And (Month(POMIS.Dt) + (Year(POMIS.Dt) * 100)) = " & (Month(dtYearOpen) + (Year(dtYearOpen) * 100)) & " Then POMIS.Value / ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
             " ClosedYTDValue = SUM(Case When POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then POMIS.Value  / ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
             " OpenOrderValue = SUM(Case When POMIS.Status = 0 Then POMIS.Value  / ISNULL(gdCurr.ConvUS,1) Else 0 End), SUM(ISNULL(AssoProj.BusinessProjection,0)) As BusinessProjection " & _
             " From POMISSummary POMIS " & _
             " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
             " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
             " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
             " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
             " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
             " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
             " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
             "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
             " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )"

        strQry &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "

        If Trim(arrParamInfo(81)) <> "" Then strQry &= " And POHdr.CustomerID in('" & Trim(arrParamInfo(81)) & "') "
        If Trim(arrParamInfo(82)) <> "" Then strQry &= " And POHdr.VendorID in('" & Trim(arrParamInfo(82)) & "') "

        If Trim(arrParamInfo(33)) = "1" Then
            strQry &= "Group by POHdr.CustomerID, ISNULL(fk10.DisplayName,''), ISNULL(POHdr.VendorID,''), ISNULL(fk20.DisplayName, '')"
        Else
            strQry &= "Group by ISNULL(POHdr.VendorID,''), ISNULL(fk20.DisplayName, ''), POHdr.CustomerID, ISNULL(fk10.DisplayName,'') "
        End If

        ' '' -----------------------------------------------------------------
        strQry &= "            " & Chr(253) & "            " & _
                 " Select POHdr.CustomerID As GroupID" & IIf(arrParamInfo(33) = "1", "1", "2") & " , ISNULL(fk10.DisplayName,'') As GroupName" & IIf(arrParamInfo(33) = "1", "1", "2") & ", " & _
             " IsNull(POHdr.VendorID, '') As GroupID" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
             " ISNULL(fk20.DisplayName, '') As GroupName" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
             " ClosedMTDValue = SUM(Case When POMIS.Status = 65 And (Month(POMIS.Dt) + (Year(POMIS.Dt) * 100)) = " & (Month(dtYearOpen) + (Year(dtYearOpen) * 100)) & " Then POMIS.Value / ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
             " ClosedYTDValue = SUM(Case When POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then POMIS.Value  / ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
             " OpenOrderValue = SUM(Case When POMIS.Status = 0 Then POMIS.Value  / ISNULL(gdCurr.ConvUS,1) Else 0 End), SUM(ISNULL(AssoProj.BusinessProjection,0)) As BusinessProjection " & _
             " From POMISSummary POMIS " & _
             " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
             " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(POHdr.CurrencyID,'') " & _
             " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
             " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
             " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
             " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
             " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
             "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
             " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )"

        strQry &= " And " & POFxn.GetUserInPOTeamCount() & " > 0 "

        If Trim(arrParamInfo(81)) <> "" Then strQry &= " And POHdr.CustomerID in('" & Trim(arrParamInfo(81)) & "') "
        If Trim(arrParamInfo(82)) <> "" Then strQry &= " And POHdr.VendorID in('" & Trim(arrParamInfo(82)) & "') "

        If Trim(arrParamInfo(33)) = "1" Then
            strQry &= "Group by POHdr.CustomerID, ISNULL(fk10.DisplayName,''), ISNULL(POHdr.VendorID,''), ISNULL(fk20.DisplayName, '')"
        Else
            strQry &= "Group by ISNULL(POHdr.VendorID,''), ISNULL(fk20.DisplayName, ''), POHdr.CustomerID, ISNULL(fk10.DisplayName,'') "
        End If

        ' '' -----------------------------------------------------------------
        strQry &= "            " & Chr(253) & "            " & _
             " Select tbl.CustomerID As GroupID" & IIf(arrParamInfo(33) = "1", "1", "2") & " , tbl.CustomerName As GroupName" & IIf(arrParamInfo(33) = "1", "1", "2") & ", tbl.VendorID As GroupID" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
             " tbl.VendorName As GroupName" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
             " IsNull(tbl.DepartmentID,'') As GroupID3, ISNull(tbl.DeptName, '') As GroupName3,  " & _
             " SUM(tbl.CurrentYearValue) As CurrentYearValue, " & _
             " SUM(tbl.LastYearValue) As LastYearValue, SUM(tbl.CurrMonth) As CurrMonth, 0 As TotalBusinessYTD, " & _
             " ISNULL(AssoProj.BusinessProjection,0) As BusinessProjection  " & _
             " From ( Select ClaimHdr.CustomerID, Cust.DisplayName As CustomerName, ClaimHdr.VendorID, Vend.DisplayName As VendorName, ClaimHdr.DepartmentID, ISNULL(GenDept.MainDescr,'') As DeptName, ClaimHdr.ClaimDt, " & _
             " CurrentYearValue = (Case When ClaimHdr.ClaimDt is not null And (Month(ClaimHdr.ClaimDt) + (Year(ClaimHdr.ClaimDt) * 100)) = " & (Month(dtYearOpen) + (Year(dtYearOpen) * 100)) & " Then ClaimHdr.ClaimAmt / ISNULL(gdCurr.ConvUS,1) Else 0 End), " & _
             " LastYearValue = (Case When ClaimHdr.ClaimDt is not null And ClaimHdr.ClaimDt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "')) Then ClaimHdr.ClaimAmt / ISNULL(gdCurr.ConvUS,1) Else 0 End),  " & _
             " CurrMonth = (Case When ClaimHdr.ClaimAmt = 0 Then 0 Else ClaimHdr.ClaimAmt / ISNULL(gdCurr.ConvUS,1) End), 0 as ArchievePage " & _
             " From ClaimHdr " & _
             " Inner Join AssoHeader Cust On Cust.pRowID = ClaimHdr.CustomerID " & _
             " Inner Join AssoHeader Vend On Vend.pRowID = ClaimHdr.VendorID " & _
             " Left Join AssoDepartment aDept On aDept.pRowID = ClaimHdr.DepartmentID " & _
             " Left Join GenMst GenDept On GenDept.pGenRowID = aDept.DeptID " & _
             " Left Join GenCurrecyMst gdCurr on gdCurr.GenRowID = ISNULL(ClaimHdr.Currency,'') " & _
             " 	    And gdCurr.pRowID in (Select Top 1 gdCurr1.pRowID From GenCurrecyMst gdCurr1 " & _
             " 	    Where gdCurr1.GenRowID = gdCurr.GenRowID And gdCurr.ConvUS > 0 Order by ConvDate Desc) " & _
             " Left Join ClaimInv On claimInv.ClaimHdrID = ClaimHdr.pRowID  " & _
             " Left Join ClaimPODtl On ClaimPODtl.ClaimHdrID = ClaimHdr.pRowID  "

        If CommonFxn.User.ContactType = 1 Then          ' Customer
            strQry &= " And Hdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
        ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
            strQry &= " And Hdr.VendorID = '" & CommonFxn.User.ContactID & "' "
        End If

        strQry &= " ) tbl " & _
            " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = tbl.CustomerID " & _
            "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(tbl.DepartmentID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' Where 1=1"

        If Trim(arrParamInfo(81)) <> "" Then strQry &= " And Tbl.CustomerID in('" & Trim(arrParamInfo(81)) & "') "
        If Trim(arrParamInfo(82)) <> "" Then strQry &= " And Tbl.VendorID in('" & Trim(arrParamInfo(82)) & "') "
        If Trim(arrParamInfo(84)) <> "" Then strQry &= " And Tbl.DepartmentID in('" & Trim(arrParamInfo(84)) & "') "

        If Trim(arrParamInfo(33)) = "1" Then
            strQry &= "Group by tbl.CustomerID, tbl.CustomerName, tbl.VendorID, tbl.VendorName, tbl.DepartmentID, tbl.DeptName, AssoProj.BusinessProjection  "
        Else
            strQry &= "Group by tbl.VendorID, tbl.VendorName, tbl.CustomerID, tbl.CustomerName, tbl.DepartmentID, tbl.DeptName, AssoProj.BusinessProjection "
        End If
        ' '' -----------------------------------------------------------------
        strQry &= "            " & Chr(253) & "            " & _
            " Select tbl.CustomerID As GroupID" & IIf(arrParamInfo(33) = "1", "1", "2") & " , tbl.CustomerName As GroupName" & IIf(arrParamInfo(33) = "1", "1", "2") & ", tbl.VendorID As GroupID" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
            " tbl.VendorName As GroupName" & IIf(arrParamInfo(33) = "11", "1", "2") & ", " & _
            " Sum(tbl.PassInspection) As PassInspection, " & _
            " Sum(tbl.FailInspection) As FailInspection, Sum(tbl.AbortedInspection) As AbortedInspection  " & _
            " From ( Select QRFeedbackhdr.CustomerID, Cust.DisplayName As CustomerName, QRFeedbackhdr.VendorID, Vend.DisplayName As VendorName, QRFeedbackhdr.InspectionDt, " & _
            " PassInspection = (Case When QRFeedbackhdr.Status in (40,45,50) Then 1 Else 0 End), " & _
            " FailInspection = (Case When QRFeedbackhdr.Status in (60,62) Then 1 Else 0 End), " & _
            " AbortedInspection = (Case When QRFeedbackhdr.Status = 20 Then 1 Else 0 End) " & _
            " From QRFeedbackhdr " & _
            " Inner Join AssoHeader Cust On Cust.pRowID = QRFeedbackhdr.CustomerID  " & _
            " Inner Join AssoHeader Vend On Vend.pRowID = QRFeedbackhdr.VendorID  " & _
            " Where QRFeedbackhdr.Status in (20,40,45,50,60,62) "

        strQry &= " ) tbl Where 1=1"


        If Trim(arrParamInfo(81)) <> "" Then strQry &= " And Tbl.CustomerID in('" & Trim(arrParamInfo(81)) & "') "
        If Trim(arrParamInfo(82)) <> "" Then strQry &= " And Tbl.VendorID in('" & Trim(arrParamInfo(82)) & "') "

        If Trim(arrParamInfo(33)) = "1" Then
            strQry &= "Group by tbl.CustomerID, tbl.CustomerName, tbl.VendorID, tbl.VendorName "
        Else
            strQry &= "Group by tbl.VendorID, tbl.VendorName, tbl.CustomerID, tbl.CustomerName "
        End If

        ds = CommonFxn.GetData(strQry)
        If intOpenmode > 5 Then MakeFile(intOpenmode)

        If Val(arrParamInfo(61)) = 1 Then GenerateBussinessTurnOverReport(ds.Tables(0))
        If Val(arrParamInfo(62)) = 1 Then GenerateBussinessOnTimeDeliveryReport(ds.Tables(1))
        If Val(arrParamInfo(63)) = 1 Then GenerateClaimsComparisonReport(ds.Tables(2))
        If Val(arrParamInfo(64)) = 1 Then GenerateInspectionComparisonReport(ds.Tables(3))
        ComplianceMain()
        If intOpenmode > 5 Then fw1.Close()

    End Function

    Private Sub PutValue(ByVal intOpenmode As Integer, ByVal strString As String)
        If intOpenmode = 0 Then
            HttpContext.Current.Response.Write(strString)
        Else
            fw1.WriteLine(strString)
        End If

    End Sub

    Private Sub MakeFile(ByVal intOpenmode As Integer)

        If intOpenmode = 8 Then
            strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            strFIle = Replace(Replace(strReportName, "\", "_"), "/", "_") & "_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
            '' If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strFIle &= "x"

            '  Open a File Stream
            fw1 = System.IO.File.CreateText(strPath & strFIle)
        ElseIf intOpenmode = 10 Then
            strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            strFIle = Replace(Replace(Replace(strReportName, "\", "_"), "/", "_"), " ", "_") _
                & "_" & Format(Now, "yyyyMMddhhmmss") & ".xml"
            ' ------------------------------------------------------------------------
            ds.WriteXml(strPath & strFIle, XmlWriteMode.WriteSchema)
            Exit Sub
        Else
            strPath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            strFIle = Replace(Replace(strReportName, "\", "_"), "/", "_") & "_" & Format(Now, "yyyyMMddhhmmss")
            If intOpenmode = 6 Or intOpenmode = 9 Then
                strFIle &= IIf(intOpenmode = 9, ".doc", ".xls")
                ''  If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~01~11")) > 0 Then strFIle &= "x"
            Else : strFIle &= ".html"
            End If

            '  Open a File Stream
            fw1 = System.IO.File.CreateText(strPath & strFIle)
        End If

        If InStr("--7--9--", Val(intOpenmode)) > 0 Then
            PutValue(intOpenmode, "<html><title>" & strReportName & "</title><HEAD>")
            WriteStyles()
            PutValue(intOpenmode, "</head><body style='margin-left:0;margin-right:0;margin-top:0;margin-bottom:0'>")

            PutValue(intOpenmode, "<table cellSpacing='0' cellPadding='1' border='0' width='100%'>")
            PutValue(intOpenmode, "<tr class='GroupHead' height='22'>")
            PutValue(intOpenmode, "<td colspan='2' valign='bottom' align='left' nowrap>&nbsp;" & strReportName & "&nbsp;</td>")
            PutValue(intOpenmode, "</table>")
        End If



        ' Report Footer
        If Trim(strReportFooter) <> "" Then
            If intOpenmode = 6 Then   'CSV
                PutValue(intOpenmode, Replace(Trim(strReportFooter), vbTab, " "))
            Else ' Not CSV 
                PutValue(intOpenmode, "<TABLE cellSpacing='0' cellPadding='1' border='0'>")
                PutValue(intOpenmode, "<tr>")
                PutValue(intOpenmode, "<td valign='bottom' class='BorderTopSilver BorderLeft BorderRight BorderBottom questions' align='Left'>")
                PutValue(intOpenmode, Replace(Replace(Replace(Trim(strReportFooter), "'", "&#39;"), Chr(13), "<br />"), Chr(10), "") & "&nbsp;")
                PutValue(intOpenmode, "</td></td></table>")
            End If
        End If
    End Sub

    Private Sub WriteStyles()

        fw1.WriteLine("<style>")

        fw1.WriteLine("BODY {")
        fw1.WriteLine("BACKGROUND-COLOR: white;")
        fw1.WriteLine("FONT-FAMILY: Verdana, Helvetica, sans-serif;")
        fw1.WriteLine("FONT-SIZE: 11px;")
        fw1.WriteLine("FONT-WEIGHT: normal;")
        fw1.WriteLine("LETTER-SPACING: normal;")
        fw1.WriteLine("TEXT-TRANSFORM: none;")
        fw1.WriteLine("WORD-SPACING) : normal;")
        fw1.WriteLine("}")

        fw1.WriteLine("TD {")
        fw1.WriteLine("font-size: x-small; ")
        fw1.WriteLine("font-family: Verdana, Arial; ")
        fw1.WriteLine("text-decoration: none; ")
        fw1.WriteLine("}")

        fw1.WriteLine(" .GroupHead {")
        fw1.WriteLine("background-color:#26966c;")
        fw1.WriteLine("color:white;")
        fw1.WriteLine("font-family: Verdana, Arial, Helvetica, sans-serif;")
        fw1.WriteLine("font-size: 11px;")
        fw1.WriteLine("font-weight: bold;")
        fw1.WriteLine("}")

        fw1.WriteLine(".questions {")
        fw1.WriteLine("color:#333333;")
        fw1.WriteLine("text-decoration:none;")
        fw1.WriteLine("font-size:11px;")
        fw1.WriteLine("}")

        fw1.WriteLine(" .silver {")
        fw1.WriteLine("background-color:#e2e2e2;")
        fw1.WriteLine("}")

        fw1.WriteLine(" .Bold {")
        fw1.WriteLine("font-weight:bold;")
        fw1.WriteLine("}")
        '    XXSmall
        fw1.WriteLine(".XXSmall {")
        fw1.WriteLine("font-size:xx-small;")
        fw1.WriteLine("}")

        fw1.WriteLine(".BorderLeftWhite {")
        fw1.WriteLine("border-left: white 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine(".BorderLeft {")
        fw1.WriteLine("border-left: #e2e2e2 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine(".BorderRightWhite {")
        fw1.WriteLine("border-right: white 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine(".BorderRight {")
        fw1.WriteLine("border-right: #e2e2e2 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine(".BorderTop {")
        fw1.WriteLine("border-Top: #e2e2e2 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine(".BorderBottom {")
        fw1.WriteLine("border-Bottom: #e2e2e2 1px solid;")
        fw1.WriteLine("}")

        fw1.WriteLine("</style>")

    End Sub

    Public Sub GenerateBussinessTurnOverReport(ByVal dtTemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblAchive, dblActualMClosed, dblSubActualMClosed, dblActualYearClosed, dblSubActualYearClosed, _
        dblActualOpenOrder, dblSubActualOpenOrder, dblTotalBussiness, dblSubTotalBussiness, dblTargetYear, dblSubTargetYear As Double

        '----------------------------------------------------------
        i = 0 : j = 0

        strGroupID2 = ""

        If intOpenmode = 0 Then
            PutValue(intOpenmode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            PutValue(intOpenmode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            PutValue(intOpenmode, "<td colspan='7' valign='bottom' align='left' nowrap>&nbsp;Turn Over Comparison</td>")
            PutValue(intOpenmode, "</tr>")
            PutValue(intOpenmode, "<tr>")

            PutValue(intOpenmode, "<th width='100px' align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamInfo(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            PutValue(intOpenmode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Current<br />Year</th>")
            PutValue(intOpenmode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>Last<br />Year</th>")
            PutValue(intOpenmode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </th>")
            PutValue(intOpenmode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </th>")
            PutValue(intOpenmode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>%age<br /> Month</th>")
            PutValue(intOpenmode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>%age<br /> Yearly</th>")
            PutValue(intOpenmode, "</tr>")
        ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
            PutValue(intOpenmode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            PutValue(intOpenmode, "<tr bgcolor='#26966c'>")
            PutValue(intOpenmode, "<td colspan='7' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Turn Over Comparison</td>")
            PutValue(intOpenmode, "</tr>")

            PutValue(intOpenmode, "<tr bgcolor='silver'>")
            PutValue(intOpenmode, "<td width='100px' align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamInfo(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            PutValue(intOpenmode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Current<br />Year</td>")
            PutValue(intOpenmode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>Last<br />Year</td>")
            PutValue(intOpenmode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </td>")
            PutValue(intOpenmode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </td>")
            PutValue(intOpenmode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Month</td>")
            PutValue(intOpenmode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Yearly</td>")
            PutValue(intOpenmode, "</tr>")
        ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
            strTemp = IIf(Trim(arrParamInfo(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Current  Year" & vbTab _
               & "Last Year" & vbTab _
               & "Month" & (Format(CommonFxn.FiscalYear.Item(5), "MMM/yyyy")) & vbTab _
               & "Month" & (Format(CommonFxn.FiscalYear.Item(4), "MMM/yyyy")) & vbTab _
               & "%age Month" & vbTab _
               & "%age Yearly" & vbTab
            PutValue(intOpenmode, strTemp)
        End If

        While i < dtTemp.Rows.Count ' Customer Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then

                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr class='yellow'>")
                    PutValue(intOpenmode, "<td colspan='7' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr bgcolor='lightyellow'>")
                    PutValue(intOpenmode, "<td colspan='7' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = strGroupName1
                    PutValue(intOpenmode, strTemp)
                End If
            End If

            While i < dtTemp.Rows.Count     'Department Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")

                dblActualMClosed = dtTemp.Rows(i).Item("ClosedMTDValue")
                dblActualYearClosed = dtTemp.Rows(i).Item("ClosedYTDValue")
                dblActualOpenOrder = dtTemp.Rows(i).Item("OpenOrderValue")
                dblTotalBussiness = Format(dtTemp.Rows(i).Item("ClosedYTDValue") + dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)")
                dblTargetYear = dtTemp.Rows(i).Item("BusinessProjection")


                dblSubActualMClosed += dblActualMClosed
                dblSubActualYearClosed += dblActualYearClosed
                dblSubActualOpenOrder += dblActualOpenOrder
                dblSubTotalBussiness += dblTotalBussiness
                dblSubTargetYear += dblTargetYear

                If dblTotalBussiness > 0 And dtTemp.Rows(i).Item("BusinessProjection") <> 0 Then
                    dblAchive = System.Math.Round((dtTemp.Rows(i).Item("BusinessProjection") * 100) / dblTotalBussiness, 2)
                Else
                    dblAchive = 0
                End If
                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr>")
                    PutValue(intOpenmode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr>")
                    PutValue(intOpenmode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = Trim(dtTemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblAchive = 0, " ", Format(dblAchive, "##,##0;(##,##0)"))
                    PutValue(intOpenmode, strTemp)
                End If

                i += 1
            End While      ' Department Loop
            If Trim(strGroupID2) <> "" Then
                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr class='silver'>")
                    PutValue(intOpenmode, "<td  align=right class='BorderLeftSilver BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr bgcolor='silver'>")
                    PutValue(intOpenmode, "<td  align=right class='BorderLeft BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, " ", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, " ", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, " ", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & vbTab
                    PutValue(intOpenmode, strTemp)
                End If
            End If
            dblActualMClosed = 0 : dblSubActualMClosed = 0 : dblActualYearClosed = 0 : dblSubActualYearClosed = 0 : dblActualOpenOrder = 0 : dblSubActualOpenOrder = 0 : dblTotalBussiness = 0 : dblSubTotalBussiness = 0 : dblTargetYear = 0 : dblSubTargetYear = 0
        End While       ' Customer Loop
        If intOpenmode = 0 Then
            If dtTemp.Rows.Count < 1 Then
                PutValue(intOpenmode, "<tr>")
                PutValue(intOpenmode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                PutValue(intOpenmode, "<tr>")
            Else
                PutValue(intOpenmode, "<tr><td class='NinePX' colspan='7'>&nbsp;</td></tr>")
                PutValue(intOpenmode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                PutValue(intOpenmode, "<tr>")
                PutValue(intOpenmode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                PutValue(intOpenmode, "<tr>")
            Else
                PutValue(intOpenmode, "<tr><td colspan='7'>&nbsp;</td></tr>")
                PutValue(intOpenmode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                PutValue(intOpenmode, strTemp)
            End If
        End If
    End Sub

    Public Sub GenerateBussinessOnTimeDeliveryReport(ByVal dtTemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblAchive, dblActualMClosed, dblSubActualMClosed, dblActualYearClosed, dblSubActualYearClosed, _
        dblActualOpenOrder, dblSubActualOpenOrder, dblTotalBussiness, dblSubTotalBussiness, dblTargetYear, dblSubTargetYear As Double

        '----------------------------------------------------------
        i = 0 : j = 0

        strGroupID2 = ""

        If intOpenmode = 0 Then
            PutValue(intOpenmode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            PutValue(intOpenmode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            PutValue(intOpenmode, "<td colspan='7' valign='bottom' align='left' nowrap>&nbsp;Turn Over Comparison</td>")
            PutValue(intOpenmode, "</tr>")
            PutValue(intOpenmode, "<tr>")

            PutValue(intOpenmode, "<th width='100px' align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamInfo(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            PutValue(intOpenmode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Current<br />Year</th>")
            PutValue(intOpenmode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>Last<br />Year</th>")
            PutValue(intOpenmode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </th>")
            PutValue(intOpenmode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </th>")
            PutValue(intOpenmode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>%age<br /> Month</th>")
            PutValue(intOpenmode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>%age<br /> Yearly</th>")
            PutValue(intOpenmode, "</tr>")
        ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
            PutValue(intOpenmode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            PutValue(intOpenmode, "<tr bgcolor='#26966c'>")
            PutValue(intOpenmode, "<td colspan='7' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Turn Over Comparison</td>")
            PutValue(intOpenmode, "</tr>")

            PutValue(intOpenmode, "<tr bgcolor='silver'>")
            PutValue(intOpenmode, "<td width='100px' align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamInfo(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            PutValue(intOpenmode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Current<br />Year</td>")
            PutValue(intOpenmode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>Last<br />Year</td>")
            PutValue(intOpenmode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </td>")
            PutValue(intOpenmode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </td>")
            PutValue(intOpenmode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Month</td>")
            PutValue(intOpenmode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Yearly</td>")
            PutValue(intOpenmode, "</tr>")
        ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
            strTemp = IIf(Trim(arrParamInfo(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Current  Year" & vbTab _
               & "Last Year" & vbTab _
               & "Month" & (Format(CommonFxn.FiscalYear.Item(5), "MMM/yyyy")) & vbTab _
               & "Month" & (Format(CommonFxn.FiscalYear.Item(4), "MMM/yyyy")) & vbTab _
               & "%age Month" & vbTab _
               & "%age Yearly" & vbTab
            PutValue(intOpenmode, strTemp)
        End If

        While i < dtTemp.Rows.Count ' Customer Loop
            strGroupID1 = dtTemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dtTemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then

                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr class='yellow'>")
                    PutValue(intOpenmode, "<td colspan='7' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr bgcolor='lightyellow'>")
                    PutValue(intOpenmode, "<td colspan='7' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = strGroupName1
                    PutValue(intOpenmode, strTemp)
                End If
            End If

            While i < dtTemp.Rows.Count     'Department Loop
                If strGroupID1 <> dtTemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dtTemp.Rows(i).Item("GroupID2")

                dblActualMClosed = dtTemp.Rows(i).Item("ClosedMTDValue")
                dblActualYearClosed = dtTemp.Rows(i).Item("ClosedYTDValue")
                dblActualOpenOrder = dtTemp.Rows(i).Item("OpenOrderValue")
                dblTotalBussiness = Format(dtTemp.Rows(i).Item("ClosedYTDValue") + dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)")
                dblTargetYear = dtTemp.Rows(i).Item("BusinessProjection")


                dblSubActualMClosed += dblActualMClosed
                dblSubActualYearClosed += dblActualYearClosed
                dblSubActualOpenOrder += dblActualOpenOrder
                dblSubTotalBussiness += dblTotalBussiness
                dblSubTargetYear += dblTargetYear

                If dblTotalBussiness > 0 And dtTemp.Rows(i).Item("BusinessProjection") <> 0 Then
                    dblAchive = System.Math.Round((dtTemp.Rows(i).Item("BusinessProjection") * 100) / dblTotalBussiness, 2)
                Else
                    dblAchive = 0
                End If
                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr>")
                    PutValue(intOpenmode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr>")
                    PutValue(intOpenmode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = Trim(dtTemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dtTemp.Rows(i).Item("ClosedMTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedMTDValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("ClosedYTDValue") > 0, Format(dtTemp.Rows(i).Item("ClosedYTDValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("OpenOrderValue") > 0, Format(dtTemp.Rows(i).Item("OpenOrderValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblTotalBussiness > 0, Format(dblTotalBussiness, "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dtTemp.Rows(i).Item("BusinessProjection") > 0, Format(dtTemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblAchive = 0, " ", Format(dblAchive, "##,##0;(##,##0)"))
                    PutValue(intOpenmode, strTemp)
                End If

                i += 1
            End While      ' Department Loop
            If Trim(strGroupID2) <> "" Then
                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr class='silver'>")
                    PutValue(intOpenmode, "<td  align=right class='BorderLeftSilver BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr bgcolor='silver'>")
                    PutValue(intOpenmode, "<td  align=right class='BorderLeft BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, " ", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, " ", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, " ", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & vbTab
                    PutValue(intOpenmode, strTemp)
                End If
            End If
            dblActualMClosed = 0 : dblSubActualMClosed = 0 : dblActualYearClosed = 0 : dblSubActualYearClosed = 0 : dblActualOpenOrder = 0 : dblSubActualOpenOrder = 0 : dblTotalBussiness = 0 : dblSubTotalBussiness = 0 : dblTargetYear = 0 : dblSubTargetYear = 0
        End While       ' Customer Loop
        If intOpenmode = 0 Then
            If dtTemp.Rows.Count < 1 Then
                PutValue(intOpenmode, "<tr>")
                PutValue(intOpenmode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                PutValue(intOpenmode, "<tr>")
            Else
                PutValue(intOpenmode, "<tr><td class='NinePX' colspan='7'>&nbsp;</td></tr>")
                PutValue(intOpenmode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                PutValue(intOpenmode, "<tr>")
                PutValue(intOpenmode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                PutValue(intOpenmode, "<tr>")
            Else
                PutValue(intOpenmode, "<tr><td colspan='7'>&nbsp;</td></tr>")
                PutValue(intOpenmode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                PutValue(intOpenmode, strTemp)
            End If
        End If
    End Sub

    Public Sub GenerateClaimsComparisonReport(ByVal dttemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblAchive, dblActualMClosed, dblSubActualMClosed, dblActualYearClosed, dblSubActualYearClosed, _
        dblActualOpenOrder, dblSubActualOpenOrder, dblTotalBussiness, dblSubTotalBussiness, dblTargetYear, dblSubTargetYear As Double
        '----------------------------------------------------------

        i = 0 : j = 0

        strGroupID2 = ""

        If intOpenmode = 0 Then
            PutValue(intOpenmode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            PutValue(intOpenmode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            PutValue(intOpenmode, "<td colspan='7' valign='bottom' align='left' nowrap>&nbsp;Claims Comparison</td>")
            PutValue(intOpenmode, "</tr>")
            PutValue(intOpenmode, "<tr>")

            PutValue(intOpenmode, "<th width='100px' align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamInfo(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            PutValue(intOpenmode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Current<br />Year</th>")
            PutValue(intOpenmode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>Last<br />Year</th>")
            PutValue(intOpenmode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </th>")
            PutValue(intOpenmode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>Month<br /> (" & Format(CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </th>")
            PutValue(intOpenmode, "<th width='150px' align=left valign=middle class='BorderRightWhite'>%age<br /> Month</th>")
            PutValue(intOpenmode, "<th width='100px' align=left valign=middle class='BorderRightWhite'>%age<br /> Yearly</th>")
            PutValue(intOpenmode, "</tr>")
        ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
            PutValue(intOpenmode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            PutValue(intOpenmode, "<tr bgcolor='#26966c'>")
            PutValue(intOpenmode, "<td colspan='7' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Claims Comparison</td>")
            PutValue(intOpenmode, "</tr>")

            PutValue(intOpenmode, "<tr bgcolor='silver'>")
            PutValue(intOpenmode, "<td width='100px' align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamInfo(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            PutValue(intOpenmode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Current<br />Year</td>")
            PutValue(intOpenmode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>Last<br />Year</td>")
            PutValue(intOpenmode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(CommonFxn.FiscalYear.Item(5), "MMM/yyyy") & ") </td>")
            PutValue(intOpenmode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>Month<br /> (" & Format(CommonFxn.FiscalYear.Item(4), "MMM/yyyy") & ") </td>")
            PutValue(intOpenmode, "<td width='150px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Month</td>")
            PutValue(intOpenmode, "<td width='100px' align=left valign=middle class='BorderBottom BorderRight'>%age<br /> Yearly</td>")
            PutValue(intOpenmode, "</tr>")
        ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
            strTemp = IIf(Trim(arrParamInfo(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Current Year" & vbTab _
               & "Last Year" & vbTab _
               & "Month" & (Format(CommonFxn.FiscalYear.Item(5), "MMM/yyyy")) & vbTab _
               & "Month" & (Format(CommonFxn.FiscalYear.Item(4), "MMM/yyyy")) & vbTab _
               & "%age Month" & vbTab _
               & "%age Yearly" & vbTab
            PutValue(intOpenmode, strTemp)
        End If

        While i < dttemp.Rows.Count ' Customer Loop
            strGroupID1 = dttemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dttemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then
                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr class='yellow'>")
                    PutValue(intOpenmode, "<td colspan='7' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr bgcolor='lightyellow'>")
                    PutValue(intOpenmode, "<td colspan='7' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = strGroupName1
                    PutValue(intOpenmode, strTemp)
                End If
            End If

            While i < dttemp.Rows.Count     'Department Loop
                If strGroupID1 <> dttemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dttemp.Rows(i).Item("GroupID2")

                dblActualMClosed = dttemp.Rows(i).Item("CurrentYearValue")
                dblActualYearClosed = dttemp.Rows(i).Item("LastYearValue")
                dblActualOpenOrder = dttemp.Rows(i).Item("CurrMonth")
                dblTotalBussiness = dttemp.Rows(i).Item("TotalBusinessYTD")
                dblTargetYear = dttemp.Rows(i).Item("BusinessProjection")

                dblSubActualMClosed += dblActualMClosed
                dblSubActualYearClosed += dblActualYearClosed
                dblSubActualOpenOrder += dblActualOpenOrder
                dblSubTotalBussiness += dblTotalBussiness
                dblSubTargetYear += dblTargetYear


                If dttemp.Rows(i).Item("TotalBusinessYTD") > 0 And dttemp.Rows(i).Item("BusinessProjection") <> 0 Then
                    dblAchive = System.Math.Round((dttemp.Rows(i).Item("BusinessProjection") * 100) / dttemp.Rows(i).Item("TotalBusinessYTD"), 2)
                Else
                    dblAchive = 0
                End If
                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr>")
                    PutValue(intOpenmode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrentYearValue") > 0, Format(dttemp.Rows(i).Item("CurrentYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("LastYearValue") > 0, Format(dttemp.Rows(i).Item("LastYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrMonth") > 0, Format(dttemp.Rows(i).Item("CurrMonth"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("TotalBusinessYTD") > 0, Format(dttemp.Rows(i).Item("TotalBusinessYTD"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("BusinessProjection") > 0, Format(dttemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr>")
                    PutValue(intOpenmode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrentYearValue") > 0, Format(dttemp.Rows(i).Item("CurrentYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("LastYearValue") > 0, Format(dttemp.Rows(i).Item("LastYearValue"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("CurrMonth") > 0, Format(dttemp.Rows(i).Item("CurrMonth"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("TotalBusinessYTD") > 0, Format(dttemp.Rows(i).Item("TotalBusinessYTD"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("BusinessProjection") > 0, Format(dttemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblAchive = 0, "&nbsp;", Format(dblAchive, "##,##0;(##,##0)") & "%") & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = Trim(dttemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dttemp.Rows(i).Item("CurrentYearValue") > 0, Format(dttemp.Rows(i).Item("CurrentYearValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("LastYearValue") > 0, Format(dttemp.Rows(i).Item("LastYearValue"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("CurrMonth") > 0, Format(dttemp.Rows(i).Item("CurrMonth"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("TotalBusinessYTD") > 0, Format(dttemp.Rows(i).Item("TotalBusinessYTD"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("BusinessProjection") > 0, Format(dttemp.Rows(i).Item("BusinessProjection"), "##,##0.00;(##,###.00)"), " ") & vbTab _
                           & IIf(dblAchive = 0, " ", Format(dblAchive, "##,##0;(##,##0)"))
                    PutValue(intOpenmode, strTemp)
                End If
                i += 1
            End While      ' Department Loop
            If Trim(strGroupID2) <> "" Then
                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr class='silver'>")
                    PutValue(intOpenmode, "<td  align=right class='BorderLeftSilver BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>&nbsp;</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr bgcolor='silver'>")
                    PutValue(intOpenmode, "<td  align=right class='BorderLeft BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeft BorderRight BorderBottomSilver Font11px Bold'>" & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;" & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, "&nbsp;", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>&nbsp;</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(System.Math.Round(dblSubActualMClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualMClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualYearClosed, 0) = 0, " ", Format(System.Math.Round(dblSubActualYearClosed, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubActualOpenOrder, 0) = 0, " ", Format(System.Math.Round(dblSubActualOpenOrder, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTotalBussiness, 0) = 0, " ", Format(System.Math.Round(dblSubTotalBussiness, 0), "##,##0;(##,###)")) & vbTab _
                           & IIf(System.Math.Round(dblSubTargetYear, 0) = 0, " ", Format(System.Math.Round(dblSubTargetYear, 0), "##,##0;(##,###)")) & vbTab _
                           & ""
                    PutValue(intOpenmode, strTemp)
                End If
            End If
            dblActualMClosed = 0 : dblActualYearClosed = 0 : dblActualOpenOrder = 0 : dblTotalBussiness = 0 : dblTargetYear = 0
        End While       ' Customer Loop

        If intOpenmode = 0 Then
            If dttemp.Rows.Count < 1 Then
                PutValue(intOpenmode, "<tr>")
                PutValue(intOpenmode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                PutValue(intOpenmode, "<tr>")
            Else
                PutValue(intOpenmode, "<tr><td class='NinePX' colspan='7'>&nbsp;</td></tr>")
                PutValue(intOpenmode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                PutValue(intOpenmode, "<tr>")
                PutValue(intOpenmode, "<td align='Middle' colspan='7' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                PutValue(intOpenmode, "<tr>")
            Else
                PutValue(intOpenmode, "<tr><td colspan='7'>&nbsp;</td></tr>")
                PutValue(intOpenmode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                PutValue(intOpenmode, strTemp)
            End If
        End If
    End Sub

    Public Sub GenerateInspectionComparisonReport(ByVal dttemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupID2 As String
        Dim dblPassInspection, dblSubPassInspection, dblFailInspection, dblSubFailInspection, _
        dblAbortedInspection, dblSubAbortedInspection, dblTotalInspection, dblSubTotalInspection, dblGTotalInspection As Double
        '----------------------------------------------------------

        i = 0 : j = 0

        strGroupID2 = ""

        If intOpenmode = 0 Then
            PutValue(intOpenmode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            PutValue(intOpenmode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            PutValue(intOpenmode, "<td colspan='5' valign='bottom' align='left' nowrap>&nbsp;Inspection Comparison</td>")
            PutValue(intOpenmode, "</tr>")
            PutValue(intOpenmode, "<tr>")
            PutValue(intOpenmode, "<th align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamInfo(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            PutValue(intOpenmode, "<th align=left valign=middle class='BorderRightWhite'>Pass</th>")
            PutValue(intOpenmode, "<th align=left valign=middle class='BorderRightWhite'>Fail</th>")
            PutValue(intOpenmode, "<th align=left valign=middle class='BorderRightWhite'>Aborted</th>")
            PutValue(intOpenmode, "<th align=left valign=middle class='BorderRightWhite'>Total Inspection</th>")
            PutValue(intOpenmode, "</tr>")
        ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
            PutValue(intOpenmode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            PutValue(intOpenmode, "<tr bgcolor='#26966c'>")
            PutValue(intOpenmode, "<td colspan='5' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Inspection Comparison</td>")
            PutValue(intOpenmode, "</tr>")

            PutValue(intOpenmode, "<tr  bgcolor='silver'>")
            PutValue(intOpenmode, "<td align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamInfo(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            PutValue(intOpenmode, "<td align=left valign=middle class='BorderBottom BorderRight'>Pass</td>")
            PutValue(intOpenmode, "<td align=left valign=middle class='BorderBottom BorderRight'>Fail</td>")
            PutValue(intOpenmode, "<td align=left valign=middle class='BorderBottom BorderRight'>Aborted</td>")
            PutValue(intOpenmode, "<td align=left valign=middle class='BorderBottom BorderRight'>Total Inspection</td>")
            PutValue(intOpenmode, "</tr>")
        ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
            strTemp = IIf(Trim(arrParamInfo(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Pass" & vbTab _
               & "Fail" & vbTab _
               & "Aborted" & vbTab _
               & "Total Inspection" & vbTab
            PutValue(intOpenmode, strTemp)
        End If

        While i < dttemp.Rows.Count ' Customer Loop
            strGroupID1 = dttemp.Rows(i).Item("GroupID1")
            strGroupName1 = Trim(dttemp.Rows(i).Item("GroupName1"))
            If Trim(strGroupName1) <> "" Then
                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr class='yellow'>")
                    PutValue(intOpenmode, "<td colspan='5' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr bgcolor='lightyellow'>")
                    PutValue(intOpenmode, "<td colspan='5' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = strGroupName1
                    PutValue(intOpenmode, strTemp)
                End If
            End If


            While i < dttemp.Rows.Count     'Department Loop
                If strGroupID1 <> dttemp.Rows(i).Item("GroupID1") Then Exit While
                strGroupID2 = dttemp.Rows(i).Item("GroupID2")

                dblPassInspection = dttemp.Rows(i).Item("PassInspection")
                dblFailInspection = dttemp.Rows(i).Item("FailInspection")
                dblAbortedInspection = dttemp.Rows(i).Item("AbortedInspection")
                dblTotalInspection = (dttemp.Rows(i).Item("PassInspection") + dttemp.Rows(i).Item("FailInspection") + dttemp.Rows(i).Item("AbortedInspection"))

                dblSubPassInspection += dblPassInspection
                dblSubFailInspection += dblFailInspection
                dblSubAbortedInspection += dblAbortedInspection
                dblSubTotalInspection += dblTotalInspection


                dblGTotalInspection += dblTotalInspection

                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr>")
                    PutValue(intOpenmode, "<td class='BorderBottomSilver Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("PassInspection") > 0, dttemp.Rows(i).Item("PassInspection"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("FailInspection") > 0, dttemp.Rows(i).Item("FailInspection"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("AbortedInspection") > 0, dttemp.Rows(i).Item("AbortedInspection"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblTotalInspection = 0, " ", dblTotalInspection) & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr>")
                    PutValue(intOpenmode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dttemp.Rows(i).Item("GroupName2")) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("PassInspection") > 0, dttemp.Rows(i).Item("PassInspection"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("FailInspection") > 0, dttemp.Rows(i).Item("FailInspection"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px'>&nbsp;" & IIf(dttemp.Rows(i).Item("AbortedInspection") > 0, dttemp.Rows(i).Item("AbortedInspection"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblTotalInspection = 0, " ", dblTotalInspection) & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = Trim(dttemp.Rows(i).Item("GroupName2")) & vbTab _
                           & IIf(dttemp.Rows(i).Item("PassInspection") > 0, dttemp.Rows(i).Item("PassInspection"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("FailInspection") > 0, dttemp.Rows(i).Item("FailInspection"), " ") & vbTab _
                           & IIf(dttemp.Rows(i).Item("AbortedInspection") > 0, dttemp.Rows(i).Item("AbortedInspection"), " ") & vbTab _
                           & IIf(dblTotalInspection = 0, " ", dblTotalInspection)
                    PutValue(intOpenmode, strTemp)
                End If
                i += 1
                dblTotalInspection = 0
            End While      ' Department Loop

            If Trim(strGroupID2) <> "" Then
                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr class='silver'>")
                    PutValue(intOpenmode, "<td align=right class='BorderBottomSilver Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblSubPassInspection = 0, "&nbsp;", dblSubPassInspection) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderBottomSilver Font11px Bold'>" & IIf(dblSubFailInspection = 0, "&nbsp;", dblSubFailInspection) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblSubAbortedInspection = 0, "&nbsp;", dblSubAbortedInspection) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRightSilver BorderBottomSilver Font11px Bold'>" & IIf(dblSubTotalInspection = 0, "&nbsp;", dblSubTotalInspection) & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr bgcolor='silver'>")
                    PutValue(intOpenmode, "<td align=right class='BorderBottom Font11px Bold'>Sub Total: " & Trim(strGroupName1) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblSubPassInspection = 0, "&nbsp;", dblSubPassInspection) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderBottom Font11px Bold'>" & IIf(dblSubFailInspection = 0, "&nbsp;", dblSubFailInspection) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblSubAbortedInspection = 0, "&nbsp;", dblSubAbortedInspection) & " </td>")
                    PutValue(intOpenmode, "<td align=right class='BorderRight BorderBottom Font11px Bold'>" & IIf(dblSubTotalInspection = 0, "&nbsp;", dblSubTotalInspection) & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = "Sub Total:" & Trim(strGroupName1) & vbTab _
                           & IIf(dblSubPassInspection = 0, " ", dblSubPassInspection) & vbTab _
                           & IIf(dblSubFailInspection = 0, " ", dblSubFailInspection) & vbTab _
                           & IIf(dblSubAbortedInspection = 0, " ", dblSubAbortedInspection) & vbTab _
                           & IIf(dblSubTotalInspection = 0, " ", dblSubTotalInspection) & vbTab
                    PutValue(intOpenmode, strTemp)
                End If
            End If
            dblSubTotalInspection = 0 : dblPassInspection = 0 : dblSubPassInspection = 0 : dblFailInspection = 0 : dblSubFailInspection = 0 : dblAbortedInspection = 0 : dblSubAbortedInspection = 0 : dblTotalInspection = 0 : dblSubTotalInspection = 0
        End While       ' Customer Loop

        If intOpenmode = 0 Then
            If dttemp.Rows.Count < 1 Then
                PutValue(intOpenmode, "<tr>")
                PutValue(intOpenmode, "<td align='Middle' colspan='5' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                PutValue(intOpenmode, "<tr>")
            Else
                PutValue(intOpenmode, "<tr><td class='NinePX' colspan='5'>&nbsp;</td></tr>")
                PutValue(intOpenmode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                PutValue(intOpenmode, "<tr>")
                PutValue(intOpenmode, "<td align='Middle' colspan='5' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                PutValue(intOpenmode, "<tr>")
            Else
                PutValue(intOpenmode, "<tr><td colspan='5'>&nbsp;</td></tr>")
                PutValue(intOpenmode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
            If dttemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                PutValue(intOpenmode, strTemp)
            End If
        End If

    End Sub


    Private Sub ComplianceMain()

        If arrParamInfo(33) = "11" Then
            If Trim(arrParamInfo(81)) = "" Then Exit Sub
            strQry = " Select POHdr.CustomerID As GroupID2, ISNULL(fk10.DisplayName,'') As GroupName2, " & _
                " IsNull(POHdr.VendorID, '') As GroupID1, ISNULL(fk20.DisplayName, '') As GroupName1 " & _
                " From POMISSummary POMIS " & _
                " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
                " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
                " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
                "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
                " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )" & _
                " And PoHdr.CustomerID = '" & Trim(arrParamInfo(81)) & "' Group by POHdr.VendorID, fk20.DisplayName, POHdr.CustomerID , fk10.DisplayName"
        ElseIf arrParamInfo(33) = "1" Then
            If Trim(arrParamInfo(82)) = "" Then Exit Sub
            strQry = " Select POHdr.CustomerID As GroupID2, ISNULL(fk10.DisplayName,'') As GroupName2, " & _
                " IsNull(POHdr.VendorID, '') As GroupID1,  ISNULL(fk20.DisplayName, '') As GroupName1 " & _
                " From POMISSummary POMIS " & _
                " Inner Join POHdr on POHdr.pRowID = POMIS.POID " & _
                " Left Join AssoHeader fk10 On fk10.pRowID = POHdr.CustomerID  " & _
                " Inner Join AssoHeader fk20 On fk20.pRowID = POHdr.VendorID " & _
                " Left Join AssoBusinessProjection as AssoProj on AssoProj.AssoMainID = '01' And AssoProj.AssoID = PoHdr.CustomerID " & _
                "	    And ISNULL(AssoProj.DeptID,'') = ISNULL(PoHdr.DeptID,'') And AssoProj.FInYrID = '" & Trim(strFinYearID) & "' " & _
                " Where ( (POMIS.Status = 0) Or (POMIS.Status = 65 And POMIS.Dt BETWEEN '" & dtYearOpen & "' And DateAdd(ss, -1, DateAdd(d, 1, '" & dtYearClose & "'))) )" & _
                " And PoHdr.VendorID = '" & Trim(arrParamInfo(82)) & "' Group by POHdr.CustomerID , fk10.DisplayName, POHdr.VendorID, fk20.DisplayName"
        Else

        End If
        ds = CommonFxn.GetData(strQry)
        If ds.Tables(0).Rows.Count < 1 Then Exit Sub

        If Val(arrParamInfo(65)) = 1 Then GenerateComplianceHeader(ds.Tables(0))

    End Sub

    Public Sub GenerateComplianceHeader(ByVal dtTemp As DataTable)
        Dim i, j As Integer
        Dim strGroupID1, strGroupName1, strGroupName2, strGroupID2 As String
        Dim dtTempNew As DataTable
        '----------------------------------------------------------
        i = 0 : j = 0

        strGroupID2 = ""

        If intOpenmode = 0 Then
            PutValue(intOpenmode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            PutValue(intOpenmode, "<tr class='GroupHead SmallCaps' style='height: 22px'>")
            PutValue(intOpenmode, "<td colspan='6' valign='bottom' align='left' nowrap>&nbsp;Compliance</td>")
            PutValue(intOpenmode, "</tr>")

            PutValue(intOpenmode, "<tr>")
            PutValue(intOpenmode, "<th align=center valign=middle class='BorderRightWhite'>" & IIf(Trim(arrParamInfo(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </th>")
            PutValue(intOpenmode, "<th align=left valign=middle class='BorderRightWhite'>Activity</th>")
            PutValue(intOpenmode, "<th align=left valign=middle class='BorderRightWhite'>Color</th>")
            PutValue(intOpenmode, "<th align=left valign=middle class='BorderRightWhite'>Pass / Fail</th>")
            PutValue(intOpenmode, "<th align=left valign=middle class='BorderRightWhite'>Re-Audit</th>")
            PutValue(intOpenmode, "</tr>")

        ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
            PutValue(intOpenmode, "<table cellspacing='0' cellpadding='1' border='0' width='100%'>")
            PutValue(intOpenmode, "<tr bgcolor='#26966c'>")
            PutValue(intOpenmode, "<td colspan='6' valign='bottom' align='left' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: white; FONT-FAMILY: Verdana, Arial;' nowrap>&nbsp;Compliance</td>")
            PutValue(intOpenmode, "</tr>")

            PutValue(intOpenmode, "<tr  bgcolor='silver'>")
            PutValue(intOpenmode, "<td align=center valign=middle class='BorderBottom BorderRight'>" & IIf(Trim(arrParamInfo(33)) = "1", "Customer/Vendor", "Vendor/Customer") & " </td>")
            PutValue(intOpenmode, "<td align=left valign=middle class='BorderBottom BorderRight'>Activity</td>")
            PutValue(intOpenmode, "<td align=left valign=middle class='BorderBottom BorderRight'>Color</td>")
            PutValue(intOpenmode, "<td align=left valign=middle class='BorderBottom BorderRight'>Pass / Fail</td>")
            PutValue(intOpenmode, "<td align=left valign=middle class='BorderBottom BorderRight'>Re-Audit</td>")
            PutValue(intOpenmode, "</tr>")
        ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
            strTemp = IIf(Trim(arrParamInfo(33)) = "1", "Customer / Vendor", "Vendor / Customer") & vbTab & "Activity" & vbTab _
                  & "Color" & vbTab _
                  & "Pass / Fail" & vbTab _
                  & "Re-Audit" & vbTab
            PutValue(intOpenmode, strTemp)
        End If
        strGroupID1 = dtTemp.Rows(0).Item("GroupID1")
        strGroupName1 = Trim(dtTemp.Rows(0).Item("GroupName1"))

        If intOpenmode = 0 Then
            PutValue(intOpenmode, "<tr class='yellow'>")
            PutValue(intOpenmode, "<td colspan='6' align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px Bold'>" & Trim(strGroupName1) & "</td>")
            PutValue(intOpenmode, "</tr>")
        ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
            PutValue(intOpenmode, "<tr bgcolor='lightyellow'>")
            PutValue(intOpenmode, "<td colspan='6' align=left class='BorderLeft BorderRight BorderBottom Font11px Bold'>" & Trim(strGroupName1) & "</td>")
            PutValue(intOpenmode, "</tr>")
        ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
            strTemp = strGroupName1
            PutValue(intOpenmode, strTemp)
        End If


        While i < dtTemp.Rows.Count ' Customer Loop
            strGroupID2 = dtTemp.Rows(i).Item("GroupID2")
            strGroupName2 = Trim(dtTemp.Rows(i).Item("GroupName2"))
            If strGroupID2 <> dtTemp.Rows(i).Item("GroupID2") Then Exit While
            dtTempNew = GenerateComplianceDetails(strGroupID2, strGroupID1)
            If dtTempNew.Rows.Count > 0 Then
                If intOpenmode = 0 Then
                    PutValue(intOpenmode, "<tr>")
                    PutValue(intOpenmode, "<td class='BorderBottomSilver Font11px'>" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    PutValue(intOpenmode, "<td align=left class='BorderLeftSilver BorderRightSilver BorderBottomSilver Font11px'>" & IIf(dtTempNew.Rows(0).Item("ComplianceDescr") <> "", dtTempNew.Rows(0).Item("ComplianceDescr"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=left class='BorderRightSilver BorderBottomSilver Font11px'>" & IIf(dtTempNew.Rows(0).Item("Grade") <> "", dtTempNew.Rows(0).Item("Grade"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=left class='BorderRightSilver BorderBottomSilver Font11px'>" & IIf(dtTempNew.Rows(0).Item("Pass") <> "", dtTempNew.Rows(0).Item("Pass"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=left class='BorderRightSilver BorderBottomSilver Font11px'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtTempNew.Rows(0).Item("ReauditDate"), intDtFormat) & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
                    PutValue(intOpenmode, "<tr>")
                    PutValue(intOpenmode, "<td class='BorderBottom Font11px'>&nbsp;" & Trim(dtTemp.Rows(i).Item("GroupName2")) & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>" & IIf(dtTempNew.Rows(0).Item("ComplianceDescr") <> "", dtTempNew.Rows(0).Item("ComplianceDescr"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>" & IIf(dtTempNew.Rows(0).Item("Grade") <> "", dtTempNew.Rows(0).Item("Grade"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>" & IIf(dtTempNew.Rows(0).Item("Pass") <> "", dtTempNew.Rows(0).Item("Pass"), "&nbsp;") & "</td>")
                    PutValue(intOpenmode, "<td align=right class='BorderLeft BorderRight BorderBottom Font11px'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtTempNew.Rows(0).Item("ReauditDate"), intDtFormat) & "</td>")
                    PutValue(intOpenmode, "</tr>")
                ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
                    strTemp = Trim(dtTemp.Rows(i).Item("GroupName2")) & vbTab _
                       & IIf(dtTempNew.Rows(0).Item("ComplianceDescr") <> "", dtTempNew.Rows(0).Item("ComplianceDescr"), " ") & vbTab _
                       & IIf(dtTempNew.Rows(0).Item("Grade") <> "", dtTempNew.Rows(0).Item("Grade"), " ") & vbTab _
                       & IIf(dtTempNew.Rows(0).Item("Pass") <> "", dtTempNew.Rows(0).Item("Pass"), " ") & vbTab _
                       & CommonFxn.DateCheck.DateToString(dtTempNew.Rows(0).Item("ReauditDate"), intDtFormat)
                    PutValue(intOpenmode, strTemp)
                End If
            End If
            i += 1
        End While       ' Customer Loop

        If intOpenmode = 0 Then
            If dtTemp.Rows.Count < 1 Then
                PutValue(intOpenmode, "<tr>")
                PutValue(intOpenmode, "<td align='Middle' colspan='6' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                PutValue(intOpenmode, "<tr>")
            Else
                PutValue(intOpenmode, "<tr><td class='NinePX' colspan='6'>&nbsp;</td></tr>")
                PutValue(intOpenmode, "</table>")
            End If
        ElseIf InStr("--7--9--", Val(intOpenmode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                PutValue(intOpenmode, "<tr>")
                PutValue(intOpenmode, "<td align='Middle' colspan='6' valign='middle' style='FONT-WEIGHT: bold; FONT-SIZE: x-small; COLOR: black; FONT-FAMILY: Verdana, Arial;'>No Records Found</td>")
                PutValue(intOpenmode, "<tr>")
            Else
                PutValue(intOpenmode, "<tr><td colspan='6'>&nbsp;</td></tr>")
                PutValue(intOpenmode, "</table>")
            End If
        ElseIf InStr("--6--8--", Val(intOpenmode)) > 0 Then
            If dtTemp.Rows.Count < 1 Then
                strTemp = "No Records Found" & vbTab _
                   & ""
                PutValue(intOpenmode, strTemp)
            End If
        End If
    End Sub

    Private Function GenerateComplianceDetails(ByVal strCustomerID As String, ByVal strVendorID As String) As DataTable
        Dim strView As String

        strView = " Select aComp.AssoID As CustomerID, aComp.pRowID As CustomerComplianceRowID, " & _
            " aComp.ComplianceRowID  As ComplianceID, mComp.Descr As ComplianceDescr, ISNULL(cGrade.pRowID,'') As ComplianceGradeID, " & _
            " ISNULL(cGrade.CriteriaDescr,'') As GradeDescr, ISNULL(cGrade.Color,'white') As GradeColor, " & _
            " ISNULL(cGrade.SignDescr,'<') As SignDescr, ISNULL(cGrade.Marks,100) As MarksRequired, " & _
            " ISNULL(vComp.VendorID,'') As VendorID, ISNULL(vComp.pRowID,'') As VendorComplianceRowID, " & _
            " ISNULL(vComp.ComplianceCriteriaID,'') As VendorGradeID, ISNULL(vComp.MarksObtained,0) As MarksObtained, " & _
            " Pass = Case ISNULL(cGrade.SignDescr,'<') " & _
            " 	    When '<' Then (Case When ISNULL(vComp.MarksObtained,0) >= ISNULL(cGrade.Marks,100) Then 'Pass' Else 'Fail' End) " & _
            " 	    Else (Case When ISNULL(vComp.pRowID,'') <> '' Then 'Pass' Else 'Fail' End) " & _
            "             End, vComp.ReauditDate As  ReauditDate " & _
            " From AssoCustomerCompliance aComp " & _
            " Inner Join ComplianceHeader mComp on mComp.pRowID = aComp.ComplianceRowID " & _
            " Left Join ComplianceCriteria cGrade on cGrade.pRowID = aComp.ComplianceRateID " & _
            " Left Join AssoComplianceHeader vComp on vComp.ComplianceID = aComp.ComplianceRowID " & _
            "       " & IIf(Trim(strVendorID) = "", "", " And vComp.VendorID = '" & Trim(strVendorID) & "' ") & " " & _
            " 	    And vComp.pRowID in (Select Top 1 c1.pRowID From AssoComplianceHeader c1 " & _
            " 	                            Where c1.VendorID = vComp.VendorID And c1.ComplianceID = vComp.ComplianceID And c1.Status=1 " & _
            " 	                            Order by c1.AuditDate Desc) "

        strQry = " Select tbl.ComplianceDescr, Grade = ISNULL(tbl.GradeDescr,'') +' ('+ ISNULL(tbl.SignDescr,'') + lTrim(rTrim(ISNULL(tbl.MarksRequired,0))) +')', " & _
            " ISNULL(tbl.VendorComplianceRowID,'') As VendorComplianceRowID, tbl.MarksObtained, tbl.Pass, " & _
            " GradeObtained = (Case tbl.VendorGradeID  When '' Then '' Else ISNULL(vGrade.CriteriaDescr,'') +' ('+ ISNULL(vGrade.SignDescr,'') + lTrim(rTrim(ISNULL(vGrade.Marks,0))) +')' End), " & _
            " Tbl.ReauditDate " & _
            " From (" & strView & ") tbl " & _
            " Left Join ComplianceCriteria vGrade on vGrade.pRowID = tbl.VendorGradeID " & _
            " Left Join AssoHeader  Vend on Vend.pRowID = tbl.VendorID " & _
            " Left Join AssoHeader Cust on Cust.pRowID = tbl.CustomerID " & _
            " Where tbl.CustomerID = '" & Trim(strCustomerID) & "' " & _
            " Order by tbl.CustomerComplianceRowID "

        ds = CommonFxn.GetData(strQry)
        GenerateComplianceDetails = ds.Tables(0)
        Return GenerateComplianceDetails

    End Function
End Class
