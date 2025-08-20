Imports System.IO
Namespace BuyerEaseBH

    Partial Class TnAAlertNav
        Inherits System.Web.UI.Page
        Protected CommonFxn As CommonLayer.Common
        Private FrontObject As BuyerEaseBH.FrontCommon
        Private dt, dtTemp As DataTable
        Private ds As DataSet
        Protected intPageSize, intSelectedPage, intTotalPages, IntDtFormat, intOpenMode As Integer
        Protected strQry, strOptionID, strpRowId, strRemoveStatus, strRefURL, strTempHdrID As String
        Protected blnGenerate, blnShowCommercialInfo, blnDelete, blnProcessRight, blnDelRight, blnGenRight As Boolean

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub

        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

#Region " Form Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            ' ----- Initialize Form Variables ----------------------------------
            Ajax.Utility.RegisterTypeForAjax(GetType(TnAAlertNav))

            CommonFxn = Session("CommonFxn")
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            blnProcessRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnDelRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnGenRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")

            ' ----- Load Data --------------------------------------------------
            If Not IsPostBack Then
                intSelectedPage = 0

            End If
            ' ------------------------------------------------------------------
            FillData()
            Me.Title = "TnA Alert Generation History"

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Sub FillData()
            Dim DataSet As New DataSet
            ' --- Build Query ----------------------------------------
            strQry = " Select ROW_NUMBER() OVER(ORDER BY GeneratedDt desc) AS RowNumber,hdr.pRowID, AsOn, GeneratedDt, ProcessedDt, " & _
                " ISNULL(umProBy.UserName,'') As ProcessedBy, ISNULL(umGenBy.UserName,'') As GeneratedBy, hdr.recEnable, Status " & _
                " From TnAAlertTempHdr hdr " & _
                " Left Join UserMaster umGenBy On umGenBy.pUserID = GeneratedBy " & _
                " Left Join UserMaster umProBy On umProBy.pUserID = ProcessedBy " & _
                " "
            If Not blnDelRight AndAlso Not blnGenRight AndAlso Not blnProcessRight Then
                strQry &= " Where Status = '00' "
            End If

            strQry = " WITH ROW_TABLE AS (" & strQry & ") " & _
                "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
                "   FROM ROW_TABLE " & _
                "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
                "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
                "   ORDER BY RowNumber  "
            ' --------------------------------------------------------

            ' --- Load Data ------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dt = DataSet.Tables(0)
            ' --------------------------------------------------------

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If DataSet.Tables(0).Rows.Count > 0 Then intTotalPages = Val(DataSet.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------

            ' Show Generate button if no In-Progress record found
            blnGenerate = dt.Select("Status = '00'").Length < 1
            blnDelete = dt.Rows.Count > 0

        End Sub
#End Region

#Region " Display Data "
        Public Sub FillGrid()
            If IsNothing(dt) Then Exit Sub
            Dim link As String
            Dim iLoop As Integer
            'link = "<a class='AncHomePage' href='javascript:window.open(jRootPath + " & Chr(34) & "/TnA/TnAPending.aspx?OptionID=301024000&OpenMode=0&TempHdrID=##" & Chr(34) & ");' >"
            'link = "<a class='AncHomePage' href='TnAPending.aspx?OptionID=301024000&OpenMode=0&TempHdrID=##' target='_blank' >"
            link = "<a class='AncHomePage' href=javascript:window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/SelectionCriteria.aspx?ParamInfo=TnAPending&OptionID=301024000&TempHdrID=##','_blank','toolbar=no,status=yes,scrollbars=yes,size=yes')>"
            Response.Write("<table cellspacing='0' id='tblTnAAlertHdr' name='tblTnAAlertHdr' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr style='height:32px;'>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderRightWhite BorderTopSilver'>&nbsp;Sr. No&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Generated On&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Generated By&nbsp;</td>")
            Response.Write("<td width='200px' nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Status&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Processed By&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Processed On&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Till Date&nbsp;</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>&nbsp;Select&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Details -----------------------------------------------------------------

            For iLoop = 0 To dt.Rows.Count - 1

                Response.Write("<tr style='height:25px;'>")

                ' Sr. No.
                Response.Write("<td nowrap align='center' valign='middle' style='color:" & IIf(Trim(dt.Rows(iLoop).Item("Status")) = "00", "Green; background-color:#EEFBF7; font-weight:bold;", "Black") & "' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='hidden' id='hdTnAAlertHdrpRowID_" & iLoop & "' name='hdTnAAlertHdrpRowID_" & iLoop & "' value='" & Trim(dt.Rows(iLoop).Item("pRowID")) & "'/>")
                Response.Write(iLoop + 1)
                Response.Write("</td>")

                ' Generated On
                Response.Write("<td nowrap align='center' valign='middle' class='BorderRight BorderTop questext2' style='color:" & IIf(Trim(dt.Rows(iLoop).Item("Status")) = "00", "Green; background-color:#EEFBF7; font-weight:bold;", "Black") & "'>")
                Response.Write(Replace(link, "##", dt.Rows(iLoop).Item("pRowID")) & CommonFxn.DateCheck.DateToString(dt.Rows(iLoop).Item("GeneratedDt")) & "</a>")
                Response.Write("</td>")

                ' Generated By
                Response.Write("<td nowrap align='center' valign='middle' style='color:" & IIf(Trim(dt.Rows(iLoop).Item("Status")) = "00", "Green; background-color:#EEFBF7; font-weight:bold;", "Black") & "' class='BorderRight BorderTop questext2'>")
                Response.Write(Trim(dt.Rows(iLoop).Item("GeneratedBy")))
                Response.Write("</td>")

                ' Status
                Response.Write("<td nowrap align='center' valign='middle' " & IIf(blnProcessRight, " onmouseleave='toggle_CloseBtn(this," & iLoop & ")' onmouseenter='toggle_CloseBtn(this," & iLoop & ")' ", "") & " style='color:" & IIf(Trim(dt.Rows(iLoop).Item("Status")) = "00", "Green; background-color:#EEFBF7; font-weight:bold;", "Black") & "' class='BorderRight BorderTop questext2'>")
                Response.Write(IIf(Trim(dt.Rows(iLoop).Item("Status")) = "00", "Open", "Closed"))
                Response.Write("</td>")

                ' Processed By
                Response.Write("<td nowrap align='center' valign='middle' style='color:" & IIf(Trim(dt.Rows(iLoop).Item("Status")) = "00", "Green; background-color:#EEFBF7; font-weight:bold;", "Black") & "' class='BorderRight BorderTop questext2'>")
                Response.Write(Trim(dt.Rows(iLoop).Item("ProcessedBy")))
                Response.Write("</td>")

                ' Processed On
                Response.Write("<td nowrap align='center' valign='middle' style='color:" & IIf(Trim(dt.Rows(iLoop).Item("Status")) = "00", "Green; background-color:#EEFBF7; font-weight:bold;", "Black") & "' class='BorderRight BorderTop questext2'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dt.Rows(iLoop).Item("ProcessedDt")))
                Response.Write("</td>")

                ' Till Date
                Response.Write("<td nowrap align='center' valign='middle' style='color:" & IIf(Trim(dt.Rows(iLoop).Item("Status")) = "00", "Green; background-color:#EEFBF7; font-weight:bold;", "Black") & "' class='BorderRight BorderTop questext2'>")
                Response.Write(CommonFxn.DateCheck.DateToString(dt.Rows(iLoop).Item("AsOn")))
                Response.Write("</td>")

                ' Select
                Response.Write("<td nowrap align='center' valign='middle' style='color:" & IIf(Trim(dt.Rows(iLoop).Item("Status")) = "00", "Green; background-color:#EEFBF7; font-weight:bold;", "Black") & "' class='BorderRight BorderTop questext2'>")
                Response.Write("<input type='checkBox' id='chkTnATempHdrSelect_" & iLoop & "' name='chkTnATempHdrSelect_" & iLoop & "' value='1' >")
                Response.Write("</td>")

                Response.Write("</tr>")

            Next
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='8' align='right' valign='middle' class='BorderTopSilver questext2'>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr></table>")
            ' ------------------------------------------------------------------------------------------
        End Sub
#End Region

#Region " Save Data "

        Protected Sub btnGenerate_ServerClick(ByVal sender As Object, ByVal e As EventArgs) Handles btnGenerate.ServerClick

            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then
                ErrorMsg("DB Connectivity Failed.")
                Exit Sub
            End If

            ' ----- Save Header Info -------------------------------------------
            strQry = "Select DateAdd(dd,(-1) * Min(Days),getDate()) as AsOn " & _
                " From (" & _
                "   Select min(ExceptionDays0) as days From SySAlertConfig Where AlertType='045'" & _
                "   UNION" & _
                "   Select min(ExceptionDays1) as days From SySAlertConfig Where AlertType='045'" & _
                "   UNION" & _
                "   Select min(ExceptionDays2) as days From SySAlertConfig Where AlertType='045'" & _
                "   UNION" & _
                "   Select min(ExceptionDays3) as days From SySAlertConfig Where AlertType='045'" & _
                "   UNION" & _
                "   Select 0 as days " & _
                " ) tbl"

            ds = CommonFxn.GetData(strQry)

            strTempHdrID = CommonFxn.GenerateNewID("TnAAlertTempHdr")
            strQry = "Insert into TnAAlertTempHdr (pRowID, LocID, AsOn, GeneratedBy) " & _
            " Values ( '" & strTempHdrID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(ds.Tables(0).Rows(0).Item("AsOn"))) & "," & _
            "'" & CommonFxn.User.ID & "'" & _
            " )"

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorMsg("Could Not Generate TnA Alert List!")
                Exit Sub
            End If
            ' ------------------------------------------------------------------

            ' ----- Get Alert Data ---------------------------------------------
            dtTemp = GetAlertData()
            ' ------------------------------------------------------------------

            ' ----- Save Alert Data --------------------------------------------
            For i = 0 To dtTemp.Rows.Count - 1
                strpRowId = CommonFxn.GenerateNewID("TnAAlertTempDtl")
                strQry = "Insert Into TnAAlertTempDtl (pRowID, LocID, TnAAlertHdrID, TnAID, ETD, recDt, recUser, recAddUser ) " & _
                    " Values ( '" & strpRowId & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strTempHdrID & "'," & _
                    " '" & Trim(dtTemp.Rows(i).Item("TnAID")) & "', " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(dtTemp.Rows(i).Item("ETD")) & ", " & _
                    " getDate(), " & _
                    " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "' )"

                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorMsg("Could Not Generate TnA Alert List!")
                    Exit Sub
                End If
            Next
            ' ------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorMsg("")
            FillData()
        End Sub

        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As EventArgs) Handles btnDelete.ServerClick
            Dim sVal, arr() As String
            sVal = ""
            sVal = Request("hdDeletepRowIDList")
            If Trim(sVal) = "" Then Exit Sub

            arr = Split(sVal, ",")

            For i = 0 To arr.Length - 1
                strQry = " Delete TnAPendingTempRemarks Where TnAPendingTempID in (Select pRowID From TnAAlertTempDtl Where TnAAlertHdrID = '" & Trim(arr(i)) & "') "
                strQry &= " Delete TnAAlertTempDtl Where TnAAlertHdrID = '" & Trim(arr(i)) & "' "
                strQry &= " Delete TnAAlertTempHdr Where pRowID = '" & Trim(arr(i)) & "' "

                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorMsg("Could Not Delete TnA Alert List!")
                    Exit Sub
                End If
            Next

            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorMsg("")
            FillData()
        End Sub

        Protected Sub btnClose_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick

            ' ----- Update Temp Header -----------------------------------------
            strQry = "Update TnAAlertTempHdr Set " & _
                " ProcessedDt = getDate(), " & _
                " ProcessedBy = '" & CommonFxn.User.ID & "', " & _
                " Status = '01'" & _
                " Where pRowID = '" & Convert.ToString(hdCloseRecordID.Value) & "'"

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorMsg("Could Not Close Record!")
                Exit Sub
            End If
            ' ------------------------------------------------------------------

            ErrorMsg("")
            FillData()
        End Sub

        Private Function GetAlertData() As DataTable
            Dim strSql, strSql1, strValue, strAddonColumns As String

            'Query is taken from ExceptionReportingPO() Method in ReportFxn_PO.vb

            blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")

            strSql1 = BuildPOTnAExceptionsQuery(9, 0, Trim(CommonFxn.Company.Company.Item("DefaultSettingUserID")), True)
            If Trim(strSql1) = "" Then Return Nothing

            strAddonColumns = ""

            ' == Base Query ================================================================================
            strSql = " Select POTnA.pRowID As TnAID,  " & _
                " Activity = lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End), " & _
                " POTnA.EstimatedDt As Target_Date, " & _
                " Status = (Case When tbl.ExceptionType > 3 Then 'Recently done' Else (Case When DateDiff(day, POTnA.EstimatedDt, getdate()) >= 0 Then 'Overdue' Else 'Upcoming' End) End), " & _
                " Role_ = (Case When tbl.ExceptionType = 0 Then 'Self' " & _
                "           When tbl.ExceptionType = 2 Or tbl.ExceptionType = 5 Then 'Coordinator' " & _
                "           When tbl.ExceptionType = 3 Or tbl.ExceptionType = 6 Then 'Management' " & _
                "           Else 'Team' " & _
                "       End), " & _
                " Order_Type = (Case POHdr.OrderType When 1 Then 'Repeat'  when '2' then 'Promotional' Else 'Initial' End), " & _
                " ISNULL(POHdr.POType,'') As POType, "
            strSql &= " POItemHdr.CustomerItemRef, POItemHdr.VendorItemRef, ISNULL(I2.ItemDescr,'') As Item_Description, "

            strSql &= " POHdr.pRowID As PO_ID,  " & _
                " ISNULL(POHdr.BuyerPONo,'') + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS Buyer_PO_No, " & _
                " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(gdDept.MainDescr,'') as Buyer_Department, " & _
                " ISNULL(Ven.DisplayName,'') as Vendor, "

            strSql &= " Item_Description1 = (Case When ISNULL(I1.ItemNo,'') = '' Then ISNULL(POItemHdr.ItemSet,'') Else ISNULL(I1.ItemDescr,'') End), " & _
                " POItemHdr.ExFactory  as Ex_Factory_Date, POItemHdr.ExtendedDt As Extended_Date, "

            If blnShowCommercialInfo Then
                strSql &= " POItemHdr.DeliveryDt as Delivery_Date, POItemHdr.ConfirmDelDt as Confirm_Delivery_Date, "
                strSql &= " ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) as Latest_Delivery_Date, "
                strSql &= " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) as ETD, "
            Else
                strSql &= " Convert(datetime, null) As Delivery_Date, Convert(datetime, null) As Confirm_Delivery_Date, "
                strSql &= " ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)) as Latest_Delivery_Date ,"
                strSql &= " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))) as ETD, "
            End If
            strSql &= " EnclCount = ISNULL((Select Count(*) from Enclosures e1 Where e1.ContextType in ('99','41') And e1.ContextID = POTnA.pRowID),0), "
            strSql &= " tbl._H_RowID As Order_Detail_Number, POHdr.POType As _h_POTypeID, tbl.ActivityID, " & _
                " ISNULL(POTnA.Remarks,'') As Remarks, " & _
                " POTnA.POItemDtlRowID, POHdr.pRowID As POID, POItemHdr.pRowID As POItemHdrID, " & _
                " IsTestReport = Case When ISNULL(gd.numVal3,0) in (1,7) Then 1 Else 0 End," & _
                " ISNULL(umQPA.HeadUserID,'') As QPAID, ISNULL(umMR.HeadUserID,'') As MRID, ISNULL(umQR.HeadUserID,'') As QRID " & _
                " From (" & strSql1 & ") tbl " & _
                " Inner Join GenMst gdActivity on gdActivity.pGenRowID = tbl.ActivityID " & _
                " Inner Join POTnA on POTnA.POItemDtlRowID = tbl._H_RowID And POTnA.ActivityID = tbl.ActivityID And POTnA.recEnable = 1 " & _
                " Inner Join POItemDtl on POItemDtl.pRowID = tbl._H_RowID " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left join sysData22 gdSubAct on gdSubAct.GenID = '46' And Convert(int,gdSubAct.MainID) = gdActivity.numVal3 And gdSubAct.SubID = tbl.SubActivityID " & _
                " Left Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = PoTnA.ActivityID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID  " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join SubTeamHeader umMR on umMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR on umQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader umQPA on umQPA.pRowID = POHdr.QPAID " & _
                " Left Join ItemMst I2 on I2.prowId = POItemDtl.ItemID " & _
                " Left Join ItemMst I1 on I1.prowId = POItemHdr.ItemID " & _
                " Where 1=1 "

            strValue = ""
            If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("SOTypes"))
            If Trim(strValue) <> "" And Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= ", "
            If Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("POTypes"))
            If Trim(strValue) <> "" Then strSql &= " And Convert(int, POHdr.POType) in (" & Trim(strValue) & ") "
            ' -- End - PO Types --------------------------------------

            '' -- Order Status ----------------------------------------
            strSql &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "

            'Order By
            strSql &= "Order By Customer, Buyer_Department, Vendor, "

            strSql &= "Ex_Factory_Date, Latest_Delivery_Date, ETD, POHdr.pRowID Desc, Order_Type, Target_Date Desc, tbl.ActivityID, Status "

            ' --- Load Data ------------------------------------------
            ds = CommonFxn.GetData(strSql)
            If ds Is Nothing OrElse ds.Tables.Count < 1 Then Return Nothing
            Return ds.Tables(0)
            ' --------------------------------------------------------
        End Function

        Public Function BuildPOTnAExceptionsQuery(Optional ByVal intExceptionType As Integer = 9, Optional ByVal intAlertLevel As Int16 = 0, Optional ByVal strBPODEQUserID As String = "", Optional ByVal blnUseConfig As Boolean = True) As String
            Dim strQry As String
            Dim intBPODEQContactType As Int16

            strQry = ""

            ' --- Initialize User Variables --------------
            If Trim(strBPODEQUserID) = "" Or Not CommonFxn.GetOption("401089025") Then strBPODEQUserID = CommonFxn.User.ID
            intBPODEQContactType = CommonFxn.User.GetUserInfo(strBPODEQUserID).Rows(0).Item("ContactType")
            ' --------------------------------------------

            ' ============== Build PO Query ======================================================================
            If intBPODEQContactType > 0 Then          ' Customer And Vendor
                strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildPOTnAExceptionsView(0, 10 * intBPODEQContactType, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
                strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildPOTnAExceptionsView(1, 10 * intBPODEQContactType, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
            Else                                                    ' Employees
                ' --- Self (Exceptions) ----------------------
                If intExceptionType = 0 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildPOTnAExceptionsView(0, 0, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
                '' --- Team (Exceptions) ----------------------
                'If intExceptionType = 1 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildPOTnAExceptionsView(0, 1, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
                ' --- Coordinator (Exceptions) ---------------
                If intExceptionType = 2 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildPOTnAExceptionsView(0, 2, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
                ' --- Senior Management (Exceptions) ---------
                If intExceptionType = 3 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildPOTnAExceptionsView(0, 3, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
                '' --- Team (Intimation) ----------------------
                'If intExceptionType = 4 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildPOTnAExceptionsView(1, 1, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
                '' --- Coordinator (Intimation) ---------------
                'If intExceptionType = 5 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildPOTnAExceptionsView(1, 2, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
                '' --- Senior Management (Intimation) ---------
                'If intExceptionType = 6 Or intExceptionType = 9 Then strQry &= IIf(Trim(strQry) = "", "", " UNION ") & BuildPOTnAExceptionsView(1, 3, intAlertLevel, strBPODEQUserID, False, blnUseConfig)
                '' --------------------------------------------
            End If
            ' ============== End - Build PO Query ================================================================
            Return strQry
        End Function

        Private Function BuildPOTnAExceptionsView(ByVal intExceptionType As Int16, ByVal intInvolvedAs As Int16, Optional ByVal intAlertLevel As Int16 = 0, Optional ByVal strBPODEVUserID As String = "", Optional ByVal blnIncludeALL As Boolean = False, Optional ByVal blnUseConfig As Boolean = True) As String
            Dim strView, strDaysFieldName As String
            Dim intSQLExceptionType As Integer

            ' --- Initialize Variables -----------------------------------------------------------------------------
            If intInvolvedAs < 10 Then
                intSQLExceptionType = (IIf(intExceptionType = 1, 3, 0) + intInvolvedAs)
            Else : intSQLExceptionType = IIf(intExceptionType = 1, 8, 7)
            End If
            strDaysFieldName = IIf(intExceptionType = 1, "IntimationDays", "ExceptionDays") & intInvolvedAs
            ' ------------------------------------------------------------------------------------------------------

            ' --- Activities ---------------------------------------------------------------------------------------
            strView = " Select '045' As ActivityTypeID, 'PO Tracking' As ActivityTypeDescr, POTnA.ActivityID, Convert(char(2),'') As SubActivityID, " & _
                " " & IIf(intAlertLevel = 2, "POItemDtl.ItemID", IIf(intAlertLevel = 1, "POItemHdr.POID", "POTnA.POItemDtlRowID")) & " As _H_RowID, " & _
                " " & intSQLExceptionType & " As ExceptionType " & _
                " From POTnA "
            If blnUseConfig Then
                strView &= " Inner Join sysAlertConfig sys on sys.AlertType = '045' And sys.ActivityGenID = POTnA.ActivityID " & _
                    "           And sys." & strDaysFieldName & " is not null And sys.ActivityHCID is null "
            End If
            strView &= " Inner JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " Inner JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                " Inner JOIN GenMst gdActivity on gdActivity.pGenRowID = POTnA.ActivityID " & _
                " Where POTnA.recEnable = 1 And POItemHdr.Status < '20' And (Convert(int,POHdr.Status) < 20 Or Convert(int,POHdr.Status) >= 70) "
            ' " Where POItemHdr.Status < 50 And Convert(int,POHdr.Status) < 50 "
            If blnUseConfig Then
                If intExceptionType = 1 Then        ' Intimation
                    'strView &= " And POTnA.ActualDt is not null " & _
                    '    " And DateDiff(day, getdate(), POTnA.ActualDt) >= 0-sys." & strDaysFieldName & " " & _
                    '    " And DateDiff(day, getdate(), POTnA.ActualDt) <= 0 "
                Else                                ' Exception
                    strView &= " And DateDiff(day, getdate(), ISNULL(POTnA.PlanDt,POTnA.EstimatedDt)) <= 0-sys." & strDaysFieldName & " And POTnA.ActualDt is null "
                End If
            Else
                'If intExceptionType = 1 Then        ' Intimation
                '    strView &= " And POTnA.ActualDt is not null "
                '    If Val(arrParamString(24)) = 22 Then
                '        strView &= " And POTnA.ActualDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                '            "       And DateAdd(d, -1, POTnA.ActualDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                '    End If
                'Else                                ' Exception
                '    strView &= " And POTnA.ActualDt is null "
                '    If Val(arrParamString(24)) = 21 Then
                '        strView &= " And ISNULL(POTnA.PlanDt,POTnA.EstimatedDt) >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                '            "       And DateAdd(d, -1, ISNULL(POTnA.PlanDt,POTnA.EstimatedDt)) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                '    End If
                'End If
            End If
            Dim intBPODEVContactType, intBPODEVIsSrMgmt As Integer
            Dim strBPODEVContactID, strBPODEVAssoContactID As String
            intBPODEVContactType = 0 : intBPODEVIsSrMgmt = 0
            strBPODEVContactID = "" : strBPODEVAssoContactID = ""
            If Not blnIncludeALL Then
                If Trim(strBPODEVUserID) = "" Or Not CommonFxn.GetOption("401089025") Then strBPODEVUserID = CommonFxn.User.ID

                If intInvolvedAs >= 10 Then           ' Customer Or Vendor
                    'strBPODEVContactID = CommonFxn.User.GetUserInfo(strBPODEVUserID, intBPODEVContactType, intBPODEVIsSrMgmt, strBPODEVAssoContactID)
                    'strView &= " And POTnA.JointResponsibilityID = " & intBPODEVContactType & "  " & _
                    '    " And " & POFxn.GetUserInPOTeamCount(, , intBPODEVContactType, strBPODEVUserID, intBPODEVIsSrMgmt, strBPODEVContactID, strBPODEVAssoContactID) & " > 0 "
                ElseIf intInvolvedAs = 0 Then           ' Self
                    strView &= " And POTnA.SubTeamID in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = POTnA.SubTeamID And sd.UserID = '" & strBPODEVUserID & "') "
                Else
                    strView &= " And POTnA.SubTeamID not in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = POTnA.SubTeamID And sd.UserID = '" & strBPODEVUserID & "') "
                    If intInvolvedAs = 2 Then       ' Coordinator
                        strView &= " And POHdr.TeamID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '00' And sd.SubTeamID = POHdr.TeamID And sd.UserID = '" & strBPODEVUserID & "') "
                    ElseIf intInvolvedAs = 3 Then       ' Senior Management
                        strView &= " And '" & strBPODEVUserID & "' in (Select sd.UserID From UserTeams sd where sd.UserType = '05' And sd.UserID = '" & strBPODEVUserID & "') "
                    Else                                ' Team
                        strView &= " And ( " & _
                            "	POHdr.MRTeam in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '01' And sd.SubTeamID = POHdr.MRTeam And sd.UserID = '" & strBPODEVUserID & "') " & _
                            "	Or POHdr.QRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '03' And sd.SubTeamID = POHdr.QRID And sd.UserID = '" & strBPODEVUserID & "') " & _
                            "	Or POHdr.LRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '02' And sd.SubTeamID = POHdr.LRID And sd.UserID = '" & strBPODEVUserID & "') " & _
                            "	Or POHdr.QPAID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '04' And sd.SubTeamID = POHdr.QPAID And sd.UserID = '" & strBPODEVUserID & "') " & _
                            "   ) "
                    End If
                End If
            End If

            strView &= " Group by POTnA.ActivityID, " & _
                " " & IIf(intAlertLevel = 2, "POItemDtl.ItemID", IIf(intAlertLevel = 1, "POItemHdr.POID", "POTnA.POItemDtlRowID")) & " "
            ' ------------------------------------------------------------------------------------------------------

            ' --- Sub Activities -----------------------------------------------------------------------------------
            If intExceptionType = 1 Then        ' Intimation
                strView &= " UNION Select '045' As ActivityTypeID, 'PO Tracking' As ActivityTypeDescr, POTnA.ActivityID, POSubTnA.SubActDueID As SubActivityID, " & _
                    " " & IIf(intAlertLevel = 2, "POItemDtl.ItemID", IIf(intAlertLevel = 1, "POItemHdr.POID", "POTnA.POItemDtlRowID")) & " As _H_RowID, " & _
                    " " & intSQLExceptionType & " As ExceptionType " & _
                    " From POTnA " & _
                    " Inner Join POTnASubActDtl POSubTnA on POSubTnA.POTnAID = POTnA.pRowID "
                If blnUseConfig Then
                    strView &= " Inner Join sysAlertConfig sys on sys.AlertType = '045' And sys.ActivityGenID = POTnA.ActivityID " & _
                        "           And sys." & strDaysFieldName & " is not null And sys.ActivityHCID = POSubTnA.SubActDueID "
                End If
                strView &= " Inner JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                    " Inner JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    " Inner JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    " Inner JOIN GenMst gdAct on gdAct.pGenRowID = POTnA.ActivityID " & _
                    " Inner Join sysData22 gdSubAct on gdSubAct.GenID = '46' And Convert(int, gdSubAct.MainID) = gdAct.numVal3 And gdAct.numVal3 Between 5 And 8 And gdSubAct.SubID = POSubTnA.SubActDueID " & _
                    " Where POTnA.recEnable = 1 And POItemHdr.Status < '20' And (Convert(int,POHdr.Status) < 20 Or Convert(int,POHdr.Status) >= 70) "
                ' " Where POItemHdr.Status < 50 And Convert(int,POHdr.Status) < 50 "
                If blnUseConfig Then
                    strView &= " And POSubTnA.SubActActualDt is not null " & _
                        " And DateDiff(day, getdate(), POSubTnA.SubActActualDt) >= 0-sys." & strDaysFieldName & " " & _
                        " And DateDiff(day, getdate(), POSubTnA.SubActActualDt) <= 0 "
                Else
                    'strView &= " And POSubTnA.SubActActualDt is not null "
                    'If Val(arrParamString(24)) = 22 Then
                    '    strView &= " And POSubTnA.SubActActualDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    '        "       And DateAdd(d, -1, POSubTnA.SubActActualDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                    'End If
                End If

                If Not blnIncludeALL Then
                    If intInvolvedAs >= 10 Then           ' Customer Or Vendor
                        'strView &= " And (gdSubAct.Priviledge = " & intBPODEVContactType & " Or POSubTnA.SubActNextDueID = '99')" & _
                        '    " And " & POFxn.GetUserInPOTeamCount(, , intBPODEVContactType, strBPODEVUserID, intBPODEVIsSrMgmt, strBPODEVContactID, strBPODEVAssoContactID) & " > 0 "
                    ElseIf intInvolvedAs = 0 Then           ' Self
                        strView &= " And POTnA.SubTeamID in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = POTnA.SubTeamID And sd.UserID = '" & strBPODEVUserID & "') "
                    Else
                        strView &= " And POTnA.SubTeamID not in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = POTnA.SubTeamID And sd.UserID = '" & strBPODEVUserID & "') "
                        If intInvolvedAs = 2 Then       ' Coordinator
                            strView &= " And POHdr.TeamID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '00' And sd.SubTeamID = POHdr.TeamID And sd.UserID = '" & strBPODEVUserID & "') "
                        ElseIf intInvolvedAs = 3 Then       ' Senior Management
                            strView &= " And '" & strBPODEVUserID & "' in (Select sd.UserID From UserTeams sd where sd.UserType = '05' And sd.UserID = '" & strBPODEVUserID & "') "
                        Else                                ' Team
                            strView &= " And ( " & _
                                "	POHdr.MRTeam in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '01' And sd.SubTeamID = POHdr.MRTeam And sd.UserID = '" & strBPODEVUserID & "') " & _
                                "	Or POHdr.QRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '03' And sd.SubTeamID = POHdr.QRID And sd.UserID = '" & strBPODEVUserID & "') " & _
                                "	Or POHdr.LRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '02' And sd.SubTeamID = POHdr.LRID And sd.UserID = '" & strBPODEVUserID & "') " & _
                                    "	Or POHdr.QPAID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '04' And sd.SubTeamID = POHdr.QPAID And sd.UserID = '" & strBPODEVUserID & "') " & _
                                    "   ) "
                        End If
                    End If
                End If

                strView &= " Group by POTnA.ActivityID, POSubTnA.SubActDueID, " & _
                    " " & IIf(intAlertLevel = 2, "POItemDtl.ItemID", IIf(intAlertLevel = 1, "POItemHdr.POID", "POTnA.POItemDtlRowID")) & " "
            Else                                ' Exception
                strView &= " UNION Select '045' As ActivityTypeID, 'PO Tracking' As ActivityTypeDescr, POTnA.ActivityID, POTnA.SubActDueID As SubActivityID, " & _
                    " " & IIf(intAlertLevel = 2, "POItemDtl.ItemID", IIf(intAlertLevel = 1, "POItemHdr.POID", "POTnA.POItemDtlRowID")) & " As _H_RowID, " & _
                    " " & intSQLExceptionType & " As ExceptionType " & _
                    " From POTnA "
                If blnUseConfig Then
                    strView &= " Inner Join sysAlertConfig sys on sys.AlertType = '045' And sys.ActivityGenID = POTnA.ActivityID " & _
                        "           And sys." & strDaysFieldName & " is not null And sys.ActivityHCID = POTnA.SubActDueID "
                End If
                strView &= " Inner JOIN POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                    " Inner JOIN POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                    " Inner JOIN POHdr on POHdr.pRowID = POItemHdr.POID " & _
                    " Inner JOIN GenMst gdAct on gdAct.pGenRowID = POTnA.ActivityID " & _
                    " Inner Join sysData22 gdSubAct on gdSubAct.GenID = '46' And Convert(int, gdSubAct.MainID) = gdAct.numVal3 And gdAct.numVal3 Between 5 And 8 And gdSubAct.SubID = POTnA.SubActDueID " & _
                    " Where POTnA.recEnable = 1 And POItemHdr.Status < '20' And (Convert(int,POHdr.Status) < 20 Or Convert(int,POHdr.Status) >= 70) "
                ' " Where POItemHdr.Status < 50 And Convert(int,POHdr.Status) < 50 "
                If blnUseConfig Then
                    strView &= " And DateDiff(day, getdate(), POTnA.SubActEstimatedDt) <= 0-sys." & strDaysFieldName & " And POTnA.ActualDt is null "
                Else
                    'strView &= " And POTnA.ActualDt is null "
                    'If Val(arrParamString(24)) = 21 Then
                    '    strView &= " And POTnA.SubActEstimatedDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                    '        "       And DateAdd(d, -1, POTnA.SubActEstimatedDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                    'End If
                End If

                If Not blnIncludeALL Then
                    If intInvolvedAs >= 10 Then           ' Customer Or Vendor
                        'strView &= " And gdSubAct.Priviledge = " & intBPODEVContactType & " " & _
                        '    " And " & POFxn.GetUserInPOTeamCount(, , intBPODEVContactType, strBPODEVUserID, intBPODEVIsSrMgmt, strBPODEVContactID, strBPODEVAssoContactID) & " > 0 "
                    ElseIf intInvolvedAs = 0 Then           ' Self
                        strView &= " And POTnA.SubTeamID in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = POTnA.SubTeamID And sd.UserID = '" & strBPODEVUserID & "') "
                    Else
                        strView &= " And POTnA.SubTeamID not in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = POTnA.SubTeamID And sd.UserID = '" & strBPODEVUserID & "') "
                        If intInvolvedAs = 2 Then       ' Coordinator
                            strView &= " And POHdr.TeamID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '00' And sd.SubTeamID = POHdr.TeamID And sd.UserID = '" & strBPODEVUserID & "') "
                        ElseIf intInvolvedAs = 3 Then       ' Senior Management
                            strView &= " And '" & strBPODEVUserID & "' in (Select sd.UserID From UserTeams sd where sd.UserType = '05' And sd.UserID = '" & strBPODEVUserID & "') "
                        Else                                ' Team
                            strView &= " And ( " & _
                                "	POHdr.MRTeam in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '01' And sd.SubTeamID = POHdr.MRTeam And sd.UserID = '" & strBPODEVUserID & "') " & _
                                "	Or POHdr.QRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '03' And sd.SubTeamID = POHdr.QRID And sd.UserID = '" & strBPODEVUserID & "') " & _
                                "	Or POHdr.LRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '02' And sd.SubTeamID = POHdr.LRID And sd.UserID = '" & strBPODEVUserID & "') " & _
                                "	Or POHdr.QPAID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '04' And sd.SubTeamID = POHdr.QPAID And sd.UserID = '" & strBPODEVUserID & "') " & _
                                "   ) "
                        End If
                    End If
                End If

                strView &= " Group by POTnA.ActivityID, POTnA.SubActDueID, " & _
                    " " & IIf(intAlertLevel = 2, "POItemDtl.ItemID", IIf(intAlertLevel = 1, "POItemHdr.POID", "POTnA.POItemDtlRowID")) & " "
            End If
            ' ------------------------------------------------------------------------------------------------------
            Return strView
        End Function

        Private Sub ErrorMsg(ByVal msg As String)
            lblMsg.InnerText = msg
            lblMsg.Visible = Trim(msg) <> ""
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.TnAAlertNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('TNAALERTNAV', TnAAlertNav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------           

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
