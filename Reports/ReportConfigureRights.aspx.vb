Namespace BuyerEaseBH

    Partial Class ReportConfigureRights
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public strMoreCritarea, arrCriteria(), arrMoreCriteria, strSelectionCriteria, strOptionID As String
        Public strParamString, strParamText, arrParamString(), strValue As String

        Public ds As DataSet, dtReport, dtUser, dtTemp As DataTable
        Public intDtFormat, intLoop, intContactType As Integer
        Public blnView, blnEdit As Boolean
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public intColSize, intSelectedColPage, intTotalColPages As Integer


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

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(ReportConfigureRights))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strParamString = Trim(Request("ParamInfo"))
            strParamText = Trim(Request("ParamText"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "051")

            If Not blnView AndAlso Not blnEdit Then Response.Redirect(CommonFxn.GErrorPage)

            ' -- Advance Search String -----------------------------------------
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)

            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            intContactType = IIf(Val(arrParamString(29)) > 99, 0, Val(arrParamString(29)))
            ' -----------------------------------------------------------------

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            intColSize = 10
            intSelectedColPage = Val(Request("hdSelectedCol"))
            ' -----------------------------------------------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtReport = LoadData()
            Me.Title = "Report Configuration User List"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
        End Sub

#Region " Fill Data "
        Private Function LoadData() As DataTable
            Dim strQry As String
            ' ================================== Build Query User Report ======================================================
            strQry = "SELECT DISTINCT USR.pRowID, USR.RepID, USR.RepName, CONVERT(NVARCHAR(MAX), ISNULL(USR.ReportString,'')) As ReportString, " & _
                " ISNULL(USR.ReportGroupID,'') As ReportGroupID, ISNULL(gm.MainDescr,'') As ReportGroupName, " & _
                " CONVERT(NVARCHAR(MAX), ISNULL(USR.ReportText,'')) As ReportText, ISNULL(USR.MoreCriteria,'') As MoreCriteria, " & _
                " ISNULL(USR.AllUsers, '000') As AllUsers, USR.RecEnable, ISNULL(gm.numVal1,0) As Sqn " & _
                " FROM UserReports USR " & _
                " LEFT JOIN GenMst gm on gm.pGenRowID = USR.ReportGroupID " & _
                " LEFT JOIN vwUserReportOnDemand vw ON vw.URepID = USR.pRowID " & _
                " WHERE 1=1 "

            ' -- Quick Search ------------------------------------------
            If Trim(txtSearch.Value) <> "" OrElse Trim(arrParamString(47)) <> "" Then
                strValue = IIf(Trim(arrParamString(47)) <> "", Trim(arrParamString(47)), Trim(txtSearch.Value))
                strQry &= " AND (USR.RepName Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    "           OR USR.ReportFooter Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    "           OR gm.MainDescr Like '%" & Replace(strValue, "'", "''") & "%' " & _
                    "           OR vw.UserName LIKE '%" & Replace(strValue, "'", "''") & "%' " & _
                    "       ) "
            End If
            ' ----------------------------------------------------------

            ' -- Period ------------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1          ' 1 - Date Of Creation or Modification;
                    strQry &= " AND USR.RecDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " AND DateAdd(d, -1, USR.RecDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                Case 2          '2 - Next Due Date
                    strQry &= " AND USR.NextDue >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " AND DateAdd(d, -1, USR.NextDue) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ------------------------------------------

            ' -- Type --------------------------------------------------
            Select Case Val(arrParamString(25))
                Case 1        ' Login User
                    strQry &= " AND vw.UserID ='" & CommonFxn.User.ID & "' "
                Case Else        'All
            End Select
            '-----------------------------------------------------------

            ' -- Status ------------------------------------------------
            Select Case Val(arrParamString(26))
                Case 1        ' Enable
                    strQry &= " AND USR.recEnable = 1 "
                Case 2        ' Disable
                    strQry &= " AND  USR.RecEnable = 0 "
                Case Else        'All
            End Select
            '-----------------------------------------------------------

            ' -- User Type ---------------------------------------------
            ' 0 - Employee; 1 - Customer; 2 - Vendor
            strQry &= " AND CONVERT(INT, ISNULL(vw.ContactType,'0')) = " & intContactType & " "

            If Val(arrParamString(29)) > 99 Then
                Select Case Val(arrParamString(29))
                    Case 100                            ' Team Coordinator
                        strQry &= " AND vw.UserID in (SELECT TeamHdr.CoUserID FROM TeamHdr " & _
                                            " WHERE TeamHdr.CoUserID = vw.UserID) "

                    Case 101, 102, 103, 104, 105        ' 101~MR|102~LR|103~QR|104~QPA|105~SM
                        strQry &= " AND vw.UserID IN (SELECT sh.HeadUserID FROM SubTeamHeader sh " & _
                                            " WHERE CONVERT(INT,sh.UserType) = " & (Val(arrParamString(29)) - 100) & " " & _
                                            " AND sh.HeadUserID = vw.UserID) "
                    Case 106                            ' Other
                        strQry &= " AND vw.UserID IN (SELECT sh.HeadUserID FROM SubTeamHeader sh " & _
                                            " WHERE CONVERT(INT,UserType) NOT IN (1,2,3,4,5) " & _
                                            " AND sh.HeadUserID = vw.UserID) "
                End Select
            End If
            '-----------------------------------------------------------

            ' -- On Demand ---------------------------------------------
            If Trim(arrParamString(45)) <> "" Then
                strQry &= " AND vw.UserName LIKE ('%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') "
            End If
            '-----------------------------------------------------------

            ' Report Name
            strQry &= FrontObject.GetMultiSelectionHelp("USR.RepID", Trim(arrParamString(86)))

            ' Report Group Name
            strQry &= FrontObject.GetMultiSelectionHelp("USR.ReportGroupID", Trim(arrParamString(87)))

            'strQry &= " ORDER BY ISNULL(gm.numVal1,0), ISNULL(gm.MainDescr,''), USR.RepName "
            ' ===================================================================================================================

            strQry = " WITH ROW_TABLE AS " & _
             "      ( " & _
             "           SELECT v.*, ROW_NUMBER() OVER(ORDER BY Sqn, ReportGroupName, RepName) AS RowNumber " & _
             "           FROM (" & strQry & ") v " & _
             "        " & _
             "      ) " & _
             "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
             "   FROM ROW_TABLE " & _
             "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
             "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
             " ORDER BY RowNumber "
            ' --------------------------------------------------------


            ' ================================== Build Query User Report On Demand ==============================================
            strQry &= "         " & Chr(253) & "            " & _
                      " SELECT URD.pRowID, IsNull(URD.URepID,'') As URepID, ISNULL(UMSt.UserName,'') As UserName,  " & _
                      " ISNULL(URD.UserID,'') As UserID, ISNULL(URD.ShownType,'') As ShownType,  URD.recDirty,  " & _
                      " URD.recEnable, URD.recUser, URD.recDt, 0 As RemoveFlag " & _
                      " FROM UserReportonDemand URD " & _
                      " LEFT JOIN Usermaster UMSt On UMSt.pUserID = URD.UserID " & _
                      " LEFT JOIN AssoHeader ahdr on ahdr.pRowID = UMSt.fContactID  " & _
                      " WHERE 1=1 "

            ' Include User => 0~All|1~Enable|2~Disable
            If Val(arrParamString(27)) > 0 Then strQry &= " AND UMSt.RecEnable = " & IIf(Val(arrParamString(27)) > 1, 0, 1) & " "

            ' 0 - Employee; 1 - Customer; 2 - Vendor
            strQry &= " AND CONVERT(INT, ISNULL(ahdr.AssociateTypeID,'0')) = " & intContactType & " "

            If Val(arrParamString(29)) > 99 Then
                Select Case Val(arrParamString(29))
                    Case 100                            ' Team Coordinator
                        strQry &= " AND UMSt.pUserID in (SELECT TeamHdr.CoUserID FROM TeamHdr " & _
                                            " WHERE TeamHdr.CoUserID =  UMSt.pUserID) "

                    Case 101, 102, 103, 104, 105        ' 101~MR|102~LR|103~QR|104~QPA|105~SM
                        strQry &= " AND UMSt.pUserID IN (SELECT sh.HeadUserID FROM SubTeamHeader sh " & _
                                            " WHERE CONVERT(INT,sh.UserType) = " & (Val(arrParamString(29)) - 100) & " " & _
                                            " AND sh.HeadUserID =  UMSt.pUserID) "
                    Case 106                            ' Other
                        strQry &= " AND UMSt.pUserID IN (SELECT sh.HeadUserID FROM SubTeamHeader sh " & _
                                            " WHERE CONVERT(INT,UserType) NOT IN (1,2,3,4,5) " & _
                                            " AND sh.HeadUserID =  UMSt.pUserID) "
                End Select
            End If
            ' ===================================================================================================================

            ' ================================== Build Query User Master ========================================================
            strQry &= "         " & Chr(253) & "            " & _
                " SELECT um.pUserID, um.UserName, Convert(int,ISNULL(ah.AssociateTypeID,'0')) As ContactType " & _
                " FROM UserMaster um " & _
                " LEFT JOIN AssoHeader ah on ah.pRowID = um.fContactID  " & _
                " WHERE 1=1 "

            ' Include User => 0~All|1~Enable|2~Disable
            If Val(arrParamString(27)) > 0 Then strQry &= " AND um.RecEnable = " & IIf(Val(arrParamString(27)) > 1, 0, 1) & " "

            ' 0 - Employee; 1 - Customer; 2 - Vendor
            strQry &= " AND CONVERT(INT, ISNULL(ah.AssociateTypeID,'0')) = " & intContactType & " "

            If Val(arrParamString(29)) > 99 Then
                Select Case Val(arrParamString(29))
                    Case 100                            ' Team Coordinator
                        strQry &= " AND um.pUserID in (SELECT TeamHdr.CoUserID FROM TeamHdr " & _
                                            " WHERE TeamHdr.CoUserID =  um.pUserID) "

                    Case 101, 102, 103, 104, 105        ' 101~MR|102~LR|103~QR|104~QPA|105~SM
                        strQry &= " AND um.pUserID IN (SELECT sh.HeadUserID FROM SubTeamHeader sh " & _
                                            " WHERE CONVERT(INT,sh.UserType) = " & (Val(arrParamString(29)) - 100) & " " & _
                                            " AND sh.HeadUserID =  um.pUserID) "
                    Case 106                            ' Other
                        strQry &= " AND um.pUserID IN (SELECT sh.HeadUserID FROM SubTeamHeader sh " & _
                                            " WHERE CONVERT(INT,UserType) NOT IN (1,2,3,4,5) " & _
                                            " AND sh.HeadUserID =  um.pUserID) "
                End Select
            End If

            ' Customer
            strQry &= FrontObject.GetMultiSelectionHelp("um.fContactID", Trim(arrParamString(81)))

            ' Vendor
            strQry &= FrontObject.GetMultiSelectionHelp("um.fContactID", Trim(arrParamString(82)))

            ' Buyer
            strValue = " AND ah.pRowID IN (SELECT aa.AssoID FROM AssoContact ac WHERE ac.AssoID = ah.pRowID ##WHERE##) "
            strQry &= FrontObject.GetMultiSelectionHelp("ac.pRowID", Trim(arrParamString(83)), strValue)

            ' Department
            strValue = " AND ah.pRowID IN (SELECT aa.AssoID FROM AssoDepartment aa WHERE aa.AssoID = ah.pRowID ##WHERE##) "
            strQry &= FrontObject.GetMultiSelectionHelp("aa.pRowID", Trim(arrParamString(84)), strValue)

            ' Vendor Zone
            strValue = " AND ah.pRowID IN (SELECT aAddr.AssoID FROM AssoAddress aAddr WHERE aAddr.AssoID = ah.pRowID AND aAddr.AddrType = '01' ##WHERE##) "
            strQry &= FrontObject.GetMultiSelectionHelp("aAddr.ZoneID", Trim(arrParamString(85)), strValue)

            ' User
            strQry &= FrontObject.GetMultiSelectionHelp("um.pUserID", Trim(arrParamString(88)))

            strQry &= " ORDER BY UserName "
            ' ===================================================================================================================

            ds = CommonFxn.GetData(strQry)
            LoadData = ds.Tables(0)
            If ds.Tables.Count > 1 Then dtTemp = ds.Tables(1)
            If ds.Tables.Count > 2 Then dtUser = ds.Tables(2)

            '----- To Compute Total Number of Pages --------------------
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If ds.Tables(0).Rows.Count > 0 Then intTotalPages = Val(ds.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            '-----------------------------------------------------------

            '----- To Compute Total Number of Column -------------------
            intRemainder = 0
            intTotalColPages = System.Math.DivRem(dtUser.Rows.Count, intColSize, intRemainder)
            If intRemainder > 0 Then intTotalColPages += 1
            intSelectedColPage = System.Math.Max(0, System.Math.Min(intSelectedColPage, intTotalColPages - 1))
            '-----------------------------------------------------------
        End Function

        Public Sub FillGrid()
            Dim strAnchor, strAnchorRep, strImagePath, strImageName, strAllUser, strReportGroup, strReportID, strUserID As String
            Dim iCol, intStartCol As Integer
            Dim drUser() As DataRow
            strReportID = "" : strUserID = ""
            strImagePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/"

            If IsNothing(dtReport) OrElse dtReport.Rows.Count < 1 OrElse IsNothing(dtUser) OrElse dtUser.Rows.Count < 1 Then Exit Sub
            intStartCol = (intSelectedColPage * intColSize)
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            '--------------------Put Column Headings--------------------------------------->
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderTopSilver'>Report Name</td>")

            For iCol = intStartCol To dtUser.Rows.Count - 1
                If iCol >= ((intSelectedColPage + 1) * intColSize) Then Exit For

                If intSelectedColPage > 0 And iCol = intStartCol Then
                    Response.Write("<td nowrap width = '1%' align='left' valign='middle' class='silver Bold XXSmall BorderTopSilver'> ")
                    Response.Write("&nbsp;<img src='" & strImagePath & "move_first.gif' alt ='Previous' style='cursor:pointer' onclick='ChangeColIndex(" & "7" & ")' />&nbsp;&nbsp;&nbsp;</td>")
                End If

                Response.Write("<td align='center' width = '1%' valign='middle' class='silver Bold XXSmall " & IIf(iCol >= ((intSelectedColPage + 1) * intColSize) - 1 AndAlso iCol <> dtUser.Rows.Count - 1, "", IIf(iCol < dtUser.Rows.Count - 1, "BorderRightWhite", "BorderRightSilver")) & " BorderTopSilver'>")
                Response.Write("" & Replace(Trim(dtUser.Rows(iCol).Item("UserName")), " ", "<br/>") & "")
                Response.Write("</td>")
                If iCol >= ((intSelectedColPage + 1) * intColSize) - 1 AndAlso iCol <> dtUser.Rows.Count - 1 Then
                    Response.Write("<td nowrap width = '1%' align='right' valign='middle' class='silver Bold XXSmall BorderTopSilver'> ")
                    Response.Write("&nbsp;&nbsp;&nbsp;<img src='" & strImagePath & "move_last.gif' alt ='Next' style='cursor:pointer'  onclick='ChangeColIndex(" & "1" & ")' />&nbsp;")
                    Response.Write("</td>")
                End If
            Next
            Response.Write("</tr>")

            strReportGroup = ""
            For intLoop = 0 To dtReport.Rows.Count - 1

                strAllUser = dtReport.Rows(intLoop).Item("AllUsers") : strReportID = dtReport.Rows(intLoop).Item("pRowID")

                strAnchorRep = Trim(dtReport.Rows(intLoop).Item("RepID")) & "|" & FrontObject.FixURL(Trim(dtReport.Rows(intLoop).Item("RepName")), False) & "|" & _
                       Trim(strReportID) & "|" & FrontObject.FixURL(Trim(dtReport.Rows(intLoop).Item("ReportString")), False) & "|" & _
                       FrontObject.FixURL(Trim(dtReport.Rows(intLoop).Item("ReportText")), False) & "|" & FrontObject.FixURL(Trim(dtReport.Rows(intLoop).Item("MoreCriteria")), False)

                strAnchorRep = "javascript:jsCallMasterForm(" & Chr(34) & "REPCONFIG" & Chr(34) & ", " & Chr(34) & strAnchorRep & Chr(34) & ")"
                '------------------Report Name----------------------------'
                Response.Write("<tr>")
                If Trim(dtReport.Rows(intLoop).Item("ReportGroupName")) <> "" AndAlso Trim(dtReport.Rows(intLoop).Item("ReportGroupName")) <> Trim(strReportGroup) Then
                    strReportGroup = Trim(dtReport.Rows(intLoop).Item("ReportGroupName"))
                    Response.Write("<td nowrap class='BorderLeft BorderRight BorderBottomSilver' colspan='" & dtUser.Rows.Count + 2 & "'>")
                    Response.Write("<a class='questions Bold' href='" & strAnchorRep & "' >&nbsp;" & Trim(dtReport.Rows(intLoop).Item("ReportGroupName")) & "</a>")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                    Response.Write("<tr>")
                End If

                Response.Write("<td nowrap class='BorderLeft BorderRight BorderBottomSilver'>")
                If Trim(dtReport.Rows(intLoop).Item("ReportGroupName")) <> "" Then Response.Write("&nbsp;&nbsp;&nbsp;")
                Response.Write("<a class='questions' " & IIf(dtReport.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorRep & "' >&nbsp;" & dtReport.Rows(intLoop).Item("RepName") & " </a>")
                Response.Write("&nbsp;</td>")
                '---------------------------------------------------------'
                For iCol = intStartCol To dtUser.Rows.Count - 1
                    If iCol >= ((intSelectedColPage + 1) * intColSize) Then Exit For

                    strAnchor = "" : strUserID = dtUser.Rows(iCol).Item("pUserID")
                    Response.Write("<td align='center' width = '1%' valign='top'" & IIf((iCol >= ((intSelectedColPage + 1) * intColSize) - 1 AndAlso iCol <> dtUser.Rows.Count - 1) OrElse intSelectedColPage > 0 And iCol = intStartCol, "colspan='2'", "") & " class='BorderRight BorderBottomSilver'>")

                    If Val(strAllUser) < 1 Then
                        drUser = dtTemp.Select("URepID = '" & strReportID & "' AND UserID = '" & strUserID & "'")
                        If blnEdit Then
                            strImageName = IIf(drUser.Length > 0, "checkbox_tick.gif", "checkbox_empty.gif")
                            strAnchor = "javascript:jsAddReportUser_SaveViaAjax(" & Chr(34) & strReportID & Chr(34) & "," & Chr(34) & strUserID & Chr(34) & ",this);"
                        Else
                            strImageName = IIf(drUser.Length > 0, "accept.gif", "")
                    End If
                    Else
                        If blnEdit Then
                            strImageName = IIf(Val(Mid(strAllUser, (intContactType + 1), 1)) > 0 AndAlso Val(dtUser.Rows(iCol).Item("ContactType")) = intContactType, "check-grey-th.gif", "checkbox_half.gif")
                        Else
                            strImageName = IIf(Val(Mid(strAllUser, (intContactType + 1), 1)) > 0 AndAlso Val(dtUser.Rows(iCol).Item("ContactType")) = intContactType, "accept.gif", "")
                        End If
                    End If

                    If Trim(strImageName) <> "" Then
                        Response.Write("<img id='imgUserDetail_" & intLoop & "_" & iCol & "' name='imgUserDetail_" & intLoop & "_" & iCol & "' " & _
                            " src='" & strImagePath & strImageName & "' " & _
                            " " & IIf(Trim(strAnchor) <> "", " onclick='" & strAnchor & "' ", "") & " " & _
                            " style='" & IIf(Trim(strAnchor) <> "", "cursor:pointer", "") & "'/>")
                    Else
                        Response.Write("&nbsp;")
                    End If
                    Response.Write("</td>")
                Next
                Response.Write("</tr>")
            Next
            Response.Write("</table>")
        End Sub
#End Region

#Region " Save Via Ajax "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.ReadWrite)> _
        Public Function AddReportUser_SaveViaAjax(ByVal sStatus As String, ByVal sURepID As String, ByVal sUserID As String) As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            Dim iVal As Integer
            Dim sQry, sNewID As String

            ' ---- Identify Visibility Status --------------------------------------
            iVal = FrontObject.IconicStatus_ID(sStatus, FrontCommon.IconListType.Checkbox)
            iVal = ((iVal + 1) Mod 2)
            ' ----------------------------------------------------------------------

            ' ---- Build Qry -------------------------------------------------------
            sQry = ""
            If iVal > 0 Then
                sNewID = FrontObject.RetrieveInfo("UserReportonDemand", " URepID = '" & Trim(Replace(sURepID, "'", "''")) & "' AND UserID = '" & sUserID & "' ", "pRowID")
                If Trim(sNewID) = "" Then
                    sNewID = CommonFxn.GenerateNewID("UserReportonDemand")
                    sQry = "INSERT INTO UserReportonDemand (pRowID, LocID, URepID, UserID, ShownType, recDirty, recEnable, recUser, recDt) " & _
                        " VALUES('" & sNewID & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & Trim(sURepID) & "','" & Trim(sUserID) & "', 0, 1, 1, '" & CommonFxn.User.ID & "', GETDATE() ) "
                End If
            Else
                sQry = "Delete From UserReportonDemand " & _
                   " Where URepID = '" & Trim(sURepID) & "' AND UserID = '" & Trim(sUserID) & "' "
            End If
            ' ----------------------------------------------------------------------

            ' ----------------------------------------------------------------------
            If Trim(sQry) <> "" Then If CommonFxn.ExecuteQuery(sQry) < 0 Then Return ""
            ' ----------------------------------------------------------------------

            ' ---- Identify Visibility Icon ----------------------------------------
            sStatus = FrontObject.IconicStatus_Icon(iVal, FrontCommon.IconListType.Checkbox)
            ' ----------------------------------------------------------------------
            Return sStatus
        End Function
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ReportConfigureRights,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('REPORTCONFIGURERIGHTS', ReportConfigureRights, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '------------------------------------------------------------------------

            '---- Global Variable Intialization for C1 Wondow Object ---------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Set Report Rights ------------------------------------------------------
            sbScript.Append("function jsAddReportUser_SaveViaAjax(sURepID, sUserID, obj){" & vbNewLine)
            sbScript.Append("  if (AjaxObj == null) return;" & vbNewLine)
            sbScript.Append("  if (obj == null || sURepID == '' || sUserID == '') return;" & vbNewLine)
            sbScript.Append("  var sRtnVal; " & vbNewLine)
            sbScript.Append("  sRtnVal = AjaxObj.AddReportUser_SaveViaAjax(obj.src, sURepID, sUserID);" & vbNewLine)
            sbScript.Append("  if (sRtnVal == null || sRtnVal.value == null || sRtnVal.value == '' ){" & vbNewLine)
            sbScript.Append("    alert('Error.Could not update Report Group.');" & vbNewLine)
            sbScript.Append("  } " & vbNewLine)
            sbScript.Append("  else { " & vbNewLine)
            sbScript.Append("    obj.src = sRtnVal.value; " & vbNewLine)
            sbScript.Append("  }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '-------------------------------------------------------------------------------

            ' ---- Change Column Index ---------------------------------------------
            sbScript.Append("function ChangeColIndex(iAction){" & vbNewLine)
            sbScript.Append("  var strVal = 0;" & vbNewLine)
            sbScript.Append("  strVal = GetValueByID('hdSelectedCol');" & vbNewLine)
            sbScript.Append("  SetValueByID('hdSelectedCol','', (iAction == 1 ? getInteger(strVal) + 1 : getInteger(strVal) - 1));" & vbNewLine)
            sbScript.Append("  SetAttributeByID('" & btnPageReload.ClientID & "','','click','');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace
