Namespace BuyerEaseBH
    Partial Class PMEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public DataSet As DataSet
        Public dtHdr, dtVendor, dtMRTeam, dtActivity As DataTable
        Public strOptionID, strpRowID, strAuditLog As String
        Public intDtFormat, intMode, intCloseMe As Integer
        Public blnRefresh, blnEdit, blnFile, blnClose, blnReOpen, blnFuturistic As Boolean

        'Lalit      26-May-2008     Addition        Declaration of PoFxn Variable
        Public POFxn As POClass
        '------------------------------------------------------------------------

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            'Lalit      26-May-2008     Addition        Declaration of PoFxn object
            POFxn = New POClass(CommonFxn)
            '----------------------------------------------------------------------
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))

            If Trim(Request("hdPMRowID")) <> "" Then strpRowID = Trim(Request("hdPMRowID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg()

            btnSubmit.Attributes.Add("onclick", "return callSubmit()")

            Me.Title = IIf(Trim(dtHdr.Rows(0).Item("TeamID")) = "", "Product Development Group", Trim(dtHdr.Rows(0).Item("Team")))

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " L O A D          D A T A "

        Private Function LoadDataTables() As Boolean
            Dim strQry As String
            Dim drTemp As DataRow


            strQry = " Select PTH.pRowID, PTH.ProjectDescr, PTH.CreationDate, " & _
                     " PTH.Status, PTH.BuyerContact, PTH.TargetDate, " & _
                     " ISNULL(PTH.TeamID,'') As TeamID, ISNULL(PTH.CustomerID,'') As CustomerID, " & _
                     " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(TH.TeamDescr,'') As Team , " & _
                     " PTH.StatusRemarks, " & _
                     " /* ------ Misc -----------------------------*/  " & _
                     " DateAdd(ss,1,PTH.recAddDt) As recAddDt, DateAdd(ss,1,PTH.recDt) As recDt, " & _
                     " ISNULL(um.UserName,'') As recUserName, " & _
                     " ISNULL(Addum.UserName,'') As recAddUserName " & _
                     " From ProjectTrackerHdr PTH " & _
                     " Left Join AssoHeader Cust On Cust.pRowID = PTH.CustomerID " & _
                     " Left Join TeamHdr TH On TH.pRowID = PTH.TeamID " & _
                     " Left Join UserMaster um On um.pUserID = PTH.recUser " & _
                     " Left Join UserMaster Addum On Addum.pUserID = PTH.recAddUser " & _
                     " Where PTH.pRowID = '" & Trim(strpRowID) & "'"

            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)

            If dtHdr.Rows.Count < 1 Then
                intMode = 1
                strpRowID = ""
                drTemp = dtHdr.NewRow()
                drTemp("pRowID") = ""
                drTemp("ProjectDescr") = ""
                drTemp("CreationDate") = Now()
                drTemp("Status") = "00"
                drTemp("CustomerID") = ""
                drTemp("Customer") = ""
                drTemp("BuyerContact") = ""
                drTemp("TargetDate") = DBNull.Value
                drTemp("TeamID") = ""
                drTemp("Team") = ""
                drTemp("StatusRemarks") = ""
                dtHdr.Rows.Add(drTemp)

                btnFile.Visible = False
                btnClose.Visible = False
                btnReOpen.Visible = False
            Else
                intMode = 0
                '----- Audit Log --------------------------------------------------
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                '------------------------------------------------------------------
            End If

            ' -- Load Vendor --------------------------------------------------
            strQry = " Select PTVen.pRowID, PTVen.HdrID, " & _
                " ISNULL(PTVen.VendorID,'') As VendorID, " & _
                " ISNULL(AssoVen.DisplayName,'') As VendorName, " & _
                " PTVen.chkActive, 0 as RemoveFlag " & _
                " From ProjectTrackerVendor PTVen " & _
                " Inner Join AssoHeader AssoVen On AssoVen.pRowID = PTVen.VendorID " & _
                " Where PTVen.HdrID = '" & Trim(strpRowID) & "' " & _
                " Order by PTVen.pRowID "
            ' -----------------------------------------------------------------

            ' -- Load MR ------------------------------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select PTmr.pRowID, PTmr.HdrID, PTmr.MRID, " & _
                " ISNULL(um.UserName,'') As MRTeamName, " & _
                " PTmr.ProjectLead, 0 as RemoveFlag " & _
                " From ProjectTrackerMR PTmr " & _
                " Inner Join SubTeamHdr stHdr on stHdr.pRowID = PTmr.MRID " & _
                " Inner Join UserMaster um on um.pUserID = stHdr.HeadUserID " & _
                " Where PTmr.HdrID = '" & Trim(strpRowID) & "' " & _
                " Order by PTmr.pRowID "
            ' -----------------------------------------------------------------

            ' -- Load Activity ------------------------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select PTAct.pRowID, ISNULL(PTAct.GroupActivityID,'') As GroupActivityID, " & _
                " ISNULL(GrpActMst.GroupActivity,'') As GroupActivity, " & _
                " PTAct.ActivityDesc, PTAct.ActivityType, " & _
                " ISNULL(venAct.pRowID,'') As venActRowID, " & _
                " ISNULL(venAct.ActivityID,'') As ActivityID, " & _
                " ISNULL(Asso.DisplayName,'') As VendorName, " & _
                " Lvl1StartDate = Case ISNULL(venAct.pRowID,'') " & _
                "   When '' Then PTAct.StartDate " & _
                "   Else (Select Min(StartDate) As StartDt " & _
                "           From ProjectTrackerVendorActivity " & _
                "           Where HdrID = PTAct.HdrID " & _
                "           And ActivityID = PTAct.pRowID " & _
                "           And IsSelect = 1) " & _
                "   End, " & _
                " Lvl1EndDate = Case ISNULL(venAct.pRowID,'') " & _
                "   When '' Then PTAct.EndDate " & _
                "   Else (Select Max(EndDate) As StartDt " & _
                "           From ProjectTrackerVendorActivity " & _
                "           Where HdrID = PTAct.HdrID " & _
                "           And ActivityID = PTAct.pRowID " & _
                "           And IsSelect = 1) " & _
                "   End, " & _
                " Lvl1CompletionDate = Case ISNULL(venAct.pRowID,'') " & _
                "   When '' Then PTAct.CompletionDate " & _
                "   Else Case (Select Count(*) As RCount " & _
                "               From ProjectTrackerVendorActivity " & _
                "               Where HdrID = PTAct.HdrID And ActivityID = PTAct.pRowID " & _
                "               And IsSelect = 1 And CompletionDate is null) " & _
                "       When 0 Then (Select Max(CompletionDate) As CompletionDate " & _
                "                       From ProjectTrackerVendorActivity " & _
                "                       Where HdrID = PTAct.HdrID " & _
                "                       And ActivityID = PTAct.pRowID " & _
                "                       And IsSelect = 1) " & _
                "       Else Null " & _
                "       End " & _
                "   End, " & _
                " venAct.StartDate As Lvl2StartDate, venAct.EndDate As Lvl2EndDate, " & _
                " venAct.CompletionDate As Lvl2CompletionDate " & _
                " From ProjectTrackerActivity PTAct " & _
                " Left Join ProjectTrackerGroupActivityMst GrpActMst " & _
                "           On GrpActMst.pRowID = PTAct.GroupActivityID " & _
                "           And GrpActMst.HdrID = PTAct.HdrID " & _
                " Left Join ProjectTrackerVendorActivity venAct " & _
                "           On venAct.ActivityID = PTAct.pRowID " & _
                "           And venAct.IsSelect = 1 " & _
                " Left Join ProjectTrackerVendor ven On ven.pRowID = venAct.VendorRowID " & _
                " Left Join AssoHeader Asso On Asso.pRowID = ven.VendorID " & _
                " Where PTAct.HdrID = '" & Trim(strpRowID) & "' " & _
                " Order by GrpActMst.SeqNo, /*ActivityID, Lvl2StartDate, venActRowID*/ " & _
                " Case ISNULL(venAct.pRowID,'') When '' Then PTAct.StartDate Else (Select Min(StartDate) As StartDt            From ProjectTrackerVendorActivity            Where HdrID = PTAct.HdrID            And ActivityID = PTAct.pRowID            And IsSelect = 1) End,  " & _
                " Case ISNULL(venAct.pRowID,'') When '' Then PTAct.EndDate Else (Select Max(EndDate) As StartDt            From ProjectTrackerVendorActivity            Where HdrID = PTAct.HdrID            And ActivityID = PTAct.pRowID            And IsSelect = 1) End, " & _
                " Case ISNULL(venAct.pRowID,'') When '' Then PTAct.CompletionDate Else Case (Select Count(*) As RCount                From ProjectTrackerVendorActivity                Where HdrID = PTAct.HdrID And ActivityID = PTAct.pRowID                And IsSelect = 1 And CompletionDate is null)        When 0 Then (Select Max(CompletionDate) As CompletionDate                        From ProjectTrackerVendorActivity                        Where HdrID = PTAct.HdrID                        And ActivityID = PTAct.pRowID                        And IsSelect = 1)        Else Null        End End, " & _
                " Lvl2StartDate, Lvl2EndDate, Lvl2CompletionDate "
            ' -----------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtVendor = DataSet.Tables(0)
            dtMRTeam = DataSet.Tables(1)
            dtActivity = DataSet.Tables(2)
            ' -----------------------------------------------------------------

            ' ---- Set Mode ----------------------------------------------------
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnFile = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")
            blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "041")
            blnReOpen = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "051")
            blnFuturistic = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "061")

            If intMode = 1 Then
                If CommonFxn.User.ContactType > 0 Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
            Else
                intMode = IIf(blnEdit, 2, 0)
            End If

            '-----------------------------------------
            btnSubmit.Visible = intMode > 0 And (dtHdr.Rows(0).Item("Status") = "00" Or dtHdr.Rows(0).Item("Status") = "40")
            btnFile.Visible = blnFile And (dtHdr.Rows(0).Item("Status") = "00" Or dtHdr.Rows(0).Item("Status") = "40")
            btnClose.Visible = blnClose And (dtHdr.Rows(0).Item("Status") = "00" Or dtHdr.Rows(0).Item("Status") = "40")
            btnFuture.Visible = blnFuturistic And (dtHdr.Rows(0).Item("Status") = "00" Or dtHdr.Rows(0).Item("Status") = "40")
            btnReOpen.Visible = blnReOpen And (dtHdr.Rows(0).Item("Status") = "20" Or dtHdr.Rows(0).Item("Status") = "30" Or dtHdr.Rows(0).Item("Status") = "60")
            If (dtHdr.Rows(0).Item("Status") = "20" Or dtHdr.Rows(0).Item("Status") = "30" Or dtHdr.Rows(0).Item("Status") = "60") Then
                intMode = 0
            End If
            Return True
        End Function

#End Region

#Region " F I L L        A C T I V I T Y         G R I D "
        Public Sub FillActivityGrid()
            Dim intLoop As Integer
            Dim strGroupActID, strActID, strAnchor, strValue As String

            strGroupActID = "" : strActID = "" : strAnchor = "" : strValue = ""

            If IsNothing(dtActivity) Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr class='silver' style='height:24'>")
            Response.Write("<td nowrap align='left' valign='middle' colspan='6' class='BorderTopSilver BorderLeftSilver'>&nbsp;")
            Response.Write("<a id='Activity' class='Questions Bold SmallCaps' href='#Top'>Activity(s)</a>")
            Response.Write("</td>")

            '--Seq... & Add Button-----------------------
            Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver' colspan='2'>&nbsp;")
            If intMode <> 0 Then
                Response.Write("<input id='btnSeq' class='InputButton AncHomePage' type='button' value='Seq...' onclick='javascript:OpenSeqForm()' name='btnSeq' />&nbsp;&nbsp;")
                Response.Write("<input id='btnAddActivity' class='InputButton AncHomePage' type='button' value='Add' onclick='javascript:OpenActivityForm(" & Chr(34) & Chr(34) & "," & Chr(34) & Chr(34) & ")' name='btnAddActivity' />&nbsp;")
            End If
            Response.Write("<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            '--------------------------------------------
            Response.Write("</tr>")

            '--Column Headings --------------------------
            Response.Write("<tr class='silver' style='height:24'>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderTopSilver BorderLeftSilver XXSmall Bold BorderBottomSilver' colspan='4' style='width :60%'>Activity</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderTopSilver BorderLeftSilver XXSmall Bold BorderBottomSilver' style='width :10%'>Start<br />Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderTopSilver BorderLeftSilver XXSmall Bold BorderBottomSilver' style='width :10%'>End<br />Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderTopSilver BorderLeftSilver XXSmall Bold BorderBottomSilver' style='width :10%'>Completion<br />Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='BorderTopSilver BorderLeftSilver BorderRightSilver XXSmall Bold BorderBottomSilver' style='width :10%'>Comments</td>")
            Response.Write("</tr>")
            '--------------------------------------------

            '--------------------------------------------
            For intLoop = 0 To dtActivity.Rows.Count - 1

                strAnchor = "javascript:OpenActivityForm(" & Chr(34) & Trim(dtActivity.Rows(intLoop).Item("pRowID")) & Chr(34) & "," & Chr(34) & Chr(34) & ")"
                ' -- Group Activity -----------------------------
                If Trim(dtActivity.Rows(intLoop).Item("GroupActivity")) <> "" Then
                    If strGroupActID <> Trim(dtActivity.Rows(intLoop).Item("GroupActivityID")) Then
                        Response.Write("<tr class='bg7' style='height:24' >")
                        Response.Write("<td align='left' valign='middle' class='BorderTop BorderLeftSilver Questions BorderRightSilver Bold' colspan='8' style='width :100%'>")
                        Response.Write(" " & Replace(Trim(dtActivity.Rows(intLoop).Item("GroupActivity")), "'", "&#39;") & " ")
                        Response.Write("</td>")
                        Response.Write("</tr>")
                    End If
                End If
                ' -----------------------------------------------
                strGroupActID = Trim(dtActivity.Rows(intLoop).Item("GroupActivityID"))

                ' -- Activity -----------------------------------
                If strGroupActID = Trim(dtActivity.Rows(intLoop).Item("GroupActivityID")) Then
                    If strActID <> Trim(dtActivity.Rows(intLoop).Item("pRowID")) Then
                        Response.Write("<tr class='bg14' style='height:24' >")
                        Response.Write("<td align='left' valign='middle' class='BorderTop BorderLeftSilver ' colspan='4' style='width :60%'>")
                        'Response.Write("&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;")
                        Response.Write("<a class='AncHomePage XXSmall' href='" & strAnchor & "'> " & Replace(Trim(dtActivity.Rows(intLoop).Item("ActivityDesc")), "'", "&#39;") & " </a>")
                        Response.Write("</td>")

                        Response.Write("<td align='left' valign='middle' class='BorderTop BorderLeft XXSmall ' style='width :10%'>")
                        Response.Write("" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intLoop).Item("Lvl1StartDate"), intDtFormat) & "")
                        Response.Write("<input id='txtStartDt' name='txtStartDt' type='hidden' value= '" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intLoop).Item("Lvl1StartDate"), intDtFormat) & "' >")
                        'If intMode > 0 And dtActivity.Rows(intLoop).Item("ActivityID") <> Trim(dtActivity.Rows(intLoop).Item("pRowID")) Then
                        '    Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:MyShowCalendar('txtStartDt'," & intLoop & ") alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
                        'End If
                        Response.Write("&nbsp;</td>")

                        Response.Write("<td align='left' valign='middle' class='BorderTop BorderLeft XXSmall' style='width :10%'>")
                        Response.Write("" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intLoop).Item("Lvl1EndDate"), intDtFormat) & "")
                        Response.Write("<input id='txtEndDt' name='txtEndDt' type='hidden' value= '" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intLoop).Item("Lvl1EndDate"), intDtFormat) & "' >")
                        'If intMode > 0 And dtActivity.Rows(intLoop).Item("ActivityID") <> Trim(dtActivity.Rows(intLoop).Item("pRowID")) Then
                        '    Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:MyShowCalendar('txtEndDt'," & intLoop & ") alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
                        'End If
                        Response.Write("&nbsp;</td>")

                        Response.Write("<td align='left' valign='middle' class='BorderTop BorderLeft XXSmall' style='width :10%'>")
                        Response.Write("" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intLoop).Item("Lvl1CompletionDate"), intDtFormat) & "")
                        Response.Write("<input id='txtCompleteDt' name='txtCompleteDt' type='hidden' value= '" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intLoop).Item("Lvl1CompletionDate"), intDtFormat) & "' >")
                        'If intMode > 0 And dtActivity.Rows(intLoop).Item("ActivityID") <> Trim(dtActivity.Rows(intLoop).Item("pRowID")) Then
                        '    Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:MyShowCalendar('txtCompleteDt'," & intLoop & ") alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
                        'End If
                        Response.Write("&nbsp;</td>")

                        Response.Write("<td align='center' valign='middle' class='BorderTop BorderLeft BorderRightSilver' style='width :10%'>")
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                        Response.Write("<IMG style='CURSOR: pointer' alt='Comments' src='" & strValue & "' onclick='javascript:CallComments(" & Chr(34) & Trim(dtActivity.Rows(intLoop).Item("pRowID")) & Chr(34) & ", " & Chr(34) & "92" & Chr(34) & ", " & Chr(34) & Replace(Trim(dtHdr.Rows(0).Item("ProjectDescr")), "'", "&#39;") & " -> " & IIf(Trim(dtActivity.Rows(intLoop).Item("GroupActivity")) = "", "", Replace(Trim(dtActivity.Rows(intLoop).Item("GroupActivity")), "'", "&#39;") & " -> ") & Replace(Trim(dtActivity.Rows(intLoop).Item("ActivityDesc")), "'", "&#39;") & Chr(34) & ")'>")
                        Response.Write("&nbsp;")
                        Response.Write("</td>")

                        Response.Write("</tr>")
                    End If
                End If
                ' -----------------------------------------------
                strActID = Trim(dtActivity.Rows(intLoop).Item("pRowID"))

                ' --Vendors--------------------------------------
                If dtActivity.Rows(intLoop).Item("ActivityID") = Trim(dtActivity.Rows(intLoop).Item("pRowID")) Then
                    Response.Write("<tr >")
                    Response.Write("<td align='left' valign='middle' class='BorderTop BorderLeftSilver XXSmall' colspan='4' style='width :60%'>")
                    Response.Write("&nbsp;&nbsp;&nbsp;")
                    Response.Write(" " & Replace(Trim(dtActivity.Rows(intLoop).Item("VendorName")), "'", "&#39;") & " ")
                    Response.Write("</td>")

                    Response.Write("<td align='left' valign='middle' class='BorderTop BorderLeft ' style='width :10%'>")
                    Response.Write("<input id='txtLvl2StartDt' name='txtLvl2StartDt' type='text' maxLength='10' value= '" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intLoop).Item("Lvl2StartDate"), intDtFormat) & "' readonly class='InputNoBorder' style='font-size:xx-small;width:80px;' onblur='checkDate(this," & intDtFormat & ",0)' TabIndex='11'>")
                    'If intMode > 0 Then Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:MyShowCalendar('txtLvl2StartDt'," & intLoop & ") alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td align='left' valign='middle' class='BorderTop BorderLeft' style='width :10%'>")
                    Response.Write("<input id='txtLvl2EndDt' name='txtLvl2EndDt' type='text' maxLength='10' value= '" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intLoop).Item("Lvl2EndDate"), intDtFormat) & "'  readonly class='InputNoBorder' style='font-size:xx-small;width:80px;' onblur='checkDate(this," & intDtFormat & ",0)' TabIndex='11'>")
                    'If intMode > 0 Then Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:MyShowCalendar('txtLvl2EndDt'," & intLoop & ") alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td align='left' valign='middle' class='BorderTop BorderLeft' style='width :10%'>")
                    Response.Write("<input id='txtLvl2CompleteDt' name='txtLvl2CompleteDt' type='text' maxLength='10' value= '" & CommonFxn.DateCheck.DateToString(dtActivity.Rows(intLoop).Item("Lvl2CompletionDate"), intDtFormat) & "' readonly class='InputNoBorder' style='font-size:xx-small;width:80px;' onblur='checkDate(this," & intDtFormat & ",0)' TabIndex='11'>")
                    'If intMode > 0 Then Response.Write("<IMG style='CURSOR: pointer' onclick=javascript:MyShowCalendar('txtLvl2CompleteDt'," & intLoop & ") alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/DateTime.gif' name='imgHelp' >")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td align='center' valign='middle' class='BorderTop BorderLeft BorderRightSilver' style='width :10%'>")
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                    Response.Write("<IMG style='CURSOR: pointer' alt='Comments' src='" & strValue & "' onclick='javascript:CallComments(" & Chr(34) & Trim(dtActivity.Rows(intLoop).Item("venActRowID")) & Chr(34) & ", " & Chr(34) & "93" & Chr(34) & ", " & Chr(34) & Replace(Trim(dtHdr.Rows(0).Item("ProjectDescr")), "'", "&#39;") & " -> " & IIf(Trim(dtActivity.Rows(intLoop).Item("GroupActivity")) = "", "", Replace(Trim(dtActivity.Rows(intLoop).Item("GroupActivity")), "'", "&#39;") & " -> ") & Replace(Trim(dtActivity.Rows(intLoop).Item("ActivityDesc")), "'", "&#39;") & " - " & Replace(Trim(dtActivity.Rows(intLoop).Item("VendorName")), "'", "&#39;") & Chr(34) & ")'>")
                    Response.Write("&nbsp;")
                    Response.Write("</td>")
                    Response.Write("</tr >")
                End If
                
                ' -----------------------------------------------

            Next
            '--------------------------------------------

            Response.Write("<tr>")
            Response.Write("<td colspan='8' class='BorderTopSilver FourPX'>&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")

        End Sub
#End Region

#Region " S A V E          D A T A "

        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim strQry As String
            Dim blnHdrDirty, blnVendorDetail, blnMRTeamDetail As Boolean

            ' -- Get Form Values to Datatables ------------------------------------
            blnHdrDirty = GetProjectHeader()
            blnVendorDetail = GetVendorDetails()
            blnMRTeamDetail = GetMRTeamDetails()
            ' ---------------------------------------------------------------------

            ' -- Server side Validation -------------------------------------------
            strQry = " Select pRowID From ProjectTrackerHdr " & _
                " Where pRowID <> '" & Trim(strpRowID) & "' " & _
                " And ProjectDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("ProjectDescr")), "'", "''") & "' "

            DataSet = CommonFxn.GetData(strQry)

            If DataSet.Tables(0).Rows.Count > 0 Then
                ErrorCode2Msg("Project already exists!!!")
                Exit Sub
            End If

            ' ---Connection to the Database----------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            ' ---------------------------------------------------------------------

            ' ---Save Header ------------------------------------------------------
            If blnHdrDirty Then
                If strpRowID = "" Then
                    strpRowID = CommonFxn.GenerateNewID("ProjectTrackerHdr")
                    strQry = " Insert into ProjectTrackerHdr ( pRowID, LocID, " & _
                        " ProjectDescr, CreationDate, CustomerID, BuyerContact, " & _
                        " TargetDate, TeamID, recEnable, recDirty, recAddUser, recUser) " & _
                        " Values ('" & Trim(strpRowID) & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("ProjectDescr")), "'", "''") & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("CreationDate"), intDtFormat), intDtFormat) & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("CustomerID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("CustomerID")) & "'") & ", " & _
                        " '" & Replace(Trim(dtHdr.Rows(0).Item("BuyerContact")), "'", "''") & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TargetDate"), intDtFormat), intDtFormat) & ", " & _
                        " " & IIf(Trim(dtHdr.Rows(0).Item("TeamID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("TeamID")) & "'") & ", " & _
                        " 1, 1, '" & Trim(CommonFxn.User.ID) & "', '" & Trim(CommonFxn.User.ID) & "') "

                    If CommonFxn.ExecuteQuery(strQry, Trim(strpRowID), "Insertion", "ProjectTrackerHdr") < 0 Then
                        ErrorCode2Msg("Could not Insert Project Header!!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                Else
                    strQry = " Update ProjectTrackerHdr Set " & _
                        " ProjectDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("ProjectDescr")), "'", "''") & "', " & _
                        " BuyerContact = '" & Replace(Trim(dtHdr.Rows(0).Item("BuyerContact")), "'", "''") & "', " & _
                        " TargetDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("TargetDate"), intDtFormat), intDtFormat) & ", " & _
                        " TeamID = " & IIf(Trim(dtHdr.Rows(0).Item("TeamID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("TeamID")) & "'") & ", " & _
                        " Status = '00', " & _
                        " recEnable=1, recDirty=1, " & _
                        " recDt=getdate(), recUser = '" & Trim(CommonFxn.User.ID) & "' " & _
                        " Where pRowID = '" & Trim(strpRowID) & "' "

                    If CommonFxn.ExecuteQuery(strQry, Trim(strpRowID), "Updation", "ProjectTrackerHdr") < 0 Then
                        ErrorCode2Msg("Could not Update Project Header !!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                End If
            End If
            ' ---------------------------------------------------------------------

            If blnVendorDetail Then If Not SaveVendorDetails() Then Exit Sub
            If blnMRTeamDetail Then If Not SaveMRTeamDetails() Then Exit Sub

            CommonFxn.ExecuteQuery("Commit Tran")
            LoadDataTables()
            ErrorCode2Msg()
            blnRefresh = True
            ' ---------------------------------------------------------------------

        End Sub

#Region " G E T           D A T A  "

        Private Function GetProjectHeader() As Boolean
            Dim blnDirty As Boolean

            If strpRowID = "" Then
                blnDirty = GetOneValuesToOneField("CustomerID", Request("txtCustomerID"), blnDirty)
                blnDirty = GetOneValuesToOneField("Customer", Request("txtCustomer"), blnDirty)
                blnDirty = GetOneValuesToOneField("CreationDate", Request("txtCDate"), blnDirty, "D")
            End If

            blnDirty = GetOneValuesToOneField("ProjectDescr", Request("txtProject"), blnDirty)
            blnDirty = GetOneValuesToOneField("BuyerContact", Request("txtBuyer"), blnDirty)
            blnDirty = GetOneValuesToOneField("TargetDate", Request("txtTDate"), blnDirty, "D")
            blnDirty = GetOneValuesToOneField("TeamID", Request("txtTeamID"), blnDirty)
            blnDirty = GetOneValuesToOneField("Team", Request("txtTeam"), blnDirty)

            GetProjectHeader = blnDirty
        End Function

        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtHdr.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtHdr.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If dtHdr.Rows(0).Item(strFieldName) <> strObjectValue Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function

        Private Function GetVendorDetails() As Boolean
            Dim drVenDetail(), drVenNew As DataRow
            Dim arrVen(), arrRowVen() As String
            Dim intCount As Integer

            If Trim(Request("hdVendorDetail")) = "" Then Return False

            arrRowVen = Split(Trim(Request("hdVendorDetail")), "~")
            If IsNothing(arrRowVen) Then Return False

            For intCount = 0 To arrRowVen.Length - 1
                arrVen = Split(arrRowVen(intCount), "|")
                If arrVen.Length < 5 Then ReDim Preserve arrRowVen(4)
                drVenDetail = dtVendor.Select("pRowID='" & Trim(arrVen(0)) & "'")

                If drVenDetail.Length = 0 Then
                    drVenNew = dtVendor.NewRow()
                    drVenNew.Item("pRowID") = ""
                    drVenNew.Item("VendorID") = Trim(arrVen(1))
                    drVenNew.Item("VendorName") = Trim(arrVen(2))
                    drVenNew.Item("chkActive") = Val(arrVen(3))
                    drVenNew.Item("RemoveFlag") = Val(arrVen(4))
                    dtVendor.Rows.Add(drVenNew)
                    GetVendorDetails = True
                Else
                    If drVenDetail(0).Item("VendorID") <> Trim(arrVen(1)) _
                            Or drVenDetail(0).Item("VendorName") <> Trim(arrVen(2)) _
                            Or drVenDetail(0).Item("chkActive") <> Val(arrVen(3)) _
                            Or drVenDetail(0).Item("RemoveFlag") <> Val(arrVen(4)) Then

                        drVenDetail(0).Item("VendorID") = Trim(arrVen(1))
                        drVenDetail(0).Item("VendorName") = Trim(arrVen(2))
                        drVenDetail(0).Item("chkActive") = Val(arrVen(3))
                        drVenDetail(0).Item("RemoveFlag") = Val(arrVen(4))
                        GetVendorDetails = True
                    End If
                End If
            Next
        End Function

        Private Function GetMRTeamDetails() As Boolean
            Dim drMRDetail(), drMRNew As DataRow
            Dim arrMR(), arrRowMR() As String
            Dim intCount As Integer

            If Trim(Request("hdMRTeamDetail")) = "" Then Return False

            arrRowMR = Split(Trim(Request("hdMRTeamDetail")), "~")
            If IsNothing(arrRowMR) Then Return False

            For intCount = 0 To arrRowMR.Length - 1
                arrMR = Split(arrRowMR(intCount), "|")
                If arrMR.Length < 5 Then ReDim Preserve arrRowMR(4)
                drMRDetail = dtMRTeam.Select("pRowID='" & Trim(arrMR(0)) & "'")

                If drMRDetail.Length = 0 Then
                    drMRNew = dtMRTeam.NewRow()
                    drMRNew.Item("pRowID") = ""
                    drMRNew.Item("MRID") = Trim(arrMR(1))
                    drMRNew.Item("MRTeamName") = Trim(arrMR(2))
                    drMRNew.Item("ProjectLead") = Val(arrMR(3))
                    drMRNew.Item("RemoveFlag") = Val(arrMR(4))
                    dtMRTeam.Rows.Add(drMRNew)
                    GetMRTeamDetails = True
                Else
                    If drMRDetail(0).Item("MRID") <> Trim(arrMR(1)) _
                            Or drMRDetail(0).Item("MRTeamName") <> Trim(arrMR(2)) _
                            Or drMRDetail(0).Item("ProjectLead") <> Val(arrMR(3)) _
                            Or drMRDetail(0).Item("RemoveFlag") <> Val(arrMR(4)) Then

                        drMRDetail(0).Item("MRID") = Trim(arrMR(1))
                        drMRDetail(0).Item("MRTeamName") = Trim(arrMR(2))
                        drMRDetail(0).Item("ProjectLead") = Val(arrMR(3))
                        drMRDetail(0).Item("RemoveFlag") = Val(arrMR(4))
                        GetMRTeamDetails = True
                    End If
                End If
            Next
        End Function

#End Region

#Region " S A V I N G           D E T A I L S  "

        Private Function SaveVendorDetails() As Boolean
            Dim i, intCount As Integer
            Dim Qry, strNewID, strVendActNewID As String
            Dim dsTemp As DataSet

            strVendActNewID = ""

            For i = 0 To dtVendor.Rows.Count - 1
                If Trim(dtVendor.Rows(i).Item("pRowID")) = "" Then
                    If dtVendor.Rows(i).Item("RemoveFlag") = 0 Then   ' Insert
                        strNewID = CommonFxn.GenerateNewID("ProjectTrackerVendor")
                        Qry = " Insert into ProjectTrackerVendor " & _
                            " (pRowID, LocID, HdrID, VendorID, chkActive, " & _
                            " recEnable, recDirty, recAddUser, recAddDt, recUser, recDt) " & _
                            " Values ('" & Trim(strNewID) & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strpRowID) & "', " & _
                            " " & IIf(Trim(dtVendor.Rows(i).Item("VendorID")) = "", "Null", "'" & Trim(dtVendor.Rows(i).Item("VendorID")) & "'") & ", " & _
                            " " & Val(dtVendor.Rows(i).Item("chkActive")) & ", " & _
                            " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), " & _
                            " '" & Trim(CommonFxn.User.ID) & "', getdate() )"

                        If CommonFxn.ExecuteQuery(Qry, Trim(strNewID), "Insertion", "ProjectTrackerVendor") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Insert the Vendor Record!")
                            Return False
                        End If

                        ' -- Insert Vendor into Vendor Activity ---------------------
                        Qry = " Select * From ProjectTrackerActivity " & _
                            " Where HdrID = '" & Trim(strpRowID) & "' " & _
                            " And ActivityType = 1 "

                        dsTemp = CommonFxn.GetData(Qry)
                        If dsTemp.Tables(0).Rows.Count > 0 Then

                            For intCount = 0 To dsTemp.Tables(0).Rows.Count - 1
                                ' Insert
                                strVendActNewID = CommonFxn.GenerateNewID("ProjectTrackerVendorActivity")
                                Qry = " Insert into ProjectTrackerVendorActivity " & _
                                        " (pRowID, LocID, HdrID, ActivityID, VendorRowID, " & _
                                        " IsSelect, StartDate, EndDate, CompletionDate, " & _
                                        " recEnable, recDirty, recAddUser, recAddDt, " & _
                                        " recUser, recDt) " & _
                                        " Values ('" & Trim(strVendActNewID) & "', " & _
                                        " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                        " '" & Trim(strpRowID) & "', " & _
                                        " '" & Trim(dsTemp.Tables(0).Rows(intCount).Item("pRowID")) & "', " & _
                                        " '" & Trim(strNewID) & "', " & _
                                        " 1, " & _
                                        " Null, Null, Null, " & _
                                        " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), " & _
                                        " '" & Trim(CommonFxn.User.ID) & "', getdate() )"

                                If CommonFxn.ExecuteQuery(Qry, Trim(strVendActNewID), "Insertion", "ProjectTrackerVendorActivity") < 0 Then
                                    CommonFxn.ExecuteQuery("RollBack Tran")
                                    ErrorCode2Msg("Could not Insert the Vendor Record!")
                                    Return False
                                End If

                            Next
                        End If
                        ' -----------------------------------------------------------
                    End If
                Else
                    If dtVendor.Rows(i).Item("RemoveFlag") = 0 Then   ' Update
                        Qry = " Update ProjectTrackerVendor Set " & _
                            " chkActive = " & Val(dtVendor.Rows(i).Item("chkActive")) & ", " & _
                            " recEnable = 1, recDirty = 1, " & _
                            " recDt = getdate(), recUser = '" & Trim(CommonFxn.User.ID) & "' " & _
                            " Where pRowID = '" & Trim(dtVendor.Rows(i).Item("pRowID")) & "'"

                        If CommonFxn.ExecuteQuery(Qry, Trim(dtVendor.Rows(i).Item("pRowID")), "Updation", "ProjectTrackerVendor") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update the Vendor record!")
                            Return False
                        End If
                    Else                                            ' Delete

                        Qry = "Delete ProjectTrackerVendor " & _
                            " Where pRowID = '" & Trim(dtVendor.Rows(i).Item("pRowID")) & "'"

                        If CommonFxn.ExecuteQuery(Qry, Trim(dtVendor.Rows(i).Item("pRowID")), "Deletion", "ProjectTrackerVendor") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete the Vendor record!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function

        Private Function SaveMRTeamDetails() As Boolean
            Dim i As Integer
            Dim Qry, strNewID As String

            For i = 0 To dtMRTeam.Rows.Count - 1
                If Trim(dtMRTeam.Rows(i).Item("pRowID")) = "" Then
                    If dtMRTeam.Rows(i).Item("RemoveFlag") = 0 Then   ' Insert
                        strNewID = CommonFxn.GenerateNewID("ProjectTrackerMR")
                        Qry = "Insert into ProjectTrackerMR " & _
                            " (pRowID, LocID, HdrID, MRID, ProjectLead, " & _
                            " recEnable, recDirty, recAddUser, recAddDt, recUser, recDt) " & _
                            " Values ('" & Trim(strNewID) & "', " & _
                            " '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & Trim(strpRowID) & "', " & _
                            " " & IIf(Trim(dtMRTeam.Rows(i).Item("MRID")) = "", "Null", "'" & Trim(dtMRTeam.Rows(i).Item("MRID")) & "'") & ", " & _
                            " " & Val(dtMRTeam.Rows(i).Item("ProjectLead")) & ", " & _
                            " 1, 1, '" & Trim(CommonFxn.User.ID) & "', getdate(), " & _
                            " '" & Trim(CommonFxn.User.ID) & "', getdate())"

                        If CommonFxn.ExecuteQuery(Qry, Trim(strNewID), "Insertion", "ProjectTrackerMR") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Insert the MR Team Record!")
                            Return False
                        End If
                    End If
                Else
                    If dtMRTeam.Rows(i).Item("RemoveFlag") = 0 Then   ' Update
                        Qry = "Update ProjectTrackerMR Set " & _
                            " ProjectLead = " & Val(dtMRTeam.Rows(i).Item("ProjectLead")) & ", " & _
                            " recEnable = 1, recDirty = 1, " & _
                            " recDt = getdate(), recUser = '" & Trim(CommonFxn.User.ID) & "' " & _
                            " Where pRowID = '" & Trim(dtMRTeam.Rows(i).Item("pRowID")) & "'"

                        If CommonFxn.ExecuteQuery(Qry, Trim(dtMRTeam.Rows(i).Item("pRowID")), "Updation", "ProjectTrackerMR") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update the MR Team record!")
                            Return False
                        End If
                    Else                                            ' Delete

                        Qry = "Delete ProjectTrackerMR " & _
                            " Where pRowID='" & Trim(dtMRTeam.Rows(i).Item("pRowID")) & "'"
                        If CommonFxn.ExecuteQuery(Qry, Trim(dtMRTeam.Rows(i).Item("pRowID")), "Deletion", "ProjectTrackerMR") < 0 Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Delete the MR Team record!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function

#End Region

#Region " E R R O R           M E S S A G E  "
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#End Region

#Region " S A V E          S T A T U S "

        Protected Sub btnClose_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick
            If Not SetStatus(30) Then Exit Sub
        End Sub

        Protected Sub btnReOpen_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnReOpen.ServerClick
            If Not SetStatus(40) Then Exit Sub
        End Sub

        Protected Sub btnFile_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnFile.ServerClick
            If Not SetStatus(20) Then Exit Sub
        End Sub

        Protected Sub btnFuture_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnFuture.ServerClick
            If Not SetStatus(60) Then Exit Sub
        End Sub

        Private Function SetStatus(ByVal strStatus As String) As Boolean
            Dim strQry As String

            ' ---Connection to the Database----------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Return False
            End If
            ' ---------------------------------------------------------------------

            strQry = " Update ProjectTrackerHdr Set " & _
                        " Status = '" & Trim(strStatus) & "', " & _
                        " recDt = getdate(), " & _
                        " recUser = '" & Trim(CommonFxn.User.ID) & "' " & _
                        " Where pRowID = '" & Trim(strpRowID) & "' "

            If CommonFxn.ExecuteQuery(strQry, Trim(strpRowID), "Updation", "ProjectTrackerHdr") < 0 Then
                ErrorCode2Msg("Could not Update Project Header !!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Return False
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            LoadDataTables()
            ErrorCode2Msg()
            blnRefresh = True

            Return True
        End Function

#End Region

        Protected Sub btnStatusUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnStatusUpdate.ServerClick
            Dim strQry, strStatusRemarks As String

            If (dtHdr.Rows(0).Item("Status") = "20" Or dtHdr.Rows(0).Item("Status") = "30" Or dtHdr.Rows(0).Item("Status") = "60") Then

                strStatusRemarks = Trim(Request("txtStatusRemarks"))

                ' ---Connection to the Database----------------------------------------
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                    Exit Sub
                End If
                ' ---------------------------------------------------------------------

                strQry = " Update ProjectTrackerHdr Set " & _
                            " StatusRemarks = '" & Trim(strStatusRemarks) & "', " & _
                            " recDt = getdate(), " & _
                            " recUser = '" & Trim(CommonFxn.User.ID) & "' " & _
                            " Where pRowID = '" & Trim(strpRowID) & "' "

                If CommonFxn.ExecuteQuery(strQry, Trim(strpRowID), "Updation", "ProjectTrackerHdr") < 0 Then
                    ErrorCode2Msg("Could not Update Project Header !!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If

                CommonFxn.ExecuteQuery("Commit Tran")
                LoadDataTables()
                ErrorCode2Msg()
                blnRefresh = True

                Exit Sub
            End If
            
        End Sub
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            sbScript.Append("<style type='text/css'>.MultiListVendor { BEHAVIOR: url(HTC/Vendor.htc) }	</style>" & vbNewLine)
            sbScript.Append("<style type='text/css'>.MultiListMR { BEHAVIOR: url(HTC/MRTeam.htc) }	</style>" & vbNewLine)

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('PMENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

    
End Namespace
