Namespace BuyerEaseBH

    Partial Class PMTrackerList
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon


        Public Dataset, TempDataset As New DataSet
        Public dtDtl, dtVen As DataTable
        Public strOptionID, strSql, strRepoID, strMoreCriteria, strSelectionCriteria, _
        arrParamString(), strSetText, strSearchID, strSearchText, strNavSearchText, strReportHeading As String
        Public intDtFormat, intPageSize, intMode, intEntryMode, IntProjectNo As Integer

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strRepoID = Trim(Request("ParamInfo"))
            strMoreCriteria = Trim(Request("MoreCriteria"))
            strSelectionCriteria = FrontObject.FixURL(Trim(Request("setDefValue")))
            strSetText = FrontObject.FixURL(Trim(Request("SetText")))
            strSearchID = Trim(Request("SearchID"))
            strSearchText = Trim(Request("SearchText"))
            strNavSearchText = Trim(Request("NavSearch"))
            intEntryMode = Val(Request("EntryMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            arrParamString = strSelectionCriteria.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next

            dtDtl = LoadTables()
            Me.Title = Replace(Trim(strReportHeading), " '", "&#39;")

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region "L O A D           D A T A "

        Private Function LoadTables() As DataTable
            Dim strTempValue As String
            Dim i, intLoop As Integer
            Dim Qry As String
            Dim dsTemp As DataSet
            Dim dtTemp As DataTable


            Qry = " Select * From UserMaster UM " & _
                " Left Join SubTeamHdr SHdr On Shdr.HeadUserID = UM.pUserID " & _
                " Where UM.pUserID = '" & Trim(CommonFxn.User.ID) & "' " & _
                " And SHdr.UserType = '05' "
            Qry &= "            " & Chr(253) & "            " & _
                " Select TeamDescr From TeamHdr " & _
                " Where 1=1 " & FrontObject.GetMultiSelectionHelp("pRowID ", Trim(arrParamString(82))) & ""
            dsTemp = CommonFxn.GetData(Qry)
            dtTemp = dsTemp.Tables(1)

            If dtTemp.Rows.Count > 0 Then
                If Trim(dtTemp.Rows(0).Item("TeamDescr")) <> "" Then
                    strReportHeading = Trim(dtTemp.Rows(0).Item("TeamDescr"))
                Else
                    strReportHeading = "Product Development Group - Tracker"
                End If
            Else
                strReportHeading = "Product Development Group - Tracker"
            End If


            strSql = " Select Hdr.pRowID, Hdr.ProjectDescr, Hdr.TargetDate, " & _
                " Hdr.BuyerContact,Hdr.CreationDate, " & _
                " ISNULL(Hdr.TeamID,'') As TeamID, ISNULL(Hdr.CustomerID,'') As CustomerID, " & _
                " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(TH.TeamDescr,'') As Team , " & _
                " ISNULL(Tbl.UserName,'') As ProjectLead, '' as VendorParticipating " & _
                " From ProjectTrackerHdr Hdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = Hdr.CustomerID " & _
                " Left Join TeamHdr TH On TH.pRowID = Hdr.TeamID " & _
                " Left Join (Select MR.HdrID, UM.UserName, MR.MRID " & _
                "           From ProjectTrackerMR MR " & _
                "           Left Join SubTeamHdr SHdr On Shdr.pRowID = MR.MRID " & _
                "           Left Join UserMaster UM On UM.pUserID=Shdr.HeadUserID " & _
                "           Where MR.ProjectLead = 1) Tbl On Tbl.HdrID = Hdr.pRowID " & _
                " Where Status not In ('30', '20', '60') "

            If dsTemp.Tables(0).Rows.Count = 0 Then
                strSql &= " And Hdr.pRowID In (Select MR.HdrID " & _
                                    " From ProjectTrackerMR MR " & _
                                    " Left Join SubTeamHdr SHdr On Shdr.pRowID = MR.MRID " & _
                                    " Left Join UserMaster UM On UM.pUserID = Shdr.HeadUserID " & _
                                    " Where UM.pUserID = '" & Trim(CommonFxn.User.ID) & "') "
            End If

            If intEntryMode > 1 Then
                ' -- Advance Search ---------------------------------------------------
                ' Search
                If Trim(arrParamString(45)) <> "" Then
                    strSql &= " And (Hdr.ProjectDescr like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                        " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or ISNULL(Hdr.BuyerContact,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or ISNULL(TH.TeamDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or ISNULL(Tbl.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or Hdr.pRowID In (Select Ven.HdrID " & _
                        "                   From ProjectTrackerVendor Ven " & _
                        "                   Left Join AssoHeader ASS On Ass.pRowID = Ven.VendorID " & _
                        "                   Where ISNULL(ASS.DisplayName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                        "                   And Ven.chkActive = 1) " & _
                        " Or Hdr.pRowID In (Select PTmr.HdrID " & _
                        "                   From ProjectTrackerMR PTmr " & _
                        "                   Inner Join SubTeamHdr stHdr on stHdr.pRowID = PTmr.MRID " & _
                        "                   Inner Join UserMaster um on um.pUserID = stHdr.HeadUserID " & _
                        "                   Where ISNULL(um.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                        " Or Hdr.pRowID In (Select HdrID " & _
                        "                   From ProjectTrackerGroupActivityMst GrpMst " & _
                        "                   Where GroupActivity like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                        " Or Hdr.pRowID In (Select HdrID " & _
                        "                   From ProjectTrackerActivity ActMst " & _
                        "                   Where ActivityDesc like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                        " ) "
                End If


                'Lalit              26-May-2008
                'Purpose            Addition
                'Description        Filter Criteria for Have Comemnts and have unread comments

                ' Comments
                Select Case Val(arrParamString(25))
                    Case 1        ' Have comments unread
                        strSql &= " And (Select Count(*) from Comment c1 " & _
                            "               Where c1.ContextType = '91' And c1.ContextID = Hdr.pRowID " & _
                            "                       /* Comment Not Read by User */ " & _
                            "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                            "                                Where cl1.CommentHdrID = c1.pRowID " & _
                            "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                            "           ) > 0 "
                    Case 2        ' Have comments
                        strSql &= " And (Select Count(pRowID) from Comment c1 " & _
                            " Where c1.ContextType = '91' And c1.ContextID = Hdr.pRowID) > 0 "
                    Case Else        'All
                        ' - DO Nothing
                End Select

                '----------------------------------------------------------------------------------



                ' Selection Criteria
                strSql &= FrontObject.GetMultiSelectionHelp("Hdr.CustomerID ", Trim(arrParamString(81)))
                strSql &= FrontObject.GetMultiSelectionHelp("Hdr.TeamID ", Trim(arrParamString(82)))
                strSql &= FrontObject.GetMultiSelectionHelp("Tbl.MRID ", Trim(arrParamString(83)))
                strSql &= FrontObject.GetMultiSelectionHelp("MRID ", Trim(arrParamString(84)), "Hdr.pRowID in (Select HdrID " & _
                                                        " From ProjectTrackerMR " & _
                                                        " Where 1=1 ##WHERE## ) ")
                strSql &= FrontObject.GetMultiSelectionHelp("VendorID ", Trim(arrParamString(85)), "Hdr.pRowID in (Select HdrID " & _
                                                        " From ProjectTrackerVendor " & _
                                                        " Where 1=1 ##WHERE## ) ")
                ' ---------------------------------------------------------------------
            Else
                'Search
                If Trim(strNavSearchText) <> "" Then
                    strSql &= " And (Hdr.ProjectDescr like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%' " & _
                        " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or ISNULL(Hdr.BuyerContact,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or ISNULL(TH.TeamDescr,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or ISNULL(Tbl.UserName,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or Hdr.pRowID In (Select Ven.HdrID " & _
                        "                   From ProjectTrackerVendor Ven " & _
                        "                   Left Join AssoHeader ASS On Ass.pRowID = Ven.VendorID " & _
                        "                   Where ISNULL(ASS.DisplayName,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'  And Ven.chkActive = 1))"
                End If
            End If


            strSql &= " Order By Cust.DisplayName, Hdr.BuyerContact, TH.TeamDescr, " & _
                      " Tbl.UserName, Hdr.CreationDate desc"

            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)

            ''To make Vendor String
            For i = 0 To dtDtl.Rows.Count - 1
                strSql = " Select PVen.HdrID, ISNULL(PVen.VendorID,'') As VendorID, " & _
                        " ISNULL(ASS.DisplayName,'') As Vendor " & _
                        " From ProjectTrackerVendor PVen " & _
                        " Left Join AssoHeader ASS On ASS.pRowID = PVen.VendorID " & _
                        " Where PVen.HdrID = '" & Trim(dtDtl.Rows(i).Item("pRowID")) & "'" & _
                        "   And PVen.chkActive = 1 "

                TempDataset = CommonFxn.GetData(strSql)
                dtVen = TempDataset.Tables(0)

                strTempValue = ""
                If dtVen.Rows.Count > 0 Then
                    For intLoop = 0 To dtVen.Rows.Count - 1
                        If InStr(Trim(strTempValue), Trim(dtVen.Rows(intLoop).Item("Vendor"))) = 0 Then
                            strTempValue &= IIf(Trim(strTempValue) = "", "", ", ") _
                                             & Trim(dtVen.Rows(intLoop).Item("Vendor"))
                        End If
                    Next
                End If
                dtDtl.Rows(i).Item("VendorParticipating") = Trim(strTempValue)
            Next
            LoadTables = dtDtl
        End Function

#End Region

#Region "D I S P L A Y           D A T A "
        Public Sub FillGrid()
            Dim strQry, strAnchorPMEntry, strProjectID, strAnchorActEntry, Qry, strStyle, strActivityID As String
            Dim StrDisplayDescr As String
            Dim dtAllRows, dtPrjComments, dtActComments, dtFuturistic, dtClose, dtFile, dtVen As DataTable
            Dim j, intLoop, intCount, intLoop1, intVendor, intGroupSeqNo, intRowCount, activityType As Integer
            Dim blnProjectRepeat As Boolean
            Dim dtDate1, dtDate2, NewDate, NewDate2 As Date
            Dim finalFromDate, FinalToDate, StartDt, EndDt, CompletionDt As Date
            Dim drTemp, drVendor(), drTempVendor(), drTempActivity() As DataRow
            Dim dsTemp As DataSet

            strProjectID = "" : strStyle = ""

            If intEntryMode > 1 Then
                dtDate1 = CommonFxn.DateCheck.GetStringToDate(arrParamString(2), intDtFormat)
                dtDate2 = CommonFxn.DateCheck.GetStringToDate(arrParamString(3), intDtFormat)

                finalFromDate = dtDate1
                FinalToDate = dtDate2
            Else
                dtDate1 = CommonFxn.DateCheck.GetStringToDate(CommonFxn.DateCheck.GetPreceedingWeekSaturday(4, intDtFormat), intDtFormat)
                dtDate2 = CommonFxn.DateCheck.GetStringToDate(CommonFxn.DateCheck.GetCurrentWeekFriday(intDtFormat), intDtFormat)


                finalFromDate = dtDate1
                FinalToDate = dtDate2
            End If

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' -- Heading ------------------------------------------------------------
            Response.Write("<tr height='24'>")
            Response.Write("<td nowrap align='center' style='Font-Size:X-Small; width:5%' valign='middle' class='silver BorderLeftSilver BorderTopSilver Bold BorderRightWhite'>")
            Response.Write("Customer")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' style='Font-Size:X-Small; width:5%' valign='middle' class='silver BorderTopSilver Bold BorderRightWhite'>")
            Response.Write("Buyer")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' style='Font-Size:X-Small; width:5%' valign='middle' class='silver BorderTopSilver Bold BorderRightWhite'>")
            Response.Write("Project")
            Response.Write("</td>")

            Response.Write("<td align='center' style='Font-Size:X-Small; width:5%' valign='middle' class='silver BorderTopSilver Bold BorderRightWhite'>")
            Response.Write("Target<br/>Date")
            Response.Write("</td>")

            Response.Write("<td align='center' style='Font-Size:X-Small; width:10%' valign='middle' class='silver BorderTopSilver Bold BorderRightWhite'>")
            Response.Write("Project<br/>Lead")
            Response.Write("</td>")

            Response.Write("<td align='center' style='Font-Size:X-Small; width:10%' valign='middle' class='silver BorderTopSilver Bold  BorderRightWhite '>")
            Response.Write("Vendor<br/>Participating")
            Response.Write("</td>")

            Response.Write("<td align='center' style='Font-Size:X-Small; width:29%' valign='middle' class='silver BorderTopSilver Bold BorderRightWhite '>")
            Response.Write("Activity")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' style='Font-Size:X-Small; width:3%' valign='middle' class='silver BorderTopSilver Bold BorderRightWhite '>")
            Response.Write("Start<br/>Date")
            Response.Write("</td>")

            Response.Write("<td nowrap align='center' style='Font-Size:X-Small; width:3%' valign='middle' class='silver BorderTopSilver Bold BorderRightWhite '>")
            Response.Write("End<br/>Date")
            Response.Write("</td>")

            ' 4 Week Columns
            NewDate = dtDate1
            For intLoop = 0 To 3
                If DateDiff(DateInterval.Day, NewDate, dtDate2) >= 0 Then
                    Response.Write("<td nowrap align='center' style='Font-Size:X-Small; width:1%' valign='middle' class='silver BorderTopSilver Bold BorderRightWhite '>")
                    Response.Write("" & IIf(intEntryMode > 1, Format(NewDate, "dd-MMM"), Format(NewDate.AddDays(-1), "dd-MMM")) & "")
                    Response.Write("</td>")
                    NewDate2 = NewDate.AddDays(7)
                    NewDate = NewDate.AddDays(7)
                    intCount = intCount + 1

                End If
            Next

            Response.Write("<td align='center' style='Font-Size:X-Small; width:10%' valign='middle' class='silver BorderTopSilver Bold BorderRightWhite '>")
            Response.Write("Activity/Vendor<br/>Comments")
            Response.Write("</td>")

            Response.Write("<td align='center' style='Font-Size:X-Small; width:10%' valign='middle' class='silver BorderTopSilver Bold BorderRightSilver'>")
            Response.Write("Comments")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------------

            ' -- Column Values ------------------------------------------------------

            For j = 0 To dtDtl.Rows.Count - 1
                IntProjectNo = 0
                strQry = " Select pRowID,  GroupActivityID, GroupSeqNo,  ActivityID, VendorRowID,  " & _
                    "DisplayDescr, StartDt, EndDt, CompletionDt, PutSpace, activityType  " & _
                    "From ( Select PTAct.pRowID, " & _
                    " GrpActMst.pRowID As GroupActivityID, ISnull(GrpActMst.SeqNo,0) As GroupSeqNo, " & _
                    " PTAct.pRowID As ActivityID, '' As VendorRowID, " & _
                    " ISNULL(PTAct.ActivityDesc,'') As DisplayDescr, " & _
                    " StartDt = Case PTAct.ActivityType " & _
                    "           When 0 Then PTAct.StartDate " & _
                    "           Else (Select Min(StartDate) As StartDt " & _
                    "                   From ProjectTrackerVendorActivity " & _
                    "                   Where HdrID = PTAct.HdrID " & _
                    "                   And ActivityID = PTAct.pRowID And IsSelect = 1) " & _
                    "           End, " & _
                    " EndDt = Case PTAct.ActivityType " & _
                    "           When 0 Then PTAct.EndDate " & _
                    "           Else (Select Max(EndDate) As EndDate " & _
                    "                   From ProjectTrackerVendorActivity " & _
                    "                   Where HdrID = PTAct.HdrID " & _
                    "                   And ActivityID = PTAct.pRowID And IsSelect = 1) " & _
                    "           End, " & _
                    " CompletionDt = Case PTAct.ActivityType " & _
                    "           When 0 Then PTAct.CompletionDate " & _
                    "           Else Case (Select Count(*) As RCount " & _
                    "                       From ProjectTrackerVendorActivity " & _
                    "                       Where HdrID = PTAct.HdrID And ActivityID = PTAct.pRowID " & _
                    "                       And IsSelect = 1 And CompletionDate is null) " & _
                    "               When 0 Then (Select Max(CompletionDate) As CompletionDate  " & _
                    "                               From ProjectTrackerVendorActivity " & _
                    "                               Where HdrID = PTAct.HdrID " & _
                    "                               And ActivityID = PTAct.pRowID " & _
                    "                               And IsSelect = 1) " & _
                    "               Else Null " & _
                    "               End " & _
                    "           End, " & _
                    " PTAct.ActivityType, " & _
                    " space(3) As PutSpace " & _
                    " From ProjectTrackerActivity PTAct " & _
                    " Left Join ProjectTrackerGroupActivityMst GrpActMst On GrpActMst.pRowID = PTAct.GroupActivityID " & _
                    " Where PTAct.HdrID = '" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' "
                If CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) = "Null" Then
                    strQry &= " And ((PTAct.CompletionDate is null And PTAct.EndDate is null And PTAct.StartDate is null )       " & _
                           "  Or (PTAct.CompletionDate is null And PTAct.EndDate is null And PTAct.StartDate <'" & finalFromDate & "' )       " & _
                           "  Or (PTAct.CompletionDate is null And PTAct.EndDate is null And (PTAct.StartDate > '" & finalFromDate & "' And PTAct.StartDate < '" & FinalToDate & "')) " & _
                           "  or (PTAct.CompletionDate is null And PTAct.EndDate < '" & finalFromDate & "'  And PTAct.StartDate is null ) " & _
                           "  or (PTAct.CompletionDate is null And PTAct.EndDate < '" & finalFromDate & "'  And PTAct.StartDate < '" & finalFromDate & "' ) " & _
                           "  or (PTAct.CompletionDate is null And (PTAct.EndDate > '" & finalFromDate & "' And PTAct.EndDate < '" & FinalToDate & "')   And PTAct.StartDate  is null ) " & _
                           "  or (PTAct.CompletionDate is null And (PTAct.EndDate > '" & finalFromDate & "' And PTAct.EndDate < '" & FinalToDate & "') And  PTAct.StartDate < '" & finalFromDate & "') " & _
                           "  or (PTAct.CompletionDate is null And (PTAct.EndDate > '" & finalFromDate & "' And PTAct.EndDate < '" & FinalToDate & "') And  (PTAct.StartDate > '" & finalFromDate & "' And PTAct.StartDate < '" & FinalToDate & "')) " & _
                           "  or (PTAct.CompletionDate is null And PTAct.EndDate > '" & FinalToDate & "' And  PTAct.StartDate is null) " & _
                           "  Or (PTAct.CompletionDate is null And PTAct.EndDate > '" & FinalToDate & "' And  PTAct.StartDate < '" & finalFromDate & "') " & _
                           "  or (PTAct.CompletionDate is null And PTAct.EndDate > '" & FinalToDate & "' And  (PTAct.StartDate >'" & finalFromDate & "' And PTAct.StartDate< '" & FinalToDate & "')) " & _
                           "  or (PTAct.EndDate is null And PTAct.StartDate is Null  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "')) " & _
                           "  or (PTAct.EndDate is null And PTAct.StartDate < '" & finalFromDate & "' And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "')) " & _
                           "  or (PTAct.EndDate is null And (PTAct.StartDate >'" & finalFromDate & "' And PTAct.StartDate<'" & FinalToDate & "') And   (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "'))     " & _
                           "  or (PTAct.EndDate is null And PTAct.StartDate > '" & FinalToDate & "'  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "'))     " & _
                           "  or (PTAct.EndDate < '" & finalFromDate & "' And PTAct.StartDate is null  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "'))      " & _
                           "  or (PTAct.EndDate < '" & finalFromDate & "' And PTAct.StartDate < '" & finalFromDate & "'  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "'))      " & _
                           "  or ((PTAct.EndDate > '" & finalFromDate & "' And PTAct.EndDate < '" & FinalToDate & "') And PTAct.StartDate is Null  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "')) " & _
                           "  or ((PTAct.EndDate > '" & finalFromDate & "' And PTAct.EndDate < '" & FinalToDate & "') And PTAct.StartDate < '" & finalFromDate & "'  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "'))       " & _
                           "  or ((PTAct.EndDate > '" & finalFromDate & "' And PTAct.EndDate < '" & FinalToDate & "') And (PTAct.StartDate > '" & finalFromDate & "'  and PTAct.StartDate < '" & FinalToDate & "')  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "')) " & _
                           "  or ((PTAct.CompletionDate > '" & finalFromDate & "' And PTAct.CompletionDate < '" & FinalToDate & "') And PTAct.StartDate is Null  And  PTAct.EndDate > '" & FinalToDate & "') " & _
                           "  or ((PTAct.CompletionDate > '" & finalFromDate & "' And PTAct.CompletionDate < '" & FinalToDate & "') And PTAct.StartDate < '" & finalFromDate & "'  And  PTAct.EndDate > '" & FinalToDate & "') " & _
                           "  or ((PTAct.CompletionDate > '" & finalFromDate & "' And PTAct.CompletionDate < '" & FinalToDate & "') And (PTAct.StartDate > '" & finalFromDate & "' And PTAct.StartDate < '" & FinalToDate & "')  And  PTAct.EndDate > '" & FinalToDate & "') " & _
                           "  or ((PTAct.CompletionDate > '" & finalFromDate & "' And PTAct.CompletionDate < '" & FinalToDate & "') And PTAct.StartDate > '" & FinalToDate & "'   And  PTAct.EndDate > '" & FinalToDate & "') " & _
                           "  or (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate is null   And  PTAct.EndDate is null) " & _
                           "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate < '" & finalFromDate & "'   And  PTAct.EndDate is null) " & _
                           "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And (PTAct.StartDate > '" & finalFromDate & "' and PTAct.StartDate < '" & FinalToDate & "')   And  PTAct.EndDate is null) " & _
                           "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate is null   And  PTAct.EndDate < '" & finalFromDate & "') " & _
                           "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate < '" & finalFromDate & "'   And  PTAct.EndDate < '" & finalFromDate & "') " & _
                           "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate is null   And  (PTAct.EndDate >'" & finalFromDate & "' and PTAct.EndDate< '" & FinalToDate & "')) " & _
                           "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate < '" & finalFromDate & "'   And  (PTAct.EndDate >'" & finalFromDate & "' and PTAct.EndDate< '" & FinalToDate & "')) " & _
                           "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And (PTAct.StartDate > '" & finalFromDate & "' And PTAct.StartDate < '" & FinalToDate & "')  And  (PTAct.EndDate >'" & finalFromDate & "' and PTAct.EndDate< '" & FinalToDate & "')) " & _
                           "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate is null  And  PTAct.EndDate >'" & FinalToDate & "') " & _
                           "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate < '" & finalFromDate & "' And  PTAct.EndDate >'" & FinalToDate & "') " & _
                           "  or  (PTAct.CompletionDate > '" & FinalToDate & "' And  (PTAct.StartDate > '" & finalFromDate & "' And PTAct.StartDate < '" & FinalToDate & "') And PTAct.EndDate >'" & FinalToDate & "') " & _
                           " )                                                                                                                           "
                Else
                    strQry &= " And ((PTAct.CompletionDate is null And PTAct.EndDate is null And PTAct.StartDate is null )       " & _
                          "  Or (PTAct.CompletionDate is null And PTAct.EndDate is null And PTAct.StartDate <'" & finalFromDate & "' )       " & _
                          "  Or (PTAct.CompletionDate is null And PTAct.EndDate is null And (PTAct.StartDate > '" & finalFromDate & "' And PTAct.StartDate < '" & FinalToDate & "')) " & _
                          "  or (PTAct.CompletionDate is null And PTAct.EndDate < '" & finalFromDate & "'  And PTAct.StartDate is null ) " & _
                          "  or (PTAct.CompletionDate is null And PTAct.EndDate < '" & finalFromDate & "'  And PTAct.StartDate < '" & finalFromDate & "' ) " & _
                          "  or (PTAct.CompletionDate is null And (PTAct.EndDate > '" & finalFromDate & "' And PTAct.EndDate < '" & FinalToDate & "')   And PTAct.StartDate  is null ) " & _
                          "  or (PTAct.CompletionDate is null And (PTAct.EndDate > '" & finalFromDate & "' And PTAct.EndDate < '" & FinalToDate & "') And  PTAct.StartDate < '" & finalFromDate & "') " & _
                          "  or (PTAct.CompletionDate is null And (PTAct.EndDate > '" & finalFromDate & "' And PTAct.EndDate < '" & FinalToDate & "') And  (PTAct.StartDate > '" & finalFromDate & "' And PTAct.StartDate < '" & FinalToDate & "')) " & _
                          "  or (PTAct.CompletionDate is null And PTAct.EndDate > '" & FinalToDate & "' And  PTAct.StartDate is null) " & _
                          "  Or (PTAct.CompletionDate is null And PTAct.EndDate > '" & FinalToDate & "' And  PTAct.StartDate < '" & finalFromDate & "') " & _
                          "  or (PTAct.CompletionDate is null And PTAct.EndDate > '" & FinalToDate & "' And  (PTAct.StartDate >'" & finalFromDate & "' And PTAct.StartDate< '" & FinalToDate & "')) " & _
                          "  or (PTAct.EndDate is null And PTAct.StartDate is Null  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "')) " & _
                          "  or (PTAct.EndDate is null And PTAct.StartDate < '" & finalFromDate & "' And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "')) " & _
                          "  or (PTAct.EndDate is null And (PTAct.StartDate >'" & finalFromDate & "' And PTAct.StartDate<'" & FinalToDate & "') And   (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "'))     " & _
                          "  or (PTAct.EndDate is null And PTAct.StartDate > '" & FinalToDate & "'  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "'))     " & _
                          "  or (PTAct.EndDate < '" & finalFromDate & "' And PTAct.StartDate is null  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "'))      " & _
                          "  or (PTAct.EndDate < '" & finalFromDate & "' And PTAct.StartDate < '" & finalFromDate & "'  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "'))      " & _
                          "  or ((PTAct.EndDate > '" & finalFromDate & "' And PTAct.EndDate < '" & FinalToDate & "') And PTAct.StartDate is Null  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "')) " & _
                          "  or ((PTAct.EndDate > '" & finalFromDate & "' And PTAct.EndDate < '" & FinalToDate & "') And PTAct.StartDate < '" & finalFromDate & "'  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "'))       " & _
                          "  or ((PTAct.EndDate > '" & finalFromDate & "' And PTAct.EndDate < '" & FinalToDate & "') And (PTAct.StartDate > '" & finalFromDate & "'  and PTAct.StartDate < '" & FinalToDate & "')  And  (PTAct.CompletionDate >'" & finalFromDate & "' And PTAct.CompletionDate< '" & FinalToDate & "')) " & _
                          "  or ((PTAct.CompletionDate > '" & finalFromDate & "' And PTAct.CompletionDate < '" & FinalToDate & "') And PTAct.StartDate is Null  And  PTAct.EndDate > '" & FinalToDate & "') " & _
                          "  or ((PTAct.CompletionDate > '" & finalFromDate & "' And PTAct.CompletionDate < '" & FinalToDate & "') And PTAct.StartDate < '" & finalFromDate & "'  And  PTAct.EndDate > '" & FinalToDate & "') " & _
                          "  or ((PTAct.CompletionDate > '" & finalFromDate & "' And PTAct.CompletionDate < '" & FinalToDate & "') And (PTAct.StartDate > '" & finalFromDate & "' And PTAct.StartDate < '" & FinalToDate & "')  And  PTAct.EndDate > '" & FinalToDate & "') " & _
                          "  or ((PTAct.CompletionDate > '" & finalFromDate & "' And PTAct.CompletionDate < '" & FinalToDate & "') And PTAct.StartDate > '" & FinalToDate & "'   And  PTAct.EndDate > '" & FinalToDate & "') " & _
                          "  or (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate is null   And  PTAct.EndDate is null) " & _
                          "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate < '" & finalFromDate & "'   And  PTAct.EndDate is null) " & _
                          "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And (PTAct.StartDate > '" & finalFromDate & "' and PTAct.StartDate < '" & FinalToDate & "')   And  PTAct.EndDate is null) " & _
                          "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate is null   And  PTAct.EndDate < '" & finalFromDate & "') " & _
                          "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate < '" & finalFromDate & "'   And  PTAct.EndDate < '" & finalFromDate & "') " & _
                          "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate is null   And  (PTAct.EndDate >'" & finalFromDate & "' and PTAct.EndDate< '" & FinalToDate & "')) " & _
                          "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate < '" & finalFromDate & "'   And  (PTAct.EndDate >'" & finalFromDate & "' and PTAct.EndDate< '" & FinalToDate & "')) " & _
                          "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And (PTAct.StartDate > '" & finalFromDate & "' And PTAct.StartDate < '" & FinalToDate & "')  And  (PTAct.EndDate >'" & finalFromDate & "' and PTAct.EndDate< '" & FinalToDate & "')) " & _
                          "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate is null  And  PTAct.EndDate >'" & FinalToDate & "') " & _
                          "  or  (PTAct.CompletionDate > '" & FinalToDate & "'  And PTAct.StartDate < '" & finalFromDate & "' And  PTAct.EndDate >'" & FinalToDate & "') " & _
                          "  or  (PTAct.CompletionDate > '" & FinalToDate & "' And  (PTAct.StartDate > '" & finalFromDate & "' And PTAct.StartDate < '" & FinalToDate & "') And PTAct.EndDate >'" & FinalToDate & "') " & _
                          " )  "
                End If
                strQry &= "                       UNION                       " & _
                    " Select GrpActMst.pRowID, " & _
                    " GrpActMst.pRowID As GroupActivityID, ISnull(GrpActMst.SeqNo,0) As GroupSeqNo, " & _
                    " '' As ActivityID, '' As VendorRowID, " & _
                    " '<b>' + ISNULL(GrpActMst.GroupActivity,'') + '</b>' As DisplayDescr, " & _
                    " Null As StartDt, Null As EndDt, Null As CompletionDt, " & _
                    " 2 as ActivityType, space(1) As PutSpace " & _
                    " From ProjectTrackerGroupActivityMst GrpActMst " & _
                    " Where GrpActMst.HdrID = '" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' ) tbl " & _
                    " Where (CompletionDt > '" & finalFromDate & "' Or  CompletionDt is null) " & _
                    " Order by GroupSeqNo, GroupActivityID, StartDt, EndDt, CompletionDt  "


                strQry &= "            " & Chr(253) & "            " & _
                    " Select ContextID, Description, recDt " & _
                    " From Comment " & _
                    " Where ContextType = '91' And Visibility = 1 " & _
                    " And ContextID = '" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' " & _
                    " Order by recDt desc "

                strQry &= "            " & Chr(253) & "            " & _
                   " Select venAct.pRowID, " & _
                   " GrpActMst.pRowID As GroupActivityID, Isnull(GrpActMst.SeqNo,0) As GroupSeqNo, " & _
                   " PTAct.pRowID As ActivityID, venAct.pRowID As VendorRowID, " & _
                   " ISNULL(Asso.DisplayName,'') As DisplayDescr, " & _
                   " venAct.StartDate As StartDt, venAct.EndDate As EndDt, venAct.CompletionDate As CompletionDt, " & _
                   " space(8) As PutSpace " & _
                   " From ProjectTrackerVendorActivity venAct " & _
                   " Inner Join ProjectTrackerActivity PTAct On PTAct.pRowID = venAct.ActivityID " & _
                   " Left Join ProjectTrackerGroupActivityMst GrpActMst On GrpActMst.pRowID = PTAct.GroupActivityID " & _
                   " Left Join ProjectTrackerVendor ven On ven.pRowID = venAct.VendorRowID " & _
                   " Left Join AssoHeader Asso On Asso.pRowID = ven.VendorID " & _
                   " Where venAct.IsSelect=1 " & _
                   "   And venAct.HdrID = '" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' "
                If CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) = "Null" Then
                    strQry &= "And ((venAct.CompletionDate is null And venAct.EndDate is null And venAct.StartDate is null )      " & _
                           "  Or (venAct.CompletionDate is null And venAct.EndDate is null And venAct.StartDate <'" & finalFromDate & "' )      " & _
                           "  Or (venAct.CompletionDate is null And venAct.EndDate is null And (venAct.StartDate > '" & finalFromDate & "' And venAct.StartDate < '" & FinalToDate & "')) " & _
                           "  or (venAct.CompletionDate is null And venAct.EndDate < '" & finalFromDate & "'  And venAct.StartDate is null ) " & _
                           "  or (venAct.CompletionDate is null And venAct.EndDate < '" & finalFromDate & "'  And venAct.StartDate < '" & finalFromDate & "' ) " & _
                           "  or (venAct.CompletionDate is null And (venAct.EndDate > '" & finalFromDate & "' And venAct.EndDate < '" & FinalToDate & "')   And venAct.StartDate  is null ) " & _
                           "  or (venAct.CompletionDate is null And (venAct.EndDate > '" & finalFromDate & "' And venAct.EndDate < '" & FinalToDate & "') And  venAct.StartDate < '" & finalFromDate & "') " & _
                           "  or (venAct.CompletionDate is null And (venAct.EndDate > '" & finalFromDate & "' And venAct.EndDate < '" & FinalToDate & "') And  (venAct.StartDate > '" & finalFromDate & "' And venAct.StartDate < '" & FinalToDate & "')) " & _
                           "  or (venAct.CompletionDate is null And venAct.EndDate > '" & FinalToDate & "' And  venAct.StartDate is null) " & _
                           "  Or (venAct.CompletionDate is null And venAct.EndDate > '" & FinalToDate & "' And  venAct.StartDate < '" & finalFromDate & "') " & _
                           "  or (venAct.CompletionDate is null And venAct.EndDate > '" & FinalToDate & "' And  (venAct.StartDate >'" & finalFromDate & "' And venAct.StartDate< '" & FinalToDate & "')) " & _
                           "  or (venAct.EndDate is null And venAct.StartDate is Null  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "')) " & _
                           "  or (venAct.EndDate is null And venAct.StartDate < '" & finalFromDate & "' And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "'))" & _
                           "  or (venAct.EndDate is null And (venAct.StartDate >'" & finalFromDate & "' And venAct.StartDate<'" & FinalToDate & "') And    (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "'))     " & _
                           "  or (venAct.EndDate is null And venAct.StartDate > '" & FinalToDate & "'  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "'))     " & _
                           "  or (venAct.EndDate < '" & finalFromDate & "' And venAct.StartDate is null  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "'))      " & _
                           "  or (venAct.EndDate < '" & finalFromDate & "' And venAct.StartDate < '" & finalFromDate & "'  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "'))      " & _
                           "  or ((venAct.EndDate > '" & finalFromDate & "' And venAct.EndDate < '" & FinalToDate & "') And venAct.StartDate is Null  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "')) " & _
                           "  or ((venAct.EndDate > '" & finalFromDate & "' And venAct.EndDate < '" & FinalToDate & "') And venAct.StartDate < '" & finalFromDate & "'  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "')) " & _
                           "  or ((venAct.EndDate > '" & finalFromDate & "' And venAct.EndDate < '" & FinalToDate & "') And (venAct.StartDate > '" & finalFromDate & "'  and venAct.StartDate < '" & FinalToDate & "')  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "')) " & _
                           "  or ((venAct.CompletionDate > '" & finalFromDate & "' And venAct.CompletionDate < '" & FinalToDate & "') And venAct.StartDate is Null  And  venAct.EndDate > '" & FinalToDate & "')   " & _
                           "  or ((venAct.CompletionDate > '" & finalFromDate & "' And venAct.CompletionDate < '" & FinalToDate & "') And venAct.StartDate < '" & finalFromDate & "'  And  venAct.EndDate > '" & FinalToDate & "') " & _
                           "  or ((venAct.CompletionDate > '" & finalFromDate & "' And venAct.CompletionDate < '" & FinalToDate & "') And (venAct.StartDate > '" & finalFromDate & "' And venAct.StartDate < '" & FinalToDate & "')  And  venAct.EndDate > '" & FinalToDate & "') " & _
                           "  or ((venAct.CompletionDate > '" & finalFromDate & "' And venAct.CompletionDate < '" & FinalToDate & "') And venAct.StartDate > '" & FinalToDate & "'   And  venAct.EndDate > '" & FinalToDate & "') " & _
                           "  or (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate is null   And  venAct.EndDate is null) " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate < '" & finalFromDate & "'   And  venAct.EndDate is null) " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And (venAct.StartDate > '" & finalFromDate & "' and venAct.StartDate < '" & FinalToDate & "')   And  venAct.EndDate is null) " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate is null   And  venAct.EndDate < '" & finalFromDate & "') " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate < '" & finalFromDate & "'   And  venAct.EndDate < '" & finalFromDate & "') " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate is null   And  (venAct.EndDate >'" & finalFromDate & "' and venAct.EndDate< '" & FinalToDate & "')) " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate < '" & finalFromDate & "'   And  (venAct.EndDate >'" & finalFromDate & "' and venAct.EndDate< '" & FinalToDate & "')) " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And (venAct.StartDate > '" & finalFromDate & "' And venAct.StartDate < '" & FinalToDate & "')  And  (venAct.EndDate >'" & finalFromDate & "' and venAct.EndDate< '" & FinalToDate & "')) " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate is null  And  venAct.EndDate >'" & FinalToDate & "') " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate < '" & finalFromDate & "' And  venAct.EndDate >'" & FinalToDate & "') " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "' And  (venAct.StartDate > '" & finalFromDate & "' And venAct.StartDate < '" & FinalToDate & "') And venAct.EndDate >'" & FinalToDate & "') " & _
                           "	)                                                                  "
                Else
                    strQry &= "And ((venAct.CompletionDate is null And venAct.EndDate is null And venAct.StartDate is null )      " & _
                           "  Or (venAct.CompletionDate is null And venAct.EndDate is null And venAct.StartDate <'" & finalFromDate & "' )      " & _
                           "  Or (venAct.CompletionDate is null And venAct.EndDate is null And (venAct.StartDate > '" & finalFromDate & "' And venAct.StartDate < '" & FinalToDate & "')) " & _
                           "  or (venAct.CompletionDate is null And venAct.EndDate < '" & finalFromDate & "'  And venAct.StartDate is null ) " & _
                           "  or (venAct.CompletionDate is null And venAct.EndDate < '" & finalFromDate & "'  And venAct.StartDate < '" & finalFromDate & "' ) " & _
                           "  or (venAct.CompletionDate is null And (venAct.EndDate > '" & finalFromDate & "' And venAct.EndDate < '" & FinalToDate & "')   And venAct.StartDate  is null ) " & _
                           "  or (venAct.CompletionDate is null And (venAct.EndDate > '" & finalFromDate & "' And venAct.EndDate < '" & FinalToDate & "') And  venAct.StartDate < '" & finalFromDate & "') " & _
                           "  or (venAct.CompletionDate is null And (venAct.EndDate > '" & finalFromDate & "' And venAct.EndDate < '" & FinalToDate & "') And  (venAct.StartDate > '" & finalFromDate & "' And venAct.StartDate < '" & FinalToDate & "')) " & _
                           "  or (venAct.CompletionDate is null And venAct.EndDate > '" & FinalToDate & "' And  venAct.StartDate is null) " & _
                           "  Or (venAct.CompletionDate is null And venAct.EndDate > '" & FinalToDate & "' And  venAct.StartDate < '" & finalFromDate & "') " & _
                           "  or (venAct.CompletionDate is null And venAct.EndDate > '" & FinalToDate & "' And  (venAct.StartDate >'" & finalFromDate & "' And venAct.StartDate< '" & FinalToDate & "')) " & _
                           "  or (venAct.EndDate is null And venAct.StartDate is Null  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "')) " & _
                           "  or (venAct.EndDate is null And venAct.StartDate < '" & finalFromDate & "' And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "'))" & _
                           "  or (venAct.EndDate is null And (venAct.StartDate >'" & finalFromDate & "' And venAct.StartDate<'" & FinalToDate & "') And    (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "'))     " & _
                           "  or (venAct.EndDate is null And venAct.StartDate > '" & FinalToDate & "'  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "'))     " & _
                           "  or (venAct.EndDate < '" & finalFromDate & "' And venAct.StartDate is null  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "'))      " & _
                           "  or (venAct.EndDate < '" & finalFromDate & "' And venAct.StartDate < '" & finalFromDate & "'  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "'))      " & _
                           "  or ((venAct.EndDate > '" & finalFromDate & "' And venAct.EndDate < '" & FinalToDate & "') And venAct.StartDate is Null  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "')) " & _
                           "  or ((venAct.EndDate > '" & finalFromDate & "' And venAct.EndDate < '" & FinalToDate & "') And venAct.StartDate < '" & finalFromDate & "'  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "')) " & _
                           "  or ((venAct.EndDate > '" & finalFromDate & "' And venAct.EndDate < '" & FinalToDate & "') And (venAct.StartDate > '" & finalFromDate & "'  and venAct.StartDate < '" & FinalToDate & "')  And  (venAct.CompletionDate >'" & finalFromDate & "' And venAct.CompletionDate< '" & FinalToDate & "')) " & _
                           "  or ((venAct.CompletionDate > '" & finalFromDate & "' And venAct.CompletionDate < '" & FinalToDate & "') And venAct.StartDate is Null  And  venAct.EndDate > '" & FinalToDate & "')   " & _
                           "  or ((venAct.CompletionDate > '" & finalFromDate & "' And venAct.CompletionDate < '" & FinalToDate & "') And venAct.StartDate < '" & finalFromDate & "'  And  venAct.EndDate > '" & FinalToDate & "') " & _
                           "  or ((venAct.CompletionDate > '" & finalFromDate & "' And venAct.CompletionDate < '" & FinalToDate & "') And (venAct.StartDate > '" & finalFromDate & "' And venAct.StartDate < '" & FinalToDate & "')  And  venAct.EndDate > '" & FinalToDate & "') " & _
                           "  or ((venAct.CompletionDate > '" & finalFromDate & "' And venAct.CompletionDate < '" & FinalToDate & "') And venAct.StartDate > '" & FinalToDate & "'   And  venAct.EndDate > '" & FinalToDate & "') " & _
                           "  or (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate is null   And  venAct.EndDate is null) " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate < '" & finalFromDate & "'   And  venAct.EndDate is null) " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And (venAct.StartDate > '" & finalFromDate & "' and venAct.StartDate < '" & FinalToDate & "')   And  venAct.EndDate is null) " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate is null   And  venAct.EndDate < '" & finalFromDate & "') " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate < '" & finalFromDate & "'   And  venAct.EndDate < '" & finalFromDate & "') " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate is null   And  (venAct.EndDate >'" & finalFromDate & "' and venAct.EndDate< '" & FinalToDate & "')) " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate < '" & finalFromDate & "'   And  (venAct.EndDate >'" & finalFromDate & "' and venAct.EndDate< '" & FinalToDate & "')) " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And (venAct.StartDate > '" & finalFromDate & "' And venAct.StartDate < '" & FinalToDate & "')  And  (venAct.EndDate >'" & finalFromDate & "' and venAct.EndDate< '" & FinalToDate & "')) " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate is null  And  venAct.EndDate >'" & FinalToDate & "') " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "'  And venAct.StartDate < '" & finalFromDate & "' And  venAct.EndDate >'" & FinalToDate & "') " & _
                           "  or  (venAct.CompletionDate > '" & FinalToDate & "' And  (venAct.StartDate > '" & finalFromDate & "' And venAct.StartDate < '" & FinalToDate & "') And venAct.EndDate >'" & FinalToDate & "') " & _
                           "	)  "
                End If
                strQry &= "Order by GroupSeqNo, GroupActivityID, ActivityID, StartDt, EndDt, CompletionDt,  VendorRowID "

                Dataset = CommonFxn.GetData(strQry)
                dtAllRows = Dataset.Tables(0)
                dtPrjComments = Dataset.Tables(1)
                dtVen = Dataset.Tables(2)

                If dtAllRows.Rows.Count = 0 Then
                    intMode = 1
                    drTemp = dtAllRows.NewRow()
                    drTemp("pRowID") = ""
                    drTemp("GroupActivityID") = ""
                    drTemp("GroupSeqNo") = 0
                    drTemp("ActivityID") = ""
                    drTemp("VendorRowID") = ""
                    drTemp("DisplayDescr") = ""
                    drTemp("StartDt") = DBNull.Value
                    drTemp("EndDt") = DBNull.Value
                    drTemp("CompletionDt") = DBNull.Value
                    drTemp("ActivityType") = 2
                    drTemp("PutSpace") = ""
                    dtAllRows.Rows.Add(drTemp)
                End If
                ' -----------------------------------------------------------------
                intRowCount = dtAllRows.Rows.Count + dtVen.Rows.Count
                Dim seqno = 0
                For intLoop = 0 To dtAllRows.Rows.Count - 1

                    seqno = dtAllRows.Rows(intLoop).Item("GroupSeqNo")
                    drTempActivity = dtAllRows.Select("GroupSeqNo = " & seqno & " and ActivityType <> 2")
                    drTempVendor = dtAllRows.Select("GroupSeqNo = " & seqno & " ")
                    If drTempActivity.Length < 1 Then
                        intRowCount = intRowCount - 1
                    End If
                Next
                If intRowCount = 0 Then
                    IntProjectNo = intRowCount + 1
                End If

                For intLoop = 0 To dtAllRows.Rows.Count - 1

                    intGroupSeqNo = dtAllRows.Rows(intLoop).Item("GroupSeqNo")
                    strActivityID = dtAllRows.Rows(intLoop).Item("ActivityID")
                    StrDisplayDescr = dtAllRows.Rows(intLoop).Item("DisplayDescr")
                    activityType = dtAllRows.Rows(intLoop).Item("ActivityType")

                    If dtAllRows.Rows(intLoop).Item("StartDt") Is DBNull.Value Then
                        StartDt = CDate("1-jan-1900")
                    Else
                        StartDt = dtAllRows.Rows(intLoop).Item("StartDt")
                    End If

                    If dtAllRows.Rows(intLoop).Item("EndDt") Is DBNull.Value Then
                        EndDt = CDate("1-jan-1900")
                    Else
                        EndDt = dtAllRows.Rows(intLoop).Item("EndDt")
                    End If

                    If dtAllRows.Rows(intLoop).Item("CompletionDt") Is DBNull.Value Then
                        CompletionDt = CDate("1-jan-1900")
                    Else
                        CompletionDt = dtAllRows.Rows(intLoop).Item("CompletionDt")

                    End If

                    If strActivityID <> "" Then

                    End If


                    'drTempActivity = dtAllRows.Select("GroupSeqNo = " & intGroupSeqNo & " and ActivityType = 0")
                    'If drTempActivity.Length < 1 Then
                    '    intRowCount = intRowCount - 1
                    'End If
                    blnProjectRepeat = dtDtl.Rows(j).Item("pRowID") = Trim(strProjectID)
                    drTempActivity = dtAllRows.Select("GroupSeqNo = " & intGroupSeqNo & " and ActivityType <>2")
                    If drTempActivity.Length > 0 Or IntProjectNo = 1 Then
                        Response.Write("<tr height='24'>")

                        If Not blnProjectRepeat Then
                            strAnchorPMEntry = "javascript:CallForm(" & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "PMENTRY" & Chr(34) & ")"
                            'Customer
                            Response.Write("<td rowspan='" & intRowCount & "' align='left' valign='middle' class='BorderLeftSilver BorderRight BorderTopSilver'>")
                            Response.Write("<a class='XXSmallQuestions' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtDtl.Rows(j).Item("Customer")), "'", "&#39") & "</a>")
                            Response.Write("&nbsp;</td>")

                            'Buyer
                            Response.Write("<td rowspan='" & intRowCount & "' align='left' valign='middle' class='BorderRight BorderTopSilver '>")
                            Response.Write("<a class='XXSmallQuestions' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtDtl.Rows(j).Item("BuyerContact")), "'", "&#39") & "</a>")
                            Response.Write("&nbsp;</td>")

                            'Project 
                            Response.Write("<td rowspan='" & intRowCount & "' align='left' valign='middle' class='BorderRight BorderTopSilver '>")
                            Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtDtl.Rows(j).Item("ProjectDescr")), "'", "&#39") & "</a>")
                            Response.Write("&nbsp;</td>")

                            'Targate Date
                            Response.Write("<td rowspan='" & intRowCount & "' nowrap align='left' valign='middle' class='BorderRight BorderTopSilver'>")
                            Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("TargetDate"), 4, True) & "</a>")
                            Response.Write("&nbsp;</td>")

                            'Project lead
                            Response.Write("<td rowspan='" & intRowCount & "' align='left' valign='middle' class='BorderRight BorderTopSilver'>")
                            Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtDtl.Rows(j).Item("ProjectLead")), "'", "&#39") & "<br/>" & Replace(Trim(dtDtl.Rows(j).Item("Team")), "'", "&#39") & "</a>")
                            Response.Write("&nbsp;</td>")

                            'Vendor Participating
                            Response.Write("<td rowspan='" & intRowCount & "' align='left' valign='middle' class='BorderRight  BorderTopSilver'>")
                            Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtDtl.Rows(j).Item("VendorParticipating")), "'", "&#39") & "</a>")
                            Response.Write("&nbsp;</td>")

                        End If


                        'Activity
                        'Response.Write("<td align='left' valign='middle' class='BorderRight " & IIf(intLoop = 0, "BorderTopSilver", "BorderTop") & " " & IIf(Trim(dtAllRows.Rows(intLoop).Item("ActivityID")) = "", "bg7", IIf(Trim(dtAllRows.Rows(intLoop).Item("ActivityID")) <> "" And Trim(dtAllRows.Rows(intLoop).Item("VendorRowID")) = "", "bg14", "")) & "'>")
                        'Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtAllRows.Rows(intLoop).Item("DisplayDescr")), "'", "&#39") & "</a>")

                        Response.Write("<td align='left' valign='middle' class='BorderRight " & IIf(intLoop = 0, "BorderTopSilver", "BorderTop") & " '>")
                        If drTempActivity.Length > 0 Then
                            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                            Response.Write("<tr>")
                            Response.Write("<td style='width:5%'>")
                            Response.Write("" & Replace(dtAllRows.Rows(intLoop).Item("PutSpace"), " ", "&nbsp;") & "")
                            Response.Write("</td>")
                            Response.Write("<td style='width:95%'>")
                            If Trim(dtAllRows.Rows(intLoop).Item("ActivityID")) = "" Then
                                Response.Write("" & Replace(Trim(StrDisplayDescr), "'", "&#39") & "")
                            Else
                                strAnchorActEntry = "javascript:CallForm(" & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(dtAllRows.Rows(intLoop).Item("ActivityID")) & Chr(34) & "," & Chr(34) & "PMACTENTRY" & Chr(34) & ")"
                                Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorActEntry & "'>" & Replace(Trim(StrDisplayDescr), "'", "&#39") & "</a>")

                            End If

                            Response.Write("</td>")
                            Response.Write("</tr>")
                            Response.Write("</table>")
                        Else : Response.Write("&nbsp;")
                        End If
                        Response.Write("</td>")

                        'Start Date
                        Response.Write("<td nowrap align='left' valign='middle' class='BorderRight " & IIf(intLoop = 0, "BorderTopSilver", "BorderTop") & "'>")
                        'If drTempActivity.Length > 0 Then
                        Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorActEntry & "'>" & IIf(StartDt = CDate("1-jan-1900"), "", CommonFxn.DateCheck.DateToString(StartDt, 4, True)) & "</a>")
                        'Else : Response.Write("&nbsp;")
                        'End If
                        Response.Write("&nbsp;</td>")

                        'End Date
                        Response.Write("<td nowrap align='left' valign='middle' class='BorderRight " & IIf(intLoop = 0, "BorderTopSilver", "BorderTop") & "'>")
                        'If drTempActivity.Length > 0 Then
                        Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorActEntry & "'>" & IIf(EndDt = CDate("1-jan-1900"), "", CommonFxn.DateCheck.DateToString(EndDt, 4, True)) & "</a>")
                        'Else : Response.Write("&nbsp;")
                        'End If
                        Response.Write("&nbsp;</td>")


                        ' 4 Week Columns


                        NewDate = dtDate1

                        For intLoop1 = 0 To 3
                            If drTempActivity.Length > 0 Then
                                If DateDiff(DateInterval.Day, NewDate, dtDate2) >= 0 Then

                                    '===============================================================================
                                    strStyle = ColorComparison(strActivityID, CompletionDt, StartDt, EndDt, NewDate, NewDate2, dtDate1, activityType)

                                    '===============================================================================

                                    Response.Write("<td nowrap align='center' style='Font-Size:X-Small; width:1%' valign='middle' class='BorderRight " & strStyle & " " & IIf(intLoop = 0, "BorderTopSilver", "BorderTop") & " '>")
                                    Response.Write("&nbsp;")
                                    Response.Write("</td>")
                                    NewDate = NewDate.AddDays(7)
                                    'Else
                                    '    Exit For
                                End If
                            Else : Response.Write("<td nowrap align='center' style='Font-Size:X-Small; width:1%' valign='middle' class='BorderRight " & IIf(intLoop = 0, "BorderTopSilver", "BorderTop") & " '>")
                                Response.Write("&nbsp;")
                                Response.Write("</td>")
                            End If
                        Next

                        'Activity Comments
                        If Trim(dtAllRows.Rows(intLoop).Item("ActivityID")) <> "" And Trim(dtAllRows.Rows(intLoop).Item("VendorRowID")) = "" Then
                            strQry = " Select ContextID, Description, recDt " & _
                                " From Comment " & _
                                " Where ContextType = '92' And Visibility = 1 " & _
                                " And ContextID = '" & Trim(dtAllRows.Rows(intLoop).Item("ActivityID")) & "' " & _
                                " Order by recDt desc"
                            Dataset = CommonFxn.GetData(strQry)
                            dtActComments = Dataset.Tables(0)

                        Else
                            If Not IsNothing(dtActComments) Then
                                dtActComments.Clear()
                            End If

                        End If

                        Response.Write("<td align='left' valign='middle' class='BorderRight " & IIf(intLoop = 0, "BorderTopSilver", "BorderTop") & "'>")
                        If Not IsNothing(dtActComments) Then
                            If dtActComments.Rows.Count > 0 Then
                                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                                For intLoop1 = 0 To dtActComments.Rows.Count - 1
                                    Response.Write("<tr>")
                                    Response.Write("<td align='left' valign='top' class='" & IIf(intLoop1 <> dtActComments.Rows.Count - 1, "BorderBottom", "") & " " & IIf(intLoop1 = 0, "blue", "") & "'>")
                                    Response.Write("" & Replace(Replace(Replace(Replace(Trim(dtActComments.Rows(intLoop1).Item("Description")), "'", "&#39"), Chr(34), ""), Chr(10), ""), Chr(13), "</br>") & "")
                                    Response.Write("</td>")
                                    Response.Write("</tr>")
                                Next

                                Response.Write("</table>")
                            Else
                                Response.Write("&nbsp;")
                            End If


                            Response.Write("&nbsp;</td>")
                        End If

                        ''Project Comments
                        If Not blnProjectRepeat Then
                            Response.Write("<td rowspan='" & intRowCount & "' align='left' valign='top' class='BorderRightSilver BorderTopSilver'>")
                            If dtPrjComments.Rows.Count > 0 Then
                                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

                                For intLoop1 = 0 To dtPrjComments.Rows.Count - 1
                                    Response.Write("<tr>")
                                    Response.Write("<td align='left' valign='top' class='" & IIf(intLoop1 <> dtPrjComments.Rows.Count - 1, "BorderBottom", "") & " " & IIf(intLoop1 = 0, "blue", "") & "'>")
                                    Response.Write("" & Replace(Trim(dtPrjComments.Rows(intLoop1).Item("Description")), "'", "&#39") & "")
                                    Response.Write("</td>")
                                    Response.Write("</tr>")
                                Next

                                Response.Write("</table>")

                            Else
                                Response.Write("&nbsp;")
                            End If

                            Response.Write("&nbsp;</td>")
                        End If
                        Response.Write("</tr>")

                        'For Vendor

                        drVendor = dtVen.Select("GroupSeqNo=" & intGroupSeqNo & " and ActivityID='" & strActivityID & "'")

                        If drVendor.Length > 0 Then
                            For intVendor = 0 To drVendor.Length - 1

                                StrDisplayDescr = drVendor(intVendor).Item("DisplayDescr")

                                If drVendor(intVendor).Item("StartDt") Is DBNull.Value Then
                                    StartDt = CDate("1-jan-1900")
                                Else
                                    StartDt = drVendor(intVendor).Item("StartDt")
                                End If

                                If drVendor(intVendor).Item("EndDt") Is DBNull.Value Then
                                    EndDt = CDate("1-jan-1900")
                                Else
                                    EndDt = drVendor(intVendor).Item("EndDt")
                                End If

                                If drVendor(intVendor).Item("CompletionDt") Is DBNull.Value Then
                                    CompletionDt = CDate("1-jan-1900")
                                Else
                                    CompletionDt = drVendor(intVendor).Item("CompletionDt")

                                End If

                                Response.Write("<tr>")
                                Response.Write("<td align='left' valign='middle' class='BorderRight BorderTop '>")

                                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                                Response.Write("<tr>")
                                Response.Write("<td style='width:5%'>")
                                Response.Write("" & Replace(drVendor(intVendor).Item("PutSpace"), " ", "&nbsp;") & "")
                                Response.Write("</td>")
                                Response.Write("<td style='width:95%'>")
                                If Trim(drVendor(intVendor).Item("ActivityID")) = "" Then
                                    Response.Write("" & Replace(Trim(StrDisplayDescr), "'", "&#39") & "")
                                Else
                                    strAnchorActEntry = "javascript:CallForm(" & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & Trim(dtAllRows.Rows(intLoop).Item("ActivityID")) & Chr(34) & "," & Chr(34) & "PMACTENTRY" & Chr(34) & ")"
                                    Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorActEntry & "'>" & Replace(Trim(StrDisplayDescr), "'", "&#39") & "</a>")

                                End If

                                Response.Write("</td>")
                                Response.Write("</tr>")
                                Response.Write("</table>")

                                Response.Write("&nbsp;</td>")

                                'Start Date
                                Response.Write("<td nowrap align='left' valign='middle' class='BorderRight BorderTop'>")
                                Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorActEntry & "'>" & IIf(StartDt = CDate("1-Jan-1900"), "", CommonFxn.DateCheck.DateToString(StartDt, 4, True)) & "</a>")
                                Response.Write("&nbsp;</td>")

                                'End Date
                                Response.Write("<td nowrap align='left' valign='middle' class='BorderRight  BorderTop'>")
                                Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorActEntry & "'>" & IIf(EndDt = CDate("1-Jan-1900"), "", CommonFxn.DateCheck.DateToString(EndDt, 4, True)) & "</a>")
                                Response.Write("&nbsp;</td>")

                                ' 4 Week Columns


                                NewDate = dtDate1
                                For intLoop1 = 0 To 3
                                    If DateDiff(DateInterval.Day, NewDate, dtDate2) >= 0 Then

                                        '===============================================================================
                                        strStyle = ColorComparison(strActivityID, CompletionDt, StartDt, EndDt, NewDate, NewDate2, dtDate1)
                                        '===============================================================================

                                        Response.Write("<td nowrap align='center' style='Font-Size:X-Small; width:1%' valign='middle' class='BorderRight " & strStyle & " " & "BorderTop" & " '>")
                                        Response.Write("&nbsp;")
                                        Response.Write("</td>")
                                        NewDate = NewDate.AddDays(7)
                                        'Else
                                        '    Exit For
                                    End If
                                Next

                                'Activity Comments
                                If Trim(drVendor(intVendor).Item("ActivityID")) <> "" And Trim(drVendor(intVendor).Item("VendorRowID")) <> "" Then
                                    strQry = " Select ContextID, Description, recDt " & _
                                        " From Comment " & _
                                        " Where ContextType = '93' And Visibility = 1 " & _
                                        " And ContextID = '" & Trim(drVendor(intVendor).Item("VendorRowID")) & "' " & _
                                        " Order by recDt desc"

                                    Dataset = CommonFxn.GetData(strQry)
                                    dtActComments = Dataset.Tables(0)
                                Else
                                    If Not IsNothing(dtActComments) Then
                                        dtActComments.Clear()
                                    End If

                                End If

                                Response.Write("<td align='left' valign='middle' class='BorderRight BorderTop'>")
                                If Not IsNothing(dtActComments) Then
                                    If dtActComments.Rows.Count > 0 Then
                                        Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                                        For intLoop1 = 0 To dtActComments.Rows.Count - 1
                                            Response.Write("<tr>")
                                            Response.Write("<td align='left' valign='top' class='" & IIf(intLoop1 <> dtActComments.Rows.Count - 1, "BorderBottom", "") & " " & IIf(intLoop1 = 0, "blue", "") & "'>")
                                            Response.Write("" & Replace(Replace(Replace(Replace(Trim(dtActComments.Rows(intLoop1).Item("Description")), "'", "&#39"), Chr(34), ""), Chr(10), ""), Chr(13), "</br>") & "")
                                            Response.Write("</td>")
                                            Response.Write("</tr>")
                                        Next

                                        Response.Write("</table>")
                                    Else
                                        Response.Write("&nbsp;")
                                    End If
                                End If

                                Response.Write("&nbsp;</td>")

                                ' ''Project Comments
                                '-------------------------------------


                                '------------------------------------------
                                Response.Write("</tr>")
                            Next
                        End If
                        strProjectID = Trim(dtDtl.Rows(j).Item("pRowID"))
                    End If



                Next
                IntProjectNo = IntProjectNo - 1
            Next
            ' -----------------------------------------------------------------------
            intCount = intCount + 11
            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & intCount & "' >&nbsp;</td></tr>")
            Response.Write("</table>")

            ' -- Legends ------------------------------------------------------------
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' >&nbsp;</td>")

            Response.Write("<td nowrap align='left' >")
            Response.Write("<span class='questions BorderTopSilver BorderBottomSilver BorderLeftSilver BorderRightSilver white' >&nbsp;&nbsp;&nbsp;</span>&nbsp;")
            Response.Write("<span class='questions'>Open - Not yet started;</span>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' >")
            Response.Write("<span class='questions BorderTopSilver BorderBottomSilver BorderLeftSilver BorderRightSilver BGgreen' >&nbsp;&nbsp;&nbsp;</span>&nbsp;")
            Response.Write("<span class='questions'>Pending or Started;</span>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' >")
            Response.Write("<span class='questions BorderTopSilver BorderBottomSilver BorderLeftSilver BorderRightSilver BGred' >&nbsp;&nbsp;&nbsp;</span>&nbsp;")
            Response.Write("<span class='questions'>Delayed/ Over due;</span>&nbsp;")
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' >")
            Response.Write("<span class='questions BorderTopSilver BorderBottomSilver BorderLeftSilver BorderRightSilver BGblack' >&nbsp;&nbsp;&nbsp;</span>&nbsp;")
            Response.Write("<span class='questions'>Completed & Closed</span>&nbsp;")
            Response.Write("</td>")

            Response.Write("</tr>")
            Response.Write("<tr><td class='BorderTop' colspan='5' >&nbsp;</td></tr>")
            Response.Write("</table>")
            ' -----------------------------------------------------------------------

            ' -- Future, Close, File - Projects -------------------------------------
            Dim intLoop2 As Integer
            Qry = " Select * From UserMaster UM " & _
                " Left Join SubTeamHdr SHdr On Shdr.HeadUserID = UM.pUserID " & _
                " Where UM.pUserID = '" & Trim(CommonFxn.User.ID) & "' " & _
                " And SHdr.UserType = '05' "
            dsTemp = CommonFxn.GetData(Qry)


            ' Load Futuristic Project ---------------------
            strQry = " Select Hdr.pRowID, Hdr.ProjectDescr, Hdr.BuyerContact, Hdr.StatusRemarks " & _
                " From ProjectTrackerHdr Hdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = Hdr.CustomerID " & _
                " Left Join TeamHdr TH On TH.pRowID = Hdr.TeamID " & _
                " Left Join (Select MR.HdrID, UM.UserName, MR.MRID " & _
                "           From ProjectTrackerMR MR " & _
                "           Left Join SubTeamHdr SHdr On Shdr.pRowID = MR.MRID " & _
                "           Left Join UserMaster UM On UM.pUserID=Shdr.HeadUserID " & _
                "           Where MR.ProjectLead = 1) Tbl On Tbl.HdrID = Hdr.pRowID " & _
                " Where Hdr.Status = '60'"
            If dsTemp.Tables(0).Rows.Count = 0 Then
                strQry &= " And Hdr.pRowID In (Select MR.HdrID " & _
                                    " From ProjectTrackerMR MR " & _
                                    " Left Join SubTeamHdr SHdr On Shdr.pRowID = MR.MRID " & _
                                    " Left Join UserMaster UM On UM.pUserID = Shdr.HeadUserID " & _
                                    " Where UM.pUserID = '" & Trim(CommonFxn.User.ID) & "') "
            End If

            If intEntryMode > 1 Then
                ' -- Advance Search ---------------------------------------------------
                ' Search
                If Trim(arrParamString(45)) <> "" Then
                    strQry &= " And (Hdr.ProjectDescr like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                        " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or ISNULL(Hdr.BuyerContact,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or ISNULL(TH.TeamDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or ISNULL(Tbl.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or Hdr.pRowID In (Select Ven.HdrID " & _
                        "                   From ProjectTrackerVendor Ven " & _
                        "                   Left Join AssoHeader ASS On Ass.pRowID = Ven.VendorID " & _
                        "                   Where ISNULL(ASS.DisplayName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                        "                   And Ven.chkActive = 1) " & _
                        " Or Hdr.pRowID In (Select PTmr.HdrID " & _
                        "                   From ProjectTrackerMR PTmr " & _
                        "                   Inner Join SubTeamHdr stHdr on stHdr.pRowID = PTmr.MRID " & _
                        "                   Inner Join UserMaster um on um.pUserID = stHdr.HeadUserID " & _
                        "                   Where ISNULL(um.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                        " Or Hdr.pRowID In (Select HdrID " & _
                        "                   From ProjectTrackerGroupActivityMst GrpMst " & _
                        "                   Where GroupActivity like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                        " Or Hdr.pRowID In (Select HdrID " & _
                        "                   From ProjectTrackerActivity ActMst " & _
                        "                   Where ActivityDesc like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                        " ) "
                End If

                ' Selection Criteria
                If Trim(arrParamString(81)) <> "" Then strQry &= " And Hdr.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
                If Trim(arrParamString(82)) <> "" Then strQry &= " And Hdr.TeamID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
                If Trim(arrParamString(83)) <> "" Then strQry &= " And Tbl.MRID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
                If Trim(arrParamString(84)) <> "" Then strQry &= " And Hdr.pRowID in (Select HdrID " & _
                                                        " From ProjectTrackerMR " & _
                                                        " Where MRID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ") ") & " ) "
                If Trim(arrParamString(85)) <> "" Then strQry &= " And Hdr.pRowID in (Select HdrID " & _
                                                        " From ProjectTrackerVendor " & _
                                                        " Where VendorID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

                ' ---------------------------------------------------------------------
            Else
                'Search
                If Trim(strNavSearchText) <> "" Then
                    strQry &= " And (Hdr.ProjectDescr like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%' " & _
                        " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or ISNULL(Hdr.BuyerContact,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or ISNULL(TH.TeamDescr,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or ISNULL(Tbl.UserName,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or Hdr.pRowID In (Select Ven.HdrID " & _
                        "                   From ProjectTrackerVendor Ven " & _
                        "                   Left Join AssoHeader ASS On Ass.pRowID = Ven.VendorID " & _
                        "                   Where ISNULL(ASS.DisplayName,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'  And Ven.chkActive = 1))"
                End If
            End If

            strQry &= " Order By Cust.DisplayName, Hdr.BuyerContact, TH.TeamDescr, " & _
                      " Tbl.UserName, Hdr.CreationDate desc"
            ' --------------------------------------------

            ' Load Close Project -------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select Hdr.pRowID, Hdr.ProjectDescr, Hdr.BuyerContact, Hdr.StatusRemarks " & _
                " From ProjectTrackerHdr Hdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = Hdr.CustomerID " & _
                " Left Join TeamHdr TH On TH.pRowID = Hdr.TeamID " & _
                " Left Join (Select MR.HdrID, UM.UserName, MR.MRID " & _
                "           From ProjectTrackerMR MR " & _
                "           Left Join SubTeamHdr SHdr On Shdr.pRowID = MR.MRID " & _
                "           Left Join UserMaster UM On UM.pUserID=Shdr.HeadUserID " & _
                "           Where MR.ProjectLead = 1) Tbl On Tbl.HdrID = Hdr.pRowID " & _
                " Where Hdr.Status = '30'"
            If dsTemp.Tables(0).Rows.Count = 0 Then
                strQry &= " And Hdr.pRowID In (Select MR.HdrID " & _
                                    " From ProjectTrackerMR MR " & _
                                    " Left Join SubTeamHdr SHdr On Shdr.pRowID = MR.MRID " & _
                                    " Left Join UserMaster UM On UM.pUserID = Shdr.HeadUserID " & _
                                    " Where UM.pUserID = '" & Trim(CommonFxn.User.ID) & "') "
            End If

            If intEntryMode > 1 Then
                ' -- Advance Search ---------------------------------------------------
                ' Search
                If Trim(arrParamString(45)) <> "" Then
                    strQry &= " And (Hdr.ProjectDescr like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                        " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or ISNULL(Hdr.BuyerContact,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or ISNULL(TH.TeamDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or ISNULL(Tbl.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or Hdr.pRowID In (Select Ven.HdrID " & _
                        "                   From ProjectTrackerVendor Ven " & _
                        "                   Left Join AssoHeader ASS On Ass.pRowID = Ven.VendorID " & _
                        "                   Where ISNULL(ASS.DisplayName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                        "                   And Ven.chkActive = 1) " & _
                        " Or Hdr.pRowID In (Select PTmr.HdrID " & _
                        "                   From ProjectTrackerMR PTmr " & _
                        "                   Inner Join SubTeamHdr stHdr on stHdr.pRowID = PTmr.MRID " & _
                        "                   Inner Join UserMaster um on um.pUserID = stHdr.HeadUserID " & _
                        "                   Where ISNULL(um.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                        " Or Hdr.pRowID In (Select HdrID " & _
                        "                   From ProjectTrackerGroupActivityMst GrpMst " & _
                        "                   Where GroupActivity like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                        " Or Hdr.pRowID In (Select HdrID " & _
                        "                   From ProjectTrackerActivity ActMst " & _
                        "                   Where ActivityDesc like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                        " ) "
                End If

                ' Selection Criteria
                If Trim(arrParamString(81)) <> "" Then strQry &= " And Hdr.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
                If Trim(arrParamString(82)) <> "" Then strQry &= " And Hdr.TeamID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
                If Trim(arrParamString(83)) <> "" Then strQry &= " And Tbl.MRID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
                If Trim(arrParamString(84)) <> "" Then strQry &= " And Hdr.pRowID in (Select HdrID " & _
                                                        " From ProjectTrackerMR " & _
                                                        " Where MRID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ") ") & " ) "
                If Trim(arrParamString(85)) <> "" Then strQry &= " And Hdr.pRowID in (Select HdrID " & _
                                                        " From ProjectTrackerVendor " & _
                                                        " Where VendorID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

                ' ---------------------------------------------------------------------
            Else
                'Search
                If Trim(strNavSearchText) <> "" Then
                    strQry &= " And (Hdr.ProjectDescr like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%' " & _
                        " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or ISNULL(Hdr.BuyerContact,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or ISNULL(TH.TeamDescr,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or ISNULL(Tbl.UserName,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or Hdr.pRowID In (Select Ven.HdrID " & _
                        "                   From ProjectTrackerVendor Ven " & _
                        "                   Left Join AssoHeader ASS On Ass.pRowID = Ven.VendorID " & _
                        "                   Where ISNULL(ASS.DisplayName,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'  And Ven.chkActive = 1))"
                End If
            End If

            strQry &= " Order By Cust.DisplayName, Hdr.BuyerContact, TH.TeamDescr, " & _
                      " Tbl.UserName, Hdr.CreationDate desc"
            ' --------------------------------------------

            ' Load File Project --------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select Hdr.pRowID, Hdr.ProjectDescr, Hdr.BuyerContact, Hdr.StatusRemarks " & _
                " From ProjectTrackerHdr Hdr " & _
                " Left Join AssoHeader Cust On Cust.pRowID = Hdr.CustomerID " & _
                " Left Join TeamHdr TH On TH.pRowID = Hdr.TeamID " & _
                " Left Join (Select MR.HdrID, UM.UserName, MR.MRID " & _
                "           From ProjectTrackerMR MR " & _
                "           Left Join SubTeamHdr SHdr On Shdr.pRowID = MR.MRID " & _
                "           Left Join UserMaster UM On UM.pUserID=Shdr.HeadUserID " & _
                "           Where MR.ProjectLead = 1) Tbl On Tbl.HdrID = Hdr.pRowID " & _
                " Where Hdr.Status = '20'"
            If dsTemp.Tables(0).Rows.Count = 0 Then
                strQry &= " And Hdr.pRowID In (Select MR.HdrID " & _
                                    " From ProjectTrackerMR MR " & _
                                    " Left Join SubTeamHdr SHdr On Shdr.pRowID = MR.MRID " & _
                                    " Left Join UserMaster UM On UM.pUserID = Shdr.HeadUserID " & _
                                    " Where UM.pUserID = '" & Trim(CommonFxn.User.ID) & "') "
            End If

            If intEntryMode > 1 Then
                ' -- Advance Search ---------------------------------------------------
                ' Search
                If Trim(arrParamString(45)) <> "" Then
                    strQry &= " And (Hdr.ProjectDescr like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                        " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or ISNULL(Hdr.BuyerContact,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or ISNULL(TH.TeamDescr,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or ISNULL(Tbl.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%'" & _
                        " Or Hdr.pRowID In (Select Ven.HdrID " & _
                        "                   From ProjectTrackerVendor Ven " & _
                        "                   Left Join AssoHeader ASS On Ass.pRowID = Ven.VendorID " & _
                        "                   Where ISNULL(ASS.DisplayName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%' " & _
                        "                   And Ven.chkActive = 1) " & _
                        " Or Hdr.pRowID In (Select PTmr.HdrID " & _
                        "                   From ProjectTrackerMR PTmr " & _
                        "                   Inner Join SubTeamHdr stHdr on stHdr.pRowID = PTmr.MRID " & _
                        "                   Inner Join UserMaster um on um.pUserID = stHdr.HeadUserID " & _
                        "                   Where ISNULL(um.UserName,'') like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                        " Or Hdr.pRowID In (Select HdrID " & _
                        "                   From ProjectTrackerGroupActivityMst GrpMst " & _
                        "                   Where GroupActivity like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                        " Or Hdr.pRowID In (Select HdrID " & _
                        "                   From ProjectTrackerActivity ActMst " & _
                        "                   Where ActivityDesc like '%" & Replace(Trim(arrParamString(45)), "'", "''") & "%') " & _
                        " ) "
                End If

                ' Selection Criteria
                If Trim(arrParamString(81)) <> "" Then strQry &= " And Hdr.CustomerID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")
                If Trim(arrParamString(82)) <> "" Then strQry &= " And Hdr.TeamID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")
                If Trim(arrParamString(83)) <> "" Then strQry &= " And Tbl.MRID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")
                If Trim(arrParamString(84)) <> "" Then strQry &= " And Hdr.pRowID in (Select HdrID " & _
                                                        " From ProjectTrackerMR " & _
                                                        " Where MRID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ") ") & " ) "
                If Trim(arrParamString(85)) <> "" Then strQry &= " And Hdr.pRowID in (Select HdrID " & _
                                                        " From ProjectTrackerVendor " & _
                                                        " Where VendorID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ") ") & " ) "

                ' ---------------------------------------------------------------------
            Else
                'Search
                If Trim(strNavSearchText) <> "" Then
                    strQry &= " And (Hdr.ProjectDescr like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%' " & _
                        " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or ISNULL(Hdr.BuyerContact,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or ISNULL(TH.TeamDescr,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or ISNULL(Tbl.UserName,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'" & _
                        " Or Hdr.pRowID In (Select Ven.HdrID " & _
                        "                   From ProjectTrackerVendor Ven " & _
                        "                   Left Join AssoHeader ASS On Ass.pRowID = Ven.VendorID " & _
                        "                   Where ISNULL(ASS.DisplayName,'') like '%" & Replace(Trim(strNavSearchText), "'", "''") & "%'  And Ven.chkActive = 1))"
                End If
            End If

            strQry &= " Order By Cust.DisplayName, Hdr.BuyerContact, TH.TeamDescr, " & _
                      " Tbl.UserName, Hdr.CreationDate desc"
            ' --------------------------------------------

            Dataset = CommonFxn.GetData(strQry)
            dtFuturistic = Dataset.Tables(0)
            dtClose = Dataset.Tables(1)
            dtFile = Dataset.Tables(2)

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<tr class='silver' style='height:24px'>")

            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver BorderLeftSilver BorderRightSilver BorderBottomSilver'>&nbsp;")
            Response.Write("<a id='Future' class='AncHomePage SmallCaps' href='#Top' style='Font-size:small'>Future Project(s)</a>")
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver BorderRightSilver BorderBottomSilver'>&nbsp;")
            Response.Write("<a id='Closed' class='AncHomePage SmallCaps' href='#Top' style='Font-size:small'>Closed Project(s)</a>")
            Response.Write("</td>")

            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver BorderRightSilver BorderBottomSilver'>&nbsp;")
            Response.Write("<a id='Filed' class='AncHomePage SmallCaps' href='#Top' style='Font-size:small'>File Project(s)</a>")
            Response.Write("</td>")

            Response.Write("</tr>")

            Response.Write("<tr class='silver' style='height:24'>")

            '-- Future -----------------------------------
            Response.Write("<td class='BorderLeftSilver BorderRightSilver' valign='top'>")
            If dtFuturistic.Rows.Count > 0 Then
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                Response.Write("<tr class='silver' style='height:24px'>")
                Response.Write("<td nowrap align='center' valign='middle' class=' XXSmall Bold BorderRightWhite' style='width :13%'>Project</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' XXSmall Bold BorderRightWhite' style='width :10%'>Contact</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' XXSmall Bold' style='width :10%'>Date when to<br />Initiate</td>")
                Response.Write("</tr>")

                For intLoop2 = 0 To dtFuturistic.Rows.Count - 1
                    strAnchorPMEntry = "javascript:CallForm(" & Chr(34) & Trim(dtFuturistic.Rows(intLoop2).Item("pRowID")) & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "PMENTRY" & Chr(34) & ")"

                    Response.Write("<tr class='white'>")
                    Response.Write("<td align='left' valign='middle' class='BorderRight " & IIf(intLoop2 = 0, "BorderTopSilver", "BorderTop") & " '>")
                    Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtFuturistic.Rows(intLoop2).Item("ProjectDescr")), "'", "&#39") & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td align='left' valign='middle' class='BorderRight " & IIf(intLoop2 = 0, "BorderTopSilver", "BorderTop") & " '>")
                    Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtFuturistic.Rows(intLoop2).Item("BuyerContact")), "'", "&#39") & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td align='left' valign='middle' class='" & IIf(intLoop2 = 0, "BorderTopSilver", "BorderTop") & " '>")
                    Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtFuturistic.Rows(intLoop2).Item("StatusRemarks")), "'", "&#39") & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                Next

                Response.Write("</table>")
            Else
                Response.Write("&nbsp;")
            End If

            Response.Write("</td>")

            '-- Close ------------------------------------
            Response.Write("<td class=' BorderRightSilver' valign='top'>")
            If dtClose.Rows.Count > 0 Then
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                Response.Write("<tr class='Silver' style='height:24px'>")
                Response.Write("<td nowrap align='center' valign='middle' class=' XXSmall Bold BorderRightWhite' style='width :13%'>Project</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' XXSmall Bold BorderRightWhite' style='width :10%'>Contact</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' XXSmall Bold ' style='width :10%'>Report</td>")
                Response.Write("</tr>")

                For intLoop2 = 0 To dtClose.Rows.Count - 1
                    strAnchorPMEntry = "javascript:CallForm(" & Chr(34) & Trim(dtClose.Rows(intLoop2).Item("pRowID")) & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "PMENTRY" & Chr(34) & ")"
                    Response.Write("<tr class='white'>")
                    Response.Write("<td align='left' valign='middle' class='BorderRight " & IIf(intLoop2 = 0, "BorderTopSilver", "BorderTop") & " '>")
                    Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtClose.Rows(intLoop2).Item("ProjectDescr")), "'", "&#39") & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td align='left' valign='middle' class='BorderRight " & IIf(intLoop2 = 0, "BorderTopSilver", "BorderTop") & " '>")
                    Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtClose.Rows(intLoop2).Item("BuyerContact")), "'", "&#39") & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td align='left' valign='middle' class='" & IIf(intLoop2 = 0, "BorderTopSilver", "BorderTop") & " '>")
                    Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtClose.Rows(intLoop2).Item("StatusRemarks")), "'", "&#39") & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                Next

                Response.Write("</table>")
            Else
                Response.Write("&nbsp;")
            End If

            Response.Write("</td>")

            '-- File -------------------------------------
            Response.Write("<td class=' BorderRightSilver' valign='top'>")

            If dtFile.Rows.Count > 0 Then
                Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
                Response.Write("<tr class='silver' style='height:24px'>")
                Response.Write("<td nowrap align='center' valign='middle' class=' XXSmall Bold  BorderRightWhite' style='width :13%'>Project</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' XXSmall Bold  BorderRightWhite' style='width :10%'>Contact</td>")
                Response.Write("<td nowrap align='center' valign='middle' class=' XXSmall Bold  ' style='width :10%'>Report</td>")
                Response.Write("</tr>")

                For intLoop2 = 0 To dtFile.Rows.Count - 1
                    strAnchorPMEntry = "javascript:CallForm(" & Chr(34) & Trim(dtFile.Rows(intLoop2).Item("pRowID")) & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & Chr(34) & "PMENTRY" & Chr(34) & ")"
                    Response.Write("<tr class='white'>")
                    Response.Write("<td align='left' valign='middle' class='BorderRight " & IIf(intLoop2 = 0, "BorderTopSilver", "BorderTop") & " '>")
                    Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtFile.Rows(intLoop2).Item("ProjectDescr")), "'", "&#39") & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td align='left' valign='middle' class='BorderRight " & IIf(intLoop2 = 0, "BorderTopSilver", "BorderTop") & " '>")
                    Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtFile.Rows(intLoop2).Item("BuyerContact")), "'", "&#39") & "</a>")
                    Response.Write("&nbsp;</td>")

                    Response.Write("<td align='left' valign='middle' class='" & IIf(intLoop2 = 0, "BorderTopSilver", "BorderTop") & " '>")
                    Response.Write("<a class='XXSmallQuestions ' href='" & strAnchorPMEntry & "'>" & Replace(Trim(dtFile.Rows(intLoop2).Item("StatusRemarks")), "'", "&#39") & "</a>")
                    Response.Write("&nbsp;</td>")
                    Response.Write("</tr>")
                Next
                Response.Write("</table>")
            Else
                Response.Write("&nbsp;")
            End If

            Response.Write("</td>")

            Response.Write("</tr>")


            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='3' >&nbsp;</td></tr>")
            Response.Write("</table>")



            ' -----------------------------------------------------------------------

        End Sub

#End Region
#Region "Color Comparison"
        Public Function ColorComparison(ByVal ActivityID As String, ByVal CompletionDt As Date, ByVal StartDt As Date, ByVal EndDt As Date, ByVal NewDate As Date, ByVal NewDate2 As Date, ByVal dtDate1 As Date, Optional ByVal ActivityType As Integer = 0)
            Dim strStyle As String
            strStyle = ""

            If Trim(ActivityID) <> "" Then

                'CASE 1
                If ActivityType <> 0 Then
                    strStyle = "white"

                ElseIf CompletionDt = CDate("1-jan-1900") Then
                    If StartDt = CDate("1-jan-1900") And EndDt = CDate("1-jan-1900") Then
                        strStyle = "white"
                    ElseIf StartDt = CDate("1-jan-1900") And EndDt <> CDate("1-jan-1900") Then
                        If StartDt = CDate("1-jan-1900") And DateDiff(DateInterval.Day, NewDate2, EndDt) > 0 Then
                            strStyle = "white"
                        ElseIf StartDt = CDate("1-jan-1900") And DateDiff(DateInterval.Day, EndDt, dtDate1) > 0 Then
                            If DateDiff(DateInterval.Day, NewDate, Now()) > 0 Then
                                strStyle = "BGred"
                            Else
                                strStyle = "white"
                            End If
                        ElseIf StartDt = CDate("1-jan-1900") And DateDiff(DateInterval.Day, dtDate1, EndDt) >= 0 And DateDiff(DateInterval.Day, EndDt, NewDate2) >= 0 Then
                            If DateDiff(DateInterval.Day, NewDate, CDate(EndDt).AddDays(-1)) >= 0 Then
                                strStyle = "white"
                            ElseIf DateDiff(DateInterval.Day, NewDate, EndDt) >= 0 Then
                                strStyle = "BGgreen"
                            ElseIf DateDiff(DateInterval.Day, EndDt, Now()) > 0 Then
                                strStyle = "BGred"
                            Else
                                strStyle = "white"
                            End If
                        Else
                            strStyle = "white"
                        End If
                    ElseIf StartDt <> CDate("1-jan-1900") And EndDt = CDate("1-jan-1900") Then
                        If DateDiff(DateInterval.Day, StartDt, dtDate1) > 0 And EndDt = CDate("1-jan-1900") Then
                            'Changes Done by Ashish in if DateDiff(DateInterval.Day, NewDate, Now()) > 0 
                            'Replace > with >=
                            If DateDiff(DateInterval.Day, NewDate, Now()) >= 0 Then
                                strStyle = "BGgreen"
                            Else
                                strStyle = "white"
                            End If
                        ElseIf DateDiff(DateInterval.Day, dtDate1, StartDt) >= 0 And DateDiff(DateInterval.Day, StartDt, NewDate2) >= 0 Then
                            'Changes done by Ashish add statement after And ie DateDiff(DateInterval.Day, StartDt, CDate(NewDate).AddDays(7)) > 0
                            If DateDiff(DateInterval.Day, NewDate, StartDt) > 0 And DateDiff(DateInterval.Day, NewDate.AddDays(7), StartDt) > 0 Then
                                strStyle = "white"
                            ElseIf DateDiff(DateInterval.Day, NewDate, Now()) >= 0 Then
                                strStyle = "BGgreen"
                            Else
                                strStyle = "white"
                            End If

                        Else
                            strStyle = "white"
                        End If
                    ElseIf StartDt <> CDate("1-jan-1900") And EndDt <> CDate("1-jan-1900") Then
                        If DateDiff(DateInterval.Day, StartDt, dtDate1) > 0 And DateDiff(DateInterval.Day, EndDt, dtDate1) > 0 Then
                            If DateDiff(DateInterval.Day, NewDate, Now()) > 0 Then
                                strStyle = "BGred"
                            Else
                                strStyle = "white"
                            End If
                        ElseIf DateDiff(DateInterval.Day, StartDt, dtDate1) > 0 And DateDiff(DateInterval.Day, NewDate2, EndDt) > 0 Then
                            strStyle = "BGgreen"
                        ElseIf DateDiff(DateInterval.Day, dtDate1, StartDt) >= 0 And DateDiff(DateInterval.Day, StartDt, NewDate2) >= 0 And DateDiff(DateInterval.Day, NewDate2, EndDt) > 0 Then
                            If DateDiff(DateInterval.Day, NewDate, StartDt) > 0 Then
                                strStyle = "white"
                            ElseIf DateDiff(DateInterval.Day, StartDt, NewDate2) > 0 Then
                                strStyle = "BGgreen"
                            End If

                        ElseIf DateDiff(DateInterval.Day, StartDt, dtDate1) > 0 And DateDiff(DateInterval.Day, dtDate1, EndDt) >= 0 And DateDiff(DateInterval.Day, EndDt, NewDate2) >= 0 Then

                            If DateDiff(DateInterval.Day, NewDate, EndDt) > 0 Then
                                'Changes to be  Done by Ashish on 2-Jan-2007(NOt yet Done)
                                strStyle = "BGgreen"

                            ElseIf DateDiff(DateInterval.Day, EndDt, Now()) > 0 Then
                                strStyle = "BGred"
                            Else
                                strStyle = "white"
                            End If


                        ElseIf DateDiff(DateInterval.Day, dtDate1, StartDt) >= 0 And DateDiff(DateInterval.Day, StartDt, NewDate2) >= 0 And DateDiff(DateInterval.Day, dtDate1, EndDt) >= 0 And DateDiff(DateInterval.Day, EndDt, NewDate2) >= 0 Then
                            'Change White to BgGreen on first line by ashish 
                            'Change done by ashish on first line ie And DateDiff(DateInterval.Day, NewDate.AddDays(7), StartDt) > 0 
                            If DateDiff(DateInterval.Day, NewDate, StartDt) > 0 And DateDiff(DateInterval.Day, NewDate.AddDays(7), StartDt) < 0 Then
                                strStyle = "BGgreen"
                            ElseIf DateDiff(DateInterval.Day, NewDate, EndDt) > 0 Then
                                strStyle = "BGgreen"
                            ElseIf DateDiff(DateInterval.Day, EndDt, Now()) > 0 Then
                                strStyle = "BGred"
                            Else
                                strStyle = "white"
                            End If
                        Else
                            strStyle = "white"
                        End If

                    Else
                        strStyle = "white"
                    End If

                Else
                    'CASE 2  [Ashish][28-dec-2007][creation]
                    If DateDiff(DateInterval.Day, dtDate1, CompletionDt) >= 0 And DateDiff(DateInterval.Day, CompletionDt, NewDate2) >= 0 Then

                        If StartDt = CDate("1-jan-1900") And EndDt = CDate("1-jan-1900") Then
                            If DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then

                                If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If
                                '    strStyle = "white"
                            ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                strStyle = "BGblack"
                            Else
                                strStyle = "white"
                            End If

                        ElseIf StartDt <> CDate("1-jan-1900") And EndDt = CDate("1-jan-1900") Then
                            If DateDiff(DateInterval.Day, StartDt, dtDate1) > 0 And EndDt = CDate("1-jan-1900") Then
                                If DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then

                                    If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGblack"
                                    Else
                                        strStyle = "BGgreen"
                                    End If
                                    '    strStyle = "white"
                                ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If

                            ElseIf DateDiff(DateInterval.Day, dtDate1, StartDt) >= 0 And DateDiff(DateInterval.Day, StartDt, NewDate2) >= 0 And EndDt = CDate("1-jan-1900") Then
                                If DateDiff(DateInterval.Day, NewDate, StartDt) > 0 Then
                                    strStyle = "white"
                                ElseIf DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then

                                    If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGblack"
                                    Else
                                        strStyle = "BGgreen"
                                    End If
                                    '    strStyle = "white"
                                ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If

                            ElseIf DateDiff(DateInterval.Day, NewDate2, StartDt) > 0 And EndDt = CDate("1-jan-1900") Then
                                If DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then

                                    If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGblack"
                                    Else
                                        strStyle = "white"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If
                            End If


                        ElseIf StartDt = CDate("1-jan-1900") And EndDt <> CDate("1-jan-1900") Then
                            If StartDt = CDate("1-jan-1900") And DateDiff(DateInterval.Day, EndDt, dtDate1) > 0 Then
                                If DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then

                                    If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGblack"
                                    Else
                                        strStyle = "BGred"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If

                            ElseIf StartDt = CDate("1-jan-1900") And DateDiff(DateInterval.Day, dtDate1, EndDt) >= 0 And DateDiff(DateInterval.Day, EndDt, NewDate2) >= 0 Then
                                If DateDiff(DateInterval.Day, NewDate, EndDt) > 0 Then

                                    If DateDiff(DateInterval.Day, EndDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGred"
                                    Else
                                        strStyle = "white"
                                    End If

                                ElseIf DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then

                                    If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGblack"
                                    Else
                                        strStyle = "BGred"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If

                            ElseIf StartDt = CDate("1-jan-1900") And DateDiff(DateInterval.Day, NewDate2, EndDt) > 0 Then
                                If DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then

                                    If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGblack"
                                    Else
                                        strStyle = "white"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If
                            End If

                        ElseIf StartDt <> CDate("1-jan-1900") And EndDt <> CDate("1-jan-1900") Then

                            If DateDiff(DateInterval.Day, StartDt, dtDate1) And DateDiff(DateInterval.Day, EndDt, dtDate1) > 0 Then
                                If DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then

                                    If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGblack"
                                    Else
                                        strStyle = "BGred"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If
                                'ashish
                            ElseIf (DateDiff(DateInterval.Day, StartDt, dtDate1) >= 0 And DateDiff(DateInterval.Day, dtDate1, EndDt) >= 0 And DateDiff(DateInterval.Day, EndDt, NewDate2) >= 0) Then

                                If DateDiff(DateInterval.Day, NewDate, CDate(EndDt).AddDays(-1)) >= 0 Then
                                    'If DateDiff(DateInterval.Day, NewDate, CDate(EndDt).AddDays(-1)) >= 0 And Not (DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0) Then
                                    If DateDiff(DateInterval.Day, EndDt, NewDate.AddDays(7)) > 0 Then
                                        If (DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0) Then
                                            strStyle = "BGblack"
                                        Else
                                            strStyle = "BGred"
                                        End If
                                    Else
                                        strStyle = "BGgreen"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then
                                    If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGblack"
                                    Else
                                        strStyle = "BGred"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If
                            ElseIf DateDiff(DateInterval.Day, dtDate1, StartDt) >= 0 And DateDiff(DateInterval.Day, StartDt, NewDate2) >= 0 And DateDiff(DateInterval.Day, dtDate1, EndDt) >= 0 And DateDiff(DateInterval.Day, EndDt, NewDate2) >= 0 Then

                                If DateDiff(DateInterval.Day, NewDate, CDate(StartDt).AddDays(-1)) >= 0 Then
                                    If DateDiff(DateInterval.Day, StartDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGgreen"
                                    Else
                                        strStyle = "white"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CDate(EndDt).AddDays(-1)) >= 0 Then
                                    If DateDiff(DateInterval.Day, EndDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGred"
                                    Else
                                        strStyle = "BGgreen"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then
                                    If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGblack"
                                    Else
                                        strStyle = "BGred"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If

                            ElseIf DateDiff(DateInterval.Day, dtDate1, StartDt) >= 0 And DateDiff(DateInterval.Day, StartDt, NewDate2) >= 0 And DateDiff(DateInterval.Day, NewDate2, EndDt) > 0 Then

                                If DateDiff(DateInterval.Day, NewDate, StartDt) > 0 Then
                                    strStyle = "white"
                                ElseIf DateDiff(DateInterval.Day, NewDate, CDate(StartDt).AddDays(-1)) >= 0 Then
                                    If DateDiff(DateInterval.Day, StartDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGgreen"
                                    Else
                                        strStyle = "white"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then
                                    If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGblack"
                                    Else
                                        strStyle = "BGgreen"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If

                            ElseIf DateDiff(DateInterval.Day, StartDt, dtDate1) And DateDiff(DateInterval.Day, NewDate2, EndDt) > 0 Then

                                If DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then

                                    If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                        strStyle = "BGblack"
                                    Else
                                        strStyle = "BGgreen"
                                    End If
                                ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If


                            End If

                        ElseIf DateDiff(DateInterval.Day, NewDate2, StartDt) > 0 And DateDiff(DateInterval.Day, NewDate2, EndDt) > 0 Then

                            If DateDiff(DateInterval.Day, NewDate, CDate(CompletionDt).AddDays(-1)) >= 0 Then

                                If DateDiff(DateInterval.Day, CompletionDt, NewDate.AddDays(7)) > 0 Then
                                    strStyle = "BGblack"
                                Else
                                    strStyle = "white"
                                End If
                            ElseIf DateDiff(DateInterval.Day, NewDate, CompletionDt) >= 0 Then
                                strStyle = "BGblack"
                            Else
                                strStyle = "white"
                            End If

                        Else
                            strStyle = "white"
                        End If

                        ''CASE 3
                    ElseIf DateDiff(DateInterval.Day, NewDate2, CompletionDt) > 0 Then
                        If StartDt = CDate("1-jan-1900") And EndDt = CDate("1-jan-1900") Then
                            strStyle = "white"

                        ElseIf StartDt <> CDate("1-jan-1900") And EndDt = CDate("1-jan-1900") Then
                            If DateDiff(DateInterval.Day, StartDt, dtDate1) > 0 And EndDt = CDate("1-jan-1900") Then
                                strStyle = "BGgreen"

                            ElseIf DateDiff(DateInterval.Day, dtDate1, StartDt) >= 0 And DateDiff(DateInterval.Day, StartDt, NewDate2) >= 0 And EndDt = CDate("1-jan-1900") Then
                                If DateDiff(DateInterval.Day, NewDate, StartDt) > 0 Then
                                    strStyle = "white"
                                ElseIf DateDiff(DateInterval.Day, NewDate, NewDate2) > 0 Then
                                    strStyle = "BGgreen"
                                End If
                            End If
                        ElseIf StartDt = CDate("1-jan-1900") And EndDt <> CDate("1-jan-1900") Then
                            If StartDt = CDate("1-jan-1900") And DateDiff(DateInterval.Day, EndDt, dtDate1) > 0 Then
                                strStyle = "BGred"
                            ElseIf StartDt = CDate("1-jan-1900") And DateDiff(DateInterval.Day, NewDate2, EndDt) > 0 Then
                                strStyle = "white"
                            ElseIf StartDt = CDate("1-jan-1900") And DateDiff(DateInterval.Day, dtDate1, EndDt) >= 0 And DateDiff(DateInterval.Day, EndDt, NewDate2) >= 0 Then
                                If DateDiff(DateInterval.Day, NewDate, EndDt) > 0 Then
                                    strStyle = "white"
                                ElseIf DateDiff(DateInterval.Day, NewDate, NewDate2) > 0 Then
                                    strStyle = "BGred"
                                End If
                            End If
                        ElseIf StartDt <> CDate("1-jan-1900") And EndDt <> CDate("1-jan-1900") Then
                            If DateDiff(DateInterval.Day, StartDt, dtDate1) > 0 And DateDiff(DateInterval.Day, EndDt, dtDate1) > 0 Then
                                strStyle = "BGred"
                            ElseIf DateDiff(DateInterval.Day, StartDt, dtDate1) > 0 And DateDiff(DateInterval.Day, NewDate2, EndDt) > 0 Then
                                strStyle = "BGgreen"
                            ElseIf DateDiff(DateInterval.Day, StartDt, dtDate1) > 0 And DateDiff(DateInterval.Day, dtDate1, EndDt) >= 0 And DateDiff(DateInterval.Day, EndDt, NewDate2) >= 0 Then
                                If DateDiff(DateInterval.Day, NewDate, CDate(EndDt).AddDays(-1)) > 0 Then
                                    strStyle = "BGgreen"
                                ElseIf DateDiff(DateInterval.Day, NewDate, NewDate2) > 0 Then
                                    strStyle = "BGred"
                                End If
                            ElseIf DateDiff(DateInterval.Day, dtDate1, StartDt) >= 0 And DateDiff(DateInterval.Day, StartDt, NewDate2) >= 0 And DateDiff(DateInterval.Day, dtDate1, EndDt) >= 0 And DateDiff(DateInterval.Day, EndDt, NewDate2) >= 0 Then

                                If DateDiff(DateInterval.Day, NewDate, StartDt) > 0 Then
                                    strStyle = "white"
                                ElseIf DateDiff(DateInterval.Day, NewDate, CDate(EndDt).AddDays(-1)) > 0 Then
                                    strStyle = "BGgreen"
                                ElseIf DateDiff(DateInterval.Day, NewDate, NewDate2) > 0 Then
                                    strStyle = "BGred"
                                End If
                            ElseIf DateDiff(DateInterval.Day, dtDate1, StartDt) >= 0 And DateDiff(DateInterval.Day, StartDt, NewDate2) >= 0 And DateDiff(DateInterval.Day, NewDate2, EndDt) > 0 Then
                                If DateDiff(DateInterval.Day, NewDate, StartDt) > 0 Then
                                    strStyle = "white"
                                ElseIf DateDiff(DateInterval.Day, NewDate, NewDate2) > 0 Then
                                    strStyle = "BGgreen"
                                End If
                            Else
                                strStyle = "white"

                            End If
                        Else
                            strStyle = "white"
                        End If
                    End If
                End If

            Else
                strStyle = "white"
            End If
            ColorComparison = strStyle

        End Function

#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('PMTRACKERLIST', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
