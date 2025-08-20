Namespace BuyerEaseBH

    Partial Class QualityIssueNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtDtl, dtItem As DataTable

        Public strOptionID, strStyleID, strSelectDNDtlID, strRemoveStatus, sbAddScript, strParamString, strParamText, arrParamString(), strValue, strVal As String
        Public intOpenMode, intPageSize, intSelectedPage, intTotalPages, intDtFormat, intActivityColumns, intMode, intShowNoOfComments As Integer
        Public blnAdd, blnDelete, blnApprove, bCommentPrinted As Boolean

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))
            strParamString = Trim(Request("ParamInfo"))
            strSelectDNDtlID = Trim(Request("SelectDNDtlID"))

            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            '' -- Advance Search String -------------------------------------
            strStyleID = Trim(Request("hdStyleID"))
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            ' --------------------------------------------------------------
            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            '---------------------------------------------------------------

            ' ----- Work on Paging -----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            FillData()

            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))
            Me.Title = "Quality Issue List"

        End Sub
#Region " Fill Data "
        Private Sub FillData(Optional ByVal strList As String = "")
            Dim strSql, strValue, sFilter As String

            ' ---------------------------------------------------------------------------
            strSql = " Select Hdr.pRowID, ISNULL(Hdr.QualityIssueNo,'') as QualityIssueNo, Hdr.QualityIssueDt, Hdr.QualityReceiptDt, " & _
                " Hdr.IssueDescr, Hdr.Remarks, Hdr.SendIntimation, " & _
                " " & _
                " ISNULL(Hdr.CustomerID,'') as CustomerID, ISNULL(Asso.DisplayName, '') as Customer, " & _
                " ISNULL(Hdr.BuyerID, '') as BuyerID, ISNULL(AssoBuy.DisplayName,'') as BuyerDescr, " & _
                " ISNULL(Hdr.DepartmentID, '') as DepartmentID, ISNULL(gdDept.MainDescr,'') As Department, " & _
                " ISNULL(Hdr.VendorID, '') as VendorID, ISNULL(Ven.DisplayName, '') as Vendor, Convert(int, ISNULL(Ven.AssociateTypeID,'')) as VendorTypeID, " & _
                " ISNULL(Hdr.QualityIssueNatureID, '') as QualityIssueNatureID, ISNULL(gdQualityIssueNature.MainDescr,'') As QualityIssueNatureDescr, " & _
                " " & _
                " Hdr.Status, Hdr.StatusDate As ResolutionDate, " & _
                " ResolutionDescr = (Case When ISNULL(Hdr.StatusCancelID,'') <> '' Then ISNULL(GenResolution.MainDescr,'') Else ISNULL(Hdr.StatusCancelDescr,'') End), " & _
                " " & _
                "   CONVERT(VARCHAR(MAX),'') As ItemRef, CONVERT(VARCHAR(MAX),'') As PORef, " & _
                "   CONVERT(VARCHAR(MAX),'') As POTeam, CONVERT(VARCHAR(MAX),'') As Responsibility, " & _
                "   CONVERT(bigint,0) As QualityIssue_ViewCount, CONVERT(bigint,0) As Resolution_ViewCount, CONVERT(bigint,0) As EnclCount, " & _
                " " & _
                "   Hdr.recAddDt, ISNULL(UMAdd.UserName,'') As recAddUserName, ISNULL(UM.UserName,'') As recUserName " & _
                " FROM QualityIssueHdr Hdr " & _
                " Left Join AssoHeader Asso On Asso.pRowID = Hdr.CustomerID " & _
                " Left Join AssoHeader Ven On Ven.pRowID = Hdr.VendorID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = Hdr.BuyerID " & _
                " Left Join AssoDepartment Dept on Dept.AssoID = Hdr.CustomerID And Dept.pRowID = Hdr.DepartmentID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = Dept.DeptID " & _
                " Left Join GenMst gdQualityIssueNature On gdQualityIssueNature.pGenRowID = Hdr.QualityIssueNatureID " & _
                " Left Join GenMst GenResolution on Hdr.StatusCancelID = GenResolution.pGenRowID " & _
                " Left join UserMaster UMAdd on UMAdd.pUserID = Hdr.recAddUser " & _
                " Left join UserMaster UM on UM.pUserID = Hdr.recUser " & _
                " Where 1=1 "
            If strList <> "" Then strSql &= " And " & strList
            If CommonFxn.User.ContactType = 1 Then          ' Customer
                strSql &= " And Hdr.CustomerID = '" & CommonFxn.User.ContactID & "' "
                ' If Trim(CommonFxn.User.AssoContactID) <> "" Then strSql &= " And Hdr.BuyerID = '" & Trim(CommonFxn.User.AssoContactID) & "' "
            ElseIf CommonFxn.User.ContactType = 2 Then      ' Vendor
                strSql &= " And Hdr.VendorID = '" & CommonFxn.User.ContactID & "' "
            Else
                strSql &= " AND CONVERT(int, [dbo].[GetQualityIssueTeamMode] (Hdr.pRowID, '" & CommonFxn.User.ID & "')) >= 0 "
            End If

            '' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 96, 97        ' 1 - Issue Notification Date; 2 - Issue Receipt Date; 96 - Issue Entry Date; 97 - Issue Modification Date
                    strValue = IIf(Val(arrParamString(24)) = 96, "Hdr.recAddDt", IIf(Val(arrParamString(24)) = 97, "Hdr.recDt", IIf(Val(arrParamString(24)) = 2, "Hdr.QualityReceiptDt", "Hdr.QualityIssueDt")))
                    strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ""
                Case 14          ' Date of Comments On
                    strSql &= " And Hdr.pRowID in (Select QualityIssueHdrID From QualityIssueCommentDtl Comment Where recAddDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                            " And DateAdd(d, -1, recAddDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & ")"
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            '' -- End - Period ----------------------------------------

            '' -- Issue Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then
                strSql &= " And Hdr.pRowID in (Select qid0.QualityIssueHdrID From QualityIssueItemDtl qid0 " & _
                    "   Where qid0.QualityIssueHdrID = Hdr.pRowID " & _
                    "       AND qid0.IsRepeat = " & (Val(arrParamString(25)) - 1) & " " & _
                    "   ) "
            End If
            '' -- End - Issue Type ------------------------------------

            '' -- Comments --------------------------------------------
            Select Case Val(arrParamString(29))
                Case 1              '' Have Unread Comments
                    strSql &= " And [dbo].[GetQualityIssueHavingCommentsUnread] ( Hdr.pRowID, '" & CommonFxn.User.ID & "') > 0 "
                Case 11, 12, 13     '' 11 - Have Critical Comment; 12 - Have Moderate Comment; 13 - Any Comment
                    strValue = ""
                    If Val(arrParamString(29)) = 11 Then
                        strValue = " AND c1.Visibility < 1 "
                    ElseIf Val(arrParamString(29)) = 12 Then
                        strValue = " AND c1.Visibility < 2 "
                    Else : strValue = ""
                    End If
                    strSql &= " And (Select Count(*) from QualityIssueCommentDtl c1 " & _
                        "               Where c1.QualityIssueHdrID = Hdr.pRowID " & strValue & " " & _
                        "           ) > 0 "
            End Select
            '' -- End - Comments --------------------------------------

            '' -- Quick Search ----------------------------------------
            strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
            If Trim(strValue) <> "" Then
                sFilter = " HDR.pRowID = '" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "' " & _
                    " Or HDR.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or HDR.QualityIssueNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(HDR.IssueDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Asso.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(Ven.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(gdDept.MainDescr,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(AssoBuy.DisplayName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' "

                If Val(arrParamString(30)) = 0 Or Val(arrParamString(30)) = 11 Then
                    sFilter &= " Or Hdr.pRowID in (Select d0.QualityIssueHdrID From QualityIssuePODtl d0 " & _
                        "               Inner Join POHdr on POHdr.pRowID = d0.POID " & _
                        "               Where d0.QualityIssueHdrID = Hdr.pRowID " & _
                        "                   And ( POHdr.pRowID = '" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "' " & _
                        "                           Or POHdr.pRowID Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                           Or POHdr.BuyerPONo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                           Or POHdr.IIPONo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                       ) " & _
                        "           ) "
                End If

                If Val(arrParamString(30)) = 0 Or Val(arrParamString(30)) = 14 Then
                    sFilter &= " Or Hdr.pRowID in (Select d0.QualityIssueHdrID From QualityIssueTeamDtl d0 " & _
                        "               Inner Join SubTeamHeader sHdr on sHdr.pRowID = d0.SubTeamHdrID " & _
                        "               Where d0.QualityIssueHdrID = Hdr.pRowID " & _
                        "                   And sHdr.UserName Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           ) "
                End If

                If Val(arrParamString(30)) = 0 Or Val(arrParamString(30)) = 21 Then
                    sFilter &= " Or Hdr.pRowID in (Select d0.QualityIssueHdrID From QualityIssueItemDtl d0 " & _
                        "               Inner Join POItemHdr on POItemHdr.pRowID = d0.POItemHdrID " & _
                        "               Inner Join ItemMst on ItemMst.pRowID = POItemHdr.ItemID " & _
                        "               Where d0.QualityIssueHdrID = Hdr.pRowID " & _
                        "                   And ( ItemMst.pRowID = '" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "' " & _
                        "                           Or ItemMst.pRowID Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                           Or ItemMst.ItemNo = '" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "' " & _
                        "                           Or ItemMst.ItemNo Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                           Or ItemMst.ItemDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                           Or ItemMst.IntroCode Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                           Or ItemMst.IntroCode2 Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                           Or ItemMst.ItemBriefDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                           Or POItemHdr.CustomerItemRef Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                           Or POItemHdr.CustomerItemRef2 Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                           Or POItemHdr.CustomerItemDescr Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                           Or POItemHdr.VendorItemRef Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "                       ) " & _
                        "           ) "
                End If

                If Val(arrParamString(30)) = 0 Or Val(arrParamString(30)) = 29 Then
                    sFilter &= " Or Hdr.pRowID in (Select d0.QualityIssueHdrID From QualityIssueCommentDtl d0 " & _
                        "               Where d0.QualityIssueHdrID = Hdr.pRowID " & _
                        "                   And d0.Description Like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                        "           ) "
                End If

                strSql &= " And ( " & sFilter & " ) "
            End If
            '' -- End - Quick Search ----------------------------------

            '' -- Status ----------------------------------------------
            If Val(arrParamString(31)) < 99 Then strSql &= " And Hdr.Status = '" & Val(arrParamString(31)) & "' "
            '' -- End - Status ----------------------------------------

            '' -- Comment Count ---------------------------------------
            '' -- Initialize Default Values ---------------------------
            If Trim(arrParamString(2)) <> "" Then
                intShowNoOfComments = Val(arrParamString(47))
            Else : intShowNoOfComments = 4
            End If
            '' -- End - Comment Count ---------------------------------

            '' -- Advance Search --------------------------------------
            strSql &= FrontObject.GetMultiSelectionHelp("Hdr.CustomerID", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp("Hdr.VendorID", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp("Hdr.BuyerID", Trim(arrParamString(83)))
            strSql &= FrontObject.GetMultiSelectionHelp("Hdr.DepartmentID", Trim(arrParamString(84)))
            strSql &= FrontObject.GetMultiSelectionHelp("Hdr.QualityIssueNatureID", Trim(arrParamString(85)))
            strSql &= FrontObject.GetMultiSelectionHelp("Hdr.StatusCancelID", Trim(arrParamString(86)))
            ' --------------------------------------------------------
            strSql &= "Order By Hdr.pRowID Desc"

            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)

            ' --- To Compute Total Number of Pages -----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(dtDtl.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------

        End Sub
        Public Sub FillGrid()

            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim j, intStartRow, iCheckbox, iOpenCount, iCloseCount As Integer
            Dim strQry, strValue, strValue1, strAnchorIssueEntry As String
            Dim blnVendor, blnCompany As Boolean
            ''--------------------------------

            blnVendor = dtDtl.Select("VendorTypeID < 10").Length > 0
            blnCompany = dtDtl.Select("VendorTypeID > 90").Length > 0

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td align='center' colspan='2' valign='middle' class='silver BorderTopSilver BorderBottomSilver BorderLeftSilver BorderRightWhite Bold XXSmall'>Ref. No.</td>")
            ' Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Notification<br/> Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Receipt<br/> Date</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Customer</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>" & IIf(blnCompany And blnVendor, "Exporter", IIf(blnCompany, "Company", "Vendor")) & "</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Responsibility</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Item<br />Reference</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>PO<br />Reference</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Nature</td>")

            Response.Write("<td nowrap align='center' colspan='3' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Particulars</td>")

            If (blnDelete Or blnApprove) Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderTopSilver BorderBottomSilver BorderRightWhite'>Select")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' id='chkSelectAll' name='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            '================== Print Details ===============================================================================
            intStartRow = (intSelectedPage * intPageSize)
            iCheckbox = 0 : iOpenCount = 0 : iCloseCount = 0
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorIssueEntry = "javascript:jsCallMasterForm(" & Chr(34) & "QualityIssue" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ")"

                ' ----- Load Details -----------------------------------------------
                strQry = " SELECT ItemRef = dbo.GetQualityIssueItemRefString(Hdr.pRowID), " & _
                    "   PORef = dbo.GetQualityIssuePORefString(Hdr.pRowID), " & _
                    "   /* POTeam = dbo.GetQualityIssuePOTeamString(Hdr.pRowID), */ " & _
                    "   Responsibility = dbo.GetQualityIssueResponsibilityString(Hdr.pRowID), " & _
                    "   QualityIssue_ViewCount = (CASE WHEN Hdr.SendIntimation > 0 Then 1 " & _
                    "                               ELSE (Select Count(pRowID) From QualityIssueCommentLogDtl cl " & _
                    "                                       Where cl.QualityIssueHdrID = Hdr.pRowID AND cl.QualityCommentHdrID is null " & _
                    "                                           AND cl.recType = 0 AND cl.recUser = '" & CommonFxn.User.ID & "')" & _
                    "                           END), " & _
                    "   Resolution_ViewCount = (CASE WHEN Hdr.SendIntimation > 0 Then 1 " & _
                    "                               ELSE (Select Count(pRowID) From QualityIssueCommentLogDtl cl " & _
                    "                                       Where cl.QualityIssueHdrID = Hdr.pRowID AND cl.QualityCommentHdrID is null " & _
                    "                                           AND cl.recType = 1 AND cl.recUser = '" & CommonFxn.User.ID & "')" & _
                    "                           END), " & _
                    "   EnclCount = (Select Count(*) from Enclosures e1 Where e1.ContextType = '69' And e1.ContextID = Hdr.pRowID), " & _
                    "   Hdr.pRowID " & _
                    " From QualityIssueHdr Hdr " & _
                    " Where Hdr.pRowID = '" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' "
                Dataset = CommonFxn.GetData(strQry)

                If Not IsNothing(Dataset) AndAlso Dataset.Tables.Count > 0 AndAlso Dataset.Tables(0).Rows.Count > 0 Then
                    dtDtl.Rows(j).Item("ItemRef") = Trim(Dataset.Tables(0).Rows(0).Item("ItemRef"))
                    dtDtl.Rows(j).Item("PORef") = Trim(Dataset.Tables(0).Rows(0).Item("PORef"))
                    '' dtDtl.Rows(j).Item("POTeam") = Trim(Dataset.Tables(0).Rows(0).Item("POTeam"))
                    dtDtl.Rows(j).Item("Responsibility") = Trim(Dataset.Tables(0).Rows(0).Item("Responsibility"))
                    dtDtl.Rows(j).Item("QualityIssue_ViewCount") = Val(Dataset.Tables(0).Rows(0).Item("QualityIssue_ViewCount"))
                    dtDtl.Rows(j).Item("Resolution_ViewCount") = Val(Dataset.Tables(0).Rows(0).Item("Resolution_ViewCount"))
                    dtDtl.Rows(j).Item("EnclCount") = Val(Dataset.Tables(0).Rows(0).Item("EnclCount"))
                End If
                ' ------------------------------------------------------------------

                ' ----- Print Row --------------------------------------------------
                Response.Write("<tr>")

                '' Icon
                'Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>")
                If Val(dtDtl.Rows(j).Item("Status")) > 0 Then
                    '    Response.Write("<img style='cursor: pointer' src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />")
                    iCloseCount += 1
                Else
                    '    Response.Write("&nbsp;")
                    iOpenCount += 1
                End If
                'Response.Write("<input type='hidden' id='hdRowStatus_" & j & "' name='hdRowStatus_" & j & "' value='" & Val(dtDtl.Rows(j).Item("Status")) & "' />")
                'Response.Write("</td>")

                ' Enclosures
                strValue = "javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & "," & Chr(34) & "69" & Chr(34) & "," & Chr(34) & "QualityIssue " & Trim(dtDtl.Rows(j).Item("QualityIssueNo")) & Chr(34) & ")"
                If dtDtl.Rows(j).Item("EnclCount") > 0 Then
                    strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Enclosures)
                Else : strValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.EnclosuresNone)
                End If
                Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>")
                Response.Write("<img style='cursor: pointer' alt='" & Format(dtDtl.Rows(j).Item("EnclCount"), "0") & " Enclosure(s)' src='" & strValue1 & "' onclick='" & strValue & "'>")
                Response.Write("</td>")

                ' Quality Issue No.
                strValue = Trim(dtDtl.Rows(j).Item("QualityIssueNo"))
                If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3)
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorIssueEntry & "'>" & Trim(strValue) & "</a>")
                Response.Write("&nbsp;</td>")

                '' Quality Notification Date
                'strValue = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("QualityIssueDt"), intDtFormat, True, False)
                'Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                'Response.Write("<a class='questions' href='" & strAnchorIssueEntry & "'>" & strValue & "</a>")
                'Response.Write("&nbsp;</td>")

                ' Quality Receipt Date
                strValue = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("QualityReceiptDt"), intDtFormat, True, False)
                Response.Write("<td nowrap align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorIssueEntry & "'>" & strValue & "</a>")
                Response.Write("&nbsp;</td>")

                ' Customer
                strValue = Trim(dtDtl.Rows(j).Item("Customer"))
                strValue1 = Trim(dtDtl.Rows(j).Item("Department"))
                If Trim(strValue1) <> "" Then strValue &= IIf(Trim(strValue) = "", "", " - ") & strValue1
                strValue1 = Trim(dtDtl.Rows(j).Item("BuyerDescr"))
                If Trim(strValue1) <> "" Then strValue &= IIf(Trim(strValue) = "", "", " ") & "(" & strValue1 & ")"
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorIssueEntry & "'>" & Trim(strValue) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Vendor
                strValue = Trim(dtDtl.Rows(j).Item("Vendor"))
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorIssueEntry & "'>" & Trim(strValue) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Responsibility
                strValue = Trim(dtDtl.Rows(j).Item("Responsibility"))
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorIssueEntry & "'>" & Trim(strValue) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Item Ref
                strValue = Trim(dtDtl.Rows(j).Item("ItemRef"))
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorIssueEntry & "'>" & Trim(strValue) & "</a>")
                Response.Write("&nbsp;</td>")

                ' PO Ref
                strValue = Trim(dtDtl.Rows(j).Item("PORef"))
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorIssueEntry & "'>" & Trim(strValue) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Quality Issue Nature
                strValue = Trim(dtDtl.Rows(j).Item("QualityIssueNatureDescr"))
                Response.Write("<td align='left' valign='top' class='BorderRight BorderBottom questext2'>")
                Response.Write("<a class='questions' href='" & strAnchorIssueEntry & "'>" & Trim(strValue) & "</a>")
                Response.Write("&nbsp;</td>")

                '' Comments
                Response.Write("<td nowrap colspan='3' align='center' valign='top'class='BorderRight BorderBottom'>")
                bCommentPrinted = False
                DisplayCommentGrid(dtDtl.Rows(j), j)
                If Not bCommentPrinted Then Response.Write("&nbsp;")
                Response.Write("</td>")

                ' Remove   
                If blnDelete Or blnApprove Then
                    strValue = Trim(dtDtl.Rows(j).Item("QualityIssueNo"))
                    If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(dtDtl.Rows(j).Item("pRowID"), 3)
                    Response.Write("<td align='center' valign='top' class='BorderRight BorderBottom XXSmall'>")
                    Response.Write("<br/><input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & dtDtl.Rows(j).Item("pRowID") & "|" & strValue & "' />")
                    Response.Write("</td>")
                    iCheckbox += 1
                End If

                Response.Write("</tr>")
                ' ------------------------------------------------------------------

            Next
            '================================================================================================================

            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td valign='middle' class='BorderTopSilver' colspan='9'>")
            Response.Write("&nbsp;<img src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon) & "' />&nbsp;Closed;&nbsp;")
            Response.Write("&nbsp;&nbsp;&nbsp;<img src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.MailUnread) & "' />Unread Comments;&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.StarIcon) & "' />Important Comments;&nbsp;")
            Response.Write("&nbsp;<img src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.FlagRed) & "' />Critical Comments;&nbsp;")
            Response.Write("&nbsp;&nbsp;&nbsp;<img src='" & FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Enclosures) & "' />Have Enclosures;&nbsp;")
            Response.Write("</td>")

            Response.Write("<td nowrap colspan='3' align='right' valign='middle' class='BorderTopSilver'>")
            If iOpenCount > 0 AndAlso blnApprove Then
                Response.Write("<input type='button' id='btnQIClose' name='btnQIClose' value='Close...' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:jsBulkAction(9,'Close')" & Chr(34) & "; />&nbsp;")
            End If
            If iCloseCount > 0 AndAlso blnApprove Then
                Response.Write("<input type='button' id='btnQIRework' name='btnQIRework' value='Rework' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:jsBulkAction(1,'Rework')" & Chr(34) & "; />&nbsp;")
            End If
            If iOpenCount > 0 AndAlso blnDelete Then
                Response.Write("<input type='button' id='btnQIRemove' name='btnQIRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:jsBulkAction(7,'Delete')" & Chr(34) & "; />&nbsp;")
            End If
            Response.Write("</td>")

            If blnDelete Or blnApprove Then Response.Write("<td align='center' valign='top' class='BorderTopSilver'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            Response.Write("</table>")

            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")

            'btnRemove.Visible = blnDelete
        End Sub
        Private Sub DisplayCommentGrid(ByVal drDtl As DataRow, ByVal iRow As Integer)
            Dim sSql, sValue As String
            Dim dsComments As DataSet
            Dim dtSome As Date
            Dim iLoop As Integer
            Dim bSendIntimation As Boolean

            bSendIntimation = Val(drDtl.Item("SendIntimation")) > 0

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' --- Issue Resoltion ----------------------------------------
            If Val(drDtl.Item("Status")) = 65 Then
                dtSome = CommonFxn.DateCheck.DateToString(drDtl.Item("ResolutionDate"), intDtFormat, True)
                If Date.Now.Subtract(dtSome).Days > 90 Then
                    sValue = dtSome.ToString("MMM yy")
                Else : sValue = dtSome.ToString("d-MMM")
                End If
                DisplayCommentRow(Val(drDtl.Item("Resolution_ViewCount")), 21, Trim(drDtl.Item("recUserName")), sValue, Trim(drDtl.Item("ResolutionDescr")))
            End If
            ' ------------------------------------------------------------

            ' --- Issue Description --------------------------------------
            If Not IsDBNull(drDtl.Item("QualityIssueDt")) Then
                dtSome = CommonFxn.DateCheck.DateToString(drDtl.Item("QualityIssueDt"), intDtFormat, True)
            Else : dtSome = CommonFxn.DateCheck.DateToString(drDtl.Item("recAddDt"), intDtFormat, True)
            End If
            If Date.Now.Subtract(dtSome).Days > 90 Then
                sValue = dtSome.ToString("MMM yy")
            Else : sValue = dtSome.ToString("d-MMM")
            End If
            DisplayCommentRow(Val(drDtl.Item("QualityIssue_ViewCount")), 11, Trim(drDtl.Item("recAddUserName")), sValue, Trim(drDtl.Item("IssueDescr")))
            ' ------------------------------------------------------------

            ' --- Load Comments ------------------------------------------
            sSql = " Select " & IIf(intShowNoOfComments > 0, "Top " & intShowNoOfComments, "") & " Comment.pRowID, Comment.Description, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Comment.recAddDt) recDt, " & _
                " DateDiff(d, DateAdd(ss," & CommonFxn.User.TimeDiff & ",Comment.recAddDt), getdate() ) recDayDiff, " & _
                " Comment.recUser, ISNULL(UM.UserName,'') As recUserName, "
            If Not bSendIntimation Then
                sSql &= " ViewCount = (Select Count(pRowID) From QualityIssueCommentLogDtl CommentLog  " & _
                    "                       Where CommentLog.QualityCommentHdrID = Comment.pRowID  " & _
                    "                           And CommentLog.recUser = '" & CommonFxn.User.ID & "'), "
            Else : sSql &= " 1 As ViewCount, "
            End If
            sSql &= " Comment.Visibility, 1 as IsSelected, 0 as recDirty " & _
                " From QualityIssueCommentDtl Comment " & _
                " Left join UserMaster UM on Comment.recUser = UM.pUserID " & _
                " Where Comment.QualityIssueHdrID = '" & Trim(drDtl.Item("pRowID")) & "' " & _
                " Order by Comment.recAddDt Desc "
            dsComments = CommonFxn.GetData(sSql)
            ' ------------------------------------------------------------

            '================== Print Details ===============================================================================
            For iLoop = 0 To dsComments.Tables(0).Rows.Count - 1

                ' Comment on
                If Val(dsComments.Tables(0).Rows(iLoop).Item("recDayDiff")) > 90 Then
                    sValue = Format(dsComments.Tables(0).Rows(iLoop).Item("recDt"), "MMM yy")
                ElseIf Val(dsComments.Tables(0).Rows(iLoop).Item("recDayDiff")) > 0 Then
                    sValue = Format(dsComments.Tables(0).Rows(iLoop).Item("recDt"), "d-MMM")
                Else : sValue = Format(dsComments.Tables(0).Rows(iLoop).Item("recDt"), "h:mm tt")
                End If

                '' Print Comment
                DisplayCommentRow(Val(dsComments.Tables(0).Rows(iLoop).Item("ViewCount")), Val(dsComments.Tables(0).Rows(iLoop).Item("Visibility")), Trim(dsComments.Tables(0).Rows(iLoop).Item("recUserName")), sValue, Trim(dsComments.Tables(0).Rows(iLoop).Item("Description")))

            Next
            '================================================================================================================

            Response.Write("</table>")

        End Sub
        Private Sub DisplayCommentRow(ByVal iViewTime As Integer, ByVal iVisibility As Integer, ByVal sCommentBy As String, ByVal sCommentOn As String, ByVal sCommentString As String)
            Dim sValue1 As String

            If Trim(sCommentString) = "" Then Return

            Response.Write("<tr>")
            '' Read / Unread
            If iViewTime > 0 Then
                sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.MailRead)
            Else : sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.MailUnread)
            End If
            Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderRight " & IIf(bCommentPrinted, "BorderTop", "") & " questext2'>")
            Response.Write("<img style='cursor: pointer' alt='Comment' src='" & sValue1 & "' />")
            Response.Write("</td>")

            '' Flag
            If iVisibility > 20 Then
                sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon)
            ElseIf iVisibility > 10 Then
                sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.StarIcon)
            ElseIf iVisibility > 1 Then
                sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.FlagGrey)
            ElseIf iVisibility = 1 Then
                sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.FlagYellow)
            Else : sValue1 = FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.FlagRed)
            End If
            Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderRight " & IIf(bCommentPrinted, "BorderTop", "") & " questext2'>")
            Response.Write("<img style='cursor: pointer' alt='Visibility' src='" & sValue1 & "' />")
            Response.Write("</td>")

            ' Comment By
            Response.Write("<td width='97%' align='left' valign='top' class='BorderRight " & IIf(bCommentPrinted, "BorderTop", "") & " questext2'>" & Trim(sCommentBy) & "&nbsp;</td>")

            ' Comment On
            Response.Write("<td nowrap width='1%' align='right' valign='top' class='" & IIf(bCommentPrinted, "BorderTop", "") & " questext2'>&nbsp;" & Trim(sCommentOn) & "</td>")

            Response.Write("</tr>")

            ' Comment
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderRight questext2'>&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderRight questext2'>&nbsp;</td>")
            Response.Write("<td align='left' valign='top' class='BorderRight questext2'>" & Trim(sCommentString) & "&nbsp;</td>")
            Response.Write("<td nowrap width='1%' align='center' valign='top' class='questext2'>&nbsp;</td>")
            Response.Write("</tr>")

            bCommentPrinted = True
        End Sub
#End Region
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub

        Protected Sub btnBulkUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim strTemp, arrCheck(), arrRow(), strAddOnParam As String
            Dim i, iStatus As Integer

            iStatus = Val(Request("hdBulkActionType"))
            If iStatus < 1 Then Exit Sub

            strTemp = Trim(Request("hdBulkActionParameter"))
            If Trim(strTemp) = "" Then Exit Sub
            arrCheck = Split(strTemp, "~")

            strAddOnParam = Trim(Request("hdBulkUpdateAddParam"))

            For i = 0 To arrCheck.Length - 1
                arrRow = Split(arrCheck(i), "|")
                If Trim(arrRow(0)) = "" Then Continue For

                If iStatus = 7 Then
                    strTemp = POFxn.RemoveQualityIssue(arrRow(0))
                ElseIf iStatus = 1 Or iStatus = 9 Then
                    strTemp = POFxn.SaveQualityIssueStatus(arrRow(0), IIf(iStatus = 9, 65, 0), strAddOnParam)
                End If
                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(Trim(strTemp) <> "", 0, 1) _
                    & "`" & IIf(Trim(arrRow(1)) <> "", Trim(arrRow(1)), FrontObject.removeZeros(arrRow(0), 3)) _
                    & "`" & strTemp
            Next

            FillData()
        End Sub

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('QualityIssueNav', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function jsBulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var iLen, iStatus, str = '';" & vbNewLine)

            sbScript.Append("   // ------ Initialize Variables ---------------------- " & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)
            sbScript.Append("   // -------------------------------------------------- " & vbNewLine)

            sbScript.Append("   // ------ Build String for Checked Rows ------------- " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(!GetValueByID('chkSelect_' + i,'chk')) continue;" & vbNewLine)

            sbScript.Append("       iStatus = getNumeric(GetValueByID('hdRowStatus_' + i));" & vbNewLine)
            sbScript.Append("       if( (iAction < 5 && iStatus != 65) || (iAction > 5 && iStatus == 65)) continue;" & vbNewLine)

            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + GetValueByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   // -------------------------------------------------- " & vbNewLine)

            sbScript.Append("   // ------ Validate If Checked ----------------------- " & vbNewLine)
            sbScript.Append("   if(IsBlank(str)) " & vbNewLine)
            sbScript.Append("   { alert('Please select at least ONE Quality Issue that you want to ' + sAction); return; }" & vbNewLine)
            sbScript.Append("   // -------------------------------------------------- " & vbNewLine)

            sbScript.Append("   // ------ Set Variables ----------------------------- " & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   // -------------------------------------------------- " & vbNewLine)

            sbScript.Append("   // ------ If Close; Prompt for Reason --------------- " & vbNewLine)
            sbScript.Append("   if(iAction == 9) {" & vbNewLine)
            sbScript.Append("       jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=560&OptionID=" & strOptionID & "&CancelID=&CancelDs=&ReturnField=hdBulkUpdateAddParam&PostActionButton=" & btnBulkUpdate.ClientID & "', 'Specify Resolution...', 1, false, false, 360, 250);" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("   } // Close " & vbNewLine)
            sbScript.Append("   // -------------------------------------------------- " & vbNewLine)

            sbScript.Append("   // ------ Prompt to Confirm ------------------------- " & vbNewLine)
            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)
            sbScript.Append("   // -------------------------------------------------- " & vbNewLine)

            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
            'If (Not String.IsNullOrEmpty(sbAddScript)) Then
            '    ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSAddScript" & Convert.ToString(Me.ClientID), "<script type='text/javascript' language='javascript'>" & sbAddScript & "</script>", False)
            'End If

        End Sub
    End Class

End Namespace