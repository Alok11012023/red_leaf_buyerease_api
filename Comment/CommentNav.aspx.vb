Namespace BuyerEaseBH
    Partial Class CommentNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Dim POFxn As POClass

        Public Dataset As New DataSet
        Public dtDtl As New DataTable

        Public strOptionID, strCommunityID, strContextID, strContextString, strContextType, strShowCommentID, strMoreParam, arrItemData() As String
        Public intContextType, intDtFormat, intParentID, intMode, intPageSize, intSelectedPage, intTotalPages, intCols As Integer

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(CommentNav))

            Dim strParam, arrParam() As String

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strCommunityID = Trim(Request("CommunityID"))
            strShowCommentID = Trim(Request("pRowID"))
            strContextID = Trim(Request("ContextID"))
            strContextType = Request("ContextType")
            strContextString = FrontObject.FixURL(Trim(Request("ContextString")))

            intParentID = Val(Request("ParentID"))
            strParam = Trim(Request("Param"))
            intMode = Val(Request("Mode"))
            strMoreParam = Trim(Request("MoreParam"))

            intCols = 7

            arrParam = Split(strParam, "|")
            If arrParam.Length < 2 Then ReDim Preserve arrParam(2)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            intMode = IIf(CommonFxn.GetOption(strOptionID), 2, 0)
            If strContextID = "" Then Response.Redirect(CommonFxn.GErrorPage)
            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            If Not Page.IsPostBack Then
                txtSearch.Value = Trim(arrParam(1))
                ' btnSearchGo_ServerClick(sender, e)
            End If

            Me.Title = "Comment(s)" & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString))

            FillData()
            If Not Page.IsPostBack Then intSelectedPage = GetPageNo()
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
        Private Function GetPageNo() As Integer
            If Trim(strShowCommentID) = "" Then Return 0

            Dim intLoop, intRecNo As Integer
            For intLoop = 0 To dtDtl.Rows.Count - 1
                If Trim(dtDtl.Rows(intLoop).Item("pRowID")) = Trim(strShowCommentID) Then
                    intRecNo = System.Math.DivRem(intLoop, intPageSize, 0)
                    Return intRecNo
                End If
            Next
            Return 0
        End Function
#End Region

#Region " Load Data "
        Private Sub FillData()
            Dim strSql As String
            strSql = "Select Comment.pRowID, Comment.ContextType, Comment.ContextID,  " & _
                " Comment.Subject, Comment.Description, Comment.Attachment, Comment.CommentHTML, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Comment.recDt) recDt, " & _
                " DateDiff(d, DateAdd(ss," & CommonFxn.User.TimeDiff & ",Comment.recDt), getdate() ) recDayDiff, " & _
                " Comment.recUser, Comment.recEnable, ISNULL(UM.UserName,'') As UserName, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(Comment.AttachmentExtn)),'') As FileIcon, " & _
                " ViewTime = (Select Count(pRowID) From CommentLog Where CommentLog.CommentHdrID = Comment.pRowID " & _
                "                       And CommentLog.recUser = '" & CommonFxn.User.ID & "'), " & _
                " IsAttention = (Select Count(pRowID) From CommentAttention Where CommentAttention.CommentID = Comment.pRowID " & _
                "                       And CommentAttention.UserID = '" & CommonFxn.User.ID & "'), " & _
                " Visibility, '' as AttentionDetail, ISNULL(FilePathID,'') As FilePathID" & _
                " From Comment " & _
                " Left join UserMaster UM on Comment.recUser = UM.pUserID  " & _
                " Where Comment.ContextType = " & strContextType & " And Comment.ContextID = '" & strContextID & "'"

            If Trim(txtSearch.Value) <> "" Then
                strSql &= " And (Comment.Description Like '%" & Replace(txtSearch.Value, "'", "''") & "%' " & _
                    " Or ISNULL(UM.UserName,'') Like '%" & Replace(txtSearch.Value, "'", "''") & "%') "
            End If

            If Val(txtFilter.Value) > 5 Then
                strSql &= " And Comment.Visibility = " & IIf(Val(txtFilter.Value) = 7, 0, 1) & " "
            ElseIf Val(txtFilter.Value) > 0 Then
                strSql &= " And Comment.pRowID " & IIf(Val(txtFilter.Value) = 1, "in", "not in") & " " & _
                    "           (Select CommentLog.CommentHdrID From CommentLog " & _
                    "               Where CommentLog.CommentHdrID = Comment.pRowID " & _
                    "                       And CommentLog.recUser = '" & CommonFxn.User.ID & "') "
            End If

            strSql &= " Order by Comment.recDt Desc "

            Dataset = CommonFxn.GetData(strSql)
            dtDtl = Dataset.Tables(0)
            '----------------------------------------------------------------------------

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(dtDtl.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
        End Sub
#End Region

#Region " Display Data "
        Public Sub DisplayCommentHeader()
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' -- Form Header ----------------------------------------------------------------
            If intParentID = 0 Then
                Response.Write("<tr class='GroupHead' height='20'>")
                Response.Write("<td colspan='5'>&nbsp;Comment(s)" & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString)) & "</td>")
                Response.Write("<td align='right'>")
                Response.Write("<input id='btnClose' class='InputTopButton' onclick='javascript:CloseME()' type='button' value='Exit' name='btnClose' />&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------------------------

            ' -- Search Option --------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td noWrap valign='middle' align='left' colspan='3'>&nbsp;Search")
            Response.Write("&nbsp;<input type='text' id='txtSearchNow' name='txtSearchNow' value='" & Replace(Trim(txtSearch.Value), "'", "&#039;") & "' class='InputBorder questions' style='WIDTH: 100px; HEIGHT: 18px' />")
            Response.Write("&nbsp;<input type='button' id='btnSearch' name='btnSearch' value='Go' onclick='javascript:SearchNow()' class='InputButtonBorder XXSmall' style='WIDTH: 24px; HEIGHT: 20px; margin-top: 2px' />")
            Response.Write("</td>")


            Response.Write("<td noWrap colspan='3' align='right'>")
            Response.Write("&nbsp;<a class='questext Bold' href='javascript:GoToPageByID(0," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")'>")
            Response.Write("Pages: " & Format(intSelectedPage + 1, "##,##0") & " of " & Format(intTotalPages, "##,##0") & "</a>&nbsp;")
            If intTotalPages > 1 And intSelectedPage > 0 Then
                Response.Write("<input type='button' name='btnPageBack' id='btnPageBack' value='<' onclick='GoToPageByID(-1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
            End If
            If intTotalPages > 1 And intSelectedPage < intTotalPages - 1 Then
                Response.Write("<input type='button' name='btnPageNext' id='btnPageNext' value='>' onclick='GoToPageByID(1," & intTotalPages & "," & Chr(34) & btnPageReload.ClientID & Chr(34) & ")' class='InputButtonBorder XXSmall' style='width:24px;height: 20px; margin-left: 4px;' />")
            End If
            Response.Write("<input type='hidden' id='hdSelectedPage' name='hdSelectedPage' value='" & intSelectedPage & "'/>")
            Response.Write("<input type='hidden' id='hdPageSize' name='hdPageSize' value='" & intPageSize & "'/>")

            Response.Write("</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------------------
            Response.Write("</table>")
        End Sub
        Public Sub DisplayCommentTable()

            If IsNothing(dtDtl) Then Exit Sub

            Dim intLoop, intRow, intRowCount, intShowRow As Integer
            Dim strRowText, strValue1, sysPath, strArrComments(), strObjects, strPathWeb, strPathCommunity, strFullPath, strForward, strItemData, strEvent As String

            strValue1 = "" : strRowText = "" : sysPath = "" : intShowRow = -1 : strObjects = "" : strFullPath = "" : strForward = ""
            strItemData = "" : strEvent = ""

            strPathWeb = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)
            strPathCommunity = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot)

            Response.Write("<table name='tblComments' ID='tblComments' WIDTH='100%' font='Verdana' cellpadding='2' cellspacing='0' border='0'>")
            Response.Write("<tr nowrap style='background-color: #e2e2e2;' >")

            '--------------------- Loading Header -----------------------------------------------
            strRowText = "&nbsp;<a class='questions' href='javascript:FilterNow(0)'>All,</a>&nbsp;" & _
                "<a class='questions' href='javascript:FilterNow(1)'>Read,</a>&nbsp;" & _
                "<a class='questions' href='javascript:FilterNow(2)'>Unread,</a>&nbsp;" & _
                "<a class='questions' href='javascript:FilterNow(6)'>Starred,</a>&nbsp;" & _
                "<a class='questions' href='javascript:FilterNow(7)'>Unstarred</a>"
            Response.Write("<td style='width:25%' colspan='4'>" & strRowText & "</td>")

            strRowText = "&nbsp;"
            Response.Write("<td nowrap style='border-Left:solid 1px white'>" & strRowText & "</td>")

            If intMode > 0 Then
                strRowText = "<a class='AncHomePage' href='javascript:OpenComments(" & Chr(34) & "" & Chr(34) & ")'>Write a comment</a>"
            End If
            Response.Write("<td nowrap style='width:70%' colspan='2'>" & strRowText & "</td>")

            Response.Write("</tr>")
            '------------------------------------------------------------------------------------

            ReDim arrItemData(dtDtl.Rows.Count)
            intRowCount = dtDtl.Rows.Count
            '===================== Loading Comments =============================================
            intRow = (intSelectedPage * intPageSize)
            For intLoop = intRow To dtDtl.Rows.Count - 1
                If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                ' Comment by
                strRowText = Format(dtDtl.Rows(intLoop).Item("Visibility"), "0") _
                    & "|" & Replace(Trim(dtDtl.Rows(intLoop).Item("UserName")), "'", "&#39;")

                ' Comment on
                If dtDtl.Rows(intLoop).Item("recDayDiff") > 90 Then
                    strValue1 = Format(dtDtl.Rows(intLoop).Item("recDt"), "MMM yy")
                ElseIf dtDtl.Rows(intLoop).Item("recDayDiff") > 0 Then
                    strValue1 = Format(dtDtl.Rows(intLoop).Item("recDt"), "d-MMM")
                Else
                    strValue1 = Format(dtDtl.Rows(intLoop).Item("recDt"), "h:mm tt")
                End If
                strRowText &= "|" & Replace(Trim(strValue1), "'", "&#39;")

                'Comment
                strValue1 = Trim(dtDtl.Rows(intLoop).Item("Subject"))
                If Trim(strValue1) = "" Then
                    strValue1 = Replace(Replace(Replace(Trim(dtDtl.Rows(intLoop).Item("Description")), Chr(10), ""), Chr(13), " "), "<br>", " ")
                    If Len(strValue1) > 30 Then strValue1 = Mid(strValue1, 1, 30) & "..."
                End If
                If Trim(strValue1) = "" Then strValue1 = "[No Comments]"
                strRowText &= "|" & Replace(Trim(strValue1), "'", "&#39;")

                'Attachment
                If Trim(dtDtl.Rows(intLoop).Item("Attachment")) <> "" Then
                    strRowText &= "|" & Trim(dtDtl.Rows(intLoop).Item("Attachment"))
                    If Trim(dtDtl.Rows(intLoop).Item("FileIcon")) <> "" Then
                        strRowText &= "|" & Trim(dtDtl.Rows(intLoop).Item("FileIcon"))
                    Else : strRowText &= "|"
                    End If
                Else
                    strRowText &= "||"
                End If

                strRowText &= "|" & Format(dtDtl.Rows(intLoop).Item("IsAttention"), "0") _
                    & "|" & Format(dtDtl.Rows(intLoop).Item("ViewTime"), "0")

                arrItemData(intLoop) = Trim(dtDtl.Rows(intLoop).Item("pRowID"))

                If Trim(dtDtl.Rows(intLoop).Item("pRowID")) = Trim(strShowCommentID) Then intShowRow = intLoop - intRow

                '--------------------- Create Comments ----------------------------------------------
                strArrComments = Split(strRowText, "|")
                Response.Write("<tr id='trComments'>")

                For intColLoop As Integer = 0 To intCols - 1
                    strObjects = "" : strEvent = ""
                    Select Case intColLoop
                        Case 1
                            If strArrComments(7) > 0 Then
                                strFullPath = strPathWeb + "/sysimages/read.gif"
                            Else
                                strFullPath = strPathWeb + "/sysimages/unread.gif"
                            End If
                            strObjects = "<img name='imgListCommentUnread' id='imgListCommentUnread' style='cursor: pointer' onclick='setReadUnread(" & intLoop & ",false)'  src='" & strFullPath & "' />"
                        Case 2
                            If strArrComments(4) = "" Then
                                strObjects = "&nbsp;"
                            Else
                                If strArrComments(5) <> "" Then
                                    strFullPath = strPathCommunity & "images/" & strArrComments(5)
                                Else
                                    strFullPath = strPathWeb & "/sysimages/attachment.gif"
                                End If
                                strForward = strPathWeb & "/Output/Comment/" & strArrComments(4)

                                ' following line is added in place of previous commented line to support alternate path of Output and community folder, 
                                ' Added by Mohit on 24 Jun 2015 for Indian Inc
                                strForward = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Helps/" & _
                                    "DownloadFile.aspx?FileName=Output/Comment/" & strArrComments(4) & "&PathToken=" & _
                                    Trim(dtDtl.Rows(intLoop).Item("FilePathID"))

                                strObjects = "<img name='img1' id='img1' style='CURSOR: pointer' alt='View Attachment' onclick=window.open('" & strForward & "')  src='" & strFullPath & "' />"
                            End If
                        Case 3
                            strObjects = strArrComments(1) & _
                                "<input type='hidden' name='hdListCommentID' id='hdListCommentID' value='" + arrItemData(intLoop) + "' />" & _
                                "<input type='hidden' name='hdListCommentStarred' id='hdListCommentStarred' value='" + strArrComments(0) + "' />" & _
                                "<input type='hidden' name='hdListCommentReadCount' id='hdListCommentReadCount' value='" + strArrComments(7) + "' />"
                        Case 4
                            strObjects = IIf(strArrComments(6) > 0, ">>", ">")
                        Case 5
                            strObjects = strArrComments(3) & "<div name='divReadComment' id='divReadComment' style='Font-Weight: normal; display:none'></div>"
                        Case 6
                            strObjects = strArrComments(2)
                        Case Else
                            If strArrComments(0) > 0 Then
                                strFullPath = strPathWeb & "/sysimages/starred.gif"
                            Else
                                strFullPath = strPathWeb & "/sysimages/starred_grey.gif"
                            End If
                            strObjects = "<img name='imgListCommentStarred' id='imgListCommentStarred' style='cursor: pointer' onclick='setVisibility(" & intLoop & ")'  src='" & strFullPath & "' />"

                    End Select

                    If intColLoop > 2 Then
                        strEvent = "onclick='cellClick(" & intRowCount & ")' ondblclick='rowSelect(" & intRowCount & ")'"
                    End If

                    Response.Write("<td " & IIf(intColLoop <> 5, "nowrap", "") & " style='border-bottom-style:solid;border-bottom-width: 1px; " & _
                        "border-bottom-color: silver;vertical-align:top;text-align:" & IIf(intColLoop = 6, "right", "left") & ";" & _
                        "width:" & IIf(intColLoop = 5, "60%", "1%") & ";font-size:11px;" & _
                        "font-weight: " & IIf(strArrComments(7) > 0, "lighter", "bolder") & "' " & strEvent & " >" & strObjects & "</td>")

                Next
                Response.Write("</tr>")
                '------------------------------------------------------------------------------------

                'Response.Write("tblComments.addItem('" & strRowText & "', '" & Trim(dtDtl.Rows(intLoop).Item("pRowID")) & "');" & vbNewLine)
            Next

            If intShowRow >= 0 And Not Page.IsPostBack Then
                '    Response.Write("tblComments.listIndex = " & (intShowRow + 1) & ";" & vbNewLine)
                Response.Write("showComments(" & intShowRow & ");" & vbNewLine)
            End If


            '====================================================================================

            Response.Write("</table>")
        End Sub
#End Region

#Region " Save Visibility "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ComputeVisibility(ByVal strpRowID As String, ByVal intVisibility As Int16) As Int16
            Dim strQuery As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            ' --- Update Query-------------------------------------------
            strQuery = " Update Comment set Visibility = " & Val(intVisibility) & " " & _
                   " Where pRowID = '" & Trim(strpRowID) & "' "
            If CommonFxn.ExecuteQuery(strQuery) < 0 Then Return -1
            '-------------------------------------------------------------------------
            Return 1
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function ComputeReadUnread(ByVal strpRowID As String, ByVal intReadUnread As Int16) As Int16
            Dim strQuery, strLogRowID As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            ' --- Update Query-------------------------------------------
            If intReadUnread > 0 Then
                strLogRowID = CommonFxn.GenerateNewID("CommentLog")
                strQuery = "Insert into CommentLog (pRowID, LocID, CommentHdrID, recUser) " & _
                    " Values( '" & strLogRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strpRowID & "', '" & CommonFxn.User.ID & "')"
            Else
                strQuery = " Delete CommentLog " & _
                    " Where CommentHdrID = '" & Trim(strpRowID) & "' " & _
                    "       And recUser = '" & CommonFxn.User.ID & "' "
            End If
            If CommonFxn.ExecuteQuery(strQuery) < 0 Then Return -1
            '-------------------------------------------------------------------------
            Return 1
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetCommentDescription(ByVal strCommentID As String) As String
            Dim strSql, strInnerHTML, strAttnList As String
            Dim ds As DataSet

            ' --- Initialize Class Variables -----------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            POFxn = New POClass(CommonFxn)
            ' ------------------------------------------------------------

            ' --- Get Data------------------------------------------------
            strSql = "Select Comment.Description, Comment.CommentHTML, ISNULL(Comment.EmailLogRowID,'') As EmailLogRowID " & _
                " From Comment Where pRowID = '" & Trim(strCommentID) & "'"
            ds = CommonFxn.GetData(strSql)
            If ds.Tables(0).Rows.Count < 1 Then Return ""
            ' ------------------------------------------------------------

            strAttnList = POFxn.GetCommentAttn(strCommentID)
            ' --- Build HTML ---------------------------------------------
            strInnerHTML = "<br class='NinePX' />"
            If Trim(strAttnList) <> "" Then
                strInnerHTML &= "Attn:&nbsp;" & Trim(strAttnList) & "<br /><br class='FourPX' />"
            End If
            strInnerHTML &= IIf(Trim(ds.Tables(0).Rows(0).Item("CommentHTML")) <> "", Trim(ds.Tables(0).Rows(0).Item("CommentHTML")), Trim(ds.Tables(0).Rows(0).Item("Description")))
            strInnerHTML &= "<br /><br />"

            strInnerHTML &= "&nbsp;<input type='button' id='btnCommentReply' name='btnCommentReply' value='Reply' onclick='javascript:OpenComments(" & Chr(34) & Trim(strCommentID) & Chr(34) & ")' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />"
            strInnerHTML &= "&nbsp;<input type='button' id='btnCommentMail' name='btnCommentMail' value='Mail' onclick='javascript:MailComment(" & Chr(34) & Trim(strCommentID) & Chr(34) & ", " & Chr(34) & Trim(ds.Tables(0).Rows(0).Item("EmailLogRowID")) & Chr(34) & ")' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />"
            strInnerHTML &= "&nbsp;<input type='button' id='btnCommentViewer' name='btnCommentViewer' value='Viewers' onclick='javascript:ShowViewers(" & Chr(34) & Trim(strCommentID) & Chr(34) & ")' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />"
            strInnerHTML &= "<br /><br class='FourPX' />"
            ' ------------------------------------------------------------

            Return strInnerHTML
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetCommentMailRowID(ByVal strCommentID As String) As String
            Dim strSql, strBodyText, strCommentByOn As String
            Dim ds As DataSet

            ' --- Initialize Class Variables -----------------------------
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            POFxn = New POClass(CommonFxn)
            ' ------------------------------------------------------------

            ' --- Get Data------------------------------------------------
            strSql = "Select Comment.ContextType, Comment.ContextID, " & _
                " Comment.pRowID, Comment.Subject, Comment.Description, Comment.Attachment, " & _
                " Comment.recUser, Comment.recDt, Comment.recEnable, ISNULL(UM.UserName,'') As UserName, " & _
                " ISNULL(Comment.EmailLogRowID,'') As EmailLogRowID " & _
                " From Comment " & _
                " Left join UserMaster UM on Comment.recUser = UM.pUserID  " & _
                " Where pRowID = '" & Trim(strCommentID) & "' "
            ds = CommonFxn.GetData(strSql)
            If ds.Tables(0).Rows.Count < 1 Then Return ""
            ' ------------------------------------------------------------

            ' --- If already exist ---------------------------------------
            If Trim(ds.Tables(0).Rows(0).Item("EmailLogRowID")) <> "" Then Return Trim(ds.Tables(0).Rows(0).Item("EmailLogRowID"))
            ' ------------------------------------------------------------

            ' --- Build HTML ---------------------------------------------
            strBodyText = POFxn.GetCommentContext(Trim(ds.Tables(0).Rows(0).Item("ContextType")), Trim(ds.Tables(0).Rows(0).Item("ContextID")))
            If Trim(ds.Tables(0).Rows(0).Item("Subject")) <> "" Then
                strBodyText &= IIf(Trim(strBodyText) = "", "", vbNewLine & vbNewLine) _
                    & "Subject: " & Trim(ds.Tables(0).Rows(0).Item("Subject"))
            End If
            strBodyText &= IIf(Trim(strBodyText) = "", "", vbNewLine & vbNewLine) _
                & Trim(ds.Tables(0).Rows(0).Item("Description"))
            strCommentByOn = Trim(ds.Tables(0).Rows(0).Item("UserName")) & " wrote "
            If Not IsDBNull(ds.Tables(0).Rows(0).Item("recDt")) Then
                strCommentByOn &= " on " & Format(ds.Tables(0).Rows(0).Item("recDt"), "MMM/d/yyyy hh:mm tt")
            End If
            GetCommentMailRowID = POFxn.SaveCommentForEmail(Trim(ds.Tables(0).Rows(0).Item("pRowID")), Trim(strBodyText), Trim(strCommentByOn), strContextString, Trim(ds.Tables(0).Rows(0).Item("Attachment")))
            ' ------------------------------------------------------------
        End Function
#End Region

#Region " Client Side Code "
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.CommentNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            'sbScript.Append("<script type='text/javascript' language='javascript' src='Scripts/HomePageJS.js'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("var ReadTimeOut = 5000;" & vbNewLine)

            '----------------------- Page Load -----------------------------------------------
            sbScript.Append("function jsContentPageLoad() {" & vbNewLine)
            sbScript.Append("   InitJS('COMMENTNAV',CommentNav,'" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            If intParentID = 0 And Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(750, 450, true); " & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Show Viewers --------------------------------------------
            sbScript.Append(" function ShowViewers(jCommentRowID)  {" & vbNewLine)
            sbScript.Append(" var url='CommentViewer.aspx?OptionID=" & strOptionID & "&pRowID=" & Chr(39) & "+jCommentRowID+" & Chr(39) & "&CommunityID=" & strCommunityID & "" & _
                                   "&intmode=0&ContextID=" & strContextID & "&ContextString=" & FrontObject.FixURL(Trim(strContextString), False) & "&ContextType=" & strContextType & "';" & vbNewLine)
            sbScript.Append(" jsC1Window_Show(url,'Comment(s)" & IIf(Trim(strContextString) = "", "", " for " & Replace(Trim(strContextString), "'", "&#39;")) & "' ,1, false, true, 300, 250);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Mail Comment --------------------------------------------
            sbScript.Append("function MailComment(jCommentRowID, jMailRowID) {" & vbNewLine)
            sbScript.Append("   if(IsBlank(jMailRowID)) {" & vbNewLine)
            sbScript.Append("       jMailRowID = CommentNav.GetCommentMailRowID(jCommentRowID).value;" & vbNewLine)
            sbScript.Append("       if (jMailRowID == null || IsBlank(jMailRowID)) return;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Email/SendEmail.aspx?OptionID=" & strOptionID & "&pRowID=" & Chr(39) & "+jMailRowID+" & Chr(39) & "&Mode=1&Param=','_blank', 'toolbar=no, status=yes, scrollbars');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Open Comment --------------------------------------------
            sbScript.Append(" function OpenComments(jCommentRowID) { " & vbNewLine)
            sbScript.Append("   var winobj;" & vbNewLine)
            sbScript.Append("   winobj =  window.open('Comment.aspx?OptionID=" & strOptionID & "&pRowID=" & Chr(39) & "+jCommentRowID+" & Chr(39) & "&CommunityID=" & strCommunityID & "&intmode=" & intMode & "" & _
                                "&ContextID=" & strContextID & "&ContextString=" & FrontObject.FixURL(Trim(strContextString), False) & "&ContextType=" & strContextType & "&MoreParam=" & strMoreParam & "'," & _
                                "'_winComm','');" & vbNewLine)
            sbScript.Append("   winobj.focus();" & vbNewLine)
            sbScript.Append("}		" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Show Comment --------------------------------------------
            sbScript.Append("function showComments(jIdx)  {" & vbNewLine)
            sbScript.Append("   var i, objHDListCommentId, jCommentID, objDivComment, IsLoaded;" & vbNewLine)

            sbScript.Append("   objHDListCommentId = GetValueObj('hdListCommentID');" & vbNewLine)
            sbScript.Append("   if(objHDListCommentId == null) return;" & vbNewLine)
            sbScript.Append("   if(objHDListCommentId.length == null) {  " & vbNewLine)
            sbScript.Append("       jCommentID = objHDListCommentId.value;" & vbNewLine)
            sbScript.Append("       objHDReadCount = GetValueObj('hdListCommentReadCount');" & vbNewLine)
            sbScript.Append("       objDivComment =  GetValueObj('divReadComment');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("       jCommentID = GetValue('hdListCommentID',jIdx);" & vbNewLine)
            sbScript.Append("       objHDReadCount = GetValueIndexObj('hdListCommentReadCount',jIdx);" & vbNewLine)
            sbScript.Append("       objDivComment = GetValueIndexObj('divReadComment',jIdx);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   IsLoaded = !IsBlank(objDivComment.innerHTML);" & vbNewLine)
            sbScript.Append("   // --- Load Comments ------------------------" & vbNewLine)
            sbScript.Append("   if(!IsLoaded) {" & vbNewLine)
            sbScript.Append("       objDivComment.innerHTML = " & Chr(34) & "<br class='FourPX' />&nbsp;&nbsp;&nbsp;" & Chr(34) & "" & vbNewLine)
            sbScript.Append("       + " & Chr(34) & "<img alt='Loading' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/loading.gif' />" & Chr(34) & "" & vbNewLine)
            sbScript.Append("       + " & Chr(34) & "&nbsp;Loading...<br /><br class='FourPX' />" & Chr(34) & ";" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("// ------------------------------------------" & vbNewLine)

            sbScript.Append("// --- Show Comments ------------------------" & vbNewLine)
            sbScript.Append("   if(GetValueObj('divReadComment').length == null) {" & vbNewLine)
            sbScript.Append("       GetValueObj('divReadComment').style.display = '';" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else" & vbNewLine)
            sbScript.Append("   for(i=0;i<GetValueObj('divReadComment').length;i++) {" & vbNewLine)
            sbScript.Append("       GetValueIndexObj('divReadComment',i).style.display = ((i == jIdx) ? '' : 'none');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("// ------------------------------------------" & vbNewLine)

            sbScript.Append("// --- Load Comments ------------------------" & vbNewLine)
            sbScript.Append("   if(!IsLoaded) setTimeout('loadComments('+jIdx+')',250);" & vbNewLine)
            sbScript.Append("   else if(getInteger(objHDReadCount.value) < 1) setTimeout('MarkMeRead('+jIdx+')',ReadTimeOut);" & vbNewLine)

            sbScript.Append("// ------------------------------------------" & vbNewLine)
            sbScript.Append("}	" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Load Comment --------------------------------------------
            sbScript.Append("function loadComments(jIdx) {" & vbNewLine)
            sbScript.Append("   var i, objHDListCommentID, jCommentID, objHDReadCount, objDivComment, jRtnVal;" & vbNewLine)
            sbScript.Append("   objHDListCommentID = GetValueObj('hdListCommentID')" & vbNewLine)
            sbScript.Append("   if(objHDListCommentID == null) return;" & vbNewLine)

            sbScript.Append("   if(objHDListCommentID.length == null) {" & vbNewLine)
            sbScript.Append("       jCommentID = objHDListCommentID.value;" & vbNewLine)
            sbScript.Append("       objHDReadCount = GetValueObj('hdListCommentReadCount');" & vbNewLine)
            sbScript.Append("       objDivComment = GetValueObj('divReadComment');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("       jCommentID = GetValue('hdListCommentID',jIdx);" & vbNewLine)
            sbScript.Append("       objHDReadCount = GetValueIndexObj('hdListCommentReadCount',jIdx);" & vbNewLine)
            sbScript.Append("       objDivComment = GetValueIndexObj('divReadComment',jIdx);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   jRtnVal = CommentNav.GetCommentDescription(jCommentID).value;" & vbNewLine)
            sbScript.Append("   if (jRtnVal == null || IsBlank(jRtnVal)) return;" & vbNewLine)
            sbScript.Append("   objDivComment.innerHTML = jRtnVal;" & vbNewLine)

            sbScript.Append("   if(getInteger(objHDReadCount.value) < 1) setTimeout('MarkMeRead('+jIdx+')',ReadTimeOut);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Marking to Read -----------------------------------------
            sbScript.Append("function MarkMeRead(jIdx) {" & vbNewLine)
            sbScript.Append("   var StillShown=false;" & vbNewLine)
            sbScript.Append("   var objHDListCommentID = GetValueObj('hdListCommentID');" & vbNewLine)
            sbScript.Append("   if(objHDListCommentID.length == null)" & vbNewLine)
            sbScript.Append("       StillShown = GetValueObj('divReadComment').style.display == '';" & vbNewLine)
            sbScript.Append("   else StillShown = GetValueIndexObj('divReadComment',jIdx).style.display == '';" & vbNewLine)
            sbScript.Append("   if(StillShown) setReadUnread(jIdx, true);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Set To Read And UnRead----------------------------------
            sbScript.Append("function setReadUnread(ijkIdx, ForceItRead)  {" & vbNewLine)
            sbScript.Append("   var jCommentID, objHDListCommentID, objHDReadCount, objImgUnread, MakeItRead, jRtnVal;" & vbNewLine)
            sbScript.Append("   objHDListCommentID = GetValueObj('hdListCommentID');" & vbNewLine)

            sbScript.Append("   if(objHDListCommentID == null) return;" & vbNewLine)

            sbScript.Append("   if(objHDListCommentID.length == null) {" & vbNewLine)
            sbScript.Append("       jCommentID = objHDListCommentID.value;" & vbNewLine)
            sbScript.Append("       objHDReadCount = GetValueObj('hdListCommentReadCount');" & vbNewLine)
            sbScript.Append("       objImgUnread = GetValueObj('imgListCommentUnread');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("       jCommentID = GetValue('hdListCommentID',ijkIdx);" & vbNewLine)
            sbScript.Append("       objHDReadCount = GetValueIndexObj('hdListCommentReadCount',ijkIdx);" & vbNewLine)
            sbScript.Append("       objImgUnread = GetValueIndexObj('imgListCommentUnread',ijkIdx);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   if(ForceItRead) MakeItRead = true;" & vbNewLine)
            sbScript.Append("   else MakeItRead = getInteger(objHDReadCount.value) < 1;" & vbNewLine)
            sbScript.Append("   jRtnVal = CommentNav.ComputeReadUnread(jCommentID, MakeItRead ? 1 : 0).value;" & vbNewLine)
            sbScript.Append("   if(jRtnVal == null | jRtnVal < 0) return;" & vbNewLine)

            sbScript.Append("   objHDReadCount.value = MakeItRead ? 1 : 0;" & vbNewLine)
            sbScript.Append("   objImgUnread.src = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/'" & vbNewLine)
            sbScript.Append("       + ( MakeItRead ? 'Read.gif' : 'Unread.gif');" & vbNewLine)

            sbScript.Append("   SetRowFontWeight(GetValueIndexObj('trComments',ijkIdx),getInteger(ijkIdx)+1, !MakeItRead);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Change Font Weight -------------------------------------
            sbScript.Append("function SetRowFontWeight(objTr, iRow, jWt) { " & vbNewLine)
            sbScript.Append("   var iCol;" & vbNewLine)
            sbScript.Append("   if (iRow > -1) {" & vbNewLine)
            sbScript.Append("       for (iCol = 0; iCol < " & intCols & "; iCol++) {" & vbNewLine)
            sbScript.Append("           objTr.cells[iCol].style.fontWeight = ((jWt) ? 'bolder' : 'lighter');" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Set Visibility ------------------------------------------
            sbScript.Append("function setVisibility(jIdx)  {" & vbNewLine)
            sbScript.Append("   var jCommentID, objHDListCommentID, objHDStarred, objImgStarred, jStarred, jRtnVal;" & vbNewLine)
            sbScript.Append("   objHDListCommentID = GetValueObj('hdListCommentID');" & vbNewLine)
            sbScript.Append("   if(objHDListCommentID == null) return;" & vbNewLine)

            sbScript.Append("   if(objHDListCommentID.length == null) {" & vbNewLine)
            sbScript.Append("       jCommentID = objHDListCommentID.value;" & vbNewLine)
            sbScript.Append("       objHDStarred = GetValueObj('hdListCommentStarred');" & vbNewLine)
            sbScript.Append("       objImgStarred = GetValueObj('imgListCommentStarred');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("       jCommentID = GetValue('hdListCommentID',jIdx);" & vbNewLine)
            sbScript.Append("       objHDStarred = GetValueIndexObj('hdListCommentStarred',jIdx);" & vbNewLine)
            sbScript.Append("       objImgStarred = GetValueIndexObj('imgListCommentStarred',jIdx);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   jStarred = ( getInteger(objHDStarred.value) > 0 ? 0 : 1);" & vbNewLine)
            sbScript.Append("   jRtnVal = CommentNav.ComputeVisibility(jCommentID, jStarred).value;" & vbNewLine)
            sbScript.Append("   if(jRtnVal == null | jRtnVal < 0) return;" & vbNewLine)

            sbScript.Append("   objHDStarred.value = jStarred;" & vbNewLine)
            sbScript.Append("   objImgStarred.src = '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/'" & vbNewLine)
            sbScript.Append("       + ( jStarred > 0 ? 'starred.gif' : 'starred_grey.gif');" & vbNewLine)

            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Search Now ----------------------------------------------
            sbScript.Append("function SearchNow() {" & vbNewLine)
            sbScript.Append("   var objTxtSearch, objTxtSearchNow, objBtnSearchGo;" & vbNewLine)
            sbScript.Append("   objTxtSearch = GetValueObj('" & txtSearch.ClientID & "');" & vbNewLine)
            sbScript.Append("   objTxtSearchNow = GetValueObj('txtSearchNow');" & vbNewLine)
            sbScript.Append("   objBtnSearchGo = GetValueObj('" & btnSearchGo.ClientID & "');" & vbNewLine)
            sbScript.Append("   objTxtSearch.value = objTxtSearchNow.value;" & vbNewLine)
            sbScript.Append("   objBtnSearchGo.click();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Filter Now ----------------------------------------------
            sbScript.Append("function FilterNow(jFilter) {" & vbNewLine)
            sbScript.Append("   var objTxtFilter = GetValueObj('" & txtFilter.ClientID & "');" & vbNewLine)
            sbScript.Append("   objTxtFilter.value = jFilter;" & vbNewLine)
            sbScript.Append("   SearchNow();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Cell Click ----------------------------------------------
            sbScript.Append("function cellClick(iTotalRow) {" & vbNewLine)
            sbScript.Append("   var objElement;" & vbNewLine)
            sbScript.Append("   if (event.srcElement.id != '') {" & vbNewLine)
            sbScript.Append("       objElement = event.srcElement.parentElement.parentElement;" & vbNewLine)
            sbScript.Append("       listIndex = objElement.sectionRowIndex;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("       objElement = event.srcElement.parentElement;" & vbNewLine)
            sbScript.Append("       listIndex = objElement.sectionRowIndex;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   if (Number(listIndex)==listIndex) {" & vbNewLine)
            sbScript.Append("       SetBackGroundColor(objElement, listIndex, 'LightYellow',iTotalRow);" & vbNewLine)
            sbScript.Append("       showComments(listIndex-1);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------

            sbScript.Append("function rowSelect(iTotalRow) { " & vbNewLine)
            sbScript.Append("   var objElement; " & vbNewLine)
            sbScript.Append("   if (event.srcElement.id != '') {" & vbNewLine)
            sbScript.Append("       objElement = event.srcElement.parentElement.parentElement;" & vbNewLine)
            sbScript.Append("       listIndex = objElement.sectionRowIndex;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("       objElement = event.srcElement.parentElement;" & vbNewLine)
            sbScript.Append("       listIndex = objElement.sectionRowIndex;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   if (Number(listIndex)==listIndex) {" & vbNewLine)
            sbScript.Append("       try {" & vbNewLine)
            sbScript.Append("           SetBackGroundColor(objElement, listIndex+1, 'LightYellow',iTotalRow);" & vbNewLine)
            sbScript.Append("           showComments(listIndex);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("       catch(err){  }" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------

            '----------------------- Change Background Color --------------------------------
            sbScript.Append("function SetBackGroundColor(objElement, ilistIndex, sColor, iTotalRow) { " & vbNewLine)
            sbScript.Append("   var iRow;" & vbNewLine)
            sbScript.Append("   if (iTotalRow > 0) {" & vbNewLine)
            sbScript.Append("       try {" & vbNewLine)
            sbScript.Append("           for (iRow = 0; iRow <= iTotalRow-1; iRow++) {" & vbNewLine)
            sbScript.Append("               if (iRow == ilistIndex -1) {" & vbNewLine)
            sbScript.Append("                   GetValueIndexObj('trComments',iRow).style.backgroundColor = sColor;" & vbNewLine)
            sbScript.Append("               }" & vbNewLine)
            sbScript.Append("               else {" & vbNewLine)
            sbScript.Append("                   GetValueIndexObj('trComments',iRow).style.backgroundColor = 'White';" & vbNewLine)
            sbScript.Append("               }" & vbNewLine)
            sbScript.Append("           }" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("       catch(err){ }" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '---------------------------------------------------------------------------------


            sbScript.Append(" </script> " & vbNewLine)

            'Registering Script with Script Manager'

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region

    End Class
End Namespace
