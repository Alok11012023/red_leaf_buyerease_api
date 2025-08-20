Namespace BuyerEaseBH

    Partial Class Comment
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Dim POFxn As POClass

        Public Dataset As DataSet
        Public dtHdr, dtAttnList As DataTable

        Public strOptionID, strCommunityID, strContextType, strContextID, strContextString, strpRowID, _
            strMailRowID, strNewComment, strNewSubject, strCommentHTML, strAttnString As String
        Public intContextType, intCloseMe, intMode, intVisibility, intDtFormat As Integer
        '-------------------------------------------------------------------------------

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

#Region " Load Data "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(Comment))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            strCommunityID = Trim(Request("CommunityID"))
            strContextID = Trim(Request("ContextID"))
            strContextType = Trim(Request("ContextType"))

            strContextString = FrontObject.FixURL(Trim(Request("ContextString")))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)

            btnUpdateMail.Attributes.Add("onclick", "return SaveComment()")
            btnUpdate.Attributes.Add("onclick", "return SaveComment()")

            Me.Title = "Comment(s)" & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString)) & ""
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function LoadData() As Boolean
            Dim strSql As String

            If Trim(strContextID) = "" Then Return False

            ' ============= Load Data =================================================================
            ' -- Load Comment Details ----------------------------------------------
            strSql = "Select Comment.pRowID, Comment.Subject, Comment.Description, ISNULL(Comment.CommentHTML,'') As CommentHTML, " & _
                " Comment.Attachment, Comment.recDt, Comment.recEnable, Comment.recUser, ISNULL(UM.UserName,'') As UserName, " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(Comment.AttachmentExtn)),'') As FileIcon, " & _
                " ViewTime=(Select Count(pRowID) From CommentLog Where CommentLog.CommentHdrID = Comment.pRowID), " & _
                " ISNULL(Comment.EmailLogRowID,'') As EmailLogRowID, Comment.Visibility, ISNULL(FilePathID,'') As FilePathID " & _
                " From Comment " & _
                " Left join UserMaster UM on Comment.recUser = UM.pUserID  " & _
                " Where Comment.ContextID = '" & strContextID & "' " & _
                "       And Comment.ContextType = '" & strContextType & "' " & _
                "       And pRowID='" & strpRowID & "' "
            ' ----------------------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            dtHdr = Dataset.Tables(0)
            ' =========================================================================================

            ' -- Mark Comment as Read ----------------------------------------------
            If Not IsPostBack And dtHdr.Rows.Count > 0 Then
                If Trim(dtHdr.Rows(0).Item("CommentHTML")) = "" Then
                    dtHdr.Rows(0).Item("CommentHTML") = dtHdr.Rows(0).Item("Description")
                End If

                POFxn.MarkCommentRead(strpRowID)
            End If
            ' ----------------------------------------------------------------------
            LoadAttnList()
            Return True
        End Function
        Private Sub LoadAttnList()
            Dim strSql, strPOHdrRowID As String

            Select Case strContextType
                Case "61" '---Sample Request
                    strSql = " Select ST.HeadUserID as UserID, Convert(char(10), '') As AssoContactID, ST.UserName, ST.UserType, sys.SubDescr As UserTypeDescr, '0' as Selected " & _
                        " From SampleRqstHdr SR " & _
                        " Inner Join SubTeamHeader ST On ST.pRowID = SR.MRTeam " & _
                        " Inner Join sysData22 sys On sys.GenID='35' And sys.MainID='00' And sys.SubID=ST.UserType " & _
                        " Where SR.pRowid = '" & strContextID & "' " & _
                        " and ST.HeadUserID <> '" & CommonFxn.User.ID & "' " & _
                                   " UNION " & _
                        " Select ST.HeadUserID as UserID, Convert(char(10), '') As AssoContactID, ST.UserName, ST.UserType, sys.SubDescr As UserTypeDescr, '0' as Selected " & _
                        " From SampleRqstHdr SR " & _
                        " Inner Join SubTeamHeader ST On ST.pRowID = SR.QRID " & _
                        " Inner Join sysData22 sys On sys.GenID='35' and sys.MainID='00' And sys.SubID=ST.UserType " & _
                        " Where SR.pRowid = '" & strContextID & "' " & _
                        " and ST.HeadUserID <> '" & CommonFxn.User.ID & "' " & _
                                    " UNION " & _
                        " Select ST.HeadUserID as UserID, Convert(char(10), '') As AssoContactID, ST.UserName, ST.UserType, sys.SubDescr As UserTypeDescr, '0' as Selected " & _
                        " From SampleRqstHdr SR " & _
                        " Inner Join SubTeamHeader ST On ST.pRowID = SR.LRID " & _
                        " Inner Join sysData22 sys On sys.GenID='35' and sys.MainID='00' And sys.SubID=ST.UserType " & _
                        " Where SR.pRowid = '" & strContextID & "' " & _
                        " and ST.HeadUserID <> '" & CommonFxn.User.ID & "' " & _
                                    " UNION " & _
                        " Select ST.HeadUserID as UserID, Convert(char(10), '') As AssoContactID, ST.UserName, ST.UserType, sys.SubDescr As UserTypeDescr, '0' as Selected " & _
                        " From SampleRqstHdr SR " & _
                        " Inner Join SubTeamHeader ST On ST.pRowID = SR.QPAID " & _
                        " Inner Join sysData22 sys On sys.GenID='35' and sys.MainID='00' And sys.SubID=ST.UserType " & _
                        " Where SR.pRowid = '" & strContextID & "' " & _
                        " and ST.HeadUserID <> '" & CommonFxn.User.ID & "' " & _
                        " UNION " & _
                        " Select TH.CoUserID as UserID, Convert(char(10), '') As AssoContactID, co.UserName, '06' As UserType, 'Coordinator' As UserTypeDescr, '0' as Selected " & _
                        " From SampleRqstHdr SR " & _
                        " Inner Join TeamHdr TH On TH.pRowID = SR.TeamID " & _
                        " Inner Join UserMaster co On co.pUserID= TH.CoUserID " & _
                        " Where SR.pRowid = '" & strContextID & "' " & _
                        " and TH.CoUserID <> '" & CommonFxn.User.ID & "' " & _
                        " UNION " & _
                        " Select co.UserID as UserID, Convert(char(10), '') As AssoContactID, co.UserName, '08' As UserType, 'Designer' As UserTypeDescr, '0' as Selected " & _
                        " From SampleRqstHdr SR " & _
                        " Inner Join SubTeamDetail co On co.pRowID= SR.DesignerID " & _
                        " Where SR.pRowid = '" & strContextID & "' " & _
                        " and co.UserID <> '" & CommonFxn.User.ID & "' " & _
                        " UNION " & _
                        " Select  Convert(char(10), '') As UserID, AC.pRowID As AssoContactID, AC.DisplayName +' ['+AH.DisplayName +']' As UserName, '11' As UserType, 'Buyer' As UserTypeDescr, '0' as Selected " & _
                        " From SampleRqstHdr SR " & _
                        " Inner Join AssoHeader AH on AH.AssociateTypeID = '01' And AH.pRowID = SR.CustomerID " & _
                        " Inner Join AssoContact AC ON AC.AssoMainID = AH.AssociateTypeID And AC.AssoID = AH.pRowID And AC.pRowID = SR.CustBuyerID " & _
                        " Where SR.pRowid = '" & strContextID & "' " & _
                        " UNION " & _
                        " Select  Convert(char(10), '') As UserID, AC.pRowID As AssoContactID, AC.DisplayName +' ['+AH.DisplayName +']' As UserName, '12' As UserType, 'Vendor' As UserTypeDescr, '0' as Selected " & _
                        " From SampleRqstHdr SR " & _
                        " Inner Join AssoHeader AH on AH.AssociateTypeID = '02' And AH.pRowID = SR.VendorID " & _
                        " Inner Join AssoContact AC ON AC.AssoMainID = AH.AssociateTypeID And AC.AssoID = AH.pRowID And AC.pRowID = SR.VenMerchID " & _
                        " Where SR.pRowid = '" & strContextID & "' " & _
                        " Order by UserType, AssoContactID, UserID "

                Case "51", "52", "41" '--Purchase Order, Purchase Order Item, PO Time and Activity Calendar
                    strPOHdrRowID = ""
                    If strContextType = "52" Then
                        strSql = "Select POID From POItemHdr Where prowid = '" & strContextID & "'"
                        Dataset = CommonFxn.GetData(strSql)
                        If Dataset.Tables(0).Rows.Count > 0 Then
                            strPOHdrRowID = Dataset.Tables(0).Rows(0).Item("POID")
                        End If
                    ElseIf strContextType = "41" Then
                        strSql = "Select PoHdr.pRowID as POID, PoTna.PRowID From PoTnA " & _
                            " Inner Join POItemDtl on POItemDtl.pRowID = PoTna.POItemDtlRowId " & _
                            " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrId " & _
                            " Inner Join PoHdr on PoHdr.pRowID = POItemHdr.POID " & _
                            " Where PoTna.prowid = '" & strContextID & "'"
                        Dataset = CommonFxn.GetData(strSql)
                        If Dataset.Tables(0).Rows.Count > 0 Then
                            strPOHdrRowID = Dataset.Tables(0).Rows(0).Item("POID")
                        End If
                    Else : strPOHdrRowID = strContextID
                    End If

                    strSql = " Select ST.HeadUserID as UserID, Convert(char(10), '') As AssoContactID, ST.UserName, ST.UserType, sys.SubDescr As UserTypeDescr, '0' as Selected " & _
                       " From PoHdr  PO " & _
                       " Inner Join SubTeamHeader ST On ST.pRowID = PO.MRTeam " & _
                       " Inner Join sysData22 sys On sys.GenID='35' and sys.MainID='00' And sys.SubID=ST.UserType " & _
                       " Where PO.pRowid = '" & strPOHdrRowID & "' " & _
                       " and ST.HeadUserID <> '" & CommonFxn.User.ID & "' " & _
                                  " UNION " & _
                       " Select ST.HeadUserID as UserID, Convert(char(10), '') As AssoContactID, ST.UserName, ST.UserType, sys.SubDescr As UserTypeDescr, '0' as Selected " & _
                       " From PoHdr  PO " & _
                       " Inner Join SubTeamHeader ST On ST.pRowID = PO.QRID " & _
                       " Inner Join sysData22 sys On sys.GenID='35' and sys.MainID='00' And sys.SubID=ST.UserType " & _
                       " Where PO.pRowid = '" & strPOHdrRowID & "' " & _
                       " and ST.HeadUserID <> '" & CommonFxn.User.ID & "' " & _
                                   " UNION " & _
                       " Select ST.HeadUserID as UserID, Convert(char(10), '') As AssoContactID, ST.UserName, ST.UserType, sys.SubDescr As UserTypeDescr, '0' as Selected " & _
                       " From PoHdr  PO " & _
                       " Inner Join SubTeamHeader ST On ST.pRowID = PO.LRID " & _
                       " Inner Join sysData22 sys On sys.GenID='35' and sys.MainID='00' And sys.SubID=ST.UserType " & _
                       " Where PO.pRowid = '" & strPOHdrRowID & "' " & _
                       " and ST.HeadUserID <> '" & CommonFxn.User.ID & "' " & _
                                   " UNION " & _
                       " Select ST.HeadUserID as UserID, Convert(char(10), '') As AssoContactID, ST.UserName, ST.UserType, sys.SubDescr As UserTypeDescr, '0' as Selected " & _
                       " From PoHdr  PO " & _
                       " Inner Join SubTeamHeader ST On ST.pRowID = PO.QPAID " & _
                       " Inner Join sysData22 sys On sys.GenID='35' and sys.MainID='00' And sys.SubID=ST.UserType " & _
                       " Where PO.pRowid = '" & strPOHdrRowID & "' " & _
                       " and ST.HeadUserID <> '" & CommonFxn.User.ID & "' " & _
                       " UNION " & _
                       " Select TH.CoUserID as UserID, Convert(char(10), '') As AssoContactID, co.UserName, '06' As UserType, 'Coordinator' As UserTypeDescr, '0' as Selected " & _
                       " From PoHdr  PO " & _
                       " Inner Join TeamHdr TH On TH.pRowID = PO.TeamID " & _
                       " Inner Join UserMaster co On co.pUserID= TH.CoUserID " & _
                       " Where PO.pRowid = '" & strPOHdrRowID & "' " & _
                       " and TH.CoUserID <> '" & CommonFxn.User.ID & "' " & _
                       " UNION " & _
                       " Select  Convert(char(10), '') As UserID, AC.pRowID As AssoContactID, AC.DisplayName +' ['+AH.DisplayName +']' As UserName, '11' As UserType, 'Buyer' As UserTypeDescr, '0' as Selected " & _
                       " From PoHdr  PO " & _
                       " Inner Join AssoHeader AH on AH.AssociateTypeID = '01' And AH.pRowID = PO.CustomerID " & _
                       " Inner Join AssoContact AC ON AC.AssoMainID = AH.AssociateTypeID And AC.AssoID = AH.pRowID And AC.pRowID = PO.BuyerID " & _
                       " Where PO.pRowid = '" & strPOHdrRowID & "' " & _
                       " UNION " & _
                       " Select  Convert(char(10), '') As UserID, AC.pRowID As AssoContactID, AC.DisplayName +' ['+AH.DisplayName +']' As UserName, '12' As UserType, 'Vendor' As UserTypeDescr, '0' as Selected " & _
                       " From PoHdr PO " & _
                       " Inner Join AssoHeader AH on AH.AssociateTypeID = '02' And AH.pRowID = PO.VendorID " & _
                       " Inner Join AssoContact AC ON AC.AssoMainID = AH.AssociateTypeID And AC.AssoID = AH.pRowID And AC.pRowID = PO.MerchID " & _
                       " Where PO.pRowid = '" & strPOHdrRowID & "' " & _
                       " Order by UserType, AssoContactID, UserID  "
                Case Else
                    Exit Sub
            End Select
            Dataset = CommonFxn.GetData(strSql)
            dtAttnList = Dataset.Tables(0)
        End Sub

#End Region

#Region " Display Data "
        Public Sub DisplayComment()

            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            ' -- Comment Caption ---------------------------------------------------
            Response.Write("<tr class='GroupHead' height='22'>")
            Response.Write("<td colspan='2'>&nbsp;Comment(s)" & IIf(Trim(strContextString) = "", "", " for " & Trim(strContextString)) & "</td>")
            Response.Write("<td align='right' width='1%'>&nbsp;")
            Response.Write("<input id='btnClose' class='InputTopButton' onclick='javascript:Close()' type='button' value='Exit' style='width: 60px; height: 22px' name='btnClose'>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ----------------------------------------------------------------------

            If dtHdr.Rows.Count < 1 Then
                Response.Write("</table>")
                Exit Sub
            End If

            Dim strValue, strValue1 As String

            ' -- User Name, Date & Time --------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td class='GroupBorderLeft BorderBottom questext2 Bold'>")

            ' Star
            strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                & "/sysImages/" & IIf(dtHdr.Rows(0).Item("Visibility") > 0, "starred.gif", "starred_grey.gif")
            Response.Write("&nbsp;<img name='imgOldCommentStarred' id='imgOldCommentStarred' src='" & strValue & "' style='cursor: pointer' " _
                & " onclick='setOldCommentVisibility(" & Chr(34) & Trim(dtHdr.Rows(0).Item("pRowID")) & Chr(34) & ")' />")
            Response.Write("<input type='hidden' name='hdOldCommentStarred' id='hdOldCommentStarred' value='" & dtHdr.Rows(0).Item("Visibility") & "' />")

            ' Comment by
            Response.Write("&nbsp;" & Trim(dtHdr.Rows(0).Item("UserName")) & " wrote&nbsp;")
            If Not IsDBNull(dtHdr.Rows(0).Item("recDt")) Then
                Response.Write("on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt") & "&nbsp;")
            End If
            Response.Write("</td>")

            ' Attachment
            Response.Write("<td align='right' width='1%' class='BorderRight BorderBottom'>")
            If Trim(dtHdr.Rows(0).Item("Attachment")) <> "" Then
                If Trim(dtHdr.Rows(0).Item("FileIcon")) <> "" Then
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "images/" & Trim(dtHdr.Rows(0).Item("FileIcon"))
                Else
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/SysImages/clip.gif"
                End If
                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Output/Comment/" & Trim(dtHdr.Rows(0).Item("Attachment"))
                Response.Write("&nbsp;<img style='CURSOR: pointer' alt='View Attachment' src='" & strValue & "' onclick='window.open(" & Chr(34) & strValue1 & Chr(34) & ")'>")
            End If
            Response.Write("&nbsp;</td>")

            '  Mail & Viewers
            Response.Write("<td align='right' width='1%' class='GroupBorderRight BorderBottom'>")
            Response.Write("<input type='button' id='btnCommentMail' name='btnCommentMail' value='Mail' onclick='javascript:MailComment(" & Chr(34) & Trim(dtHdr.Rows(0).Item("pRowID")) & Chr(34) & ", " & Chr(34) & Trim(dtHdr.Rows(0).Item("EmailLogRowID")) & Chr(34) & ")' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />")
            If dtHdr.Rows(0).Item("ViewTime") > 0 Then
                Response.Write("&nbsp;<input type='button' name='btnCommentViewer' id='btnCommentViewer' value='Viewers' onclick='javascript:ShowViewers(" & Chr(34) & Trim(dtHdr.Rows(0).Item("pRowID")) & Chr(34) & ")' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' />")
            End If
            Response.Write("&nbsp;</td>")

            Response.Write("</tr>")
            ' ----------------------------------------------------------------------

            ' -- Attn --------------------------------------------------------------
            strValue = POFxn.GetCommentAttn(Trim(dtHdr.Rows(0).Item("pRowID")))
            If Trim(strValue) <> "" Then
                Response.Write("<tr>")
                Response.Write("<td colspan='3' class='GroupBorderLeft GroupBorderRight questext2 Bold'>")
                Response.Write("Attn:&nbsp;" & Trim(strValue) & "&nbsp;")
                Response.Write("</td></tr>")
            End If
            ' ----------------------------------------------------------------------

            ' -- Subject -----------------------------------------------------------
            If Trim(dtHdr.Rows(0).Item("Subject")) <> "" Then
                Response.Write("<tr>")
                Response.Write("<td colspan='3' class='GroupBorderLeft GroupBorderRight questext2'>")
                Response.Write("Subject:&nbsp;" & Trim(dtHdr.Rows(0).Item("Subject")) & "&nbsp;")
                Response.Write("</td></tr>")
            End If
            ' ----------------------------------------------------------------------

            ' -- Comment Description -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='3' class='GroupBorderLeft GroupBorderRight '>")
            Response.Write("<span class='NinePX' style='WIDTH: 100%; HEIGHT: 120px'>" & Trim(dtHdr.Rows(0).Item("CommentHTML")) & "</span>")
            Response.Write("</td></tr>")
            ' ----------------------------------------------------------------------

            Response.Write("<tr><td colspan='3' class='GroupBorderTop FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
        Public Sub DisplayCommentReply()

            ' -- Reply Caption -----------------------------------------------------
            If dtHdr.Rows.Count > 0 Then
                Response.Write("<tr class='GroupHead' height='22'>")
                Response.Write("<td colspan='3'>&nbsp;Reply to the above Comment(s)&nbsp;</td>")
                Response.Write("</tr>")
            End If
            ' ----------------------------------------------------------------------

            ' -- Subject -----------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='1%' class='GroupBorderLeft BorderRight questext2'>&nbsp;")

            ' Star
            Response.Write("&nbsp;<img name='imgNewCommentStarred' id='imgNewCommentStarred' " _
                & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                & "/sysImages/" & IIf(intVisibility > 0, "starred.gif", "starred_grey.gif") & "' style='cursor: pointer' " _
                & " onclick='setNewCommentVisibility()' />")
            Response.Write("<input type='hidden' name='hdNewCommentStarred' id='hdNewCommentStarred' value='0' />")
            Response.Write("<input type='hidden' name='hdAttnString' id='hdAttnString' value='' />")
            Response.Write("&nbsp;Subject&nbsp;</td>")

            Response.Write("<td width='99%' colspan='2' class='BorderRight questext2'>")
            Response.Write("<input type='text' id='txtNewSubject' name='txtNewSubject' value='" & Replace(Trim(strNewSubject), "'", "&#39;") & "' class='InputNoBorder questext2 Bold' style='width: 100%' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ----------------------------------------------------------------------

            ' -- Comment -----------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td colspan='3' width='100%' class='GroupBorderLeft BorderTop GroupBorderRight questext2'>")
            Response.Write("<iframe id='frameEditor' src='../HTMLEditor/Editor.html' scrolling='yes' height='220' width='100%' frameborder='0' ></iframe>")
            Response.Write("<textarea name='txtNewComment' style='display:none'>" & Replace(Trim(strNewComment), "'", "&#39;") & "</textarea>")
            Response.Write("<textarea name='txtCommentHTML' style='display:none'>" & Replace(Trim(strCommentHTML), "'", "&#39;") & "</textarea>")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ----------------------------------------------------------------------

            ' -- Attention ---------------------------------------------------------
            If InStr("61--52--51--41", strContextType) > 0 And Not IsNothing(dtAttnList) Then
                Response.Write("<tr>")
                Response.Write("<td width='1%' valign='top' class='GroupBorderLeft BorderTop BorderRight questext2'>&nbsp;Attention&nbsp;</td>")
                Response.Write("<td width='99%' colspan='2' class='BorderTop GroupBorderRight questext2'>")
                ShowAttnList()
                Response.Write("</td>")
                Response.Write("</tr>")
            End If
            ' ----------------------------------------------------------------------

        End Sub
        Private Sub ShowAttnList()

            Dim intLoopCount As Integer
            Dim strValue As String

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            For intLoopCount = 0 To dtAttnList.Rows.Count - 1
                strValue = Trim(dtAttnList.Rows(intLoopCount).Item("UserID")) & "~" & Trim(dtAttnList.Rows(intLoopCount).Item("AssoContactID"))
                If intLoopCount Mod 2 = 0 Then Response.Write("<tr>")
                Response.Write("<td width='1%' align='right' class='questext2'>")
                Response.Write(" <input type='checkbox' name='chkAttention' id='chkAttention' " _
                    & " " & IIf(InStr(strAttnString, strValue) > 0, " checked ", "") & " " _
                    & " value= '" & strValue & "'/>")
                Response.Write("</td>")
                Response.Write("<td nowrap width='9%' align='left' class='BorderBottom questext2'>")
                Response.Write("&nbsp;<a class='questext' href='javascript:SetCheckBox(document.Form1.chkAttention, " & (intLoopCount) & ")'>")
                Response.Write("" & Trim(dtAttnList.Rows(intLoopCount).Item("UserTypeDescr")) & " - " & Trim(dtAttnList.Rows(intLoopCount).Item("UserName")) & "")
                Response.Write("</a></td>")
                If intLoopCount Mod 2 = 1 Then Response.Write("</tr>")
            Next

            Response.Write("</table>")

        End Sub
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
       Public Function GetCommentMailRowID(ByVal strCommentID As String) As String
            Dim strSql, strBodyText, strCommentByOn As String
            Dim POFxn As POClass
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

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick, btnUpdateMail.ServerClick
            Dim strFile, strFileName, strFileExtn, strQry, xtr(), strNewRowID, strBodyText, strCommentByOn As String
            Dim dblFileSize As Double

            ' ============= Get Data ==================================================================
            strNewSubject = Trim(Request("txtNewSubject"))
            intVisibility = Val(Request("hdNewCommentStarred"))
            strNewComment = Trim(Request("txtNewComment"))
            strCommentHTML = Trim(Request("txtCommentHTML"))
            strAttnString = Trim(Request("hdAttnString"))

            ' -- Get File Details ------------------------------------------------
            strFile = inpfileup.PostedFile.FileName
            strFileName = "" : strFileExtn = ""
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            strFile = Trim(xtr(0))
            dblFileSize = inpfileup.PostedFile.ContentLength / 1024
            ' --------------------------------------------------------------------
            ' =========================================================================================

            ' ============= Save Data =================================================================
            ' -- Upload Comments to the Database ---------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            strNewRowID = CommonFxn.GenerateNewID("Comment")

            If Trim(strFileName) <> "" Then strFileName = strNewRowID & "." & strFileExtn
            strQry = "Insert into Comment ( pRowID, LocID, CommentID, ContextID, ContextType, " & _
                " Subject, Description, CommentHTML, AttachmentName, Attachment, AttachmentExtn, AttachmentSize, " & _
                " Visibility, recUser, recEnable, FilePathID) " & _
                " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " " & IIf(Trim(strpRowID) = "", "null", "'" & Trim(strpRowID) & "'") & ", " & _
                " '" & Trim(strContextID) & "', '" & Trim(strContextType) & "'," & _
                " '" & Trim(Replace(strNewSubject, "'", "''")) & "', " & _
                " '" & Trim(Replace(strNewComment, "'", "''")) & "', " & _
                " '" & Trim(Replace(Replace(Replace(strCommentHTML, "'", "''"), "&lt;", "<"), "&gt;", ">")) & "', " & _
                " '" & Replace(strFile, "'", "''") & "', '" & Replace(strFileName, "'", "''") & "', " & _
                " '" & Replace(strFileExtn, "'", "''") & "', " & dblFileSize & ", " & _
                " " & intVisibility & ", '" & CommonFxn.User.ID & "', 1," & IIf(Trim(CommonFxn.AlternateFilePathToken) = "", "NULL", "'" & Trim(CommonFxn.AlternateFilePathToken) & "'") & ")"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                ErrorCode2Msg("Could not update your Comments")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' -- Save Attention List ---------------------------------------------
            If Not SaveCommentAttention(strNewRowID) Then
                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                ErrorCode2Msg("Could not update Attention List")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' -- Mark Comments as Viewed by me -----------------------------------
            POFxn.MarkCommentRead(strNewRowID)
            ' --------------------------------------------------------------------

            ' -- Upload File to Server -------------------------------------------
            If Trim(strFileName) <> "" Then
                'strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "Comment\" & Trim(strFileName)

                ' following line is added in place of previous commented line to support alternate path of Output and community folder, 
                ' Added by Mohit on 24 Jun 2015 for Indian Inc
                strFile = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(CommonFxn.AlternateFilePathToken)) & "Comment\" & Trim(strFileName)
                Try
                    inpfileup.PostedFile.SaveAs(strFile)
                Catch ex As Exception
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not upload Attachment")
                    Exit Sub
                End Try
            End If
            ' --------------------------------------------------------------------

            ' -- Prepare to send Mail -------------------------------------------
            If UCase(Trim(sender.id)) = UCase("btnUpdateMail") Then
                strBodyText = POFxn.GetCommentContext(Trim(strContextType), Trim(strContextID))
                If Trim(strNewSubject) <> "" Then
                    strBodyText &= IIf(Trim(strBodyText) = "", "", vbNewLine & vbNewLine) _
                        & "Subject: " & Trim(strNewSubject)
                End If
                strBodyText &= IIf(Trim(strBodyText) = "", "", vbNewLine & vbNewLine) & Trim(strNewComment)
                'commented by NT on 11 March for format report
                'strCommentByOn = Trim(CommonFxn.User.Name) & " wrote " & " wrote on " & Format(Now(), "MMM/d/yyyy hh:mm t")
                strCommentByOn = Trim(CommonFxn.User.Name) & " wrote " & " on " & Format(Now(), "MMM/d/yyyy hh:mm tt")
                strMailRowID = POFxn.SaveCommentForEmail(strNewRowID, strBodyText, strCommentByOn, strContextString, strFileName)

                If Trim(strMailRowID) = "" Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not prepare the comment to send via mail!")
                    Exit Sub
                End If
            End If
            ' --------------------------------------------------------------------

            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ' =========================================================================================

            ErrorCode2Msg("")
            intCloseMe = 1
        End Sub
        Private Function SaveCommentAttention(ByVal strCommentID As String) As Boolean
            Dim intLoopCount As Integer
            Dim strQry, arrAttnList(), arr(), strNewAttentionRowID As String

            If Trim(strAttnString) = "" Then Return True

            arrAttnList = strAttnString.Split("|")
            For intLoopCount = 0 To arrAttnList.Length - 1
                arr = arrAttnList(intLoopCount).Split("~")
                If arr.Length < 2 Then ReDim Preserve arr(1)
                strNewAttentionRowID = CommonFxn.GenerateNewID("CommentAttention")
                strQry = " Insert into CommentAttention(pRowID, LocID, CommentID, UserID, AssoContactID, recUser) " & _
                    " Values( '" & strNewAttentionRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strCommentID & "', " & _
                    " " & IIf(Trim(arr(0)) = "", "null", "'" & Trim(arr(0)) & "'") & ", " & _
                    " " & IIf(Trim(arr(1)) = "", "null", "'" & Trim(arr(1)) & "'") & ", " & _
                    " '" & CommonFxn.User.ID & "')"

                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            Next
            Return True
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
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
            sbScript.Append(" InitJS('COMMENT', Comment, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
