Namespace BuyerEaseBH

    Partial Class CampaignNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public CampaignFxn As CampaignClass

        Public Dataset As New DataSet
        Public dtDtl As DataTable

        Public strOptionID, strCampaignID, strRemoveStatus As String
        Public intDtFormat, intMode, intCampaignMode, intOpenMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnCampaign, blnMailingList, blnCampaignLog, blnThisView As Boolean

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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            CampaignFxn = New CampaignClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))
            intCampaignMode = Val(Request("CampaignMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' --- Load User Rights -------------------------------------------------
            blnCampaign = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnMailingList = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
            blnCampaignLog = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")
            blnThisView = IIf(intCampaignMode = 2, blnCampaignLog, IIf(intCampaignMode = 1, blnMailingList, blnCampaign))
            ' ----------------------------------------------------------------------

            ' ----- Work on Paging -------------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ----------------------------------------------------------------------

            strCampaignID = Trim(Request("hdCampaignID"))
            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            dtDtl = FillData()
            btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected Campaigns?')")
            Me.Title = "Mail Campaign"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            ' --- Load Data ------------------------------------------
            Select Case intCampaignMode
                Case 1                  ' Mailing List
                    FillData = FillData01(strList)
                Case 2                  ' Sent Campaigns
                    FillData = FillData02(strList)
                Case Else               ' Mail Campaigns
                    FillData = FillData00(strList)
            End Select
            ' --------------------------------------------------------

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(FillData.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))

            ' --------------------------------------------------------

            btnRemove.Visible = blnThisView And FillData.Rows.Count > 0
        End Function
        Public Sub FillGrid()
            Select Case intCampaignMode
                Case 1                  ' Mailing List
                    FillGrid01()
                Case 2                  ' Sent Campaigns
                    FillGrid02()
                Case Else               ' Mail Campaigns
                    FillGrid00()
            End Select
        End Sub

#Region " Mail Campaigns "
        Private Function FillData00(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String

            ' --- Build Query -----------------------------------------------------------
            strSql = "Select cl.pRowID, cl.CampaignTitle, cl.Subject, cl.CampaignType, " & _
                " CampaignTypeDs = (Case CampaignType When 1 Then 'HTML' Else 'Text' End), " & _
                " ISNULL((Select Count(*) From CampaignSent sc Where sc.CampaignID = cl.pRowID),0) As CampaignSent, " & _
                " cl.recUser, ISNULL(um.UserName,'') as recUserName, cl.recDt " & _
                " From CampaignList cl " & _
                " Left Join UserMaster um on um.pUserID = cl.recUser " & _
                " Where 1=1 "

            If strList <> "" Then strSql &= " And " & strList

            ' Quick Search
            If Trim(txtSearch.Value) <> "" Then
                strValue = Trim(txtSearch.Value)
                strSql &= " And (cl.CampaignTitle like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or cl.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or cl.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or cl.Subject like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or cl.CampaignBody like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   ) "
            End If

            strSql &= "Order by cl.pRowID Desc"
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            FillData00 = Dataset.Tables(0)
        End Function
        Public Sub FillGrid00()
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeft BorderRightWhite BorderBottomWhite BorderTop'>Title</td>")
            Response.Write("<td nowrap align='center' valign='middle' colspan='2' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'>Subject</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'>Content<br />Type</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'>No. of<br />Campaigns<br />Sent</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'>Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRight BorderBottomWhite BorderTop'>User</td>")

            If btnRemove.Visible Then
                Response.Write("<TD valign=middle align=center class='silver Bold XXSmall BorderLeftWhite BorderRight BorderTop'>Select")
                If FillData.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                Response.Write("</TD>")
            End If
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            Dim j, intStartRow As Integer
            Dim strAnchorString, strValue, strValue1 As String

            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorString = "javascript:CallForm(" & Chr(34) & "CAMPAIGNENTRY" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ", " & Chr(34) & "0" & Chr(34) & ")"

                Response.Write("<tr>")

                ' Campaign Title
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("CampaignTitle")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Preview
                Response.Write("<td width='1%' align='left' valign='top' class='BorderTop XXSmall'>")
                strValue = "javascript:CallForm(" & Chr(34) & "CAMPAIGNVIEW" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ", " & Chr(34) & "0" & Chr(34) & ")"
                strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_preview.gif"
                Response.Write("<IMG style='CURSOR: pointer' alt='Preview Campaign' src='" & strValue1 & "' onclick='" & strValue & "'>")
                Response.Write("</td>")

                ' Subject
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("Subject")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Campaign Type
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("CampaignTypeDs")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Campaigns Sent
                Response.Write("<td align='center' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Format(dtDtl.Rows(j).Item("CampaignSent"), "##,##0") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Date
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recDt"), intDtFormat, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' User
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("recUserName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Remove Checkbox
                If btnRemove.Visible Then
                    Response.Write("<td align='center' valign='top' class='BorderRight BorderTop XXSmall'>")
                    Response.Write("<input type='checkbox' id='chkRemAdd' name='chkRemAdd' value='" & dtDtl.Rows(j).Item("pRowID") & "' />")
                    Response.Write("&nbsp;</td>")
                End If

                Response.Write("</tr>")

            Next

            Response.Write("<tr><td class='FourPX BorderTop' colspan='" & 7 + IIf(btnRemove.Visible, 1, 0) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
#End Region

#Region " Mailing List "
        Private Function FillData01(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String

            ' --- Build Query -----------------------------------------------------------
            strSql = "Select ml.pRowID, ml.MailingListName, ml.MailingListSource, " & _
                " ISNULL((Select Count(*) From CampaignMailingListDtl mlD Where mlD.MailingListID = ml.pRowID),0) As NoOfContacts, " & _
                " ISNULL((Select Count(*) From CampaignSent sc Where sc.MailingListID = ml.pRowID),0) As CampaignSent, " & _
                " ml.recUser, ISNULL(um.UserName,'') as recUserName, ml.recDt " & _
                " From CampaignMailingListHdr ml " & _
                " Left Join UserMaster um on um.pUserID = ml.recUser " & _
                " Where 1=1 "

            If strList <> "" Then strSql &= " And " & strList

            ' Quick Search
            If Trim(txtSearch.Value) <> "" Then
                strValue = Trim(txtSearch.Value)
                strSql &= " And (ml.MailingListName like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ml.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ml.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or ml.MailingListSource like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   ) "
            End If

            strSql &= "Order by ml.pRowID Desc"
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            FillData01 = Dataset.Tables(0)
        End Function
        Public Sub FillGrid01()
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeft BorderRightWhite BorderBottomWhite BorderTop'>Name</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'>Source</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'>No. of<br />Contacts</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'>No. of<br />Campaigns<br />Sent</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'>Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRight BorderBottomWhite BorderTop'>User</td>")

            If btnRemove.Visible Then
                Response.Write("<TD valign=middle align=center class='silver Bold XXSmall BorderLeftWhite BorderRight BorderTop'>Select")
                If FillData.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                Response.Write("</TD>")
            End If
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            Dim j, intStartRow As Integer
            Dim strAnchorString As String

            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorString = "javascript:CallForm(" & Chr(34) & "CAMPAIGNENTRY" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ")"

                Response.Write("<tr>")

                ' Mailing List Name
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("MailingListName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Mailing List Source
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("MailingListSource")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' No. of Contacts
                Response.Write("<td align='center' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Format(dtDtl.Rows(j).Item("NoOfContacts"), "##,##0") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Campaigns Sent
                Response.Write("<td align='center' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Format(dtDtl.Rows(j).Item("CampaignSent"), "##,##0") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Date
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recDt"), intDtFormat, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' User
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("recUserName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Remove Checkbox
                If btnRemove.Visible Then
                    Response.Write("<td align='center' valign='top' class='BorderRight BorderTop XXSmall'>")
                    Response.Write("<input type='checkbox' id='chkRemAdd' name='chkRemAdd' value='" & dtDtl.Rows(j).Item("pRowID") & "' />")
                    Response.Write("&nbsp;</td>")
                End If

                Response.Write("</tr>")

            Next

            Response.Write("<tr><td class='FourPX BorderTop' colspan='" & 6 + IIf(btnRemove.Visible, 1, 0) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
#End Region

#Region " Sent Campaigns "
        Private Function FillData02(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String

            ' --- Build Query -----------------------------------------------------------
            strSql = "Select sc.pRowID, sc.FromEmailID, sc.Subject, " & _
                " ISNULL(sc.CampaignID,'') As CampaignID, ISNULL(cl.CampaignTitle,'') As CampaignTitle, " & _
                " ISNULL(sc.MailingListID,'') As MailingListID, ISNULL(ml.MailingListName,'') As MailingListName, " & _
                " ISNULL((Select Count(*) From CampaignMailingListDtl mlD Where mlD.MailingListID = sc.MailingListID),0) As NoOfContacts, " & _
                " sc.SentDt, sc.SentMailCount, " & _
                " sc.recUser, ISNULL(um.UserName,'') as recUserName, sc.recDt " & _
                " From CampaignSent sc " & _
                " Left Join CampaignList cl on cl.pRowID = sc.CampaignID " & _
                " Left Join CampaignMailingListHdr ml on ml.pRowID = sc.MailingListID " & _
                " Left Join UserMaster um on um.pUserID = sc.recUser " & _
                " Where 1=1 "

            If strList <> "" Then strSql &= " And " & strList

            ' Quick Search
            If Trim(txtSearch.Value) <> "" Then
                strValue = Trim(txtSearch.Value)
                strSql &= " And (sc.FromEmailID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or sc.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or sc.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or sc.Subject like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(cl.CampaignTitle,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(cl.CampaignBody,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(ml.MailingListName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or ISNULL(um.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   ) "
            End If

            strSql &= "Order by sc.pRowID Desc"
            ' --------------------------------------------------------

            Dataset = CommonFxn.GetData(strSql)
            FillData02 = Dataset.Tables(0)
        End Function
        Public Sub FillGrid02()
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeft BorderRightWhite BorderBottomWhite BorderTop'>Sender</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'>Subject</td>")
            Response.Write("<td nowrap align='center' valign='middle' colspan='2' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'><br />Campaigns<br />Title</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'><br />Mailing<br />List</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'>No. of<br />Contacts</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'>Mail Log</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite BorderBottomWhite BorderTop'>Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRight BorderBottomWhite BorderTop'>User</td>")

            If btnRemove.Visible Then
                Response.Write("<TD valign=middle align=center class='silver Bold XXSmall BorderLeftWhite BorderRight BorderTop'>Select")
                If FillData.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick='checkAll(document.Form1.chkRemAdd, this.checked)'>")
                Response.Write("</TD>")
            End If
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            Dim j, intStartRow As Integer
            Dim strAnchorString, strValue, strValue1 As String

            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorString = "javascript:CallForm(" & Chr(34) & "CAMPAIGNENTRY" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("pRowID")) & Chr(34) & ", " & Chr(34) & "2" & Chr(34) & ")"

                Response.Write("<tr>")

                ' Sender
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("FromEmailID")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Subject
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("Subject")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Preview
                Response.Write("<td width='1%' align='left' valign='top' class='BorderTop XXSmall'>")
                If Trim(dtDtl.Rows(j).Item("CampaignID")) <> "" Then
                    strValue = "javascript:CallForm(" & Chr(34) & "CAMPAIGNVIEW" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("CampaignID")) & Chr(34) & ", " & Chr(34) & "0" & Chr(34) & ")"
                    strValue1 = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/icon_preview.gif"
                    Response.Write("<IMG style='CURSOR: pointer' alt='Preview Campaign' src='" & strValue1 & "' onclick='" & strValue & "'>")
                Else
                    Response.Write("&nbsp;")
                End If
                Response.Write("</td>")

                ' Campaign Title
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                strValue = "javascript:CallForm(" & Chr(34) & "CAMPAIGNENTRY" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("CampaignID")) & Chr(34) & ", " & Chr(34) & "0" & Chr(34) & ")"
                Response.Write("<a class='AncHomePage'  href='" & strValue & "'>" & Trim(dtDtl.Rows(j).Item("CampaignTitle")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Mailing List
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                strValue = "javascript:CallForm(" & Chr(34) & "CAMPAIGNENTRY" & Chr(34) & "," & Chr(34) & Trim(dtDtl.Rows(j).Item("MailingListID")) & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ")"
                Response.Write("<a class='AncHomePage'  href='" & strValue & "'>" & Trim(dtDtl.Rows(j).Item("MailingListName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' No. of Contacts
                Response.Write("<td align='center' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Format(dtDtl.Rows(j).Item("NoOfContacts"), "##,##0") & "</a>")
                Response.Write("&nbsp;</td>")

                ' Mail Log
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                If Not IsDBNull(dtDtl.Rows(j).Item("SentDt")) Then
                    Response.Write("<a class='questions'  href='" & strAnchorString & "'>")
                    Response.Write("" & Format(dtDtl.Rows(j).Item("SentMailCount"), "##,##0") & " mails sent on ")
                    Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("SentDt"), intDtFormat, True) & "")
                    Response.Write("</a>")
                End If
                Response.Write("&nbsp;</td>")

                ' Date
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("recDt"), intDtFormat, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' User
                Response.Write("<td align='left' valign='top' class='BorderRight BorderTop XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchorString & "'>" & Trim(dtDtl.Rows(j).Item("recUserName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Remove Checkbox
                If btnRemove.Visible Then
                    Response.Write("<td align='center' valign='top' class='BorderRight BorderTop XXSmall'>")
                    Response.Write("<input type='checkbox' id='chkRemAdd' name='chkRemAdd' value='" & dtDtl.Rows(j).Item("pRowID") & "' />")
                    Response.Write("&nbsp;</td>")
                End If

                Response.Write("</tr>")

            Next

            Response.Write("<tr><td class='FourPX BorderTop' colspan='" & 9 + IIf(btnRemove.Visible, 1, 0) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
#End Region
#End Region

#Region " Delete Data "
        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim strTemp, arrCheck() As String
            Dim i As Integer
            strTemp = Request("chkRemAdd")
            If Trim(strTemp) = "" Then Exit Sub
            arrCheck = Split(strTemp, ",")
            For i = 0 To arrCheck.Length - 1
                Select Case intCampaignMode
                    Case 1                  ' Mailing List
                        strTemp = CampaignFxn.RemoveMailingList(arrCheck(i))
                    Case 2                  ' Sent Campaigns
                        strTemp = CampaignFxn.RemoveSentCampaigns(arrCheck(i))
                    Case Else               ' Mail Campaigns
                        strTemp = CampaignFxn.RemoveCampaign(arrCheck(i))
                End Select

                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(Trim(strTemp) <> "", 0, 1) & "`" & FrontObject.removeZeros(arrCheck(i), 3)
            Next
            dtDtl = FillData()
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
            sbScript.Append(" InitJS('CAMPAIGNNAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Window Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
