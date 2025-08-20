Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class ArticleNav
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public DataSet As New DataSet
        Public dtHdr, dtDtl As New DataTable
        Public strOptionID, strRemoveStatus, sQuery, strSql, strCommunityID, strCaptionConfigPrefix, strAuditLog As String
        Public strDescrType, strParamString, strParamText, strVal, arrParamString() As String
        Public intOpenMode, intTotalPages, intSelectedPage, intPageSize, intLoadUserSelection, intDtFormat As Integer
        Public blnShowCommercialInfo, blnRefresh As Boolean
        Public blnAdd, blnView, blnEdit, blnHold, blnApprove, blnDelete, blnClose, blnCancel As Boolean

        Public strMainID As String
        Public iPageType As Integer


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
            Ajax.Utility.RegisterTypeForAjax(GetType(ArticleNav))
            CommonFxn = Session("CommonFxn")
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))
            strMainID = Trim(Request("MainID"))
            iPageType = IIf(strOptionID = "301039000", 0, 1)

            strParamString = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strParamText = FrontObject.FixURL(Trim(Request("ParamText")))

            If Not Page.IsPostBack Then txtSearch.Value = FrontObject.FixURL(Trim(Request("QuickSearchValue")))
            intLoadUserSelection = Val(Request("LoadUserSelection"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If


            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnShowCommercialInfo = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
                Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")


            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------


            '-- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("POMATALL", strParamText)

            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            '--------------------------------------------------------------

            'Set Caption Configuration
            strDescrType = Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strMainID & "~01"))
            'Set Caption Configuration

            If Not Page.IsPostBack Then
                BtnSearchGo_ServerClick(sender, e)
            End If



            'Load Data ---------------------By Deepak
            If Not LoadData() Then Exit Sub
            'Load Data ---------------------By Deepak

            ErrorCode2Msg()

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            ' --------------------------------------------------------------
            BuildClientSideScript()
            BuildDocMenu()
            ' --------------------------------------------------------------
        End Sub
#End Region

#Region "Check Mode"
        Protected Sub CheckMode()
            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnView = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016")
            blnHold = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018") 'Hold
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020") 'Approve
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") 'Delete
            blnClose = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024") 'Close
            blnCancel = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "024") 'Cancel
        End Sub
        Private Sub BuildDocMenu()
            Dim c1MenuItem As New C1MenuItem
            mnuPOOptions.Items.Clear()
            If blnAdd Then
                c1MenuItem = FrontObject.CreateC1MenuItem(98, "Add New", "javascript:jsCallMasterForm(" & Chr(34) & "ARTICLE_ENTRY" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & strMainID & Chr(34) & ",0)")
                mnuPOOptions.Items.Add(c1MenuItem) : mnuPOOptions.Items(mnuPOOptions.Items.Count - 1).DisplayVisible = blnAdd
                mnuPOOptions.Items.Add(c1MenuItem)
            End If

            ' --- Build Menu --------------------------------------------------------------
            c1MenuItem = FrontObject.CreateC1MenuItem(100, "Bulk Update", "")
            mnuPOOptions.Items.Add(c1MenuItem)
            If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 1, "Ready", "javascript:BulkAction(20,'READY') ")
            If blnApprove Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 2, "Approve", "javascript:BulkAction(70,'APPROVE') ")
            If blnEdit Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 2, "Cancel", "javascript:BulkAction(50,'CANCEL') ")
            If blnClose Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 3, "Close", "javascript:BulkAction(65,'CLOSE') ")
            If blnDelete Then FrontObject.CreateChildC1MenuItem(c1MenuItem, 201 + 4, "Delete", "javascript:BulkAction(93,'DELETE') ")

        End Sub
#End Region

#Region "Load Data"
        Public Function LoadData() As Boolean
            Dim strValue As String = ""
            If iPageType < 1 Then
                sQuery = "Select ROW_NUMBER() OVER(Order By AIH.pRowID Desc)  AS RowNumber,AIH.pRowID,AIH.LocID,Isnull(AIH.IIVArticleNo,'') As IIVArticleNo,Isnull(AIH.NameOfRep,'') As NameOfRep, "
                sQuery &= "Isnull(AIH.ArticleSrNo,0) As ArticleSrNo,Isnull(AIH.CompanyID,'') As CompanyID,AIH.AssoType,AIH.AssoHdrID,Isnull(AIH.AssoContactID,'') As AssoContactID, "
                sQuery &= "AIH.ArticleDate,AIH.Purpose,AIH.IsReturnable,AIH.Status,Isnull(AIH.CancelID,'') As CancelID,Isnull(AIH.CancelReason,'') As CancelReason, "
                sQuery &= "Isnull(AIH.Remarks,'') As Remarks,AIH.recDirty,AIH.recEnable,AIH.recUser,AIH.recdt,AIH.recAddUser,AIH.recAdddt,Isnull(Asso.DisplayName,'') As AssoHdrDS, "
                sQuery &= "Isnull(AssoContact.DisplayName,'') As AssoContactDS,Isnull(Co.DisplayName,'') As CompanyDS,ISNULL(Addum.UserName,'') As recAddUserName, ISNULL(um.UserName,'') As recUserName "
                sQuery &= "from ArticleIssueHdr AIH "
                sQuery &= "Left Join UserMaster um On um.pUserID = AIH.recUser "
                sQuery &= "Left Join UserMaster Addum On Addum.pUserID = AIH.recAddUser "
                sQuery &= "Left JOIN AssoHeader Co On Co.pRowID = AIH.CompanyID "
                sQuery &= "Left JOIN AssoHeader Asso On Asso.pRowID = AIH.AssoHdrID  "
                sQuery &= "Left JOIN AssoContact Assocontact On Assocontact.pRowID = Isnull(AIH.AssoContactID,'') "
                sQuery &= "Where AIH.recEnable=1 "
            Else
                sQuery = "Select ROW_NUMBER() OVER(Order By AIH.pRowID Desc)  AS RowNumber,AIH.pRowID,AIH.LocID,Isnull(AIH.IIVArticleNo,'') As IIVArticleNo,Isnull(AIH.NameOfRep,'') As NameOfRep, "
                sQuery &= "Isnull(AIH.ArticleSrNo,0) As ArticleSrNo,Isnull(AIH.CompanyID,'') As CompanyID,AIH.AssoType,AIH.AssoHdrID,Isnull(AIH.AssoContactID,'') As AssoContactID, "
                sQuery &= "AIH.ArticleDate,AIH.Purpose,AIH.ArticleIssueHdrID,AIH.Status,Isnull(AIH.CancelID,'') As CancelID,Isnull(AIH.CancelReason,'') As CancelReason, "
                sQuery &= "Isnull(AIH.Remarks,'') As Remarks,AIH.recDirty,AIH.recEnable,AIH.recUser,AIH.recdt,AIH.recAddUser,AIH.recAdddt,Isnull(Asso.DisplayName,'') As AssoHdrDS, "
                sQuery &= "Isnull(AssoContact.DisplayName,'') As AssoContactDS,Isnull(Co.DisplayName,'') As CompanyDS,ISNULL(Addum.UserName,'') As recAddUserName, "
                sQuery &= "ISNULL(um.UserName,'') As recUserName,Isnull(AISSUE.IIVArticleNo,'') As ArticleIssueHdrDS,'' As IsReturnable "
                sQuery &= "from ArticleReceiveHdr AIH  "
                sQuery &= "Inner Join ArticleIssueHdr AISSUE On AISSUE.pRowID = AIH.ArticleIssueHdrID  "
                sQuery &= "Left Join UserMaster um On um.pUserID = AIH.recUser  "
                sQuery &= "Left Join UserMaster Addum On Addum.pUserID = AIH.recAddUser  "
                sQuery &= "Left JOIN AssoHeader Co On Co.pRowID = AIH.CompanyID  "
                sQuery &= "Left JOIN AssoHeader Asso On Asso.pRowID = AIH.AssoHdrID  "
                sQuery &= "Left JOIN AssoContact Assocontact On Assocontact.pRowID = Isnull(AIH.AssoContactID,'') "
                sQuery &= "Where AIH.recEnable=1 "
            End If
            

            ' -- Quick Search ----------------------------------------
            If Trim(txtSearch.Value) <> "" Or (Trim(arrParamString(46)) <> "" And Val(arrParamString(30)) = 0) Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                sQuery &= " And (AIH.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                  " Or AIH.IIVArticleNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                  " Or Isnull(Co.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                  " Or Isnull(Asso.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                  " Or Isnull(AssoContact.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                  " ) "
            End If
            ' -- Quick Search ----------------------------------------

            'Company Search
            If Trim(arrParamString(23)) <> "" Then strSql &= " And AIH.CompanyID = '" & Trim(arrParamString(23)) & "' "

            'Period Start
            If Trim(arrParamString(2)) <> "" Or Trim(arrParamString(3)) <> "" Then
                Select Case Val(arrParamString(24))
                    Case 1, 2, 99, 98
                        strValue = IIf(Val(arrParamString(24)) = 1, "AIH.ArticleDate", IIf(Val(arrParamString(24)) = 98, "AIH.recDt", "AIH.recAddDt"))
                        sQuery &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                           " And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "
                End Select
            End If
            'Period End


            'Status Start
            If Not arrParamString(25) Is Nothing Then
                Select Case Val(arrParamString(25))
                    Case 1, 20, 18, 50, 65, 70, 80, 85
                        strValue = IIf(Val(arrParamString(25)) = 1, "00", arrParamString(25))
                        sQuery &= " And AIH.Status='" & strValue & "' "
                End Select
            End If

            'Status End

            If Not arrParamString(26) Is Nothing Then
                Select Case Val(arrParamString(26))
                    Case 1, 2
                        strValue = arrParamString(26)
                        sQuery &= " And AIH.AssoType='" & strValue & "' "
                End Select
            End If

            If Not arrParamString(27) Is Nothing Then
                Select Case Trim(arrParamString(27))
                    Case "G", "D"
                        strValue = Trim(arrParamString(27))
                        sQuery &= " And AIH.Purpose='" & strValue & "' "
                End Select
            End If

            'Allocation No Search
            If Trim(arrParamString(47)) <> "" Then
                strValue = Trim(arrParamString(47))
                sQuery &= " And (AIH.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or AIH.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                    " Or AIH.IIVArticleNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            'Allocation No Search

            sQuery &= FrontObject.GetMultiSelectionHelp("AIH.AssoHdrID ", Trim(arrParamString(81)))
            sQuery &= FrontObject.GetMultiSelectionHelp("AIH.AssoHdrID ", Trim(arrParamString(82)))
            sQuery &= FrontObject.GetMultiSelectionHelp("AIH.AssoContactID ", Trim(arrParamString(83)))
            sQuery &= FrontObject.GetMultiSelectionHelp("AIH.AssoContactID ", Trim(arrParamString(84)))


            'Paging Area Start==By Deepak
            sQuery = " WITH ROW_TABLE AS (" & sQuery & ") " & _
               "   SELECT *, (SELECT COUNT(*) FROM ROW_TABLE) As TotalRecords " & _
               "   FROM ROW_TABLE " & _
               "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
               "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
               "   ORDER BY RowNumber  "
            'Paging Area End==By Deepak




            sQuery &= "          " & Chr(253) & "            "

            If iPageType < 1 Then
                sQuery &= "Select AID.pRowID,AID.ArticleIssueHdrID,AID.SampleRqstHdrID,Isnull(AID.SizeID,'') As SizeID,Isnull(AID.ColorID,'') As ColorID,AID.ItemID,Isnull(AID.Qty,0) As Qty,AID.recEnable,AID.recDirty,"
                sQuery &= "Left(ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))) as Item_Code, "
                sQuery &= "Itm.IntroCode As Item_Ref_No, LTRIM(RTRIM(Itm.ItemDescr)) As Item_Description, "
                sQuery &= "isnull(GenMst.NumVal1,0) As NumVal1, isnull(GenMst.NumVal2,0) As NumVal2,isnull(GenMst.NumVal3,0) As NumVal3, "
                sQuery &= "Isnull(SRH.pRowiD,'') As SampleRqstHdrDS,Isnull(Color.MainDescr,'') As ColorDS "
                sQuery &= "from ArticleIssueDtl AID "
                sQuery &= "Inner Join ArticleIssueHdr AIH on AIH.pRowID=AID.ArticleIssueHdrID "
                sQuery &= "Inner Join ItemMst Itm on Itm.pRowID=AID.ItemID "
                sQuery &= "Left Join GenMst on GenMst.pGenRowID = Itm.ProdID And GenID = '035'  "
                sQuery &= "Left Join SampleRqstHdr SRH on SRH.pRowID=AID.SampleRqstHdrID "
                sQuery &= "Left Join GenMst Color On Color.pGenRowID=AID.ColorID And Color.GenID='010' "
                sQuery &= "Where AID.RecEnable=1 And AID.RecEnable=1 "
            Else
                sQuery &= "Select AID.pRowID,AID.ArticleReceiveHdrID As ArticleIssueHdrID,AID.SampleRqstHdrID,Isnull(AID.SizeID,'') As SizeID,Isnull(AID.ColorID,'') As ColorID,AID.ItemID,Isnull(AID.Qty,0) As Qty,AID.recEnable,AID.recDirty,"
                sQuery &= "Left(ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))) as Item_Code, "
                sQuery &= "Itm.IntroCode As Item_Ref_No, LTRIM(RTRIM(Itm.ItemDescr)) As Item_Description, "
                sQuery &= "isnull(GenMst.NumVal1,0) As NumVal1, isnull(GenMst.NumVal2,0) As NumVal2,isnull(GenMst.NumVal3,0) As NumVal3, "
                sQuery &= "Isnull(SRH.pRowiD,'') As SampleRqstHdrDS,Isnull(Color.MainDescr,'') As ColorDS "
                sQuery &= "from ArticleReceiveDtl AID "
                sQuery &= "Inner Join ArticleReceiveHdr AIH on AIH.pRowID=AID.ArticleReceiveHdrID "
                sQuery &= "Inner Join ItemMst Itm on Itm.pRowID=AID.ItemID "
                sQuery &= "Left Join GenMst on GenMst.pGenRowID = Itm.ProdID And GenID = '035'  "
                sQuery &= "Left Join SampleRqstHdr SRH on SRH.pRowID=AID.SampleRqstHdrID "
                sQuery &= "Left Join GenMst Color On Color.pGenRowID=AID.ColorID And Color.GenID='010' "
                sQuery &= "Where AID.RecEnable=1 And AID.RecEnable=1 "
            End If
            

     

            'Allocation No Search
            If Trim(arrParamString(52)) <> "" Then
                strValue = Trim(arrParamString(52))
                sQuery &= " And (Isnull(Left(Itm.ItemNo,2) + Convert(varchar,Convert(int,Substring(Itm.ItemNo,3,8))),'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or Itm.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or Isnull(LTRIM(RTRIM(Itm.ItemDescr)),'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " ) "
            End If
            'Allocation No Search
            DataSet = CommonFxn.GetData(sQuery)
            If DataSet.Tables.Count < 1 Then Return False
            dtHdr = DataSet.Tables(0)
            dtDtl = DataSet.Tables(1)
            CheckMode()

            ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If DataSet.Tables.Count > 0 Then If DataSet.Tables(0).Rows.Count > 0 Then intTotalPages = Val(DataSet.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --- Compute Total Number of Pages Start----------------------By Deepak 01 Oct,14

            Return True
        End Function
#End Region

#Region "Display HTML"
        Public Sub FillGridList()
            Dim strValue, strValue2, strAnchor, sRowID, strToolTip As String
            If IsNothing(dtHdr) Then Exit Sub
            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            'Header Part Start
            Response.Write("<tr height='22'>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='11'>Article Detail</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' colspan='4'>Item Detail</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver' rowspan='1' colspan='1'>Select</td>")
            Response.Write("</tr>")

            Response.Write("<tr height='22'>")
            Response.Write("<td align='center' valign='middle' colspan='3' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Article Status&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strMainID & "~" & strMainID)) & "&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strMainID & "~01")) & "&nbsp;</td>")

            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Company&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strMainID & "~02")) & "&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Associate&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strMainID & "~03")) & "&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strMainID & "~26")) & "&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strMainID & "~31")) & "&nbsp;</td>")


            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Seq No&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Item No&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Item Descr&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' colspan='1' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall BorderTopSilver'>&nbsp;Qty&nbsp;</td>")
            Response.Write("<td nowrap align='center' width='2%' rowspan='1' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderBottomWhite BorderTopSilver BorderRightSilver'>")
            Response.Write("<input type='checkbox' name='chkSelectAll' id='chkSelectAll' value='1'  onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
            Response.Write("</td>")
            Response.Write("</tr>")
            'Header Part End
            strAnchor = ""
            Dim iCheckbox As Integer = 0
            For iRow = 0 To dtHdr.Rows.Count - 1
                sRowID = Trim(dtHdr.Rows(iRow).Item("pRowID"))
                strAnchor = "javascript:jsCallMasterForm(" & Chr(34) & "ARTICLE_ENTRY" & Chr(34) & "," & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & strMainID & Chr(34) & ",1," & Chr(34) & sRowID & Chr(34) & ");"
                Response.Write("<tr  height='22'>")
                strValue = FrontObject.CommonStatus(Val(dtHdr.Rows(iRow).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Icon)
                strValue2 = FrontObject.CommonStatus(Val(dtHdr.Rows(iRow).Item("Status")), BuyerEaseBH.FrontCommon.StatusType.Caption)
                Response.Write("<td nowrap  align='center' valign='top' class='BorderLeftSilver BorderTopSilver XXSmall' colspan='3'>")
                Response.Write("<img src='" & strValue & "' title='" & strValue2 & "' alt='" & strValue2 & "' />")
                Response.Write("</td>")


                ' ------ Build Tooltip Text --------------------------------------------------
                strToolTip = ""
                ' ------ Build Tooltip Text --------------------------------------------------


                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtHdr.Rows(iRow).Item("IIVArticleNo")) & "</a>")
                Response.Write("&nbsp;</td>")


                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(iRow).Item("ArticleDate")) & "</a>")
                Response.Write("&nbsp;</td>")


                Response.Write("<td style='word-wrap: break-word' " & strToolTip & " align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtHdr.Rows(iRow).Item("CompanyDS")) & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' " & strToolTip & " align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & IIf(Val(dtHdr.Rows(iRow).Item("AssoType")) = 2, "Vendor", "Customer") & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' " & strToolTip & " align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtHdr.Rows(iRow).Item("AssoHdrDS")) & "</a>")
                Response.Write("&nbsp;</td>")


                Response.Write("<td style='word-wrap: break-word' " & strToolTip & " align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & IIf(Trim(dtHdr.Rows(iRow).Item("Purpose")) = "G", "General", "Development") & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' " & strToolTip & " align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & strAnchor & "'>" & Trim(dtHdr.Rows(iRow).Item("NameOfRep")) & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' " & strToolTip & " align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                If iPageType < 1 Then
                    Response.Write("<a class='questions'  href='" & strAnchor & "'>" & IIf(Val(dtHdr.Rows(iRow).Item("IsReturnable")) > 0, "Yes", "No") & "</a>")
                Else
                    Response.Write("<a class='questions'  href=javascript:jsCallMasterForm(" & Chr(34) & "ARTICLE_ENTRY" & Chr(34) & ",'301039000','39',1," & Chr(34) & Trim(dtHdr.Rows(iRow).Item("ArticleIssueHdrID")) & Chr(34) & ") >" & Trim(dtHdr.Rows(iRow).Item("ArticleIssueHdrDS")) & "</a>")
                End If

                Response.Write("&nbsp;</td>")

                'Po Detail
                Dim dr() As DataRow
                dr = dtDtl.Select("ArticleIssueHdrID='" & sRowID & "'")
                If dr.Length > 0 Then
                    For R = 0 To dr.Length - 1
                        If R > 0 Then
                            If R > 1 Then Response.Write("<td style='word-wrap: break-word' " & strToolTip & " align='center' valign='top' class='BorderLeft BorderRight BorderTopSilver XXSmall'></td>")
                            Response.Write("</tr>")
                            Response.Write("<tr>")
                            Response.Write("<td style='word-wrap: break-word' " & strToolTip & " colspan='3' align='center' valign='top' class='BorderLeft XXSmall'></td>")
                            For N = 0 To 7
                                Response.Write("<td style='word-wrap: break-word' " & strToolTip & " colspan='1' align='center' valign='top' class='BorderLeft XXSmall'></td>")
                            Next


                        End If
                        Response.Write("<td style='word-wrap: break-word' " & strToolTip & " colspan='1' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'><a class='questions'  href='" & strAnchor & "'>" & (R + 1) & "</a></td>")
                        Response.Write("<td style='word-wrap: break-word' " & strToolTip & " colspan='1' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'><a class='questions'  href='" & strAnchor & "'>" & dr(R).Item("Item_Code") & "</a></td>")
                        Response.Write("<td style='word-wrap: break-word' " & strToolTip & " colspan='1' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'><a class='questions'  href='" & strAnchor & "'>" & dr(R).Item("Item_Description") & "</a></td>")
                        Response.Write("<td style='word-wrap: break-word' " & strToolTip & " colspan='1' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'><a class='questions'  href='" & strAnchor & "'>" & Val(dr(R).Item("Qty")) & "</a></td>")

                        If R = 0 And dr.Length > 1 Then
                            Response.Write("<td style='word-wrap: break-word' " & strToolTip & " align='center' valign='top' class='BorderLeft BorderRight BorderTopSilver XXSmall'>")
                            strValue = Trim(dtHdr.Rows(iRow).Item("pRowID")) & "|" & Trim(dtHdr.Rows(iRow).Item("Status")) & ""
                            Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                            Response.Write("</td>")
                        End If

                    Next
                Else
                    Response.Write("<td style='word-wrap: break-word' " & strToolTip & " colspan='4' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'></td>")
                End If



                'Po Detail

                Response.Write("<td style='word-wrap: break-word' " & strToolTip & " align='center' valign='top' class='BorderRight BorderLeft " & IIf(dr.Length < 2, "BorderTopSilver", "") & " XXSmall'>")
                If dr.Length < 2 Then
                    strValue = Trim(dtHdr.Rows(iRow).Item("pRowID")) & "|" & Trim(dtHdr.Rows(iRow).Item("Status")) & ""
                    Response.Write("<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & Replace(Replace(strValue, ",", "~"), "'", "&#039;") & "' />")
                End If
                iCheckbox += 1
                Response.Write("</td>")

                Response.Write("</tr>")
            Next
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("<tr><td align='center' colspan='16' valign='top' class='BorderBottomSilver'></td></tr>")
            Response.Write("</table>")
        End Sub

        Private Sub DisplayDetail(ByVal sPOMatAllHdrID As String, ByVal iRowNo As Integer, ByVal sAnchorString As String, ByVal iStatus As Integer)
            Dim dr() As DataRow
            Dim blnItemSet, blnItem As Boolean
            Dim sPOMRPID, sItemID As String
            sPOMRPID = "" : sItemID = ""
            Dim iCount, iMatStatus As Integer
            dr = dtDtl.Select("POMatAllocationHdrID='" & sPOMatAllHdrID & "' " & If(iStatus = 70 Or iStatus = 80 Or iStatus = 85, "And MatStatus>0", "") & " ")

            If dr.Length < 1 Then
                For B = 0 To 7
                    Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>&nbsp;</td>")
                Next
            End If


            For R = 0 To dr.Length - 1
                If sPOMRPID <> Trim(dr(R).Item("POMRPID")) Then
                    blnItemSet = True
                Else
                    blnItemSet = False
                End If

                If sItemID <> Trim(dr(R).Item("D_ItemID")) Or sPOMRPID <> Trim(dr(R).Item("POMRPID")) Then blnItem = True Else blnItem = False
                If blnItem Then iCount = 1 Else iCount += 1



                sPOMRPID = Trim(dr(R).Item("POMRPID"))
                sItemID = Trim(dr(R).Item("D_ItemID"))

                If R > 0 Then
                    Response.Write("</tr>")
                    Response.Write("<tr  height='22'>")

                    For B = 0 To 5
                        Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft XXSmall'>&nbsp;</td>")
                    Next

                End If

                'Item Detail


                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & IIf(blnItem, Trim(dr(R).Item("I_ItemNo")), "") & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & IIf(blnItem, Val(dr(R).Item("D_OrderQty")), "") & "</a>")
                Response.Write("&nbsp;</td>")

                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & IIf(blnItemSet, Trim(dr(R).Item("POMRPID")), "") & "</a>")
                Response.Write("&nbsp;</td>")
                'Item Detail

                'Material Detail
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & Val(iCount) & ".</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td style='word-wrap: break-word' align='left' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & Trim(dr(R).Item("Mat_Descr")) & "</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & Val(dr(R).Item("MatReqQty")) & "</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions'  href='" & sAnchorString & "'>" & Val(dr(R).Item("MatAllocateQty")) & "</a>")
                Response.Write("&nbsp;</td>")
                iMatStatus = Val(dr(R).Item("MatStatus"))
                Response.Write("<td style='word-wrap: break-word' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<span class='ErrorMessage'  href='" & sAnchorString & "'>" & IIf(iMatStatus = 1, "Allocated", IIf(iMatStatus = 2, "Released", IIf(iMatStatus = 3, "Deallocated", IIf(iStatus = 70 Or iStatus = 80 Or iStatus = 85, "Not Allocate", "Pending")))) & "</span>")
                Response.Write("&nbsp;</td>")
                'Material Detail

            Next



        End Sub
#End Region

#Region "Button Event"
        Private Sub btnRefresh_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnRefresh.ServerClick
            blnRefresh = True
        End Sub

        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick

        End Sub
#End Region

#Region "Bulk Update Work"
        Protected Sub btnBulkUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction As Int16
            Dim arrCheck(), arrChk() As String
            Dim blnSuccess As Boolean

            iAction = (Request("hdBulkActionType"))
            'If iAction < 1 Then Exit Sub
            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                If iAction = 70 And Val(arrChk(1)) <> 20 Then Continue For
                If iAction = 20 And Val(arrChk(1)) <> 0 Then Continue For
                If iAction = 65 And Val(arrChk(1)) <> 70 Then Continue For


                blnSuccess = CommonFxn.ExecuteQuery("Begin Tran") >= 0
                If iAction = 93 Then
                    If blnSuccess And Val(arrChk(1)) = 0 Then
                        If blnSuccess Then blnSuccess = BulkDelete(iAction, arrChk(0), arrChk(1))
                    Else
                        blnSuccess = False

                    End If
                Else
                    If blnSuccess Then blnSuccess = BulkUpdate(iAction, arrChk(0), arrChk(1))
                End If

                If blnSuccess Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else : CommonFxn.ExecuteQuery("Rollback Tran")
                End If

                strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                    & IIf(blnSuccess, 1, 0) & "`" & arrChk(0)
            Next

            If Not LoadData() Then Exit Sub
        End Sub
        Public Function BulkUpdate(ByVal sNewtatus As String, ByVal sArt_HdrID As String, ByVal sOldStatus As String) As Boolean

            If iPageType < 1 Then
                strSql = " Update ArticleIssueHdr Set Status = '" & sNewtatus & "', "
                strSql &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                   " Where pRowID = '" & sArt_HdrID & "' "
            Else
                strSql = " Update ArticleReceiveHdr Set Status = '" & sNewtatus & "', "
                strSql &= " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                   " Where pRowID = '" & sArt_HdrID & "' "
            End If
          

            If CommonFxn.ExecuteQuery(strSql) < 0 Then
                ErrorCode2Msg("Can not Set Status!")
                Return False
            End If


            Return True
        End Function

        Public Function BulkDelete(ByVal sNewtatus As String, ByVal sArt_HdrID As String, ByVal sOldStatus As String) As Boolean


            If iPageType < 1 Then
                sQuery = "Delete From  ArticleIssueDtl  Where ArticleIssueHdrID='" & sArt_HdrID & "'"
                If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Delete Article Details!!")
                    Return False
                End If
                sQuery = "Delete From  ArticleIssueHdr  Where pRowID='" & sArt_HdrID & "'"
                If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Delete Article Header!!")
                    Return False
                End If

            Else
                sQuery = "Delete From  ArticleReceiveDtl  Where ArticleReceiveHdrID='" & sArt_HdrID & "'"
                If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Delete Article Details!!")
                    Return False
                End If
                sQuery = "Delete From  ArticleReceiveHdr  Where pRowID='" & sArt_HdrID & "'"
                If CommonFxn.ExecuteQuery(sQuery) < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Delete Article Header!!")
                    Return False
                End If

            End If



            Return True
        End Function
#End Region

#Region "Common Function"
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            'lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            'lblErrorMsg.Text = Trim(str0ErrCode)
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
            sbScript.Append(" InitJS('ArticleNav', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Window Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------


            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("   var objFrame =  GetObjectByID('ifrBody');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------


            '---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("       iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if (iAction == 101) " & vbNewLine)
            sbScript.Append("           oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       else " & vbNewLine)
            sbScript.Append("           oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Record.'); return; }" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)

            sbScript.Append("   if(iAction == 101) {    // Generate TnA Bulk" & vbNewLine)
            sbScript.Append("       jsC1Window_Show(jRootPath + '/PO/POWizardPrompt.aspx?OptionID=" & strOptionID & "&EntryMode=55&StatusID='+iAction+'" & _
                                    "&ReturnField=hdBulkUpdateAddParam&PostActionButton=" & btnBulkUpdate.ClientID & "', 'Genarate T n A...', 1, false, false, 360, 300);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else if(iAction == 50) {   // Get Cancellation Reason" & vbNewLine)
            sbScript.Append("       jsC1Window_Show(jRootPath + '/Helps/CancellationReason.aspx?GenId=345&OptionID=" & strOptionID & "&CancelID=&CancelDs=" & _
                                    "&ReturnField=hdBulkUpdateAddParam&PostActionButton=" & btnBulkUpdate.ClientID & "', 'Specify Cancellation Reason...', 1, false, false, 360, 250);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {                      // - Hold; Close; Approve; Rework; Update CBM..." & vbNewLine)
            sbScript.Append("       if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)
            sbScript.Append("       SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------



            sbScript.Append(" </script> " & vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region
    End Class
End Namespace
