Namespace BuyerEaseBH
    Partial Class UserRightJSTree
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public ds As DataSet
        Public dtOption As DataTable
        Public blnRightsChanged As Boolean

        Public strUserID, strOptionID, strFeatureID, strContactTypeName, strContactName, strAssoContactName, strUserName, strOptionName As String
        Public intAction, intUserType, intLoadUpto As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(UserRightJSTree))
            CommonFxn = Session("CommonFxn")
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            intLoadUpto = 2

            strUserID = Trim(Request("UID"))
            strOptionID = Trim(Request("OptionID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            'tvTree.Attributes.Add("onclick", "OnTreeClick(event)")
            ErrorCode2Msg()

            Me.Title = "User Right for " & strUserName

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function LoadData() As Boolean
            Dim strQry As String

            If strUserID = "" Or Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011") Then Return False

            ' == Load Data ================================================================
            ' -- Load User Header --------------------------------------------------
            strQry = "Select um.UserName, ISNULL(um.fCommunityID,'') As CommunityID, ISNULL(um.fContactID,'') As ContactID, IsAdmin, " & _
                " '' As CommunityName, Convert(int,ISNULL(ah.AssociateTypeID,'0')) As ContactType, " & _
                " ISNULL(sys.SubDescr,'') as ContactTypeName, " & _
                " ISNULL(ah.DisplayName,'') As ContactName, ISNULL(ac.DisplayName,'') As AssoContactName " & _
                " From UserMaster um " & _
                " Left Join AssoHeader ah on ah.pRowID = um.fContactID " & _
                " Left Join AssoContact ac on ac.AssoID = ah.pRowID And ac.pRowID = um.fCommunityID " & _
                " Left Join sysdata22 sys on sys.GenID='31' And sys.MainID = '10' And sys.SubID = ah.AssociateTypeID " & _
                " Where um.pUserID= '" & strUserID & "' "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count < 1 Then Return False
            ' ----------------------------------------------------------------------
            btnSave.Visible = ds.Tables(0).Rows(0).Item("IsAdmin") <> 1
            intUserType = ds.Tables(0).Rows(0).Item("ContactType")
            strContactName = ds.Tables(0).Rows(0).Item("ContactName")
            strAssoContactName = ds.Tables(0).Rows(0).Item("AssoContactName")
            strContactTypeName = ds.Tables(0).Rows(0).Item("ContactTypeName")
            strUserName = ds.Tables(0).Rows(0).Item("UserName")
            ' =============================================================================

            ' == Load Feature List =================================================
            dtOption = LoadFeatureList(intUserType, strUserID)

            ' -- Fill Tree ---------------------------------------------------------
            'If Not Page.IsPostBack Then
            '    tvTree.Nodes.Clear()
            '    tvTree.Nodes.Add(New TreeNode("Feature List", ""))
            '    tvTree.Nodes(0).SelectAction = TreeNodeSelectAction.Expand
            '    LoadFeatureTree("", tvTree.Nodes(0))
            '    tvTree.Nodes(0).Expand()
            'End If
            ' ----------------------------------------------------------------------
            ' =============================================================================

            Return True
        End Function
        Public Function LoadFeatureList(ByVal int0UserType As Integer, ByVal str0UserID As String) As DataTable
            Dim strQry, FeatureList, ModuleList As String
            Dim Dset As DataSet
            FeatureList = Trim(CommonFxn.SystemValues.Item("FeatureList"))
            ModuleList = Trim(CommonFxn.SystemValues.Item("ModuleList"))

            ' ============= Load Menu Level Options ==================================================================
            ' --- Load Root Node --------------------------------------
            strQry = " Select '' As OptionID1, '' As OptionID3, '' As OptionID2, " & _
                " 'ROOT_NODE' As ParentID1, '' As ParentID3, '' As ParentID2, " & _
                " 'Feature List' As OptionName, 0 As Selected, -1 as LevelID "
            ' ---------------------------------------------------------

            ' --- Load First level, i.e., Modules ---------------------
            strQry &= " UNION " & _
                " Select Substring(mnu.MenuID,1,6) As OptionID1, Substring(mnu.MenuID,7,3) As OptionID3, '' As OptionID2, " & _
                " Substring(mnu.ParentID,1,6) As ParentID1, Substring(mnu.ParentID,7,3) As ParentID3, '' As ParentID2, " & _
                " mnu.OptionName, 0 As Selected, 0 as LevelID " & _
                " From sysMenu mnu " & _
                " Where mnu.ParentID = '' And mnu.MenuID " & _
                " in (Select mnu1.ParentID From sysMenu mnu1 " & _
                "       Inner Join OptionTable opt on opt.OptionID = mnu1.OptionID " & _
                "       Where mnu1.ParentID = mnu.MenuID And Opt.Applicability in ('L', 'M', 'R') And Opt.FormName <> '' " & _
                "           And " & IIf(int0UserType = 2, " And opt.Priviledge in (2,3) ", IIf(int0UserType = 1, " And opt.Priviledge in (1,3) ", "1=1")) & " " & _
                "           And " & IIf(Trim(FeatureList) = "", "1=2", "opt.OptionID in (" & Trim(FeatureList) & ") ") & " " & _
                "           And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(ModuleList) & "') > 0 " & _
                "   ) "
            ' ---------------------------------------------------------

            ' --- Load Second level, i.e., Features / Forms -----------
            strQry &= " UNION " & _
                " Select Substring(mnu.OptionID,1,6) As OptionID1, Substring(mnu.OptionID,7,3) As OptionID3, '' As OptionID2, " & _
                " Substring(mnu.ParentID,1,6) As ParentID1, Substring(mnu.ParentID,7,3) As ParentID3, '' As ParentID2, " & _
                " mnu.OptionName, Selected = (Case When u.UserID is null Then 0 Else 1 End), 1 as LevelID " & _
                " From sysMenu mnu " & _
                " Inner Join OptionTable opt on opt.OptionID = mnu.OptionID " & _
                " Left Join UserRight u on u.UserID = '" & str0UserID & "' And u.OptionID = opt.OptionID And LTRIM(RTRIM(u.ExtraParam)) = '' " & _
                " Where Opt.Applicability in ('L', 'M', 'R') And Opt.FormName <> '' " & _
                "       And " & IIf(int0UserType = 2, " And opt.Priviledge in (2,3) ", IIf(int0UserType = 1, " And opt.Priviledge in (1,3) ", "1=1")) & " " & _
                "       And " & IIf(Trim(FeatureList) = "", "1=2", "opt.OptionID in (" & Trim(FeatureList) & ") ") & " " & _
                "       And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(ModuleList) & "') > 0 " & _
                " "
            ' ---------------------------------------------------------

            ' --- Load System Configuration Options -------------------
            strQry &= " UNION " & _
                " Select Substring(opt.OptionID,1,6) As OptionID1, Substring(opt.OptionID,7,3) As OptionID3, '' As OptionID2, " & _
                " Substring(opt.ParentID,1,6) As ParentID1, Substring(opt.ParentID,7,3) As ParentID3, '' As ParentID2, " & _
                " opt.OptionName, Selected = (Case When u.UserID is null Then 0 Else 1 End), " & _
                " LevelID = (Case opt.ParentID When '' Then 0 Else (Case Opt.FormName When '' Then 2 Else 1 End) End) " & _
                " From OptionTable opt " & _
                " Left Join UserRight u on u.UserID = '" & str0UserID & "' And u.OptionID = opt.OptionID And LTRIM(RTRIM(u.ExtraParam)) = '' " & _
                " Where opt.OptionID like '9%' And (opt.ParentID = '' Or Opt.FormName <> '')" & _
                "       And " & IIf(int0UserType = 2, " And opt.Priviledge in (2,3) ", IIf(int0UserType = 1, " And opt.Priviledge in (1,3) ", "1=1")) & " " & _
                "       And " & IIf(Trim(FeatureList) = "", "1=2", "opt.OptionID in (" & Trim(FeatureList) & ") ") & " " & _
                "       And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(ModuleList) & "') > 0 " & _
                " "
            ' ---------------------------------------------------------

            ' --- Load Form Level Options -----------------------------
            strQry &= " UNION " & _
                " Select ur.OptionID1, ur.OptionID3, ur.OptionID2, ur.ParentID1, ur.ParentID3, ur.ParentID2, " & _
                " ur.OptionName, Selected = (Case When u.UserID is null Then 0 Else 1 End), 2 as LevelID" & _
                " From UserRecords ur " & _
                " Inner Join OptionTable opt on Substring(opt.OptionID,1,9) = Substring(ur.OptionID1,1,6) + Substring(ur.OptionID3,1,3) " & _
                " Left Join UserRight u on u.UserID = '" & str0UserID & "' And Substring(u.OptionID,1,9) = Substring(ur.OptionID1,1,6) + Substring(ur.OptionID3,1,3) And LTRIM(RTRIM(u.ExtraParam)) = LTRIM(RTRIM(ur.OptionID2)) " & _
                " Where opt.Applicability in ('W', 'L', 'M', 'R', 'F') And (opt.FormName = '' Or ur.OptionID2 <> '') And opt.ParentID <> '' " & _
                "       And " & IIf(int0UserType = 2, " And opt.Priviledge in (2,3) ", IIf(int0UserType = 1, " And opt.Priviledge in (1,3) ", "1=1")) & " " & _
                "       And " & IIf(Trim(FeatureList) = "", "1=2", "opt.OptionID in (" & Trim(FeatureList) & ") ") & " " & _
                "       And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(ModuleList) & "') > 0 " & _
                " "
            ' ---------------------------------------------------------
            strQry &= " Order by LevelID, OptionID1, OptionID2, OptionID3 "
            Dset = CommonFxn.GetData(strQry)
            LoadFeatureList = Dset.Tables(0)
            ' ========================================================================================================
        End Function
#End Region

#Region " Fill Tree "
        Public Sub DisplayFeatureTree(Optional ByVal strOptionID As String = "", Optional ByVal intLevelID As Integer = 0)
            Dim intLoop, IsSelected As Integer
            Dim blnExpand As Boolean
            Dim drNode(), drChild() As DataRow

            drNode = dtOption.Select("Trim(OptionID1)+Trim(OptionID3)+Trim(OptionID2) = '" & strOptionID & "'")
            drChild = dtOption.Select("Trim(ParentID1)+Trim(ParentID3)+Trim(ParentID2) = '" & strOptionID & "'")
            IsSelected = drNode(0).Item("Selected")
            If IsSelected < 1 Then
                IsSelected = dtOption.Select("Trim(ParentID1)+Trim(ParentID3)+Trim(ParentID2) = '" & strOptionID & "' And Selected > 0").Length
            End If
            blnExpand = intLevelID < 1

            ' ===== Put a Node ==========================================================
            Response.Write("<tr>")
            Response.Write("<td width='1%' align='right' valign='middle'>")
            If drChild.Length > 0 Then
                Response.Write("<img style='cursor: pointer' alt='' " & _
                    " onclick='ShowTree(" & Chr(34) & "L" & intLevelID & strOptionID & Chr(34) & ")' " & _
                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/" & IIf(blnExpand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgL" & intLevelID & strOptionID & "' id='exImgL" & intLevelID & strOptionID & "' />")
            Else : Response.Write("&nbsp;")
            End If
            Response.Write("</td>")
            Response.Write("<td width='1%' align='right' valign='middle'>")
            Response.Write("<input type='checkbox' name='chkL" & intLevelID & strOptionID & "' id='chkL" & intLevelID & strOptionID & "'" & _
                " value='" & strOptionID & "' " & _
                " " & IIf(intLevelID < intLoadUpto, "", "style='visibility: hidden'") & " " & _
                " " & IIf(drNode(0).Item("Selected") > 0, "checked", "") & " />")
            Response.Write("</td>")

            Response.Write("<td colspan='5' align='left' valign='middle'>")
            Response.Write("<a class='questext " & IIf(intLevelID < 2, "Bold", "") & "' href='javascript:ShowTree(" & Chr(34) & "L" & intLevelID & strOptionID & Chr(34) & ")'>" & _
                "" & Trim(drNode(0).Item("OptionName")) & "</a>")
            Response.Write("<input type='hidden' id='hdLoaded' name='hdLoaded' value='" & IIf(intLevelID < intLoadUpto, 1, 0) & "' />")
            Response.Write("<input type='hidden' id='hdOptionID' name='hdOptionID' value='" & strOptionID & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' ===========================================================================

            If drChild.Length < 1 Or intLevelID >= intLoadUpto Then Exit Sub

            ' ===== Put Subtree =========================================================
            Response.Write("<tr id='exL" & intLevelID & strOptionID & "' name='exL" & intLevelID & strOptionID & "' " _
                & " style='display: " & IIf(blnExpand, "", "none") & "'>")
            Response.Write("<td width='2%' colspan='2' align='right' valign='top'>&nbsp;</td>")
            Response.Write("<td colspan='5'><table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            For intLoop = 0 To drChild.Length - 1
                DisplayFeatureTree(Trim(drChild(intLoop).Item("OptionID1")) & Trim(drChild(intLoop).Item("OptionID3")) & Trim(drChild(intLoop).Item("OptionID2")), intLevelID + 1)
            Next
            Response.Write("</table></td></tr>")

        End Sub
#End Region

#Region " Save Data "
        Protected Sub btnSave_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSave.ServerClick
            Dim Qry As String
            If Not blnRightsChanged Then Exit Sub

            ' -- Save DataTable to Database ------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            Qry = " Delete UserRight Where UserID='" & strUserID & "' "
            If CommonFxn.ExecuteQuery(Qry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not reset User Rights!")
                Exit Sub
            End If

            Dim node As TreeNode
            'For Each node In tvTree.CheckedNodes
            '    If node.ChildNodes.Count < 1 Then
            '        If Not InsertUserRightNode(node.Value) Then
            '            CommonFxn.ExecuteQuery("RollBack Tran")
            '            ErrorCode2Msg("Could not set User Rights!")
            '            Exit Sub
            '        End If
            '    End If
            'Next

            CommonFxn.ExecuteQuery("Commit Tran")
            '----------------------------------------------------
            LoadData()

        End Sub
        'Protected Sub tvTree_TreeNodeCheckChanged(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.TreeNodeEventArgs) Handles tvTree.TreeNodeCheckChanged
        '    blnRightsChanged = True
        'End Sub
        Private Function InsertUserRightNode(ByVal strUserRight As String) As Boolean
            Dim strParentID As String
            ' --- Check & Insert Parent Node -------------------------
            strParentID = GetUserRightParent(strUserID, strUserRight)
            If strParentID <> "~~" Then
                If Not InsertUserRightNode(strParentID) Then Return False
            End If
            ' --------------------------------------------------------

            ' --- Insert Node ----------------------------------------
            Dim strQry, arrUserRight() As String
            arrUserRight = strUserRight.Split("~")

            strQry = " Insert Into UserRight (UserID, OptionID, ExtraParam) " & _
                " values ('" & strUserID & "', '" & Trim(arrUserRight(0)) & Trim(arrUserRight(1)) & "', '" & Trim(arrUserRight(2)) & "') "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
            ' --------------------------------------------------------

            Return True
        End Function
        Public Function GetUserRightParent(ByVal str0UserID As String, ByVal strChildID As String) As String
            Dim strQry, arrChildID() As String
            Dim ds0 As DataSet

            arrChildID = strChildID.Split("~")
            If Trim(arrChildID(0)) = "" Then Return "~~"

            strQry = " Select Substring(c.ParentID1,1,6) As ParentID1, Substring(c.ParentID3,1,3) As ParentID3, lTrim(rTrim(c.ParentID2)) As ParentID2 " & _
                " From UserRecords c " & _
                " Where Substring(c.OptionID1,1,6) = '" & Trim(arrChildID(0)) & "' " & _
                "           And Substring(c.OptionID3,1,3) = '" & Trim(arrChildID(1)) & "' " & _
                "           And lTrim(rTrim(c.OptionID2)) = '" & Trim(arrChildID(2)) & "'  "
            strQry &= " And Substring(c.ParentID1,1,6) + Substring(c.ParentID3,1,3) +'|'+ lTrim(rTrim(c.ParentID2)) " & _
                " not in (Select Substring(r.OptionID,1,9) +'|'+ lTrim(rTrim(r.ExtraParam)) From UserRight r " & _
                " 		Where Substring(r.OptionID,1,9) +'|'+ lTrim(rTrim(r.ExtraParam)) = Substring(c.ParentID1,1,6) + Substring(c.ParentID3,1,3) +'|'+ lTrim(rTrim(c.ParentID2)) " & _
                " 			And r.UserID = '" & str0UserID & "' ) "
            ds0 = CommonFxn.GetData(strQry)

            If ds0.Tables(0).Rows.Count < 1 Then Return "~~"

            Return Trim(ds0.Tables(0).Rows(0).Item("ParentID1")) _
                & "~" & Trim(ds0.Tables(0).Rows(0).Item("ParentID3")) _
                & "~" & Trim(ds0.Tables(0).Rows(0).Item("ParentID2"))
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

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.UserRightJSTree,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('USERRIGHTJSTREE', UserRightJSTree, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
