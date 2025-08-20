Namespace BuyerEaseBH
    Partial Class UserRightTvw
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public ds As DataSet
        Public dtOption As DataTable
        Public blnRightsChanged As Boolean

        Public strUserID, strOptionID, strFeatureID, strContactTypeName, strContactName, strAssoContactName, strUserName, strOptionName As String
        Public intAction, intUserType As Integer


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
            strUserID = Trim(Request("UID"))
            strOptionID = Trim(Request("OptionID"))

            CommonFxn = Session("CommonFxn")

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            tvTree.Attributes.Add("onclick", "OnTreeClick(event)")
            ErrorCode2Msg()
            Me.Title = "User Right for" & strUserName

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
            Dim dt1, dt2, dt3 As Date
            dt1 = Now()
            ' == Load Feature List =================================================
            dtOption = CommonFxn.User.LoadFeatureList(intUserType, strUserID)

            dt2 = Now()
            ' -- Fill Tree ---------------------------------------------------------
            If Not Page.IsPostBack Then
                tvTree.Nodes.Clear()
                tvTree.Nodes.Add(New TreeNode("Feature List", ""))
                tvTree.Nodes(0).SelectAction = TreeNodeSelectAction.Expand
                LoadFeatureTree("", tvTree.Nodes(0))
                tvTree.Nodes(0).Expand()
            End If
            ' ----------------------------------------------------------------------
            ' =============================================================================
            dt3 = Now()

            Dim strTime As String
            strTime = DateDiff(DateInterval.Second, dt1, dt2) & " " & DateDiff(DateInterval.Second, dt2, dt3)
            Return True
        End Function
#End Region

#Region " Fill Tree "
        Private Function LoadFeatureTree(ByVal strParentID As String, ByVal objParentNode As TreeNode) As Integer
            Dim xIndex, i, IsSelected As Integer
            Dim strText, strValue As String
            Dim dr() As DataRow
            xIndex = 0
            dr = dtOption.Select("Trim(ParentID1)+Trim(ParentID3)+Trim(ParentID2) = '" & strParentID & "'")
            For i = 0 To dr.Length - 1
                strText = Replace(dr(i).Item("OptionName"), "&", "")
                strValue = Trim(dr(i).Item("OptionID1")) & "~" & Trim(dr(i).Item("OptionID3")) & "~" & Trim(dr(i).Item("OptionID2"))
                objParentNode.ChildNodes.Add(New TreeNode(strText, strValue))
                IsSelected = dr(i).Item("Selected")
                If IsSelected < 1 Then
                    IsSelected = dtOption.Select("Trim(ParentID1)+Trim(ParentID3)+Trim(ParentID2) = '" & Trim(dr(i).Item("OptionID1")) & Trim(dr(i).Item("OptionID3")) & Trim(dr(i).Item("OptionID2")) & "' And Selected > 0").Length
                End If
                objParentNode.ChildNodes(i).Checked = IsSelected > 0

                objParentNode.ChildNodes(i).SelectAction = TreeNodeSelectAction.Expand
                xIndex = LoadFeatureTree(Trim(dr(i).Item("OptionID1")) & Trim(dr(i).Item("OptionID3")) & Trim(dr(i).Item("OptionID2")), objParentNode.ChildNodes(i))

                If Trim(strParentID) = "" And IsSelected > 0 Then
                    objParentNode.ChildNodes(i).Expand()
                Else
                    objParentNode.ChildNodes(i).Collapse()
                End If
                '-----------------------------------------------------------------------------------------
            Next
            Return xIndex + 1
        End Function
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
            For Each node In tvTree.CheckedNodes
                If node.ChildNodes.Count < 1 Then
                    If Not InsertUserRightNode(node.Value) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not set User Rights!")
                        Exit Sub
                    End If
                End If
            Next

            CommonFxn.ExecuteQuery("Commit Tran")
            '----------------------------------------------------
            LoadData()

        End Sub
        Protected Sub tvTree_TreeNodeCheckChanged(ByVal sender As Object, ByVal e As System.Web.UI.WebControls.TreeNodeEventArgs) Handles tvTree.TreeNodeCheckChanged
            blnRightsChanged = True
        End Sub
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

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('USERRIGHTTVW', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
