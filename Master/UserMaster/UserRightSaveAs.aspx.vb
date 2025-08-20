Namespace BuyerEaseBH

    Partial Class UserRightSaveAs
        Inherits System.Web.UI.Page


#Region " Class level variables "

        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public ds As DataSet
        Public dtSubTeamDtl As DataTable

        Public strOptionID, strUserID, strUserName, strOptionName, strFieldName, strValue2Set As String
        Public intAction, intUserType, intOptionType, intSaveSuccess As Integer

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

#End Region

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(UserRightSaveAs))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strUserID = Trim(Request("UID"))
            strOptionName = Trim(Request("OptionName"))
            strFieldName = Trim(Request("FieldName"))
            strValue2Set = Trim(Request("Value2Set"))
            intOptionType = IIf(Trim(strFieldName) <> "", 1, 0)

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return UsersSelection_Save()")

            Me.Title = IIf(intOptionType > 0, "Set User Preferences", "Copy User Rights")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry As String

            If intOptionType > 0 Then strUserName = strOptionName : Return True

            ' == Load Data ================================================================
            ' -- Load User Header --------------------------------------------------
            strQry = "Select um.UserName, IsAdmin, Convert(int,ISNULL(ah.AssociateTypeID,'0')) As ContactType " & _
                " From UserMaster um " & _
                " Left Join AssoHeader ah on ah.pRowID = um.fContactID " & _
                " Where um.pUserID= '" & strUserID & "' "
            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count < 1 Then Return False
            intUserType = ds.Tables(0).Rows(0).Item("ContactType")
            strUserName = ds.Tables(0).Rows(0).Item("UserName")
            ' ----------------------------------------------------------------------

            btnUpdate.Visible = True
            Return True
        End Function
#End Region

#Region " Save Data "
        Private Sub SaveUserPreferences(ByVal strUserList As String)
            Dim strQry As String
            strQry = "Update UserMaster SET " & strFieldName & " = '" & strValue2Set & "' " & _
                " Where pUserID in ('" & Replace(strUserList, "|", "','") & "') "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Count not set User Preferences for " & strOptionName)
            Else : ErrorCode2Msg(strOptionName & " has been set for selected users.")
            End If
        End Sub
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim i, iError, iTotalError As Integer
            Dim arrSelUserID(), strQry, strTemp As String
            Dim blnError As Boolean

            ' -- Get Form Values ----------------------------------------
            strTemp = Trim(Request("hdUsersSelection_Save"))
            If Trim(strTemp) = "" Then Exit Sub
            If intOptionType > 0 Then
                SaveUserPreferences(strTemp)
                Exit Sub
            End If
            arrSelUserID = strTemp.Split("|")
            If IsNothing(arrSelUserID) Then Exit Sub
            ' ------------------------------------------------------------

            ' == Update User Rights ======================================
            iTotalError = 0
            For i = 0 To arrSelUserID.Length - 1
                If Trim(arrSelUserID(i)) <> "" Then

                    ' -- BEGIN ---------------------------------------------------
                    iError = CommonFxn.ExecuteQuery("Begin Tran") < 0
                    ' ------------------------------------------------------------

                    ' -- Delete Rights for the User ------------------------------
                    If iError >= 0 Then
                        strQry = " Delete UserRight Where UserID='" & Trim(arrSelUserID(i)) & "' "
                        iError = CommonFxn.ExecuteQuery(strQry)
                    End If
                    ' ------------------------------------------------------------

                    ' -- Insert Rights for the User ------------------------------
                    If iError >= 0 Then
                        strQry = "Insert into UserRight (UserID, OptionID, ExtraParam, recUser) " & _
                            " Select '" & Trim(arrSelUserID(i)) & "' As UserID, OptionID, ExtraParam, " & _
                            " '" & CommonFxn.User.ID & "' From UserRight " & _
                            " Where UserID = '" & strUserID & "' "
                        iError = CommonFxn.ExecuteQuery(strQry)
                    End If
                    ' ------------------------------------------------------------

                    ' -- COMMIT --------------------------------------------------
                    If iError >= 0 Then
                        iError = CommonFxn.ExecuteQuery("Commit Tran")
                    Else
                        iError = CommonFxn.ExecuteQuery("RollBack Tran")
                    End If
                    ' ------------------------------------------------------------
                    iTotalError += iError

                End If
            Next
            ' ===========================================================================================================
            ' If iTotalError < 1 Then intSaveSuccess = 1
            strQry = "User Rights are updated for " _
                & IIf(iTotalError > 0, Format(arrSelUserID.Length - iTotalError, "##,##0") & " of ", "") _
                & Format(arrSelUserID.Length, "##,##0") & " users."
            ErrorCode2Msg(strQry)
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_UsersSelection() As String
            Dim p As Integer
            Dim strSomeScript As String

            strSomeScript = ""
            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("UsersSelectionJS", "UsersSelection.js")
            strSomeScript &= "UsersSelection_setVars(2, " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "UsersSelection_SetIndex(UsersSelection_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.UserRightSaveAs,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('USERRIGHTSAVEAS', UserRightSaveAs, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Field Picker ----------------------------------------------------
            sbScript.Append(BuildClientSideScript_UsersSelection())
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSaveSuccess = 1 Then sbScript.Append("CloseME();" & vbNewLine)
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(480, 340, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
