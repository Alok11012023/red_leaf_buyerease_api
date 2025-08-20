Namespace BuyerEaseBH

    Partial Class ShortcutMenu
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet
        Public dtAllOptions, dtSelOptions As DataTable
        Public strOptionID, strMainID, strUserID, strUserName, strContactID, strContactTypeID, strContactTypeName, strContactName, strAssoContactID, strAssoContactName As String
        Public intDtFormat, intOpenMode, intMode As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(ShortcutMenu))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strMainID = Trim(Request("MainID"))
            strUserID = Trim(Request("UserID"))
            intOpenMode = Request("OpenMode")
            intMode = Val(Request("intMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return ShortcutMenuSel_Save()")
            btnLoadDefault.Attributes.Add("onclick", "return ConfirmMessage('This shall reset all settings and load default shortcut menu.\n\nPlease confirm?')")

            Me.Title = "Shortcut Menu"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim intCount As Integer
            Dim strQry, strUserQry As String

            ' ==== Load User Details =======================================================================
            ' -- Load User Details ------------------------------------------- 
            strQry = " Select um.pUserID, um.UserName, " & _
                " ISNULL(um.fContactID, '') as fContactID, ISNULL(ah.DisplayName,'') As ContactName, " & _
                " ISNULL(um.fCommunityID, '') as fAssoContactID, ISNULL(ac.DisplayName,'') As AssoContactName, " & _
                " ISNULL(Convert(int,ah.AssociateTypeID),0) As ContactType, ISNULL(sys.SubDescr,'') as ContactTypeName " & _
                " From UserMaster um " & _
                " Left Join AssoHeader ah on ah.pRowID = um.fContactID " & _
                " Left Join AssoContact ac on ac.pRowID = um.fCommunityID And ac.AssoID = um.fContactID " & _
                " Left Join sysdata22 sys on sys.GenID='31' And sys.MainID = '10' And sys.SubID = ah.AssociateTypeID " & _
                " Where um.pUserID = '" & strUserID & "' "
            ds = CommonFxn.GetData(strQry)
            ' ----------------------------------------------------------------

            ' -- Set User Details -------------------------------------------- 
            strUserID = "" : strUserName = "" : strContactTypeID = "" : strContactTypeName = ""
            strContactID = "" : strContactName = "" : strAssoContactID = "" : strAssoContactName = ""
            If ds.Tables(0).Rows.Count > 0 Then
                strUserID = ds.Tables(0).Rows(0).Item("pUserID") : strUserName = ds.Tables(0).Rows(0).Item("UserName")
                strContactTypeID = ds.Tables(0).Rows(0).Item("ContactType") : strContactTypeName = ds.Tables(0).Rows(0).Item("ContactTypeName")
                strContactID = ds.Tables(0).Rows(0).Item("fContactID") : strContactName = ds.Tables(0).Rows(0).Item("ContactName")
                strAssoContactID = ds.Tables(0).Rows(0).Item("fAssoContactID") : strAssoContactName = ds.Tables(0).Rows(0).Item("AssoContactName")
            End If
            ' ----------------------------------------------------------------

            ' -- Set User Access Rights -------------------------------------- 
            If Trim(strUserID) = "" Then        ' Community level
                intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strMainID), 2, 0)
            Else                                ' User level
                intMode = IIf(CommonFxn.User.ID = Trim(strUserID), 2, 0)
            End If
            ' ----------------------------------------------------------------
            ' ==============================================================================================

            ' ==== Validate if Shortcut exists =============================================================
            intCount = FrontObject.RetrieveInfo("UserShortcuts", "UserID is null", "Count(*)")
            If intCount < 1 Then FrontObject.CreateShortcuts()
            If Trim(strUserID) <> "" Then
                intCount = FrontObject.RetrieveInfo("UserShortcuts", "UserID = '" & Trim(strUserID) & "' ", "Count(*)")
                If intCount < 1 Then FrontObject.CreateShortcuts(strUserID)
            End If
            ' ==============================================================================================

            ' ==== Load Shortcut Menu Details ==============================================================
            ' -- Build User Rights ------------------------------------------- 
            strUserQry = ""
            ' If User has rights
            If Trim(strUserID) <> "" Then
                strUserQry &= " And Substring(Opt.OptionID,1,6) " & _
                    " 	in (Select Substring(ur.OptionID,1,6) From UserRight ur " & _
                    " 		    Where UserID = '" & strUserID & "' And Substring(ur.OptionID,1,6) = Substring(Opt.OptionID,1,6) " & _
                    "       ) "
            End If

            ' If User has Priviledge
            If Val(strContactTypeID) = 2 Then
                strUserQry &= " And opt.Priviledge in (2,3) "
            ElseIf Val(strContactTypeID) = 1 Then
                strUserQry &= " And opt.Priviledge in (1,3) "
            End If
            ' ----------------------------------------------------------------

            ' -- Load All Options -------------------------------------------- 
            strQry = " Select mnu.OptionID, mnu.OptionName, mnu.MenuID, mnu.ParentID, 0 As LevelID " & _
                " From sysMenu mnu " & _
                " Where mnu.ParentID = '' And mnu.MenuID in (Select mnu1.ParentID " & _
                "       From sysMenu mnu1 " & _
                "       Inner Join OptionTable opt on opt.OptionID = mnu1.OptionID " & _
                "       Where mnu1.ParentID = mnu.MenuID And Opt.Applicability in ('L', 'M', 'R') And Opt.FormName <> '' " & _
                "	        " & strUserQry & " And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "Opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " " & _
                "           And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 " & _
                "       ) "
            strQry &= " UNION Select mnu.OptionID, mnu.OptionName, mnu.MenuID, mnu.ParentID, 1 As LevelID " & _
                " From sysMenu mnu " & _
                " Inner Join OptionTable opt on opt.OptionID = mnu.OptionID " & _
                " Where Opt.Applicability in ('L', 'M', 'R') And Opt.FormName <> '' " & _
                "	 " & strUserQry & " And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "Opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " " & _
                "           And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 "
            '' If already selected
            'strQry &= " And Opt.OptionID not in (Select us.OptionID From UserShortcuts us " & _
            '    "           Where us.UserID " & IIf(Trim(strUserID) = "", "is null", " = '" & strUserID & "'") & " " & _
            '    "               And us.OptionID = Opt.OptionID ) "
            strQry &= " ORDER BY MenuID, OptionID, ParentID "
            ' ----------------------------------------------------------------

            ' -- Load Selected Options ---------------------------------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select mnu.OptionID, mnu.OptionName, us.SeqNo " & _
                " From sysMenu mnu " & _
                " Inner Join OptionTable opt on opt.OptionID = mnu.OptionID " & _
                " Inner Join UserShortcuts us on us.UserID " & IIf(Trim(strUserID) = "", "is null", " = '" & strUserID & "'") & " " & _
                "               And us.OptionID = Opt.OptionID " & _
                " Where Opt.Applicability in ('L', 'M', 'R') And Opt.FormName <> '' " & _
                "	    " & strUserQry & " And " & IIf(Trim(CommonFxn.SystemValues.Item("FeatureList")) = "", "1=2", "Opt.OptionID in (" & Trim(CommonFxn.SystemValues.Item("FeatureList")) & ") ") & " " & _
                "       And dbo.fnBitAndOperator(opt.ModuleAccess,'" & Trim(CommonFxn.SystemValues.Item("ModuleList")) & "') > 0 " & _
                "                   UNION                           " & _
                " Select ISNULL(us.OptionID,'') As OptionID, us.OptionName, us.SeqNo " & _
                " From UserShortcuts us where us.UserID " & IIf(Trim(strUserID) = "", "is null", " = '" & strUserID & "'") & " " & _
                "               And us.OptionID is null " & _
                " ORDER BY SeqNo "
            ' ----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtAllOptions = ds.Tables(0)
            dtSelOptions = ds.Tables(1)
            If dtAllOptions.Rows.Count < 1 Then Return False
            ' ==============================================================================================

            ' == Set Form Objects ==========================================================================
            btnUpdate.Visible = intMode <> 0
            btnLoadDefault.Visible = intMode <> 0
            ' ==============================================================================================

            Return True
        End Function
#End Region

#Region " Display Data "
        Protected Function BuildClientSideScript_AllOption() As String
            Dim j As Integer
            Dim strSomeScript As String
            Dim blnDeleted As Boolean
            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ShortcutMenuAllJS", "ShortcutMenuAll.js")
            strSomeScript &= "ShortcutMenuAll_setVars(2, " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Item -------------------------------------------------------------------------
            For j = 0 To dtAllOptions.Rows.Count - 1
                blnDeleted = False
                If Trim(dtAllOptions.Rows(j).Item("OptionID")) <> "" Then blnDeleted = dtSelOptions.Select("OptionID = '" & Trim(dtAllOptions.Rows(j).Item("OptionID")) & "'").Length > 0
                strSomeScript &= "ShortcutMenuAll_addItem( " _
                    & " '" & Replace(Trim(dtAllOptions.Rows(j).Item("OptionName")), "'", "&#39;") & "', " _
                    & " '" & Trim(dtAllOptions.Rows(j).Item("OptionID")) & "', " _
                    & " " & Val(dtAllOptions.Rows(j).Item("LevelID")) & ", " _
                    & " '" & Trim(dtAllOptions.Rows(j).Item("ParentID")) & "', " _
                    & " '" & Trim(dtAllOptions.Rows(j).Item("MenuID")) & "', " _
                    & " " & IIf(blnDeleted, 1, 0) & " " _
                    & " );" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_SelOption() As String
            Dim j As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ShortcutMenuSelJS", "ShortcutMenuSel.js")
            strSomeScript &= "ShortcutMenuSel_setVars(2, " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Item -------------------------------------------------------------------------
            For j = 0 To dtSelOptions.Rows.Count - 1
                strSomeScript &= "ShortcutMenuSel_addItem( " _
                    & " '" & Replace(Trim(dtSelOptions.Rows(j).Item("OptionName")), "'", "&#39;") & "', " _
                    & " '" & Trim(dtSelOptions.Rows(j).Item("OptionID")) & "', -1);" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "ShortcutMenuSel_SetIndex(ShortcutMenuSel_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim intLoop, intSeqNo, intLastSep As Integer
            Dim strQry, arrRow(), arr() As String

            ' -- Get Form Values ---------------------------------------------
            If Trim(Request("hdSaveDtl")) = "" Then Exit Sub
            arrRow = Split(Trim(Request("hdSaveDtl")), "|~!")
            If IsNothing(arrRow) Then Exit Sub
            ' ----------------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' -- Delete Community's Shortcuts --------------------------------
            If Not FrontObject.DeleteShortcuts(strUserID) Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not reset Shortcut Menu.")
                Exit Sub
            End If
            ' ----------------------------------------------------------------

            ' -- Save Data ---------------------------------------------------
            intSeqNo = 1 : intLastSep = 0
            For intLoop = 0 To arrRow.Length - 1
                arr = Split(arrRow(intLoop), "!~|")
                If arr.Length < 2 OrElse Trim(arr(1)) = "" Then Continue For

                If (intLoop = 0 Or intLoop = arrRow.Length - 1) And Trim(arr(0)) = "" Then Continue For '' Separator in 1st or Last Row
                If intSeqNo = intLastSep - 1 Then Continue For

                strQry = "Insert into UserShortcuts (UserID, OptionID, OptionName, SeqNo) " & _
                    " values ( " & IIf(Trim(strUserID) = "", "null", "'" & Trim(strUserID) & "'") & ", " & _
                    " " & IIf(Trim(arr(0)) = "", "null", "'" & Trim(arr(0)) & "'") & ", " & _
                    " '" & Replace(Replace(Replace(Trim(arr(1)), "&gt;", ">"), "&lt;", "<"), "'", "''") & "', " & _
                    " " & intSeqNo & ") "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not save Shortcut Menu.")
                    Exit Sub
                End If

                If Trim(arr(0)) = "" Then intLastSep = intSeqNo
                intSeqNo += 1
            Next
            ' ----------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")

            LoadData()
            ErrorCode2Msg()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Generate Default Shortcuts for Community (From BuyerEase Shorcut Menu) & User (From Community Shorcut Menu) "
        Private Sub btnLoadDefault_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnLoadDefault.ServerClick
            If Trim(strUserID) <> "" Then
                FrontObject.CreateShortcuts(strUserID)
            Else
                FrontObject.CreateShortcuts()
            End If
            LoadData()
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ShortcutMenu,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('SHORTCUTMENU', ShortcutMenu, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Menu ------------------------------------------------------------
            sbScript.Append(BuildClientSideScript_AllOption())
            '' ----------------------------------------------------------------------    

            '' ---- Shortcut --------------------------------------------------------
            sbScript.Append(BuildClientSideScript_SelOption())
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)

            If Not Page.IsPostBack And intOpenMode <> 1 Then
                sbScript.Append("   jsSetWindowPosition(900, screen.availHeight - 20, true);" & vbNewLine)
            End If

            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace
