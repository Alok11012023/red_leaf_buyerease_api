Namespace BuyerEaseBH

    Partial Class StatDrill
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public DataSet As DataSet
        Public dtStatDrill As DataTable

        Public strOptionID, strStatID, strStatDescr, strCommunityID, strSql, strAuditLog As String
        Public intMode, intSave, intCellData As Integer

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
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strCommunityID = Trim(Request("CommunityID"))
            strStatID = Trim(Request("StatID"))
            intCellData = Val(Request("CellData"))
            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            FillData()
            ErrorCode2Msg()
            btnUpdate.Attributes.Add("onclick", "return callSubmit()")

            Me.Title = strStatDescr

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub FillData()
            Select Case strStatID
                Case "PO"
                    strStatDescr = "Purchase Order"
                Case "SC"
                    strStatDescr = "Style"
                Case "CS" ' "CS"
                    strStatDescr = "Customer"
                Case "VN" ' "VN"
                    strStatDescr = "Vendor"
                Case "YP"             '   "YP"
                    strStatDescr = "Yellow Pages"
                Case "AB"               '   "AB"
                    strStatDescr = "Address Book"
            End Select
            strStatDescr = strStatDescr & " Statistics"
            'strStatDescr = IIf(strStatID = "PO", "Purchase Order", "Style") & " Statistics"
            strSql = " Select sys.StatID, sys.MainID, sys.LevelDescr, ISNULL(us.SeqNo,9999) As SeqNo, " & _
                " IsColumn = (Case ISNULL(us.pUserID,'') When '' Then sys.IsColumn Else (Case us.SeqNo When 0 Then 1 Else 0 End) End) " & _
                " From sysStatDrill sys " & _
                " Left Join userStatDrill us on us.StatID = sys.StatID and us.MainID = sys.MainID and us.pUserID = '" & CommonFxn.User.ID & "' " & _
                " Where sys.StatID = '" & strStatID & "' " & _
                " Order by IsColumn Desc, SeqNo Asc, sys.MainID Asc "
            DataSet = CommonFxn.GetData(strSql)
            dtStatDrill = DataSet.Tables(0)
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strTemp, arrTemp() As String
            Dim i As Integer

            strTemp = Trim(Request("hdStatDrill_Save"))
            If Trim(strTemp) = "" Then Exit Sub
            arrTemp = Split(strTemp, "|")

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            strSql = "Delete userStatDrill Where StatID = '" & strStatID & "' And pUserID = '" & CommonFxn.User.ID & "' "
            If CommonFxn.ExecuteQuery(strSql) < 0 Then
                ErrorCode2Msg("Could not reset your configuration for " & strStatDescr & " Hierarchy.")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If

            For i = 0 To arrTemp.Length - 1
                strSql = "Insert into userStatDrill ( pUserID, StatID, MainID, SeqNo, recDt ) " & _
                    " Values( '" & CommonFxn.User.ID & "', '" & strStatID & "', '" & arrTemp(i) & "', " & i & ", getdate()) "
                If CommonFxn.ExecuteQuery(strSql) < 0 Then
                    ErrorCode2Msg("Could not save your configuration for " & strStatDescr & " Hierarchy.")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            Next

            CommonFxn.ExecuteQuery("Commit Tran")
            intSave = 1
            FillData()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_ConfigureReport_StatDrill() As String
            Dim p As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "StatDrill_setVars(1, " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Show Rows ------------------------------------------------------------------------
            For p = 0 To dtStatDrill.Rows.Count - 1
                strSomeScript &= "StatDrill_addItem('" & Replace(dtStatDrill.Rows(p).Item("LevelDescr"), "'", "&#39;") & "', " _
                               & "'" & Trim(dtStatDrill.Rows(p).Item("MainID")) & "');" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "StatDrill_SetIndex(StatDrill_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------


            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('StatDrill', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '' ---- Stat Drill ------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("StatDrill_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Reports/Scripts/StatDrill.js")
            sbScript.Append(BuildClientSideScript_ConfigureReport_StatDrill())
            '' ----------------------------------------------------------------------

            '' ---- Call Submit ------------------------------------------------------
            sbScript.Append("function callSubmit() {" & vbNewLine)
            sbScript.Append("   if (StatDrill_Save()) return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSave = 1 Then
                sbScript.Append("   if(window.opener != null && window.opener.document.Form1 != null) { " & vbNewLine)
                sbScript.Append("       window.opener.location = 'Statistics.aspx?StatisticsID=" & strStatID & "&OptionID=" & strOptionID & "&CellData=" & intCellData & "&CommunityID=" & strCommunityID & "';" & vbNewLine)
                sbScript.Append("   }" & vbNewLine)
                sbScript.Append("   CloseME();" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(360, 380, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region

       
    End Class

End Namespace
