Namespace BuyerEaseBH

    Partial Class POActivitypicker
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public DataSet As DataSet
        Public dtFieldPicker As DataTable

        Public strOptionID, strRepID, strSearchId, strStatDescr, strSql, strAuditLog As String
        Public intMode, intSave As Integer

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
            strRepID = Trim(Request("RepID"))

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

            Select Case strRepID
                Case "045"
                    strStatDescr = "Activity Listing "
                Case "050"
                    strStatDescr = "Template Listing "
            End Select
            strStatDescr = "Field Picker - " & strStatDescr
            If strRepID = "050" Then
                strSql = " Select Sys.GenID As RepId, Sys.MainID As ColumnNo, Sys.MainDescr As ColumnName, " & _
                     " ISNULL(PoTrack.SeqNo,9999) As SeqNo " & _
                     " From SysData22 Sys " & _
                     " Left Join PoTrackingConfig PoTrack on PoTrack.RepId = '" & strRepID & "' " & _
                     " and PoTrack.ColumnNo = Sys.MainID and  PoTrack.UserID =  '" & CommonFxn.User.ID & "' " & _
                     " Where Sys.GenID = '12' " & _
                     " Order by SeqNo Asc, ColumnName Asc "
            Else
                'strStatDescr = "Field Picker"
                strSql = " Select GenMSt.GenID As RepId, GenMSt.pGenRowID As ColumnNo, GenMSt.MainDescr As ColumnName, " & _
                     " ISNULL(PoTrack.SeqNo,9999) As SeqNo " & _
                     " From GenMSt " & _
                     " Left Join PoTrackingConfig PoTrack on PoTrack.RepId = GenMSt.GenID " & _
                     " and PoTrack.ColumnNo = GenMst.pGenRowID and  PoTrack.UserID =  '" & CommonFxn.User.ID & "' " & _
                     " Where GenMSt.GenID = '" & strRepID & "' " & _
                     " Order by SeqNo Asc, ColumnName Asc "
            End If
            
            DataSet = CommonFxn.GetData(strSql)
            dtFieldPicker = DataSet.Tables(0)
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strTemp, arrTemp(), arrVal() As String
            Dim i, seqNo As Integer

            strTemp = Trim(Request("hdPOActivityPicker_Save"))
            If Trim(strTemp) = "" Then Exit Sub
            'arrTemp = Split(strTemp, "|")
            arrTemp = Split(strTemp, "|~!")




            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            strSql = "Delete PoTrackingConfig Where repID = '" & strRepID & "' And UserID = '" & CommonFxn.User.ID & "' "
            If CommonFxn.ExecuteQuery(strSql) < 0 Then
                ErrorCode2Msg("Could not reset your Activity for " & strStatDescr & " Hierarchy.")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If


            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "|")
                If Val(arrVal(2)) = 1 Then
                    strSql = "Insert into PoTrackingConfig ( UserID, RepID, ColumnNo, SeqNo ) " & _
                        " Values( '" & CommonFxn.User.ID & "', '" & strRepID & "', '" & arrVal(1) & "', " & seqNo & ") "
                    If CommonFxn.ExecuteQuery(strSql) < 0 Then
                        ErrorCode2Msg("Could not save your Activities for " & strStatDescr & " Hierarchy.")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                    seqNo = seqNo + 1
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
        Protected Function BuildClientSideScript_ConfigureReport_POActivityPicker() As String
            Dim p As Integer
            Dim strSomeScript As String
            Dim IsNoneChecked As Boolean

            strSomeScript = ""

            '' ---------- If Any Checked, Check ALL --------------------------------------------------------
            IsNoneChecked = dtFieldPicker.Select("ISNULL(SeqNo,9999) < 9999").Length < 1
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "POActivityPicker_setVars(1, " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Show Rows ------------------------------------------------------------------------
            For p = 0 To dtFieldPicker.Rows.Count - 1
                strSomeScript &= "POActivityPicker_addItem('" & Replace(Trim(dtFieldPicker.Rows(p).Item("ColumnName")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtFieldPicker.Rows(p).Item("ColumnNo")), "'", "&#39;") & "'," _
                    & " " & IIf(IsNoneChecked Or Val(dtFieldPicker.Rows(p).Item("SeqNo")) < 9999, "1", "0") & ");" & vbNewLine
            Next
            '' ---------------------------------------------------------------------------------------------
            If IsNoneChecked Then
                strSomeScript &= "POActivityPicker_SetArrayValueByID(true);" & vbNewLine
            End If

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "POActivityPicker_SetIndex(POActivityPicker_Heading_Rows);" & vbNewLine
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
            sbScript.Append(" InitJS('POActivitypicker', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '' ---- PO Activity Picker ----------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("POActivitypicker_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/PO/Scripts/POActivityPicker.js")
            sbScript.Append(BuildClientSideScript_ConfigureReport_POActivityPicker())
            '' ----------------------------------------------------------------------

            '' ---- Call Submit ------------------------------------------------------
            sbScript.Append("function callSubmit() {" & vbNewLine)
            sbScript.Append("   if (POActivityPicker_Save()) return true;" & vbNewLine)
            sbScript.Append("   else return false;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSave = 1 Then
                sbScript.Append("   if (GetParentObjectByID('btnPageGo') != null) " & vbNewLine)
                sbScript.Append("       SetParentAttributeByID('btnPageGo', '', 'click', '');" & vbNewLine)
                sbScript.Append("   else SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
                sbScript.Append("   CloseME();" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(screen.availWidth - 100, screen.availHeight - 80, true);" & vbNewLine)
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

