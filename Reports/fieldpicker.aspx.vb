Namespace BuyerEaseBH

    Partial Class FieldPicker
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public DataSet As DataSet
        Public dtFieldPicker As DataTable

        Public strOptionID, strRepID, strSetDefValue, strSetText, strFullSetText, strSearchID, strSearchText, strSearchGo, strGoToWithID, strStatDescr, _
                strMoreCriteria, strCommunityID, strSql, strAuditLog, strParamCriteria, SelCriteria As String
        Public intMode, intSave, intColLoop, intSaveMode, intCloseMe As Integer
        Public blnTnA, blnShowCommercialInfo As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(FieldPicker))
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strParamCriteria = "" : SelCriteria = ""
            strOptionID = Trim(Request("OptionID"))
            strCommunityID = Trim(Request("CommunityID"))

            strRepID = Trim(Request("RepID"))

            strSetDefValue = FrontObject.FixURL(Trim(Request("setDefValue")))
            strSetText = FrontObject.FixURL(Trim(Request("SetText")))
            strFullSetText = FrontObject.FixURL(Trim(Request("FullSetText")))

            strSearchID = Trim(Request("SearchID"))
            strSearchText = Trim(Request("SearchText"))
            strSearchGo = Trim(Request("SearchGo"))

            strMoreCriteria = FrontObject.FixURL(Trim(Request("MoreCriteria")))
            strParamCriteria = Trim(Request("strParamCriteria"))
            SelCriteria = Trim(Request("SelCriteria"))
            strGoToWithID = Trim(Request("GoToWithID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intSaveMode = Val(Request("hdFieldPicker_SaveMode"))

            '==== Checking for Invoice TnA Rights =====================================
            blnTnA = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "052")
            '==========================================================================

            '==== Checking for Commercial Information =================================
            blnShowCommercialInfo = True
            If Trim(strRepID) = "MIS217ITEM" Then blnShowCommercialInfo = CommonFxn.GetOption("301015011") OrElse Not CommonFxn.GetOption("301015044")
            '==========================================================================

            FillData()
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return FieldPicker_Save(0)")
            btnUpdateNRefresh.Attributes.Add("onclick", "return FieldPicker_Save(1)")
            btnUpdateNRefresh.Value = IIf(Trim(strGoToWithID) <> "", "Save & Print", "Save & Refresh")
            Me.Title = strStatDescr

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub FillData()

            Select Case strRepID
                Case "ASSO01"
                    strStatDescr = "Buyer Listing "
                Case "ASSO02"
                    strStatDescr = "Vendor Listing"
                Case "ASSO81"
                    strStatDescr = "Yellow Pages"
                Case "ASSO82"
                    strStatDescr = "Personal Address Book"
                Case "016"
                    strStatDescr = "Sample Request Listing"
                Case "017"
                    strStatDescr = "Purchase Order Listing"
                Case "020"
                    strStatDescr = "QR Inspection Listing"
                Case "021"
                    strStatDescr = "Invoice Listing"
                Case "217"
                    strStatDescr = "Purchase Order Tracking"
                Case "MIS217ITEM"
                    strStatDescr = "Purchase Order Tracking(Item)"
                Case "MIS070"
                    strStatDescr = "Inspection Planning"
                Case "MIS172"
                    strStatDescr = "Technician Work Status"
                Case "217QA"
                    strStatDescr = "Purchase Order QA MIS"
                Case "221"
                    strStatDescr = "Order Tracking Listing"
                Case "343"
                    strStatDescr = "Production Status"
                Case "344"
                    strStatDescr = "Procurement Status"
                Case "317"
                    strStatDescr = "PO History"
                Case "MIS083"
                    strStatDescr = "PO Analysis Details"
                Case "DIC_COL"
                    strStatDescr = "Select Language"
                Case Else
                    strStatDescr = ""
            End Select
            strStatDescr = "Column Picker " & IIf(Trim(strStatDescr) <> "", "- " & strStatDescr, "")

            dtFieldPicker = FrontObject.GetUserColumn(strRepID, , , strOptionID, , True, blnShowCommercialInfo)
        End Sub
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick, btnUpdateNRefresh.ServerClick
            Dim strTemp, arrTemp(), arrVal() As String
            Dim i, iSeqNo As Integer

            strTemp = Trim(Request("hdFieldPicker_Save"))
            If Trim(strTemp) = "" Then Exit Sub
            arrTemp = Split(strTemp, "|~!")

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If
            If strRepID = "MIS083" Then
                strSql = "Delete userRepConfig Where repID = '" & strRepID & "' And UserID = 'DEL0MIS083'"
            Else
                strSql = "Delete userRepConfig Where repID = '" & strRepID & "' And UserID = '" & CommonFxn.User.ID & "' "
            End If
            If CommonFxn.ExecuteQuery(strSql) < 0 Then
                ErrorCode2Msg("Could not reset your configuration for " & strStatDescr & " Hierarchy.")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If

            iSeqNo = 0
            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "!~|")
                If arrVal.Length < 5 OrElse Trim(arrVal(1)) = "" OrElse Trim(arrVal(2)) < 1 Then Continue For

                iSeqNo += 1
                strSql = "INSERT INTO userRepConfig (UserID, RepID, ColumnNo, SeqNo, OrderBySeq, FormulaType) " & _
                    " VALUES( '" & IIf(strRepID = "MIS083", "DEL0MIS083", CommonFxn.User.ID) & "', '" & strRepID & "', " & _
                    "       '" & Trim(arrVal(1)) & "', " & iSeqNo & " ,  '" & Val(arrVal(3)) & "',  " & Val(arrVal(4)) & ") "

                If CommonFxn.ExecuteQuery(strSql) < 0 Then
                    ErrorCode2Msg("Could not save your configuration for " & strStatDescr & " Hierarchy.")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            Next
            CommonFxn.ExecuteQuery("Commit Tran")
            If intSaveMode = 1 Then intSave = 1

            ' --- Set User Preferences -------------------------------------------------
            If intSaveMode = 2 Then
                FrontObject.SetCollection(CommonFxn.User.UserPreferences, IIf(CommonFxn.User.UserPreferences.Item("ColumnPickerView") = 1, 0, 1), "ColumnPickerView")
                CommonFxn.ExecuteQuery("Update UserMaster set VesselView = " & CommonFxn.User.UserPreferences.Item("ColumnPickerView") & " Where pUserID = '" & CommonFxn.User.ID & "' ")
            End If
            ' --------------------------------------------------------------------------

            ' --- Go To Report Viewer --------------------------------------------------
            If Trim(strGoToWithID) <> "" And intSaveMode = 1 Then
                Response.Redirect("ReportViewer.aspx?OptionID=" & Trim(strOptionID) & "&ParamInfo=" & Trim(strGoToWithID) & "&rptType=" & Trim(strRepID) & "&OpenMode=6")
                Exit Sub
            End If
            ' --------------------------------------------------------------------------
            If strRepID = "DIC_COL" AndAlso UCase(sender.id) = "BTNUPDATENREFRESH" Then intCloseMe = 1

            FillData()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_FieldPicker() As String
            Dim p, m As Integer
            Dim strSomeScript As String
            Dim IsNoneChecked As Boolean

            strSomeScript = ""
            '' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "FieldPicker_setVars(2, " & CommonFxn.User.ScreenType & ", " & IIf(UCase(Trim(strRepID)) <> "MIS217ITEM", 0, 1) & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- If Any Checked, Check ALL --------------------------------------------------------
            IsNoneChecked = dtFieldPicker.Select("ISNULL(SeqNo,9999) < 9999").Length < 1
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Show Rows ------------------------------------------------------------------------
            p = 0
            While p < dtFieldPicker.Rows.Count
                strSomeScript &= "FieldPicker_ShowItem_" & p & "();" & vbNewLine
                '' strSomeScript &= "setTimeout('FieldPicker_ShowItem_" & p & "()'," & (p * 60) & ");" & vbNewLine
                strSomeScript &= "function FieldPicker_ShowItem_" & p & "() {" & vbNewLine
                m = 0
                Do While p < dtFieldPicker.Rows.Count
                    If m >= 40 Then Exit Do
                    strSomeScript &= "FieldPicker_addItem(" & p & ", " _
                        & " '" & Replace(Trim(dtFieldPicker.Rows(p).Item("ColumnName")), "'", "&#39;") & "', " _
                        & " '" & Replace(Trim(dtFieldPicker.Rows(p).Item("ColumnNo")), "'", "&#39;") & "', " _
                        & " " & IIf(IsNoneChecked Or Val(dtFieldPicker.Rows(p).Item("SeqNo")) < 9999, "1", "0") & ",  " _
                        & " " & Val(dtFieldPicker.Rows(p).Item("recOrderBy")) & ", " _
                        & " " & Val(dtFieldPicker.Rows(p).Item("OrderBySeq")) & ", " _
                        & " '" & Replace(Trim(dtFieldPicker.Rows(p).Item("FormulaTypeDs")), "'", "&#39;") & "',  " _
                        & " " & Val(dtFieldPicker.Rows(p).Item("FormulaType")) & ");" & vbNewLine
                    m += 1 : p += 1
                Loop
                If p >= dtFieldPicker.Rows.Count - 1 Then
                    strSomeScript &= "SetAttributeByID('ancFieldPicker_ShowAll', 'html','visibility','visible');" & vbNewLine
                    strSomeScript &= "SetValueByID('ancFieldPicker_LoadMsg', 'html','Column Name');" & vbNewLine
                    strSomeScript &= "if(FieldPicker_ListIndex < FieldPicker_Heading_Rows) FieldPicker_SetIndex(FieldPicker_Heading_Rows);" & vbNewLine
                End If
                strSomeScript &= "}" & vbNewLine
            End While
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.FieldPicker,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('FIELDPICKER', FieldPicker, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Column List -----------------------------------------------------
            If intSave = 1 AndAlso strRepID <> "DIC_COL" Then
                sbScript.Append("if(parent != null && parent.opener != null) " & vbNewLine)
                sbScript.Append("   parent.opener.location = jRootPath + '/Reports/" & IIf(Trim(strRepID) = "MIS016" OrElse Trim(strRepID) = "MIS217ITEM" OrElse Trim(strRepID) = "MIS070" OrElse Trim(strRepID) = "MIS172", "Specialdttohtml.aspx", "DtToHtml.aspx") & "" _
                        & "?ParamInfo=" & strRepID & "&OptionID=" & strOptionID & "&CommunityID=" & strCommunityID & "" _
                        & "&setDefValue=" & FrontObject.FixURL(Trim(strSetDefValue), False) & "&SetText=" & FrontObject.FixURL(Trim(strSetText), False) & "" _
                        & "&MoreCriteria=" & FrontObject.FixURL(strMoreCriteria, False) & "&FullSetText=" & FrontObject.FixURL(Trim(strFullSetText), False) & "" _
                        & "&SearchID=" & Trim(strSearchID) & "&SearchText=" & Trim(strSearchText) & "&SearchGo=" & Trim(strSearchGo) & "';" & vbNewLine)
                sbScript.Append("CloseME();" & vbNewLine)
            Else
                Page.ClientScript.RegisterClientScriptInclude("FieldPickerHTC_JS", "FieldPicker.js")
                sbScript.Append(BuildClientSideScript_FieldPicker())
            End If
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If (intCloseMe = 1) Then
                sbScript.Append("SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
                sbScript.Append("CloseME();" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(900, 580, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace

