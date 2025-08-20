Namespace BuyerEaseBH

    Partial Class GenRight
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public Dataset As New DataSet
        Public GenTable As DataTable

        Public intDtFormat, intHelpID As Integer
        Public strGenTypeID, strOptionID, strGenID, strMainID, strpRowID, strCommunityID, strVal, strPar As String
        Public intGenLevel, intIsPrivilege, intActionOnLoad, intSearchWithin, intPageSize, intSelectedPage, intTotalPages As Integer
        Public strHeading, strSubCaption, strAliasCaption, strMainCaption, strDetailForm, strWindowFormat As String
        Public strSearchForm, strRQBEstr, strRQBEval, strRemoveStatus As String
        Public intOpenMode As Int16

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

#Region " Load Form "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            strGenID = Trim(Request("GenID"))
            strMainID = Trim(Request("MainID"))
            strpRowID = IIf(Request("pRowID") Is Nothing, "", Trim(Request("pRowID")))
            strGenTypeID = Trim(Request("GenTypeID"))
            strOptionID = Trim(Request("OptionID"))
            strCommunityID = Trim(Request("CommunityID"))
            intOpenMode = Request("OpenMode")
            If Not Page.IsPostBack Then txtSearch.Value = Trim(Request("SearchString"))

            strRQBEstr = Trim(Request("hdRQBEstr"))
            strRQBEval = Trim(Request("hdRQBEval"))

            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' ----- Work on Paging -----------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' --------------------------------------------------------------

            If (Val(Request("hdsearch")) = 0 Or Val(Request("hdsearch")) = 1) And Len(Trim(strRQBEstr)) > 0 Then : intSearchWithin = 1
            Else : intSearchWithin = 0
            End If

            If Not LoadGenDef() Then
                Response.Redirect(CommonFxn.GErrorPage)
            End If

            If Not Page.IsPostBack Then txtSearch.Value = ""
            If Not Page.IsPostBack Or Len(Trim(strRQBEstr)) > 0 Then
                buttGo_ServerClick(sender, e)
            End If
            'ButtRemove.Attributes.Add("onclick", "return callsubmit()")
            'ButtDisable.Attributes.Add("onclick", "return callsubmit()")
            'ButtEnable.Attributes.Add("onclick", "return callsubmit()")
            Me.Title = "General Master"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            btnUnitConversion.Visible = strGenID = "050" And CommonFxn.GetOption(Trim(Mid("301095000", 1, 6)) & "016")   '' Visiblity Code for Anchor Tag for Unit Conversion ''
            BuildClientSideScript()
        End Sub
        Private Function LoadGenDef() As Boolean
            Dim strQry As String
            strQry = "Select Gen.GenLevel, Gen.GenDescr, Gen.SubDescr, " & _
                " Gen.DetailForm, Gen.SearchForm, Gen.IsPrivilege, Gen.WindowFormat " & _
                " From GenDefExploded Gen " & _
                " /*Inner join UserRight Ur on Ur.extraparam = Gen.GenID+'|' " & _
                "           And Substring(Ur.OptionID,1,6) ='" & Mid(strOptionID, 1, 6) & "' and Ur.UserID='" & CommonFxn.User.ID & "'*/ " & _
                " Where Gen.GenID = '" & strGenID & "' " & _
                "	        And " & IIf(CommonFxn.User.ContactType = 2, "Gen.IsPrivilege in (2,3)", IIf(CommonFxn.User.ContactType = 1, "Gen.IsPrivilege in (1,3)", "1=1")) & " " & _
                "       And gen.GenTypeID = '" & strGenTypeID & "'" & IIf(strMainID <> "", " and Gen.MainID = '" & strMainID & "'", "") & " " & _
                " Order by Gen.GenDescr,Gen.SubDescr "
            Dataset = CommonFxn.GetData(strQry)

            If Dataset.Tables(0).Rows.Count < 1 Then Return False

            intGenLevel = Dataset.Tables(0).Rows(0).Item("GenLevel")
            strHeading = IIf(intGenLevel = 3, "List of " & Dataset.Tables(0).Rows(0).Item("GenDescr") & " of " & Dataset.Tables(0).Rows(0).Item("SubDescr"), "List of " & Dataset.Tables(0).Rows(0).Item("GenDescr"))
            strDetailForm = Dataset.Tables(0).Rows(0).Item("DetailForm")
            strSearchForm = Dataset.Tables(0).Rows(0).Item("SearchForm")
            intIsPrivilege = Dataset.Tables(0).Rows(0).Item("IsPrivilege")
            strWindowFormat = Dataset.Tables(0).Rows(0).Item("WindowFormat")

            If Not Page.IsPostBack Then
                'FrontObject.FillCommunityList(cboCommunity)
                If Trim(strCommunityID) <> "" Then
                    FrontObject.FindDropDown(cboCommunity, strCommunityID)
                Else
                    FrontObject.FindDropDown(cboCommunity, Trim(CommonFxn.User.UserPreferences.Item("DefCommunity")))
                End If
            End If
            cboCommunity.Visible = CommonFxn.User.ContactType < 0 And cboCommunity.Items.Count > 1
            Return True
        End Function
        Private Sub buttGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles buttGo.ServerClick, cboCommunity.SelectedIndexChanged, btnPageReload.ServerClick

            'If Trim(CommonFxn.User.CommunityID) = "" And cboCommunity.SelectedValue <> Trim(CommonFxn.User.UserPreferences.Item("DefCommunity")) Then
            '    FrontObject.SetCollection(CommonFxn.User.UserPreferences, cboCommunity.SelectedValue, "DefCommunity")
            '    Session("CommonFxn") = CommonFxn
            'End If

            strCommunityID = cboCommunity.SelectedValue
            FillRight()
        End Sub
        Private Sub FillRight()
            Dim strQry, strSearch As String

            strMainCaption = "Description"
            strMainCaption = FrontObject.RetrieveInfo("GenDetailObj", "GenID = '" & strGenID & "' And objName = 'txtName'", "Caption")
            strAliasCaption = FrontObject.RetrieveInfo("GenDetailObj", "GenID = '" & strGenID & "' And objName = 'txtAbbrv'", "Caption")

            strSearch = Replace(txtSearch.Value, "'", "''")

            strQry = " Select GenMst.pGenRowID, GenMst.GenID, "
            Select Case strGenID
                Case "075"              ' File Types
                    strQry &= " GenMst.numval1, GenMst.Abbrv, " & _
                        " GenMst.MainDescr As MainDescr, " & _
                        " ISNULL(GenMst.ImageName,'') as ImageIcon, "
                Case Else
                    strQry &= " GenMst.numval1, GenMst.Abbrv, " & _
                        " " & IIf(intGenLevel = 3, "GenMst.SubDescr", "GenMst.MainDescr") & " As MainDescr, " & _
                        " ISNULL((Select ft.FileIcon From FileTypes ft where ft.FileExtn = Upper(GenMst.ImageExtn)),'') as ImageIcon, "
            End Select

            strQry &= " GenMst.recEnable " & _
                " From GenMst GenMst " & _
                " where GenMst.GenID = '" & strGenID & "' "

            'If intIsPrivilege > 0 Then strQry &= " And chrVal3 = '" & cboCommunity.SelectedItem.Value & "' "
            If intGenLevel = 3 Then strQry &= " And MainID = '" & strMainID & "' "
            If Trim(strSearch) <> "" Then
                strQry &= " And (MainDescr like '%" & strSearch & "%' Or SubDescr like '%" & strSearch & "%' Or Abbrv like '%" & strSearch & "%') "
            End If
            If Trim(strRQBEval) = "" And intSearchWithin > 0 Then strQry &= " And " & strRQBEval & " "
            strQry &= " Order by MainDescr "


            Dataset = CommonFxn.GetData(strQry)
            GenTable = Dataset.Tables(0)
            strHeading = strHeading & IIf(Trim(strHeading) <> "", " <small>[" & GenTable.Rows.Count & "]</small>", "")

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(GenTable.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))

            ' ------------------------------------------------------------------------------

        End Sub
#End Region

#Region " Delete, Disable, Enable "

        Private Sub SetRemoveStatus(ByVal intErrorCode As Int16, ByVal strErrorMsg As String)
            strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                & IIf(intErrorCode, 1, 0) & "`" & strErrorMsg
        End Sub

        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk() As String
            iAction = 0

            iAction = (Request("hdBulkActionType"))
            If iAction < 1 Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then
                    '  intCanDelete = IIf(CommonFxn.CheckForeignKey("GENMST", strGenID, arrChk(0)), -1, 0)

                    If intJobDone >= 0 Then
                        strQry = "Delete from GenSalaryHead Where pRowID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If
                    If intJobDone >= 0 Then
                        strQry = "Delete from GenCurrecyMst Where GenRowID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If
                    If intJobDone >= 0 Then
                        strQry = "Delete from RateList Where OperationID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If
                    If intJobDone >= 0 Then
                        strQry = "Delete from GenSizeGroupMst Where GenRowID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If
                    If intJobDone >= 0 Then
                        strQry = "Delete from GenImages where fRowID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry)
                    End If

                    If intJobDone >= 0 Then
                        strQry = "Delete from GenMst where pGenRowID = '" & arrChk(0) & "'"
                        intJobDone = CommonFxn.ExecuteQuery(strQry, strGenID & "|" & arrChk(0), "Deletion", "General Master")
                    End If

                ElseIf iAction = 1 Or iAction = 2 Then
                    If intJobDone >= 0 Then
                        If strGenID = "440" Then
                            strQry = "Update GenSalaryHead Set recEnable = " & (iAction - 1) & " " & _
                                " where pRowID = '" & arrChk(0) & "' "
                            intJobDone = CommonFxn.ExecuteQuery(strQry, strGenID & "|" & arrChk(0), IIf((iAction - 1) = 0, "Disabled", "Enabled"), "General SalaryHead")
                        Else
                            strQry = "Update GenMst set recEnable = " & (iAction - 1) & " " & _
                                " where pGenRowID = '" & arrChk(0) & "' "
                            intJobDone = CommonFxn.ExecuteQuery(strQry, strGenID & "|" & arrChk(0), IIf((iAction - 1) = 0, "Disabled", "Enabled"), "General Master")
                        End If

                    End If
                End If

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                    SetRemoveStatus(1, arrChk(1))
                Else
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    SetRemoveStatus(0, arrChk(1))
                End If
                
            Next
            strCommunityID = cboCommunity.SelectedValue
            FillRight()
        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("homepagejs", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/homepagejs.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('GENRIGHT', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            ' ----------------------------------------------------------------------   

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Name.'); return; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Window Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' -----------------Call Frame-------------------------------------------
            sbScript.Append("function callframe(jprowid) {" & vbNewLine)
            sbScript.Append("var strParam;" & vbNewLine)
            sbScript.Append("strParam = 'GenID=" & strGenID & "&MainID=" & strMainID & "';" & vbNewLine)
            sbScript.Append("strParam = strParam + ((jprowid=='ADD') ? '' : '&pRowID='+jprowid);" & vbNewLine)
            sbScript.Append("strParam = strParam + '&GenTypeID=" & strGenTypeID & "&OptionID=" & strOptionID & "&Privilege=" & intIsPrivilege & "';" & vbNewLine)

            sbScript.Append("if(" & intIsPrivilege & " > 0)" & vbNewLine)
            sbScript.Append("strParam = strParam + '&CommunityID=" & strCommunityID & "';" & vbNewLine)
            sbScript.Append("else" & vbNewLine)
            sbScript.Append("strParam = strParam + '&CommunityID = ';" & vbNewLine)

            sbScript.Append("strParam = strParam + ((jprowid=='ADD') ? '&mode=1' : '&mode=0');	" & vbNewLine)
            sbScript.Append("if(IsBlank('jprowid') && IsBlank('strgenID')) { }" & vbNewLine)
            sbScript.Append("else OpenFormParamEx('" & strDetailForm & "', strParam, " & strWindowFormat & ", '');" & vbNewLine)
            '        //window.open("<%=strDetailForm%>" + strParam,<%=strWindowFormat%>);			
            sbScript.Append("}" & vbNewLine)

            ' ----------------------------------------------------------------------'

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            sbScript.Append(" switch (" & intActionOnLoad & ") {" & vbNewLine)
            sbScript.Append("	case 1:	" & vbNewLine)
            sbScript.Append("	    break;" & vbNewLine)
            sbScript.Append("   default:" & vbNewLine)
            sbScript.Append("		if(GetObjectByID('txtSearch')!=null)" & vbNewLine)
            ''document.Form1.txtSearch.focus();
            sbScript.Append("       SetAttributeByID('txtSearch', '', 'focus', '');}" & vbNewLine)

            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
