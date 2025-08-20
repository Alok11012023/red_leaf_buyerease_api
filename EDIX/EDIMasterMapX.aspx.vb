Namespace BuyerEaseBH
    Partial Class EDIMasterMapX
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl As DataTable
        Public drConfig As DataRow

        Public strOptionID As String
        Public strRemoveStatus, arrStr(), strStartDate, strEndDate As String
        Public strProfileID, strMasterType, strMasterID As String
        Public intDtFormat, intPageSize, intSelectedPage, intTotalPages, intFilter As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIMasterMapX))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strProfileID = Trim(Request("ProfileID"))
            strMasterType = Trim(Request("MasterType"))
            strMasterID = Trim(Request("MasterID"))

            hdDateFrom.Value = IIf(Trim(Request("hdDateFrom2")) <> "", Trim(Request("hdDateFrom2")), IIf(Trim(hdDateFrom.Value) <> "", hdDateFrom.Value, Trim(Request("StartDate"))))
            hdDateTo.Value = IIf(Trim(Request("hdDateTo2")) <> "", Trim(Request("hdDateTo2")), IIf(Trim(hdDateTo.Value) <> "", hdDateTo.Value, Trim(Request("EndDate"))))

            intFilter = Val(Request("Filter"))
            'intFilter = IIf(intFilter > 5, 2, IIf(intFilter > 0, 1, 0))
            If (Trim(Request("hdShowFilter")) <> "") Then intFilter = Val(Request("hdShowFilter"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)


            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            btnAddMaster.Attributes.Add("onclick", "return CheckItemSelection('This shall automatically ADD to the Masters and map the EDI Data.\n\nPlease Confirm?')")
            btnSkipTransaction.Attributes.Add("onclick", "return CheckItemSelection('This shall skip pending transaction for the selected master.  It shall also SKIP any transaction that shall be imported.\n\nPlease CONFIRM?')")

            FillData()
            Me.Title = "EDI Master Map"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Sub FillData()
            Dim strSql As String
            btnAddMaster.Visible = False : btnSkipTransaction.Visible = False

            ' ------- Query For Load Data-------------------------------------------------
            strSql = " Exec EDIX_MasterMap @ProfileID = '" & Trim(strProfileID) & "', " & _
                " @MasterType = '" & Trim(strMasterType) & "', @MasterID = '" & Trim(strMasterID) & "', " & _
                " @MapStatus = '" & intFilter & "' "

            If Not String.IsNullOrEmpty(hdDateFrom.Value) Then
                strSql &= ", @StartDate = " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, 0) & " "
            End If
            If Not String.IsNullOrEmpty(hdDateTo.Value) Then
                strSql &= ", @EndDate = " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, 0) & " "
            End If
            ' ----------------------------------------------------------------------------

            ' --------Execute---------------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            If IsNothing(Dataset) Then Exit Sub
            If Dataset.Tables.Count < 2 Then Exit Sub
            If Dataset.Tables(1).Rows.Count < 1 Then Exit Sub
            dtDtl = Dataset.Tables(0)
            drConfig = Dataset.Tables(1).Rows(0)
            ' ------------------------------------------------------------------------------

            ' --- Set Form Caption ---------------------------------------------------------
            ltlFormCaption.Text = Trim(drConfig("ProfileName")) & " - " & Trim(drConfig("MasterName")) & " Master"
            ' ------------------------------------------------------------------------------

            btnAddMaster.Visible = dtDtl.Rows.Count > 0 And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "014") And Not Trim(drConfig.Item("AutoInsertFieldSeq")).StartsWith("-1")
            btnSkipTransaction.Visible = dtDtl.Rows.Count > 0 And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031") And Not Trim(drConfig.Item("AutoInsertFieldSeq")).StartsWith("-1")

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------
        End Sub
        Public Sub FillGrid()
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim iAddOnDs As Integer
            Dim blnEdit, blnSelect As Boolean

            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") And Trim(drConfig.Item("HelpID")) <> ""
            blnSelect = btnAddMaster.Visible Or btnSkipTransaction.Visible

            iAddOnDs = 0
            If Trim(drConfig("AssoFieldList")) <> "" Then iAddOnDs = Split(Trim(drConfig("AssoFieldList")), ",").Length

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightWhite XXSmall Bold'>Sr.<br />No.</td>")
            Response.Write("<td nowrap width='55%' colspan='" & (1 + iAddOnDs) & "' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite XXSmall Bold'>Description<br />as per EDI</td>")
            Response.Write("<td nowrap width='2%' colspan='2' align='center' valign='middle' class='silver BorderTopSilver BorderRightWhite XXSmall Bold'>Map to<br />MASTER</td>")
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver BorderTopSilver XXSmall Bold'>&nbsp;")
            If blnSelect Then
                Response.Write("Select&nbsp;")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkSelect, this.checked)'/>")
            End If

            Response.Write("</td>")
            Response.Write("<td nowrap width='40%' align='center' valign='middle' class='silver BorderTopSilver BorderRightSilver XXSmall Bold'>&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------

            Dim intStartRow, j, k As Integer
            Dim strValue, strEDIMasterDs As String

            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strEDIMasterDs = Trim(dtDtl.Rows(j).Item("MasterRowID")) & "!~|" & Trim(dtDtl.Rows(j).Item("ParentID"))
                Response.Write("<tr>")

                ' ----- Sr No. -----------------------------------------------------------------------------
                Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderLeftSilver BorderTop BorderRight questext2'>")
                Response.Write("&nbsp;" & (j + 1) & ".")
                Response.Write("</td>")
                ' ------------------------------------------------------------------------------------------

                ' ----- Particulars ------------------------------------------------------------------------
                strValue = Trim(dtDtl.Rows(j).Item("EDIMasterDs"))
                strEDIMasterDs &= "!~|" & strValue
                Response.Write("<td align='left' valign='top' class='BorderTop BorderRight questext2'>")
                Response.Write("" & IIf(Trim(strValue) = "", "&nbsp;", strValue) & "")
                Response.Write("</td>")
                For k = 0 To iAddOnDs - 1
                    Try
                        strValue = Trim(dtDtl.Rows(j).Item("EDIMasterDs" & k))
                    Catch ex As Exception
                        strValue = ""
                    End Try
                    strEDIMasterDs &= "!~|" & strValue
                    Response.Write("<td align='left' valign='top' class='BorderTop BorderRight questext2'>" & IIf(Trim(strValue) = "", "&nbsp;", strValue) & "</td>")
                Next
                ' ------------------------------------------------------------------------------------------

                ' ----- Help Control -----------------------------------------------------------------------
                Response.Write("<td nowrap width='2%' colspan='2' align='left' valign='top' class='BorderTop BorderRight questext2'>")
                Response.Write("<input type='text' id='txtMasterDs' name='txtMasterDs' width='350' readonly class='InputNoBorder questext2' " _
                    & " value='" & Trim(Replace(dtDtl.Rows(j).Item("MasterDs"), "'", "&#39;")) & "' />")
                If blnEdit Then
                    strValue = ""
                    Response.Write("<img id='imgSelectHelp' name='imgSelectHelp' alt='Map' " _
                        & " style='cursor: pointer' onclick='javascript:OpenHelp(" & (j - intStartRow) & ")' " _
                        & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' /> &nbsp;")
                    Response.Write("&nbsp;")
                    Response.Write("<img id='imgUnMapMaster' name='imgUnMapMaster' alt='Undo' " _
                        & " style='cursor: pointer;" & IIf(Trim(dtDtl.Rows(j).Item("MasterRowID")) = "", "visibility:hidden;", "") & "' " _
                        & " onclick='javascript:SaveMasterID(" & (j - intStartRow) & ",0)' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/undo.gif' />")
                End If
                Response.Write("</td>")
                ' ------------------------------------------------------------------------------------------

                ' ----- Add Checkbox -----------------------------------------------------------------------
                Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderTop questext2'>")
                If blnSelect Then
                    Response.Write("<input type='checkbox' name='chkSelect' id='chkSelect' value='" & Trim(Replace(Replace(strEDIMasterDs, ",", ";"), "'", "&#39;")) & "' " _
                        & " style='" & IIf(Trim(dtDtl.Rows(j).Item("MasterRowID")) <> "", "visibility:hidden;", "") & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
                ' ------------------------------------------------------------------------------------------

                Response.Write("<td nowrap width='40%' align='center' valign='middle' class='BorderTop BorderRightSilver questext2'>&nbsp;")
                Response.Write("<input type='hidden' name='hdMasterRowID'  id='hdMasterRowID' value='" & Trim(dtDtl.Rows(j).Item("MasterRowID")) & "' />")
                Response.Write("<input type='hidden' name='hdMasterOldID'  id='hdMasterOldID' value='" & Trim(dtDtl.Rows(j).Item("MasterRowID")) & "' />")
                Response.Write("<input type='hidden' name='hdMasterParentID'  id='hdMasterParentID' value='" & Trim(dtDtl.Rows(j).Item("ParentID")) & "' />")
                Response.Write("<input type='hidden' name='hdEDIMasterDs'  id='hdEDIMasterDs' value='" & Trim(Replace(dtDtl.Rows(j).Item("EDIMasterDs"), "'", "&#39;")) & "' />")
                Response.Write("<input type='text' id='txtMasterDs2' name='txtMasterDs2' style='width: 0px; height:0px' class='InputNoBorder' value='' " _
                    & " OnFocus='javascript:SaveMasterID(" & (j - intStartRow) & ",1)' />")
                Response.Write("</td>")
                Response.Write("</tr>")
            Next

            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (6 + iAddOnDs) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Add Master And MAP "
        Protected Sub btnAddMaster_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnAddMaster.ServerClick, btnSkipTransaction.ServerClick
            Dim strQry, arrRow(), arrCheck(), strTemp As String
            Dim i As Integer

            strQry = Request("chkSelect")
            If Trim(strQry) = "" Then Exit Sub
            arrRow = strQry.Split(",")
            For i = 0 To arrRow.Length - 1
                arrCheck = Split(arrRow(i), "!~|")
                If arrCheck.Length < 2 Then ReDim Preserve arrCheck(1)

                If Trim(arrCheck(0)) = "" And Trim(arrCheck(2)) <> "" Then

                    If UCase(sender.id) = "BTNSKIPTRANSACTION" Then
                        strTemp = SkipTransaction(Trim(arrCheck(1)), Trim(arrCheck(2)))
                    Else
                        ' Add Master
                        strTemp = AddToMaster(arrCheck)
                    End If

                    strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                        & IIf(Trim(strTemp) <> "", 0, 1) & "`" & Trim(arrCheck(2))
                End If
            Next

            ' -- Refresh Data ----------------------------------------------------
            FillData()
            ' --------------------------------------------------------------------
        End Sub
        Private Function AddToMaster(ByVal strEDIMasterDs As String()) As String
            Dim j, jIdx As Integer
            Dim strRowID, strSuccess, arrParamMap(), arrParam(0) As String

            ' -- Translate Param -------------------------------------------------
            arrParamMap = Trim(drConfig.Item("AutoInsertFieldSeq")).Split(",")
            If strEDIMasterDs.Length < arrParamMap.Length Then ReDim Preserve strEDIMasterDs(arrParamMap.Length - 1 + 2) '' p1 = RowID; p2 Parent ID
            For j = 0 To arrParamMap.Length - 1
                jIdx = Val(arrParamMap(j))
                If Trim(strEDIMasterDs(j + 2)) <> "" Then
                    If arrParam.Length < jIdx + 1 Then ReDim Preserve arrParam(jIdx)
                    arrParam(jIdx) = (Trim(arrParam(jIdx)) & IIf(Trim(arrParam(jIdx)) <> "", " ", "") & Trim(strEDIMasterDs(j + 2))).Replace("'", "")
                End If
            Next
            ' --------------------------------------------------------------------

            ' -- Insert Master ---------------------------------------------------
            strRowID = "" : strSuccess = ""
            Select Case UCase(Trim(strMasterType))
                Case "ASSOHEADER"
                    strSuccess = FrontObject.SaveAssoHeader(strMasterID, arrParam, strRowID)

                Case "ASSOCONTACT"
                    strSuccess = FrontObject.SaveAssoContact(strMasterID, strEDIMasterDs(1), arrParam, strRowID)

                Case "GENMST"
                    strSuccess = FrontObject.SaveGenMst(strMasterID, arrParam, strRowID)
                Case "GENSIZEGROUPMST"
                    strSuccess = FrontObject.SaveGenSizeGroupMst(strMasterID, strEDIMasterDs(1), arrParam, strRowID)

                Case "MATERIALMST"
                    strSuccess = FrontObject.SaveMaterialMst(strMasterID, strEDIMasterDs(1), arrParam, strRowID)
                Case Else
                    Return "Unreconginized Master Type"
            End Select
            ' --------------------------------------------------------------------

            ' -- Map To Master ---------------------------------------------------
            If String.IsNullOrEmpty(strSuccess) And Not String.IsNullOrEmpty(strRowID) Then
                strSuccess = SaveValue2Table(strProfileID, strMasterType, strMasterID, strEDIMasterDs(1), strEDIMasterDs(2), strRowID, "", "", "")
            End If
            ' --------------------------------------------------------------------

            Return strSuccess
        End Function
        Private Function SkipTransaction(ByVal strParentID As String, ByVal strEDIMasterDs As String) As String
            Dim strQry As String
            strQry = " Exec EDIX_RuleList_Update @ProfileID='" & strProfileID & "', " & _
                " @MasterType='" & strMasterType & "', @MasterID='" & strMasterID & "', " & _
                " @ParentID='" & Replace(strParentID, "'", "''") & "', @EDIMasterDs='" & Replace(strEDIMasterDs, "'", "''") & "', " & _
                " @RuleType=0, @Action=3, @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "', @RecUser='" & CommonFxn.User.ID & "' "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return "Could not Skip"

            Return ""
        End Function
#End Region

#Region " Web Method - Map Master "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveValue2Table(ByVal sProfileID As String, ByVal sMasterType As String, ByVal sMasterID As String, _
                ByVal sParentID As String, ByVal sEDIMasterDs As String, ByVal sNew_MasterRowID As String, _
                ByVal sOld_MasterRowID As String, ByVal sStartDate As String, ByVal sEndDate As String) As String
            Dim strQry As String
            If Trim(sProfileID) = "" Or Trim(sMasterType) = "" Or Trim(sEDIMasterDs) = "" Then
                Return "Could not map this value. Please try after some time. "
            End If

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            strQry = " Exec EDIX_AutoMap_Update	 @ProfileID ='" & sProfileID & "', " & _
                " @MasterType = '" & sMasterType & "', @MasterID = '" & sMasterID & "', " & _
                " @ParentID ='" & sParentID & "', @EDIMasterDs ='" & Replace(sEDIMasterDs, "'", "") & "', " & _
                " @New_MasterRowID = '" & sNew_MasterRowID & "', @Old_MasterRowID = '" & sOld_MasterRowID & "', " & _
                " @StartDate = " & CommonFxn.DateCheck.GetStr2DateToSave(sStartDate, 0) & ", " & _
                " @EndDate = " & CommonFxn.DateCheck.GetStr2DateToSave(sEndDate, 0) & ", " & _
                " @RecUser = '" & CommonFxn.User.ID & "', @Query='' "

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                Return "Error on inserting data. Please try after some time."
            End If

            Return ""
        End Function
#End Region

#Region " Client Side Java Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIMasterMapX,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('EDIMasterMapX', EDIMasterMapX, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ------------------- Select Help --------------------------------------------
            sbScript.Append("function OpenHelp(jIdx) { " & vbNewLine)
            sbScript.Append("   var sHelpID='', sSearch='', sParentID='', sIDName='hdMasterRowID', sDsName='txtMasterDs2';" & vbNewLine)
            sbScript.Append("   sHelpID = '" & Trim(drConfig.Item("HelpID")) & "';" & vbNewLine)
            sbScript.Append("   if(IsBlank(sHelpID)) return;" & vbNewLine)
            sbScript.Append("   sParentID = jsGetValue(document.Form1.hdMasterParentID,jIdx);" & vbNewLine)
            sbScript.Append("   sSearch = strTrans('" & Replace(Trim(drConfig.Item("HelpParam")), "'", "\'") & "','##PARENTID##',sParentID);" & vbNewLine)

            sbScript.Append("   if(document.Form1.hdMasterRowID.length != null) {" & vbNewLine)
            sbScript.Append("       sIDName += '[' + jIdx + ']'; sDsName += '[' + jIdx + ']'; " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/helps/HelpForm.aspx?HelpNo='+sHelpID+'&IdField='+sIDName+'&TextField='+sDsName+'&TextAlso=T&HelpType=&FieldIndex=-1&SearchOn='+sSearch+''); " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------------

            ' ------------------- Save Mapping Details -----------------------------------
            sbScript.Append("function SaveMasterID(jIdx, iSelect) {" & vbNewLine)
            sbScript.Append("   var strMsg='', sMasterRowID='', sMasterOldID='', sMasterDs='', sMasterOldDs='', sEDIMasterDs='', sParentID='', sStartDate='', sEndDate='';" & vbNewLine)

            sbScript.Append("   if(iSelect > 0) {" & vbNewLine)
            sbScript.Append("       sMasterDs = jsGetValue(document.Form1.txtMasterDs2,jIdx);" & vbNewLine)
            sbScript.Append("       sMasterRowID = jsGetValue(document.Form1.hdMasterRowID,jIdx);" & vbNewLine)
            sbScript.Append("       sMasterRowID = sMasterRowID.split('|')[0];" & vbNewLine)
            sbScript.Append("       if(IsBlank(sMasterDs)) return;" & vbNewLine)
            sbScript.Append("       jsSetValue(document.Form1.txtMasterDs2,jIdx,'');" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("       jsSetValue(document.Form1.hdMasterRowID,jIdx,sMasterRowID);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   sMasterOldID = jsGetValue(document.Form1.hdMasterOldID,jIdx);" & vbNewLine)
            sbScript.Append("   sMasterOldDs = jsGetValue(document.Form1.txtMasterDs,jIdx);" & vbNewLine)
            sbScript.Append("   jsSetValue(document.Form1.txtMasterDs,jIdx,sMasterDs);" & vbNewLine)

            sbScript.Append("   sEDIMasterDs = jsGetValue(document.Form1.hdEDIMasterDs,jIdx);" & vbNewLine)
            sbScript.Append("   sParentID = jsGetValue(document.Form1.hdMasterParentID,jIdx);" & vbNewLine)

            sbScript.Append("   sStartDate = jsGetValue(document.Form1.hdDateFrom,0);" & vbNewLine)
            sbScript.Append("   sEndDate = jsGetValue(document.Form1.hdDateTo,0);" & vbNewLine)

            sbScript.Append(" strMsg = EDIMasterMapX.SaveValue2Table('" & strProfileID & "', '" & strMasterType & "', '" & strMasterID & "', " _
                & " sParentID, sEDIMasterDs, sMasterRowID, sMasterOldID, sStartDate, sEndDate).value; " & vbNewLine)

            sbScript.Append("   if(!IsBlank(strMsg)) {" & vbNewLine)
            sbScript.Append("       jsSetValue(document.Form1.hdMasterRowID,jIdx,sMasterOldID);" & vbNewLine)
            sbScript.Append("       jsSetValue(document.Form1.txtMasterDs,jIdx,sMasterOldDs);" & vbNewLine)
            sbScript.Append("       alert(strMsg); " & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("       jsSetValue(document.Form1.hdMasterOldID,jIdx,sMasterRowID);" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   sMasterRowID = jsGetValue(document.Form1.hdMasterRowID,jIdx);" & vbNewLine)
            sbScript.Append("   jsSetObjectVisibility(!IsBlank(sMasterRowID), jIdx);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------------

            ' ------------------- Set Image ----------------------------------------------
            sbScript.Append(" function jsSetObjectVisibility(bShow, jIdx) {" & vbNewLine)
            sbScript.Append("   if(document.all.imgUnMapMaster != null && document.all.imgUnMapMaster.length == null) document.all.imgUnMapMaster.style.visibility = (bShow ? '' : 'hidden');" & vbNewLine)
            sbScript.Append("   else if(document.all.imgUnMapMaster != null && document.all.imgUnMapMaster[jIdx] != null) document.all.imgUnMapMaster[jIdx].style.visibility = (bShow ? '' : 'hidden');" & vbNewLine)

            sbScript.Append("   if(document.Form1.chkSelect != null && document.Form1.chkSelect.length == null) document.Form1.chkSelect.style.visibility = (!bShow ? '' : 'hidden');" & vbNewLine)
            sbScript.Append("   else if(document.Form1.chkSelect != null && document.Form1.chkSelect[jIdx] != null) document.Form1.chkSelect[jIdx].style.visibility = (!bShow ? '' : 'hidden');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------------

            ' ------------------- Get & Set Value ----------------------------------------
            sbScript.Append(" function jsGetValue(sObj, jIdx) {" & vbNewLine)
            sbScript.Append("   if(sObj != null && sObj.length == null) return sObj.value;" & vbNewLine)
            sbScript.Append("   else if(sObj != null && sObj[jIdx] != null) return sObj[jIdx].value;" & vbNewLine)
            sbScript.Append("   else return '';" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" function jsSetValue(sObj, jIdx, sVal) {" & vbNewLine)
            sbScript.Append("   if(sObj != null && sObj.length == null) sObj.value = sVal;" & vbNewLine)
            sbScript.Append("   else if(sObj != null && sObj[jIdx] != null) sObj[jIdx].value = sVal;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' -----------------------------------------------------------------------

            '----------Check Item----------------------------------------------------
            sbScript.Append(" function CheckItemSelection(jConfirmMessage) { " + vbNewLine)
            sbScript.Append(" var i, chkCount=0; " + vbNewLine)
            sbScript.Append(" if (document.Form1.chkSelect.length == null) { " + vbNewLine)
            sbScript.Append(" if (document.Form1.chkSelect.checked) chkCount += 1; } " + vbNewLine)
            sbScript.Append(" else { for (i=0;i<document.Form1.chkSelect.length;i++) " + vbNewLine)
            sbScript.Append(" { if (document.Form1.chkSelect[i].checked) chkCount += 1; }	} " + vbNewLine)
            sbScript.Append(" if(chkCount < 1) { alert('Select records first'); return false; } " + vbNewLine)
            sbScript.Append(" return ConfirmMessage(jConfirmMessage); } " + vbNewLine)
            '------------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            ' ------------------- Page Load ----------------------------------------
            sbScript.Append(" function pload(){ " & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace


