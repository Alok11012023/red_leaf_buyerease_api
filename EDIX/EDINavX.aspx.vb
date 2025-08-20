Namespace BuyerEaseBH

    Partial Class EDINavX
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl As DataTable
        Public strOptionID, arrStr() As String
        Public strStartDate, strEndDate As Date
        Public strEDITypeDs, strFileLogID As String
        Public intFilter, intOpenMode As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDINavX))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Val(Request("OpenMode"))
            intFilter = Val(Request("hdShowFilter"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            btnProcess.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
            btnSkip.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")

            If Not String.IsNullOrEmpty(Trim(Request("hdDateFrom2"))) Then hdDateFrom.Value = Trim(Request("hdDateFrom2"))
            If Not String.IsNullOrEmpty(Trim(Request("hdDateTo2"))) Then hdDateTo.Value = Trim(Request("hdDateTo2"))

            If Not Page.IsPostBack Then
                hdDateFrom.Value = Request("StartDate")
                hdDateTo.Value = Request("EndDate")
                FillPeriod()
                intFilter = 1
                If Not FillProfileType() Then Response.Redirect(CommonFxn.GErrorPage)
                cboProfileType_SelectedIndexChanged(sender, e)

                btnMap.Attributes.Add("onclick", "javascript:CallAutoFnc('Mapping')")
                btnProcess.Attributes.Add("onclick", "javascript:CallAutoFnc('Processing')")
                btnSkip.Attributes.Add("onclick", "javascript:CallAutoFnc('Skipping')")
            End If
            '--------------------------------------------------------------------------------------------------------------------

            If cboProfileType.Items.Count < 1 Then Response.Redirect(CommonFxn.GErrorPage)
            Me.Title = "Electronic Data Interchange"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub FillPeriod()
            ' ---- Month-To-Date ---------------------------------------------------------
            Dim dtSome As DateTime
            dtSome = IIf(hdDateTo.Value <> "", hdDateTo.Value, DateTime.Now)
            hdDateTo.Value = CommonFxn.DateCheck.DateToString(dtSome, 0)
            If (hdDateFrom.Value <> "") Then
                dtSome = hdDateFrom.Value
            Else
                If dtSome.Day < 5 Then dtSome = dtSome.AddMonths(-1)
                dtSome = dtSome.AddDays(0 - dtSome.Day)
            End If
            hdDateFrom.Value = CommonFxn.DateCheck.DateToString(dtSome, 0)

            ' ----------------------------------------------------------------------------

        End Sub
        Private Function FillProfileType() As Boolean
            If Page.IsPostBack Then Return True

            Dim strQry As String

            ' ---- Fill Profile for the EDI Type selected -------------------------------
            strQry = " SELECT DISTINCT ph.ProfileID, ph.ProfileName " & _
                    " From  sysEDIProfileHdr ph " & _
                    " INNER JOIN sysData22 sd on  ph.EDI_Type = sd.MainID " & _
                    "     Where sd.GenID='61' AND PATIndex('%'+ph.ProfileID+'%','" & Trim(CommonFxn.GetCaptionValue(44, "")) & "') > 0 " & _
                    "       Order by ProfileName Desc "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset.Tables(0).Rows.Count < 1 Then Return False
            ' ---------------------------------------------------------------------------
            FrontObject.FillDropDown(cboProfileType, Dataset.Tables(0))
            cboProfileType.Visible = cboProfileType.Items.Count > 1
            If cboProfileType.Items.Count > 0 Then cboProfileType.SelectedIndex = 0
            Return True
        End Function
        Private Sub cboProfileType_SelectedIndexChanged(ByVal sender As Object, ByVal e As System.EventArgs) Handles cboProfileType.SelectedIndexChanged, btnSearchGo.ServerClick
            FillData()
        End Sub
#End Region

#Region " Fill Data "
        Private Sub FillData()
            Dim strSql As String

            ' ------- Load Data From SP ----------------------------------------------
            strSql = " Exec EDIX_Nav  @ProfileID = '" & Trim(cboProfileType.SelectedValue) & "' "
            If Not String.IsNullOrEmpty(hdDateFrom.Value) Then
                strSql &= " , @StartDate = " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, 0) & " "
            End If
            If Not String.IsNullOrEmpty(hdDateTo.Value) Then
                strSql &= " , @EndDate = " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, 0) & " "
            End If
            Dataset = CommonFxn.GetData(strSql)
            If IsNothing(Dataset) Then Exit Sub
            If Dataset.Tables.Count < 1 Then Exit Sub
            ' -----------------------------------------------------------------------
            dtDtl = Dataset.Tables(0)
        End Sub
        Public Sub FillGrid()
            If IsNothing(dtDtl) Then Exit Sub
            If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim j, iVal As Integer
            Dim sGroupID, strValue, strAnchorString As String
            Dim blGroupPrinted As Boolean

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            j = 0 : sGroupID = ""
            While j < dtDtl.Rows.Count
                sGroupID = Trim(dtDtl.Rows(j).Item("GroupID"))
                blGroupPrinted = False

                Do While j < dtDtl.Rows.Count
                    If Trim(dtDtl.Rows(j).Item("GroupID")) <> Trim(sGroupID) Then Exit Do

                    If Val(dtDtl.Rows(j).Item("numData1")) > 0 Or intFilter < 1 Then

                        ' --------- Group Heading -----------------------------
                        If Not blGroupPrinted Then
                            Response.Write("<tr>")
                            Response.Write("<td nowrap width='30%' colspan='2' align='left' valign='middle' class='yellow BorderLeftSilver BorderTopSilver SmallCaps Bold'>")
                            Response.Write("&nbsp;" & Trim(dtDtl.Rows(j).Item("GroupDs")) & "&nbsp;")
                            Response.Write("</td>")

                            If FrontObject.ComputeDataTable(dtDtl, "SUM(numData1)", "GroupID = '" + sGroupID + "'") > 0 Then
                                strValue = IIf(Val(sGroupID) = 20, "File(s) having error(s)", IIf(Val(sGroupID) = 10, "Pending to process", "Pending to map"))
                            Else : strValue = "&nbsp;"
                            End If
                            Response.Write("<td nowrap width='10%' align='right' valign='middle' class='yellow BorderTopSilver XXSmall Bold'>" & strValue & "</td>")

                            If FrontObject.ComputeDataTable(dtDtl, "SUM(numData0)", "GroupID = '" + sGroupID + "'") > 0 Then
                                strValue = IIf(Val(sGroupID) = 20, "File(s) imported", "Rule to Skip")
                            Else : strValue = "&nbsp;"
                            End If
                            Response.Write("<td nowrap width='10%' align='right' valign='middle' class='yellow BorderTopSilver XXSmall Bold'>" & strValue & "</td>")

                            Response.Write("<td nowrap width='50%' align='left' valign='middle' class='yellow BorderRightSilver BorderTopSilver questext2'>&nbsp;&nbsp;&nbsp;&nbsp;</td>")
                            Response.Write("</tr>")
                            blGroupPrinted = True
                        End If
                        ' -----------------------------------------------------

                        ' --- Initialize Variables ----------------------------
                        strAnchorString = "javascript:CallForm(" & Chr(34) & Trim(sGroupID) & Chr(34) & ", " _
                            & " " & Chr(34) & Trim(dtDtl.Rows(j).Item("DetailID")) & Chr(34) & ", " _
                            & " " & Chr(34) & Trim(dtDtl.Rows(j).Item("DetailID2")) & Chr(34) & ", " _
                            & " " & Chr(34) & "##FILTER##" & Chr(34) & " );"
                        ' -----------------------------------------------------

                        ' ---- Print Particulars ------------------------------
                        Response.Write("<tr>")
                        Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderLeftSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;&nbsp;</td>")
                        Response.Write("<td nowrap width='29%' align='left' valign='middle' class='BorderTop questext2'>")
                        Response.Write("<a class='questext' href='" & Replace(Trim(strAnchorString), "##FILTER##", "0") & "'>")
                        Response.Write("" & Trim(dtDtl.Rows(j).Item("DetailDs")) & "</a>&nbsp;")
                        Response.Write("</td>")
                        ' -----------------------------------------------------

                        ' ---- Print Pending Task -----------------------------
                        Response.Write("<td nowrap width='10%' align='right' valign='middle' class='BorderTop questext2'>&nbsp;")
                        iVal = Val(dtDtl.Rows(j).Item("numData1"))
                        If iVal > 0 Then Response.Write("<a class='questext' href='" & Replace(Trim(strAnchorString), "##FILTER##", "9") & "'>")
                        Response.Write("" & IIf(iVal > 0, Format(iVal, "##,##0"), "-") & "</a>&nbsp;&nbsp;&nbsp;&nbsp;")
                        Response.Write("</td>")
                        ' -----------------------------------------------------

                        ' ---- Print Done Task --------------------------------
                        Response.Write("<td nowrap width='10%' align='right' valign='middle' class='BorderTop questext2'>&nbsp;")
                        iVal = Val(dtDtl.Rows(j).Item("numData0"))
                        If (iVal > 0 Or Val(sGroupID) = 10) Then
                            Response.Write("<a class='questext' href='" & Replace(Trim(strAnchorString), "##FILTER##", "1") & "'>")
                        End If
                        Response.Write("" & IIf(iVal > 0, Format(iVal, "##,##0"), IIf(Val(sGroupID) = 10, "-", "&nbsp;")) & "</a>&nbsp;&nbsp;&nbsp;&nbsp;")
                        Response.Write("</td>")
                        ' -----------------------------------------------------

                        ' ---- Print Right Columns ----------------------------
                        Response.Write("<td nowrap width='50%' align='left' valign='middle' class='BorderRightSilver BorderTop questext2'>&nbsp;&nbsp;&nbsp;&nbsp;</td>")
                        Response.Write("</tr>")
                        ' -----------------------------------------------------
                    End If

                    j += 1
                Loop
                ' --------- Group Footeer -----------------------------
                ' -----------------------------------------------------
            End While

            Response.Write("<tr><td width='100%' colspan='5' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region "Ajax"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function AutoExec(ByVal sType As String, ByVal sProfileID As String, ByVal sStartDate As String, ByVal sEndDate As String) As String
            Dim strQry As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If (Trim(sType) = "" Or Trim(sProfileID) = "") Then
                Return "Could not map this value. Please try after some time. "
            End If

            strQry = ""
            If Trim(sType).ToUpper().StartsWith("MAP") Then
                strQry = "EDIX_AutoMap"
            ElseIf Trim(sType).ToUpper().StartsWith("PROCESS") Then
                strQry = "EDIX_AutoProcess"
            ElseIf Trim(sType).ToUpper().StartsWith("SKIP") Then
                strQry = "EDIX_AutoSkip"
            End If

            If Not String.IsNullOrEmpty(strQry) Then
                strQry = "EXEC " & strQry & " @ProfileID = '" & sProfileID & "', @recUser = '" & CommonFxn.User.ID & "', @LocID = '" & CommonFxn.ApplicationValues.Item("Location") & "' "
                If Not String.IsNullOrEmpty(sStartDate) Then
                    strQry &= ", @StartDate= " & CommonFxn.DateCheck.GetStr2DateToSave(sStartDate, 0) & " "
                End If
                If Not String.IsNullOrEmpty(sEndDate) Then
                    strQry &= ", @EndDate = " & CommonFxn.DateCheck.GetStr2DateToSave(sEndDate, 0) & " "
                End If

                If CommonFxn.ExecuteQuery(strQry) < 0 Then Return "Error while " & Trim(sType) & " data. Please try after some time."
            End If

            Return ""
        End Function
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder
            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDINavX,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            ' -------------------- Page Load ----------------------------------------------
            sbScript.Append(" function pload(){ " & vbNewLine)
            sbScript.Append("  InitJS('EDINavX', EDINavX, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " & vbNewLine)
            sbScript.Append(" } ")
            ' -----------------------------------------------------------------------------

            ' -------------------- Exit ---------------------------------------------------
            sbScript.Append(" function exit(){ window.close() ;}" & vbNewLine)
            sbScript.Append(" function Home(){ parent.location='" & CommonFxn.GMainPage & "' ; }" & vbNewLine)
            ' -----------------------------------------------------------------------------

            ' -------------------- Call Forms ---------------------------------------------
            sbScript.Append("function CallForm(jType, jID1, jID2, jFilter){ " & vbNewLine)
            sbScript.Append("   var url='', sParam='';" & vbNewLine)
            sbScript.Append("   sParam = 'OptionID=" & strOptionID & "&ProfileID=" & cboProfileType.SelectedValue & "&StartDate=" & hdDateFrom.Value & "&EndDate=" & hdDateTo.Value & "';" & vbNewLine)
            sbScript.Append("   switch (jType) { " & vbNewLine)
            sbScript.Append("	    case '05': // Masters " & vbNewLine)
            sbScript.Append("           if(jFilter == 1){    " & vbNewLine)
            sbScript.Append("               url = 'EDIRuleListMasterX.aspx?' + sParam + '&MasterType=' + jID1 + '&MasterID=' + jID2 + '&Filter=' + jFilter + ''; }" & vbNewLine)
            sbScript.Append("           else{    " & vbNewLine)
            sbScript.Append("               url = 'EDIMasterMapX.aspx?' + sParam + '&MasterType=' + jID1 + '&MasterID=' + jID2 + '&Filter=' + jFilter + ''; }" & vbNewLine)
            sbScript.Append("           break; " & vbNewLine)
            sbScript.Append("	    case '10': // Transaction " & vbNewLine) '
            sbScript.Append("           if(jFilter == 1){    " & vbNewLine)
            sbScript.Append("               url = 'EDIXTranRuleListMaster.aspx?' + sParam + '&EDIType=' + jID1 + '&Filter=' + jFilter + ''; }" & vbNewLine)
            sbScript.Append("           else{    " & vbNewLine)
            sbScript.Append("               url = 'EDIXTran_Nav.aspx?' + sParam + '&EDIType=' + jID1 + '&Filter=' + jFilter + '';}" & vbNewLine)
            sbScript.Append("           break; " & vbNewLine)
            sbScript.Append("	    case '20': // FileLog " & vbNewLine)
            sbScript.Append("           url = 'EDIFileLogX.aspx?' + sParam + '&EDIType=' + jID1 + '&ShowFilter=' + jFilter + '';" & vbNewLine)
            sbScript.Append("           break; " & vbNewLine)
            sbScript.Append("       default: " & vbNewLine)
            sbScript.Append("           return;" & vbNewLine)
            sbScript.Append("   } // Switch " & vbNewLine)
            sbScript.Append("   window.open(url);" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' -----------------------------------------------------------------------------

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
            ' ----------------------------------------------------------------------------

            ' -------------------- Auto Map & Auto Process --------------------------------
            sbScript.Append(" function CallAutoFnc(sType) {" & vbNewLine)
            sbScript.Append(" var strMsg, p1 = '', p2 = '';" & vbNewLine)
            sbScript.Append(" if(IsBlank(sType)) return false;" & vbNewLine)
            sbScript.Append(" if(!confirm('Are you sure for '+sType+' records?')) return false;" & vbNewLine)

            sbScript.Append("   p1 = jsGetValue(document.Form1.hdDateFrom,0);" & vbNewLine)
            sbScript.Append("   p2 = jsGetValue(document.Form1.hdDateTo,0);" & vbNewLine)

            sbScript.Append(" strMsg = EDINavX.AutoExec(sType,'" & Trim(cboProfileType.SelectedValue) & "',p1,p2).value;  " & vbNewLine)
            sbScript.Append(" if(strMsg != null && !IsBlank(strMsg)) { alert(strMsg); }" & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            ' -----------------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub
#End Region

    End Class

End Namespace
