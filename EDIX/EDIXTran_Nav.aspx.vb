Namespace BuyerEaseBH

    Partial Class EDIXTran_Nav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl, dtConfig As DataTable

        Public strOptionID As String
        Public strProfileID, strEDITypeID, arrStr(), strStartDate, strEndDate, strRemoveStatus, strValue As String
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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIXTran_Nav))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strProfileID = Trim(Request("ProfileID"))
            strEDITypeID = Trim(Request("EDIType"))

            hdDateFrom.Value = IIf(Trim(Request("hdDateFrom2")) <> "", Trim(Request("hdDateFrom2")), IIf(Trim(hdDateFrom.Value) <> "", hdDateFrom.Value, Trim(Request("StartDate"))))
            hdDateTo.Value = IIf(Trim(Request("hdDateTo2")) <> "", Trim(Request("hdDateTo2")), IIf(Trim(hdDateTo.Value) <> "", hdDateTo.Value, Trim(Request("EndDate"))))

            intFilter = Val(Request("ShowFilter"))
            intFilter = IIf(intFilter > 5, 2, 7)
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

            ' ----- Set Attributes ---------------------------------------------
            btnAutoProcess.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002")
            btnAutoSkip.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")

            btnProcess.Attributes.Add("onclick", "return CheckItemSelection('This shall PROCESS the selected transactions.\n\nPlease Confirm?')")
            btnSkip.Attributes.Add("onclick", "return CheckItemSelection('This shall SKIP the selected transactions.\n\nPlease CONFIRM?')")
            btnRework.Attributes.Add("onclick", "return CheckItemSelection('This shall skipped transactions to revive.\n\nPlease CONFIRM?')")
            ' ------------------------------------------------------------------

            FillData()
            lblErrorMsg.Text = ""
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
            btnProcess.Visible = False : btnSkip.Visible = False : btnRework.Visible = False

            ' ------- Load Data ---------------------------------------------------------
            strSql = " EXEC EDIX_Trx_LoadNav @ProfileID='" & Trim(strProfileID) & "', @EDIType='" & Trim(strEDITypeID) & "', " & _
                "  @TranType=" & intFilter & ", @recUser='" & CommonFxn.User.ID & "' "
            If Not String.IsNullOrEmpty(hdDateFrom.Value) Then
                strSql &= ", @StartDate= " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, 0) & " "
            End If
            If Not String.IsNullOrEmpty(hdDateTo.Value) Then
                strSql &= ", @EndDate = " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, 0) & " "
            End If
            If cboColumnDescr.Items.Count > 0 And Trim(txtSearch.Value) <> "" Then
                strValue = " [" + cboColumnDescr.SelectedValue + "] like '" & Replace(Trim(txtSearch.Value), "'", "''") & "%' "
                strSql &= ", @AdditionalWhere = '" & Replace(Trim(strValue), "'", "''") & "' "
            End If
            ' ---------------------------------------------------------------------------

            ' --------Execute------------------------------------------------------------
            Dataset = CommonFxn.GetData(strSql)
            If IsNothing(Dataset) Then Exit Sub
            If Dataset.Tables.Count < 2 Then Exit Sub
            If Dataset.Tables(0).Rows.Count < 1 Then Exit Sub
            dtConfig = Dataset.Tables(0)
            dtDtl = Dataset.Tables(1)
            ' ------------------------------------------------------------------------------

            ' --- Set Form Caption ---------------------------------------------------------
            ltlFormCaption.Text = Trim(dtConfig.Rows(0).Item("ProfileName")) & " - " & Trim(dtConfig.Rows(0).Item("EDITypeDescr")) & " "
            btnProcess.Visible = dtDtl.Rows.Count > 0 And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "002") And intFilter <> 7
            btnSkip.Visible = dtDtl.Rows.Count > 0 And CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031") And intFilter <> 7
            btnRework.Visible = btnSkip.Visible
            ' ------------------------------------------------------------------------------

            ' --- Fill Search Combo --------------------------------------------------------
            If Not Page.IsPostBack Then
                FrontObject.FillDropDown(cboColumnDescr, Dataset.Tables(0), "ColumnDisplayName", "FieldName")
            End If
            ' ------------------------------------------------------------------------------

            ' --- To Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(dtDtl.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ------------------------------------------------------------------------------

        End Sub
        Public Sub FillGrid()
            If IsNothing(dtDtl) Then Exit Sub
            'If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim j, k As Integer
            Dim strValue, strAnchorEDIFile As String
            Dim blnSelect As Boolean

            blnSelect = btnProcess.Visible Or btnSkip.Visible Or btnRework.Visible Or intFilter <> 7

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap width='2%' colspan='2' align='center' valign='middle' class='silver BorderLeftSilver BorderTopSilver XXSmall Bold'>Sr. No.</td>")
            For k = 0 To dtConfig.Rows.Count - 1
                Response.Write("<td align='center' valign='middle' class='silver BorderLeftWhite BorderTopSilver XXSmall Bold'>" & Trim(dtConfig.Rows(k).Item("ColumnDisplayName")) & "</td>")
            Next
            Response.Write("<td nowrap width='2%' align='center' valign='middle' class='silver BorderLeftWhite BorderTopSilver BorderRightSilver XXSmall Bold'>&nbsp;")
            If blnSelect Then
                Response.Write("Select&nbsp;")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkSelect, this.checked)'/>")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            '-------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            Dim intStartRow, iMapStatus, iAlign As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                strAnchorEDIFile = ""
                'strAnchorEDIFile = "ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                '    & "/Output/EDIXFiles/" & Trim(dtDtl.Rows(j).Item("pRowID")) & "." & Trim(dtDtl.Rows(j).Item("EDIFileExtn")) & Chr(34) & ")"

                If Not IsDBNull(dtDtl.Rows(j).Item("recProcessDt")) Then
                    iMapStatus = 7
                ElseIf Not IsDBNull(dtDtl.Rows(j).Item("recSkipDt")) Then
                    iMapStatus = 9
                Else : iMapStatus = Val(dtDtl.Rows(j).Item("IsMapped"))
                End If

                Response.Write("<tr>")

                ' Status Icon
                Response.Write("<td nowrap width='1%' align='center' valign='top' class='BorderLeftSilver BorderTop questext2'>")
                strValue = IIf(iMapStatus = 9, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.CrossGrey), _
                               IIf(iMapStatus = 7, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.AcceptIcon), _
                                   IIf(iMapStatus = 2, FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.Hourglass), FrontObject.GetIcon(BuyerEaseBH.FrontCommon.IconInfoTypeEnum.HourglassMinus))))
                Response.Write("&nbsp;<img src='" & strValue & "' />")
                Response.Write("&nbsp;</td>")

                ' Sr No.
                Response.Write("<td nowrap width='1%' align='right' valign='top' class='BorderTop questext2'>" & (j + 1) & ".</td>")

                ' ----- Dynamic Columns --------------------------------------------------------------------
                For k = 0 To dtConfig.Rows.Count - 1
                    strValue = "" : iAlign = 0
                    Try
                        If UCase(Trim(dtConfig.Rows(k).Item("DataType"))) = "D" Then
                            strValue = CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item(Trim(dtConfig.Rows(k).Item("FieldName"))), 0)
                        ElseIf UCase(Trim(dtConfig.Rows(k).Item("DataType"))) = "N" Then
                            iAlign = 2 : strValue = Format(dtDtl.Rows(j).Item(Trim(dtConfig.Rows(k).Item("FieldName"))), "##,##0.####")
                        Else
                            strValue = Trim(dtDtl.Rows(j).Item(Trim(dtConfig.Rows(k).Item("FieldName"))))
                        End If
                    Catch ex As Exception
                    End Try

                    Response.Write("<td align='" & IIf(iAlign = 2, "right", "left") & "' " _
                        & " valign='top' class='BorderLeft BorderTop questext2'>" & IIf(Trim(strValue) <> "", Trim(strValue), "&nbsp;") & "</td>")
                Next
                ' ------------------------------------------------------------------------------------------

                ' ----- Add Checkbox -----------------------------------------------------------------------
                Response.Write("<td nowrap width='2%' align='center' valign='middle' class='BorderLeft BorderTop BorderRightSilver questext2'>")
                If blnSelect And iMapStatus <> 7 Then
                    Response.Write("<input type='checkbox' name='chkSelect' id='chkSelect' value='" & Trim(dtDtl.Rows(j).Item("pRowID")) & "' />")
                Else : Response.Write("&nbsp;")
                End If
                Response.Write("</td>")
                ' ------------------------------------------------------------------------------------------

                Response.Write("</tr>")
            Next

            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (3 + dtConfig.Rows.Count) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Process & Skip Selected Transactions "
        Protected Sub btnSelected_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick, btnSkip.ServerClick, btnRework.ServerClick
            Dim strIDs, strQry As String

            strIDs = Request("chkSelect")
            If Trim(strIDs) = "" Then Exit Sub

            If UCase(sender.id) = "BTNPROCESS" Then
                strQry = "EXEC  EDIX_AutoProcess @ProfileID = '" & Trim(strProfileID) & "', " _
                    & " @EDI_Type = '" & Trim(strEDITypeID) & "',  @recUser = '" & CommonFxn.User.ID & "', " _
                    & " @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "' "

                If Not String.IsNullOrEmpty(hdDateFrom.Value) Then
                    strQry &= ", @StartDate= " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, 0) & " "
                End If
                If Not String.IsNullOrEmpty(hdDateTo.Value) Then
                    strQry &= ", @EndDate = " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, 0) & " "
                End If
            Else
                strQry = "Update " & Trim(dtConfig.Rows(0).Item("Table_Name")) _
                    & " SET recSkipDt = " & IIf(UCase(sender.id) = "BTNSKIP", "getdate()", "null") & " " _
                    & " Where pRowID in ('" & Replace(strIDs, ",", "','") & "') and recProcessDt is null "
            End If

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                lblErrorMsg.Text = "ERROR while processing request"
                Exit Sub
            End If


            ' -- Refresh Data ----------------------------------------------------
            FillData()
            ' --------------------------------------------------------------------
        End Sub
#End Region

#Region " Server-side buttons "
        Protected Sub btnAutoExec_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnMapStatus.ServerClick, btnAutoMap.ServerClick, btnAutoProcess.ServerClick, btnAutoSkip.ServerClick
            Dim strQry As String

            If Trim(sender.id).ToUpper().StartsWith("BTNMAP") Then
                strQry = "EDIX_Trx_UpdateMapStatus @EDI_Type = '" & Trim(strEDITypeID) & "', "
            ElseIf Trim(sender.id).ToUpper().EndsWith("MAP") Then
                strQry = "EDIX_AutoMap"
            ElseIf Trim(sender.id).ToUpper().EndsWith("PROCESS") Then
                strQry = "EDIX_AutoProcess @EDI_Type = '" & Trim(strEDITypeID) & "', "
            ElseIf Trim(sender.id).ToUpper().EndsWith("SKIP") Then
                strQry = "EDIX_AutoSkip"
            Else
                lblErrorMsg.Text = "Feature not implemented."
                Exit Sub
            End If


            strQry = "EXEC " & strQry & " @ProfileID = '" & Trim(strProfileID) & "', @recUser = '" & CommonFxn.User.ID & "', " & _
                     " @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "' "
            If Not String.IsNullOrEmpty(hdDateFrom.Value) Then
                strQry &= ", @StartDate= " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, 0) & " "
            End If
            If Not String.IsNullOrEmpty(hdDateTo.Value) Then
                strQry &= ", @EndDate = " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, 0) & " "
            End If

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                lblErrorMsg.Text = "Error while updating the transactional data. Please try after some time."
                Exit Sub
            End If


            ' -- Refresh Data ----------------------------------------------------
            FillData()
            ' --------------------------------------------------------------------
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX ---------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIXTran_Nav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' -----------------------------------------------------------------

            ' ---- Include Script Files ---------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' -----------------------------------------------------------------

            ' ---- Initiate JS ------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('EDIXTRAN_NAV', EDIXTran_Nav, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' -----------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

           '--------- Check Item----------------------------------------------
            sbScript.Append(" function CheckItemSelection(jConfirmMessage) { " + vbNewLine)
            sbScript.Append(" var i, chkCount=0; " + vbNewLine)
            sbScript.Append(" if (document.Form1.chkSelect.length == null) { " + vbNewLine)
            sbScript.Append(" if (document.Form1.chkSelect.checked) chkCount += 1; } " + vbNewLine)
            sbScript.Append(" else { for (i=0;i<document.Form1.chkSelect.length;i++) " + vbNewLine)
            sbScript.Append(" { if (document.Form1.chkSelect[i].checked) chkCount += 1; }	} " + vbNewLine)
            sbScript.Append(" if(chkCount < 1) { alert('Select records first'); return false; } " + vbNewLine)
            sbScript.Append(" return ConfirmMessage(jConfirmMessage); } " + vbNewLine)
            '------------------------------------------------------------------

            '----------- View File --------------------------------------------
            sbScript.Append(" function ViewFile(jFileName){ " + vbNewLine)
            sbScript.Append("     window.open(jFileName); } " + vbNewLine)
            '------------------------------------------------------------------

            ' ---- C1 Calendar ------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' -----------------------------------------------------------------

            '----------Page Load-----------------------------------------------
            sbScript.Append(" function pload(){ } " + vbNewLine)
            '------------------------------------------------------------------

            sbScript.Append(" </script> " + vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
