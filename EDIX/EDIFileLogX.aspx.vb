Namespace BuyerEaseBH

    Partial Class EDIFileLogX
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl As DataTable

        Public strOptionID As String
        Public strProfileID, strEDITypeID, arrStr(), strStartDate, strEndDate, strValue As String
        Public intDtFormat, intOpenMode, intFilter As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer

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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIFileLogX))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strProfileID = Trim(Request("ProfileID"))
            strEDITypeID = Trim(Request("EDIType"))
            If Trim(strEDITypeID) = "" Then strEDITypeID = "UFO"

            hdDateFrom.Value = IIf(Trim(Request("hdDateFrom2")) <> "", Trim(Request("hdDateFrom2")), IIf(Trim(hdDateFrom.Value) <> "", hdDateFrom.Value, Trim(Request("StartDate"))))
            hdDateTo.Value = IIf(Trim(Request("hdDateTo2")) <> "", Trim(Request("hdDateTo2")), IIf(Trim(hdDateTo.Value) <> "", hdDateTo.Value, Trim(Request("EndDate"))))

            intFilter = Val(Request("ShowFilter"))
            intFilter = IIf(intFilter > 5, 1, 0)
            If (Trim(Request("hdShowFilter")) <> "") Then intFilter = Val(Request("hdShowFilter"))
            If UCase(Trim(strEDITypeID)) = "UFO" Then intFilter = 1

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

            strValue = ""
            If intFilter > 0 Then
                strValue = "This shall delete the attachments as well as data log."
            Else : strValue = "This shall delete the attachments, whereas the data shall be maintained."
            End If
            strValue &= "\n\nAre you sure to DELETE the selected File(s)?"
            btnRemove.Attributes.Add("onclick", "return CheckItemSelection('" & strValue & "')")
            FillData()
            Me.Title = "EDI File Log"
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
            btnRemove.Visible = False

            ' ------- Query For Log File-------------------------------------------------
            strSql = " SELECT uf.pRowID, uf.EDIFileName , uf.EDIFileSize, " & _
                " ISNULL(uf.ErrorDetails,'') as ErrorDetails, uf.EDIFileExtn, " & _
                " ISNULL(uf.ImportDt,'') as ImportDt, ISNULL(um.UserName,'') as UploadBy, " & _
                " ISNULL(uf.EDIFileCreationDate,'') as 'CreateDT',  " & _
                " ISNULL(uf.EDIFileModificationDate,'') as 'ModifiedDt', " & _
                " ISNULL((Select Top 1 ft.FileIcon From FileTypes ft " & _
                "           Where ft.FileExtn = Upper(uf.EDIFileExtn)),'') As FileIcon " & _
                " FROM EDIX_UploadFileLog uf " & _
                " LEFT JOIN UserMaster um on um.pUserID = uf.recUser "
            If UCase(Trim(strEDITypeID)) = "UFO" Then
                strSql &= " WHERE uf.EDIProfileID is null "
            Else
                strSql &= " INNER JOIN sysEDIProfileHdr ph On ph.pRowID = uf.EDIProfileID " & _
                    " INNER JOIN sysData22 sd on sd.GenID='61' AND sd.MainID =  ph.EDI_Type " & _
                    " WHERE ph.ProfileID = '" & Trim(strProfileID) & "' And ph.EDI_Type = '" & Trim(strEDITypeID) & "' "
                strSql &= " AND uf.Status = " & IIf(intFilter > 0, "0", "1") & " "
            End If

            If Not String.IsNullOrEmpty(hdDateFrom.Value) Then
                strSql &= "  And uf.ImportDt >= " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateFrom.Value, 0) & " "
            End If
            If Not String.IsNullOrEmpty(hdDateTo.Value) Then
                strSql &= "  And DateAdd(d,-1,uf.ImportDt) < " & CommonFxn.DateCheck.GetStr2DateToSave(hdDateTo.Value, 0) & " "
            End If
            strSql &= " Order by uf.pRowID Desc "
            ' ---------------------------------------------------------------------------

            ' -------- Query For Profile & EDI Type Detail-------------------------------
            strSql &= "           " & Chr(253) & "            "
            strSql &= " SELECT TOP 1 ph.ProfileName, sd.MainDescr As EDI_Type " & _
                " FROM sysEDIprofileHdr ph " & _
                " INNER JOIN sysData22 sd on sd.MainID = ph.EDI_Type " & _
                " WHERE ph.ProfileID='" & strProfileID & "' AND ph.EDI_Type = '" & strEDITypeID & "'"

            Dataset = CommonFxn.GetData(strSql)
            If IsNothing(Dataset) Then Exit Sub
            If Dataset.Tables.Count < 1 Then Exit Sub
            dtDtl = Dataset.Tables(0)
            ' ---------------------------------------------------------------------------

            ' --- Set Form Caption ------------------------------------------------------
            strValue = "Unidentified File(s)"
            If Dataset.Tables.Count > 1 Then
                If Dataset.Tables(1).Rows.Count > 0 Then
                    strValue = Trim(Dataset.Tables(1).Rows(0)("ProfileName")) & " - " & Trim(Dataset.Tables(1).Rows(0)("EDI_Type"))
                End If
            End If
            ltlFormCaption.Text = strValue & " - File Log"
            ' Me.Title = ltlFormCaption.Text
            btnRemove.Visible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") And dtDtl.Rows.Count > 0
            ' ---------------------------------------------------------------------------

            ' --- Compute Total Number of Pages -----------------------------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ---------------------------------------------------------------------------
        End Sub
        Public Sub FillGrid()
            If IsNothing(dtDtl) Then Exit Sub
            'If dtDtl.Rows.Count < 1 Then Exit Sub

            Dim j As Integer
            Dim strValue, strAnchorEDIFile As String
            Dim blnRemove As Boolean

            blnRemove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftSilver BorderTopSilver' Rowspan='2' colspan='2'>File Name</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopSilver' colspan='5'>Statistics</td>")
            If intFilter > 0 Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopSilver' Rowspan='2'>Error Detail</td>")
            End If
            If blnRemove Then
                Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopSilver BorderRightSilver' rowspan='2'>Select")
                If dtDtl.Rows.Count > 1 Then Response.Write("<br /><input type='checkbox' name='chkAll' id='chkAll' value='1' onclick='checkAll(document.Form1.chkRem, this.checked)'/>")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopWhite'>Size</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopWhite'>Date Created</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopWhite'>Date Imported</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopWhite'>Uploaded By</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderLeftWhite BorderTopWhite'>Imported By</td>")
            Response.Write("</tr>")
            '-------------------------------------------------------------------------------------------

            '----------------------------- Columns Value -----------------------------------------------
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To dtDtl.Rows.Count - 1
                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For

                strAnchorEDIFile = "ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                    & "/Output/EDIXFiles/" & Trim(dtDtl.Rows(j).Item("pRowID")) & "." & Trim(dtDtl.Rows(j).Item("EDIFileExtn")) & Chr(34) & ")"


                Response.Write("<tr>")

                ' File Icon
                Response.Write("<td width='1%' class=' BorderLeftSilver BorderTop' align=left valign=top Nowrap>")
                If Trim(dtDtl.Rows(j).Item("EDIFileName")) <> "" Then
                    If Trim(dtDtl.Rows(j).Item("FileIcon")) <> "" Then
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                            & "images/" & Trim(dtDtl.Rows(j).Item("FileIcon"))
                    Else
                        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/clip.gif"
                    End If
                    Response.Write("<img style='CURSOR: pointer' alt='' src='" & strValue & "' onclick='" & strAnchorEDIFile & "' />")
                End If
                Response.Write("&nbsp;</td>")

                ' EDI FIle Name
                Response.Write("<td align='left' valign='top' class='BorderTop questext2'>")
                Response.Write("<a class='questext' href='" & strAnchorEDIFile & "'>" & Trim(dtDtl.Rows(j).Item("EDIFileName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' File Size
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderTop questext2'>")
                Response.Write("" & Format(dtDtl.Rows(j).Item("EDIFileSize") / 1024, "##,##0") & " KB</a>")
                Response.Write("&nbsp;</td>")

                ' Date Created
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderTop questext2'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("CreateDT"), 0, True, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Date Modified 
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderTop questext2'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ModifiedDt"), 0, True, True) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Uploaded by
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderTop questext2'>")
                Response.Write("" & Trim(dtDtl.Rows(j).Item("UploadBy")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Imported by
                Response.Write("<td align='center' valign='top' class='BorderLeft BorderTop questext2'>")
                Response.Write("" & CommonFxn.DateCheck.DateToString(dtDtl.Rows(j).Item("ImportDt"), 0, True, True) & "</a>")
                Response.Write("&nbsp;</td>")

                'Error Details
                If intFilter > 0 Then
                    Response.Write("<td align='left' valign='top' class='BorderLeft BorderTop questext2'>")
                    Response.Write("" & Trim(dtDtl.Rows(j).Item("ErrorDetails")) & "</a>")
                    Response.Write("&nbsp;</td>")
                End If

                'Remove
                If blnRemove Then
                    Response.Write("<td align='center' valign='top' class='BorderLeft BorderTop BorderRightSilver XXSmall'>")
                    Response.Write("<input type=checkbox id=chkRem name=chkRem value='" & dtDtl.Rows(j).Item("pRowID") & "!~|" & Trim(dtDtl.Rows(j).Item("EDIFileExtn")) & "'/>")
                    Response.Write("&nbsp;</td>")
                End If
                Response.Write("</tr>")
            Next

            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (7 + IIf(intFilter > 0, 1, 0) + IIf(blnRemove, 1, 0)) & "'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Delete File "
        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim strQry, arrRow(), arrCheck() As String
            Dim i, intError As Integer

            strQry = Request("chkRem")
            If Trim(strQry) = "" Then Exit Sub
            arrRow = strQry.Split(",")
            For i = 0 To arrRow.Length - 1

                arrCheck = Split(arrRow(i), "!~|")

                intError = CommonFxn.ExecuteQuery("Begin Tran")
                ' -- Delete EDI FIle Log ---------------------------------------------
                If intError >= 0 And intFilter <> 0 Then
                    strQry = " Delete EDIX_UploadFileLog Where  pRowID = '" & arrCheck(0) & "' "
                    intError = CommonFxn.ExecuteQuery(strQry)
                End If
                ' --------------------------------------------------------------------
                ' -- Delete EDI FIle -------------------------------------------------
                If intError >= 0 Then
                    Try
                        strQry = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) _
                            & "EDIXFiles\" & arrCheck(0) & "." & arrCheck(1)
                        IO.File.Delete(strQry)
                    Catch ex As Exception
                        intError = -1
                    End Try
                End If
                ' --------------------------------------------------------------------

                If intError >= 0 Then
                    CommonFxn.ExecuteQuery("COMMIT TRAN")
                Else
                    CommonFxn.ExecuteQuery("RollBack Tran")
                End If
            Next

            ' -- Refresh Data ----------------------------------------------------
            FillData()
            ' --------------------------------------------------------------------
        End Sub
#End Region

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIFileLogX,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('EDIFileLogX', EDIFileLogX, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            '----------Check Item---------------------------------------------------
            sbScript.Append(" function CheckItemSelection(jConfirmMessage) { " + vbNewLine)
            sbScript.Append(" var i, chkCount=0; " + vbNewLine)
            sbScript.Append(" if (document.Form1.chkRem.length == null) { " + vbNewLine)
            sbScript.Append(" if (document.Form1.chkRem.checked) chkCount += 1; } " + vbNewLine)
            sbScript.Append(" else { for (i=0;i<document.Form1.chkRem.length;i++) " + vbNewLine)
            sbScript.Append(" { if (document.Form1.chkRem[i].checked) chkCount += 1; }	} " + vbNewLine)
            sbScript.Append(" if(chkCount < 1) { alert('Select files first'); return false; } " + vbNewLine)
            sbScript.Append(" return ConfirmMessage(jConfirmMessage); } " + vbNewLine)
            '------------------------------------------------------------------

            '----------View Files ---------------------------------------------
            sbScript.Append(" function ViewFile(jFileName){ " + vbNewLine)
            sbScript.Append("     window.open(jFileName); } " + vbNewLine)
            '------------------------------------------------------------------

            '----------Page Load ----------------------------------------------
            sbScript.Append(" function pload(){ } " + vbNewLine)
            '------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------

            sbScript.Append(" </script> " + vbNewLine)
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
