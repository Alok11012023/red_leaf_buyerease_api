Namespace BuyerEaseBH
    Partial Class HologramRequest
        Inherits System.Web.UI.Page
        Protected CommonFxn As CommonLayer.Common
        Protected FrontObject As BuyerEaseBH.FrontCommon
        Protected dtItem, dtCols As DataTable
        Protected intPageSize, intSelectedPage, intTotalPages, IntDtFormat, OpenMode, PO_ColSpan As Integer
        Protected strQry, sValue, strOptionID, strParamString, strParamText, arrParamString(), strJoins As String
        Protected blnShowCommercialInfo, blnLoadUserSelection As Boolean
        Protected ds, dsTemp As DataSet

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

#Region " Form Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            ' ----- Initialize Form Variables ----------------------------------
            Ajax.Utility.RegisterTypeForAjax(GetType(HologramRequest))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            OpenMode = Val(Request("OpenMode"))
            strParamString = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strParamText = FrontObject.FixURL(Trim(Request("ParamText")))
            If Not Page.IsPostBack Then txtSearch.Value = FrontObject.FixURL(Trim(Request("QuickSearchValue")))
            blnLoadUserSelection = OpenMode > 0 AndAlso Val(Request("LoadUserSelection")) > 0

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            ' ------------------------------------------------------------------
            IntDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' -- Advance Search String -----------------------------------------
            If blnLoadUserSelection Then strParamString = FrontObject.LoadUserSelection("HologramRequest", strParamText)
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)

            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))

            If intPageSize < 1 Then intPageSize = 100

            If OpenMode > 0 Then
                intPageSize = 20000     ' for Download only, all records should be downloaded in excel, it is assumed that record will be less than 20,000
            End If
            ' ------------------------------------------------------------------

            If Not IsPostBack Then
                intSelectedPage = 0
                FillData()
            End If
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick, btnRefresh1.ServerClick, btnPageReload.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
            FillData()
        End Sub
#End Region

#Region " Load Data "
        Private Sub FillData()
            Dim strSql, strValue As String

            strSql = "" : strValue = ""

            ' Load Hologram Request
            strSql &= " Select ROW_NUMBER() OVER(ORDER BY list.recAddDt Desc) AS RowNumber, list.pRowID, list.ItemID, " & _
                " itm.ItemDescr, itm.IntroCode, list.Hologram_User, list.recAddDt, list.HologramNo, list.HologramExpiryDt, list.Hologram_EstablishDt, " & _
                " ISNULL((Select Count(*) From OITemp_HologramImages Where HologramID = list.pRowID),0) As ImageCount, " & _
                " (Case ISNULL(list.Status,0) When 0 Then 'Pending' When 1 Then 'Skipped' When 2 Then 'Processed' Else 'Unknown' End) As Status" & _
                " From OITemp_HologramList list " & _
                " Inner Join ItemMst itm On itm.pRowID = list.ItemID " & _
                " Where 1 = 1 "
            

            ' == Advance Search ============================================================================          
     
            ' -- Period ----------------------------------------------
            If Val(arrParamString(24)) > 0 Then
                strValue = IIf(Val(arrParamString(24)) = 1, "recAddDt", "HologramExpiryDt")
                strSql &= " And list." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, list." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "
            End If


            ' -- Status ----------------------------------------------
            If Not arrParamString(27) Is Nothing AndAlso Val(arrParamString(27)) <> 99 Then
                strSql &= " And ISNULL(list.Status,0) = " & Val(arrParamString(27)) & " "     '' 0 - Pending, 1 - Skipped, 2 - Processed
            End If


            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" OrElse Trim(txtSearch.Value) <> "" Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                
                strSql &= " And ( list.HologramNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or itm.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    " Or itm.IntroCode like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                    "   ) "
            End If


            ' -- Selection Criteria ----------------------------------
            strSql &= FrontObject.GetMultiSelectionHelp("list.recAddUser", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp("list.ItemID", Trim(arrParamString(82)))

            ' == End - Advance Search ======================================================================


            strSql = "" & _
                " ;WITH ROW_TABLE AS (" & strSql & " ) " & _
                "   SELECT *, (SELECT Max(RowNumber) FROM ROW_TABLE) As TotalRecords " & _
                "   FROM ROW_TABLE " & _
                "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
                "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
                "   ORDER BY RowNumber "

            ' --- Load Data ------------------------------------------
            ds = CommonFxn.GetData(strSql)
            dtItem = ds.Tables(0)

            ' --------------------------------------------------------

            '' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If ds.Tables(0).Rows.Count > 0 Then intTotalPages = Val(ds.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))

        End Sub
#End Region

#Region " Display Data "
        Public Sub FillGrid()
            If IsNothing(dtItem) Then Exit Sub

            Dim sVal2, ItemID, sPOLink, custEnclLink As String
            Dim maxETD As Object = Nothing

            sPOLink = "" : custEnclLink = "" : ItemID = ""

            Response.Write("<table id='tblHeader' class='tblHeader' cellspacing='0' cellpadding='1' width='100%' border='" & IIf(OpenMode = 0, "0", "1") & "'>")

            ' ---------------- Heading -----------------------------------------------------------------
            FormatGrid()
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Details -----------------------------------------------------------------
            For i = 0 To dtItem.Rows.Count - 1
                If OpenMode = 0 Then
                    sVal2 = "javascript:jsCallMasterForm('SET','" & Trim(dtItem.Rows(i).Item("ItemID")) & "') "
                    sPOLink = "<a class='questions' href = " & sVal2 & ">"
                    'sVal2 = "javascript:jsCallMasterForm(" & Chr(34) & "ENCLOSURES" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(i).Item("CustomerID")) & Chr(34) & "," & Chr(34) & "01" & Chr(34) & "," & Chr(34) & Trim(dtItem.Rows(i).Item("Customer")) & Chr(34) & "," & Chr(34) & "301052000" & Chr(34) & ")"
                    'custEnclLink = "<a class='questions' href = '" & sVal2 & "'>"
                End If

                ' Row start
                Response.Write("<tr id='trPO_" & i.ToString() & "' name='trPO_" & i.ToString() & "' style='height:22px;'>")

                ' Sr. No.
                Response.Write("<td align='middle' valign='middle' class='BorderTopSilver BorderRightSilver questext2' style='background-color:white;'>" & (i + 1).ToString() & "</td>")
             
                ' Item Descr
                Response.Write("<td align='Left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")
                'If ItemID <> Trim(dtItem.Rows(i).Item("ItemID")) Then
                Response.Write(sPOLink & Trim(dtItem.Rows(i).Item("ItemDescr")) & "</a>&nbsp;")
                'End If
                Response.Write("</td>")

                ' Intro Code
                Response.Write("<td align='center' nowrap valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(sPOLink & dtItem.Rows(i).Item("IntroCode") & "</a></td>")

                ' Hologram No
                Response.Write("<td align='Left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(custEnclLink & Trim(dtItem.Rows(i).Item("HologramNo")) & "</a></td>")

                ' Holgram user
                Response.Write("<td align='Left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(sPOLink & Trim(dtItem.Rows(i).Item("Hologram_User")) & "</a></td>")

                ' Expirty Date
                Response.Write("<td align='Left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(sPOLink & CommonFxn.DateCheck.DateToString(dtItem.Rows(i).Item("HologramExpiryDt")) & "</a>&nbsp;</td>")

                ' Establish Date
                Response.Write("<td align='Left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(sPOLink & CommonFxn.DateCheck.DateToString(dtItem.Rows(i).Item("Hologram_EstablishDt")) & "</a>&nbsp;</td>")

                ' Request Date
                Response.Write("<td align='Left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(sPOLink & Convert.ToDateTime(dtItem.Rows(i).Item("recAddDt")).ToString("dd-MMM-yyyy hh:mm tt") & "</a>&nbsp;</td>")

                ' Image Count
                Response.Write("<td align='center' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(sPOLink & Trim(dtItem.Rows(i).Item("ImageCount")) & "</a></td>")

                ' Status
                Response.Write("<td align='Left' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                Response.Write(sPOLink & Trim(dtItem.Rows(i).Item("Status")) & "</a></td>")

                ' CheckBox
                Response.Write("<td align='middle' valign='middle' class='BorderTopSilver BorderRightSilver questext2' style='background-color:white;'>")
                Response.Write("<input type='checkbox' id='chkPO_" & i & "' value='" & Trim(dtItem.Rows(i).Item("pRowID")) & "' /></td>")

                'ItemID = Trim(dtItem.Rows(i).Item("ItemID"))
            Next


            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='11' align='right' valign='middle' class='BorderTopSilver questext2'>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            'Extra row with display none for Header Freeze to work properly, do not delete following <tr> tag
            Response.Write("<tr style='display:none;'>")
            Response.Write("<td nowrap colspan='" & PO_ColSpan & "'>")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")

            Response.Write("</table>")
            ' ------------------------------------------------------------------------------------------
        End Sub

        Private Sub FormatGrid()
            Response.Write("<tr style='height:32px;'>")

            Response.Write("<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class='FirstHeaderCell silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderLeftSilver BorderTopSilver'>Sr. No.</td>")
            Response.Write("<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Item Descr&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Intro Code&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Hologram No&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Hologram User&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Expirty Date&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Establish Date&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Request Date & Time&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;No. Of Images&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class='Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Status&nbsp;</td>")
            Response.Write("<td align='center' valign='middle' style='text-align:center; vertical-align:bottom;' class='FirstHeaderCell silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'><input type='checkbox' id='chkPO' name='chkPO' onchange='javascript:SelectAllChk(this.checked)'/></td>")
            Response.Write("</tr>")
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblMsg.Visible = Trim(str0ErrCode) <> ""
            lblMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Update "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim SaveString = Request("hdSaveString")
            If SaveString <> "" Then
                Dim path = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath)
                path = path.Substring(0, path.Length - 1)
                Dim str = "Exec Process_HologramRequest @BuyerEasePath = '" & path & "'," & _
                    " @HologramIDs = '" & SaveString & "'"
                If CommonFxn.ExecuteQuery(str) < 0 Then
                    ErrorCode2Msg(CommonFxn.ErrObj.ErrorMessage)
                End If
            End If
            FillData()
        End Sub

        Private Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim removeString = Request("hdRemoveString")
            If removeString <> "" Then
                'Dim str = "Delete"
            End If
            FillData()
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX ---------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.HologramRequest,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ----- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("TableLock", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/TableLock.js")
            ' -----------------------------------------------------------------------

            ' ----- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('HOLOGRAMREQUEST', HologramRequest, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ----- Global Variable Intialization for C1 Wondow Object --------------
            sbScript.Append(" _gsC1Win = '" & C1Window1.ClientID & "';" & vbNewLine)
            ' -----------------------------------------------------------------------

            sbScript.Append("function pLoad(){" & vbNewLine)
            sbScript.Append("   document.scrollingElement.scrollTop = " & IIf(Trim(Request("hdTnAPending_ScrollPosY")) = "", 0, Trim(Request("hdTnAPending_ScrollPosY"))) & "; " & vbNewLine)
            sbScript.Append("   document.scrollingElement.scrollLeft = " & IIf(Trim(Request("hdTnAPending_ScrollPosX")) = "", 0, Trim(Request("hdTnAPending_ScrollPosX"))) & "; " & vbNewLine)
            sbScript.Append("   TableLock('tblHeader', 'lockCell', 'Header', 'FirstHeaderCell');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace