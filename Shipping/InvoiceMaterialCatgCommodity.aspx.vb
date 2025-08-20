Namespace BuyerEaseBH

    Partial Class InvoiceMaterialCatgCommodity
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public ds As New DataSet
        Public dtFormConfig, dtHdr As DataTable
        Public IsSet As Integer
        Public sC1Win, strOptionID, strItemID, strValue, strCSRowID, strInvDtlID, strQry As String
        Public intOpenMode, intMode, intCloseMe, iRowIndex As Int16
        Public intExShowNoShow As FrontCommon.FormContentShow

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
            Ajax.Utility.RegisterTypeForAjax(GetType(InvoiceMaterialCatgCommodity))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            strOptionID = Trim(Request("OptionID"))
            strCSRowID = Trim(Request("CSRowID"))
            strInvDtlID = Trim(Request("sCSDtlID"))
            intMode = Val(Request("intMode"))
            iRowIndex = Request("rowIndex")

            'If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
            '    Session("CommonFxn") = CommonFxn
            '    Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            'End If

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            'If strInvCommodity = "" Then
            '    If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            'End If

            Me.Title = "Invoice PO Commodity"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            'dtFormConfig = FrontObject.GetFormConfig("ITEM_COSTSHEET_MATERIAL_APPLICABILITY")
            BuildClientSideScript()
        End Sub
#Region " Form Config - Collapsible Pabel "
        <System.Web.Services.WebMethod()> _
        Public Shared Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            Dim CommonFxn = HttpContext.Current.Session("CommonFxn")
            Dim FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region
#End Region

#Region " Load Data "
        Private Function LoadDataTables(ByVal strItemHdrID As String) As DataTable
            strQry = ""

            ' ======= Load Sample Request Header Record =======================================================
            strQry = " Select ISNULL(mm.CategoryID,'') As CategoryID, ISNULL(catg.CategoryName,'') as CategoryDs, " & _
                " ISNULL(SUM(cs.Weight), 0.000) As Weight, 0.00 As Price " & _
                " From ItemCostsheet cs " & _
                " Inner Join vwMaterialMst mm On mm.pRowID = cs.MaterialID " & _
                " Inner Join CategoryMst catg On catg.CategoryID = mm.CategoryID " & _
                " Inner Join POItemDtl On POItemDtl.ItemID = cs.ItemID " & _
                " Where cs.ComponentType = 1 AND mm.ItemTypeID = '02' AND POItemDtl.POItemHdrID = '" & strItemHdrID & "' " & _
                " Group By ISNULL(mm.CategoryID,''), ISNULL(catg.CategoryName,'') "

            ' -------------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            LoadDataTables = ds.Tables(0)
        End Function

#End Region

        Public Sub DisplayHeader()

            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            ' --- Form Title --------------------------------------------------
            Response.Write("<tr class='GroupHead' height='22'>")
            Response.Write("<td nowrap colspan='6' align='left'>")
            Response.Write("<a name='Top'>&nbsp;" & Trim(Me.Title) & "&nbsp;" & "</a>&nbsp;</td>")
            Response.Write("<td nowrap colspan='2' align='right'>")
            Response.Write("<input id='btnExit' class='InputTopButton XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='Exit' name='btnExit' onclick='javascript:jsC1Window_Hide(" & Chr(34) & sC1Win & Chr(34) & ")' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------


            ' --- Style Description and Button --------------------------------
            Response.Write("<tr height='22px'>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderLeft BorderRight BorderTop questext2'>&nbsp;PO&nbsp;</td>")
            Response.Write("<td noWrap width='44%' align='left' valign='middle' class='BorderRight BorderTop questext2' id='tdPONo'>&nbsp;</td>")
            Response.Write("<td noWrap width='1%' colspan='3' align='left' valign='middle' class='BorderRight BorderTop questext2'>&nbsp;Item&nbsp;</td>")
            Response.Write("<td noWrap width='44%' align='left' valign='middle' class='BorderRight BorderTop questext2' id='tdCustRef'>&nbsp;</td>")

            Response.Write("<td nowrap width='10%' rowspan='2' colspan='2' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            If intMode > 0 Then
                Response.Write("<input type='button' id='btnCatg_AddRow' name='btnCatg_AddRow' value='' onclick='InvoiceMaterialCatgCommodity_OnSelectedCategory()' class='InputButtonBorder XXSmall' style='width:0px; height:0px; visibility:hidden;'/>")
                Response.Write("<input type='hidden' id='hdCatg_AddRowID' name='hdCatg_AddRowID' value='1' />")
                Response.Write("<input type='hidden' id='hdCatg_AddRowDs' name='hdCatg_AddRowDs' value='2' />")
                Response.Write("<input type='button' id='btnUpdateNow' name='btnUpdateNow' value='Update' onclick='InvoiceMaterialCatgCommodity_Submit()' class='InputButtonBorder XXSmall' style='width:60px; height:20px; margin-right: 4px;' />")
            End If
            Response.Write("</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' --- Price -------------------------------------------------------
            Response.Write("<tr height='22px'>")
            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderLeft BorderRight BorderTop questext2'>&nbsp;Price&nbsp;</td>")
            Response.Write("<td noWrap width='80%' colspan='5' align='left' valign='middle' class='BorderRight BorderTop questext2' id='tdPrice'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr")
            Response.Write("<td noWrap width='100%' colspan='6' align='left' valign='middle'>")
            Response.Write("<input type='hidden' id='hdPrice' name='hdPrice' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------
            If intMode > 0 Then
                Response.Write("<tr><td noWrap colspan='8' class='BorderTop FourPX'>&nbsp;</td></tr>")
                Response.Write("<tr height='22px' >")
                Response.Write("<td noWrap colspan='8' class='BorderSilverTop FourPX silver' align='right' valign='middle' >")
                Response.Write("<a id='ancAdd' href='javascript:jsOpenHelp(" & Chr(34) & "215" & Chr(34) & ", " & Chr(34) & "hdCatg_AddRowDs" & Chr(34) & ", " & Chr(34) & "hdCatg_AddRowID" & Chr(34) & ", " & Chr(34) & "btnCatg_AddRow" & Chr(34) & ", " & Chr(34) & "" & Chr(34) & ", " & Chr(34) & "-1" & Chr(34) & ", " & Chr(34) & "1" & Chr(34) & ")' class='AncHomePage' >Add</a>&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
            End If

            Response.Write("</table>")

            Response.Write("<table name='InvoiceMaterialCatgCommodity_Table' id='InvoiceMaterialCatgCommodity_Table' width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'></table>")

        End Sub
        Public Sub DisplayFooter()
            Response.Write("<table width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")
            Response.Write("<tr height='22px' class='BorderBottom silver' >")
            Response.Write("<td noWrap colspan='3' style='width:35%' class='BorderBottom BorderRight Bold' align='right' valign='middle'>Total&nbsp;:&nbsp;</td>")
            Response.Write("<td noWrap id='tdTotalWeight' class='BorderBottom BorderRight Bold' align='right' valign='middle'>&nbsp;</td>")
            Response.Write("<td noWrap id='tdTotalPrice'class='BorderBottom BorderRight Bold' align='right' valign='middle'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td colspan='5' style='width:100%'>")
            Response.Write("<input type='hidden' id='hdTotalPrice' name='hdTotalPrice' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function AddItem(ByVal strCommodity As String, ByVal strItemHdrID As String) As String
            Dim strAddString As String

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strAddString = ""

            If strCommodity = "" Then

                ' ======= Load Sample Request Header Record =======================================================
                strQry = " Select ISNULL(mm.CategoryID,'') As CategoryID, ISNULL(catg.CategoryName,'') as CategoryDs, " & _
                    " SUM(cs.Weight) As Weight, 0.00 As Price " & _
                    " From ItemCostsheet cs " & _
                    " Inner Join vwMaterialMst mm On mm.pRowID = cs.MaterialID " & _
                    " Inner Join CategoryMst catg On catg.CategoryID = mm.CategoryID " & _
                    " Inner Join POItemDtl On POItemDtl.ItemID = cs.ItemID " & _
                    " Where cs.ComponentType = 1 AND mm.ItemTypeID = '02' AND POItemDtl.POItemHdrID = '" & strItemHdrID & "' " & _
                    " Group By ISNULL(mm.CategoryID,''), ISNULL(catg.CategoryName,'') "

                ' -------------------------------------------------------------------------
                ds = CommonFxn.GetData(strQry)
                dtHdr = ds.Tables(0)

                For iLoop = 0 To dtHdr.Rows.Count - 1
                    ''FrontObject.FixJSText
                    strAddString &= IIf(Trim(strAddString) = "", "", ")ROW(")
                    strAddString &= "InvoiceMaterialCatgCommodity_addItem('" & Trim(dtHdr.Rows(iLoop).Item("CategoryID")) & "', " _
                            & " '" & Replace(Replace(Replace(Trim(dtHdr.Rows(iLoop).Item("CategoryDs")), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") & "', " _
                            & " " & Val(dtHdr.Rows(iLoop).Item("Weight")) & ", " _
                            & " " & Val(dtHdr.Rows(iLoop).Item("Price")) & ");" & vbNewLine
                Next
            Else
                Dim aRow(), aCol() As String
                ' --- Validate -----------------------------------------------
                aRow = Split(Trim(strCommodity), ")ROW(")
                If aRow.Length < 1 OrElse Trim(aRow(0)) = "" Then Return True
                ' ------------------------------------------------------------

                ' --- Insert Mapping -----------------------------------------
                For iRow = 0 To aRow.Length - 1
                    aCol = Split(aRow(iRow), ")COL(")
                    If aCol.Length < 4 Then ReDim Preserve aCol(3)
                    If Trim(aCol(0)) = "" Then Continue For

                    strAddString &= IIf(Trim(strAddString) = "", "", ")ROW(")
                    strAddString &= "InvoiceMaterialCatgCommodity_addItem('" & Trim(aCol(0)) & "', " _
                           & " '" & Replace(Replace(Replace(Trim(Trim(aCol(1))), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") & "', " _
                           & " " & Val(Trim(aCol(2))) & ", " _
                           & " " & Val(Trim(aCol(3))) & ");" & vbNewLine
                Next
            End If
            AddItem = strAddString
        End Function

#Region " Client Side Script "
        Private Function BuildClientSideScript_InvoiceMaterialCatgCommodity() As String

            Dim strSomeScript As String
            strSomeScript = ""

            '' ----- Register AJAX --------------------------------------
            'strSomeScript &= "<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine
            'strSomeScript &= "<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.InvoiceMaterialCatgCommodity,BuyerEaseBH.ashx'></script>" & vbNewLine
            '' ----------------------------------------------------------

            '' ---------- Initialize Grid And Put Heading --------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("InvoiceMaterialCatgCommodityJS", "AddOns/InvoiceMaterialCatgCommodity.js")
            strSomeScript &= "InvoiceMaterialCatgCommodity_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ",'" & sC1Win & "'," & _
                            "'" & strCSRowID & "'," & iRowIndex & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------
            'strSomeScript &= " var str = '', strMsg = '', aRows; "
            'If sC1Win <> "" Then
            '    strSomeScript &= " str = GetParentWindowValueByID('hdInvCommodities_" & iRowIndex & "'); "
            'Else
            '    strSomeScript &= " str = GetParentValueByID('hdInvCommodities_" & iRowIndex & "'); "
            'End If
            'strSomeScript &= " " & vbNewLine 
            'strSomeScript &= " strMsg = AjaxObj.AddItem(str, '" & strCSRowID & "').value; "
            'strSomeScript &= " if(strMsg == null || IsBlank(strMsg)) {"
            'strSomeScript &= "  }"
            'strSomeScript &= " else {"
            'strSomeScript &= " aRows = strMsg.split(')ROW('); "
            'strSomeScript &= " for (i = 0; i < aRows.length; i++) {"
            'strSomeScript &= "    eval(aRows[i]);"
            'strSomeScript &= "   } "
            'strSomeScript &= "  }"
            ' ------------------------------------------------------------
            strSomeScript &= "     InvoiceMaterialCatgCommodity_AddDefaultItem();"
            'strSomeScript &= " InvoiceMaterialCatgCommodity_Footer();" 
            strSomeScript &= " InvoiceMaterialCatgCommodity_CalcTotalWeight();"
            strSomeScript &= " InvoiceMaterialCatgCommodity_CalcTotalPrice();"
            '' --------------------------------------------------------------------------------------------
            'strSomeScript &= "InvoiceMaterialCatgCommodity_SetIndex(InvoiceMaterialCatgCommodity_Heading_Rows);" & vbNewLine

            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.InvoiceMaterialCatgCommodity,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('InvoiceMaterialCatgCommodity', InvoiceMaterialCatgCommodity, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------    

            '' ---- Commodity Applicability -----------------------------------------
            sbScript.Append(BuildClientSideScript_InvoiceMaterialCatgCommodity() & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '500~400'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', '" & FrontObject.FixJSText(Me.Title) & "'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(500, 400, true); " & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------            
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
