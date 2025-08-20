Namespace BuyerEaseBH
    Partial Class GoToPage
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public DicCapFxn As DictionaryCaption
        Dim sC1Win, arrParam(), intDicCaption As String

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(GoToPage))
            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            intDicCaption = Val(Request("DicCaption"))
            arrParam = Trim(Request("ParamString")).Split("|")
            If arrParam.Length < 10 Then ReDim Preserve arrParam(9)

            If intDicCaption > 0 Then DicCapFxn.LoadDictionaryCaption("00")

            Me.Title = IIf(intDicCaption > 0, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~73") & "...", "Go To Page...")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

#Region " Display Dialog "
        Public Sub DisplayDialog()
            Response.Write("<table cellspacing ='0' cellpadding='0' width='320px' align='center' border='0'>")

            ' Page No.
            Response.Write("<tr style='height:20'><td colspan='5' class='silver questext2 Bold' >&nbsp;" & IIf(intDicCaption > 0, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~73"), "Go To Page") & "&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td width='1%' colspan='1' class='BorderLeft questext2'>&nbsp;</td>")
            Response.Write("<td nowrap width='10%' colspan='1' align='right' class='questext2'>&nbsp;" & IIf(intDicCaption > 0, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~76"), "No.") & "&nbsp;</td>")
            Response.Write("<td nowrap width='6%' colspan='1' align='left' class='questext2'>")
            Response.Write("<input type='text' name='txtSelectedPage' id='txtSelectedPage' value='" & Val(arrParam(0)) + 1 & "' onblur='CheckSelectedPage()' class='InpputBorder questext2' style='width: 50px; Text-align:right' />")
            Response.Write("<input type='hidden' name='txtTotalPages' id='txtTotalPages' value='" & Val(arrParam(1)) & "' />")
            Response.Write("</td>")
            Response.Write("<td width='81%' colspan='2' class='BorderRight questext2'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='5' class='FourPX BorderTop'>&nbsp;</td></tr>")

            ' String
            If Trim(arrParam(3)) <> "" Then
                Response.Write("<tr style='height:20'><td colspan='5' class='silver questext2 Bold' >&nbsp;" & IIf(intDicCaption > 0, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~75"), "Go to Page containing") & "&nbsp;</td></tr>")
                Response.Write("<tr>")
                Response.Write("<td width='1%' colspan='1' class='BorderLeft questext2'>&nbsp;</td>")
                Response.Write("<td nowrap width='10%' colspan='1' align='right' class='questext2'>&nbsp;" & Trim(arrParam(3)) & "&nbsp;</td>")
                Response.Write("<td nowrap width='86%' colspan='2' align='left' class='questext2'>")
                Response.Write("<input type='text' name='txtSearchString' id='txtSearchString' value='' class='InpputBorder questext2' style='width: 100%' />")
                Response.Write("</td>")
                Response.Write("<td width='1%' colspan='1' class='BorderRight questext2'>&nbsp;</td>")
                Response.Write("</tr>")
                Response.Write("<tr><td colspan='5' class='FourPX BorderTop'>&nbsp;</td></tr>")
            End If

            ' Page Size
            Response.Write("<tr style='height:20'><td colspan='5' class='silver questext2 Bold' >&nbsp;" & IIf(intDicCaption > 0, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~77"), "Show Rows per Page") & "&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td width='1%' colspan='1' class='BorderLeft BorderTop questext2'>&nbsp;</td>")
            Response.Write("<td nowrap width='10%' colspan='1' align='right' class='BorderTop questext2'>&nbsp;" & IIf(intDicCaption > 0, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~74"), "Page Size") & "&nbsp;</td>")
            Response.Write("<td nowrap width='6%' colspan='1' align='left' class='BorderTop questext2'>")
            Response.Write("<input type='text' name='txtPageSize' id='txtPageSize' value='" & Val(arrParam(2)) & "' onblur='CheckPageSize()' class='InpputBorder questext2' style='width: 50px; Text-align:right' />")
            Response.Write("</td>")
            Response.Write("<td width='81%' colspan='2' class='BorderTop BorderRight questext2'>&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='5' class='FourPX BorderTop'>&nbsp;</td></tr>")

            Response.Write("<tr>")
            Response.Write("<td align='center' class='questext2' colspan='5'>")
            Response.Write("<input id='btnSelect' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='" & IIf(intDicCaption > 0, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~33"), "Select") & "' name='btnSelect' onclick='javascript:SetPageValue()' />")
            Response.Write("<input id='btnExit' class='InputButtonBorder XXSmall' style='WIDTH: 60px; HEIGHT: 20px' type='button' value='" & IIf(intDicCaption > 0, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~99"), "Exit") & "' name='btnExit' onclick='javascript:jsC1Window_Hide(" & Chr(34) & sC1Win & Chr(34) & ")' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder
            Dim strValue As String

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.GoToPage,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('GOTOPAGE', GoToPage, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- Validate Form Values --------------------------------------------
            sbScript.Append("function CheckSelectedPage() {" & vbNewLine)
            sbScript.Append("   var jSelectedPage, jTotalPages;" & vbNewLine)
            sbScript.Append("   jTotalPages = getInteger(GetValueByID('txtTotalPages'));" & vbNewLine)
            sbScript.Append("   jSelectedPage = getInteger(GetValueByID('txtSelectedPage'));" & vbNewLine)
            sbScript.Append("   if(jSelectedPage < 1) jSelectedPage = 1;" & vbNewLine)
            sbScript.Append("   if(jSelectedPage > jTotalPages) jSelectedPage = jTotalPages;" & vbNewLine)
            sbScript.Append("   SetValueByID('txtSelectedPage','',jSelectedPage);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function CheckPageSize() {" & vbNewLine)
            sbScript.Append("   var jPageSize;" & vbNewLine)
            sbScript.Append("   jPageSize = getInteger(GetValueByID('txtPageSize'));" & vbNewLine)
            sbScript.Append("   if(jPageSize < 1) jPageSize = " & Val(CommonFxn.User.UserPreferences.Item("PageSize")) & ";" & vbNewLine)
            sbScript.Append("   SetValueByID('txtPageSize','',jPageSize);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function SetPageValue() {" & vbNewLine)
            sbScript.Append("   var jSelectedPage, jPageSize, jSearchString, sBtn;" & vbNewLine)

            sbScript.Append("   sBtn = '" & Trim(arrParam(4)) & "';" & vbNewLine)
            sbScript.Append("   if(IsBlank(sBtn)) sBtn = 'btnPageReload';" & vbNewLine)

            sbScript.Append("   CheckSelectedPage();" & vbNewLine)
            sbScript.Append("   CheckPageSize();" & vbNewLine)

            sbScript.Append("   jSelectedPage = getInteger(GetValueByID('txtSelectedPage')) - 1;" & vbNewLine)
            sbScript.Append("   jPageSize =  getInteger(GetValueByID('txtPageSize'));" & vbNewLine)
            sbScript.Append("   jSearchString = GetValueByID('txtSearchString');" & vbNewLine)

            If Trim(sC1Win) <> "" Then
                sbScript.Append("       SetParentWindowValueByID('hdSelectedPage','',jSelectedPage);" & vbNewLine)
                sbScript.Append("       SetParentWindowValueByID('hdPageSize','',jPageSize);" & vbNewLine)
                sbScript.Append("       SetParentWindowValueByID('hdSearchPageForString','',jSearchString);" & vbNewLine)
                sbScript.Append("       SetParentWindowAttributeByID(sBtn,'','click','');" & vbNewLine)
            Else
                sbScript.Append("       SetParentValueByID('hdSelectedPage','',jSelectedPage);" & vbNewLine)
                sbScript.Append("       SetParentValueByID('hdPageSize','',jPageSize);" & vbNewLine)
                sbScript.Append("       SetParentValueByID('hdSearchPageForString','',jSearchString);" & vbNewLine)
                sbScript.Append("       SetParentAttributeByID(sBtn,'','click','');" & vbNewLine)
            End If
            sbScript.Append("   jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '360~" & IIf(Trim(arrParam(3)) <> "", "200", "180") & "'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', '" & IIf(intDicCaption > 0, DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseAndSecondLanguage, "00~73") & "...", "Go To Page...") & "'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(350, " & IIf(Trim(arrParam(3)) <> "", "200", "180") & ", true); " & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
