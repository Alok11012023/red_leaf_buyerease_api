Namespace BuyerEaseBH

    Partial Class SampleCostsheetMaterialApplicability
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtFormConfig, dtHdr, dtColor, dtSize, dtSizePackHdr, dtSizePackDtl As DataTable
        Public IsSet As Integer
        Public sC1Win, strOptionID, strItemID, strSizePackRowID, strAuditLog, strValue, strCSRowID As String
        Public intOpenMode, intMode, intCloseMe, iColorSizeApplicability, iMaterialHasColor, iRowIndex As Int16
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
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            strOptionID = Trim(Request("OptionID"))
            strCSRowID = Trim(Request("CSRowID"))
            iColorSizeApplicability = Val(Request("ColorSizeApplicability"))
            iMaterialHasColor = Val(Request("MaterialHasColor"))
            intMode = Val(Request("intMode"))
            iRowIndex = Request("rowIndex")

            If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            Me.Title = "Material Applicability for" & IIf((iColorSizeApplicability And 1) = 1, " Color(s)", "") _
                & IIf((iColorSizeApplicability And 3) = 3, " and", "") & IIf((iColorSizeApplicability And 2) = 2, " Size(s)", "")

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("ITEM_COSTSHEET_MATERIAL_APPLICABILITY")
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
            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderLeft BorderRight BorderTop questext2'>&nbsp;Item&nbsp;</td>")
            Response.Write("<td noWrap width='8%' align='left' valign='middle' class='BorderRight BorderTop questext2' id='tdItemCode'>&nbsp;</td>")
            Response.Write("<td noWrap width='70%' colspan='3' align='left' valign='middle' class='BorderRight BorderTop questext2' id='tdItemDescription'>&nbsp;</td>")
            Response.Write("<td noWrap width='10%' align='left' valign='middle' class='BorderRight BorderTop questext2' id='tdItemIntroCode'>&nbsp;</td>")

            Response.Write("<td nowrap width='10%' rowspan='2' colspan='2' align='center' valign='middle' class='BorderRight BorderTop questext2'>")
            If intMode > 0 Then
                Response.Write("<input type='button' id='btnUpdateNow' name='btnUpdateNow' value='Update' onclick='SampleCostsheetMaterialApplicability_Submit()' class='InputButtonBorder XXSmall' style='width:60px; height:20px; margin-right: 4px;' />")
            End If
            Response.Write("</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' --- Material ----------------------------------------------------
            Response.Write("<tr height='22px'>")
            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderLeft BorderRight BorderTop questext2'>&nbsp;Material&nbsp;</td>")
            Response.Write("<td noWrap width='8%' align='left' valign='middle' class='BorderRight BorderTop questext2' id='tdMaterialCode'>&nbsp;</td>")
            Response.Write("<td noWrap width='80%' colspan='4' align='left' valign='middle' class='BorderRight BorderTop questext2' id='tdMaterialDescription'>&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            Response.Write("<tr><td noWrap colspan='8' class='BorderTop FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")

            Response.Write("<table name='SampleCostsheetMaterialApplicability_Table' id='SampleCostsheetMaterialApplicability_Table' width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'></table>")

        End Sub

#Region " Client Side Script "
        Private Function BuildClientSideScript_SampleCostsheetMaterialApplicability() As String

            Dim strSomeScript As String
            strSomeScript = ""

            '' ---------- Initialize Grid And Put Heading --------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("SampleCostsheetMaterialApplicabilityJS", "Scripts/SampleCostsheetMaterialApplicability.js")
            strSomeScript &= "SampleCostsheetMaterialApplicability_setVars(" & intMode & "," & CommonFxn.User.ScreenType & ",'" & sC1Win & "'," & _
                            "'" & strCSRowID & "'," & iRowIndex & "," & iColorSizeApplicability & ", " & iMaterialHasColor & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------
            strSomeScript &= "SampleCostsheetMaterialApplicability_addItem();" & vbNewLine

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
            sbScript.Append(" InitJS('SMPL_COSTSHEET_MATERIAL_APPLICABILITY', PageMethods, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------    

            '' ---- Color Applicability----------------------------------------------
            sbScript.Append(BuildClientSideScript_SampleCostsheetMaterialApplicability() & vbNewLine)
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
