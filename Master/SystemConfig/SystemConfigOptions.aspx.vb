Namespace BuyerEaseBH

    Partial Class SystemConfigOptions
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public strOptionID, strSysID As String
        Public intOpenMode As Integer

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

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            strOptionID = Trim(Request("OptionID"))
            intOpenMode = Request("OpenMode")
            CommonFxn = Session("CommonFxn")

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            Me.Title = "System Configuration"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Public Sub DisplaySystemConfig()
            Response.Write("<table width='100%' cellspacing='0' cellpadding='0' border='0' style='height: 18px'>")
            Response.Write("<tr class='GroupHead' height='22'>")
            Response.Write("<td align='left' valign='center' nowrap>&nbsp;System Configuration&nbsp;</td>")
            Response.Write("<td align='right'>&nbsp;")
            If intOpenMode <> 1 Then
                Response.Write("<input class='InputTopButton' style='width: 60px; height: 22px' type='button' value='Home' name='btnHome' id='btnHome' onclick='javascript:home()' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            'Response.Write("<td colspan='2' style='width:100%;height:4px'>&nbsp;")
            'Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td style='width:20%;vertical-align: top'>")
            DisplaySystemConfigOptions()
            Response.Write("</td>")
            Response.Write("<td style='width:80%;vertical-align: top' class='GroupBorderLeft'>")
            Response.Write("<iframe id='iframeConfig' name='iframeConfig' scrolling='yes' frameborder='0' src='' style='width:100%;vertical-align:top'></iframe>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")
        End Sub
        Public Sub DisplaySystemConfigOptions()
            Dim dsSys As DataSet
            Dim dtSys As DataTable
            Dim intLoop, intSubLoop As Integer
            Dim strQry, strURL, strValue As String

            strQry = "Select DISTINCT sys.MainID, sys.MainDescr, sys.Form, sys.numVal1 As OpenMode, sys.SubID " & _
                " From sysData22 sys " & _
                " Inner Join UserRight ur on ur.UserID = '" & CommonFxn.User.ID & "' " & _
                "           And Substring(ur.OptionID,1,6) = '" & Mid(strOptionID, 1, 6) & "' " & _
                "           And lTrim(rTrim(ur.ExtraParam)) = sys.MainID " & _
                " Where sys.GenID='07' And sys.numVal2=1 And lTrim(rTrim(sys.Form)) <> '' " & _
                " Order by sys.SubID "
            dsSys = CommonFxn.GetData(strQry)
            dtSys = dsSys.Tables(0)

            ' -- Gap ---------------------------------------------------
            Response.Write("<table width='100%' border='0' cellpadding='0' cellspacing='0'>")
            ' ----------------------------------------------------------

            ' -- Group Header ------------------------------------------
            'Response.Write("<tr>")
            'Response.Write("<td width='1%' height='20' align='right' valign='top'><img src='../../sysImages/HomeImages/link-leftblue.gif' width='30' height='20'></td>")
            'Response.Write("<td width='129' align='center' valign='middle' class='GroupHead'>Configure</td>")
            'Response.Write("<td width='1%' align='left' valign='top'><img src='../../sysImages/Homeimages/link-rightblue.gif' width='30' height='20'></td>")
            'Response.Write("</tr>")
            ' ----------------------------------------------------------

            Response.Write("<tr><td colspan=3>")
            Response.Write("<table width='100%' border='0' cellpadding='2' cellspacing='0'>")
            '  Response.Write("<td colspan='2' class='GroupBorderLeft GroupBorderRight  FourPX'>&nbsp;</td></tr>")
            For intLoop = 0 To dtSys.Rows.Count - 1
                strURL = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                    & "/" & dtSys.Rows(intLoop).Item("Form")
                If InStr(strURL, "OptionID") < 1 Then strURL &= IIf(InStr(strURL, "?") > 0, "&", "?") & "OptionID=" & strOptionID
                strURL &= IIf(InStr(strURL, "?") > 0, "&", "?") & "ConfigID=" & dtSys.Rows(intLoop).Item("MainID")

                Response.Write("<tr>")
                Response.Write("<td width='1%' align='center' valign='middle' class='AncHomePage'>&nbsp;»&nbsp;</td>")
                Response.Write("<td width='99%' colspan='2' align='left' valign='middle' class='AncHomePage'>")
                ' strValue = strURL & "&ConfigSubID=" & Trim(dtSys.Rows(intLoop).Item("MainID")) & ""
                Response.Write("<a class='AncHomePage' href='javascript:LoadRight(" & Chr(34) & Replace(strURL, "'", "&#39;") & Chr(34) & "," & dtSys.Rows(intLoop).Item("OpenMode") & ")'>" & dtSys.Rows(intLoop).Item("MainDescr") & "</a>")
                Response.Write("&nbsp;</td></tr>")

                If InStr("__35__", "_" & Format(Val(dtSys.Rows(intLoop).Item("MainID")), "00") & "_") > 0 Then
                    strQry = " Select DISTINCT GenID, MasterName From sysData22 " & _
                        " Where GenID in ('33', '34') " & _
                        " Order by GenID "
                    dsSys = CommonFxn.GetData(strQry)
                    For intSubLoop = 0 To dsSys.Tables(0).Rows.Count - 1
                        Response.Write("<tr>")
                        Response.Write("<td width='1%' align='center' valign='middle' class='AncHomePage'>&nbsp;</td>")
                        Response.Write("<td width='1%' align='left' valign='middle' class='AncHomePage'>&nbsp;»&nbsp;</td>")
                        Response.Write("<td width='98%' align='left' valign='middle' class='AncHomePage'>")
                        strValue = strURL & "&ConfigSubID=" & Trim(dsSys.Tables(0).Rows(intSubLoop).Item("GenID")) & ""
                        Response.Write("<a class='AncHomePage' href='javascript:LoadRight(" & Chr(34) & Replace(strValue, "'", "&#39;") & Chr(34) & "," & dtSys.Rows(intLoop).Item("OpenMode") & ")'>" & dsSys.Tables(0).Rows(intSubLoop).Item("MasterName") & "")
                        Response.Write("</a>&nbsp;</td></tr>")
                    Next
                End If
            Next
            Response.Write("<tr>")
            Response.Write("<td colspan='3' class='FourPX'>&nbsp;</td></tr>")
            Response.Write("</table></td></tr>")
            ' ----------------------------------------------------------

            ' -- Gap ---------------------------------------------------
            Response.Write("</table>")
            ' ----------------------------------------------------------
        End Sub
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('SYSTEMCONFIGOPTIONS', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
