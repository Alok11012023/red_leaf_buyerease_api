Namespace BuyerEaseBH
    Partial Class Project
        Inherits System.Web.UI.MasterPage
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Property C1CalendarId As String
            Get
                Return c1DatePickerControl.ClientID
            End Get
            Set(ByVal value As String)

            End Set
        End Property

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If Not Page.IsPostBack Then
                '  c1DatePickerControl.ClientOnAfterClose = "HideC1Calendar"
            End If

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJSX", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScriptsX.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function jsMasterPageLoad() {" & vbNewLine)
            sbScript.Append("    if (window.jsContentPageLoad) window.jsContentPageLoad();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))            
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

    End Class
End Namespace
