Namespace BuyerEaseBH

    Partial Class DashboardNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public strLinkType, strLinkID, strUserParam, strPageLoadFX As String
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
            Ajax.Utility.RegisterTypeForAjax(GetType(DashboardNav))

            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Me.Title = "Welcome to " & Trim(CommonFxn.SystemValues.Item("ProductName")) & " - a Tool to simplify buying process"

            strUserParam = Trim(Request("param"))
            strLinkType = Trim(Request("LinkType"))
            strLinkID = Trim(Request("LinkID"))

            If CommonFxn.User.LoggedIn Then
                FrontObject.MakeC1Menu(C1MainMenu, strUserParam)
            End If

            If strLinkType = "L" Then
                strPageLoadFX = "LoadLink(" & strLinkID & ")"
            ElseIf strLinkType = "O" Or strLinkType = "D" Then
                strPageLoadFX = FrontObject.GetMenuString(strLinkID)
                If strLinkType = "D" Then strPageLoadFX = Replace(strPageLoadFX, "?", "?LoadUserSelection=1&")
            End If
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub ancLogout_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ancLogout.ServerClick
            FrontObject.LogmeOUT(True)
        End Sub

#Region " Get Time Zone Details "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveTimeZones(ByVal intTimeZone As Int16, ByVal strTimeZoneID As String) As Int16
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            Return FrontObject.SaveTimeZones(intTimeZone, strTimeZoneID)
        End Function
#End Region

#Region "Client Side Code"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.DashboardNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='Scripts/HomePageJS.js'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            sbScript.Append("<script type='text/javascript' language='javascript' src='Scripts/ProductJS.js'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='Scripts/boxover.js'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='Scripts/dropdowncontent.js'></script>" & vbNewLine)

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            'Function jsContentPageLoad'
            ' ---- Log ME Out ------------------------------------------------------
            sbScript.Append("function jsLogMeOut() { " & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & ancLogout.ClientID & "', '', 'click','');" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function jsContentPageLoad()" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)

            ' Show payment outstanding message in alert box to admin only
            If CommonFxn.GetValidationValue(100) = 1 AndAlso CommonFxn.User.IsAdmin AndAlso Trim(CommonFxn.PErrorMessage) <> "" Then
                sbScript.Append(" alert('" & Trim(Replace(Replace(CommonFxn.PErrorMessage, Chr(10), ""), Chr(13), "\n")) & "');" & vbNewLine)
            End If

            sbScript.Append("   SetServerDate(" & Chr(34) & (Now.Date.Year) & Chr(34) & "," & Chr(34) & (Now.Date.Month - 1) & Chr(34) & "," & Chr(34) & Format(Now, "dd,HH,mm,ss") & Chr(34) & ");" & vbNewLine)
            sbScript.Append("   TimeTicker();" & vbNewLine)
            sbScript.Append("   document.all.ifrBody.height = screen.availHeight - 280;" & vbNewLine)

            If Trim(strPageLoadFX) <> "" Then
                sbScript.Append(strPageLoadFX & ";" & vbNewLine)
            End If
            If CommonFxn.User.LoggedIn And CommonFxn.User.UserPreferences.Item("PasswordExpired") = 1 Then
                sbScript.Append("LoadLink(4," & Chr(34) & CommonFxn.User.ID & Chr(34) & ");" & vbNewLine)
            End If
            sbScript.Append("  }" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append("function UserDetailSelection()" & vbNewLine)
            sbScript.Append("{" & vbNewLine)
            'sbScript.Append(" SetValueByID('divLogOut_Table','html','" & FrontObject.FixJSText(FrontObject.GetUserDetailSection()) & "');  " & vbNewLine)
            sbScript.Append("   dropdowncontent.init('lnkLogout', 'left-bottom', 500, 'mouseover');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" UserDetailSelection(); " & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)


            'Registering Script with Script Manager'
            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
