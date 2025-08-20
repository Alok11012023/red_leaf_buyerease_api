Imports System.DataType

Namespace BuyerEaseBH
    Partial Class LoggedInUserReport
        Inherits System.Web.UI.Page

#Region " Initialization "
        Public CommonFxn As CommonLayer.Common
        Public strValue As String = ""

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
           
            CommonFxn = Session("CommonFxn")
            strValue = CommonFxn.LoggedInUserReport()
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Me.Title = "Logged-In User Report"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
        End Sub

#End Region
    End Class
End Namespace