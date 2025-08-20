Imports System.Web
Imports System.Web.SessionState


Namespace BuyerEaseBH

    Public Class [Global]
        Inherits System.Web.HttpApplication

#Region " Component Designer Generated Code "

        Public Sub New()
            MyBase.New()

            'This call is required by the Component Designer.
            InitializeComponent()

            'Add any initialization after the InitializeComponent() call

        End Sub

        'Required by the Component Designer
        Private components As System.ComponentModel.IContainer

        'NOTE: The following procedure is required by the Component Designer
        'It can be modified using the Component Designer.
        'Do not modify it using the code editor.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()
            components = New System.ComponentModel.Container
        End Sub

#End Region

        Sub Application_Start(ByVal sender As Object, ByVal e As EventArgs)
            ' Fires when the application is started
            Application("TotalUsers") = 0
        End Sub


        Sub Session_Start(ByVal sender As Object, ByVal e As EventArgs)
            ' Fires when the session is started
            Dim strWebPath As String
            Dim CommonFxn As CommonLayer.Common

            ' -- Compute WebPath ------------------------------
            strWebPath = Request.Url.Segments(1)
            If strWebPath.LastIndexOf("/") > 0 Then
                strWebPath = "/" & Left(strWebPath, strWebPath.LastIndexOf("/"))
            Else : strWebPath = ""
            End If
            ' -------------------------------------------------
            CommonFxn = New CommonLayer.Common("WEB", "", Request.PhysicalApplicationPath, strWebPath)

            ' -- Update LogOUT Log --------------------------------------
            CommonFxn.User.LogMeIn(Request.UserHostAddress, True)
            CommonFxn.CloseSqlConnection()
            ' -----------------------------------------------------------

            Application("TotalUsers") = Application("TotalUsers") + 1
            Session("CommonFxn") = CommonFxn
            Session("UserLoggedIn") = False
        End Sub

        Sub Application_BeginRequest(ByVal sender As Object, ByVal e As EventArgs)
            ' Fires at the beginning of each request
        End Sub

        Sub Application_AuthenticateRequest(ByVal sender As Object, ByVal e As EventArgs)
            ' Fires upon attempting to authenticate the use
        End Sub

        Sub Application_Error(ByVal sender As Object, ByVal e As EventArgs)
            ' Fires when an error occurs
        End Sub

        Sub Session_End(ByVal sender As Object, ByVal e As EventArgs)
            ' Fires when the session ends
            Dim CommonFxn As CommonLayer.Common
            Dim FrontObject As FrontCommon

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            ' -- Check if logged-in ---------------------------------------
            If CommonFxn.User.LoggedIn Then FrontObject.LogmeOUT(False)
            ' -------------------------------------------------------------

            Application("TotalUsers") = Application("TotalUsers") - 1
            Session("CommonFxn") = Nothing
        End Sub

        Sub Application_End(ByVal sender As Object, ByVal e As EventArgs)
            ' Fires when the application ends
        End Sub

    End Class

End Namespace
