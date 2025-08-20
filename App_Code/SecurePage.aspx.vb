Imports System
Imports System.Web.UI
Namespace BuyerEaseBH

    Partial Public Class SecurePage
        Inherits System.Web.UI.Page

        Protected Overrides Sub OnInit(ByVal e As EventArgs)
            MyBase.OnInit(e)

            If (Not Context.Session Is Nothing) Then
                If (Session("CommonFxn") Is Nothing) Then
                    redirectTo("~/CompanyLogin.aspx")
                    Return
                End If
            Else
                redirectTo("~/CompanyLogin.aspx")
            End If
        End Sub

        Sub redirectTo(ByVal path As String)
            Response.Redirect(ResolveUrl(path))
        End Sub
    End Class
End Namespace