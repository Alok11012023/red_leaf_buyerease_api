Namespace BuyerEaseBH
    Partial Class Disclaimer
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Dim sVal As String
            CommonFxn = Session("CommonFxn")
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sVal = "<a target='_blank' href=" & Chr(34) & Trim(CommonFxn.SystemValues.Item("SupplierURL")) & Chr(34) & " " _
                & " class='AncHomePage'>" & Trim(CommonFxn.SystemValues.Item("SupplierName")) & "</a>"
            DisclaimerText.Text = "The information provided on this website is software generated and is for information purposes only." & _
                 " " + sVal + " does not warrant that any information or data on this website is accurate, complete, current or suitable for any purpose. " & _
                 "<br /><br />" & _
                 "This website is not a substitute for independent professional advice and " + sVal + " " & _
                 " strongly recommends that users obtain any appropriate professional advice relevant to their particular circumstances. " & _
                 " No person should act or fail to act on the basis of these materials." & _
                 "<br /><br />" & _
                 "To the maximum extent permitted by law, " + sVal + " " & _
                 " disclaims all liability for any loss, damage, expense and costs incurred by any person arising out of " & _
                 " accessing, downloading, using or relying on any materials from this website."
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
        End Sub

    End Class

End Namespace
