Imports Microsoft.VisualBasic
Public Class CampaignClass
    Private CommonFxn As CommonLayer.Common
    Private ds As DataSet
    Private strQry As String
    Public Sub New(ByVal objCommon As CommonLayer.Common)
        CommonFxn = objCommon
    End Sub

#Region " Mail Campaign Deletion "
    Public Function RemoveCampaign(ByVal strCampaignID As String) As String
        Dim intCanDelete As Int16

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
        If intCanDelete >= 0 Then
            intCanDelete = IIf(CommonFxn.CheckForeignKey("CampaignMailingList", "", strCampaignID), -1, 0)
        End If

        If intCanDelete >= 0 Then
            strQry = "delete from CampaignList where pRowID = '" & strCampaignID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete this Campaign"
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
#End Region

#Region " Mailing List Deletion "
    Public Function RemoveMailingList(ByVal strMailingListID As String) As String
        Dim intCanDelete As Int16

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
        If intCanDelete >= 0 Then
            intCanDelete = IIf(CommonFxn.CheckForeignKey("CampaignMailingListHdr", "", strMailingListID), -1, 0)
        End If

        If intCanDelete >= 0 Then
            strQry = "delete from CampaignMailingListDtl where MailingListID = '" & strMailingListID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        If intCanDelete >= 0 Then
            strQry = "delete from CampaignMailingListHdr where pRowID = '" & strMailingListID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete this Mailing List"
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
#End Region

#Region " Sent Campaigns Deletion "
    Public Function RemoveSentCampaigns(ByVal strSentCampaignID As String) As String
        Dim intCanDelete As Int16

        intCanDelete = CommonFxn.ExecuteQuery("BEGIN TRAN")
        If intCanDelete >= 0 Then
            intCanDelete = IIf(CommonFxn.CheckForeignKey("CampaignSent", "", strSentCampaignID), -1, 0)
        End If

        If intCanDelete >= 0 Then
            strQry = "delete from CampaignSent where pRowID = '" & strSentCampaignID & "'"
            intCanDelete = CommonFxn.ExecuteQuery(strQry)
        End If

        If intCanDelete < 0 Then
            CommonFxn.ExecuteQuery("RollBack Tran")
            Return "Could not Delete this Campaign Log"
        Else
            CommonFxn.ExecuteQuery("Commit Tran")
            Return ""
        End If
    End Function
#End Region

End Class
