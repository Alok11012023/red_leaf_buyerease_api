Namespace BuyerEaseBH

    Partial Class ReportLegendsAndFormula
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        'Dim RepFxn As ReportFxn

        Public ds, dsTemp, dsTemp1, dsTemp2, dsNewPOA As DataSet
        Public dtReport, dtUserColumnHdr, dt1, dt2 As DataTable

        Public fw As System.IO.StreamWriter
        Public strOptionID, strContextID, strPath, strFile, strRepName As String
        Public intReportMode As Integer


        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strContextID = Trim(Request("ContextID"))

            strRepName = "Calculations"
            ' Formula()
            Me.Title = strRepName
        End Sub
        Private Sub PutValue(ByVal intReportMode As Integer, ByVal strString As String)
            If intReportMode = 0 Then
                Response.Write(strString)
            ElseIf intReportMode = 6 Then
                fw.WriteLine(Replace(strString, "&nbsp;", ""))
            Else
                fw.WriteLine(strString)
            End If
        End Sub
        Public Sub Formula()
            Dim strtemp As String
            strtemp = ""
            strtemp = "<TABLE cellSpacing='0' cellPadding='0' border='0' width='100%'>"
            strtemp &= "<tr><td style='Font-size: 3px; height: 10px;' bgcolor='white'>&nbsp;</td></tr>"
            strtemp &= "<tr><td class='questext2 Bold' ><u>Calculations</u></td></tr>"
            strtemp &= "<tr><td class='questext2' ><b> A = </b> <font Size='2px;'> Month(s)</font> </td></tr>"
            strtemp &= "<tr><td class='questext2' ><b> B = </b> <font Size='2px;'><b><u>Open Order</u></b> (current month) is actually C/F from the last month of <b>Pending Orders to Execute</b> field (J)</font> </td></tr>"
            strtemp &= "<tr><td class='questext2' ><b> C = </b><font Size='2px;'> <b><u>New Orders Received</u></b> (curent month) </td></tr>"
            strtemp &= "<tr><td class='questext2' ><b> D = </b><font Size='2px;'> <b><u>Total Orders Execute</u></b> (during the month)= Open order (B) + New Orders Received (C) </font> </td></tr>"
            strtemp &= "<tr><td class='questext2' ><b> E = </b><font Size='2px;'> <b><u>Shipment Backlog</u></b> (current month) is actually C/F from the last month of <b>Balance</b> field (I)</font> </td></tr>"
            strtemp &= "<tr><td class='questext2' ><b> F = </b><font Size='2px;'> <b><u>Shipment Targeted</u></b> (curent month) </font></td></tr>"
            strtemp &= "<tr><td class='questext2' ><b> G = </b><font Size='2px;'> Actual <b><u>Orders Shipped</u></u></b> (curent month) </font></td></tr>"
            strtemp &= "<tr><td class='questext2' ><b> H = </b><font Size='2px;'> <b><u>Orders that are Cancelled</u></b> (curent month) </font></td></tr>"
            strtemp &= "<tr><td class='questext2' ><b> I = </b><font Size='2px;'> <b><u>Balance</u></b> (current month) </font></td></tr>"
            strtemp &= "<tr><td class='questext2' >&nbsp;<font Size='2px;' > <b>I</b> = <b>Shipment Backlog(E)</b> (curent month) + <b>Shipment Targeted(F)</b> (curent month) - <b>Ordered Shipped(G)</b> (curent month) - <b>Cancelled Shipment(H)</b> (curent month) </font> </td></tr>"
            strtemp &= "<tr><td class='questext2' ><b> J = </b><font Size='2px;'> <b><u>Pending Orders To Execute</u></b> (current month)</font></td></tr>"
            strtemp &= "<tr><td class='questext2' >&nbsp;<font Size='2px;' ><b>J = Opening(B)</b>(curent month) + <b>New Orders Received(C) </b>(curent month) - <b>Ordered Shipped(G) </b> (curent month) - <b>Cancelled Shipment(H) </b> (curent month) </font></td></tr>"
            strtemp &= "</TABLE>"
            PutValue(intReportMode, strtemp)
        End Sub

#Region " Client Side Script"
        Private Sub BuildClientSideScript()
            Dim sbScript As New System.Text.StringBuilder

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('REPORTLEGENDSANDFORMULA', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)


            '---------- Page Load -----------------------------------------------
            sbScript.Append(" function jsContentPageLoad() { " & vbNewLine)
            sbScript.Append(" } " & vbNewLine)
            '------------------------------------------------------------------

            sbScript.Append("</script>" & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class
End Namespace
