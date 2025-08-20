Namespace BuyerEaseBH
    Partial Class AdvancePaymentHistory
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public Dataset As New DataSet
        Public dtHdr As DataTable
        Dim sC1Win, strHelpValue, strNewHelpValue, strOptionID, strGenID, strQry, strInvoiceHdrID As String

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(AdvancePaymentHistory))
            CommonFxn = Session("CommonFxn")
            strOptionID = Trim(Request("OptionID"))
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            sC1Win = Trim(Request("__gsC1Win"))
            strInvoiceHdrID = Trim(Request("InvoiceHdrID")) 'If in Edit Mode PaymentDetails pRowID
            LoadDataTables()
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Function LoadDataTables() As Boolean
            strQry = " Select ISNULL(PDRD.InvoiceAmt,'') As TotalAmt, ISNULL(PDRD.ActualPaidAmt,'') As PaidAmt, ISNULL(PD.PaymentDate,'') As PaymentDate, ISNULL(PD.PayMentNo,'') As PayMentNo " & _
                    " From PaymentDetails PD " & _
                    " Inner Join PaymentDetailRcptDtl PDRD on PD.pRowID=PDRD.PaymentDetailID " & _
                    " Where PD.Status<>50 And PDRD.VPOInvoiceHdrID = '" & Trim(strInvoiceHdrID) & "' "

            DataSet = CommonFxn.GetData(strQry)

            If IsNothing(DataSet) Then Return False

            dtHdr = DataSet.Tables(0)

            Return True
        End Function

#Region " Display Dialog "
        Public Sub DisplayDialog()

            ' ----- Initializing variable to implement rights					
            Dim blnSaveDescription As Boolean
            blnSaveDescription = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")

            '-------------------------------------------------------------

            Response.Write("<table cellspacing ='1' cellpadding='1' width='100%' align='center' border='0' style='Padding-Top:20px;'>")
            Response.Write("<tr height='26'>")
            ' S.No.
            Response.Write("<td align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite Bold XXSmall'>&nbsp;S.No.</td>")

            ' Total Payment Amount
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value=''> Total Invoice Amount")
            Response.Write("</td>")

            ' Amount Paid
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>")
            Response.Write("<input type='hidden' name='hdPOTypeID' id='hdPOTypeID' value=''> Amount Paid")
            Response.Write("</td>")

            ' Payment Date
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightWhite'>Payment No.</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold XXSmall BorderRightSilver'>Payment Date</td>")
            Response.Write("</tr>")

            Dim SeqNo As Integer
            For j = 0 To dtHdr.Rows.Count - 1
                SeqNo = j + 1

                Response.Write("<tr height='26'>")

                ' Seq No.
                Response.Write("<td style='word-wrap: break-word' width='250' align='center' valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                Response.Write("<label class='questions'>" & Trim(SeqNo) & "</label>")
                Response.Write("&nbsp;</td>")

                ' Total Payment Amount
                Response.Write("<td style='word-wrap: break-word' width='250' align='center' valign='top' class='BorderTopSilver BorderLeft XXSmall'>")
                Response.Write("<label class='questions'>" & Convert.ToDouble(dtHdr.Rows(j).Item("TotalAmt")) & "</label>")
                Response.Write("&nbsp;</td>")

                ' Amount Paid
                Response.Write("<td style='word-wrap: break-word' width='250' rowspan='' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<label class='questions'>" & Convert.ToDouble(dtHdr.Rows(j).Item("PaidAmt")) & "</label>")
                Response.Write("&nbsp;</td>")

                ' Payment No
                Response.Write("<td style='word-wrap: break-word' width='250' rowspan='' align='center' valign='top' class='BorderLeft BorderTopSilver XXSmall'>")
                Response.Write("<label class='questions'>" & Trim(dtHdr.Rows(j).Item("PaymentNo")) & "</label>")
                Response.Write("&nbsp;</td>")

                ' Payment Date
                Response.Write("<td style='word-wrap: break-word' width='250' rowspan='' align='center' valign='top' class='BorderLeft BorderTopSilver BorderRight XXSmall'>")
                Response.Write("<label class='questions'>" & Trim(dtHdr.Rows(j).Item("PaymentDate")) & "</label>")
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
            Next
            'Data Entry Part End

            Response.Write("<tr><td align='center' colspan='5' valign='top' class='BorderBottomSilver'></td></tr>")
            Response.Write("</table>")

        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.AdvancePaymentHistory,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('AdvancePaymentHistory', AdvancePaymentHistory, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '100'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', 'Advance Payment History'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(100, 50, true); " & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub
#End Region
    End Class

End Namespace
