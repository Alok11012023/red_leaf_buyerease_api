Namespace BuyerEaseBH
    Partial Class POAddSelectPOType
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtPOTypes As DataTable

        Public strOptionID, strPOTypes, strPOTypesDescr, strPOTypeID, strUrl, strParam, EnquryID As String

#Region " Page Load "
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strPOTypes = Trim(Request("POTypes"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            If strOptionID = "301007000" Then
                strPOTypesDescr = "Product Offer"
            ElseIf strOptionID = "301006000" Then
                strPOTypesDescr = "Product Development"
            Else
                strPOTypesDescr = POFxn.GetPOTypeDescr(strPOTypes, strPOTypeID)
            End If

            'Enqury Module Merge
            EnquryID = Trim(Request("EnquryID"))

            dtPOTypes = CommonFxn.LoadPOTypes(strPOTypes, CommonFxn.User.ID)
            If dtPOTypes.Rows.Count < 1 Then
                dtPOTypes = CommonFxn.LoadPOTypes(strPOTypes)
            End If
            If dtPOTypes.Rows.Count > 0 Then
                strPOTypeID = dtPOTypes.Rows(0).Item("OptionID")
            End If
            Me.Title = strPOTypesDescr
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Display Data "
        Public Sub DisplayPOTypes()
            Dim intLoop As Integer
            'Apply Header Footer 20 June 2015(BY DK)
            FrontObject.GetPageHeader("POAddSelectPOType", False, False, 3, 2, "&nbsp;Select " & strPOTypesDescr & " Type", "<input type='button' id='btnSubmit' name='btnSubmit' value='Select' class='InputTopButton' style='width: 60px; height: 20px' onclick='javascript:SelectPOType()' />&nbsp;<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='WIDTH: 60px; HEIGHT: 20px' onclick=javascript:CloseME() />&nbsp;")
            Response.Write("<tr><td colspan='6'>")
            Response.Write("<input type='hidden' name='hdPOType' id='hdPOType' value='" & strPOTypeID & "' />")
            Response.Write("<br></td></tr>")
            'Response.Write("<tr class='GroupHead' style='height:22'>")
            'Response.Write("<td noWrap width='90%' colspan='3'>&nbsp;Select " & strPOTypesDescr & " Type</td>")
            'Response.Write("<td noWrap width='10%' colspan='2'align='right'>")
            'Response.Write("<input type='hidden' name='hdPOType' id='hdPOType' value='" & strPOTypeID & "' />")
            'Response.Write("<input type='button' id='btnSubmit' name='btnSubmit' value='Select' class='InputTopButton' style='width: 60px; height: 20px' onclick='javascript:SelectPOType()' />&nbsp;")
            'Response.Write("<input type='button' id='btnbck' name='btnbck' value='Exit' class='InputTopButton' style='width: 60px; height: 20px' onclick='javascript:CloseME()' />&nbsp;")
            'Response.Write("</td>")
            'Response.Write("</tr>")

            For intLoop = 0 To dtPOTypes.Rows.Count - 1
                Response.Write("<tr>")
                Response.Write("<td width='5%' class='BorderLeft questext2 XSmall'>&nbsp;&nbsp;&nbsp;</td>")
                Response.Write("<td NoWrap width='10%' align='right' class='questext2 XSmall'>")
                Response.Write("<input type='radio' name='rdPOType' id='rdPOType_" & intLoop & "' " & IIf(intLoop = 0, "checked", "") & " value='" & dtPOTypes.Rows(intLoop).Item("OptionID") & "' onclick='javascript:SelectPOTypeRadio(" & intLoop & ")' />")
                Response.Write("&nbsp;</td>")
                Response.Write("<td NoWrap width='80%' colspan='2' align='left' class='questext2 XSmall'>")
                Response.Write("<a class='AncHomePage' href='javascript:SelectPOTypeRadio(" & intLoop & ")'>" & dtPOTypes.Rows(intLoop).Item("OptionName") & "</a>")
                Response.Write("&nbsp;</td>")
                Response.Write("<td width='5%' class='BorderRight questext2 XSmall'>&nbsp;&nbsp;&nbsp;</td>")
                Response.Write("</tr>")

                Response.Write("<tr>")
                Response.Write("<td width='15%' colspan='2' class='BorderLeft questext2 XSmall'>&nbsp;&nbsp;&nbsp;</td>")
                Response.Write("<td width='80%' colspan='2' align='left' class='questext2 XSmall'>")
                Response.Write("<a class='questext' style='cursor:pointer' href='javascript:SelectPOTypeRadio(" & intLoop & ")'>")
                Response.Write("<div align='justify'>" & Replace(dtPOTypes.Rows(intLoop).Item("Param"), "$@COMPANY@$", CommonFxn.Company.Company.Item("CompanyName")) & "")
                Response.Write("</div></a>&nbsp;</td>")
                Response.Write("<td width='5%' class='BorderRight questext2 XSmall'>&nbsp;&nbsp;&nbsp;</td>")

                Response.Write("<tr>")
                Response.Write("<td colspan='5' class='BorderLeft BorderRight BorderBottom FourPX'>&nbsp;</td>")
                Response.Write("</tr>")
            Next
        End Sub
#End Region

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
            sbScript.Append(" InitJS('POADDSELECTPOTYPE', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ---- Select PO Type --------------------------------------------------
            sbScript.Append("function SelectPOTypeRadio(jIdx) {" & vbNewLine)
            sbScript.Append("   SetRadioLabel(GetObjectByID('rdPOType_' + jIdx), GetObjectByID('hdPOType'));" & vbNewLine)
            sbScript.Append("   SelectPOType();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append("function SelectPOType() {" & vbNewLine)
            strParam = "OptionID=" & strOptionID & "&intMode=1&pRowID=&POTypes=" & strPOTypes & "&POType=' + GetValueByID('hdPOType') + '"

            If strOptionID = "301007000" Then
                strParam &= "&EnquryID=" & EnquryID 'Enquiry Module Merge 05May 2015
                strUrl = "/PreSales/ProductOffer/ProductOfferAddEntry.aspx" ' sbScript.Append("   parent.location = jRootPath + '/PreSales/ProductOffer/ProductOfferAddEntry.aspx?OptionID=" & strOptionID & "&intMode=1&pRowID=&POTypes=" & strPOTypes & "&POType=' + GetValueByID('hdPOType') + '';" & vbNewLine)
            ElseIf strOptionID = "301006000" Then
                strUrl = "/Sampling/SmplAddEntry.aspx"
            Else
                strUrl = "/PO/POAddEntry.aspx" ' sbScript.Append("   parent.location = jRootPath + '/PO/POAddEntry.aspx?OptionID=" & strOptionID & "&intMode=1&pRowID=&POTypes=" & strPOTypes & "&POType=' + GetValueByID('hdPOType') + '';" & vbNewLine)
            End If
            sbScript.Append("   OpenFormParamEx(jRootPath +'" & strUrl & "', '" & strParam & "', '', '', 2);" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------  

            '' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If dtPOTypes.Rows.Count <= 1 Then
                sbScript.Append("   SelectPOType();" & vbNewLine)
            Else
                sbScript.Append("   jsSetWindowPosition(540, 540, true);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region

    End Class
End Namespace
