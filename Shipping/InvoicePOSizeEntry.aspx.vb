Namespace BuyerEaseBH

    Partial Class InvoicePOSizeEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtSize As DataTable
        Public strOptionID, strInvPODtlRowID, strPOItemHdrRowID, strSizeWiseBreakup As String
        Public intDtFormat, intMode, intOpenMode, intIndex As Integer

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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here  

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strInvPODtlRowID = Trim(Request("InvoicePoDtlRowID"))
            strPOItemHdrRowID = Trim(Request("POItemHdrRowID"))
            intIndex = Val(Request("Index"))
            strSizeWiseBreakup = Trim(Request("SizeWiseBreakup"))
            intMode = Request("Mode")
            intOpenMode = Val(Request("OpenMode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            If CommonFxn.User.ContactType > 0 Then intMode = 0

            LoadData()
            Me.Title = "Size Break-up"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Sub LoadData()
            Dim intLoop As Integer
            Dim strSql, arrParamString(), arrRow() As String
            Dim dRow() As DataRow

            strSql = " Select POSz.SizeID, gdSz.SizeGroupDescr, POSz.OrderQty, 0 As ShippedQty, " & _
                " ISNULL(POSz.Price,POItemHdr.Price) As PriceAsPerPO, Convert(smallmoney,0) As Price, " & _
                " ISNULL((Select SUM(InvSz.ShippedQty) " & _
                "       From InvoicePODtl InvPO  " & _
                "       Inner join InvoicePOSizeDtl InvSz On InvSz.InvPODtlID = InvPO.pRowID " & _
                "       Where InvPO.POItemHdrID = POSz.POItemHdrID " & _
                "               And InvPO.pRowID <> '" & strInvPODtlRowID & "'),0) As ShippedTD " & _
                " From POItemHdrSizeDtl POSz " & _
                " Inner Join POItemHdr on POItemHdr.pRowID = POSz.POItemHdrID " & _
                " Inner Join GenSizeGroupMst gdSz on gdSz.pRowID = POSz.SizeID " & _
                " Where POSz.POItemHdrID = '" & strPOItemHdrRowID & "' "

            Dataset = CommonFxn.GetData(strSql)
            dtSize = Dataset.Tables(0)


            If Trim(strSizeWiseBreakup) = "" Then Exit Sub

            arrParamString = Split(Trim(strSizeWiseBreakup), "|")
            For intLoop = 0 To arrParamString.Length - 1
                arrRow = Split(arrParamString(intLoop), "~")
                If arrRow.Length < 3 Then ReDim Preserve arrRow(2)
                dRow = dtSize.Select("SizeID = '" & arrRow(0) & "' ")
                If dRow.Length > 0 Then
                    dRow(0).Item("ShippedQty") += Val(arrRow(1))
                    dRow(0).Item("Price") = Val(arrRow(2))
                    If dRow(0).Item("Price") = 0 Then dRow(0).Item("Price") = dRow(0).Item("PriceAsPerPO")
                End If

            Next
        End Sub
        Public Sub DisplayData()
            Dim intLoop As Integer
            Dim blnPrice As Boolean

            blnPrice = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "031")

            ' -- Putting Heading -----------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td width='1%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderLeft BorderRightWhite'>Sr.<br />No.</td>")
            Response.Write("<td width='39%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Size</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Order<br />Quantity</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Shipped<br />Till Date</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRightWhite'>Ship<br />Quantity</td>")
            Response.Write("<td width='20%' nowrap valign='middle' align='center' class='silver bold XXSmall BorderRight'>Price</td>")
            Response.Write("</tr>")

            For intLoop = 0 To dtSize.Rows.Count - 1
                Response.Write("<tr>")
                ' Sr. No.
                Response.Write("<td align='right' valign='top' nowrap class='BorderLeft BorderRight BorderBottom questions XXSmall'>")
                Response.Write("&nbsp;" & (intLoop + 1) & ".&nbsp;")
                Response.Write("<input id='hdSizeID' name='hdSizeID' type='hidden' value='" & Trim(dtSize.Rows(intLoop).Item("SizeID")) & "'>")
                Response.Write("&nbsp;</td>")

                ' Size Descr
                Response.Write("<td align='left' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall'>" & Trim(dtSize.Rows(intLoop).Item("SizeGroupDescr")) & "</td>")

                ' Order Qty
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall'>")
                Response.Write("<input id='txtOrderQty' name='txtOrderQty' type='text' value='" & Format(dtSize.Rows(intLoop).Item("OrderQty"), "##0") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right' />")
                Response.Write("</td>")

                ' Shipped Till Date
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall'>")
                Response.Write("<input id='txtShippedTD' name='txtShippedTD' type='text' value='" & Format(dtSize.Rows(intLoop).Item("ShippedTD"), "##0") & "' readonly class='InputNoBorder questions XXSmall' style='width:100%; text-align:Right' />")
                Response.Write("</td>")

                ' Shipped Qty
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall'>")
                Response.Write("<input id='txtShippedQty' name='txtShippedQty' type='text' value='" & Format(dtSize.Rows(intLoop).Item("ShippedQty"), "##0") & "' " & IIf(intMode > 0, " onchange='CheckShipQty(" & intLoop & ")' ", " readonly ") & " class='InputNoBorder XXSmall questions' style='width:100%; text-align:Right;" & IIf(dtSize.Rows(intLoop).Item("ShippedQty") > dtSize.Rows(intLoop).Item("OrderQty") - dtSize.Rows(intLoop).Item("ShippedTD"), "color:Red;", "") & "' TabIndex='" & (10 + intLoop) & "'/>")
                Response.Write("</td>")

                ' Price
                Response.Write("<td align='right' valign='top' nowrap class='BorderRight BorderBottom questions XXSmall'>")
                Response.Write("<input type='text' id='txtPricePerUnit' name='txtPricePerUnit' value='" & Format(dtSize.Rows(intLoop).Item("Price"), "##0.00##") & "' " & IIf(intMode > 0 And blnPrice, " onchange='CalcPriceChange(" & intLoop & ")' ", " readonly ") & " class='InputNoBorder questions XXSmall' style='width:80px; text-align:Right;" & IIf(dtSize.Rows(intLoop).Item("Price") = dtSize.Rows(intLoop).Item("PriceAsPerPO"), "", "color:red") & "' />")
                Response.Write("<input type='hidden' id='txtOrderPricePerUnit' name='txtOrderPricePerUnit' value='" & Format(dtSize.Rows(intLoop).Item("PriceAsPerPO"), "##0.00##") & "' />")
                Response.Write("</td>")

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
            sbScript.Append(" InitJS('INVOICEPOSIZEENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
