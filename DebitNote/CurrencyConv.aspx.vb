Namespace BuyerEaseBH

    Partial Class CurrencyConv
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtDtl As New DataTable

        Public strHdrCurrency, strDtlCurrency, strpRowID, sC1Win, sReturnField, sPostActionButton As String
        Public intDtFormat, intMode As Integer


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

#Region " Load Data "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strHdrCurrency = Replace(Replace(Replace(Trim(Request("HdrCurrency")), "__E__", "€"), "__Y__", "¥"), "__P__", "£")
            strDtlCurrency = Replace(Replace(Replace(Trim(Request("DtlCurrency")), "__E__", "€"), "__Y__", "¥"), "__P__", "£")
            intMode = Request("Mode")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            sC1Win = Trim(Request("__gsC1Win"))
            sReturnField = Trim(Request("ReturnField"))
            sPostActionButton = Trim(Request("PostActionButton"))

            Me.Title = "Currency Conversion(s)"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub


        Public Sub DisplayTable()
            Dim i As Int16
            Dim arrHdrCurrencyID(), arrDtlCurrencyID(), arrRow() As String

            arrHdrCurrencyID = strHdrCurrency.Split("~")
            arrDtlCurrencyID = strDtlCurrency.Split("|")

            If IsNothing(arrDtlCurrencyID) Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='4' border='0' width='100%'>")
            '' Response.Write("<tr><td nowrap colspan='2' class='BorderLeftSilver BorderTopSilver BorderRightSilver silver questext2 Bold '>&nbsp;Currency Conversion Rate&nbsp;</td></tr>")

            '--------------------------Display Captions------------------------------------------------------'
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='3' align='left' valign='middle' class='BorderLeftSilver BorderRightSilver BorderTopSilver silver questext2 Bold'>")
            Response.Write("&nbsp;Currency Conversion Rate&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            '---------------------------------------End-------------------------------------------------------------------'


            For i = 0 To arrDtlCurrencyID.Length - 1
                arrRow = arrDtlCurrencyID(i).Split("~")
                If arrRow.Length > 2 Then
                    Response.Write("<tr>")
                    Response.Write("<td nowrap align='right' class='BorderLeftSilver BorderBottom questext2' >")
                    Response.Write("<input type='hidden' name=txtCurr' id='txtCurr' value='" & Trim(arrRow(0)) & "~" & Trim(arrRow(1)) & "' />")
                    Response.Write("&nbsp;1&nbsp;" & Trim(arrRow(1)) & "&nbsp;=&nbsp;")
                    Response.Write("</td>")

                    Response.Write("<td width='1%' class='BorderBottom questext2'>")
                    Response.Write("<input type='text' name=txtConv' id ='txtConv' onblur='checkNumeric(this,2)' value='" & Format(Val(arrRow(2)), "0.00##") & "' class='InputBorder questext2' style='text-align:right;width:80px' />")
                    Response.Write("</td>")

                    Response.Write("<td nowrap align='left' class='BorderRightSilver BorderBottom questext2' >")
                    Response.Write("&nbsp;" & Trim(arrHdrCurrencyID(1)) & "&nbsp;")
                    Response.Write("</td>")
                    Response.Write("</tr>")
                End If

            Next

            ' -- Submit buttons ---------------------------------------------------------
            Response.Write("<tr><td nowrap colspan='3' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='3' align='center'>")
            Response.Write("<input type='button' name='btnOkay' id='btnOkay' value='Update' onclick='javascript:SaveConversion()' class='InputButtonBorder XXSmall' style='height:22px; width: 60px' />&nbsp;")
            Response.Write("<input type='button' name='btnCancel' id='btnCancel' value='Cancel' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') class='InputButtonBorder XXSmall' style='height:22px; width: 60px' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("</table>")

        End Sub
#End Region
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)

            ' ---- Validate and Return ---------------------------------
            sbScript.Append("function ReturnValue(sVal) {" & vbNewLine)
            If Trim(sC1Win) <> "" Then
                If Trim(sReturnField) <> "" Then sbScript.Append("SetParentWindowValueByID('" & Trim(sReturnField) & "','',sVal);" & vbNewLine)
                If Trim(sPostActionButton) <> "" Then sbScript.Append(" SetParentWindowAttributeByID('" & Trim(sPostActionButton) & "','','click','');" & vbNewLine)
            Else
                If Trim(sReturnField) <> "" Then sbScript.Append("SetParentValueByID('" & Trim(sReturnField) & "','',sVal);" & vbNewLine)
                If Trim(sPostActionButton) <> "" Then sbScript.Append("SetParentAttributeByID('" & Trim(sPostActionButton) & "','','click','');" & vbNewLine)
            End If
            sbScript.Append("  jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------

            ' ------ Page Load -----------------------------------------
            sbScript.Append("function pLoad() {" & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '300~200'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', 'Currency Conversion(s)'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(300, 200, true); " & vbNewLine)
                End If
            End If
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------

            ' ------- Save ---------------------------------------------
            sbScript.Append("function SaveConversion() {" & vbNewLine)
            sbScript.Append("   var i, strAllCurrencyString = '';" & vbNewLine)

            sbScript.Append("   if (document.Form1.txtConv == null) return false;" & vbNewLine)
            sbScript.Append("   if (document.Form1.txtConv.length == null) {" & vbNewLine)
            sbScript.Append("       strAllCurrencyString = document.Form1.txtCurr.value + '~' + document.Form1.txtConv.value;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("   else {" & vbNewLine)
            sbScript.Append("       for (i = 0; i < document.Form1.txtConv.length; i++) {" & vbNewLine)
            sbScript.Append("           strAllCurrencyString += (IsBlank(strAllCurrencyString) ? '' : '|')" & vbNewLine)
            sbScript.Append("               + document.Form1.txtCurr[i].value + '~' + document.Form1.txtConv[i].value;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)

            sbScript.Append("   ReturnValue(strTrans(strTrans(strTrans(strAllCurrencyString, '€', '__E__'), '¥', '__Y__'), '£', '__P__'));" & vbNewLine)
            'sbScript.Append("   window.returnValue = strTrans(strTrans(strTrans(strAllCurrencyString,'€','__E__'),'¥','__Y__'),'£','__P__');" & vbNewLine)
            'sbScript.Append("   window.close();" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

    End Class

End Namespace
