Namespace BuyerEaseBH

    Partial Class MISLevelSelect
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public strRepID, sC1Win, strAllOption, strSelOption As String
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
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Me.Title = "Select Level.."

            sC1Win = Trim(Request("__gsC1Win"))
            strRepID = Trim(Request("RepID"))
            strAllOption = Trim(Request("AllOption"))
            strSelOption = Trim(Request("SelOption"))

            GetAllOptions()

            strAllOption = Replace(Replace(strAllOption, "@$*", "<"), "*$@", ">")
            strSelOption = Replace(Replace(strSelOption, "@$*", "<"), "*$@", ">")
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub GetAllOptions()
            If Trim(strAllOption) <> "" Then Exit Sub
            If strRepID = "MIS_ENQ01" Then
                strAllOption = "Customer~150|Buyer~151|Country~152|Enquiry Source~155|Product Category~156|Product Sub-Category~157|Product~158"
                Exit Sub
            End If
            '' Sampling MIS
            If InStr("__MIS017__MIS020__MIS018__MIS018N__", "_" & strRepID & "_") > 0 Then
                strAllOption = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6" & _
                    "|Vendor~11|Vendor Zone~16" & _
                    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" & _
                    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" & _
                    "|Season~31|Season + Part~30" & _
                    "|Product Category~36|Product Sub-Category~37|Product~38" & _
                    "|Brand~46|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "~47" & _
                    "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "~48" & _
                    "|Base Material Category~51|Base Material~52"
                If strRepID = "MIS018" Then strAllOption &= "|Activity~81|Responsibility~29"
                Exit Sub
            End If

            If InStr("__MIS022____MIS021__", "_" & strRepID & "_") > 0 Then           ' Sampling
                strAllOption = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6" _
                    & "|Vendor~11|Vendor Contact~12" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                    & "|Season~31|Price Term~32" _
                    & "|Product Category~36|Product~38"
                Exit Sub
            End If

            If InStr("__MIS064__MIS066__MIS070__MIS172__", "_" & strRepID & "_") > 0 Then           ' Inspection Summary
                strAllOption = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6" _
                    & "|Vendor~11|Vendor Location~14|Vendor Zone~16" _
                    & "|Product Category~36|Product Sub-Category~37|Product~38" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21|Team Coordinator~22" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                    & "|QR Inspector~28" _
                    & "|Season~31|Season + Part~30|PO Level~57|Project Name~59" _
                    & "|Brand~46|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")) & "~47" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")) & "~47" _
                    & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~51")) & "~55" _
                    & "|Activity~81|QL (Major)~91|QL (Minor)~92|Inspection Level~93" _
                    & "|Type of Inspection~96|Inspection Plan~97|Sampling Plan~98"
                If strRepID = "MIS066" Then strAllOption &= "|Defect Group~88|Defect Group~89"
                Exit Sub
            End If

            If InStr("__MIS061__MIS062__", "_" & strRepID & "_") > 0 Then           ' Quality
                strAllOption = "Customer~1" & _
                        "|Exporter~2|Location~3|Zone~4" & _
                        "|Product Category~5|Product~6" & _
                        "|Team~7" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~8" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~9" & _
                        "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~10"
                Exit Sub
            End If

            If InStr("__Ven011__", "_" & strRepID & "_") > 0 Then           ' Vendor Item Master-2
                strAllOption = "Product Category~1|Product Sub Category~2|" & _
                        "Product~3|Vendor~4|Customer~5"
                Exit Sub
            End If

            If InStr("__MISItemMst__", "_" & strRepID & "_") > 0 Then           ' Style Count
                strAllOption = "Product Category~36|Product Sub Category~37|" & _
                        "Product~38|Vendor~11|Customer~1"
                Exit Sub
            End If

            If InStr("__MIS219____MIS219N__MIS220__", "_" & strRepID & "_") > 0 Then           ' PO And Product Development Activity Ageing
                strAllOption = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6|Vendor~11|Vendor Zone~16" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                    & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                    & "|Team~14" _
                    & "|Season~31|Product Category~36|Product Sub-Category~37|Product~38" _
                    & "|Base Material Category~51|Base Material~52|PO Level~57"
                If InStr("__MIS219__", "_" & strRepID & "_") > 0 Then strAllOption &= "|Activity~81"
                If InStr("__MIS219____MIS220__", "_" & strRepID & "_") > 0 Then strAllOption &= "|Responsibility~29"
                Exit Sub
            End If

            ' Purchase Order
            strAllOption = "Customer~1|Customer Department~2|Buyer~3|Customer Country~6" _
                & "|Vendor~11|Vendor Contact~12|Vendor Zone~16" _
                & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~01")) & "~21" _
                & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~06~06")) & "~22" _
                & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~01")) & "~23" _
                & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~03")) & "~24" _
                & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~02")) & "~25" _
                & "|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("35~00~04")) & "~26" _
                & "|Season~31|Price Term~32|Payment Term~33|Shipment Terms~34" _
                & "|Product Category~36|Product Sub-Category~37|Products~38|Item Repeat Status~40" _
                & "|Ship Via~41|Port Of Loading~42|Port Of Discharge~43" _
                & "|Base Material Category~51|Base Material~52|Production Route~53|Composition~54|Quota Category~55" _
                & "|Order Type~56|PO Level~57|Color Code~58"
            '' & "Item Repeat Status~40|" & Trim(CommonFxn.CodeGenerationLogic.GetFieldCaption("76~21~32")) & "~39"
        End Sub
        Public Sub DisplayOption()
            Dim intLoop As Integer
            Dim arrAllOption(), arrOption() As String


            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' align='center' border='0'>")
            Response.Write("<tr class='GroupHead' width='99%'>")
            Response.Write("<td colSpan='2'>MIS Level Selection</td>")
            Response.Write("<td align='center' width='1%'>")
            Response.Write("<input style='width: 40px; height: 15px' onclick=javascript:jsC1Window_Hide('" & sC1Win & "') class='InputTopButton' tabIndex='3' type='button' value='Exit' />")
            Response.Write("</td>")
            Response.Write("</tr>")


            arrAllOption = strAllOption.Split("|")
            For intLoop = 0 To arrAllOption.Length - 1
                arrOption = arrAllOption(intLoop).Split("~")
                If arrOption.Length < 2 OrElse Val(arrOption(1)) < 1 Then Continue For
                If InStr(strSelOption, "_" & Format(Val(arrOption(1)), "0") & "_") > 0 OrElse Trim(arrOption(0)) = "" Then Continue For

                Response.Write("<tr>")
                Response.Write("<td class='BorderLeft BorderBottom' width='1%'>&nbsp;</td>")
                Response.Write("<td class='BorderRight BorderBottom' width='99%' colspan='2'>")
                Response.Write("<input type='button' name='btnMISLevel' id='btnMISLevel' " _
                    & " value='" & Replace(Trim(arrOption(0)), "'", "\'") & "' " _
                    & " onclick='javascript:SelectMe(" & Val(arrOption(1)) & ")' " _
                    & " class='InputNoBorder questions' style='width:100%; height: 20px; text-align: left; background-color: transparent;' />")
                'Response.Write("<a class='questions' href='javascript:SelectMe(" & Val(arrOption(1)) & ")'>")
                'Response.Write("" & Trim(arrOption(0)) & "</a>&nbsp;")
                Response.Write("</td>")
                Response.Write("</tr>")
            Next

            Response.Write("</table>")

        End Sub

#Region " Client Side Script"
        Private Sub BuildClientSideScript()

            Dim sbScript As New System.Text.StringBuilder

            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("   InitJS('MIS_LEVEL_SELECT', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " & vbNewLine)

            '-------- Value Selected ------------------------------------------
            sbScript.Append(" function SelectMe(sSelectedValue) { " & vbNewLine)
            If Trim(sC1Win) <> "" Then
                sbScript.Append("       SetParentWindowValueByID('hdDrillDown_SelectedID','',sSelectedValue);" & vbNewLine)
                sbScript.Append("       SetParentWindowAttributeByID('btnDrillDown_OnSelected','','click','');" & vbNewLine)
            Else
                sbScript.Append("       SetParentValueByID('hdDrillDown_SelectedID','',sSelectedValue);" & vbNewLine)
                sbScript.Append("       SetParentAttributeByID('btnDrillDown_OnSelected','','click','');" & vbNewLine)
            End If
            sbScript.Append("   jsC1Window_Hide('" & sC1Win & "');" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '------------------------------------------------------------------

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '360~400'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', 'Select Level...'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(360, 400, true); " & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Trim(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
