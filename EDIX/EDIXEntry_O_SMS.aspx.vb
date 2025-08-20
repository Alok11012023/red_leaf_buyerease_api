Namespace BuyerEaseBH

    Partial Class EDIXEntry_O_SMS
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtHdr, dtDtl1, dtDtl2 As DataTable
        Public strOptionID, strID As String
        Public strSMSID As String
        Public intDtFormat, intOpenMode As Integer
        Public blnEdit As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIXEntry_O_SMS))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strID = Trim(Request("RowID"))


            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Or strID = "" Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001")

            If Not Page.IsPostBack Then
                '------Validate----------------------------------
                btnProcess.Visible = blnEdit
                btnSkip.Visible = blnEdit
                btnSubmit.Visible = blnEdit
                btnProcess.Attributes.Add("onclick", "return showConfirmMessage('Do you want to Process this record?') ")
                btnSkip.Attributes.Add("onclick", "return showConfirmMessage('Do you want to Skip this record?') ")
                btnSubmit.Attributes.Add("onclick", "return showConfirmMessage('Do you want to Update details?') ")
            End If
            dtHdr = FillData()
            If dtHdr IsNot Nothing And dtHdr.Rows.Count > 0 Then
                strSMSID = dtHdr.Rows(0)("SampleRefID")
                Dataset = FillSubData(strSMSID)
                dtDtl1 = Dataset.Tables(0)
                dtDtl2 = Dataset.Tables(1)
            End If
            Me.Title = "Electronic Data Interchange"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

        Private Function FillData() As DataTable
            FillData = Nothing
            Dim sqlQry As String
            If strID = "" Then Exit Function
            ' --------------Get Data-----------------------------------------------------
            sqlQry = " SELECT ISNULL(mt.Sms_ID,'') AS SampleRefID,  " & _
                    " ISNULL(mt.Descr,'') AS Descr,ISNULL(mt.BriefDescr,'') As BriefDescr, " & _
                    " ISNULL(mt.Color_Descr,'') AS Color,ISNULL(gColor.MainDescr,'') AS ColorMap, " & _
                    " ISNULL(mt.Season_Descr,'') AS Season,ISNULL(gSeason.MainDescr,'') AS SeasonMap, " & _
                    " ISNULL(mt.ProdCategory_Descr,'') AS ProdCategory,ISNULL(gProdCat.MainDescr,'') AS ProdCategoryMap, " & _
                    " ISNULL(mt.Theme_Descr,'') AS Theme,ISNULL(gTheme.MainDescr,'') AS ThemeMap, " & _
                    " ISNULL(mt.Product_Descr,'') AS Product,ISNULL(gProd.MainDescr,'') AS ProductMap, " & _
                    " ISNULL(mt.Designer_FirstName,'')+''+ISNULL(mt.Designer_LastName,'') AS Designer, " & _
                    " ISNULL(acDes.DisPlayName,'') AS DesignerMap," & _
                    " ISNULL(mt.ProductManager_FirstName,'')+''+ISNULL(ProductManager_LastName,'') AS ProductManager, " & _
                    " ISNULL(acProdMng.DisPlayName,'') AS ProductManagerMap, " & _
                    " ISNULL(mt.Stylist_FirstName,'')+''+ISNULL(mt.Stylist_LastName,'') AS Stylist, " & _
                    " ISNULL(acSty.DisPlayName,'') AS StylistMap " & _
                    " FROM EDIXImport_O_SM1 mt " & _
                    " LEFT JOIN GenMst gSeason on gSeason.pGenRowID = mt.Season_pID " & _
                    " LEFT JOIN GenMst gColor on gColor.pGenRowID = mt.Color_pID " & _
                    " LEFT JOIN GenMst gProdCat on gProdCat.pGenRowID = mt.ProdCategory_pID " & _
                    " LEFT JOIN GenMst gTheme on gTheme.pGenRowID = mt.Theme_pID " & _
                    " LEFT JOIN GenMst gProd on gProd.pGenRowID = mt.Product_pID " & _
                    " LEFT JOIN AssoContact acDes on acDes.pRowID = mt.Designer_pID " & _
                    " LEFT JOIN AssoContact acProdMng on acProdMng.pRowID = mt.ProductManager_pID " & _
                    " LEFT JOIN AssoContact acSty on acSty.pRowID = mt.Stylist_pID " & _
                    " WHERE mt.pRowID = '" & strID & "' "
            Dataset = CommonFxn.GetData(sqlQry)
            If (Dataset Is Nothing Or Dataset.Tables.Count < 1) Then Exit Function
            ' --------------------------------------------------------------------------------
            FillData = Dataset.Tables(0)
        End Function

        Private Function FillSubData(ByVal strSmsID As String) As DataSet
            FillSubData = Nothing
            Dim sqlQry As String
            If strID = "" Then Exit Function
            ' --------------Get Data-----------------------------------------------------
            sqlQry = " SELECT ISNULL(SMS_SubRefID,'') AS SMS_SubRefID, ISNULL(Request_Date,'') AS RequestDate,  " & _
                    " ISNULL(Request_Qty,'') AS RequestQty, ISNULL(Supplier_Name,'') AS Supplier,  " & _
                    " ISNULL(HO_TargetDate,'') AS HO_TargetDate, ISNULL(Sample_TargetDate,'') AS Sample_TargetDate, " & _
                    " ISNULL(Component_Descr,'') AS Component " & _
                    " FROM EDIXImport_O_SM2 " & _
                    " Where Sms_ID = '" & strSmsID & "' " & _
                    "           " & Chr(253) & "            " & _
                    " SELECT  ISNULL(Supplier_Name,'') AS Supplier,ISNULL(Component_Descr,'') AS Component, " & _
                    " ISNULL(Reception_Date,'') AS ActualDate,ISNULL( Reception_Qty,'') AS ActualQty,  " & _
                    " ISNULL(Fabricant_Descr,'') AS Fabricant  " & _
                    " FROM EDIXImport_O_SM3 " & _
                    " Where Sms_ID = '" & strSmsID & "' "

            Dataset = CommonFxn.GetData(sqlQry)
            FillSubData = Dataset
        End Function

        Public Sub FillDmndSubGrid()
            If dtDtl1 Is Nothing Or dtDtl1.Rows.Count < 1 Then Exit Sub
            Dim j As Integer

            Response.Write("<table cellspacing='0' cellpadding='5' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='10%'>SMS Ref ID</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Supplier</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Request Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='10%'>Request Qty</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Hand-Over Target Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Sample Target Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Component</td>")
            Response.Write("</tr>")
            '----------------------------- Columns Value -----------------------------------------------            
            For j = 0 To dtDtl1.Rows.Count - 1
                Response.Write("<tr>")

                ' SMS_SubRefID
                Response.Write("<td align='left' valign='top' class='BorderBottom NinePX'  width='10%' >")
                Response.Write("" & dtDtl1.Rows(j).Item("SMS_SubRefID") & " ")
                Response.Write("</td>")

                ' Supplier
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom NinePX questions' width='20%'>")
                Response.Write(" " & dtDtl1.Rows(j).Item("Supplier") & " ")
                Response.Write("&nbsp;</td>")

                ' RequestDate
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall questions'  width='15%' >")
                Response.Write(" " & CommonFxn.DateCheck.DateToString(dtDtl1.Rows(j).Item("RequestDate"), intDtFormat) & " ")
                Response.Write("&nbsp;</td>")

                ' RequestQty
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='10%' >")
                Response.Write(" " & dtDtl1.Rows(j).Item("RequestQty") & " ")
                Response.Write("&nbsp;</td>")

                ' HO_TargetDate
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='15%' >")
                Response.Write(" " & CommonFxn.DateCheck.DateToString(dtDtl1.Rows(j).Item("HO_TargetDate"), intDtFormat) & " ")
                Response.Write("&nbsp;</td>")

                ' Sample_TargetDate
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='15%' >")
                Response.Write(" " & CommonFxn.DateCheck.DateToString(dtDtl1.Rows(j).Item("Sample_TargetDate"), intDtFormat) & " ")
                Response.Write("&nbsp;</td>")

                ' Component
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='15%'>")
                Response.Write(" " & dtDtl1.Rows(j).Item("Component") & " ")
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
            Next

            Response.Write("<tr> <td class='FourPX BorderTopSilver' colspan='7'>&nbsp;</td> </tr>")
            Response.Write("</table>")
        End Sub

        Public Sub FillRptSubGrid()
            If dtDtl2 Is Nothing Or dtDtl2.Rows.Count < 1 Then Exit Sub
            Dim j As Integer

            Response.Write("<table cellspacing='0' cellpadding='5' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Supplier</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='25%'>Component</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Actual Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='10%'>Actual Qty</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='25%'>Fabricant</td>")
            Response.Write("</tr>")
            '----------------------------- Columns Value -----------------------------------------------            
            For j = 0 To dtDtl2.Rows.Count - 1

                Response.Write("<tr>")

                ' Supplier
                Response.Write("<td align='left' valign='top' class='BorderBottom NinePX'  width='20%' >")
                Response.Write("" & dtDtl2.Rows(j).Item("Supplier") & " ")
                Response.Write("</td>")

                ' Component
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom NinePX questions' width='25%'>")
                Response.Write(" " & dtDtl2.Rows(j).Item("Component") & " ")
                Response.Write("&nbsp;</td>")

                'ActualDate
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall questions'  width='20%' >")
                Response.Write(" " & CommonFxn.DateCheck.DateToString(dtDtl2.Rows(j).Item("ActualDate"), intDtFormat) & " ")
                Response.Write("&nbsp;</td>")

                ' ActualQty
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='10%' >")
                Response.Write(" " & dtDtl2.Rows(j).Item("ActualQty") & " ")
                Response.Write("&nbsp;</td>")

                ' Fabricant
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='25%' >")
                Response.Write(" " & dtDtl2.Rows(j).Item("Fabricant") & " ")
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
            Next

            Response.Write("<tr> <td class='FourPX BorderTopSilver' colspan='5'>&nbsp;</td> </tr>")
            Response.Write("</table>")
        End Sub

        Protected Sub btn_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick, btnSkip.ServerClick, btnSubmit.ServerClick
            Dim strQry As String
            strQry = ""
            If Trim(strID) = "" Then Return
            If UCase(sender.id) = "BTNPROCESS" Then
                strQry = "" '--"EXEC EDIXProcess_V_SMS @pRowID='" & strID & "', @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "'"
            ElseIf UCase(sender.id) = "BTNSKIP" Then
                strQry = "UPDATE EDIXImport_O_SM1 SET recSkipDt = GetDate() where pRowID ='" & strID & "'"
            ElseIf UCase(sender.id) = "BTNSUBMIT" Then
                strQry = BuildUpdateQry()
                If (strQry <> "") Then
                    strQry = " UPDATE EDIXImport_O_SM1 SET " & strQry & " WHERE pRowID = '" & strID & "' "
                End If
            End If

            If strQry <> "" Then
                CommonFxn.ExecuteQuery(strQry)
            End If
        End Sub

        Protected Function BuildUpdateQry() As String
            Dim StrQry As String
            StrQry = ""
            StrQry &= IIf(hdColorMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Color_pID = '" & hdColorMap.Value & "'", "")
            StrQry &= IIf(hdProductMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Product_pID = '" & hdProductMap.Value & "' ", "")
            StrQry &= IIf(hdSeasonMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Season_pID = '" & hdSeasonMap.Value & "' ", "")
            StrQry &= IIf(hdDesignerMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Designer_pID = '" & hdDesignerMap.Value & "' ", "")
            StrQry &= IIf(hdProductManagerMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " ProductManager_pID = '" & hdProductManagerMap.Value & "' ", "")
            StrQry &= IIf(hdProdCategoryMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " ProdCategory_pID = '" & hdProdCategoryMap.Value & "' ", "")
            StrQry &= IIf(hdThemeMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Theme_pID = '" & hdThemeMap.Value & "' ", "")
            StrQry &= IIf(hdStylistMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Stylist_pID = '" & hdStylistMap.Value & "' ", "")
            Return StrQry
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIXEntry_O_SMS,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------


            sbScript.Append(" <script type='text/javascript' language='javascript'> " + vbNewLine)
            '---------------------Page Load-----------------------------------------------
            sbScript.Append(" function pLoad(){ " + vbNewLine)
            sbScript.Append(" InitJS('EDIXEntry_O_SMS', EDIXEntry_O_SMS, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " + vbNewLine)
            sbScript.Append(" }" + vbNewLine)
            '-----------------------------------------------------------------------------
            sbScript.Append(" function exit(){ window.close(); }" + vbNewLine)
            sbScript.Append(" function Home(){ " + vbNewLine)
            sbScript.Append(" parent.location='" & CommonFxn.GMainPage & "' ; }" + vbNewLine)
            sbScript.Append(" function OpenSourceHelp(jSourceID, jTextID, jTextName,jFieldIndex) { " + vbNewLine)
            sbScript.Append(" window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/helps/HelpForm.aspx?HelpNo='+ jSourceID +'&IdField='+ jTextID +'&TextField='+ jTextName +'&TextAlso=T&HelpType=&FieldIndex='+jFieldIndex+' '); " + vbNewLine)
            sbScript.Append(" } " + vbNewLine)
            '-----------------------------------------------------------------------------
            sbScript.Append(" function EditGenDef(jGenID,jMainID,jMainID2,jMainID3) {" + vbNewLine)
            sbScript.Append(" window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx?GenID='+jGenID+'&MainID='+jMainID+'&pRowID=&GenTypeID=05&OptionID=301085000'); " + vbNewLine)
            sbScript.Append(" } " + vbNewLine)
            '-----------------------------------------------------------------------------
            sbScript.Append(" function showConfirmMessage(jConfirmMessage) { " + vbNewLine)
            sbScript.Append(" return ConfirmMessage(jConfirmMessage); } " + vbNewLine)

            sbScript.Append(" </script> " + vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class
End Namespace
