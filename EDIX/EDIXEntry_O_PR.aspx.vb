Namespace BuyerEaseBH

    Partial Class EDIXEntry_O_PR
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtHdr, dtDtl As DataTable
        Public strOptionID, strID As String
        Public strIntroCode As String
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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIXEntry_O_PR))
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
                btnSkip.Attributes.Add("onclick", "return showConfirmMessage('Do you want to SKIP this record?') ")
                btnProcess.Attributes.Add("onclick", "return showConfirmMessage('Do you want to PROCESS this record?') ")
                btnSubmit.Attributes.Add("onclick", "return showConfirmMessage('Do you want to UPDATE details?') ")
            End If

            dtHdr = FillData()
            If dtHdr IsNot Nothing And dtHdr.Rows.Count > 0 Then
                strIntroCode = Convert.ToString(dtHdr.Rows(0)("IntroCodeItmMst"))
                dtDtl = FillSubData(dtHdr.Rows(0)("IntroCodeSizePack"))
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
            sqlQry = "Select ISNULL(md.StyleNo,'') AS IntroCodeItmMst, ISNULL(md.StyleColorNo,'') AS IntroCodeColor, ISNULL(md.SizePack_Code,'') AS IntroCodeSizePack,  " & _
                    " ISNULL(md.Descr,'') AS ItemDescr, ISNULL(md.Brief_Descr,'') AS ItemBriefDescr, ISNULL(md.Color_Descr,'') AS Color, ISNULL(gColor.MainDescr,'') AS ColorMap, " & _
                    " ISNULL(md.SizeGroup_Descr,'') AS SizeGroup, ISNULL(gSizeGroup.MainDescr,'') AS SizeGroupMap,ISNULL(md.Season_Descr,'') AS Season, " & _
                    " ISNULL(gSeason.MainDescr,'') AS SeasonMap, ISNULL(md.Theme_Descr,'') AS Theme,ISNULL(gTheme.MainDescr,'') AS ThemeMap,  ISNULL(md.Product_Descr,'') AS Product, " & _
                    " ISNULL(gProduct.MainDescr,'') AS ProductMap, ISNULL(md.ProdSubCategory_Descr,'') AS ProdSubCategory ,ISNULL(gProdSubCategory.MainDescr,'') AS ProdSubCategoryMap," & _
                    " ISNULL(md.Classification_Descr,'') AS Classification, ISNULL(gClassification.MainDescr,'') AS ClassificationMap, ISNULL(md.Composition_Descr,'') AS Composition , " & _
                    " ISNULL(gComposition.MainDescr ,'') AS CompositionMap, ISNULL(md.Collection_Code,'') AS Collection, ISNULL(gCollection.MainDescr,'') AS CollectionMap, " & _
                    " ISNULL(md.Brand_Descr,'') AS Brand,ISNULL(gBrand.MainDescr,'') AS BrandMap, ISNULL(md.Function_Descr,'') AS FunctionDs, ISNULL(gFunction.MainDescr ,'') AS FunctionDsMap,  " & _
                    " ISNULL(md.FabricationProcedure_Descr,'') AS FabProcedure, ISNULL(gFabProc.MainDescr,'') AS FabProcedureMap,ISNULL(md.Origin_Descr,'') AS Origin," & _
                    " ISNULL(gOrigin.MainDescr,'') AS OriginMap, ISNULL(md.Transit_Days,'') AS Transit,  ISNULL(md.PortLoading_Descr,'') AS PortLoading, " & _
                    " ISNULL(gPortLoading.MainDescr,'') AS PortLoadingMap, ISNULL(md.PortDischarge_Descr,'') AS PortDischarge,ISNULL(gPortDischarge.MainDescr ,'') AS PortDischargeMap, " & _
                    " ISNULL(md.ShipVia_Descr,'') AS ShipVia, ISNULL(gShipVia.MainDescr,'') AS ShipViaMap, ISNULL(md.WC_Drying_Descr,'') AS WC_Drying,ISNULL(gDry.MainDescr,'') AS WC_DryingMap, " & _
                    " ISNULL(md.WC_Washing_Descr,'') AS WC_Washing,ISNULL(gWashing.MainDescr,'') AS WC_WashingMap, ISNULL(md.WC_ColorFastness_Descr,'') AS WC_ColorFastness, " & _
                    " ISNULL(gColorFastness.MainDescr,'') AS WC_ColorFastnessMap, ISNULL(md.WC_Cleaning_Descr,'') AS WC_Cleaning,ISNULL(gCleaning.MainDescr,'') AS WC_CleaningMap, " & _
                    " ISNULL(md.WC_Ironing_Descr,'') AS WC_Ironing, ISNULL(gIroning.MainDescr,'') AS WC_IroningMap, ISNULL(md.Buyer_FirstName,'') AS Buyer, ISNULL(acBuyer.DisplayName,'') AS BuyerMap," & _
                    " ISNULL(md.ProductManager_FirstName,'') AS ProductManager, ISNULL(acProdManager.DisplayName,'') AS ProductManagerMap, ISNULL(md.Designer_FirstName,'') AS Designer, " & _
                    " ISNULL(acDesigner.DisplayName,'') AS DesignerMap, ISNULL(md.Factory_Name,'') AS Factory,ISNULL(acCompany.DisplayName,'') AS FactoryMap, ISNULL(md.Supplier_Name,'') AS  Supplier, " & _
                    " ISNULL(acSupplier.DisplayName,'') AS SupplierMap, ISNULL(md.StyleWise_SizePack,'') AS SizePackStyleWise, ISNULL(md.HSC,'') AS HSCode " & _
                    " FROM EDIXImport_O_PR1 md " & _
                    " LEFT JOIN GenMst gColor ON gColor.pGenRowID = md.Color_pID  " & _
                    " LEFT JOIN GenMst gSizeGroup ON gSizeGroup.pGenRowID = md.SizeGroup_pID  " & _
                    " LEFT JOIN GenMst gSeason ON gSeason.pGenRowID = md.Season_pID  " & _
                    " LEFT JOIN GenMst gTheme ON gTheme.pGenRowID = md.Theme_pID  " & _
                    " LEFT JOIN GenMst gProduct ON gProduct.pGenRowID = md.Product_pID  " & _
                    " LEFT JOIN GenMst gProdSubCategory ON gProdSubCategory.pGenRowID = md.ProdSubCategory_pID  " & _
                    " LEFT JOIN GenMst gClassification ON gClassification.pGenRowID = md.Classification_pID  " & _
                    " LEFT JOIN GenMst gComposition ON gComposition.pGenRowID = md.Composition_pID  " & _
                    " LEFT JOIN GenMst gCollection ON gCollection.pGenRowID = md.Collection_pID  " & _
                    " LEFT JOIN GenMst gBrand ON gBrand.pGenRowID = md.Brand_pID  " & _
                    " LEFT JOIN GenMst gFunction ON gFunction.pGenRowID = md.Function_pID  " & _
                    " LEFT JOIN GenMst gFabProc ON gFabProc.pGenRowID = md.FabricationProcedure_pID  " & _
                    " LEFT JOIN GenMst gOrigin ON gOrigin.pGenRowID = md.Origin_pID  " & _
                    " LEFT JOIN GenMst gPortLoading ON gPortLoading.pGenRowID = md.PortLoading_pID  " & _
                    " LEFT JOIN GenMst gPortDischarge ON gPortDischarge.pGenRowID = md.PortDischarge_pID  " & _
                    " LEFT JOIN GenMst gDry ON gDry.pGenRowID = md.WC_Drying_pID  " & _
                    " LEFT JOIN GenMst gShipVia ON gShipVia.pGenRowID = md.ShipVia_pID  " & _
                    " LEFT JOIN GenMst gWashing ON gWashing.pGenRowID = md.WC_Washing_pID  " & _
                    " LEFT JOIN GenMst gColorFastness ON gColorFastness.pGenRowID = md.WC_ColorFastness_pID  " & _
                    " LEFT JOIN GenMst gCleaning ON gCleaning.pGenRowID = md.WC_Cleaning_pID  " & _
                    " LEFT JOIN GenMst gIroning ON gIroning.pGenRowID = md.WC_Ironing_pID  " & _
                    " LEFT JOIN AssoContact acBuyer ON acBuyer.pRowID = md.Buyer_pID  " & _
                    " LEFT JOIN AssoContact acProdManager ON acProdManager.pRowID = md.ProductManager_pID  " & _
                    " LEFT JOIN AssoContact acDesigner ON acDesigner.pRowID = md.Designer_pID  " & _
                    " LEFT JOIN AssoContact acCompany ON acCompany.pRowID = md.Factory_pID  " & _
                    " LEFT JOIN AssoContact acSupplier ON acSupplier.pRowID = md.Supplier_pID  " & _
                    " WHERE md.pRowID = '" & strID & "' "
            Dataset = CommonFxn.GetData(sqlQry)
            If (Dataset Is Nothing Or Dataset.Tables.Count < 1) Then Exit Function
            ' --------------------------------------------------------------------------------
            FillData = Dataset.Tables(0)
        End Function

        Private Function FillSubData(ByVal strIntro As String) As DataTable
            FillSubData = Nothing
            Dim sqlQry As String
            If strID = "" Then Exit Function
            ' --------------Get Data-----------------------------------------------------
            sqlQry = " SELECT SKU_Barcode as SKUBarcode, Pack_BarCode as PackBarcode, " & _
                    " UL_TCO, Color_Descr as Color, Size_Descr as Size, Packing_Qty as  Qty " & _
                    " From EDIXImport_O_PR2 md " & _
                    " where SizePack_Code ='" & strIntro & "' "
            Dataset = CommonFxn.GetData(sqlQry)
            If (Dataset Is Nothing Or Dataset.Tables.Count < 1) Then Exit Function
            ' --------------------------------------------------------------------------------
            FillSubData = Dataset.Tables(0)
        End Function

        Public Sub FillSubGrid()
            If dtDtl Is Nothing Or dtDtl.Rows.Count < 1 Then Exit Sub
            Dim j As Integer
            Dim strAnchorEDIFile As String

            Response.Write("<table cellspacing='0' cellpadding='5' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='25%'>SKU Barcode</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='25%'>Pack Barcode</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='10%'>UL Or TCO</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Color</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='15%'>Size</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='10%'>Quantity</td>")
            Response.Write("</tr>")
            '----------------------------- Columns Value -----------------------------------------------            
            For j = 0 To dtDtl.Rows.Count - 1

                strAnchorEDIFile = "# "
                Response.Write("<tr>")

                ' SKU Barcode
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom NinePX questions' width='25%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("SKUBarcode") & " ")
                Response.Write("&nbsp;</td>")

                'Pack Barcode
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall questions'  width='25%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("PackBarcode") & " ")
                Response.Write("&nbsp;</td>")

                ' UL_TCO
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='10%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("UL_TCO") & " ")
                Response.Write("&nbsp;</td>")

                ' Color
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='15%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("Color") & " ")
                Response.Write("&nbsp;</td>")

                ' Size
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='15%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("Size") & " ")
                Response.Write("&nbsp;</td>")

                ' Quantity
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='10%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("Qty") & " ")
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
            Next

            Response.Write("<tr> <td class='FourPX BorderTopSilver' colspan='7'>&nbsp;</td> </tr>")
            Response.Write("</table>")
        End Sub

        Protected Sub btn_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick, btnSkip.ServerClick, btnSubmit.ServerClick
            Dim strQry As String
            strQry = ""
            If Trim(strID) = "" Then Return
            If UCase(sender.id) = "BTNPROCESS" Then
                strQry = ""     ' "EXEC EDIXProcess_O_PR @pRowID='" & strID & "', @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "'"
            ElseIf UCase(sender.id) = "BTNSKIP" Then
                strQry = "UPDATE EDIXImport_O_PR1 SET recSkipDt = GetDate() where pRowID ='" & strID & "'"
            ElseIf UCase(sender.id) = "BTNSUBMIT" Then
                strQry = BuildUpdateQry()
                If (strQry <> "") Then
                    strQry = " UPDATE EDIXImport_O_PR1 SET " & strQry & " WHERE pRowID = '" & strID & "' "
                End If
            End If

            If strQry <> "" Then
                CommonFxn.ExecuteQuery(strQry)
                dtHdr = FillData()
                If dtHdr IsNot Nothing And dtHdr.Rows.Count > 0 Then
                    strIntroCode = Convert.ToString(dtHdr.Rows(0)("IntroCodeItmMst"))
                    dtDtl = FillSubData(dtHdr.Rows(0)("IntroCodeSizePack"))
                End If
            End If
        End Sub

        Protected Function BuildUpdateQry() As String
            Dim StrQry As String
            StrQry = ""
            StrQry &= IIf(hdColorMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Color_pID = '" & hdColorMap.Value & "'", "")
            StrQry &= IIf(hdSizeGroupMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " SizeGroup_pID = '" & hdSizeGroupMap.Value & "' ", "")
            StrQry &= IIf(hdSeasonMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Season_pID = '" & hdSeasonMap.Value & "' ", "")
            StrQry &= IIf(hdThemeMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Theme_pID = '" & hdThemeMap.Value & "' ", "")
            StrQry &= IIf(hdProductMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Product_pID = '" & hdProductMap.Value & "' ", "")
            StrQry &= IIf(hdProdSubCategoryMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " ProdSubCategory_pID = '" & hdProdSubCategoryMap.Value & "' ", "")
            StrQry &= IIf(hdClassificationMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Classification_pID = '" & hdClassificationMap.Value & "' ", "")
            StrQry &= IIf(hdCompositionMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Composition_pID = '" & hdCompositionMap.Value & "' ", "")
            StrQry &= IIf(hdCollectionMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Collection_pID = '" & hdCollectionMap.Value & "' ", "")
            StrQry &= IIf(hdBrandMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Brand_pID = '" & hdBrandMap.Value & "' ", "")
            StrQry &= IIf(hdFunctionMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Function_pID = '" & hdFunctionMap.Value & "' ", "")
            StrQry &= IIf(hdFabProcedureMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " FabricationProcedure_pID = '" & hdFabProcedureMap.Value & "' ", "")
            StrQry &= IIf(hdPortLoadingMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " PortLoading_pID = '" & hdPortLoadingMap.Value & "' ", "")
            StrQry &= IIf(hdPortDischargeMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " PortDischarge_pID = '" & hdPortDischargeMap.Value & "' ", "")
            StrQry &= IIf(hdOriginMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Origin_pID = '" & hdOriginMap.Value & "' ", "")
            StrQry &= IIf(hdShipViaMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " ShipVia_pID = '" & hdShipViaMap.Value & "' ", "")
            StrQry &= IIf(hdDryingMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " WC_Drying_pID = '" & hdDryingMap.Value & "' ", "")
            StrQry &= IIf(hdWashing.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " WC_Washing_pID = '" & hdWashing.Value & "' ", "")
            StrQry &= IIf(hdColorFastnessMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " WC_ColorFastness_pID = '" & hdColorFastnessMap.Value & "' ", "")
            StrQry &= IIf(hdCleaningMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " WC_Cleaning_pID = '" & hdCleaningMap.Value & "' ", "")
            StrQry &= IIf(hdIroningMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " WC_Ironing_pID = '" & hdIroningMap.Value & "' ", "")
            StrQry &= IIf(hdBuyerMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Buyer_pID = '" & hdBuyerMap.Value & "' ", "")
            StrQry &= IIf(hdProductManagerMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " ProductManager_pID = '" & hdProductManagerMap.Value & "' ", "")
            StrQry &= IIf(hdDesignerMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Designer_pID = '" & hdDesignerMap.Value & "' ", "")
            StrQry &= IIf(hdFactoryMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Factory_pID = '" & hdFactoryMap.Value & "' ", "")
            StrQry &= IIf(hdSupplierMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Supplier_pID = '" & hdSupplierMap.Value & "' ", "")
            Return StrQry

        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIXEntry_O_PR,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " + vbNewLine)
            '---------------------Page Load-----------------------------------------------
            sbScript.Append(" function pLoad(){ " + vbNewLine)
            sbScript.Append(" InitJS('EDIXEntry_O_PR', EDIXEntry_O_PR, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " + vbNewLine)
            sbScript.Append(" }" + vbNewLine)
            '-----------------------------------------------------------------------------
            sbScript.Append(" function exit(){ window.close(); }" + vbNewLine)
            sbScript.Append(" function Home(){ " + vbNewLine)
            sbScript.Append(" parent.location='" & CommonFxn.GMainPage & "' ; }" + vbNewLine)
            sbScript.Append(" function OpenSourceHelp(jSourceID, jTextID, jTextName, jVal) { " + vbNewLine)
            sbScript.Append("  var sSearch; sSearch =''; " + vbNewLine)
            sbScript.Append(" if(jSourceID=='978') { " + vbNewLine)
            sbScript.Append("  sSearch ='GenID='+jVal+''; " + vbNewLine)
            sbScript.Append(" jVal='';}" + vbNewLine)
            sbScript.Append(" window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/helps/HelpForm.aspx?HelpNo='+ jSourceID +'&IdField='+ jTextID +'&TextField='+ jTextName +'&TextAlso=T&HelpType=&FieldIndex='+jVal+'&SearchOn='+sSearch+' '); " + vbNewLine)
            sbScript.Append(" } " + vbNewLine)
            '-----------------------------------------------------------------------------
            sbScript.Append(" function EditGenDef(jGenID,jMainID,jMainID2,jMainID3) {" + vbNewLine)
            sbScript.Append("switch (jGenID) {" + vbNewLine)
            sbScript.Append("   case 'ASSOHDR' : " + vbNewLine)
            sbScript.Append("       window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/AssociateMaster/AssoRight.aspx" + "?GenTypeID=10&OptionID=301052000&AssociateTypeID='+jMainID+'&AssoType='+jMainID2+'&AssoID=&Mode=1&Param='); " + vbNewLine)
            sbScript.Append("       break;" + vbNewLine)
            sbScript.Append("   default: " + vbNewLine)
            sbScript.Append("       window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx?GenID='+jGenID+'&MainID='+jMainID+'&pRowID=&GenTypeID=05&OptionID=301085000'); " + vbNewLine)
            sbScript.Append("       break;" + vbNewLine)
            sbScript.Append(" } }" + vbNewLine)
            '-----------------------------------------------------------------------------
            sbScript.Append(" function showConfirmMessage(jConfirmMessage) { " + vbNewLine)
            sbScript.Append(" return ConfirmMessage(jConfirmMessage); } " + vbNewLine)

            sbScript.Append(" </script> " + vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class
End Namespace
