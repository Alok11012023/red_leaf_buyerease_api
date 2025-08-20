Namespace BuyerEaseBH

    Partial Class EDIXEntry_V_PR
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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIXEntry_V_PR))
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
                strIntroCode = Convert.ToString(dtHdr.Rows(0)("IntroCode"))
                dtDtl = FillSubData(strIntroCode)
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
            sqlQry = "Select ISNULL(itm.ArticleNo,'') as IntroCode, ISNULL(itm.StyleID,'') as StyleID, " & _
                    " ISNULL(itm.AgeGroup,'') as AgeGroup, ISNULL(gAgeGroup.MainDescr,'') as AgeGroupMap, " & _
                    " ISNULL(itm.ProductName,'') as Product,ISNULL(gProduct.MainDescr,'') as ProductMap, " & _
                    " ISNULL(itm.Brand,'') as Brand,ISNULL(gBrand.MainDescr,'') as BrandMap," & _
                    " ISNULL(itm.Collection,'') as Collection,ISNULL(gCollection.MainDescr,'') as CollectionMap, " & _
                    " ISNULL(itm.SizeRange,'') as SizeGroup ,ISNULL(gSizeGroup.MainDescr,'') as SizeGroupMap, " & _
                    " ISNULL(itm.DesignerName,'') as Designer,ISNULL(acDesigner.DisplayName,'') as DesignerMap, " & _
                    " ISNULL(itm.Theme,'') as Theme,ISNULL(gTheme.MainDescr,'') as ThemeMap, " & _
                    " ISNULL(itm.Season,'') as Season,ISNULL(gSeason.MainDescr,'') as SeasonMap, " & _
                    " ISNULL(itm.Fabric,'') as Fabric,ISNULL(gFabric.MainDescr,'') as FabricMap, " & _
                    " ISNULL(itm.Weight,'') as Weight,ISNULL(itm.Gage,'') as Gage , " & _
                    " ISNULL(itm.ExtraInfo,'') as Descr ,ISNULL(itm.Style,'')  as BriefDescr , " & _
                    " ISNULL(itm.CustomerName,'')  as Customer, ISNULL(acCustomer.DisplayName,'') as CustomerMap, " & _
                    " ISNULL(itm.SupplierName,'') as Supplier, ISNULL(acSupplier.DisplayName,'') as SupplierMap, " & _
                    " ISNULL(itm.PreferredCountry,'')  as PreCountry, ISNULL(gPreCountry.MainDescr,'') as PreCountryMap, " & _
                    " ISNULL(itm.Composition,'') as Composition, ISNULL(gComposition.MainDescr,'') as CompositionMap, " & _
                    " ISNULL(itm.Texture,'') as Texture, ISNULL(gTexture.MainDescr,'') as TextureMap " & _
                    " FROM EDIXImport_V_PR1 itm " & _
                    " LEFT JOIN genMst gAgeGroup on gAgeGroup.pGenRowID =itm.AgeGroup_pID  " & _
                    " LEFT JOIN genMst gProduct on gProduct.pGenRowID =itm.Product_pID " & _
                    " LEFT JOIN genMst gBrand on gBrand.pGenRowID =itm.Brand_pID " & _
                    " LEFT JOIN genMst gCollection on gCollection.pGenRowID =itm.Collection_pID " & _
                    " LEFT JOIN genMst gSizeGroup on gSizeGroup.pGenRowID =itm.SizeGroup_pID " & _
                    " LEFT JOIN genMst gTheme on gTheme.pGenRowID =itm.Theme_pID " & _
                    " LEFT JOIN genMst gSeason on gSeason.pGenRowID =itm.Season_pID " & _
                    " LEFT JOIN genMst gFabric on gFabric.pGenRowID =itm.Fabric_pID" & _
                    " LEFT JOIN genMst gPreCountry on gPreCountry.pGenRowID =itm.PreferredCountry_pID " & _
                    " LEFT JOIN genMst gComposition on gComposition.pGenRowID =itm.Composition_pID " & _
                    " LEFT JOIN genMst gTexture on gTexture.pGenRowID =itm.Function_pID " & _
                    " LEFT JOIN AssoContact acCustomer on acCustomer.pRowID = itm.EndCustomer_ID " & _
                    " LEFT JOIN AssoContact acSupplier on acSupplier.pRowID = itm.Supplier_pID " & _
                    " LEFT JOIN AssoContact acDesigner on acDesigner.pRowID = itm.Designer_pID " & _
                    " WHERE itm.pRowID = '" & strID & "' "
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
            sqlQry = " SELECT ItemCode, CartonBarcode, ArticleNo, Combo, " & _
                    " Quantity, SKU_Barcode, IntrastatCode, GrossWeight, NetWeight, Width, Length, Height, " & _
                    " Color, SizeCode, PreferredCountry, Composition, Fabric, Season, Collection " & _
                    " From EDIXImport_V_PR2 " & _
                    " where ArticleNo ='" & strIntro & "' "
            Dataset = CommonFxn.GetData(sqlQry)
            If (Dataset Is Nothing Or Dataset.Tables.Count < 1) Then Exit Function
            ' --------------------------------------------------------------------------------
            FillSubData = Dataset.Tables(0)
        End Function

        Public Sub FillSubGrid()
            If dtDtl Is Nothing Or dtDtl.Rows.Count < 1 Then Exit Sub
            Dim j As Integer

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")

            ' ---------------- Heading -----------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Item Code</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Article code</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Combo</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Intrastat Code</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='10%'>SKU Barcode</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Carton Barcode</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Color</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Size</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Quantity</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Preferred Country</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Composition</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Gross Weight</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Net Weight</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Width</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Length</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Height</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Fabric</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Season</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='5%'>Collection</td>")
            Response.Write("</tr>")
            '----------------------------- Columns Value -----------------------------------------------            
            For j = 0 To dtDtl.Rows.Count - 1
                Response.Write("<tr>")
                'ItemCode
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall'  width='5%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("ItemCode") & " ")
                Response.Write("</td>")

                ' ArticleNo
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("ArticleNo") & " ")
                Response.Write("&nbsp;</td>")

                ' Combo
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("Combo") & " ")
                Response.Write("&nbsp;</td>")

                'IntrastatCode
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall questions'  width='5%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("IntrastatCode") & " ")
                Response.Write("&nbsp;</td>")

                ' SKU_Barcode
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='10%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("SKU_Barcode") & " ")
                Response.Write("&nbsp;</td>")

                ' CartonBarcode
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='5%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("CartonBarcode") & " ")
                Response.Write("&nbsp;</td>")

                ' Color
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='5%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("Color") & " ")
                Response.Write("&nbsp;</td>")

                ' Size
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='5%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("SizeCode") & " ")
                Response.Write("&nbsp;</td>")

                ' Quantity
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("Quantity") & " ")
                Response.Write("&nbsp;</td>")

                ' PreferredCountry
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("PreferredCountry") & " ")
                Response.Write("&nbsp;</td>")

                ' Composition
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("Composition") & " ")
                Response.Write("&nbsp;</td>")

                ' GrossWeight
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("GrossWeight") & " ")
                Response.Write("&nbsp;</td>")

                ' NetWeight
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("NetWeight") & " ")
                Response.Write("&nbsp;</td>")

                ' Width
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("Width") & " ")
                Response.Write("&nbsp;</td>")

                ' Length
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("Length") & " ")
                Response.Write("&nbsp;</td>")

                ' Height
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("Height") & " ")
                Response.Write("&nbsp;</td>")

                ' Fabric
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("Fabric") & " ")
                Response.Write("&nbsp;</td>")

                ' Season
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("Season") & " ")
                Response.Write("&nbsp;</td>")

                ' Collection
                Response.Write("<td align='right' valign='top' class='BorderLeft BorderBottom BorderRight XXSmall questions' width='5%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("Collection") & " ")
                Response.Write("&nbsp;</td>")

                Response.Write("</tr>")
            Next

            Response.Write("<tr> <td class='FourPX BorderTopSilver' colspan='19'>&nbsp;</td> </tr>")
            Response.Write("</table>")
        End Sub

        Protected Sub btn_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick, btnSkip.ServerClick, btnSubmit.ServerClick
            Dim strQry As String
            strQry = ""
            If Trim(strID) = "" Then Return
            If UCase(sender.id) = "BTNPROCESS" Then
                strQry = "EXEC EDIXProcess_V_Prod @pRowID='" & strID & "', @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "'"
            ElseIf UCase(sender.id) = "BTNSKIP" Then
                strQry = "UPDATE EDIXImport_V_PR1 SET recSkipDt = GetDate() where pRowID ='" & strID & "'"
            ElseIf UCase(sender.id) = "BTNSUBMIT" Then
                strQry = BuildUpdateQry()
                If (strQry <> "") Then
                    strQry = " UPDATE EDIXImport_V_PR1 SET " & strQry & " WHERE pRowID = '" & strID & "' "
                End If
            End If

            If strQry <> "" Then
                CommonFxn.ExecuteQuery(strQry)
            End If
        End Sub

        Protected Function BuildUpdateQry() As String
            Dim StrQry As String

            StrQry = ""
            StrQry &= IIf(hdAgeMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " AgeGroup_pID = '" & hdAgeMap.Value & "'", "")
            StrQry &= IIf(hdProductMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Product_pID = '" & hdProductMap.Value & "' ", "")
            StrQry &= IIf(hdBrandMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Brand_pID = '" & hdBrandMap.Value & "' ", "")
            StrQry &= IIf(hdCollectionMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Collection_pID = '" & hdCollectionMap.Value & "' ", "")
            StrQry &= IIf(hdSizeGroupMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " SizeGroup_pID = '" & hdSizeGroupMap.Value & "' ", "")
            StrQry &= IIf(hdThemeMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Theme_pID = '" & hdThemeMap.Value & "' ", "")
            StrQry &= IIf(hdSeasonMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Season_pID = '" & hdSeasonMap.Value & "' ", "")
            StrQry &= IIf(hdTextureMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Function_pID = '" & hdTextureMap.Value & "' ", "")
            StrQry &= IIf(hdPreCountryMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " PreferredCountry_pID = '" & hdPreCountryMap.Value & "' ", "")
            StrQry &= IIf(hdCompositionMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Composition_pID = '" & hdCompositionMap.Value & "' ", "")
            StrQry &= IIf(hdTextureMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Function_pID = '" & hdTextureMap.Value & "' ", "")
            StrQry &= IIf(hdSupplierMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Supplier_pID = '" & hdSupplierMap.Value & "' ", "")
            StrQry &= IIf(hdDesignerMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Designer_pID = '" & hdDesignerMap.Value & "' ", "")
            StrQry &= IIf(hdFabProcedureMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Fabric_pID = '" & hdFabProcedureMap.Value & "' ", "")
            Return StrQry
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIXEntry_V_PR,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------


            sbScript.Append(" <script type='text/javascript' language='javascript'> " + vbNewLine)
            '---------------------Page Load-----------------------------------------------
            sbScript.Append(" function pLoad(){ " + vbNewLine)
            sbScript.Append(" InitJS('EDIXEntry_V_PR', EDIXEntry_V_PR, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " + vbNewLine)
            sbScript.Append(" }" + vbNewLine)
            '-----------------------------------------------------------------------------
            sbScript.Append(" function exit(){ window.close(); }" + vbNewLine)
            sbScript.Append(" function Home(){ " + vbNewLine)
            sbScript.Append(" parent.location='" & CommonFxn.GMainPage & "' ; }" + vbNewLine)
            sbScript.Append(" function OpenSourceHelp(jSourceID, jTextID, jTextName,jVal) { " + vbNewLine)
            sbScript.Append(" if(jSourceID=='MMH') { " + vbNewLine)
            sbScript.Append(" window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/MaterialMaster/MaterialNavDtl.aspx?OptionID=301068000&IdField='+jTextID+'&TextField='+jTextName+'&ItemTypeID='+jVal+'&ItemCatgID=&intmode=2&NAVMode=6 '); " + vbNewLine)
            sbScript.Append(" } else {" + vbNewLine)
            sbScript.Append(" window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/helps/HelpForm.aspx?HelpNo='+ jSourceID +'&IdField='+ jTextID +'&TextField='+ jTextName +'&TextAlso=T&HelpType=&FieldIndex='+jVal+' '); " + vbNewLine)
            sbScript.Append(" }  } " + vbNewLine)
            '-----------------------------------------------------------------------------
            sbScript.Append(" function EditGenDef(jGenID,jMainID,jMainID2,jMainID3) {" + vbNewLine)
            sbScript.Append("	switch (jGenID) {" + vbNewLine)
            sbScript.Append("	    case 'MM' :    " + vbNewLine)
            sbScript.Append("				window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/MaterialMaster/MaterialNavDtl.aspx?OptionID=301068000&ItemTypeID='+jMainID+'&intmode=2 '); " + vbNewLine)
            sbScript.Append("				break; " + vbNewLine)
            sbScript.Append("	    default :" + vbNewLine)
            sbScript.Append("	            window.open('" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Master/General/GenRight.aspx?GenID='+jGenID+'&MainID='+jMainID+'&pRowID=&GenTypeID=05&OptionID=301085000'); " + vbNewLine)
            sbScript.Append("           } " + vbNewLine)
            sbScript.Append("	return;} " + vbNewLine)
            '-----------------------------------------------------------------------------
            sbScript.Append(" function showConfirmMessage(jConfirmMessage) { " + vbNewLine)
            sbScript.Append(" return ConfirmMessage(jConfirmMessage); } " + vbNewLine)

            sbScript.Append(" </script> " + vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class
End Namespace
