Namespace BuyerEaseBH

    Partial Class EDIXEntry_O_PO
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtHdr, dtDtl As DataTable
        Public strOptionID, strID As String
        Public strPoNo As String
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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIXEntry_O_PO))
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
                strPoNo = Convert.ToString(dtHdr.Rows(0)("BuyerPoNo"))
                dtDtl = FillSubData(strPoNo, dtHdr.Rows(0)("StyleColorRef"))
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
            sqlQry = " SELECT ISNULL(mt.BuyerPoNo,'')  As BuyerPoNo,  " & _
                    " ISNULL(mt.Season_Code,'')  As Season, ISNULL(gSeason.MainDescr,'')  As SeasonMap, " & _
                    " ISNULL(mt.StyleColorRef,'') As StyleColorRef, " & _
                    " ISNULL(mt.SizePackCode,'') As SizePackCode,ISNULL(mt.MasterBarcode,'') As MasterBarcode, " & _
                    " ISNULL(mt.Supplier_Name,'')  As Supplier, ISNULL(ahSup.DisplayName,ISNULL(ahSup.Name,''))  As SupplierMap, " & _
                    " ISNULL(mt.Manufacturer_Name,'')  As Manufacturer, ISNULL(ahMfr.DisplayName,ISNULL(ahMfr.Name,''))   As ManufacturerMap, " & _
                    " ISNULL(mt.CurrencyDescr,'')  As Currency, ISNULL(gCur.MainDescr,'')  As CurrencyMap, " & _
                    " ISNULL(mt.Price,'')  As Price, ISNULL(BuyerPODate,'') As BuyerPODate, " & _
                    " ISNULL(mt.Order_Type,'') As Order_Type, ISNULL(gOT.MainDescr,'') As Order_TypeMap," & _
                    " ISNULL(mt.HandOverDate,'') As HandOverDate, ISNULL(mt.WareHouseDate,'') As WareHouseDate, " & _
                    " ISNULL(mt.InStoreDate,'') As InStoreDate " & _
                    " FROM EDIXImport_O_PO2 mt " & _
                    " LEFT JOIN GenMst gSeason on gSeason.pGenRowID = mt.Season_pID AND gSeason.GenID = '005' " & _
                    " LEFT JOIN GenMst gCur on gCur.pGenRowID = mt.Currency_pID AND gCur.GenID = '180'  " & _
                    " LEFT JOIN GenMst gOT on gOT.pGenRowID = mt.POCatg_pID " & _
                    " LEFT JOIN AssoHeader ahSup on ahSup.pRowID = mt.Supplier_pID " & _
                    " LEFT JOIN AssoHeader ahMfr on ahMfr.pRowID = mt.Manufacturer_pID " & _
                    " WHERE mt.pRowID = '" & strID & "' "
            Dataset = CommonFxn.GetData(sqlQry)
            If (Dataset Is Nothing Or Dataset.Tables.Count < 1) Then Exit Function
            ' --------------------------------------------------------------------------------
            FillData = Dataset.Tables(0)
        End Function

        Private Function FillSubData(ByVal strOrderID As String, ByVal strColorRef As String) As DataTable
            FillSubData = Nothing
            Dim sqlQry As String
            If strID = "" Then Exit Function
            ' --------------Get Data-----------------------------------------------------
            sqlQry = " SELECT Season_Code AS Season, Color_Descr AS Color, " & _
                    "  UVC_TCO AS CustomerRefNo, Barcode_TCO AS ItemBarcode, Init_Qty AS OrderQty " & _
                    "  FROM EDIXImport_O_PO3 " & _
                    "  WHERE Order_ID ='" & strOrderID & "' AND Color_Descr ='" & strColorRef & "' "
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
 
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%' colspan='2'>Season</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Color</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Customer Ref No</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Item Bar code</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver Bold NinePX BorderLeftWhite BorderBottomSilver BorderTopSilver' width='20%'>Order Qty</td>")
            Response.Write("</tr>")
            '----------------------------- Columns Value -----------------------------------------------            
            For j = 0 To dtDtl.Rows.Count - 1

                Response.Write("<tr>")
                'Season
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall'  width='20%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("Season") & " ")
                Response.Write("</td>")

                ' Color
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='20%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("Color") & " ")
                Response.Write("&nbsp;</td>")

                ' CustomerRefNo
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions' width='20%'>")
                Response.Write(" " & dtDtl.Rows(j).Item("CustomerRefNo") & " ")
                Response.Write("&nbsp;</td>")

                'ItemBarcode
                Response.Write("<td align='left' valign='top' class='BorderBottom XXSmall questions'  width='20%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("ItemBarcode") & " ")
                Response.Write("&nbsp;</td>")

                ' OrderQty
                Response.Write("<td align='left' valign='top' class='BorderLeft BorderBottom XXSmall questions'  width='20%' >")
                Response.Write(" " & dtDtl.Rows(j).Item("OrderQty") & " ")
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
                strQry = "" '"EXEC EDIXProcess_O_PO @pRowID='" & strID & "', @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "'"
            ElseIf UCase(sender.id) = "BTNSKIP" Then
                strQry = "UPDATE EDIXImport_O_PO2 SET recSkipDt = GetDate() where pRowID ='" & strID & "'"
            ElseIf UCase(sender.id) = "BTNSUBMIT" Then
                strQry = BuildUpdateQry()
                If (strQry <> "") Then
                    strQry = " UPDATE EDIXImport_O_PO2 SET " & strQry & " WHERE pRowID = '" & strID & "' "
                End If
            End If

            If strQry <> "" Then
                CommonFxn.ExecuteQuery(strQry)
            End If
        End Sub

        Protected Function BuildUpdateQry() As String
            Dim StrQry As String

            StrQry = ""
            StrQry &= IIf(hdSeasonMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Season_pID = '" & hdSeasonMap.Value & "' ", "")
            StrQry &= IIf(hdCurrencyMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Currency_pID = '" & hdCurrencyMap.Value & "' ", "")
            StrQry &= IIf(hdSupplierMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Supplier_pID = '" & hdSupplierMap.Value & "' ", "")
            StrQry &= IIf(hdManufacturerMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Manufacturer_pID = '" & hdManufacturerMap.Value & "' ", "")

            Return StrQry
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIXEntry_O_PO,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " + vbNewLine)
            '---------------------Page Load-----------------------------------------------
            sbScript.Append(" function pLoad(){ " + vbNewLine)
            sbScript.Append(" InitJS('EDIXEntry_O_PO', EDIXEntry_O_PO, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " + vbNewLine)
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
