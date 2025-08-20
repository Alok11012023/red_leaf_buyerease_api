Namespace BuyerEaseBH

    Partial Class EDIXEntry_V_PO
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtHdr As DataTable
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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIXEntry_V_PO))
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
                strPoNo = Convert.ToString(dtHdr.Rows(0)("Item"))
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
            sqlQry = " SELECT ISNULL(mt.ArticleNo,'') As Article, ISNULL(mt.SupplierOrder,'') As SupplierOrder,    " & _
                    " ISNULL(mt.ItemCode,'') As Item, ISNULL(itm.ItemDescr,'') As ItemMap, " & _
                    " ISNULL(mt.SupplierName,'') As Supplier, ISNULL(ahSup.DisplayName,'') As SupplierMap, " & _
                    " ISNULL(mt.PortOfLoadingDescr,'') As LoadingPort,ISNULL(gLoadPort.MainDescr,'') As LoadingPortMap, " & _
                    " ISNULL(mt.Season ,'') As Season, ISNULL(gSeason.MainDescr ,'') As SeasonMap , " & _
                    " ISNULL(mt.PriceTermDescr,'') As PriceTerm, ISNULL(gPrice.MainDescr,'') As PriceTermMap, " & _
                    " ISNULL(mt.PaymentTermDescr,'') As PaymentTerm, ISNULL(gPay.MainDescr,'') As PaymentTermMap, " & _
                    " ISNULL(mt.CustomsDesc,'') As CustomsDesc, ISNULL(mt.ShipmentDate,'') As ShipmentDate,  " & _
                    " ISNULL(mt.ShipmentETA,'') As ShipmentETA, ISNULL(mt.Pcs,0) As Pcs, ISNULL(mt.Price,0) As Price, " & _
                    " ISNULL(mt.Comment,'') AS Comment " & _
                    " FROM EDIXImport_V_PO mt " & _
                    " LEFT JOIN GenMst gSeason on gSeason.pGenRowID = mt.Season_pID and gSeason.GenID = '005' " & _
                    " LEFT JOIN GenMst gLoadPort on gLoadPort.pGenRowID = mt.PortOfLoading_pID and gLoadPort.GenID = '177' " & _
                    " LEFT JOIN GenMst gPrice on gPrice.pGenRowID = mt.PriceTerm_pID and gPrice.GenID = '165' " & _
                    " LEFT JOIN GenMst gPay on gPay.pGenRowID = mt.PaymentTerm_pID and gPay.GenID = '170' " & _
                    " LEFT JOIN AssoHeader ahSup on ahSup.pRowID = mt.Supplier_pID " & _
                    " LEFT JOIN ItemMst itm on itm.pRowID = mt.ItemID " & _
                    " WHERE mt.pRowID = '" & strID & "' "
            Dataset = CommonFxn.GetData(sqlQry)
            If (Dataset Is Nothing Or Dataset.Tables.Count < 1) Then Exit Function
            ' --------------------------------------------------------------------------------
            FillData = Dataset.Tables(0)
        End Function

        Protected Sub btn_Click(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick, btnSkip.ServerClick, btnSubmit.ServerClick
            Dim strQry As String
            strQry = ""
            If Trim(strID) = "" Then Return
            If UCase(sender.id) = "BTNPROCESS" Then
                strQry = "" '"EXEC EDIXProcess_V_PO @pRowID='" & strID & "', @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "'"
            ElseIf UCase(sender.id) = "BTNSKIP" Then
                strQry = "UPDATE EDIXImport_V_PO SET recSkipDt = GetDate() where pRowID ='" & strID & "'"
            ElseIf UCase(sender.id) = "BTNSUBMIT" Then
                strQry = BuildUpdateQry()
                If (strQry <> "") Then
                    strQry = " UPDATE EDIXImport_V_PO SET " & strQry & " WHERE pRowID = '" & strID & "' "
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
            StrQry &= IIf(hdSupplierMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Supplier_pID = '" & hdSupplierMap.Value & "' ", "")
            StrQry &= IIf(hdLoadingPortMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " PortOfLoading_pID = '" & hdLoadingPortMap.Value & "' ", "")
            StrQry &= IIf(hdPayTermMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " PriceTerm_pID = '" & hdItemMap.Value & "' ", "")
            StrQry &= IIf(hdPriceTermMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " PriceTerm_pID = '" & hdSupplierMap.Value & "' ", "")
            StrQry &= IIf(hdItemMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " ItemID = '" & hdItemMap.Value & "' ", "")
            Return StrQry
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIXEntry_V_PO,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------

            sbScript.Append(" <script type='text/javascript' language='javascript'> " + vbNewLine)
            '---------------------Page Load-----------------------------------------------
            sbScript.Append(" function pLoad(){ " + vbNewLine)
            sbScript.Append(" InitJS('EDIXEntry_V_PO', EDIXEntry_V_PO, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " + vbNewLine)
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
