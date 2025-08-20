Namespace BuyerEaseBH

    Partial Class EDIXEntry_V_SMS
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet
        Public dtHdr As DataTable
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
            Ajax.Utility.RegisterTypeForAjax(GetType(EDIXEntry_V_SMS))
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
                strIntroCode = dtHdr.Rows(0)("ID")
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
            sqlQry = " SELECT sm.pRowID, ISNULL(sm.ID,'') AS ID, ISNULL(sm.SO_Code,'') AS SO_Code,  " & _
                    " ISNULL(sm.Article_No,'') AS Article_No, ISNULL(sm.ArticleDescr,'') AS ArticleDescr, " & _
                    " ISNULL(sm.Season,'') AS Season, ISNULL(gs.MainDescr,'') AS SeasonMap, " & _
                    " ISNULL(sm.Type,'') As SampleType,ISNULL(gst.MainDescr,'') As SampleTypeMap, " & _
                    " ISNULL(sm.SupplierName,'') AS Supplier, ISNULL(ac.DisplayName,'') AS SupplierMap, " & _
                    " ISNULL(sm.AgeGroup,'') AS AgeGroup, ISNULL(gag.MainDescr,'') AS AgeGroupMap, " & _
                    " ISNULL(sm.ProductName,'') AS Product, ISNULL(gp.MainDescr,'') AS ProductMap, " & _
                    " ISNULL(sm.Qty,0) AS Qty, ISNULL(sm.Qty_Received,0) AS Qty_Received, " & _
                    " ISNULL(sm.Qty_Open,0) AS Qty_Open " & _
                    " FROM EDIXImport_V_SM sm " & _
                    " LEFT JOIN GenMst gs on gs.pGenRowID = sm.Season_pID AND gs.GenID='005' " & _
                    " LEFT JOIN GenMst gag on gag.pGenRowID = sm.AgeGroup_pID AND gag.GenID='027' " & _
                    " LEFT JOIN GenMst gp on gp.pGenRowID = sm.Product_pID AND gp.GenID='035' " & _
                    " LEFT JOIN GenMst gst on gst.pGenRowID = sm.Type_pID AND gst.GenID='490' " & _
                    " LEFT JOIN AssoContact ac on ac.pRowID = sm.Supplier_pID " & _
                    " WHERE sm.pRowID = '" & strID & "' "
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
                strQry = "" '--"EXEC EDIXProcess_V_SMS @pRowID='" & strID & "', @LocID='" & CommonFxn.ApplicationValues.Item("Location") & "'"
            ElseIf UCase(sender.id) = "BTNSKIP" Then
                strQry = "UPDATE EDIXImport_V_SM SET recSkipDt = GetDate() where pRowID ='" & strID & "'"
            ElseIf UCase(sender.id) = "BTNSUBMIT" Then
                strQry = BuildUpdateQry()
                If (strQry <> "") Then
                    strQry = " UPDATE EDIXImport_V_SM SET " & strQry & " WHERE pRowID = '" & strID & "' "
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
            StrQry &= IIf(hdSeasonMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Season_pID = '" & hdSeasonMap.Value & "' ", "")
            StrQry &= IIf(hdSupplierMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Supplier_pID = '" & hdSupplierMap.Value & "' ", "")
            StrQry &= IIf(hdTypeMap.Value.Trim() <> "", IIf(StrQry <> "", ", ", "") & " Type_pID = '" & hdTypeMap.Value & "' ", "")
           Return StrQry
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.EDIXEntry_V_SMS,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOverJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            ' ----------------------------------------------------------


            sbScript.Append(" <script type='text/javascript' language='javascript'> " + vbNewLine)
            '---------------------Page Load-----------------------------------------------
            sbScript.Append(" function pLoad(){ " + vbNewLine)
            sbScript.Append(" InitJS('EDIXEntry_V_SMS', EDIXEntry_V_SMS, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "'); " + vbNewLine)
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
