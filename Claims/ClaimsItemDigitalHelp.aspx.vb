Namespace BuyerEaseBH

    Partial Class ClaimsItemDigitalHelp
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public DicCapFxn As DictionaryCaption
        Public FrontObject As FrontCommon

        Public DataSet As DataSet
        Public dtClaimsItemDigitalHelp As DataTable

        Public sC1Win, strClaimItemDtlID, strDigitalIDs As String
        Public intMode, intRowIndex As Integer
        Public blnTnA, blnShowCommercialInfo As Boolean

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
            Ajax.Utility.RegisterTypeForAjax(GetType(ClaimsItemDigitalHelp))
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            DicCapFxn = New DictionaryCaption(CommonFxn)
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            sC1Win = Trim(Request("__gsC1Win"))
            strClaimItemDtlID = Trim(Request("ClaimItemDtlID"))
            strDigitalIDs = Trim(Request("SelectedID"))
            intRowIndex = Val(Request("RowIndex"))

            If Trim(strClaimItemDtlID) = "" Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            FillData()
            DicCapFxn.LoadDictionaryCaption("51")

            Me.Title = DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~303") '"WorkmanShip Digital(s)"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub FillData()
            Dim strQry As String
            Dim ds As DataSet
            ' -- Build Query ---------------------------------------------------
            strQry = " SELECT QRDtl.pRowID, ISNULL(QRDtl.Title,'') As ImgTitle, " & _
                " ImageSymbol = (CASE WHEN ISNULL(QRDtl.ImageSymbol,'') <> '' THEN ISNULL(QRDtl.ImageSymbol,'') ELSE '[' + dbo.GetCharSequence(ISNULL(QRDtl.ImageSqn,0), 0) +']' END)," & _
                " ISNULL(QRDtl.ImageName,'') As ImgName, ISNULL(QRDtl.ImageExtn,'') As ImageExtn, " & _
                " 1 As IsSelected, PATINDEX('%'+QRDtl.pRowID+'%', '" & strDigitalIDs & "') As recType " & _
                " FROM ClaimItemDtl_Image QRDtl " & _
                " INNER JOIN ClaimItemDtl QRHdr on QRHdr.pRowID = QRDtl.ClaimItemDtlID " & _
                " WHERE QRDtl.ClaimItemDtlID = '" & Trim(strClaimItemDtlID) & "' " & _
                "       AND QRDtl.pRowID IN ('" & Replace(strDigitalIDs, ",", "', '") & "') " & _
                "           UNION         " & _
                " SELECT QRDtl.pRowID, ISNULL(QRDtl.Title,'') As ImgTitle, " & _
                " ImageSymbol = (CASE WHEN ISNULL(QRDtl.ImageSymbol,'') <> '' THEN ISNULL(QRDtl.ImageSymbol,'') ELSE '[' + dbo.GetCharSequence(ISNULL(QRDtl.ImageSqn,0), 0) +']' END)," & _
                " ISNULL(QRDtl.ImageName,'') As ImgName, ISNULL(QRDtl.ImageExtn,'') As ImageExtn, " & _
                " 0 As IsSelected, 9999 As recType " & _
                " FROM ClaimItemDtl_Image QRDtl " & _
                " INNER JOIN ClaimItemDtl QRHdr on QRHdr.pRowID = QRDtl.ClaimItemDtlID " & _
                " WHERE QRDtl.ClaimItemDtlID = '" & Trim(strClaimItemDtlID) & "' " & _
                "      AND QRDtl.pRowID NOT IN ('" & Replace(strDigitalIDs, ",", "', '") & "') " & _
                " ORDER BY recType "
            ' ------------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtClaimsItemDigitalHelp = ds.Tables(0)
        End Sub
#End Region

#Region " Client Side Script "
        Protected Function BuildClientSideScript_ClaimsItemDigitalHelp() As String
            Dim iLoop As Integer
            Dim strSomeScript As String
            strSomeScript = ""
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~304") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~249") & vbNewLine
            strSomeScript &= DicCapFxn.GetDictionaryCaptionJS(DictionaryCaption.LanguageType.BaseLanguage, "51~305") & vbNewLine

            ' ---------- Initiate JS ----------------------------------------------------------------------
            strSomeScript &= "Claims_Item_DigitalHelp_setVars(2, " & intRowIndex & ", '" & Trim(sC1Win) & "');" & vbNewLine
            ' ---------------------------------------------------------------------------------------------

            ' ---------- Show Rows ------------------------------------------------------------------------
            For iLoop = 0 To dtClaimsItemDigitalHelp.Rows.Count - 1
                strSomeScript &= "Claims_Item_DigitalHelp_addItem('" & Trim(dtClaimsItemDigitalHelp.Rows(iLoop).Item("pRowID")) & "', " _
                    & " '" & Replace(Trim(dtClaimsItemDigitalHelp.Rows(iLoop).Item("ImageSymbol")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtClaimsItemDigitalHelp.Rows(iLoop).Item("ImgTitle")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtClaimsItemDigitalHelp.Rows(iLoop).Item("ImgName")), "'", "&#39;") & "', " _
                    & " " & Val(dtClaimsItemDigitalHelp.Rows(iLoop).Item("IsSelected")) & ");" & vbNewLine
            Next
            ' ---------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ClaimsItemDigitalHelp,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('ClaimsItemDigitalHelp', ClaimsItemDigitalHelp, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            Page.ClientScript.RegisterClientScriptInclude("Claims_Item_DigitalHelpHTC_JS", "Scripts/Claims_Item_DigitalHelp.js")
            sbScript.Append(BuildClientSideScript_ClaimsItemDigitalHelp())
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Not Page.IsPostBack Then
                If Trim(sC1Win) <> "" Then
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'size', '500~400'); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'center', ''); " & vbNewLine)
                    sbScript.Append("   jsC1Window_SetAttribute('" & sC1Win & "', 'title', '" & DicCapFxn.GetDictionaryCaption(DictionaryCaption.LanguageType.BaseLanguage, "51~303") & "'); " & vbNewLine)
                Else
                    sbScript.Append("   jsSetWindowPosition(500, 400, true); " & vbNewLine)
                End If
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region

    End Class
End Namespace

