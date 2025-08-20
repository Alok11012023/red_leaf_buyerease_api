Namespace BuyerEaseBH

    Partial Class ProductCatalogDetail
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds As DataSet
        Public dtHdr, dtCollection, dtKeyword As DataTable
        Public strpRowID, strImageFileName, strAuditLog As String


        '--------------------------------------------------------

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
            Ajax.Utility.RegisterTypeForAjax(GetType(ProductCatalogDetail))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            strpRowID = Trim(Request("pRowID"))

            If Trim(Request("hdStyleRowID")) <> "" Then strpRowID = Trim(Request("hdStyleRowID"))
            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)
            Me.Title = Trim(dtHdr.Rows(0).Item("ProdDescr")) & " Details"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()

        End Sub


#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strQry As String

            ' -- Load Style Header ------------------------------------------- 
            strQry = "Select Itm.pRowID, ISNULL(Itm.ItemNo,'') As ItemNo, " & _
                " ISNULL(GenP.MainDescr,'') As ProdDescr, ISNULL(GenSC.MainDescr,'') As SubCatgDescr, " & _
                " ISNULL(GenC.MainDescr,'') As CatgDescr, ISNULL(Itm.ItemDescr, '') As ItemDescr, " & _
                " ISNULL(mm.ItemDescr,'') As BaseMatDescr,  Itm.ComposDescr, " & _
                " Itm.Weight, Itm.cbm, Itm.weightunit, " & _
                " ISNULL(Itm.ImageName,'') as ImageName, ISNULL(Itm.ImageExtn,'') as ImageExtn, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Itm.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Itm.recAddDt) recAddDt, " & _
                " ISNULL(GenU.MainDescr,'') As UnitDescr, " & _
                " Itm.recEnable, IsNull(Itm.ItemShow,0) As ItemShow " & _
                " " & _
                " From ItemMst Itm " & _
                " Inner Join CountSKU on CountSKU.pRowID = Itm.pRowID " & _
                " Left outer join GenMst GenP On Genp.pGenRowID = Itm.ProdID And GenP.GenID ='035' " & _
                " Left outer join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID ='020' " & _
                " Left outer join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID ='015' " & _
                " Left outer join GenMst GenComp On GenComp.pGenRowID = Itm.ComposID " & _
                " Left outer join GenMst GenU On Itm.UnitID=GenU.pGenRowID " & _
                " Left outer join vwMaterialMst mm On mm.pRowID = Itm.BaseMatID " & _
                " Left outer join UserMaster um On um.pUserID = Itm.recUser " & _
                " Where Itm.pRowID = '" & strpRowID & "'"
            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

            If dtHdr.Rows.Count > 0 Then
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                'strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))

            Else
                Return False
            End If

            Dim strFileName, strFilePath As String
            strFileName = Trim(dtHdr.Rows(0).Item("ImageName"))
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
             & "Images\" & strFileName
            If Trim(strFileName) <> "" And UCase(Dir(strFilePath)) = UCase(strFileName) Then
                strImageFileName = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                 & "Images/" & strFileName
            End If


            ' ===== Load Rate List ======================================================================================
            LoadKeywords()
            ' ===========================================================================================================

            ' ===== Load Rate List ======================================================================================
            LoadCollections()
            ' ===========================================================================================================
            Return True
        End Function
#End Region
#End Region

#Region " Collection and Keywords "

#Region " Load "
        Public Sub LoadCollections()
            Dim strSQL As String

            '-------- Load Collection -------------------------------------
            strSQL = " Select gdCol.MainDescr As CollectionName " & _
              " From ItemCollection ItCol " & _
              " Inner Join GenMst gdCol On gdCol.GenID ='475' AND gdCol.pGenRowID = ItCol.CollectionID " & _
              " Where ItCol.ItemID = '" & strpRowID & "' " & _
              " Order by CollectionName  "
            ' ---------------------------------------------------------------
            ds = CommonFxn.GetData(strSQL)
            dtCollection = ds.Tables(0)

        End Sub

        Public Sub LoadKeywords()
            Dim strSQL As String

            '-------- Load Collection -------------------------------------
            strSQL = " Select ItmKword.Keyword" & _
                " From ItemKeywords ItmKword " & _
                " Where ItmKword.ItemID = '" & Trim(strpRowID) & "' "
            ' ---------------------------------------------------------------
            ds = CommonFxn.GetData(strSQL)
            dtKeyword = ds.Tables(0)

        End Sub
#End Region

#Region " Display "
        Public Sub DisplayCatalogueSetting()
            If Trim(strpRowID) = "" Then Exit Sub

            '================= Catalog Caption Row =================================================
            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td colspan='2' nowrap align='left' valign='middle' class='BorderRightSilver BorderLeftSilver BorderTopSilver'>")
            Response.Write("&nbsp; Catalogue Details </td>")
            Response.Write("</tr>")
            '================= END - Catalog Caption Row ===========================================

            '================= Catalogue Details ===================================================
            Response.Write("<tr>")
            ' ------------------------ Collection -----------------------------------
            Response.Write("<td nowrap width='50%' align='center' valign='top' class='questions BorderLeftSilver BorderRight'>")
            DisplayStyleCollection()
            Response.Write("</td>")
            ' -----------------------------------------------------------------------

            ' ------------------------ Keyword ---------------------------------------------------------
            Response.Write("<td nowrap width='50%' align='center' valign='top' class='questions BorderLeft BorderRightSilver'>")
            DisplayCatalogueKeyword()
            Response.Write("</td>")
            ' -----------------------------------------------------------------------
            Response.Write("</tr>")
            '================= END - Catalogue Details =============================================


            Response.Write("<tr><td colspan='2' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub

        Public Sub DisplayStyleCollection()
            Dim intColl As Integer
            ' ----- Column Heading ----------------------------------------------
            Response.Write("<table cellpadding='1' cellspacing='0' border='0' width='100%'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap align='left' width='1%' valign='middle' class='bg22 BorderBottom BorderRightWhite questions Bold'>&nbsp;Sr.&nbsp;</td>")
            Response.Write("<td nowrap align='left' width='99%' valign='middle' class='bg22 BorderBottom questions Bold'>&nbsp; Collections &nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------

            ' ----- Collection List ---------------------------------------------
            If dtCollection IsNot Nothing And dtCollection.Rows.Count > 0 Then
                For intColl = 0 To dtCollection.Rows.Count - 1
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='questions BorderBottom BorderRight " & IIf(intColl Mod 2 = 0, " silverLight", " bg27") & "'>")
                    Response.Write("&nbsp; " & intColl + 1 & ".</td>")
                    Response.Write("<td nowrap width='99%' align='left' valign='middle' class='questions BorderBottom " & IIf(intColl Mod 2 = 0, " silverLight", " bg27") & "'>")
                    Response.Write("&nbsp; " & Trim(dtCollection.Rows(intColl).Item("CollectionName")) & "</td>")
                    Response.Write("</tr>")
                Next
            Else
                Response.Write("<tr>")
                Response.Write("<td nowrap colspan='2' width='100%' align='center' valign='middle' class='questions BorderBottom silverLight'>-&nbsp;None&nbsp;-</td>")
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------------            
            Response.Write("</table>")
        End Sub

        Public Sub DisplayCatalogueKeyword()
            Dim intColl As Integer

            ' ----- Column Heading ----------------------------------------------
            Response.Write("<table cellpadding='1' cellspacing='0' border='0' width='100%'>")
            Response.Write("<tr>")
            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='bg22 BorderBottom questions BorderRightWhite Bold'>&nbsp;Sr.&nbsp;</td>")
            Response.Write("<td nowrap width='99%' align='left' valign='middle' class='bg22 BorderBottom  questions BorderRightSilver Bold'>&nbsp; Keyword &nbsp;</td>")
            Response.Write("</tr>")
            ' -------------------------------------------------------------------

            ' ----- Keyword List ---------------------------------------------
            If dtKeyword IsNot Nothing And dtKeyword.Rows.Count > 0 Then
                For intColl = 0 To dtKeyword.Rows.Count - 1
                    Response.Write("<tr>")
                    Response.Write("<td nowrap width='1%' align='right' valign='middle' class='questions BorderBottom BorderRight" & IIf(intColl Mod 2 = 0, " silverLight", " bg27") & "'>")
                    Response.Write("" & intColl + 1 & ".</td>")
                    Response.Write("<td nowrap width='99%' align='left' valign='middle' class='questions BorderBottom BorderRightSilver" & IIf(intColl Mod 2 = 0, " silverLight", " bg27") & "'>")
                    Response.Write("&nbsp; " & Trim(dtKeyword.Rows(intColl).Item("Keyword")) & "</td>")
                    Response.Write("</tr>")
                Next
            Else
                Response.Write("<tr>")
                Response.Write("<td nowrap colspan='2' width='100%' align='center' valign='middle' class='questions BorderBottom silverLight BorderRightSilver'>-&nbsp;None&nbsp;-</td>")
                Response.Write("</tr>")
            End If
            ' -------------------------------------------------------------------
            Response.Write("</table>")
        End Sub
#End Region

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
            sbScript.Append(" InitJS('ProductCatalogDetail', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '' ---- Page Back -------------------------------------------------------
            sbScript.Append(" function Back() {" & vbNewLine)
            sbScript.Append(" if (document.Form1.btnbck.value != 'Home') window.close();" & vbNewLine)
            sbScript.Append(" else parent.location = '" & CommonFxn.GMainPage & "';" & vbNewLine)
            sbScript.Append(" }      " & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Page Load -------------------------------------------------------
            sbScript.Append(" function pload() {" & vbNewLine)
            sbScript.Append(" }" & vbNewLine)
            '' ----------------------------------------------------------------------


            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
