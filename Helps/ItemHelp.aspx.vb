Namespace BuyerEaseBH

    Partial Class ItemHelp1
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public ItemTable As DataTable

        Public HelpIdField, HelpTextfield, strOptionID, strpRowID, ItemCode, strCallingRef As String
        Public FieldIndex, intPageSize, intSelectedPage, intTotalPages, intDtFormat, intHelpID, intproductsel, intsearch, intProdFabType As Integer
        Public blnCanAdd, blnCanEdit As Boolean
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
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            HelpIdField = IIf(Request("IdField") = "", "hdID", Request("IdField"))
            HelpTextfield = IIf(Request("TextField") = "", "hdText", Request("TextField"))
            strCallingRef = Trim(Request("CallingRef"))

            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -----------------------------------------------------------------

            'intproductsel = cboproduct.SelectedIndex
            intsearch = Val(Request("cbosearch"))
            
            ItemTable = FillItemDetails()
            Me.Title = "Select Item"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function FillItemDetails(Optional ByVal StrColRange As String = "") As DataTable
            Dim Dataset As New DataSet()
            Dim strQry, strSearch, strSearchString As String

            strSearchString = ""
            strSearch = Replace(TxtSearch.Value, "'", "''")
            If Trim(strSearch) <> "" Then
                If intsearch = 0 Then
                    strSearchString = " (Itm.ItemNo like '" & Replace(strSearch, "'", "''") & "%' or " & _
                            " Itm.ItemNo like '" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' or " & _
                            " ISNULL(Gcatg.MainDescr,'') like '" & Replace(strSearch, "'", "''") & "%' or " & _
                            " ISNULL(GScatg.MainDescr,'') like '" & Replace(strSearch, "'", "''") & "%' or " & _
                            " ISNULL(GProd.MainDescr,'') like '" & Replace(strSearch, "'", "''") & "%')  "
                ElseIf intsearch = 1 Then
                    strSearchString = " (Itm.ItemNo like '%" & Replace(strSearch, "'", "''") & "%' or " & _
                            " Itm.ItemNo like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' or " & _
                            " ISNULL(Gcatg.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' or " & _
                            " ISNULL(GScatg.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' or " & _
                            " ISNULL(GProd.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%')  "
                Else
                    strSearchString = " (Itm.ItemNo not like '%" & Replace(strSearch, "'", "''") & "%' And " & _
                            " Itm.ItemNo not like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' And " & _
                            " ISNULL(Gcatg.MainDescr,'') not like '%" & Replace(strSearch, "'", "''") & "%' And " & _
                            " ISNULL(GScatg.MainDescr,'') not like '%" & Replace(strSearch, "'", "''") & "%' And " & _
                            " ISNULL(GProd.MainDescr,'') not like '%" & Replace(strSearch, "'", "''") & "%')  "
                End If
            End If
            strQry = " Select Itm.pRowID, Itm.ItemNo, " & _
                " ISNULL(Gcatg.MainDescr,'') As Category, " & _
                " ISNULL(GScatg.MainDescr,'') As SubCategory, " & _
                " ISNULL(GProd.MainDescr,'') As Product, Itm.recEnable, Itm.recDirty  " & _
                " From ItemMst Itm " & _
                " Left Join GenMSt GProd On GProd.pGenRowID = Itm.ProdID And GProd.GenID ='035' " & _
                " Left outer join GenMst GScatg On GScatg.pGenRowID = GProd.ChrVal3 And GScatg.GenID ='020' " & _
                " Left outer join GenMst Gcatg On Gcatg.pGenRowID = GScatg.ChrVal1 And Gcatg.GenID ='015' " & _
                " Where Itm.recEnable = 1  " & _
                " " & IIf(Trim(strSearchString) = "", "", " And ") & strSearchString & ""
            If ItemCode <> "" Then
                strQry = strQry & " And Itm.ItemNo ='" & ItemCode & "'"
            End If
            If StrColRange <> "" Then strQry = strQry & " And " & StrColRange
            Dataset = CommonFxn.GetData(strQry)
            FillItemDetails = Dataset.Tables(0)

            ' --- To Compute Total Number of Pages --------------------
            Dim intremainder As Integer
            intremainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intremainder)
            If intremainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' -----------------------------------------------------------
        End Function
        'Private Sub FillProductCombo()
        '    Dim qry As String
        '    Dim rsproduct As DataTable
        '    Dim Dsproduct As DataSet
        '    Dim i As Integer

        '    qry = " Select Prod.pGenRowId As ProductID, " & _
        '          " Prod.MainDescr As product " & _
        '          " From gdproduct Prod where numval3 = 0 " & _
        '          " Order By MainDescr "
        '    Dsproduct = CommonFxn.GetData(qry)
        '    rsproduct = Dsproduct.Tables(0)
        '    CboProduct.Items.Clear()
        '    For i = 0 To rsproduct.Rows.Count - 1
        '        Dim litem As New ListItem()
        '        litem.Text = rsproduct.Rows(i).Item("Product")
        '        litem.Value = rsproduct.Rows(i).Item("ProductID")
        '        CboProduct.Items.Add(litem)
        '    Next
        '    If rsproduct.Rows.Count > 0 Then
        '        CboProduct.SelectedIndex = IIf(intproductsel = -1, 0, intproductsel)
        '    End If

        'End Sub

        Private Sub Btngo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles Btngo.ServerClick
            intSelectedPage = 0
        End Sub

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
            sbScript.Append(" InitJS('ItemHelp1', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
