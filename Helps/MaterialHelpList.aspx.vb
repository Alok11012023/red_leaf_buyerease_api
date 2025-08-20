Namespace BuyerEaseBH

    Partial Class MaterialHelpList
        Inherits System.Web.UI.Page

        Protected WithEvents CboItem As System.Web.UI.WebControls.DropDownList

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet()
        Public DtCategory, DtDetails As DataTable

        Public HelpIdField, HelpTextfield, HelpButtonOnSelction As String

        Public strOptionID, strItemDescr, sVal, strItemTypeID, strSelectedCatgID, strItemID, ItemCode, strVal, strCallingRef As String
        Public intItemType, intMode, intPageSize, intSelectedPage, intTotalPages, intproductsel, FieldIndex, FieldReturnVal, intProdFabType, intsearch, intSelectionType As Integer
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
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intMode = IIf(Val(Request("Mode")) = 0, 0, 1)
            HelpIdField = Trim(Request("IdField"))
            HelpTextfield = Trim(Request("TextField"))
            HelpButtonOnSelction = Trim(Request("ButtonOnSelction"))
            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)
            FieldReturnVal = IIf(Val(Request("FieldReturn")) = 0, 0, Val(Request("FieldReturn")))
            strItemTypeID = Trim(Request("CatgID"))
            strSelectedCatgID = Trim(Request("SelectCatgID"))
            strItemID = Trim(Request("ItemID"))
            strCallingRef = Trim(Request("CallingRef"))
            intSelectionType = Val(Request("SelectionType"))

            If strItemTypeID = "" Or HelpIdField = "" Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -----------------------------------------------------------------

            If Not FillCategory() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))

            DtDetails = FillDetail()

            If Trim(strItemDescr) = "" Then strItemDescr = "Material Help"
            Me.Title = strItemDescr

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function FillCategory() As Boolean
            Dim intLoop As Int16
            Dim strQry As String

            ' ------ Load Category Combo -------------------------------------
            If Not Page.IsPostBack Then
                strQry = "MainID = '" & Trim(strItemTypeID) & "'"
                If Trim(strSelectedCatgID) <> "" Then strQry &= " AND pGenRowID in ('" & Replace(Trim(strSelectedCatgID), ",", "','") & "') "
                FrontObject.FillGenDef(CboCatg, "140", "SubDescr", strQry)
                If CboCatg.Items.Count < 1 Then Return False
                CboCatg.Visible = CboCatg.Items.Count > 1
            End If
            ' ----------------------------------------------------------------

            ' ------ Load Category Details -----------------------------------
            strQry = "Select gdCatg.ItemTypeID, s.MainDescr As ItemTypeDs, "
            For intLoop = 1 To 50
                strQry &= " ISNULL(gdCatg.Level" & intLoop & ",'') as Level" & intLoop & ", " & _
                    " ISNULL(gdCatg.Group" & intLoop & ",'') as Group" & intLoop & ", "
            Next

            strQry &= " gdCatg.CategoryID, gdCatg.CategoryName, gdCatg.SizeLevel " & _
                " From CategoryMst gdCatg " & _
                " Inner join SysData22 s On s.GenID = '03' AND s.MainID = gdCatg.ItemTypeID " & _
                " Where gdCatg.ItemTypeID = '" & Trim(strItemTypeID) & "' And gdCatg.recType = 0 "

            If CboCatg.Items.Count > 0 Then
                strQry &= " And gdCatg.CategoryID = '" & CboCatg.SelectedItem.Value & "' "
            End If
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 OrElse DataSet.Tables(0).Rows.Count < 1 Then Return False
            DtCategory = DataSet.Tables(0)
            ' ----------------------------------------------------------------

            strItemDescr = Trim(DtCategory.Rows(0).Item("ItemTypeDs")) & " - " & Trim(DtCategory.Rows(0).Item("CategoryName")) & " Help"

            Return True
        End Function

        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry, strSearch, strROp, strROp2 As String
            Dim strItemParticulars, strItemRowID As String
            Dim intSearch, intLoop, intSearchLevel As Int16

            strItemParticulars = ""

            strSearch = Trim(txtsearch.Value)
            'intSearch = cboSearch.SelectedItem.Value
            'intSearchLevel = Val(cboSearchFld.SelectedItem.Value)

            strQry = " Select Mat.ItemTypeID, Mat.CategoryID, " & _
                     " ISNULL(gdU.MainDescr,'') as UnitDescr, Mat.PurchUnitID As UnitID "

            For intLoop = 1 To 50
                If DtCategory.Rows(0).Item("Group" & intLoop) > 0 Or intMode < 1 Then
                    strQry &= ", ISNULL(Mat.Level" & intLoop & ",'') as Level" & intLoop & " "
                    strItemParticulars &= IIf(Trim(strItemParticulars) = "", "", "+' '+") _
                        & " ISNULL(Mat.Level" & intLoop & ",'') "
                Else
                    strQry &= ", '' as Level" & intLoop & " "
                End If
            Next
            strItemRowID = IIf(intMode < 1, " Mat.pRowID ", strItemParticulars)

            strQry &= ", " & strItemRowID & " as ItemRowID, "
            For intLoop = 1 To 50
                If DtCategory.Rows(0).Item("Group" & intLoop) > 0 Then
                    strQry &= IIf(intLoop > 1, "+' '+", "") & " Isnull(Mat.Level" & intLoop & "+' ','')  "
                End If
            Next
            If intMode < 1 Then
                strQry &= " as ItemParticular, Mat.pRowID as pRowID, ISNULL(Mat.ItemNo,'') as ItemNo "
            Else
                strQry &= ", Min(Mat.pRowID) as pRowID, '' as ItemNo "
            End If

            strQry &= " From MaterialMst Mat " & _
                " Inner Join CategoryMst Catg On Catg.CategoryID = Mat.CategoryID " & _
                " Left  Join gdUnit gdU On gdU.pGenRowID = Mat.PurchUnitID " & _
                " Where Mat.CategoryID = '" & CboCatg.SelectedItem.Value & "'  " & _
                "       And Mat.recEnable = 1 And Catg.recType = 0  "

            If strSearch <> "" Then
                strROp = IIf(intSearch = 2, "And", "Or")
                strROp2 = IIf(intSearch = 2, "Not Like '%", IIf(intSearch = 1, "Like '%", "Like '"))
                If intSearchLevel < 0 Then      ' Item Code
                    strQry &= " and ( Mat.ItemNo " & IIf(intSearch = 2, "<>", "=") & " '" & Left(Replace(strSearch, "'", "''"), 2) & Format(Val(Mid(Replace(strSearch, "'", ""), 3)), "00000000") & "' "
                    strQry &= " " & strROp & " Mat.ItemNo " & strROp2 & Replace(strSearch, "'", "''") & "%' ) "

                ElseIf intSearchLevel = 0 Then      ' Any Field
                    strQry &= " and ( Mat.ItemNo " & IIf(intSearch = 2, "<>", "=") & " '" & Left(Replace(strSearch, "'", "''"), 2) & Format(Val(Mid(Replace(strSearch, "'", ""), 3)), "00000000") & "' "
                    strQry &= " " & strROp & " Mat.ItemNo " & strROp2 & Replace(strSearch, "'", "''") & "%' "
                    strQry &= " " & strROp & " Mat.pRowID " & IIf(intSearch = 2, "<>", "=") & " '" & Left(Replace(strSearch, "'", "''"), 2) & Format(Val(Mid(Replace(strSearch, "'", ""), 3)), "00000000") & "' "
                    strQry &= " " & strROp & " Mat.pRowID " & strROp2 & Replace(strSearch, "'", "''") & "%' "

                    strQry &= " " & strROp & " " & strItemParticulars & " " & strROp2 & Replace(strSearch, "'", "''") & "%' "
                    strQry &= " ) "

                ElseIf intSearchLevel > 0 And intSearchLevel <= 50 Then      ' Level Specified
                    strQry &= " and ( Mat.Level" & intSearchLevel & " " & strROp2 & Replace(strSearch, "'", "''") & "%') "
                End If
            End If

            strQry &= " Order By ItemParticular "

            DataSet = CommonFxn.GetData(strQry)
            FillDetail = DataSet.Tables(0)

            ' --- To Compute Total Number of Pages --------------------
            Dim intremainder As Integer
            intremainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(0).Rows.Count, intPageSize, intremainder)
            If intremainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' -----------------------------------------------------------

        End Function

        Private Sub BtnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick, CboCatg.SelectedIndexChanged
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
            sbScript.Append(" InitJS('MaterialHelpList', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' -- Select ------------------------------------------------------------
            sbScript.Append(" function selectme(jItemDs, jItemID, jCatgID){ " & vbNewLine)
            sbScript.Append(" var jReturnDescr='', jReturnID='', objID, objText;" & vbNewLine)
            sbScript.Append(" jReturnDescr = jsReplaceText(jItemDs);" & vbNewLine)
            sbScript.Append(" jReturnID = jsReplaceText(jItemID);" & vbNewLine)

            sbScript.Append("   { " & vbNewLine)
            sbScript.Append("       jReturnID += '|' + jsReplaceText(jCatgID);" & vbNewLine)
            sbScript.Append("   } " & vbNewLine)

            If FieldIndex < 0 AndAlso InStr("__" & HelpTextfield & "__", "[") < 1 Then
                sbScript.Append(" selectmeById(jReturnDescr, jReturnID); " & vbNewLine)
                sbScript.Append(" return;" & vbNewLine)
            End If

            If Trim(HelpTextfield) <> "" Then sbScript.Append(" objText = GetParentObj('" & HelpTextfield & "', " & FieldIndex & "); " & vbNewLine)
            sbScript.Append(" objID = GetParentObj('" & HelpIdField & "', " & FieldIndex & "); " & vbNewLine)

            If Trim(HelpTextfield) <> "" Then sbScript.Append(" if(objText!=null) objText.value = jReturnDescr;" & vbNewLine)
            sbScript.Append(" if(objID!=null) objID.value = jReturnID;" & vbNewLine)


            If Trim(HelpButtonOnSelction) <> "" Then
                sbScript.Append(" SetParentAttributeByID('" & Trim(HelpButtonOnSelction) & "', '' , 'click', '');" & vbNewLine)
                sbScript.Append(" return;" & vbNewLine)
            End If

            If intSelectionType < 5 Then
                sbScript.Append(" if(objText!=null) objText.focus();" & vbNewLine)
                sbScript.Append(" CloseME();")
            Else
                sbScript.Append(" FocusME();" & vbNewLine)
            End If
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------

            ' -- Select By ID ------------------------------------------------------
            sbScript.Append("function selectmeById(sSelectedDs, sSelectedID){" & vbNewLine)
            sbScript.Append(" SetParentValueByID('" & HelpIdField & "', '', allTrim(sSelectedID));" & vbNewLine)

            If Trim(HelpTextfield) <> "" Then
                sbScript.Append(" SetParentValueByID('" & HelpTextfield & "', '', allTrim(sSelectedDs));" & vbNewLine)
            End If

            If Trim(HelpButtonOnSelction) <> "" Then
                sbScript.Append(" SetParentAttributeByID('" & Trim(HelpButtonOnSelction) & "', '' , 'click', '');" & vbNewLine)
                If intSelectionType < 5 Then sbScript.Append(" CloseME();")
                sbScript.Append(" return;" & vbNewLine)
            End If

            If intSelectionType < 5 Then
                sbScript.Append(" SetParentAttributeByID('" & Trim(HelpTextfield) & "', '' , 'focus', '');" & vbNewLine)
                sbScript.Append(" CloseME();")
            Else
                sbScript.Append(" FocusME();" & vbNewLine)
            End If

            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------

            ' -- Page Close --------------------------------------------------------
            sbScript.Append(" function jsCloseME(){	 " & vbNewLine)
            sbScript.Append(" var obj; " & vbNewLine)
            If intSelectionType > 5 Then
                If (FieldIndex < 0) Then
                    sbScript.Append("  SetParentValueByID('" & HelpIdField & "', '', '');" & vbNewLine)
                Else
                    sbScript.Append(" var obj = GetParentObj('" & HelpIdField & "', " & FieldIndex & "); " & vbNewLine)
                    sbScript.Append(" if(obj!=null) obj.value = ''; " & vbNewLine)
                End If
            End If
            sbScript.Append("  CloseME();" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            ' ----------------------------------------------------------------------

            ' -- Page Load ---------------------------------------------------------
            sbScript.Append("function pload() { " & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            sbScript.Append(" </script> " & vbNewLine)
            ' ----------------------------------------------------------------------

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
