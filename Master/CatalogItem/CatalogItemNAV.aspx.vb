Namespace BuyerEaseBH

    Partial Class ItemMasterNAV
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As BuyerEaseBH.FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtMaterial As DataTable
        Public dRow() As DataRow

        Public strOptionID, strStyleID As String
        Public strRemoveStatus, strParamString, strParamText, arrParamString() As String
        Public intDtFormat, intOpenMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer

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
            Dim intLoop As Integer

            CommonFxn = Session("CommonFxn")
            FrontObject = New BuyerEaseBH.FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            intOpenMode = Request("OpenMode")
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            ' -- Advance Search String -------------------------------------
            If Trim(Request("hdLoadStyleID")) <> "" Then strStyleID = Trim(Request("hdLoadStyleID"))
            ' --------------------------------------------------------------

            ' -- Advance Search String -----------------------------------------
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)

            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & arrParamString(intLoop) & "'"
                End If
            Next
            ' -----------------------------------------------------------------

            'Ashish [4-Jan-2007] To request the value of selected page
            intSelectedPage = Val(Request("hdSelectedPage"))
            '--------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If

            dtMaterial = FillDetail()

            ButtDisable.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DISABLE selected Items?') ")
            ButtEnable.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to ENABLE selected Items?')")
            ButtRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE selected Items?')")
            Me.Title = "Item Master"
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            btnPageBack.Visible = intSelectedPage > 0
            btnPageNext.Visible = intSelectedPage < intTotalPages - 1
            If intTotalPages > 0 Then
                PageNo.Text = (intSelectedPage + 1) & " Of " & intTotalPages
            Else
                PageNo.Text = ""
            End If
            BuildClientSideScript()
        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub


#Region " Fill Data "

        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry, strSearch, strValue As String

            strSearch = Trim(txtSearch.Value)
            ' ---- Load Items -----------------------------------------------------------
            strQry = " Select Itm.pRowID As pRowID, ISNULL(Itm.ItemNo,'') As ItemNo, Itm.SourceID," & _
                " ISNULL(Itm.ItemDescr,'') As ItemDescr, " & _
                " ISNULL(GenP.NumVal1, 0)As IsSet, ISNULL(GenP.NumVal3, 0)As IsSize," & _
                " ISNULL(GenC.MainDescr,'') As CatgDescr, ISNULL(GenSC.MainDescr,'') As SCatgDescr," & _
                " ISNULL(Genp.MainDescr,'') As ProdDescr," & _
                " ISNULL(Itm.ImageName,'') As ImageName, ISNULL(Itm.ImageExtn,'') As ImageExtn," & _
                " CountSKU.ColorID, " & _
                " Itm.recEnable, Itm.recDirty, ISNULL(ft.FileIcon,'') As FileIcon, " & _
                " (Select Count(*) from Enclosures e1 Where e1.ContextType = '11' And e1.ContextID = Itm.pRowID) As EnclCount " & _
                " From CatalogItemMst Itm " & _
                " Inner Join CountSKU on CountSKU.pRowID = Itm.pRowID " & _
                " Left Join GenMst GenP On GenP.pGenRowID = Itm.ProdID And GenP.GenID = '035'" & _
                " Left Join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID = '020'" & _
                " Left Join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID = '015'" & _
                " Left Join FileTypes ft On ft.FileExtn = Upper(Itm.ImageExtn)" & _
                " Where 1=1 "
            '" Left outer join GenMst GenSize On GenSize.pGenRowID = Itm.SizeGroupID" & _
            '" Left Join ItemSetMatrix ItmMat On ItmMat.ItemMstID = Itm.pRowID" & _
            '" Left Join ItemMSt ItmMatMst On ItmMatMst.pRowID = ItmMat.ItemID" & _
            If strProcRange <> "" Then strQry &= " And " & strProcRange

            ' -- Quick Search -----------------------------------------------------------
            If strSearch <> "" Then
                strQry &= " And (Itm.ItemNo like '%" & Replace(strSearch, "'", "''") & "%' "
                strQry &= " Or Itm.ItemNo like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' "
                strQry &= " Or Itm.SourceID like '%" & Replace(strSearch, "'", "''") & "%' "
                strQry &= " Or Itm.ItemDescr like '%" & Replace(strSearch, "'", "''") & "%' "
                strQry &= " Or ISNULL(GenC.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                strQry &= " Or ISNULL(GenSC.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                strQry &= " Or ISNULL(GenP.MainDescr,'') like '%" & Replace(strSearch, "'", "''") & "%' "
                strQry &= " ) "
            End If
            ' ---------------------------------------------------------------------------

            ' ---- Advance Search -------------------------------------------------------
            ' -- Period ------------------------------------
            Select Case Val(arrParamString(24))

                Case 1, 2     ' 1 - Date of Creation; 2 - Date of Modification; 0 - All
                    strValue = IIf(Val(arrParamString(24)) = 1, "recAddDt", "recDt")
                    strQry &= " And Itm." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), intDtFormat) & " " & _
                        " And DateAdd(d, -1, Itm." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), intDtFormat) & " "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ------------------------------

            ' -- Status ------------------------------------
            Select Case Val(arrParamString(25))

                Case 1     ' 1 - Approved
                    strQry &= " And Itm.Status = '3' "

                Case 2     ' 2 - Not Approved
                    strQry &= " And Itm.Status <> '3' "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Status ------------------------------

            ' -- Image -------------------------------------
            Select Case Val(arrParamString(26))

                Case 1     ' 1 - Loaded
                    strQry &= " And Itm.ImageName <> ''  And Itm.ImageExtn <> '' "

                Case 2     ' 2 - Not Loaded
                    strQry &= " And Itm.ImageName = ''  And Itm.ImageExtn = '' "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Image -------------------------------

            ' -- Comments ----------------------------------
            Select Case Val(arrParamString(27))
                Case 1        ' Have comments unread
                    strQry &= " And (Select Count(*) from Comment c1 " & _
                        "               Where c1.ContextType = '11' And c1.ContextID = Itm.pRowID " & _
                        "                       /* Comment Not Read by User */ " & _
                        "                   And c1.pRowID not in (Select cl1.CommentHdrID From CommentLog cl1 " & _
                        "                                Where cl1.CommentHdrID = c1.pRowID " & _
                        "                                       And cl1.recUser = '" & CommonFxn.User.ID & "') " & _
                        "           ) > 0 "
                Case 2        ' Have comments
                    strQry &= " And (Select Count(pRowID) from Comment c1 " & _
                        " Where c1.ContextType = '11' And c1.ContextID = Itm.pRowID) > 0 "
                Case Else        'All
                    ' - DO Nothing
            End Select
            ' -- End - Comments ----------------------------

            ' -- Usage -------------------------------------
            Select Case Val(arrParamString(28))
                Case 1     ' 1 - Not Used
                    strQry &= " And CountSKU.SKUCountSR + CountSKU.SKUCountPO + CountSKU.SKUCountInsp + CountSKU.SKUCountShip = 0 "
                Case 2     ' 2 - Used in Sample Request
                    strQry &= " And CountSKU.SKUCountSR > 0 "
                Case 3     ' 3 - Used in Purchase Order
                    strQry &= " And CountSKU.SKUCountPO > 0 "
                Case 4     ' 4 - Final Inspection Done
                    strQry &= " And CountSKU.SKUCountInsp > 0 "
                Case 5     ' 5 - Shupped
                    strQry &= " And CountSKU.SKUCountShip > 0 "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Image -------------------------------

            ' -- Color Code --------------------------------
            If Val(arrParamString(29)) > 0 Then
                strQry &= " And CountSKU.ColorID = " & (Val(arrParamString(29)) - 1) & " "
            End If
            ' -- End - Color Code --------------------------

            '----------------------------------------------------------------------------------


            ' -- Selection Criteria ------------------------
            'Category
            If Trim(arrParamString(81)) <> "" Then strQry &= " And Itm.CatgID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ")")

            'Sub Category
            If Trim(arrParamString(82)) <> "" Then strQry &= " And Itm.SubCatgID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ")")

            'Product
            If Trim(arrParamString(83)) <> "" Then strQry &= " And Itm.ProdID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ")")

            ' Size Group
            If Trim(arrParamString(84)) <> "" Then strQry &= " And Itm.SizeGroupID " & IIf(InStr(Trim(LCase(arrParamString(84))), "null") > 0, " is null ", "in(" & Trim(arrParamString(84)) & ")")

            'Composition
            If Trim(arrParamString(85)) <> "" Then strQry &= " And Itm.ComposID " & IIf(InStr(Trim(LCase(arrParamString(85))), "null") > 0, " is null ", "in(" & Trim(arrParamString(85)) & ")")

            'Quota Category
            If Trim(arrParamString(86)) <> "" Then strQry &= " And Itm.QCatgID " & IIf(InStr(Trim(LCase(arrParamString(86))), "null") > 0, " is null ", "in(" & Trim(arrParamString(86)) & ")")

            ' -- End - Selection Criteria ------------------
            ' ---------------------------------------------------------------------------
            strQry &= " Order by Itm.pRowID"

            Dataset = CommonFxn.GetData(strQry)
            FillDetail = Dataset.Tables(0)


            ' --- To Compute Total Number of Pages ------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
        End Function
#End Region

#Region " Page Combo "

        Protected Sub btnPageNext_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageNext.ServerClick
            If intSelectedPage < intTotalPages - 1 Then intSelectedPage += 1
        End Sub

        Protected Sub btnPageBack_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnPageBack.ServerClick
            If intSelectedPage > 0 Then intSelectedPage -= 1
        End Sub
#End Region

#Region " Delete, Disable, Enable "
        Private Sub ButtDisable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtDisable.ServerClick
            DelEnableDisable(0)
            dtMaterial = FillDetail()
        End Sub
        Private Sub ButtEnable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtEnable.ServerClick
            DelEnableDisable(1)
            dtMaterial = FillDetail()
        End Sub
        Private Sub DelEnableDisable(ByVal intRecEnable As Int16)
            Dim StrQry, arrCheck(), arrChk() As String
            Dim intLoop, intCanDelete As Int16

            arrCheck = Request.Form.GetValues("chkRemAdd")
            If IsNothing(arrCheck) Then Exit Sub

            For intLoop = 0 To UBound(arrCheck)
                arrChk = Split(arrCheck(intLoop), "|")
                If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

                intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
                If intCanDelete >= 0 Then
                    StrQry = "Update CatalogItemMst set recEnable = " & intRecEnable & " " & _
                            " where pRowID = '" & arrChk(0) & "' "
                    intCanDelete = CommonFxn.ExecuteQuery(StrQry, strStyleID, IIf(intRecEnable = 0, "Disabled", "Enabled"), "CatalogItemMst")
                End If

                If intCanDelete >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            Next
        End Sub
        Private Sub ButtRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtRemove.ServerClick
            Dim strQry, arrCheck(), arrChk() As String
            Dim intLoop, intCanDelete As Int16

            arrCheck = Request.Form.GetValues("chkRemAdd")
            For intLoop = 0 To UBound(arrCheck)
                arrChk = Split(arrCheck(intLoop), "|")
                If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

                intCanDelete = IIf(CommonFxn.CheckForeignKey("CatalogItemMst", strStyleID, arrChk(0)), -1, 0)

                If intCanDelete >= 0 Then intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
                'If intCanDelete >= 0 Then intCanDelete = IIf(POFxn.DeleteComment("11", Trim(arrChk(0))), 0, -1)
                'If intCanDelete >= 0 Then intCanDelete = IIf(POFxn.DeleteEnclosures("11", Trim(arrChk(0))), 0, -1)
                'If intCanDelete >= 0 Then intCanDelete = IIf(POFxn.DeleteUDPs("11", Trim(arrChk(0))), 0, -1)

                '    If intCanDelete >= 0 Then
                '        strQry = " Delete From ItemSetSizeMatrix Where SetID = '" & Trim(arrChk(0)) & "'"
                '        intCanDelete = CommonFxn.ExecuteQuery(strQry)
                '    End If

                '    If intCanDelete >= 0 Then
                '        strQry = " Delete From ItemSetMatrix Where ItemMstID = '" & Trim(arrChk(0)) & "'"
                '        intCanDelete = CommonFxn.ExecuteQuery(strQry)
                '    End If

                '    If intCanDelete >= 0 Then
                '        strQry = " Delete From MaterialStockTable Where StyleID = '" & Trim(arrChk(0)) & "'"
                '        intCanDelete = CommonFxn.ExecuteQuery(strQry)
                '    End If

                If intCanDelete >= 0 Then
                    strQry = "Delete From CatalogItemMst where pRowID = '" & arrChk(0) & "'"
                    intCanDelete = CommonFxn.ExecuteQuery(strQry, strStyleID, "Deletion", "ItemMst")
                End If
                If intCanDelete >= 0 Then
                    SetRemoveStatus(1, arrChk(1))
                    CommonFxn.ExecuteQuery("Commit Tran")
                Else
                    SetRemoveStatus(0, arrChk(1))
                    CommonFxn.ExecuteQuery("Rollback Tran")
                End If
            Next
            dtMaterial = FillDetail()
        End Sub
        Private Sub SetRemoveStatus(ByVal intErrorCode As Int16, ByVal strErrorMsg As String)
            strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                & IIf(intErrorCode, 1, 0) & "`" & strErrorMsg
        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            sbScript.Append("<style type='text/css'>.MultiListStyle {BEHAVIOR: url(PONav.htc) }</style>" & vbNewLine)

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('ITEMMASTERNAV', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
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
