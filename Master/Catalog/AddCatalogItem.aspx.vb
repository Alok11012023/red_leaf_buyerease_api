Namespace BuyerEaseBH

    Partial Class AddCatalogItem
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public strOptionID, strPOID, strCustID, strVRID, strQry, _
            strItemID, strProdID, strProdName, strItemRef, strItemDescr, strColorID, strColorDescr As String
        Public intDtFormat, intMode, intCloseMe, intIsColor, intIsSize As Integer
        Public HelpIdField, HelpTextfield As String
        Public FieldIndex As Integer

#Region " Web Form Designer Generated Code "

        'This call is required by the Web Form Designer.
        <System.Diagnostics.DebuggerStepThrough()> Private Sub InitializeComponent()

        End Sub
        Protected WithEvents btnUpdate As System.Web.UI.HtmlControls.HtmlInputButton


        Private Sub Page_Init(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Init
            'CODEGEN: This method call is required by the Web Form Designer
            'Do not modify it using the code editor.
            InitializeComponent()
        End Sub

#End Region

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(AddCatalogItem))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strPOID = Trim(Request("POID"))
            strCustID = Trim(Request("CustID"))
            strVRID = Trim(Request("VRID"))
            intMode = Val(Request("Mode"))

            HelpIdField = IIf(Request("IdField") = "", "hdID", Request("IdField"))
            HelpTextfield = IIf(Request("TextField") = "", "hdText", Request("TextField"))
            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)



            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If CommonFxn.User.ContactType > 0 Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                Exit Sub
            End If

            If Not IsPostBack Then
                FrontObject.FillGenDef(cboSizeString, "025")
            End If

            btnSubmit.Attributes.Add("onclick", "return CallSubmitButton()")
            Me.Title = "Add Item to Catalog"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Get Item Details "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetItemDetails(ByVal strItemCode As String, Optional ByVal intCodeType As Int16 = 0) As String
            Dim strQry, strItemString As String
            Dim dsItem As DataSet

            strQry = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            If Trim(strItemCode) = "" Then Return ""

            '-- Load Item----------------------------------------
            strQry = " Select gdProd.pGenRowID As ProdID, gdProd.MainDescr As ProdDescr, " & _
                " gdProd.NumVal2 as IsColor, gdProd.NumVal3 as IsSize, " & _
                " itm.pRowID As ItemID, itm.ItemNo, itm.SourceID As ItemRef, itm.ItemDescr " & _
                " From CatalogItemmst itm " & _
                " Left Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID And gdProd.GenID = '035' " & _
                " Where 1=1 "
            If intCodeType > 0 Then
                strQry &= " And (itm.SourceID = '" & Replace(strItemCode, "'", "''") & "'   " & _
                    " Or itm.ItemNo = '" & Replace(strItemCode, "'", "''") & "' " & _
                    " Or itm.ItemNo = '" & Replace(FrontObject.PadZeros(strItemCode, 2), "'", "''") & "' " & _
                    " ) "
            Else
                strQry &= " And (itm.pRowID = '" & Replace(strItemCode, "'", "''") & "') "
            End If
            dsItem = CommonFxn.GetData(strQry)
            If dsItem.Tables(0).Rows.Count < 1 Then Return ""
            ' ---------------------------------------------------------------

            If Trim(dsItem.Tables(0).Rows(0).Item("ItemRef")) <> "" _
                    And Trim(dsItem.Tables(0).Rows(0).Item("ItemRef")) = Trim(strItemCode) Then
                strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemRef"))
            Else
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemNo"))
                Else
                    strItemString = FrontObject.removeZeros(dsItem.Tables(0).Rows(0).Item("ItemNo"), 2)
                End If
            End If
            strItemString = Trim(dsItem.Tables(0).Rows(0).Item("ItemID")) _
                & "|" & strItemString _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ItemDescr")) _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ProdID")) _
                & "|" & Trim(dsItem.Tables(0).Rows(0).Item("ProdDescr")) _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsColor"), "0") _
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsSize"), "0")

            Return strItemString
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
         Public Function GetColorID(ByVal strColorDescr As String) As String
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            GetColorID = FrontObject.MapGenDef("010", strColorDescr)
        End Function
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            ' --- Get Form Values -------------------------------------------------
            strProdID = Trim(Request("hdProductID"))
            strProdName = Trim(Request("hdProduct"))
            intIsColor = Val(Request("hdItemColor"))
            intIsSize = Val(Request("hdItemSize"))

            strItemID = Trim(Request("hdItemID"))
            strItemRef = Trim(Request("hdItemRef"))
            strItemDescr = Trim(Request("txtItemDescr"))

            strColorID = Trim(Request("hdColorID"))
            strColorDescr = Trim(Request("txtColor"))
            ' ---------------------------------------------------------------------

            ' --- Generate Masters ------------------------------------------------
            If Trim(strItemID) = "" Then
                If Not SaveItemMaster() Then Exit Sub
            End If
            If intIsColor > 0 And Trim(strColorID) = "" Then
                If Not FrontObject.SaveGenDef("010", "Color", strColorDescr, strColorID) Then Exit Sub
            End If


            ' ---------------------------------------------------------------------
            ErrorCode2Msg("")
            intCloseMe = 1
        End Sub
        Private Function SaveItemMaster() As Boolean
            Dim strNewItemID, strItemNo, strProdAbbrv, strSizeID As String
            ' --- If User has rights ----------------------------------------------
            If Not CommonFxn.GetOption("301061001") Then Return False
            ' ---------------------------------------------------------------------

            ' -- Server side validations ------------------------------------------
            ' Not Blank
            If Trim(strItemDescr) = "" Then
                ErrorCode2Msg("Item Description cannot be blank!")
                Return False
            End If

            ' Unique
            strQry = " Select pRowID From CatalogItemMst " & _
                " Where pRowID <> '" & strItemID & "' " & _
                " And ItemNo = '" & Replace(Trim(strItemRef), "'", "''") & "' " & _
                " And ItemDescr = '" & Replace(Trim(strItemDescr), "'", "''") & "' "
            DataSet = CommonFxn.GetData(strQry)

            If DataSet.Tables(0).Rows.Count > 0 Then
                strItemID = DataSet.Tables(0).Rows(0).Item("pRowID")
                Return True
            End If

            ' Size Group
            strSizeID = ""
            If intIsSize > 0 Then
                strSizeID = Trim(cboSizeString.SelectedValue)
                If Trim(strSizeID) = "" Then
                    ErrorCode2Msg("Size Group is not defined!")
                    Return False
                End If
            End If
            ' ---------------------------------------------------------------------

            ' --- Connect to Database ---------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to database, please Contact Administrator !")
                Return False
            End If
            ' ---------------------------------------------------------------------

            ' --- Generate IDs ----------------------------------------------------
            strProdAbbrv = FrontObject.RetrieveInfo("GenMst", "GenID = '035' And pGenRowID = '" & strProdID & "' ", "ISNULL(Abbrv,'__')")
            strItemNo = CommonFxn.GenerateNewCode("CatalogItemMst", "ItemNo", Mid(UCase(Trim(strProdAbbrv)), 1, 2))
            strNewItemID = CommonFxn.GenerateNewID("CatalogItemMst")
            ' ---------------------------------------------------------------------

            ' --- Insert Item ------------------------------------------------------
            strQry = "Insert into CatalogItemMst (pRowID, LocID, ItemNo, ProdID, SizeGroupID, ItemDescr, " & _
                " IntroCode, IntroBy, Status, recDirty, recEnable, recUser) " & _
                " Values ( '" & strNewItemID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                " '" & strItemNo & "', '" & Trim(strProdID) & "', " & _
                " " & IIf(Trim(strSizeID) = "", "NULL", "'" & Trim(strSizeID) & "'") & ",  " & _
                " '" & Replace(Trim(strItemDescr), "'", "''") & "', " & _
                " '" & Replace(Trim(strItemRef), "'", "''") & "', " & _
                " 1, 1, 1, 1, '" & CommonFxn.User.ID & "')"
            If CommonFxn.ExecuteQuery(strQry, strNewItemID, "Insertion of Item Master", "ItemMst") < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not insert Item Master record!")
                Exit Function
            End If
            ' ---------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")

            strItemID = Trim(strNewItemID)
            Return True
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = IIf(Trim(str0ErrCode) = "", False, True)
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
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
            sbScript.Append(" InitJS('ADDCATALOGITEM', AddCatalogItem, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
