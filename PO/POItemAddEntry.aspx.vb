Namespace BuyerEaseBH

    Partial Class POItemAddEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public strOptionID, strPOID, strPOTypeID, strPOTypeDescr, strCustID, strVRID, strQry, _
            strItemID, strProdID, strProdName, strItemRef, strItemDescr, strColorID, strColorDescr As String
        Public intDtFormat, intMode, intCloseMe, intIsColor, intIsSize As Integer
        Public blnColorWiseStyle As Boolean 'For Use GMaxCutomization By DK(24-JUL-15)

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
            Ajax.Utility.RegisterTypeForAjax(GetType(POItemAddEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            Dim i As Integer = CommonFxn.GetValidationValue(20) 'Check Licence key Hanger Attachment in the POItemEntry.
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strPOID = Trim(Request("POID"))
            strCustID = Trim(Request("CustID"))
            strVRID = Trim(Request("VRID"))
            intMode = Val(Request("Mode"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            '----- Parse PO Type ----------------------------------------------
            strPOTypeID = FrontObject.RetrieveInfo("POHdr", "pRowID = '" & Trim(strPOID) & "'", "POType")
            If strOptionID = "301062000" Or strOptionID = "301008000" Then
                strPOTypeDescr = IIf(strOptionID = "301062000", "Product Offer ", "Sample Invoice ") & IIf(Trim(strPOID) <> "", " No. " & FrontObject.removeZeros(strPOID, 3), "")
            ElseIf strOptionID = "301006000" Then
                strPOTypeDescr = "Product Development " & IIf(Trim(strPOID) <> "", " No. " & FrontObject.removeZeros(strPOID, 3), "")
            ElseIf strOptionID = "302031000" Then
                strPOTypeDescr = "MRP " & IIf(Trim(strPOID) <> "", " No. " & FrontObject.removeZeros(strPOID, 3), "")
            Else
                strPOTypeDescr = POFxn.GetPOTypeDescr("", strPOTypeID) & " No. " & FrontObject.removeZeros(strPOID, 3)
            End If
            '------------------------------------------------------------------
            'Color Wise Style Cutomization For GMAX by DK(24-JUL-15)
            blnColorWiseStyle = CommonFxn.GetOption("900085000") And strOptionID = "301015000"
            If CommonFxn.User.ContactType > 0 Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                Exit Sub
            End If

            If Not IsPostBack Then
                FrontObject.FillGenDef(cboSizeString, "025")
            End If

            btnSubmit.Attributes.Add("onclick", "return CallSubmitButton()")
            Me.Title = "Add Item to" & strPOTypeDescr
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
                " itm.pRowID As ItemID, itm.ItemNo, itm.IntroCode As ItemRef, itm.ItemDescr, itm.recEnable " & _
                " From Itemmst itm " & _
                " Left Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID And gdProd.GenID = '035' " & _
                " Where 1=1 "
            If intCodeType > 0 Then
                strQry &= " And (itm.IntroCode = '" & Replace(strItemCode, "'", "''") & "'   " & _
                    " Or itm.IntroCode2 = '" & Replace(strItemCode, "'", "''") & "'   " & _
                    " Or itm.ItemBriefDescr = '" & Replace(strItemCode, "'", "''") & "'   " & _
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
                & "|" & Format(dsItem.Tables(0).Rows(0).Item("IsSize"), "0") _
                & "|" & Val(dsItem.Tables(0).Rows(0).Item("recEnable"))

            Return strItemString
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
         Public Function GetColorID(ByVal strColorDescr As String) As String
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            GetColorID = FrontObject.MapGenDef("010", strColorDescr)
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function CheckIfItemExistinPO(ByVal strOptionID As String, ByVal str0POID As String, ByVal str0ItemID As String, ByVal str0ColorID As String) As String
            Dim strQry As String
            Dim dsItem As DataSet
            Dim sMasterName As String
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            '-- Load Item----------------------------------------
            If strOptionID = "301062000" Or strOptionID = "301008000" Then
                strQry = " Select Count(*) From Product_Offerdtl " & _
                        " Where OfferHdrID = '" & Trim(str0POID) & "' And StyleID = '" & Trim(str0ItemID) & "' " & _
                        "       And ColorID " & IIf(Trim(str0ColorID) = "", "is null", " = '" & Trim(str0ColorID) & "'") & " "
                dsItem = CommonFxn.GetData(strQry)
                sMasterName = IIf(strOptionID = "301062000", " Product Offer", "Sample Invoice")
            ElseIf strOptionID = "301006000" Then
                strQry = " Select Count(*) From SampleRqstHdr " & _
                        " Where pRowID = '" & Trim(str0POID) & "' And ItemID = '" & Trim(str0ItemID) & "' " & _
                        "       And ColorID " & IIf(Trim(str0ColorID) = "", "is null", " = '" & Trim(str0ColorID) & "'") & " "
                dsItem = CommonFxn.GetData(strQry)
                sMasterName = " Product Development"
            Else
                strQry = " Select Count(*) From POItemHdr " & _
                        " Where POID = '" & Trim(str0POID) & "' And ItemID = '" & Trim(str0ItemID) & "' " & _
                        "       And ColorID " & IIf(Trim(str0ColorID) = "", "is null", " = '" & Trim(str0ColorID) & "'") & " "
                dsItem = CommonFxn.GetData(strQry)
                sMasterName = " PO"
            End If
            If dsItem.Tables(0).Rows(0).Item(0) < 1 Then Return ""
            ' ---------------------------------------------------------------

            CheckIfItemExistinPO = "Item " & IIf(Trim(str0ColorID) = "", "", "/Color") & " has already being defined in the" & sMasterName
        End Function
#End Region

#Region " Save Data "
        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim strMsg, strSizeID As String

            If "__301062000__301008000__900012000__".IndexOf(strOptionID) > 0 Then Return

            strMsg = ""
            ' --- Get Form Values -------------------------------------------------
            strProdID = Trim(Request("hdProductID"))
            strProdName = Trim(Request("hdProduct"))
            intIsColor = Val(Request("hdItemColor"))
            intIsSize = Val(Request("hdItemSize"))
            strSizeID = Trim(cboSizeString.SelectedValue)

            strItemID = Trim(Request("hdItemID"))
            strItemRef = Trim(Request("hdItemRef"))
            strItemDescr = Trim(Request("txtItemDescr"))

            strColorID = Trim(Request("hdColorID"))
            strColorDescr = Trim(Request("txtColor"))
            ' ---------------------------------------------------------------------

            ' --- Generate Masters ------------------------------------------------
            If Trim(strItemID) = "" Then
                If Not POFxn.SaveItemMaster(strProdID, strItemDescr, strItemRef, strSizeID, strItemID, strMsg) Then
                    ErrorCode2Msg(strMsg)
                    Exit Sub
                End If
            End If
            If intIsColor > 0 And Trim(strColorID) = "" Then
                If Not FrontObject.SaveGenDef("010", "Color", strColorDescr, strColorID) Then Exit Sub
            End If


            ' ---------------------------------------------------------------------
            ErrorCode2Msg("")
            intCloseMe = 1
        End Sub
        'Private Function SaveItemMaster() As Boolean
        '    Dim strNewItemID, strItemNo, strProdAbbrv, strSizeID As String
        '    ' --- If User has rights ----------------------------------------------
        '    If Not CommonFxn.GetOption("301061001") Then Return False
        '    ' ---------------------------------------------------------------------

        '    ' -- Server side validations ------------------------------------------
        '    ' Not Blank
        '    If Trim(strItemDescr) = "" Then
        '        ErrorCode2Msg("Item Description cannot be blank!")
        '        Return False
        '    End If

        '    ' Unique
        '    strQry = " Select pRowID From ItemMst " & _
        '        " Where pRowID <> '" & strItemID & "' " & _
        '        " And IntroCode = '" & Replace(Trim(strItemRef), "'", "''") & "' " & _
        '        " And ItemDescr = '" & Replace(Trim(strItemDescr), "'", "''") & "' "
        '    DataSet = CommonFxn.GetData(strQry)

        '    If DataSet.Tables(0).Rows.Count > 0 Then
        '        strItemID = DataSet.Tables(0).Rows(0).Item("pRowID")
        '        Return True
        '    End If

        '    ' Size Group
        '    strSizeID = ""
        '    If intIsSize > 0 Then
        '        strSizeID = Trim(cboSizeString.SelectedValue)
        '        If Trim(strSizeID) = "" Then
        '            ErrorCode2Msg("Size Group is not defined!")
        '            Return False
        '        End If
        '    End If
        '    ' ---------------------------------------------------------------------

        '    ' --- Connect to Database ---------------------------------------------
        '    If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
        '        ErrorCode2Msg("Could not connect to database, please Contact Administrator !")
        '        Return False
        '    End If
        '    ' ---------------------------------------------------------------------

        '    ' --- Generate IDs ----------------------------------------------------
        '    strProdAbbrv = FrontObject.RetrieveInfo("GenMst", "GenID = '035' And pGenRowID = '" & strProdID & "' ", "ISNULL(Abbrv,'__')")
        '    strItemNo = CommonFxn.GenerateNewCode("ItemMst", "ItemNo", Mid(UCase(Trim(strProdAbbrv)), 1, 2))
        '    strNewItemID = CommonFxn.GenerateNewID("ItemMst")
        '    ' ---------------------------------------------------------------------

        '    ' --- Insert Item ------------------------------------------------------
        '    strQry = "Insert into ItemMst (pRowID, LocID, ItemNo, ProdID, SizeGroupID, ItemDescr, " & _
        '        " IntroCode, IntroBy, Status, recDirty, recEnable, recUser) " & _
        '        " Values ( '" & strNewItemID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
        '        " '" & strItemNo & "', '" & Trim(strProdID) & "', " & _
        '        " " & IIf(Trim(strSizeID) = "", "NULL", "'" & Trim(strSizeID) & "'") & ",  " & _
        '        " '" & Replace(Trim(strItemDescr), "'", "''") & "', " & _
        '        " '" & Replace(Trim(strItemRef), "'", "''") & "', " & _
        '        " 1, 1, 1, 1, '" & CommonFxn.User.ID & "')"
        '    If CommonFxn.ExecuteQuery(strQry, strNewItemID, "Insertion of Item Master", "ItemMst") < 0 Then
        '        CommonFxn.ExecuteQuery("RollBack Tran")
        '        ErrorCode2Msg("Could not insert Item Master record!")
        '        Exit Function
        '    End If
        '    ' ---------------------------------------------------------------------
        '    CommonFxn.ExecuteQuery("Commit Tran")

        '    strItemID = Trim(strNewItemID)
        '    Return True
        'End Function
      
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = IIf(Trim(str0ErrCode) = "", False, True)
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.POItemAddEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('POITEMADDENTRY', POItemAddEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
