Namespace BuyerEaseBH

    Partial Class ItemHelplist
        Inherits System.Web.UI.Page

        Protected WithEvents cboSearchFld As System.Web.UI.WebControls.DropDownList

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet
        Public DtMaterial As DataTable
        Public dr() As DataRow

        Public intPageSize, intSelectedPage, intTotalPages, intdtFormat, intType, FieldIndex As Integer
        Public strProductID, strItemDescr, strItemID, strFilterVal, strFrmState, strCallingRef, strMaterialType, strExistItem, strProductName As String
        Public strRemoveStatus, strOptionID, HelpIdField, HelpTextfield, HelpBtnfield, strParam, strItemType, strCustID, strVenID, strPODt As String
        Public intLoadAll, intproductsel As Integer
        Public IsAddSku As Boolean
        Public sSectionName As String = "SECTION_COLOR" 'For Color Selection By DK(31JUL15)
        'By Deepak-1AUG2015
        Public iAdavanceMode_GMAX As Integer = 0 'Maintain Advance Mode and GMAX Customization '0 Adavance Mode Disabled,1 Means Advance Mode Enable But Color Wise Style Disable,2 Means Both Enable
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

            strOptionID = Trim(Request("OptionID"))
            strProductID = Request("ProdID")
            intLoadAll = Val(Request("LoadAll"))
            strFrmState = Trim(Request("frmstate"))
            strItemID = Trim(Request("hdItemRowID"))
            strCustID = Trim(Request("CustID"))
            strVenID = Trim(Request("VenID"))
            strPODt = Trim(Request("PODt"))
            intType = Val(Request("Type"))
            strItemType = Trim(Request("ItemType"))
            strExistItem = Trim(Request("EXISTITEM"))
            intproductsel = cboProduct.SelectedIndex
            HelpIdField = IIf(Request("IdField") = "", "hdID", Request("IdField"))
            HelpTextfield = IIf(Request("TextField") = "", "hdText", Request("TextField"))
            HelpBtnfield = IIf(Request("BtnField") = "", "Btn", Request("BtnField"))
            strMaterialType = IIf(strOptionID = "302022000", "0", "1")
            strCallingRef = Trim(Request("CallingRef"))
            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)

            'By Deepak-1AUG2015
            iAdavanceMode_GMAX = IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~71")) > 0 And CommonFxn.GetOption("900085000"), 2, IIf(Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~02~71")) > 0, 1, 0))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intdtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' ----- Work on Paging --------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' -----------------------------------------------------------------

            If Not Page.IsPostBack Then
                FrontObject.FillGenDef(cboProduct, "035", "LtrIM(RtrIM(MainDescr)) + (Case numVal1 When 1 Then ' (Set)' Else '' End)", IIf(intLoadAll = 1, "numVal1<>1", ""), "[ALL]")
                If Trim(strProductID) <> "" Then FrontObject.FindDropDown(cboProduct, Trim(strProductID))
            End If
            DtMaterial = FillDetail()

            Me.Title = IIf(Trim(strItemDescr) = "", "Item", strItemDescr) & " Master"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
            IsAddSku = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "057") 'Add Sku Rights
            btnSubmit.Visible = IsAddSku
        End Sub
#Region " Load Data "
        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry, strSearch, arrVal(), strSQry As String

            strSQry = ""
            strProductID = cboProduct.SelectedItem.Value
            ' -- Load Product description --------------------------------------
            strQry = " Select Maindescr, numval3 from gdProduct " & _
                " Where pGenRowID = '" & strProductID & "' "
            ' ------------------------------------------------------------------

            ' -- Load Item(s) -------------------------------------------------
            arrVal = (strFrmState.Split("~"))(0).Split("|")
            If arrVal.Length < 25 Then ReDim Preserve arrVal(24)

            If Not IsPostBack Then txtSearch.Value = arrVal(5)

            strSearch = Trim(txtSearch.Value)
            strFilterVal = "All Item(s)"
            If Val(strMaterialType) = 1 Then

                ' -- Build Individual Item Query ---------------
                strQry &= "               " & Chr(253) & "                " & _
                    " Select iMst.pRowID, '' as SetNo, '' as SubItemID, iMst.ItemDescr As Setdescr, GdUnit.pGenRowID As UnitID, iMst.IntroCode, imst.introby," & _
                    " gdProd.MainDescr As Product, GdUnit.MainDescr As Unit, gdProd.numVal1 As IsSet, gdProd.numVal2 As IsColor, gdProd.numVal3 As IsSize, " & _
                    " iMst.ItemNo, '' as ItemDescr, 0 As Qty, iMst.recEnable,ISNULL(iMst.ImageName,'') As ImageName,ISNULL(iMst.SizeGroupID,'') As SizeGroupID, " & _
                    " Price = ISNULL((Select Top 1 Rate From RateList r Where r.ItemID = iMst.pRowID And r.EffectiveDate <= '" & strPODt & "' Order by EffectiveDate Desc),0) " & _
                    " From ItemMst iMst " & _
                    " Inner Join GenMst gdProd on gdProd.GenID = '035' Inner Join GenMst GdUnit on GdUnit.pGenRowID = gdProd.chrVal1 and GdUnit.genid='050' And gdProd.pGenRowID = iMst.ProdID " & _
                    " Where gdProd.numVal1 = 0 " & _
                    " And iMst.pRowId not In (" + strExistItem + ") "
                If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2 "
                If Trim(strProductID) <> "" Then strQry &= " and iMst.ProdID = '" & strProductID & "' "
                If Trim(strProcRange) <> "" Then strQry &= " and iMst.pRowID in (" & strProcRange & ") "
                If strSearch <> "" Then
                    strQry &= " And ( iMst.ItemDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or gdProd.MainDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or iMst.ItemNo Like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' " & _
                        " Or iMst.ItemNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or iMst.IntroCode Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " ) "
                End If
                If Not String.IsNullOrEmpty(strCustID) Then
                    strQry &= " And iMst.CustomerID = '" & Trim(strCustID) & "' "
                End If
                If Not String.IsNullOrEmpty(strVenID) Then
                    strQry &= " And iMst.VendorID = '" & Trim(strVenID) & "' "
                End If
                ' ----------------------------------------------
                ' -- Build Set Query ---------------------------
                If intLoadAll = 0 Then
                    strQry &= "               UNION            " & _
                        " Select iMst.pRowID, iMst.ItemNo as SetNo, iMst.pRowID as SubItemID, iMst.ItemDescr  As Setdescr, GdUnit.pGenRowID As UnitID, iMst.IntroCode, imst.introby, " & _
                    " gdProd.MainDescr As Product, GdUnit.MainDescr As Unit, gdProd.numVal1 As IsSet, gdProd.numVal2 As IsColor, gdProd.numVal3 As IsSize, " & _
                        " iMatMst.ItemNo, iMatMst.ItemDescr as ItemDescr, iMat.Qty, iMst.recEnable, ISNULL(iMst.ImageName,'') As ImageName,ISNULL(iMst.SizeGroupID,'') As SizeGroupID, " & _
                        " Price = ISNULL((Select Top 1 Rate From RateList r Where r.ItemID = iMst.pRowID And r.EffectiveDate <= '" & strPODt & "' Order by EffectiveDate Desc),0) " & _
                        " From ItemMst iMst " & _
                        " Inner Join GenMst gdProd on gdProd.GenID = '035' Inner Join GenMst GdUnit on GdUnit.pGenRowID = gdProd.chrVal1 and GdUnit.genid='050' And gdProd.pGenRowID = iMst.ProdID " & _
                        " Inner Join ItemSetMatrix iMat on iMat.ItemMstID = iMst.pRowID " & _
                        " Inner Join ItemMst iMatMst on iMatMst.pRowID = iMat.ItemID " & _
                        " Where gdProd.numVal1 > 0 " & _
                        " And iMst.pRowId not In (" + strExistItem + ") "
                    If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2 "
                    If Trim(strProductID) <> "" Then strQry &= " and iMst.ProdID = '" & strProductID & "' "
                    If Trim(strProcRange) <> "" Then strQry &= " and iMst.pRowID in (" & strProcRange & ") "
                    If strSearch <> "" Then
                        strQry &= " And ( iMst.ItemDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                            " Or gdProd.MainDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                            " Or iMst.ItemNo Like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' " & _
                            " Or iMst.ItemNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                            " Or iMst.IntroCode Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                            " /*Or iMatMst.ItemDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                            " Or iMatMst.ItemNo Like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' " & _
                            " Or iMatMst.ItemNo Like '%" & Replace(strSearch, "'", "''") & "%' */ " & _
                            " ) "

                    End If
                    If Not String.IsNullOrEmpty(strCustID) Then
                        strQry &= " And iMst.CustomerID = '" & Trim(strCustID) & "' "
                    End If
                    If Not String.IsNullOrEmpty(strVenID) Then
                        strQry &= " And iMst.VendorID = '" & Trim(strVenID) & "' "
                    End If
                End If
                ' ----------------------------------------------
                strQry &= " Order By iMst.pRowID  "
            Else
                strQry &= " Select mMst.pRowID, '' as SetNo, '' as SubItemID, mMst.ItemDescr As Setdescr, GdUnit.pGenRowID As UnitID " & _
                            " mMst.ItemNo as IntroCode,  gdProd.MainDescr As Product, GdUnit.MainDescr As Unit, gdProd.numVal1 As IsSet, " & _
                            " gdProd.numVal2 As IsColor, gdProd.numVal3 As IsSize,  mMst.ItemNo, '' as ItemDescr, " & _
                            " 0 As Qty, mMst.recEnable,'' as ImageName  " & _
                            " from VwMaterialMst mMst inner join  itemMst iMst  on " & _
                            " iMst.itemNo=mMst.ItemNo Inner Join GenMst gdProd on gdProd.GenID = '035' Inner Join GenMst GdUnit on GdUnit.pGenRowID = gdProd.chrVal1 and GdUnit.genid='050' And " & _
                            " gdProd.pGenRowID = iMst.ProdID  Where gdProd.numVal1 = 0 "
                If Trim(strProductID) <> "" Then strQry &= " and iMst.ProdID = '" & strProductID & "' "
                If strSearch <> "" Then
                    strQry &= " And ( iMst.ItemDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or gdProd.MainDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or mMst.ItemNo Like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' " & _
                        " Or mMst.ItemNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " ) "
                End If
            End If
            DataSet = CommonFxn.GetData(strQry)

            FillDetail = DataSet.Tables(1)

            ' --- To Compute Total Number of Pages --------------------
            Dim intremainder As Integer
            intremainder = 0
            intTotalPages = System.Math.DivRem(DataSet.Tables(1).Rows.Count, intPageSize, intremainder)
            If intremainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' -----------------------------------------------------------

            If DataSet.Tables(0).Rows.Count > 0 Then
                strItemDescr = DataSet.Tables(0).Rows(0).Item("MainDescr")
            End If

        End Function

        Public Sub FillGrid()
            Dim intLoop, intStartRow, introwSpan As Integer
            Dim enableDisableStyle, strAnchorString, strSetAnchorString, strLastAdded, strLastChkAdded As String
            Dim blnContainSet As Boolean

            strLastAdded = "" : strLastChkAdded = "" : introwSpan = 1

            If IsNothing(DtMaterial) Then Exit Sub

            dr = DtMaterial.Select("IsSet>0")
            blnContainSet = dr.Length > 0

            Response.Write("<table cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<tr>")
            If blnContainSet Then
                Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Set<br />Code</td>")
            End If
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>")
            Response.Write(IIf(Val(strMaterialType) = 1, "Item", "Material") & "<br />Code</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>")
            Response.Write(IIf(Val(strMaterialType) = 1, "Item", "Material") & "<br />Reference</td>")
            Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Product</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>")
            Response.Write(IIf(Val(strMaterialType) = 1, "Item", "Material") & "<br />Description</td>")
            Response.Write("<td nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>")
            Response.Write("Item</td>")
            If blnContainSet Then
                Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Quantity<br />per Set</td>")
            End If

            If iAdavanceMode_GMAX > 0 Then Response.Write("<td valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Color<br /></td>")

            Response.Write("</tr>")
            intStartRow = (intSelectedPage * intPageSize)
            Dim strVal, strItemID As String
            For intLoop = intStartRow To DtMaterial.Rows.Count - 1
                If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                'strParam = ""
                'If DtMaterial.Rows(intLoop).Item("FabType") <> 8 Then
                '    strParam = Replace(Replace(Replace(FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                '        & "|" & Replace(Replace(Replace(FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                '        & "~" & Replace(Replace(Replace(Replace(Replace(DtMaterial.Rows(intLoop).Item("ItemDescr"), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                '        & "~1~" & DtMaterial.Rows(intLoop).Item("pRowID") _
                '        & "~" & DtMaterial.Rows(intLoop).Item("NumVal2")
                'Else
                '    strQry = " select pRowID, SetNo, SubItemId, ItemNo, Product, " & _
                '        " ItemDescr, NumVal2, " & _
                '        " RecEnable, FabType, ProdId, Qty " & _
                '        " From ItemSetrecords Ir " & _
                '        " Where 1=1 and pRowID = '" & DtMaterial.Rows(intLoop).Item("pRowId") & "'"
                '    DataSet = CommonFxn.Getdata(strQry)
                '    strParam = Replace(Replace(Replace(FrontObject.removeZeros(DataSet.tables(0).Rows(0).Item("SetNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") & "|"

                '    For i = 0 To DataSet.tables(0).Rows.Count - 1
                '        strParam &= IIf(i = 0, "", "@#$^") _
                '            & Replace(Replace(Replace(FrontObject.removeZeros(DataSet.tables(0).Rows(i).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                '            & "~" & Replace(Replace(Replace(Replace(Replace(DataSet.tables(0).Rows(i).Item("ItemDescr"), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                '            & "~" & Format(DataSet.tables(0).Rows(i).Item("Qty"), 0) _
                '            & "~" & DataSet.tables(0).Rows(i).Item("SubItemID") _
                '            & "~" & DataSet.tables(0).Rows(i).Item("NumVal2")
                '    Next
                '    strParam = strParam
                'End If

                ''For Image
                If Trim(DtMaterial.Rows(intLoop).Item("ImageName")) = "" Or IsDBNull(DtMaterial.Rows(intLoop).Item("ImageName")) Then
                    strVal = ""
                Else
                    strVal = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                   & "Images\" & Trim(DtMaterial.Rows(intLoop).Item("ImageName"))
                    strVal = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                      "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strVal, "\", "/")
                End If ''& _

                'IIf(Trim(DtMaterial.Rows(intLoop).Item("ImageName")) = "", "&Width=10&Height=10", "&Width=120&Height=120")
                ''For Item ID
                strItemID = DtMaterial.Rows(intLoop).Item("ItemNo")
                If DtMaterial.Rows(intLoop).Item("IsSet") > 0 Then
                    strParam = Replace(Replace(Replace(FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("SetNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                        & "|" & Replace(Replace(Replace(FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("SetNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                        & "~" & Replace(Replace(Replace(Replace(Replace(DtMaterial.Rows(intLoop).Item("Setdescr"), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                        & "~1~" & DtMaterial.Rows(intLoop).Item("pRowID") _
                        & "~" & DtMaterial.Rows(intLoop).Item("IsColor") _
                        & "~" & strVal _
                        & "~" & DtMaterial.Rows(intLoop).Item("Unit") _
                        & "~" & DtMaterial.Rows(intLoop).Item("UnitID") _
                        & "~" & DtMaterial.Rows(intLoop).Item("introcode") _
                        & "~" & DtMaterial.Rows(intLoop).Item("introby") _
                        & "~" & DtMaterial.Rows(intLoop).Item("SizeGroupID") _
                        & "~" & Val(DtMaterial.Rows(intLoop).Item("Price"))
                Else
                    strParam = Replace(Replace(Replace(FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                        & "|" & Replace(Replace(Replace(FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                        & "~" & Replace(Replace(Replace(Replace(Replace(DtMaterial.Rows(intLoop).Item("Setdescr"), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                        & "~1~" & DtMaterial.Rows(intLoop).Item("pRowID") _
                        & "~" & DtMaterial.Rows(intLoop).Item("IsColor") _
                        & "~" & strVal _
                        & "~" & DtMaterial.Rows(intLoop).Item("Unit") _
                        & "~" & DtMaterial.Rows(intLoop).Item("UnitID") _
                        & "~" & DtMaterial.Rows(intLoop).Item("introcode") _
                        & "~" & DtMaterial.Rows(intLoop).Item("introby") _
                        & "~" & DtMaterial.Rows(intLoop).Item("SizeGroupID") _
                        & "~" & Val(DtMaterial.Rows(intLoop).Item("Price"))

                End If
                Dim trID As String = "RowID_" + (intLoop + 1).ToString()
                strAnchorString = "javascript:selectme(" & Chr(34) & DtMaterial.Rows(intLoop).Item("pRowID") _
                    & "|" & DtMaterial.Rows(intLoop).Item("IsSet") & Chr(34) & "," _
                    & Chr(34) & strParam & Chr(34) & "," & Chr(34) & trID & Chr(34) & "," & Chr(34) & "" & Chr(34) & "," & intLoop & "," & Val(DtMaterial.Rows(intLoop).Item("IsSet")) & ")"
                strSetAnchorString = strAnchorString

                enableDisableStyle = IIf(DtMaterial.Rows(intLoop).Item("RecEnable") = 1, "", "style='TEXT-DECORATION: line-through'")

                dr = DtMaterial.Select("pRowID='" & DtMaterial.Rows(intLoop).Item("pRowId") & "'")
                introwSpan = dr.Length

                Response.Write("<tr id='" + trID + "' >")
                If blnContainSet Then
                    If DtMaterial.Rows(intLoop).Item("IsSet") > 0 Then
                        If strLastAdded <> DtMaterial.Rows(intLoop).Item("pRowID") Then
                            Response.Write("<td align=left valign=top rowSpan=" & introwSpan & " class='BorderRight BorderBottom'>")
                            Response.Write("<a class='AncHomePage' href='" & strSetAnchorString & "'>" & FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("SetNo")) & "&nbsp;</a>")
                            Response.Write("</td>")
                        End If
                    Else
                        Response.Write("<td align=left valign=top class='silver BorderBottomWhite'>&nbsp;</td>")
                    End If
                End If

                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & Trim(DtMaterial.Rows(intLoop).Item("ItemNo")) & "&nbsp;</a>")
                Else
                    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("ItemNo")) & "&nbsp;</a>")
                End If
                Response.Write("</td>")

                '' Intro Code
                'If strLastAdded <> DtMaterial.Rows(intLoop).Item("pRowID") Then
                '    Response.Write("<td rowSpan=" & introwSpan & " class='BorderRight BorderBottom' align=left valign=top>")
                '    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & DtMaterial.Rows(intLoop).Item("IntroCode") & "</a>")
                '    Response.Write("&nbsp;</td>")
                'End If


                '' Product
                'If strLastAdded <> DtMaterial.Rows(intLoop).Item("pRowID") Then
                '    Response.Write("<td rowSpan=" & introwSpan & " class='BorderRight BorderBottom' align=left valign=top>")
                '    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & DtMaterial.Rows(intLoop).Item("Product") & "</a>")
                '    Response.Write("&nbsp;</td>")
                'End If



                '' Item Description
                'If strLastAdded <> DtMaterial.Rows(intLoop).Item("pRowID") Then
                '    Response.Write("<td rowSpan=" & introwSpan & " class='BorderRight BorderBottom' align=left valign=top>")
                '    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & Replace(Replace(DtMaterial.Rows(intLoop).Item("Setdescr"), Chr(10), ""), Chr(13), "<br>") & "</a>")
                '    Response.Write("&nbsp;</td>")
                'End If

                'If strLastAdded <> DtMaterial.Rows(intLoop).Item("pRowID") Then
                '    Response.Write("<td rowSpan=" & introwSpan & "  align=Left  valign=top class='BorderRight  BorderBottom' >")
                '    If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
                '        Dim strImgName As String = IIf(Trim(DtMaterial.Rows(intLoop).Item("ImageName")) = "", "spacer.gif", Trim(DtMaterial.Rows(intLoop).Item("ImageName")))
                '        Dim strValue As String = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                '               & "Images\" & strImgName
                '        strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                '             "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                '             IIf(Trim(DtMaterial.Rows(intLoop).Item("ImageName")) = "", "&Width=10&Height=10", "&Width=120&Height=120")
                '        Response.Write("<img src='" & strValue & "' style='cursor: pointer' alt='Item Images' " _
                '            & " onclick='' />")
                '    End If
                '    Response.Write("&nbsp;</td>")
                'End If

                ' Intro Code
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & DtMaterial.Rows(intLoop).Item("IntroCode") & "</a>")
                Response.Write("&nbsp;</td>")
                ' Product
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & DtMaterial.Rows(intLoop).Item("Product") & "</a>")
                Response.Write("&nbsp;</td>")
                ' Item Description
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & Replace(Replace(DtMaterial.Rows(intLoop).Item("Setdescr"), Chr(10), ""), Chr(13), "<br>") & "</a>")
                Response.Write("&nbsp;</td>")


                Response.Write("<td   align=Left  valign=top class='BorderRight  BorderBottom' >")
                If Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~26")) > 0 Then
                    Dim strImgName As String = IIf(Trim(DtMaterial.Rows(intLoop).Item("ImageName")) = "", "spacer.gif", Trim(DtMaterial.Rows(intLoop).Item("ImageName")))
                    Dim strValue As String = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
                           & "Images\" & strImgName
                    strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & _
                         "/ImageThumb/frmThumbNail.aspx?ImageName=" & Replace(strValue, "/", "!~|") & _
                         IIf(Trim(DtMaterial.Rows(intLoop).Item("ImageName")) = "", "&Width=10&Height=10", "&Width=120&Height=120")
                    Response.Write("<img src='" & strValue & "' style='cursor: pointer' alt='Item Images' " _
                        & " onclick='' />")
                End If
                Response.Write("&nbsp;</td>")



                If blnContainSet Then
                    If DtMaterial.Rows(intLoop).Item("IsSet") > 0 Then
                        Response.Write("<td class='BorderRight BorderBottom' align=right valign=top >")
                        Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strSetAnchorString & "'>" & Format(DtMaterial.Rows(intLoop).Item("Qty"), "0") & "&nbsp;</a>")
                        Response.Write("</td>")
                    Else
                        Response.Write("<td align=left valign=top class='silver BorderBottomWhite'>&nbsp;</td>")
                    End If
                End If
                'Modify By Deepak(31JULY2015)--Add Color in Advance Mode

                If iAdavanceMode_GMAX > 0 And Val(DtMaterial.Rows(intLoop).Item("IsColor")) > 0 Then

                    If strLastAdded <> DtMaterial.Rows(intLoop).Item("pRowID") And DtMaterial.Rows(intLoop).Item("IsSet") > 0 Then
                        Response.Write("<td class='BorderRight ' align=right valign=top style='min-width:100px;' >")
                        Response.Write("<input id='HDCOLOR_" & intLoop & "' name='HDCOLOR_" & intLoop & "' type='hidden' value='' />")
                        Response.Write("<input id='TXTCOLOR_" & intLoop & "' name='TXTCOLOR_" & intLoop & "' type='hidden' value='' />")
                        Response.Write("<input id='BTNColor_" & intLoop & "' name='BTNColor_" & intLoop & "' type='button' text='' style='visibility:hidden;height:0px;width:0px;' onclick='ColorOnClick(" & intLoop & ")'/>")
                        Response.Write("<img id='ImgColor_" & intLoop & "' name='ImgColor_" & intLoop & "' style='cursor: pointer' alt='Add Multiple Color' Title='Select Multiple Color'  src='../sysImages/help.gif' onclick=javascript:jsOpenHelp('252','TXTCOLOR_" & intLoop & "','HDCOLOR_" & intLoop & "','BTNColor_" & intLoop & "','','',6) />")
                        Response.Write("<table id='TBLCOLOR_" & intLoop & "' name='TBLCOLOR_" & intLoop & "' cellSpacing='0' cellPadding='0' width='100%' border='0'></table>")
                    ElseIf DtMaterial.Rows(intLoop).Item("IsSet") < 1 Then
                        Response.Write("<td class='BorderRight BorderBottom' align=right valign=top style='min-width:100px;' >")
                        Response.Write("<input id='HDCOLOR_" & intLoop & "' name='HDCOLOR_" & intLoop & "' type='hidden' value='' />")
                        Response.Write("<input id='TXTCOLOR_" & intLoop & "' name='TXTCOLOR_" & intLoop & "' type='hidden' value='' />")
                        Response.Write("<input id='BTNColor_" & intLoop & "' name='BTNColor_" & intLoop & "' type='button' text='' style='visibility:hidden;height:0px;width:0px;' onclick='ColorOnClick(" & intLoop & ")'/>")
                        Response.Write("<img id='ImgColor_" & intLoop & "' name='ImgColor_" & intLoop & "' style='cursor: pointer' alt='Add Multiple Color' Title='Select Multiple Color'  src='../sysImages/help.gif' onclick=javascript:jsOpenHelp('252','TXTCOLOR_" & intLoop & "','HDCOLOR_" & intLoop & "','BTNColor_" & intLoop & "','','',6) />")
                        Response.Write("<table id='TBLCOLOR_" & intLoop & "' name='TBLCOLOR_" & intLoop & "' cellSpacing='0' cellPadding='0' width='100%' border='0'></table>")
                    End If



                    Response.Write("</td>")
                End If

                'Modify By Deepak(31JULY2015)--Add Color in Advance Mode
                Response.Write("</tr>")
                strLastAdded = DtMaterial.Rows(intLoop).Item("pRowId")
            Next

            Response.Write("<tr><td colspan=" & (7 + IIf(blnContainSet, 2, 0)) & "  class='silver BorderPageBottom'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
#End Region

#Region " Server Click "
        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cboproduct.SelectedIndexChanged, BtnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("ProductJSJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('MADEUPHELPLIST', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            ' ---------------Call Entry--------------------------------------------
            sbScript.Append("function jsCallEntryForm()  {" & vbNewLine)
            sbScript.Append(" var jProdID = GetValueByID('hdProdID','')  " & vbNewLine)

            sbScript.Append("   SetValueByID('hdProdID', '', '');" & vbNewLine)
            sbScript.Append("   SetValueByID('hdProdDescr', '', '');" & vbNewLine)
            sbScript.Append("   if (jProdID != '')" & vbNewLine)
            sbScript.Append("       jsCallMasterForm('ITEM_PROD_HELP', '', jProdID, 1," & "301061000" & ");" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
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
