Namespace BuyerEaseBH

    Partial Class CatalogItemHelpList
        Inherits System.Web.UI.Page

        Protected WithEvents cboSearchFld As System.Web.UI.WebControls.DropDownList

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet
        Public DtMaterial As DataTable
        Public dr() As DataRow

        Public intPageSize, intDtFormat, intType, FieldIndex As Integer
        Public strVendorID, strItemDescr, strItemID, strFilterVal, strFrmState, strCallingRef As String
        Public strRemoveStatus, strOptionID, HelpIdField, HelpTextfield, strParam, strItemType As String
        Public intIncr As Int16
        Public intLoadAll As Integer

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
            strVendorID = Request("VendorID")
            intLoadAll = Val(Request("LoadAll"))
            strFrmState = Trim(Request("frmstate"))
            strItemID = Trim(Request("hdItemRowID"))
            intType = Val(Request("Type"))
            strItemType = Trim(Request("ItemType"))
            HelpIdField = IIf(Request("IdField") = "", "hdID", Request("IdField"))
            HelpTextfield = IIf(Request("TextField") = "", "hdText", Request("TextField"))
            strCallingRef = Trim(Request("CallingRef"))
            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.GLogin)
            End If

            intPageSize = CommonFxn.User.UserPreferences.Item("pagesize")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Not Page.IsPostBack Then
                BtnSearchGo_ServerClick(sender, e)
            End If
            Me.Title = IIf(Trim(strItemDescr) = "", "Item", strItemDescr) & "Master"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Sub FillPageCombo()
            Dim intLoop, intCount, intPage, intPageNo As Int16
            Dim strCboText, strText, strCboValue, strKey As String
            Dim DtMatPg As DataTable
            Dim litem As ListItem

            DtMatPg = FillDetail()

            CboPage.Items.Clear()
            intPage = 0 : intCount = 0 : intPageNo = 0 : strKey = "" : strText = "" : strCboValue = "" : strCboText = ""

            For intLoop = 0 To DtMatPg.Rows.Count - 1
                strKey = DtMatPg.Rows(intLoop).Item("pRowID")
                strText = Trim(DtMatPg.Rows(intLoop).Item("ItemNo"))
                strText = FrontObject.removeZeros(strText, 2)

                strCboValue = strCboValue & IIf(Trim(strCboValue) = "", "", ", ") _
                    & "'" & strKey & "'"
                Do While intLoop < DtMatPg.Rows.Count - 1
                    If strKey = DtMatPg.Rows(intLoop + 1).Item("pRowID") Then
                        intLoop += 1
                    Else
                        Exit Do
                    End If
                Loop

                intCount = intCount + 1

                If strKey = strItemID Then
                    intPageNo = intPage
                End If

                If intCount = 1 Then
                    strCboText = strText
                End If

                If intCount = intPageSize Then
                    litem = New ListItem
                    litem.Text = (intPage + 1) & " [" & strCboText & IIf(strText = strCboText, "", " - " & strText) & "]"
                    litem.Value = strCboValue
                    CboPage.Items.Add(litem)
                    intPage = intPage + 1
                    intCount = 0 : strCboValue = ""
                End If
            Next
            If intCount >= 1 Then
                litem = New ListItem
                litem.Text = (intPage + 1) & " [" & strCboText & IIf(strText = strCboText, "", " - " & strText) & "]"
                litem.Value = strCboValue
                CboPage.Items.Add(litem)
            End If

            If CboPage.Items.Count > 0 Then
                CboPage.SelectedIndex = intPageNo
            End If

            CboPage.Visible = CboPage.Items.Count > 1
            BtnLookup.Visible = CboPage.Items.Count > 1
            Btndecr.Visible = CboPage.Items.Count > 1 And CboPage.SelectedIndex > 0
            BtnIncr.Visible = CboPage.Items.Count > 1 And CboPage.SelectedIndex < CboPage.Items.Count - 1
        End Sub
        Private Function FillDetail(Optional ByVal strProcRange As String = "") As DataTable
            Dim strQry, strSearch, arrVal(), strSQry As String

            strSQry = ""
            ' -- Load Item(s) -------------------------------------------------
            arrVal = (strFrmState.Split("~"))(0).Split("|")
            If arrVal.Length < 25 Then ReDim Preserve arrVal(24)

            If Not IsPostBack Then txtSearch.Value = arrVal(5)

            strSearch = Trim(txtSearch.Value)
            strFilterVal = "All Item(s)"

            ' -- Build Individual Item Query ---------------
            strQry = " Select itm.pRowID, gdProd.pGenRowID As ProdID, gdProd.MainDescr As ProdDescr, " & _
                " gdProd.NumVal2 as IsColor, gdProd.NumVal3 as IsSize, " & _
                " itm.pRowID As ItemID, itm.ItemNo, itm.SourceID As ItemRef, itm.ItemDescr, itm.RecEnable " & _
                " From CatalogItemmst itm " & _
                " Inner Join GenMst gdProd on gdProd.pGenRowID = itm.ProdID And gdProd.GenID = '035' " & _
                " Where gdProd.numVal1 = 0 "
            If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2 "
            If Trim(strVendorID) <> "" Then strQry &= " and itm.SourceID = '" & strVendorID & "' "
            If Trim(strProcRange) <> "" Then strQry &= " and itM.pRowID in (" & strProcRange & ") "
            If strSearch <> "" Then
                strQry &= " And ( itm.ItemDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                    " Or gdProd.MainDescr Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                    " Or itm.ItemNo Like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' " & _
                    " Or itm.ItemNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                    " ) "
            End If
            ' ----------------------------------------------
            strQry &= " Order By itm.pRowID  "
            DataSet = CommonFxn.GetData(strQry)

            FillDetail = DataSet.Tables(0)
            If DataSet.Tables(0).Rows.Count > 0 Then
                strItemDescr = DataSet.Tables(0).Rows(0).Item("ItemDescr")
            End If
        End Function
        Public Sub FillGrid()
            Dim intLoop, intRowSpan As Integer
            Dim enableDisableStyle, strAnchorString, strSetAnchorString, strLastAdded, strLastChkAdded As String

            strLastAdded = "" : strLastChkAdded = "" : intRowSpan = 1

            If IsNothing(DtMaterial) Then Exit Sub



            Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<TR>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item<br />Code</TD>")
            Response.Write("<TD nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item<br />Reference</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Product</TD>")
            Response.Write("<TD nowrap valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item<br />Description</TD>")
            Response.Write("</TR>")

            For intLoop = 0 To DtMaterial.Rows.Count - 1
                strParam = Replace(Replace(Replace(FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                    & "|" & Replace(Replace(Replace(FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                    & "~" & Replace(Replace(Replace(Replace(Replace(DtMaterial.Rows(intLoop).Item("ProdDescr"), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                    & "~1~" & DtMaterial.Rows(intLoop).Item("pRowID") _
                    & "~" & DtMaterial.Rows(intLoop).Item("pRowID")

                strAnchorString = "javascript:selectme(" & Chr(34) & DtMaterial.Rows(intLoop).Item("pRowID") & Chr(34) & "," _
                                    & Chr(34) & strParam & Chr(34) & ")"
                strSetAnchorString = strAnchorString

                enableDisableStyle = IIf(DtMaterial.Rows(intLoop).Item("RecEnable") = 1, "", "style='TEXT-DECORATION: line-through'")

                dr = DtMaterial.Select("pRowID='" & DtMaterial.Rows(intLoop).Item("pRowId") & "'")
                intRowSpan = dr.Length

                Response.Write("<tr>")
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & Trim(DtMaterial.Rows(intLoop).Item("ItemNo")) & "&nbsp;</a>")
                Response.Write("</TD>")

                ' Intro Code
                If strLastAdded <> DtMaterial.Rows(intLoop).Item("pRowID") Then
                    Response.Write("<td rowSpan=" & intRowSpan & " class='BorderRight BorderBottom' align=left valign=top>")
                    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & Trim(DtMaterial.Rows(intLoop).Item("ItemNo")) & "</a>")
                    Response.Write("&nbsp;</TD>")
                End If

                ' Product
                If strLastAdded <> DtMaterial.Rows(intLoop).Item("pRowID") Then
                    Response.Write("<td rowSpan=" & intRowSpan & " class='BorderRight BorderBottom' align=left valign=top>")
                    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & DtMaterial.Rows(intLoop).Item("ProdDescr") & "</a>")
                    Response.Write("&nbsp;</TD>")
                End If

                ' Item Description
                If strLastAdded <> DtMaterial.Rows(intLoop).Item("pRowID") Then
                    Response.Write("<td rowSpan=" & intRowSpan & " class='BorderRight BorderBottom' align=left valign=top>")
                    Response.Write("<a class='AncHomePage' " & enableDisableStyle & " href='" & strAnchorString & "'>" & Replace(Replace(DtMaterial.Rows(intLoop).Item("ItemDescr"), Chr(10), ""), Chr(13), "<br>") & "</a>")
                    Response.Write("&nbsp;</TD>")
                End If

                Response.Write("</TR>")
                intIncr += 1
                strLastAdded = DtMaterial.Rows(intLoop).Item("pRowId")
            Next
            Response.Write("<TR><TD colspan='7' class='silver BorderPageBottom'>&nbsp;</TD></TR>")

            Response.Write("</Table>")
        End Sub
#End Region

#Region " Server Click "
        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BtnSearchGo.ServerClick
            FillPageCombo()
            BtnLookup_ServerClick(sender, e)
        End Sub
        Private Sub BtnLookup_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BtnLookup.ServerClick
            Btndecr.Visible = CboPage.SelectedIndex > 0
            BtnIncr.Visible = CboPage.SelectedIndex < CboPage.Items.Count - 1
            If CboPage.Items.Count > 0 Then
                DtMaterial = FillDetail(CboPage.SelectedItem.Value)
            End If
        End Sub
        Private Sub BtnDecr_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles Btndecr.ServerClick
            If CboPage.SelectedIndex > 0 Then
                CboPage.SelectedIndex = CboPage.SelectedIndex - 1
            End If
            BtnLookup_ServerClick(sender, e)
        End Sub
        Private Sub BtnIncr_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles BtnIncr.ServerClick
            If CboPage.SelectedIndex < CboPage.Items.Count - 1 Then
                CboPage.SelectedIndex = CboPage.SelectedIndex + 1
            End If
            BtnLookup_ServerClick(sender, e)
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
            sbScript.Append(" InitJS('CATALOGITEMHELPLIST', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
