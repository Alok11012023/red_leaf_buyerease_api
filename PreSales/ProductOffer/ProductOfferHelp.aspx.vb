'Pooja [24-Oct-2006]
'Added a new form  for Opening Sample Help from POEntry
Namespace BuyerEaseBH

    Partial Class ProductOfferHelp
        Inherits System.Web.UI.Page

        Protected WithEvents cboSearchFld As System.Web.UI.WebControls.DropDownList

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet As New DataSet
        Public DtMaterial As DataTable

        Public strStatusID, strCompanyID, strItemID, strFrmState, strCallingRef, strOptionID, _
        HelpIdField, HelpTextfield, strParam, strItemType, strCustID, strVendorID, strPOID, strColorID, strColorDescr As String
        Public intPageSize, intDtFormat, intCloseMe, intIsColor, intIsSize, intType, FieldIndex, intproductsel As Integer
        Public intIncr As Int16
        Dim strValue, arr(), arr1() As String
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
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strCustID = Trim(Request("CustID"))
            strPOID = Trim(Request("POID"))

            strCompanyID = Trim(Request("CompanyID"))

            HelpIdField = IIf(Request("IdField") = "", "hdID", Request("IdField"))
            HelpTextfield = IIf(Request("TextField") = "", "hdText", Request("TextField"))
            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.GLogin)
            End If

            intPageSize = CommonFxn.User.UserPreferences.Item("pagesize")
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            strValue = "[ALL]~|Open~00|Approved~20|Cancel~65|Archieved~50"
            arr = strValue.Split("|")

            If Not Page.IsPostBack Then
                For intLoop = 0 To arr.Length - 1
                    arr1 = arr(intLoop).Split("~")
                    FrontObject.Add2DropDown(cboStatus, arr1(0), arr1(1))
                Next
                BtnSearchGo_ServerClick(sender, e)
            End If
            Me.Title = "Product Offer Help"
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
            Dim strQry, strSearch As String

            strQry = "" : strSearch = ""

            strStatusID = cboStatus.SelectedItem.Value

            ' -- Load Product Offer Item(s) -------------------------------

            strSearch = Trim(txtSearch.Value)
            If strOptionID = "301008000" Then
                strQry = " Select POOfDtl.pRowID,  ISNULL(POOfDtl.StyleID,'') As StyleID," & _
                            " ISNULL(POOfDtl.ColorID,'') As ColorID, ISNULL(GenC.MainDescr,'') As Color ,ISNULL(POOfDtl.StyleRefNo,'') As StyleRefNo, " & _
                            " ISNULL(POOfDtl.Particulars,'') As Particulars, ISNULL(ItemMst.ItemNo,'') As ItemNo, " & _
                            " POOfDtl.RecEnable " & _
                            " From Product_OfferDtl POOfDtl " & _
                            " Inner Join Product_OfferHdr PoOfHdr On PoOfHdr.pRowID = POOfDtl.OfferHdrID" & _
                            " Inner Join ItemMst ItemMst On ItemMst.pRowID = POOfDtl.StyleID " & _
                            " Left Join GenMst GenC On GenC.pGenRowId = POOfDtl.ColorID " & _
                            " Where 1=1 " & _
                            IIf(Trim(strCustID) <> "", "AND PoOfHdr.CustomerID = '" & Trim(strCustID) & "' ", "") & _
                            IIf(Trim(strCompanyID) <> "", "AND PoOfHdr.companyid = '" & Trim(strCompanyID) & "' ", "") & _
                            IIf(Trim(strVendorID) <> "", " And PoOfHdr.VendorID = '" & Trim(strVendorID) & "' ", "")

                If CommonFxn.User.ContactType > 0 Then strQry &= " And 1=2 "

                'If Trim(strStatusID) <> "" Then strQry &= " And PoOfHdr.Status = '" & Trim(strStatusID) & "' "

                If Trim(strProcRange) <> "" Then strQry &= " And POOfDtl.pRowID in (" & strProcRange & ") "

                If strSearch <> "" Then
                    strQry &= " And ( POOfDtl.Particulars Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or POOfDtl.StyleRefNo Like '%" & Replace(strSearch, "'", "''") & "%' " & _
                        " Or ItemMst.ItemNo Like '%" & Replace(FrontObject.PadZeros(strSearch, 2), "'", "''") & "%' " & _
                        " Or PoOfHdr.pRowID Like '%" & Replace(FrontObject.PadZeros(strSearch, 3), "'", "''") & "%' " & _
                        " ) "
                End If
                strQry &= " Order By PoOfHdr.pRowID "
            End If

            DataSet = CommonFxn.GetData(strQry)

            FillDetail = DataSet.Tables(0)

        End Function
        Public Sub FillGrid()
            Dim intLoop As Integer
            Dim strAnchorString As String

            If IsNothing(DtMaterial) Then Exit Sub

            Response.Write("<TABLE cellSpacing='0' cellPadding='2' width='100%' border='0'>")
            Response.Write("<TR>")

            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>SR No.</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Item</br>Code</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall BorderRightWhite BorderBottomWhite'>Customer</br>Reference</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall  BorderBottomWhite'>Particulars</TD>")
            Response.Write("<TD valign=middle align=center class='silver bold XXSmall  BorderBottomWhite'>Color</TD>")

            Response.Write("</TR>")

            For intLoop = 0 To DtMaterial.Rows.Count - 1
                strParam = ""
                strParam = Replace(Replace(Replace(FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("ItemNo")), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;") _
                        & "|" & DtMaterial.Rows(intLoop).Item("ItemNo") _
                        & "~" & Replace(Replace(Replace(Replace(Replace(DtMaterial.Rows(intLoop).Item("Particulars"), """", "" & Chr(251) & ""), " ", "_"), "'", "&#39;"), Chr(10), ""), Chr(13), "\n") _
                        & "~1~" & DtMaterial.Rows(intLoop).Item("pRowID") _
                        & "~" & DtMaterial.Rows(intLoop).Item("StyleRefNo")

                strAnchorString = "javascript:selectme(" & Chr(34) & DtMaterial.Rows(intLoop).Item("pRowID") _
                    & Chr(34) & "," _
                    & Chr(34) & strParam & Chr(34) & ")"

                ' SR No. 
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("pRowID"), 3) & "&nbsp;</a>")
                Response.Write("&nbsp;</TD>")

                ' Item Code
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(Trim(DtMaterial.Rows(intLoop).Item("ItemNo")), "'", "&#39;") & "&nbsp;</a>")
                Else
                    Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(FrontObject.removeZeros(DtMaterial.Rows(intLoop).Item("ItemNo"), 2), "'", "&#39;") & "&nbsp;</a>")
                End If
                Response.Write("&nbsp;</TD>")

                ' Style Ref.
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(DtMaterial.Rows(intLoop).Item("StyleRefNo"), "'", "&#39;") & "&nbsp;</a>")
                Response.Write("&nbsp;</TD>")

                ' Item Particular
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(Replace(DtMaterial.Rows(intLoop).Item("Particulars"), Chr(10), ""), Chr(13), "<br>") & "&nbsp;</a>")
                Response.Write("&nbsp;</TD>")

                ' Color 
                Response.Write("<td class='BorderRight BorderBottom' align=left valign=top>")
                Response.Write("<a class='AncHomePage' href='" & strAnchorString & "'>" & Replace(Replace(DtMaterial.Rows(intLoop).Item("Color"), Chr(10), ""), Chr(13), "<br>") & "&nbsp;</a>")
                Response.Write("&nbsp;</TD>")

                Response.Write("</TR>")

                intIncr += 1

            Next
            Response.Write("<TR><TD colspan='6'  class='silver BorderPageBottom'>&nbsp;</TD></TR>")

            Response.Write("</Table>")
        End Sub
#End Region

#Region " Server Click "
        Private Sub BtnSearchGo_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles cboStatus.SelectedIndexChanged, BtnSearchGo.ServerClick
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

            sbScript.Append("<style type='text/css'>.MultiListBox { BEHAVIOR: url (HTC/ItemMasterList.htc) }</style>" & vbNewLine)

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('PRODUCTOFFERHELP', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace