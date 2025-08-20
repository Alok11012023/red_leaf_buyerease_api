Imports System.Collections.Generic

Namespace BuyerEaseBH

    Partial Class HelpForm
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Dim objParam As HelpParameters
        Public HelpSet, ds As DataSet
        Public HelpTable As New DataTable
        Public MyParam, HelpIds As New Collection
        Public HelpCaption As New Dictionary(Of String, Object)
        Public HelpNo, strOptionID, ShowSearch, ReturnText, HelpIdField, HelpTextfield, HelpButtonOnSelction, HelpAddONReturnValue, strFabID, strFabType, _
                strHelpString, strpRowID, strMoreCriteria, strOrderType, strVal1, strVal2 As String
        Public ItemFound, intFabType, minWidth, intTotalPages, intSelectedPage, intPageSize, FieldIndex, intHelpType As Integer
        Public ShowCheckbox As Boolean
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
            Ajax.Utility.RegisterTypeForAjax(GetType(HelpForm))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            Dim dr As DataRow, HelpArr() As String, i As Integer

            objParam = Session("ParameterObject")
            ShowCheckbox = Val(Request("ShowCheckBox")) > 0
            strpRowID = IIf(Request("pRowID") Is Nothing, "", Trim(Request("pRowID")))
            HelpNo = Val(Request("HelpNo"))
            ReturnText = Request("TextAlso")
            strOrderType = Request("strOrderType")
            strVal1 = Request("strVal1")
            strVal2 = Request("strVal2")

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            '-------------For Check Box--------------
            intHelpType = Val(Request("HelpType"))
            strMoreCriteria = Trim(Replace(Request("MoreCriteria"), "'", ""))
            '------------------------------------------

            HelpIdField = IIf(Request("IdField") = "", "hdID", Request("IdField"))
            HelpTextfield = IIf(Request("TextField") = "", "hdText", Request("TextField"))
            HelpButtonOnSelction = Trim(Request("ButtonOnSelction"))
            HelpAddONReturnValue = Trim(Request("AddONReturnValue"))

            FieldIndex = IIf(Request("FieldIndex") <> "", Val(Request("FieldIndex")), -1)
            strFabID = IIf(Request("HelpFabID") <> "", Trim(Request("HelpFabID")), "")
            intFabType = IIf(Val(Request("HelpFabType")) <> 0, Val(Request("HelpFabType")), 0)
            strOptionID = Request("OptionID")
            ItemFound = 0
            InitCollection()
            'Put user code to initialize the page here
            If ItemFound = 1 Then
                MyParam = HelpIds.Item(HelpNo)
            Else
                objParam.getParameter("Help1")
            End If
            Dim strQry As String
            If HelpNo > -10 Then

                If HelpNo = 1053 Then

                    Dim strJoin As String


                    If (strOrderType = "PRO") Then
                        'strJoin = " Join VPOItemDtl VPOItmDtl On VPOItmDtl.VPOHdrID = VPOHdr.pRowID" & _
                        '" Join ChallanPODtl poDtl On poDtl.VPOItemDtlID = VPOItmDtl.pRowID ##Where##" & _
                        '" Join VPOItemProcess vpoItmPro On vpoItmPro.VPOItemDtlID = VPOItmDtl.VPOItemDtlID"
                        strJoin = "  Join VpoItemDtl vMRef on  vMref.VPoHdrId=VPOHdr.pRowID" & _
                            " Join VPOItemProcess vpoItmPro On vpoItmPro.VPOItemDtlID = vMRef.pRowID" & _
                            "  Join VPoRawMaterial VPOItmDtl on  vMref.pRowID=VPOItmDtl.VpoItemDtlId " & _
                           "   Join ChallanPODtl poDtl on poDtl.vpoInputItemDtlID =VPOItmDtl.pRowID  "
                    Else
                        strJoin = " Join VPOInputMaterialDtl VPOItmDtl On VPOItmDtl.VPOHdrID = VPOHdr.pRowID" & _
                        " Join ChallanPODtl poDtl On poDtl.VPOInputItemDtlID = VPOItmDtl.pRowID ##Where##"
                    End If
                    strJoin = Replace(strJoin, "##Where##", "And poDtl.ChallanDtlID Not In (Select chDtl.pRowID " & _
                          " From ChallanDtl chDtl " & _
                          " Join ChallanHdr chHdr On chHdr.pRowID = chDtl.ChallanHdrID And chHdr.TrxType = '" & IIf(strOrderType = "PRO", "13", "14") & "'" & _
                          " Where chDtl.pRowID = poDtl.ChallanDtlID)")
                    ' -- Load Header -----------------------------------------
                    strQry = " Select Distinct VPOHdr.pRowID As ReturnValues/*,VPOItmDtl.pRowID as VPOItemID ,VPOHdr.VPOTypeID, VPOHdr.CompanyID," & _
                        " ISNULL(gdCompany.DisplayName,'') As CompanyDescr, VPOHdr.DelvPlace, ISNULL(gdDelvPlace.MainDescr,'') As Del_Place, Convert(DateTime,Null) As TrxDt," & _
                        " Convert(DateTime,Null) As StockDt, '' As recType, '' As TrxType, chHdr.ChallanNo As ChallanRefNo, chHdr.pRowID As ChallanRefID," & _
                        " chHdr.StockDt As ChallanRefDt, VPOHdr.VendorID, '' As ChallanNo*/, ISNULL(VPOHdr.IIVPONo,'') As VPONo, VPOHdr.VPODate, VPOHdr.DelvDate " & _
                        " From VPOHdr VPOHdr" & _
                        " " & strJoin & _
                        " Join ChallanDtl chDtl On chDtl.pRowID = poDtl.ChallanDtlID" & _
                        " Left Join Assoheader gdCompany on gdCompany.pRowID = VPOHdr.CompanyID" & _
                        " Left Join GenMst gdDelvPlace On gdDelvPlace.pGenRowID = VPOHdr.DelvPlace And gdDelvPlace.GenID = '445' " & _
                        " Join ChallanHdr chHdr On chHdr.pRowID = chDtl.ChallanHdrID And chHdr.TrxType = " & IIf(strOrderType = "PRO", "23", "24") & _
                        " /*And chHdr.pRowID not in ( Select ChallanRefID From ChallanHdr Where ChallanRefID = chHdr.pRowID And TrxType = '" & IIf(strOrderType = "PRO", "13", "14") & "')*/ " & _
                        " Where VPOHdr.VPOTypeID = " & IIf(strOrderType = "PRO", "11", "31") & " And VPOHdr.VendorID = '" & Trim(strVal1) & "'" & _
                        " And " & IIf(strOrderType = "PRO", "vpoItmPro.ProcessID ", " PActivity") & " = '" & Trim(strVal2) & "' " & _
                        " And VPOHdr.Status Not In ('50','65')"

                    ' Load partially received Material also - Mohit  27 Jan'16
                    If (strOrderType = "PRO") Then
                        strQry &= " And ISNULL(vMRef.OrderQty,0) > (Select ISNULL(Sum(AcceptedQty),0) from challanPoDtl where VpoItemDtlId= vMRef.pRowID) "
                    Else
                        strQry &= " And ISNULL((Select Sum(ISNULL(Qty,0)) From VPOOutputMaterialDtl out Where out.VPOMRPRefID = VPOItmDtl.VPOMRPRefID),0) > " & _
                            " ISNULL((Select ISNULL(Sum(chPO.AcceptedQty),0) from challanPoDtl chPO Inner Join VPOOutputMaterialDtl out On out.pRowID = chPO.VPOInputItemDtlID Where out.VPOMRPRefID = VPOItmDtl.VPOMRPRefID),0)"
                    End If

                    strQry &= " Order By VPOHdr.DelvDate, VPOHdr.VPODate, VPOHdr.pRowID"

                Else
                    strQry = MyParam.Item("Query")
                    If Trim(MyParam.Item("SearchOn")) <> "" Then
                        strQry &= IIf(InStr(UCase(MyParam.Item("Query")), "WHERE") > 0, " and ", " where ")
                        strQry &= Trim(MyParam.Item("SearchOn")) '' FrontObject.FixURL(Trim(MyParam.Item("SearchOn")))
                    End If
                End If


                
                If HelpNo = 910 Then
                    strQry &= " And " & POFxn.GetUserInPOTeamCount("0," & Val(CommonFxn.Company.Company.Item("POTnAOwner")) & ",5") & " > 0 "
                End If
                Select Case CommonFxn.User.ContactType
                    Case 1              ' Customer
                        If HelpNo = 14 Or HelpNo = 209 Or HelpNo = 232 Or HelpNo = 790 Then
                            strQry &= " And AssoHeader.pRowID " & _
                                " in (Select DISTINCT VendorID From CustomerVendor cv " & _
                                "           Where cv.CustomerID = '" & CommonFxn.User.ContactID & "' And cv.VendorID = AssoHeader.pRowID) "
                        End If
                    Case 2              ' Vendor
                        If HelpNo = 12 Or HelpNo = 208 Or HelpNo = 230 Or HelpNo = 792 Then
                            strQry &= " And AssoHeader.pRowID " & _
                                " in (Select DISTINCT cv.CustomerID From CustomerVendor cv " & _
                                "           Where cv.VendorID = '" & CommonFxn.User.ContactID & "' And cv.CustomerID = AssoHeader.pRowID) "
                        End If
                    Case Else           ' Employees
                End Select

                If Trim(strMoreCriteria) <> "" Then
                    strQry = Replace(strQry, "strMoreCriteria", Replace(strMoreCriteria, "^", "'"))
                End If

                If Trim(MyParam.Item("ShowColumn")) <> "" Then
                    If HelpNo = 1053 Then

                    ElseIf HelpNo = 234 Then

                        strQry &= " Order by pRowid desc "

                    Else
                        strQry &= " Order by " & MyParam.Item("ShowColumn")
                    End If


                End If

                HelpSet = CommonFxn.GetData(strQry)
                HelpTable = HelpSet.Tables(0)
            Else
                HelpTable.Columns.Add("HelpDescr")
                HelpTable.Columns.Add("ReturnValues")
                HelpArr = Split(strHelpString, ",")
                For i = 0 To HelpArr.Length - 1
                    dr = HelpTable.NewRow()
                    dr.Item("HelpDescr") = HelpArr(i)
                    dr.Item("ReturnValues") = i + 1
                    HelpTable.Rows.Add(dr)
                Next
            End If

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(HelpTable.Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------

            If Not Page.IsPostBack Then   'Or Request("txtSearch") <> ""
                BtnSearchGo_ServerClick(sender, e)
            End If

            Me.Title = Trim(MyParam.Item("Caption"))
        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub BtnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
        End Sub

        Private Sub InitCollection()
            Dim ds As DataSet, dt As DataTable, intLoop As Integer
            Dim PrmSelectionType As String, PrmCaption As String, PrmQuery As String
            Dim PrmShowColumn As String, PrmLinkon As String, PrmSearchOn, sVal As String, PrmForceOnChangeEvent As Int16
            Dim srchflds() As String
            PrmForceOnChangeEvent = 0
            ds = CommonFxn.GetData("Select * from helpsubsystem where HelpId=" & HelpNo)
            dt = ds.Tables(0)

            PrmSelectionType = Request("SelectionType")
            PrmForceOnChangeEvent = Val(Request("ForceOnChange"))
            PrmCaption = Request("Caption")
            PrmQuery = Request("Query")
            PrmShowColumn = Request("ShowColumn")
            PrmLinkon = Request("Linkon")
            PrmSearchOn = IIf(Trim(Request("SearchOn")) = "", "", FrontObject.FixURL(Trim(Request("SearchOn"))) & " ")
            PrmSearchOn &= IIf(Trim(Request("SearchOn")) = "" Or Trim(Request("txtSearch")) = "", "", " and ")
            ''        PrmSearchOn &= IIf(Trim(Request("txtSearch")) = "", "", " Replace(" & dt.Rows(0).Item("SearchCol") & ",' ','') like '" & Replace(Replace(Trim(Request("txtSearch")), "'", "''"), " ", "") & "%' ")
            If Trim(Request("txtSearch")) <> "" Then
                srchflds = dt.Rows(0).Item("SearchCol").Split(",")
                PrmSearchOn &= "("
                For intLoop = 0 To srchflds.Length - 1
                    PrmSearchOn &= " Replace(" & srchflds(intLoop) & ",' ','') like '%" & Replace(Replace(Trim(Request("txtSearch")), "'", "''"), " ", "") & "%' " & IIf(intLoop = srchflds.Length - 1, "", " or ")
                Next
                PrmSearchOn &= ")"
            End If

            ShowSearch = Trim(dt.Rows(0).Item("SearchCol"))
            strHelpString = Trim(dt.Rows(0).Item("HelpString"))
            BuildCaptionConfig()
            For intLoop = 0 To dt.Rows.Count - 1
                Dim xcol As New Collection
                If dt.Rows(intLoop).Item("HelpId") <> HelpNo Then
                    xcol.Add(Trim(dt.Rows(intLoop).Item("SelectionType")), "SelectionType")
                    sVal = SetCaption(Trim(dt.Rows(intLoop).Item("Caption")))
                    xcol.Add(Trim(sVal), "Caption")
                    xcol.Add(Trim(dt.Rows(intLoop).Item("Query")), "Query")
                    xcol.Add(Trim(dt.Rows(intLoop).Item("ShowColumn")), "ShowColumn")
                    xcol.Add(Trim(dt.Rows(intLoop).Item("Linkon")), "Linkon")
                    xcol.Add(Trim(dt.Rows(intLoop).Item("SearchOn")), "SearchOn")
                    xcol.Add(PrmForceOnChangeEvent, "ForceOnChange")
                    HelpIds.Add(xcol, dt.Rows(intLoop).Item("HelpId"))
                Else
                    ItemFound = 1
                    xcol.Add(Trim(IIf(PrmSelectionType = "", dt.Rows(intLoop).Item("SelectionType"), PrmSelectionType)), "SelectionType")

                    sVal = SetCaption(Trim(IIf(PrmCaption = "", dt.Rows(intLoop).Item("Caption"), PrmCaption)))
                    xcol.Add(Trim(sVal), "Caption")
                    xcol.Add(Trim(IIf(PrmQuery = "", dt.Rows(intLoop).Item("Query"), PrmQuery)), "Query")
                    xcol.Add(Trim(IIf(PrmShowColumn = "", dt.Rows(intLoop).Item("ShowColumn"), PrmShowColumn)), "ShowColumn")
                    xcol.Add(Trim(IIf(PrmLinkon = "", dt.Rows(intLoop).Item("Linkon"), PrmLinkon)), "Linkon")
                    xcol.Add(Trim(IIf(PrmSearchOn = "", dt.Rows(intLoop).Item("SearchOn"), PrmSearchOn)), "SearchOn")
                    xcol.Add(PrmForceOnChangeEvent, "ForceOnChange")
                    HelpIds.Add(xcol, dt.Rows(intLoop).Item("HelpId"))
                End If
            Next
        End Sub

        'Private Sub FillPageCombo()
        '    Dim intCount, intPage, intLoop, intPageNo As Integer
        '    Dim strValue As String, strText As String


        '    cboPage.Items.Clear()
        '    intPageNo = -1 : intCount = 0 : intPage = 0 : strValue = "" : strText = ""
        '    For intLoop = 0 To HelpTable.Rows.Count - 1
        '        If intCount = 0 Then
        '            strText = (intPage + 1) & " [ " & HelpTable.Rows(intLoop).Item(Trim(colshow(0))) & " - "
        '            strValue = HelpTable.Rows(intLoop).Item(Trim(colshow(0))) & " - "
        '        End If
        '        If HelpTable.Rows(intLoop).Item("returnvalues") = strpRowID Then
        '            intPageNo = intPage
        '        End If

        '        If intCount = intPageSize - 1 Then
        '            Dim litem As New ListItem
        '            litem.Text = strText & HelpTable.Rows(intLoop).Item(Trim(colshow(0))) & " ]"
        '            litem.Value = strValue & HelpTable.Rows(intLoop).Item(Trim(colshow(0)))
        '            cboPage.Items.Add(litem)
        '            intPage = intPage + 1
        '            intCount = 0
        '        Else
        '            intCount = intCount + 1
        '        End If

        '    Next

        '    If intCount > 0 Then
        '        Dim litem As New ListItem
        '        litem.Text = strText & HelpTable.Rows(intLoop - 1).Item(Trim(colshow(0))) & " ]"
        '        litem.Value = strValue & HelpTable.Rows(intLoop - 1).Item(Trim(colshow(0)))
        '        cboPage.Items.Add(litem)
        '    End If

        '    cboPage.Visible = cboPage.Items.Count > 1
        '    ButtIncr.Visible = cboPage.Items.Count > 1 And cboPage.SelectedIndex < cboPage.Items.Count - 1
        '    ButtDecr.Visible = cboPage.Items.Count > 1 And cboPage.SelectedIndex > 0
        '    ButtLookup.Visible = cboPage.Items.Count > 1
        '    If cboPage.Visible Then
        '        minWidth = 600
        '    End If

        '    If intPageNo >= 0 Then
        '        cboPage.SelectedIndex = intPageNo
        '    End If
        'End Sub

        'Private Sub ButtDecr_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtDecr.ServerClick
        '    If cboPage.SelectedIndex > 0 Then
        '        cboPage.SelectedIndex = cboPage.SelectedIndex - 1
        '    End If
        '    ButtLookup_ServerClick(sender, e)
        'End Sub

        'Private Sub ButtIncr_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtIncr.ServerClick
        '    If cboPage.SelectedIndex < cboPage.Items.Count - 1 Then
        '        cboPage.SelectedIndex = cboPage.SelectedIndex + 1
        '    End If
        '    ButtLookup_ServerClick(sender, e)
        'End Sub

        'Private Sub ButtLookup_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtLookup.ServerClick
        '    ButtDecr.Visible = cboPage.SelectedIndex > 0
        '    ButtIncr.Visible = cboPage.SelectedIndex < cboPage.Items.Count - 1
        'End Sub

        Private Sub BuildCaptionConfig()
            If Trim(strHelpString) = "" Then Exit Sub
            Dim sVal, arr(), arrVal() As String
            Dim iLoop As Integer
            arr = Split(strHelpString, ")HC(")
            If Trim(arr(0)) = "" Then Exit Sub

            For iLoop = 0 To arr.Length - 1
                If Trim(arr(iLoop)) = "" Then Continue For
                arrVal = Split(arr(iLoop), "|")
                If arrVal.Length < 2 OrElse Trim(arrVal(0)) = "" OrElse Trim(arrVal(1)) = "" Then Continue For
                sVal = Replace(CommonFxn.CodeGenerationLogic.GetFieldCaption(Trim(arrVal(1))), "'", "&#39;")
                If Trim(sVal) = "" Then sVal = Trim(arrVal(0))
                HelpCaption.Add(Trim(arrVal(0)), sVal)
            Next
        End Sub

        Public Function SetCaption(ByVal sVal As String) As String
            If IsNothing(HelpCaption) OrElse HelpCaption.Count < 1 OrElse Trim(sVal) = "" Then Return Trim(sVal)
            For Each item As KeyValuePair(Of String, Object) In HelpCaption
                sVal = Replace(sVal, item.Key, item.Value)
            Next
            Return sVal
        End Function

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.HelpForm,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('HELPFORM', HelpForm, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Page Load -------------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            'If HelpTable.Rows.Count = 1 Then
            '    sbScript.Append(" selectme('" & Replace(Replace(Replace(Replace(HelpTable.Rows(0).Item(MyParam.Item("Linkon")), " ", "_"), "'", "\'"), Chr(9), ""), Chr(13), "") & "','" & Replace(Replace(HelpTable.Rows(0).Item("ReturnValues"), " ", "_"), "'", "\'") & "');")
            'End If

            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(600, 400, true); " & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
