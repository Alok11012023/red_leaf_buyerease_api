Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class QualityDefTypeNav
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public Dataset As New DataSet
        Public DtQuality As DataTable

        Public strOptionID, strQDRowID, strRemoveStatus, strParamString, strParamText, arrParamString(), strValue, strVal1 As String
        Public intDtFormat, intLoadUserSelection, intLoop As Integer
        Public intPageSize, intSelectedPage, intTotalPages As Integer
        Public blnDelRight, blnEnableRight, blnDisableRight As Boolean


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

            strOptionID = Request("OptionID")
            strParamString = Trim(Request("ParamInfo"))     ' Advance Search

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            strQDRowID = Trim(Request("hdQDRowID"))

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ------------------------------------------------------------------

            ' -- Advance Search String -----------------------------------------
            If intLoadUserSelection > 0 Then strParamString = FrontObject.LoadUserSelection("Q10", strParamText)
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)
            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' --------------------------------------------------------------
            If Not Page.IsPostBack Then
                FillDefectType()
                btnSearchGo_ServerClick(sender, e)
            End If

            BuildMenu()

            FillDefects()

            If CommonFxn.User.ContactType < 1 Then
                blnDelRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")
                blnEnableRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "026")
                blnDisableRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "027")
            End If

            'ButtDisable.Attributes.Add("onclick", "return CheckQDSelection('Are you sure to DISABLE the selected Quality Defects(s)?')")
            'ButtEnable.Attributes.Add("onclick", "return CheckQDSelection('Are you sure to ENABLE the selected Quality Defects(s)?')")
            'ButtRemove.Attributes.Add("onclick", "return CheckQDSelection('Are you sure to DELETE the selected Quality Defects(s)?')")

            Me.Title = "Quality Checklist & Defects"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick
            intSelectedPage = 0
        End Sub
        Private Sub FillDefectType()
            FrontObject.FillDropDown(ddlDefectRule, "Batch Wise~1")
            ddlDefectRule.Visible = False
            Exit Sub

            Dim strQry, strVal As String
            Dim intDt As Integer
            intDt = 0
            strQry = "" : strVal = ""
            If Val(CommonFxn.SystemValues.Item("Version")) < 3 Then
                FrontObject.FillDropDown(ddlDefectRule, "Piece Wise~0")
                ddlDefectRule.Visible = False
                Exit Sub
            End If
            ' Fill the System Level Defect Type in Combo Ashish
            intDt = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~51~11"))
            strVal = IIf(intDt > 0, "Batch Wise~1", "Piece Wise~0")
            '-----------------------------------------------------

            ' Fill User level Defect type  in Combo Ashish
            strQry = " Select Distinct DefectListType " & _
                " From QRFeedBackHdr  " & _
                " Where DefectListType " & IIf(intDt > 0, " = 0", " > 0") & " "
            Dataset = CommonFxn.GetData(strQry)

            If Dataset.Tables(0).Rows.Count > 0 Then
                strVal &= "|" & IIf(intDt > 0, "Piece Wise~0", "Batch Wise~1")
            End If
            '----------------------------------------------------

            FrontObject.FillDropDown(ddlDefectRule, strVal)
            FrontObject.FindDropDown(ddlDefectRule, intDt)
            ddlDefectRule.Visible = ddlDefectRule.Items.Count > 1
        End Sub

#Region " Fill Data "
        Public Sub FillDefects()
            If ddlDefectRule.SelectedValue = 0 Then
                DtQuality = FillDetailForPieces()
            Else
                DtQuality = FillDetailForBatchWise()
            End If
        End Sub
        Private Function FillDetailForPieces() As DataTable
            Dim strQry, strSearch As String

            strSearch = Trim(txtSearch.Value)

            strQry = "Select QD.pRowID, IsNull(genProd.MainDescr,'') As ProdDescr, " & _
                 " IsNull(Asso.DisplayName,'[Any Customer]') As DisplayName, " & _
                 " QD.recDirty, QD.recEnable " & _
                 " From QualityDefectHdr QD " & _
                 " Left join GenMst genProd On genProd.pGenRowID= QD.ProdID " & _
                 " Left join GenMst GenProdSubCatg On GenProdSubCatg.pGenRowID = GenProd.chrVal3 " & _
                 " Left join GenMst GenProdCatg On GenProdCatg.pGenRowID = GenProdSubCatg.chrVal1 " & _
                 " Left outer join AssoHeader Asso On Asso.pRowID= QD.CustID And Asso.AssociateTypeID = '01' " & _
                 " Where 1 = 1 "

            If CommonFxn.User.ContactType = 1 Then
                strQry &= " And (QD.CustID is null or ISNULL(QD.CustID,'') = '" & CommonFxn.User.ContactID & "') "
            ElseIf CommonFxn.User.ContactType = 2 Then
                strQry &= " And (QD.CustID is null) "
            End If

            If strSearch <> "" Then
                strQry &= " And (genProd.Maindescr like '%" & Replace(strSearch, "'", "''") & "%' " & _
                          " or GenProdSubCatg.Maindescr like '%" & Replace(strSearch, "'", "''") & "%'  " & _
                          " or GenProdCatg.Maindescr like '%" & Replace(strSearch, "'", "''") & "%'  " & _
                          " or Asso.DisplayName like '%" & Replace(strSearch, "'", "''") & "%') "
            End If

            ' ========== Advance Search =============================================================================
            ' --  Status ----------------------------------------
            Select Case Val(arrParamString(21))
                Case 1                  ' 1 - Enable
                    strQry &= " And QD.recenable=1 "
                Case 2                  ' 2 - Disable
                    strQry &= " And QD.recenable=0 "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' Product Category
            If Trim(arrParamString(81)) <> "" Then strQry &= " And " & _
            " GenProdCatg.pGenRowID " & IIf(InStr(Trim(LCase(arrParamString(81))), "null") > 0, " is null ", "in(" & Trim(arrParamString(81)) & ") ") & " "

            ' Product Sub Category
            If Trim(arrParamString(82)) <> "" Then strQry &= " And " & _
                " GenProdSubCatg.pGenRowID " & IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ") ") & "  "

            ' Product
            If Trim(arrParamString(83)) <> "" Then strQry &= " And " & _
                " genProd.pGenRowID " & IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ") ") & "  "
            ' =======================================================================================================
            strQry = strQry & " Order by ProdDescr, DisplayName "

            Dataset = CommonFxn.GetData(strQry)
            FillDetailForPieces = Dataset.Tables(0)

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
            ' --------------------------------------------------------

        End Function
        Private Function FillDetailForBatchWise() As DataTable
            Dim strQry, strValue, strSearch, arr() As String

            strSearch = Trim(txtSearch.Value)

            strQry = "Select DM.pRowID,  DM.Code as Code, DM.DefectName, " & _
                 "     DM.InspectionStage, [dbo].[GetDefectCheckList_InspectionStage_String](DM.InspectionStage) As InspectionStageString, " & _
                 "     ISNULL(DM.DCLTypeID,'') As DCLTypeID, ISNULL(gdDCLType.MainDescr,'[General]') As DCLTypeDs, " & _
                 "     DM.chkCritical, DM.chkMajor, DM.chkMinor, DM.recEnable " & _
                 " From DefectMaster DM " & _
                 " LEFT JOIN GenMst gdDCLType on gdDCLType.pGenRowID = DM.DCLTypeID " & _
                 " Where 1 = 1 "

            '----Quick Search-------------------------
            If strSearch <> "" Then
                strQry &= " And (" _
                    & "     DM.DefectName like '%" & Replace(strSearch, "'", "''") & "%' " _
                    & "     Or DM.Code like '%" & Replace(strSearch, "'", "''") & "%' " _
                    & "     Or ISNULL(gdDCLType.MainDescr,'[General]') like '%" & Replace(strSearch, "'", "''") & "%' " _
                    & " ) "
            End If
            '---------------------------------------

            ' ========== Advance Search =============================================================================
            ' --  Is Enable ------------------------------------------
            If Val(arrParamString(21)) > 0 Then strQry &= " And DM.recEnable = " & (Val(arrParamString(21)) - 1) & " "
            ' -- End - Is Enable -------------------------------------

            ' --  Inspection Stage -----------------------------------
            If Trim(arrParamString(25)) <> "" And Val(Trim(arrParamString(25)).Split("@SYS").Length) Then
                arr = Split(Trim(arrParamString(25)), "@SYS")
                If arr.Length > 0 And Val(arr(1)) > 0 Then
                    strQry &= " And  (CONVERT(BIGINT,Substring(DM.InspectionStage,1,12)) < 1 OR CONVERT(BIGINT,Substring(DM.InspectionStage," & Val(arr(1)) & ",1)) > 0) "
                End If
            End If
            ' -- End - Inspection Stage ------------------------------

            ' --  Defect Type ----------------------------------------
            Select Case Val(arrParamString(26))
                Case 1                  ' 1 - Is Critical
                    strQry &= " And DM.chkCritical > 0 "
                Case 2                  ' 2 - Is Major
                    strQry &= " And DM.chkMajor > 0 "
                Case 3                  ' 3 - Is Minor
                    strQry &= " And DM.chkMinor > 0 "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Defect Type -----------------------------------

            ' Product CategoryF
            strQry &= FrontObject.GetMultiSelectionHelp("DAM.CategoryID", Trim(arrParamString(81)), " DM.pRowID in (Select DefectID From DefectApplicableMatrix DAM " & _
                        " Where 1=1 ##WHERE## ) ")

            ' Product Sub Category
            If Trim(arrParamString(82)) <> "" Then
                'strValue = IIf(InStr(Trim(LCase(arrParamString(82))), "null") > 0, " is null ", "in(" & Trim(arrParamString(82)) & ") ")
                strQry &= " And DM.pRowID in ( "
                strQry &= " Select DAM.DefectID From DefectApplicableMatrix DAM " & _
                    " Where DM.pRowID = DAM.DefectID " & FrontObject.GetMultiSelectionHelp("DAM.SubCategoryID", Trim(arrParamString(82))) & " "
                strQry &= " UNION Select DefectID From DefectApplicableMatrix DAM " & _
                                " Inner Join GenMst gdSubCatg on gdSubCatg.chrVal1 = DAM.CategoryID " & _
                                " Where DM.pRowID = DAM.DefectID And DAM.CategoryID is not null And DAM.SubCategoryID is null " & _
                                 FrontObject.GetMultiSelectionHelp("gdSubCatg.pGenRowID", Trim(arrParamString(82))) & "  "
                strQry &= "  ) "
            End If

            ' Product
            If Trim(arrParamString(83)) <> "" Then
                'strValue = IIf(InStr(Trim(LCase(arrParamString(83))), "null") > 0, " is null ", "in(" & Trim(arrParamString(83)) & ") ")
                strQry &= " And DM.pRowID in ( "
                strQry &= " Select DAM.DefectID From DefectApplicableMatrix DAM " & _
                    " Where DM.pRowID = DAM.DefectID " & FrontObject.GetMultiSelectionHelp("DAM.ProductID", Trim(arrParamString(83))) & " "
                strQry &= " UNION Select DefectID From DefectApplicableMatrix DAM " & _
                                " Inner Join GenMst gdProd on gdProd.chrVal3 = DAM.SubCategoryID " & _
                                " Where DM.pRowID = DAM.DefectID And DAM.SubCategoryID is not null And DAM.ProductID is null " & _
                                FrontObject.GetMultiSelectionHelp("gdProd.pGenRowID ", Trim(arrParamString(83))) & "  "
                strQry &= " UNION Select DefectID From DefectApplicableMatrix DAM " & _
                                " Inner Join GenMst gdSubCatg on gdSubCatg.chrVal1 = DAM.CategoryID " & _
                                " Inner Join GenMst gdProd on gdProd.chrVal3 = gdSubCatg.pGenRowID " & _
                                " Where DM.pRowID = DAM.DefectID And DAM.CategoryID is not null And DAM.SubCategoryID is null " & _
                               FrontObject.GetMultiSelectionHelp("gdProd.pGenRowID ", Trim(arrParamString(83))) & "  "
                strQry &= "  ) "
            End If

            strQry &= FrontObject.GetMultiSelectionHelp("DM.DCLTypeID", Trim(arrParamString(84)))
            ' =======================================================================================================

            strQry = strQry & " Order by DM.Code,DefectName "

            Dataset = CommonFxn.GetData(strQry)
            FillDetailForBatchWise = Dataset.Tables(0)

            ' --- Compute Total Number of Pages ----------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' --------------------------------------------------------
            ' --------------------------------------------------------

        End Function
#End Region

#Region " Display Data "
        Public Sub FillGrid()
            If ddlDefectRule.SelectedValue = 0 Then
                FillGridForPieceWise()
            Else
                FillGridForBatchWise()
            End If

        End Sub
        Public Sub FillGridForPieceWise()
            Dim intIncr, intEnable, intDisable, intLoop, iCheckbox As Integer
            Dim strAnchorString As String
            iCheckbox = 0
            If Not IsNothing(DtQuality) Then


                ''  Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

                ''-------------Heading -------------------------------------
                Response.Write("<tr height='5'>")
                Response.Write("<td width='49%' class='silver BorderLeftWhite questext2 Bold XXSmall'>Product</td>")
                Response.Write("<td width='49%' class='silver BorderLeftWhite questext2 Bold XXSmall'>Customer</td>")
                If blnEnableRight Or blnDisableRight Or blnDelRight Then
                    Response.Write("<td width='2%' valign=middle align=center class='silver BorderLeftWhite questext2 Bold XXSmall'>Select")
                    If DtQuality.Rows.Count > 1 Then
                        Response.Write("<br /><input type='checkbox' id='chkSelectAll' name='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
                    End If
                    Response.Write("</td>")
                End If
                Response.Write("</tr>")

                intIncr = 0 : intDisable = 0 : intEnable = 0
                Dim intStartRow As Integer
                intStartRow = (intSelectedPage * intPageSize)

                For intLoop = intStartRow To DtQuality.Rows.Count - 1
                    If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                    'strAnchorString = "javascript:OpenForm(2," & Chr(34) & DtQuality.Rows(intLoop).Item("pRowID") & Chr(34) & ")"
                    strAnchorString = "javascript:OpenFormParamEx(" & Chr(34) & "QualityDefTypeBatchWise.aspx" & Chr(34) & "," & Chr(34) & "&OptionID=" & strOptionID & "&intmode=2&pRowID=" & DtQuality.Rows(intLoop).Item("pRowID") & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ");"
                    Response.Write("<tr>")
                    Response.Write("<td class='BorderLeft BorderBottom' align=left valign=top><a class='AncHomePage' " & IIf(DtQuality.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & Trim(DtQuality.Rows(intLoop).Item("ProdDescr")) & "</A>&nbsp;</td>")
                    Response.Write("<td class='BorderLeft BorderBottom' align=left valign=top><a class='AncHomePage' href='" & strAnchorString & "'>" & Trim(DtQuality.Rows(intLoop).Item("DisplayName")) & "</A>&nbsp;</td>")
                    If blnEnableRight Or blnDisableRight Or blnDelRight Then
                        Response.Write("<td valign=top align=center class='BorderLeft BorderRight BorderTop BorderBottom'>")
                        Response.Write("&nbsp;<input type=checkbox id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & DtQuality.Rows(intLoop).Item("pRowID") & "|" & Replace(Trim(DtQuality.Rows(intLoop).Item("ProdDescr")), "'", "&#39;") & " - " & Replace(Trim(DtQuality.Rows(intLoop).Item("DisplayName")), "'", "&#39;") & "' />")
                        iCheckbox += 1

                        Response.Write("</td>")
                    End If
                    Response.Write("</tr>")
                    intIncr += 1
                    If DtQuality.Rows(intLoop).Item("recEnable") = 1 Then intEnable += 1
                    If DtQuality.Rows(intLoop).Item("recEnable") <> 1 Then intDisable += 1
                    If intIncr = intPageSize Then Exit For
                Next
            End If
            'ButtEnable.Visible = blnEnableRight And intDisable > 0 And DtQuality.Rows.Count > 0
            'ButtDisable.Visible = blnDisableRight And intEnable > 0 And DtQuality.Rows.Count > 0
            'ButtRemove.Visible = blnDelRight And intIncr > 0 And DtQuality.Rows.Count > 0
            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='16' align='right' valign='middle' class='BorderTopSilver questext2'>")
            If blnEnableRight And intDisable > 0 Then
                Response.Write("<input type='button' id='btnEnableJS' name='btnEnableJS' value='Enable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(2,'Enable','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDisableRight And intEnable > 0 Then
                Response.Write("<input type='button' id='btnDisableJS' name='btnDisableJS' value='Disable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(1,'Disable','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDelRight And intIncr > 0 Then
                Response.Write("<input type='button' id='btnRemoveJS' name='btnRemoveJS' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------
        End Sub
        Public Sub FillGridForBatchWise()
            Dim strValue As String
            'ButtEnable.Visible = False
            'ButtDisable.Visible = False
            'ButtRemove.Visible = False

            If IsNothing(DtQuality) Then Exit Sub

            Dim intIncr, intEnable, intDisable, intLoop, iCheckbox As Integer
            Dim strAnchorString As String

            iCheckbox = 0
            ''-------------Heading -------------------------------------
            Response.Write("<tr height='5'>")
            Response.Write("<td width='2%' align='Center' class='silver questext2 Bold XXSmall'>Code</td>")
            Response.Write("<td width='38%' align='Center' class='silver BorderLeftWhite questext2 Bold XXSmall'>Particulars</td>")
            Response.Write("<td width='12%' align='Center' class='silver BorderLeftWhite questext2 Bold XXSmall'>Group</td>")
            Response.Write("<td width='24%' align='Center' class='silver BorderLeftWhite questext2 Bold XXSmall'>Inspection<br />Stage</td>")
            Response.Write("<td width='24%' align='Center' class='silver BorderLeftWhite questext2 Bold XXSmall'>Defect Type</td>")
            If mnuAdd.DisplayVisible Or blnEnableRight Or blnDisableRight Or blnDelRight Then
                Response.Write("<td width='2%' valign=middle align=center class='silver BorderLeftWhite questext2 Bold XXSmall'>Select")
                If DtQuality.Rows.Count > 1 Then
                    Response.Write("<br /><input type='checkbox' id='chkSelectAll' name='chkSelectAll' value='1' onclick=SetArrayNValueByID('chkSelect','chk',this.checked,'hdCheckBoxCount',true) />")
                End If
                Response.Write("</td>")
            End If
            Response.Write("</tr>")

            intIncr = 0 : intDisable = 0 : intEnable = 0
            Dim intStartRow As Integer
            intStartRow = (intSelectedPage * intPageSize)

            For intLoop = intStartRow To DtQuality.Rows.Count - 1
                If intLoop >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                'strAnchorString = "javascript:OpenForm(2," & Chr(34) & DtQuality.Rows(intLoop).Item("pRowID") & Chr(34) & ")"
                strAnchorString = "javascript:OpenFormParamEx(" & Chr(34) & "QualityDefTypeBatchWise.aspx" & Chr(34) & "," & Chr(34) & "&OptionID=" & strOptionID & "&intmode=2&pRowID=" & DtQuality.Rows(intLoop).Item("pRowID") & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & "," & Chr(34) & "" & Chr(34) & ");"

                Response.Write("<tr>")

                'Defect Code
                Response.Write("<td nowrap class='BorderLeft BorderBottom' align=left valign=top><a class='questions' " & IIf(DtQuality.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & Trim(DtQuality.Rows(intLoop).Item("Code")) & "</a>&nbsp;</td>")

                'Defect Name
                Response.Write("<td class='BorderLeft BorderBottom' align=left valign=top><a class='questions' " & IIf(DtQuality.Rows(intLoop).Item("recEnable") = 1, "", "style='TEXT-DECORATION: line-through'") & " href='" & strAnchorString & "'>" & Trim(DtQuality.Rows(intLoop).Item("DefectName")) & "</a>&nbsp;</td>")

                ' Defect Group
                Response.Write("<td class='BorderLeft BorderBottom' align=left valign=top><a class='questions' href='" & strAnchorString & "'>" & Trim(DtQuality.Rows(intLoop).Item("DCLTypeDs")) & "</a>&nbsp;</td>")

                ' Inspection Stage
                strValue = Trim(DtQuality.Rows(intLoop).Item("InspectionStageString"))
                Response.Write("<td class='BorderLeft BorderBottom' align=left valign=top><a class='questions' href='" & strAnchorString & "'>" & IIf(Trim(strValue) <> "", Trim(strValue), "[Any Stage]") & "</a>&nbsp;</td>")

                ' Defect Type
                strValue = ""
                If Val(DtQuality.Rows(intLoop).Item("chkCritical")) = 1 Then strValue &= "Crtical"
                If Val(DtQuality.Rows(intLoop).Item("chkMajor")) = 1 Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Major"
                If Val(DtQuality.Rows(intLoop).Item("chkMinor")) = 1 Then strValue &= IIf(Trim(strValue) = "", "", ", ") & "Minor"
                Response.Write("<td class='BorderLeft BorderBottom' align=left valign=top><a class='questions' href='" & strAnchorString & "'>" & Trim(strValue) & "</a>&nbsp;</td>")

                'CheckBox
                If mnuAdd.DisplayVisible Or blnEnableRight Or blnDisableRight Or blnDelRight Then
                    Response.Write("<td valign=top align=center class='BorderLeft BorderRight BorderTop BorderBottom'>")
                    Response.Write("&nbsp;<input type='checkbox' id='chkSelect_" & iCheckbox & "' name='chkSelect_" & iCheckbox & "' value='" & DtQuality.Rows(intLoop).Item("pRowID") & "|" & Replace(IIf(Trim(DtQuality.Rows(intLoop).Item("Code")) <> "", Trim(DtQuality.Rows(intLoop).Item("Code")), Trim(DtQuality.Rows(intLoop).Item("DefectName"))), "'", "&#39;") & "'>")
                    iCheckbox += 1
                    Response.Write("</td>")
                End If
                Response.Write("</tr>")

                intIncr += 1
                If DtQuality.Rows(intLoop).Item("recEnable") = 1 Then intEnable += 1
                If DtQuality.Rows(intLoop).Item("recEnable") <> 1 Then intDisable += 1
                If intIncr = intPageSize Then Exit For
            Next

            'ButtEnable.Visible = blnEnableRight And intDisable > 0 'And DtQuality.Rows.Count > 0
            'ButtDisable.Visible = blnDisableRight And intEnable > 0 'And DtQuality.Rows.Count > 0
            'ButtRemove.Visible = blnDelRight And intIncr > 0 'And DtQuality.Rows.Count > 0

            ' ---------------- Footer ------------------------------------------------------------------
            Response.Write("<tr>")
            Response.Write("<td nowrap colspan='16' align='right' valign='middle' class='BorderTopSilver questext2'>")
            If blnEnableRight And intDisable > 0 Then
                Response.Write("<input type='button' id='btnEnableJS' name='btnEnableJS' value='Enable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(2,'Enable','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDisableRight And intEnable > 0 Then
                Response.Write("<input type='button' id='btnDisableJS' name='btnDisableJS' value='Disable' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(1,'Disable','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            If blnDelRight And intIncr > 0 Then
                Response.Write("<input type='button' id='btnRemoveJS' name='btnRemoveJS' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick=" & Chr(34) & "javascript:BulkAction(7,'Delete','" & btnBulkUpdate.ClientID & "')" & Chr(34) & "; />&nbsp;")
            End If
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & iCheckbox & "' />")
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            ' ------------------------------------------------------------------------------------------



        End Sub
        Private Sub BuildMenu()

            '------Set Menu Visibily and Contnet
            If ddlDefectRule.SelectedValue = 0 Then
                mnuAdd.DisplayVisible = False
            Else

                mnuAdd.DisplayVisible = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
                If Not mnuAdd.DisplayVisible Then Exit Sub

                ' --- Build Menu ---------------------------------
                'mnuAddc1.Width = 2
                mnuAdd.Items.Clear()
                Dim c1MenuItem As New C1MenuItem
                c1MenuItem = FrontObject.CreateC1MenuItem(0, "Apply To", "")
                mnuAdd.Items.Add(c1MenuItem)
                FrontObject.CreateChildC1MenuItem(c1MenuItem, "015", "Product Category", "javascript:ApplyProduct2DefectPointHelp(951)")
                FrontObject.CreateChildC1MenuItem(c1MenuItem, "010", "Product Sub-category", "javascript:ApplyProduct2DefectPointHelp(952)")
                FrontObject.CreateChildC1MenuItem(c1MenuItem, "035", "Product ", "javascript:ApplyProduct2DefectPointHelp(953)")
                mnuAdd.ClickToOpen = CBool(CommonFxn.User.ScreenType)
            End If
            ' -----------------------------------------------
        End Sub
#End Region

#Region " Delete, Disable, Enable "
        'Private Sub ButtDisable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtDisable.ServerClick
        '    DelEnableDisable(0)
        '    FillDefects()

        'End Sub
        'Private Sub ButtEnable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtEnable.ServerClick
        '    DelEnableDisable(1)
        '    FillDefects()
        'End Sub
        'Private Sub DelEnableDisable(ByVal intRecEnable As Int16)
        'Dim StrQry, arrCheck(), arrChk() As String
        'Dim intLoop, intCanDelete As Int16

        'arrCheck = Request.Form.GetValues("chkRemAdd")
        'If IsNothing(arrCheck) Then Exit Sub
        'For intLoop = 0 To UBound(arrCheck)
        '    arrChk = Split(arrCheck(intLoop), "|")
        '    If arrChk.Length < 2 Then ReDim Preserve arrChk(1)
        '    intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")

        '    If ddlDefectRule.SelectedValue = 0 Then
        '        If intCanDelete >= 0 Then
        '            StrQry = "Update QualityDefectHdr set recEnable = " & intRecEnable & " " & _
        '                    " where pRowID = '" & arrChk(0) & "' "
        '            intCanDelete = CommonFxn.ExecuteQuery(StrQry)
        '        End If
        '    Else
        '        If intCanDelete >= 0 Then
        '            StrQry = "Update DefectMaster set recEnable = " & intRecEnable & " " & _
        '                    " where pRowID = '" & arrChk(0) & "' "
        '            intCanDelete = CommonFxn.ExecuteQuery(StrQry)
        '        End If
        '    End If

        '    If intCanDelete >= 0 Then
        '        SetRemoveStatus(1, arrChk(1))
        '        CommonFxn.ExecuteQuery("Commit Tran")
        '    Else
        '        SetRemoveStatus(0, arrChk(1))
        '        CommonFxn.ExecuteQuery("Rollback Tran")
        '    End If
        'Next
        'End Sub
        'Private Sub RemovePieceWise()
        'Dim StrQry, arrCheck(), arrChk() As String
        'Dim intLoop As Int16, intCanDelete As Int16

        'arrCheck = Request.Form.GetValues("chkRemAdd")
        'For intLoop = 0 To UBound(arrCheck)
        '    arrChk = Split(arrCheck(intLoop), "|")
        '    If arrChk.Length < 2 Then ReDim Preserve arrChk(1)
        '    intCanDelete = IIf(CommonFxn.CheckForeignKey("QUALITYDEFECTHDR", strQDRowID, arrChk(0)), -1, 0)

        '    If intCanDelete < 0 Then
        '        SetRemoveStatus(0, arrChk(1))
        '    Else
        '        intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")
        '        If intCanDelete >= 0 Then
        '            StrQry = "Delete From QualityDefectDtl Where QDHdrID = '" & Trim(arrChk(0)) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(StrQry, strQDRowID, "Deletion", "QualityDefectDtl")
        '            StrQry = "Delete From QualityDefectHdr where pRowID = '" & arrChk(0) & "'"
        '            intCanDelete = CommonFxn.ExecuteQuery(StrQry, strQDRowID, "Deletion", "QualityDefectHdr")
        '        End If
        '        If intCanDelete >= 0 Then
        '            SetRemoveStatus(1, arrChk(1))
        '            CommonFxn.ExecuteQuery("Commit Tran")
        '        Else
        '            SetRemoveStatus(0, arrChk(1))
        '            CommonFxn.ExecuteQuery("Rollback Tran")
        '        End If
        '    End If
        'Next
        'End Sub
        'Private Sub RemoveBatchWise()
        'Dim StrQry, arrCheck(), arrChk() As String
        'Dim intLoop As Int16, intCanDelete As Int16
        'Dim ds0 As DataSet

        'intCanDelete = 0
        'arrCheck = Request.Form.GetValues("chkRemAdd")
        'For intLoop = 0 To UBound(arrCheck)
        '    arrChk = Split(arrCheck(intLoop), "|")
        '    If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

        '    'Check For Foriegn InterGrity---------------------------------
        '    StrQry = "Select count(pRowID) As Count From QRauditBatchDetails where DefectID ='" & Trim(arrChk(0)) & "' "
        '    ds0 = CommonFxn.GetData(StrQry)
        '    If ds0.Tables(0).Rows(0).Item("Count") > 0 Then
        '        intCanDelete = -1
        '    End If
        '    '-------------------------------------------------------------
        '    If intCanDelete >= 0 Then
        '        intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")

        '        StrQry = "Delete From DefectApplicableMatrix Where DefectID = '" & Trim(arrChk(0)) & "'"
        '        intCanDelete = CommonFxn.ExecuteQuery(StrQry, strQDRowID, "Deletion", "DefectApplicableMatrix")
        '        StrQry = "Delete From DefectMaster Where pRowID = '" & Trim(arrChk(0)) & "'"
        '        intCanDelete = CommonFxn.ExecuteQuery(StrQry, strQDRowID, "Deletion", "DefectMaster")
        '    End If

        '    If intCanDelete >= 0 Then
        '        SetRemoveStatus(1, arrChk(1))
        '        CommonFxn.ExecuteQuery("Commit Tran")
        '    Else
        '        SetRemoveStatus(0, arrChk(1))
        '        CommonFxn.ExecuteQuery("Rollback Tran")
        '    End If
        'Next
        'End Sub
        'Private Sub ButtRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles ButtRemove.ServerClick
        '    If ddlDefectRule.SelectedValue = 0 Then
        '        RemovePieceWise()
        '    Else
        '        RemoveBatchWise()
        '    End If
        '    FillDefects()
        'End Sub
        Private Sub SetRemoveStatus(ByVal intErrorCode As Int16, ByVal strErrorMsg As String)
            strRemoveStatus = strRemoveStatus & IIf(strRemoveStatus <> "", "|", "") _
                & IIf(intErrorCode, 1, 0) & "`" & strErrorMsg
        End Sub


        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction, intJobDone As Int16
            Dim strQry, arrCheck(), arrChk() As String
            Dim ds0 As DataSet
            iAction = 0

            iAction = (Request("hdBulkActionType"))
            If iAction < 1 Then Exit Sub

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Or arrChk.Length < 2 Then Continue For

                intJobDone = CommonFxn.ExecuteQuery("Begin Tran")
                If iAction = 7 Then

                    If ddlDefectRule.SelectedValue = 0 Then
                        intJobDone = IIf(CommonFxn.CheckForeignKey("QUALITYDEFECTHDR", strQDRowID, arrChk(0)), -1, 0)

                        If intJobDone >= 0 Then
                            strQry = "Delete From QualityDefectDtl Where QDHdrID = '" & Trim(arrChk(0)) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry, strQDRowID, "Deletion", "QualityDefectDtl")
                            strQry = "Delete From QualityDefectHdr where pRowID = '" & arrChk(0) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry, strQDRowID, "Deletion", "QualityDefectHdr")
                        End If
                    Else
                        'Check For Foriegn InterGrity---------------------------------
                        strQry = "Select count(pRowID) As Count From QRauditBatchDetails where DefectID ='" & Trim(arrChk(0)) & "' "
                        ds0 = CommonFxn.GetData(strQry)
                        If ds0.Tables(0).Rows(0).Item("Count") > 0 Then
                            intJobDone = -1
                        End If
                        If intJobDone >= 0 Then
                            strQry = "Delete From DefectApplicableMatrix Where DefectID = '" & Trim(arrChk(0)) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry, strQDRowID, "Deletion", "DefectApplicableMatrix")
                            strQry = "Delete From DefectMaster Where pRowID = '" & Trim(arrChk(0)) & "'"
                            intJobDone = CommonFxn.ExecuteQuery(strQry, strQDRowID, "Deletion", "DefectMaster")
                        End If
                    End If
                ElseIf iAction = 1 Or iAction = 2 Then
                    If ddlDefectRule.SelectedValue = 0 Then
                        If intJobDone >= 0 Then
                            strQry = "Update QualityDefectHdr set recEnable = " & (iAction - 1) & " " & _
                                    " where pRowID = '" & arrChk(0) & "' "
                            intJobDone = CommonFxn.ExecuteQuery(strQry)
                        End If
                    Else
                        If intJobDone >= 0 Then
                            strQry = "Update DefectMaster set recEnable = " & (iAction - 1) & " " & _
                                    " where pRowID = '" & arrChk(0) & "' "
                            intJobDone = CommonFxn.ExecuteQuery(strQry)
                        End If
                    End If
                End If

                If intJobDone >= 0 Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                    SetRemoveStatus(1, arrChk(1))
                Else
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    SetRemoveStatus(0, arrChk(1))
                End If
            Next
            FillDefects()
            ''dtDtl = FillData()
        End Sub

#End Region

        Protected Sub btnApplyProduct2DP_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnApplyProduct2DP.ServerClick
            Dim strString, strQry, strNewRowID, arrProdList(), arrProdListDs(), arrProd(), arrCheck(), arrChk() As String
            Dim intLoop, intProdLoop, intCanUpdate As Int16
            Dim ds0 As DataSet

            strString = Trim(Request("hdApplyProduct2DPID"))
            arrProdList = Split(strString, ")S(")

            strString = Trim(Request("hdApplyProduct2DPDs"))
            arrProdListDs = Split(strString, ")S(")

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For intLoop = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(intLoop), "|")
                If arrChk.Length < 2 Then ReDim Preserve arrChk(1)

                For intProdLoop = 0 To arrProdList.Length - 1
                    arrProd = Split(arrProdList(intProdLoop), "|")
                    If arrProd.Length < 3 Then ReDim Preserve arrProd(2)
                    If arrProd.Length > 2 And Trim(arrProd(0)) <> "" Then

                        'Get Existing Data For the Select Defect---------------------------------
                        strQry = " Select pRowID, recEnable From DefectApplicableMatrix " & _
                            " Where DefectID ='" & Trim(arrChk(0)) & "' " & _
                            "       And CategoryID = '" & Trim(arrProd(0)) & "' " & _
                            "       And SubCategoryID " & IIf(Trim(arrProd(1)) = "", " is null", "='" & Trim(arrProd(1)) & "'") & "  " & _
                            "       And ProductID " & IIf(Trim(arrProd(2)) = "", " is null", "='" & Trim(arrProd(2)) & "'") & "  "
                        ds0 = CommonFxn.GetData(strQry)

                        intCanUpdate = 0
                        If ds0.Tables(0).Rows.Count < 1 Then     'Insert
                            strNewRowID = CommonFxn.GenerateNewID("DefectApplicableMatrix")
                            strQry = "Insert into DefectApplicableMatrix (pRowID, LocID, DefectID, " & _
                                " CategoryID, SubCategoryID, ProductID, recEnable, recAddUser, recUser) " & _
                                " Values ('" & Trim(strNewRowID) & "', '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                                " '" & Trim(arrChk(0)) & "', " & _
                                " " & IIf(Trim(arrProd(0)) = "", "null", "'" & Trim(arrProd(0)) & "'") & ", " & _
                                " " & IIf(Trim(arrProd(1)) = "", "null", "'" & Trim(arrProd(1)) & "'") & ", " & _
                                " " & IIf(Trim(arrProd(2)) = "", "null", "'" & Trim(arrProd(2)) & "'") & ", " & _
                                " " & Val(1) & ", " & _
                                " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                            intCanUpdate = CommonFxn.ExecuteQuery(strQry)
                        ElseIf Val(ds0.Tables(0).Rows(0).Item("recEnable")) = 0 Then 'Update 
                            strQry = " Update DefectApplicableMatrix set RecEnable=1 " & _
                                " Where pRowID='" & ds0.Tables(0).Rows(0).Item("pRowID") & "' "
                            intCanUpdate = CommonFxn.ExecuteQuery(strQry)
                        End If
                        '-------------------------------------------------------------
                        If intCanUpdate >= 0 Then
                            SetRemoveStatus(1, arrChk(1) & " - " & arrProdListDs(intProdLoop))
                        Else
                            SetRemoveStatus(0, arrChk(1) & " - " & arrProdListDs(intProdLoop))
                        End If
                    End If
                Next

            Next

        End Sub

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.QualityDefTypeNav,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('QualityDefTypeNav', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------

            '----------Global Variable Intialization for C1 Wondow Object -----------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction, sObj) {" & vbNewLine)
            sbScript.Append("   var oObj, iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   " & vbNewLine)
            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       oObj = GetObjectByID('chkSelect_' + i);" & vbNewLine)
            sbScript.Append("       if(oObj == null || !oObj.checked) continue;" & vbNewLine)
            sbScript.Append("       " & vbNewLine)
            sbScript.Append("       str += (IsBlank(str) ? '' : '~') + oObj.value;" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)
            sbScript.Append("   " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least ONE Quality Defects'); return false; }" & vbNewLine)

            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Record?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID(sObj, '', 'click', '');" & vbNewLine)
            sbScript.Append("   return true;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            '' ------- Apply Product for Batch wise ------------------------- //
            sbScript.Append("function ApplyProduct2DefectPointHelp(jhelpNo) {" & vbNewLine)
            sbScript.Append("if (!BulkAction('', 'to APPLY changes to the', '')) return;" & vbNewLine)
            'window.open("<%=CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath)%>/Helps/HelpForm.aspx?HelpNo=" + jhelpNo + "&IdField=hdApplyProduct2DPID&TextField=hdApplyProduct2DPDs&TextAlso=T&ShowCheckBox=1&MoreCriteria=");
            sbScript.Append("jsOpenHelp('' + jhelpNo + '', 'hdApplyProduct2DPDs', 'hdApplyProduct2DPID', '', '', '', '', '', '1')" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------
           
            ' ----------------------------------------------------------------------
            sbScript.Append("function ApplyProduct2DefectPoint() {" & vbNewLine)
            sbScript.Append("    if (IsBlank(GetValueByID('hdApplyProduct2DPID',''))) return;" & vbNewLine)
            sbScript.Append("      SetAttributeByID('btnApplyProduct2DP', '', 'click', '');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append(" setTimeout(" & Chr(34) & "jsShowRemoveList('" & FrontObject.FixURL(Trim(strRemoveStatus), False) & "')" & Chr(34) & ", 500);" & vbNewLine)
            End If
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
