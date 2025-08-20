Namespace BuyerEaseBH

    Partial Class MaterialEntry
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public DataSet, ds As New DataSet()
        Public dtMaterial, dtCategory, dtStockLevel, dtRateList, dtFormConfig, dtProcessList, dtRawMaterialList As DataTable
        Public intMode, intAction, intDtFormat, IsColor, IsWidth, IsRMStock As Integer
        Public strFrmState, strpRowID, strOptionID, strCatgID, strItemType, strCallingRef, strAuditLog, strAnchorStringDtl As String
        Public blnEditItem, blnEditStockLevel, blnEditRateList, blnShowVendor, blnViewProcessList, blnEditProcessList As Boolean
        Public intExShowNoShow As FrontCommon.FormContentShow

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
            Ajax.Utility.RegisterTypeForAjax(GetType(MaterialEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            blnShowVendor = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~18")) > 0

            strOptionID = Trim(Request("OptionID"))
            strCallingRef = Trim(Request("CallingRef"))
            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Response.Redirect(CommonFxn.GLogin)
            End If

            'CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") _
            '    Or Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "044")
            intMode = Val(Request("intMode"))
            strItemType = Request("ItemTypeID")
            strCatgID = Request("CatgID")
            strpRowID = Trim(Request("pRowID"))

            If Not IsNothing(Request("hdpRowID")) Then strpRowID = Trim(Request("hdpRowID"))
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("dateformat") = 2, 2, 1)

            If Not FillDetail() Then Response.Redirect(CommonFxn.GErrorPage)

            btnUpdate.Attributes.Add("onclick", "return MaterialProcess_Save()")
            btnCopy.Attributes.Add("onclick", "return MaterialProcess_Save()")

            Me.Title = IIf(dtCategory.Rows.Count = 0, "", dtCategory.Rows(0).Item("Category")) & " Detail (s)"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("MATERIALENTRY")
            BuildClientSideScript()
        End Sub
#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region
#Region " Load Data "
        Private Function FillDetail() As Boolean
            Dim intLoop As Int16
            Dim strQry, strLevelString As String
            Dim Drow As DataRow

            '---- Check User Rights ----------------------------------------
            blnEditItem = False : blnEditStockLevel = False : blnEditRateList = False
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001", strItemType) Then
                    Response.Redirect(CommonFxn.GErrorPage)
                End If
                blnEditItem = True
            Else
                blnEditItem = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011", strItemType)
                blnEditStockLevel = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "013", strItemType)
                blnEditRateList = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "014", strItemType)
                intMode = IIf(blnEditItem, 2, 0)
            End If

            ' intLoop = CommonFxn.GetValidationValue(45)
            IsRMStock = IIf(blnEditStockLevel OrElse blnEditRateList, 1, 0)   ' IIf(intLoop = 1 Or intLoop = 3, 1, 0)
            '---------------------------------------------------------------


            '------- Build Level String ------------------------------------
            strLevelString = ""
            For intLoop = 1 To 50
                strLevelString &= "ISNULL(Mat.Level" & intLoop & ",'') As Level" & intLoop & ", "
            Next
            '---------------------------------------------------------------

            ' ======== Load Material Details ===================================================================
            '------- Category - Load Component Captions --------------------
            strQry = " Select Mat.CategoryID," & strLevelString & " Mat.Abbrv, " & _
                " ISNULL(Mat.CategoryName,'') As Category, ISNULL(GM.chrVal3,'') As PurchUnitID, " & _
                " ISNULL(GM.chrVal1,'') As WorkFlowID, ISNULL(GM.chrVal2,'') As CalFormulaID,  " & _
                " ISNULL(GM.numVal1,0) As IsColor, ISNULL(GM.numVal2,0) As IsWidth " & _
                " From CategoryMst Mat " & _
                " Left join GenMst GM on GM.pGenRowID=Mat.CategoryID and GM.GenID='140'  " & _
                " Where Mat.CategoryID = '" & Trim(strCatgID) & "' "
            '---------------------------------------------------------------

            '------- Material - Load Component Values ----------------------
            strQry &= "           " & Chr(253) & "            " & _
                " Select ISNULL(Mat.ItemNo,'') As ItemNo, " & strLevelString & " " & _
                " Convert(money, 0) As MinStock, Convert(char(10), '') As MinStockRowID, " & _
                " ISNULL(Mat.PurchUnitID,'') As PurchUnitID, ISNULL(Mat.WorkFlowID,'') As WorkFlowID, " & _
                " ISNULL(Mat.CalFormulaID,'') As CalFormulaID, Mat.Remarks, " & _
                " Mat.recDirty, Mat.recEnable, ISNULL(ul.UserName,'') As recUserName, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Mat.recDt) As recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Mat.recAddDt) As recAddDt, " & _
                " ISNULL(Mat.VendorID,'') as VendorID, ISNULL(ven.Name,'') as Vendor, " & _
                " ISNULL(Mat.PurchUnitID2,'') As PurchUnitID2, ISNULL(Mat.RMaterialID,'') As RMaterialID, " & _
                " ISNULL(vwMat.ItemDescr,'') As RawMaterialDescr " & _
                " From MaterialMst Mat " & _
                " Left Join vwMaterialMst vwMat On vwMat.pRowID = Mat.RMaterialID " & _
                " Left join GenMst GM on GM.pGenRowID=Mat.CategoryID and GM.GenID='140'  " & _
                " Left Outer join UserMaster ul On ul.pUserID = Mat.recUser " & _
                " Left Outer join Assoheader ven On ven.pRowID = Mat.VendorID " & _
                " Where Mat.CategoryID = '" & strCatgID & "' And Mat.ItemTypeID = '" & strItemType & "' " & _
                "           And Mat.pRowID = '" & strpRowID & "' "
            '---------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtCategory = DataSet.Tables(0)
            dtMaterial = DataSet.Tables(1)
            If dtCategory.Rows.Count < 1 Then Return False
            ' ==================================================================================================
            IsColor = Val(dtCategory.Rows(0).Item("IsColor"))
            IsWidth = Val(dtCategory.Rows(0).Item("IsWidth"))

                '------- Set Datatable default values --------------------------
                If dtMaterial.Rows.Count = 0 Then
                    strpRowID = ""
                    intMode = 1
                    Drow = dtMaterial.NewRow()
                    dtMaterial.Rows.Add(Drow)
                    Drow.Item("ItemNo") = ""
                    For intLoop = 1 To 50
                        Drow.Item("Level" & intLoop) = ""
                    Next
                    Drow.Item("PurchUnitID") = dtCategory.Rows(0).Item("PurchUnitID")
                    Drow.Item("WorkFlowID") = dtCategory.Rows(0).Item("WorkFlowID")
                    Drow.Item("CalFormulaID") = dtCategory.Rows(0).Item("CalFormulaID")
                    Drow.Item("MinStock") = 0
                    Drow.Item("MinStockRowID") = ""
                    Drow.Item("Remarks") = ""
                Drow.Item("VendorID") = ""
                Drow.Item("Vendor") = ""
                '------ Changes made by Mohit --------
                Drow.Item("RawMaterialDescr") = ""
                Drow.Item("RMaterialID") = ""
                Drow.Item("PurchUnitID2") = ""
                '-------------------------------------
                Else
                    ' Audit Trail
                    strAuditLog = "Created on " & Format(dtMaterial.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                    If dtMaterial.Rows(0).Item("recAddDt") < dtMaterial.Rows(0).Item("recDt") Then
                        strAuditLog &= ", last modified on " & Format(dtMaterial.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                    End If
                    strAuditLog &= " by " & Trim(dtMaterial.Rows(0).Item("recUserName"))
                End If
            '-------------------------------------------------------
            If Trim(dtMaterial.Rows(0).Item("WorkFlowID")) = "" Then dtMaterial.Rows(0).Item("WorkFlowID") = dtCategory.Rows(0).Item("WorkFlowID")

            '------- Load Combo Values -------------------------------------
            If Not Page.IsPostBack Then
                FrontObject.FillActivityCalendarTemplates(cboWorkFlow, "5", "", "", "[None]")
                FrontObject.FillSysData(cboCalFormula, "04", "00", "MainDescr + (CASE WHEN ISNULL(SubDescr, '') <> '' THEN ' ('+ SubDescr +')' ELSE '' END)", , "--SELECT--")
                FrontObject.FindDropDown(cboWorkFlow, dtMaterial.Rows(0).Item("WorkFlowID"))
                FrontObject.FindDropDown(cboCalFormula, IIf(Trim(dtMaterial.Rows(0).Item("CalFormulaID")) <> "", Trim(dtMaterial.Rows(0).Item("CalFormulaID")), Trim(dtCategory.Rows(0).Item("CalFormulaID"))))
            End If
            '---------------------------------------------------------------

            '------- Set Visibility ----------------------------------------
            cboCalFormula.Enabled = intMode <> 0 And cboCalFormula.Items.Count > 1
            btnUpdate.Visible = intMode > 0 Or blnEditStockLevel Or blnEditRateList
            btnCopy.Visible = (strpRowID <> "") And btnUpdate.Visible
            '---------------------------------------------------------------
            ' ===== If Stock, Load Stock Level Details ==================================================================
            If IsRMStock > 0 Then
                '------- Material - Load Rate List -----------------------------
                strQry = " Select rt.pRowID, IsNull(rt.AssoID,'') As AssoID , IsNull(ASH.DisplayName ,'') As AssoName , rt.EffectiveDate, rt.Rate, 0 As recDirty " & _
                         " From RateList rt " & _
                         " left join AssoHeader ASH on ASH.Prowid=rt.AssoID " & _
                         " Where rt.MaterialID = '" & Trim(strpRowID) & "' "
                '---------------------------------------------------------------

                '-------- Load Stock Level -------------------------------------
                strQry &= "           " & Chr(253) & "            " & _
                    " Select stkLvl.pRowID, stkLvl.MinStock, " & _
                    " ISNULL(stkLvl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorName, " & _
                    " ISNULL(stkLvl.Width,0) As Width, 0 As recDirty " & _
                    " From MaterialStockTable stkLvl " & _
                    " Left Join GenMst gdColor On gdColor.pGenRowID = stkLvl.ColorID " & _
                    " Where stkLvl.MaterialID = '" & Trim(strpRowID) & "' "
                ' ---------------------------------------------------------------
                DataSet = CommonFxn.GetData(strQry)
                dtRateList = DataSet.Tables(0)
                dtStockLevel = DataSet.Tables(1)

                ' -- Set Min Stock, if Color and Size is Not Applicable ---------
                If IsColor < 1 And IsWidth < 1 And dtStockLevel.Rows.Count > 0 Then
                    dtMaterial.Rows(0).Item("MinStock") = dtStockLevel.Rows(0).Item("MinStock")
                    dtMaterial.Rows(0).Item("MinStockRowID") = dtStockLevel.Rows(0).Item("pRowID")
                End If
                ' ---------------------------------------------------------------
            End If
            ' ===========================================================================================================
            LoadRawMaterialList()
            LoadMaterialProcessList()
            Return True
        End Function
        Protected Sub LoadRawMaterialList()
            Dim strQry As String

            ' -- Load Process List --------------------------------------------- 
            strQry = " SELECT RM.MaterialID,RM.RMaterialID,ISNULL(Mat.Level1,'') As RawMaterialDescr,RM.AddOnInfo,RM.IsPercent,RM.Rate ,RM.Qty,RM.WastePage,RM.NetQty,1 as IsSelected,0 as recDirty  " & _
                      "FROM Material_RawMaterial RM " & _
                      "Left Join MaterialMst Mat on Mat.pRowID=RM.RMaterialID " & _
                      "where RM.MaterialID='" & strpRowID & "' "
            ' ----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtRawMaterialList = ds.Tables(0)

        End Sub
        Protected Sub LoadMaterialProcessList()
            Dim strQry As String

            ' -- Load Process List --------------------------------------------- 
            strQry = " Select MaterialID, SeqNo, ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr, AddOnInfo, Rate, WastePage, 1 As IsSelected, 0 As recDirty " & _
                     " From MaterialMstProcessDetail MProc " & _
                     " Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And GenID = '045' And numVal3 = 8 " & _
                     " Where MaterialID = '" & strpRowID & "' Order By SeqNo"
            ' ----------------------------------------------------------------
            ds = CommonFxn.GetData(strQry)
            dtProcessList = ds.Tables(0)

        End Sub
#End Region

#Region " Display Data "
        Public Sub DisplayRawMaterialInfo()
            If Trim(strpRowID) = "" Or IsRMStock < 1 Then Exit Sub

            Response.Write("<table " & IIf(IsColor + IsWidth > 0, "width='100%'", "width='50%' align='center'") & " cellspacing='0' cellpadding='1' border='0' >")
            Response.Write("<tr class='silver' height='24'>")
            If IsColor + IsWidth > 0 Then
                Response.Write("<td nowrap align='left' valign='middle' colspan='4' class='BorderTopSilver BorderLeftSilver'>&nbsp;")
                Response.Write("<a id='StockLevel' class='questions Bold SmallCaps' href='#Top'>Stock Level</a>")
                Response.Write("</td>")
                Response.Write("<td nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver' colspan='1'>&nbsp;")
                If blnEditStockLevel Then
                    Response.Write("<input type='button' value='Add' class='InputButton AncHomePage' id='btnAddStock' name='btnAddStock' onclick='StockLevel_Add()' />")
                End If
                Response.Write("</td>")
            End If

            Response.Write("<td nowrap align='Left' valign='middle' colspan='3' class='BorderTopSilver BorderLeftSilver'>&nbsp;")
            Response.Write("<a id ='RateList' class='questions Bold SmallCaps' href='#Top'>Rate List</a>")
            Response.Write("</td>")
            Response.Write("<td nowrap align='right' valign='middle' colspan='1' class='BorderTopSilver BorderRightSilver'>&nbsp;")
            If blnEditRateList Then
                Response.Write("<input type='button'  value='Add' class='InputTopButton AncHomePage' id='btnAddRate' name='btnAddRate' onclick='RateList_Add()' />")
            End If
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            If IsColor + IsWidth > 0 Then
                Response.Write("<td valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver silver' colspan='5'>")
                Response.Write("<table id='StockLevel_Table' name='StockLevel_Table' cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
                Response.Write("</td>")
            End If
            Response.Write("<td valign='top' class='BorderLeftSilver BorderRightSilver BorderBottomSilver silver' colspan='4'>")
            Response.Write("<table name='RateList_Table' id='RateList_Table'cellspacing='0' cellpadding='2' width='100%' border='0' borderColor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='" & IIf(IsColor + IsWidth > 0, 9, 4) & "' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        Public Sub DisplayRawMaterialList()

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "RawMaterial")
            '================= Raw Material list Table ===================================================
            Response.Write("<table name='exHdrRawMaterial' id='exHdrRawMaterial' " _
                            & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                            & " cellspacing='0' cellpadding='1' width='80%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='Left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                            " onclick='ShowTree(" & Chr(34) & "RawMaterial" & Chr(34) & ",true)' " & _
                            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                    & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                            " name='exImgRawMaterial' id='exImgRawMaterial' />")
            Response.Write("&nbsp;<a id='RawMaterial' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "RawMaterial" & Chr(34) & ",true)'>")
            Response.Write("Raw Materials</a>")

            Response.Write("<td id='exRawMaterialNot' name='exRawMaterialNot' " _
                             & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'" _
                             & " align='right' class='BorderTopSilver'>&nbsp;</td>")

            Response.Write("<td nowrap colspan='2' id='exRawMaterial' name='exRawMaterial' align='right' valign='middle' width='1%' class='BorderTopSilver'" & _
                           " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a id='aRawMaterial' class='InputTopButton AncHomePage' href='javascript:OpenRawMatHelp(" & Chr(34) & "301068000" & Chr(34) & "," & Chr(34) & "txtRawMaterial" & Chr(34) & "," & Chr(34) & "hdRawMaterialID" & Chr(34) & "," & Chr(34) & "strItemType" & Chr(34) & "," & Chr(34) & "strCatgID" & Chr(34) & "," & Chr(34) & "strpRowID" & Chr(34) & ")'> Add</a>&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;")
            strAnchorStringDtl = "onclick='OpenFormParamEx(" & Chr(34) & "MaterialEntry.aspx" & Chr(34) & ", " & Chr(34) & "OptionID=" & strOptionID & "&ItemTypeID=" & strItemType & "&CatgID=" & strCatgID & "&intmode=1&pRowID=" & Chr(34) & "," & Chr(34) & "_blank" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ");'"
           
            Response.Write("<img style='cursor: pointer' " & strAnchorStringDtl & " " _
                & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                & " alt='Configure Raw Material' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Configure Raw Material") & " name='imgHelp' TabIndex='125' />")

            Response.Write("<a onclick='javascript:CloseTree(" & Chr(34) & "RawMaterial" & Chr(34) & ")' " & _
                           " style='cursor: pointer' " & _
                           " class='InputTopButton AncHomePage'>|&nbsp;x&nbsp;</a>")
            Response.Write("</td>")

            'Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            'Response.Write("&nbsp;")
            'Response.Write("</td>")
            'Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "RawMaterial" & Chr(34) & ")' " & _
            '                " nowrap align='center' valign='middle' style='cursor: pointer' " & _
            '                " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr id='exRawMaterial' name='exRawMaterial' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td  colspan='4' width='100%' valign='top' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("<table name='RawMaterial_Table' id='RawMaterial_Table'  width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            'Response.Write("<td  colspan='3' width='1%' align='center' class='BorderTopSilver BorderRightSilver'>")
            'Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='4' class='FourPX BorderTopSilver'>&nbsp;")
            Response.Write("<input type='hidden' name='hdDuplicateRawMaterial' id='hdDuplicateRawMaterial' value='' />")
            Response.Write("</td></tr>")
            Response.Write("</table>")
            '================= End - Raw Material Table =============================================
        End Sub
        Public Sub DisplayProcessList()
            'If Trim(strpRowID) = "" Or Not blnViewProcessList Then Exit Sub

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ProcessList")
            '================= Process list Table ===================================================
            Response.Write("<table name='exHdrProcessList' id='exHdrProcessList' " _
                            & " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                            & " cellspacing='0' cellpadding='1' width='768px' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='Left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                            " onclick='ShowTree(" & Chr(34) & "ProcessList" & Chr(34) & ",true)' " & _
                            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                    & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                            " name='exImgProcessList' id='exImgProcessList' />")
            Response.Write("&nbsp;<a id='ProcessList' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "ProcessList" & Chr(34) & ",true)'>")
            Response.Write("Process List</a>")

            Response.Write("<td id='exProcessListNot' name='exProcessListNot' " _
                             & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'" _
                             & " align='right' class='BorderTopSilver'>&nbsp;</td>")

            Response.Write("<td nowrap id='exProcessList' name='exProcessList' align='right' valign='middle' width='1%' class='BorderTopSilver'" & _
                           " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:MaterialProcess_OpenActivityHelp()'>Add</a>")
            Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;")
            If (CommonFxn.GetOption("301085000", "045|")) Then
                Response.Write("<img style='cursor: pointer' onclick='jsCallMasterForm(" & Chr(34) & "045" & Chr(34) & ", " & Chr(34) & Chr(34) & ")' " _
                    & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/icon_toolbox.gif' " _
                    & " alt='Configure Material Processes' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Configure Material Processes") & " name='imgHelp' TabIndex='125' />")
            End If

            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;")
            Response.Write("</td>")
            Response.Write("<td width='1%' onclick='javascript:CloseTree(" & Chr(34) & "ProcessList" & Chr(34) & ")' " & _
                            " nowrap align='center' valign='middle' style='cursor: pointer' " & _
                            " class='BorderTopSilver BorderRightSilver BorderLeftWhite AncHomePage'>&nbsp;x&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr id='exProcessList' name='exProcessList' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td width='99%' valign='top' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("<table name='MaterialProcess_Table' id='MaterialProcess_Table'  width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")
            Response.Write("<td colspan='3' width='1%' align='center' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("<input type='button' disabled id='btnMaterialProcess_Shuffle_Top' name='btnMaterialProcess_Shuffle_Top' onclick='MaterialProcess_ShuffleRow(-100)' value='Top' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("<input type='button' disabled id='btnMaterialProcess_Shuffle_Up' name='btnMaterialProcess_Shuffle_Up' onclick='MaterialProcess_ShuffleRow(-1)' value='Up' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("<input type='button' disabled id='btnMaterialProcess_Shuffle_Dn' name='btnMaterialProcess_Shuffle_Dn' onclick='MaterialProcess_ShuffleRow(1)' value='Down' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("<input type='button' disabled id='btnMaterialProcess_Shuffle_Last' name='btnMaterialProcess_Shuffle_Last' onclick='MaterialProcess_ShuffleRow(100)' value='Last' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("<input type='button' disabled id='btnMaterialProcess_Shuffle_MoveTo' name='btnMaterialProcess_Shuffle_MoveTo' onclick='MaterialProcess_ShuffleRow(0)' value='Move To...' class='InputButtonBorder XXSmall' style='width:60px' />")
            Response.Write("<span class='FourPX'><br /><br /></span>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td colspan='4' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")
            '================= End - Process List Table =============================================
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetColorID(ByVal strColorDescr As String) As String
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            GetColorID = FrontObject.MapGenDef("010", strColorDescr)
        End Function
#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strItemNo As String
            Dim blnItemDirty, blnStockLevelDirty, blnRateListDirty, blnProcessListDirty, blnRawMaterialDirty As Boolean
            Dim i As Integer

            ' -- Get The Values From Datatable -----------------------------------
            strQry = "" : blnItemDirty = False : blnStockLevelDirty = False : blnRateListDirty = False : blnProcessListDirty = False
            If blnEditItem Or Trim(strpRowID) = "" Then
                If cboWorkFlow.Items.Count > 0 Then
                    blnItemDirty = FrontObject.SetValueToDataRow(dtMaterial.Rows(0), "WorkFlowID", cboWorkFlow.SelectedItem.Value, blnItemDirty)
                End If
                ' If cboUnit.Items.Count > 0 Then
                blnItemDirty = FrontObject.SetValueToDataRow(dtMaterial.Rows(0), "PurchUnitID", Request("hdUnitID"), blnItemDirty)
                'End If
                If cboCalFormula.Items.Count > 1 Then
                    blnItemDirty = FrontObject.SetValueToDataRow(dtMaterial.Rows(0), "CalFormulaID", cboCalFormula.SelectedItem.Value, blnItemDirty)
                End If
                '------- Changes made by Mohit----------------
                If IsDBNull(dtMaterial.Rows(0).Item("PurchUnitID2")) = False Then
                    blnItemDirty = FrontObject.SetValueToDataRow(dtMaterial.Rows(0), "PurchUnitID2", Request("hdPurchaseUnitID"), blnItemDirty)
                End If
                blnItemDirty = FrontObject.SetValueToDataRow(dtMaterial.Rows(0), "RMaterialID", Request("hdRawMatID"), blnItemDirty)
                '---------------------------------------------
                blnItemDirty = FrontObject.SetValueToDataRow(dtMaterial.Rows(0), "Remarks", Request("Remarks"), blnItemDirty)
                If CommonFxn.CodeGenerationLogic.IsFeedable("93") Then
                    blnItemDirty = FrontObject.SetValueToDataRow(dtMaterial.Rows(0), "ItemNo", Request("MatCode"), blnItemDirty)
                End If
                blnItemDirty = FrontObject.SetValueToDataRow(dtMaterial.Rows(0), "VendorID", Trim(Request("hdVendorID")), blnItemDirty)
                blnItemDirty = FrontObject.SetValueToDataRow(dtMaterial.Rows(0), "Vendor", Trim(Request("hdVendor")), blnItemDirty)

                strQry = ""
                For i = 1 To 50
                    strQry &= Trim(Request("txtLevel" & i))
                    blnItemDirty = FrontObject.SetValueToDataRow(dtMaterial.Rows(0), "Level" & i, Request("txtLevel" & i), blnItemDirty)
                Next
            End If
            ' --------------------------------------------------------------------

            If IsRMStock > 0 Then
                If blnEditStockLevel Then blnStockLevelDirty = GetStockLevel()
                If blnEditRateList Then blnRateListDirty = GetRateList()
            End If

            blnRawMaterialDirty = GetRawMaterialList()
            blnProcessListDirty = GetProcessList()

            ' -------------- Check Blank Record ----------------------------------
            If blnItemDirty And Trim(strQry) = "" Then
                ErrorCode2Msg("Cannot Save Blank record")
                Exit Sub
            End If
            ' --------------------------------------------------------------------

            ' -------------- Check Duplicate Combination -------------------------
            If blnItemDirty Then
                strQry = " Select pRowID, ItemNo From MaterialMst Mat " & _
                    " Where Mat.CategoryID = '" & strCatgID & "' And pRowID <> '" & strpRowID & "'"
                For i = 1 To 50
                    strQry &= " And ISNULL(Mat.Level" & i & ",'') = '" & Replace(Trim(Request("txtLevel" & i)), "'", "''") & "' "
                Next
                DataSet = CommonFxn.GetData(strQry)

                If DataSet.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Duplicate Material Code")
                    Exit Sub
                End If
            End If
            ' --------------------------------------------------------------------
            ' ---------------------------------------------------------------------------  By Anoop  
            If CommonFxn.CodeGenerationLogic.IsFeedable("93") Then
                If Trim(dtMaterial.Rows(0).Item("ItemNo")) = "" Then
                    ErrorCode2Msg("Item Code Can Not Be Blank!")
                    Exit Sub
                End If
            End If
            If Trim(dtMaterial.Rows(0).Item("ItemNo")) <> "" Then
                strQry = "Select pRowID, ItemNo From MaterialMst Mat " & _
                          "Where ItemNo ='" & Val(dtMaterial.Rows(0).Item("ItemNo")) & "' " & _
                          "And pRowID <> '" & strpRowID & "' "
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Item Code already Exists!")
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------------------------------------
            ' --- Save Records ---------------------------------------------------
            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then ErrorCode2Msg("Unable To Connect To The Database") : Exit Sub

            If blnItemDirty Then
                If Trim(strpRowID) = "" Or intMode = 1 Then
                    'Generate New pRowID, ItemNo
                    strpRowID = CommonFxn.GenerateNewID("MaterialMst") ''''Genrate pRowID
                    If CommonFxn.CodeGenerationLogic.IsFeedable("93") Then
                        strItemNo = Trim(dtMaterial.Rows(0).Item("ItemNo"))
                    Else
                        strItemNo = CommonFxn.GenerateNewCode("MaterialMst", "ItemNo", dtCategory.Rows(0).Item("Abbrv")) ''''Genrate ItemNo
                    End If
                    strQry = " Insert into MaterialMst ( pRowID, LocID, ItemNo, ItemTypeID, CategoryID, "
                    For i = 1 To 50
                        strQry &= "Level" & i & ", "
                    Next
                    strQry &= " WorkFlowID, PurchUnitID2, RMaterialID, PurchUnitID, CalFormulaID, Remarks,  VendorId, recDirty, recEnable,  recUser) " & _
                        " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', '" & strItemNo & "', " & _
                        "'" & strItemType & "','" & strCatgID & "', "
                    For i = 1 To 50
                        strQry &= IIf(Trim(dtMaterial.Rows(0).Item("Level" & i)) = "", "Null", "'" & Replace(Trim(dtMaterial.Rows(0).Item("Level" & i)), "'", "''") & "'") & ", "
                    Next

                    strQry &= " " & IIf(Trim(dtMaterial.Rows(0).Item("WorkFlowID")) = "" Or Trim(dtMaterial.Rows(0).Item("WorkFlowID")) = Trim(dtCategory.Rows(0).Item("WorkFlowID")), "null", "'" & dtMaterial.Rows(0).Item("WorkFlowID") & "'") & ", " & _
                        " " & _
                        " " & IIf(Trim(dtMaterial.Rows(0).Item("PurchUnitID2")) = Trim(dtMaterial.Rows(0).Item("PurchUnitID")), "null", "'" & Trim(dtMaterial.Rows(0).Item("PurchUnitID2")) & "'") & ", " & _
                        " " & IIf(Trim(dtMaterial.Rows(0).Item("RMaterialID")) = "", "null", "'" & dtMaterial.Rows(0).Item("RMaterialID") & "'") & ", " & _
                        " " & _
                        " " & IIf(Trim(dtMaterial.Rows(0).Item("PurchUnitID")) = "", "null", "'" & dtMaterial.Rows(0).Item("PurchUnitID") & "'") & ", " & _
                        " " & IIf(Trim(dtMaterial.Rows(0).Item("CalFormulaID")) = "" OrElse Trim(dtMaterial.Rows(0).Item("CalFormulaID")) = Trim(dtCategory.Rows(0).Item("CalFormulaID")), "null", "'" & dtMaterial.Rows(0).Item("CalFormulaID") & "'") & ", " & _
                        " '" & Replace(dtMaterial.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                        " " & IIf(Trim(dtMaterial.Rows(0).Item("VendorID")) = "", "null", "'" & dtMaterial.Rows(0).Item("VendorID") & "'") & ", " & _
                        " 1, 1, '" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "Material Master") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not insert Material header record!")
                        Exit Sub
                    End If
                    blnStockLevelDirty = True : blnRateListDirty = True
                Else
                    strQry = "Update MaterialMst Set " & _
                        " WorkFlowID = " & IIf(Trim(dtMaterial.Rows(0).Item("WorkFlowID")) = "" Or Trim(dtMaterial.Rows(0).Item("WorkFlowID")) = Trim(dtCategory.Rows(0).Item("WorkFlowID")), "null", "'" & dtMaterial.Rows(0).Item("WorkFlowID") & "'") & ", " & _
                        " PurchUnitID = " & IIf(Trim(dtMaterial.Rows(0).Item("PurchUnitID")) = "", "null", "'" & dtMaterial.Rows(0).Item("PurchUnitID") & "'") & ", " & _
                        " PurchUnitID2 =  " & IIf(Request("hdPurchaseUnitID") = "" Or Request("hdPurchaseUnitID") = Trim(dtMaterial.Rows(0).Item("PurchUnitID")), "null", "'" & Request("hdPurchaseUnitID") & "'") & ", " & _
                        " RMaterialID = " & IIf(Trim(dtMaterial.Rows(0).Item("RMaterialID")) = "", "null", "'" & dtMaterial.Rows(0).Item("RMaterialID") & "'") & ", " & _
                        " ItemNo =" & IIf(Trim(dtMaterial.Rows(0).Item("ItemNo")) = "", "null", "'" & dtMaterial.Rows(0).Item("ItemNo") & "'") & ", " & _
                        " CalFormulaID = " & IIf(Trim(dtMaterial.Rows(0).Item("CalFormulaID")) = "" OrElse Trim(dtMaterial.Rows(0).Item("CalFormulaID")) = Trim(dtCategory.Rows(0).Item("CalFormulaID")), "null", "'" & dtMaterial.Rows(0).Item("CalFormulaID") & "'") & ", "
                    For i = 1 To 50
                        strQry &= " Level" & i & "=" & IIf(Trim(dtMaterial.Rows(0).Item("Level" & i)) = "", "Null", "'" & Replace(Trim(dtMaterial.Rows(0).Item("Level" & i)), "'", "''") & "'") & ", "
                    Next
                    strQry &= " Remarks='" & Replace(dtMaterial.Rows(0).Item("Remarks"), "'", "''") & "', " & _
                              "  VendorID=" & IIf(Trim(dtMaterial.Rows(0).Item("VendorID")) = "", "null", "'" & dtMaterial.Rows(0).Item("VendorID") & "'") & ", " & _
                              "  recDirty = 1, recEnable = '" & dtMaterial.Rows(0).Item("recEnable") & "', " & _
                    " recUser ='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                    " Where pRowID='" & strpRowID & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "Material Master") < 0 Then
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not update Material header record!")
                        Exit Sub
                    End If
                End If
            End If
            ' --------------------------------------------------------------------

            ' --- Save Stock Level -----------------------------------------------
            If blnStockLevelDirty And Trim(strpRowID) <> "" Then
                If Not SaveStockLevel(strpRowID) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            ' --------------------------------------------------------------------
            ' --- Save Rate List--------------------------------------------------
            If blnRateListDirty And Trim(strpRowID) <> "" Then
                If Not SaveRateList(strpRowID) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If

            ' --- Save Raw Material List--------------------------------------------------
            If Trim(strpRowID) <> "" And blnRawMaterialDirty Then
                If Not SaveRawMaterialList() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If

            ' --- Save Process List--------------------------------------------------
            If Trim(strpRowID) <> "" And blnProcessListDirty Then
                If Not SaveProcessList() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            ' --------------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ' ===========================================================================================================

            FillDetail()
            intAction = 1
            ErrorCode2Msg("")
        End Sub
        Private Sub btnCopy_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnCopy.ServerClick
            Dim strOriginalRowID As String
            strOriginalRowID = strpRowID : strpRowID = "" : intMode = 1 : intAction = 0
            btnUpdate_ServerClick(sender, e)

            intMode = 0
            If intAction = 1 Then
                FillDetail()
            Else : strpRowID = strOriginalRowID
            End If
        End Sub
        Private Sub ErrorCode2Msg(ByVal int0ErrMsg As String)
            lblErrorMsg.Visible = IIf(Trim(int0ErrMsg) = "", False, True)
            lblErrorMsg.Text = Trim(int0ErrMsg)
        End Sub
#End Region

#Region " Get & Save Stock Level, Rate List And Process List"
        Private Function SaveStockLevel(ByVal strCompanyID As String) As Boolean
            If IsRMStock < 1 OrElse Not blnEditStockLevel OrElse IsNothing(dtStockLevel) Then Return True

            Dim i As Integer
            Dim strQry, strNewRowID, strNewColorID As String

            strNewRowID = ""

            For i = 0 To dtStockLevel.Rows.Count - 1
                If IsColor > 0 And Trim(dtStockLevel.Rows(i).Item("ColorID")) = "" And Trim(dtStockLevel.Rows(i).Item("ColorName")) <> "" Then
                    strNewColorID = ""
                    If Not FrontObject.SaveGenDef("010", "Color", Trim(dtStockLevel.Rows(i).Item("ColorName")), strNewColorID) Then Return False
                    dtStockLevel.Rows(i).Item("ColorID") = strNewColorID
                End If

                If Trim(dtStockLevel.Rows(i).Item("pRowID")) = "" Or intMode = 1 Then
                    If Val(dtStockLevel.Rows(i).Item("MinStock")) > 0 Then      ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("MaterialStockTable")
                        strQry = "Insert into MaterialStockTable (pRowID, LocID, MaterialID, ColorID, Width, MinStock, " & _
                            " recEnable, recDirty, recUser) " & _
                            " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strpRowID & "', " & _
                            " " & IIf(IsColor > 0 And Trim(dtStockLevel.Rows(i).Item("ColorID")) <> "", "'" & Trim(dtStockLevel.Rows(i).Item("ColorID")) & "'", "null") & ", " & _
                            " " & IIf(IsWidth > 0 And Val(dtStockLevel.Rows(i).Item("Width")) > 0, Val(dtStockLevel.Rows(i).Item("Width")), "null") & ", " & _
                            " " & Val(dtStockLevel.Rows(i).Item("MinStock")) & ", " & _
                            " 1, 1,'" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Insertion", "Stock Level") < 0 Then
                            ErrorCode2Msg("Could not insert the Stock Level record!")
                            Return False
                        End If
                    End If
                Else
                    If Val(dtStockLevel.Rows(i).Item("MinStock")) > 0 Then      ' Update
                        strQry = "Update MaterialStockTable set " & _
                            " ColorID = " & IIf(IsColor > 0 And Trim(dtStockLevel.Rows(i).Item("ColorID")) <> "", "'" & Trim(dtStockLevel.Rows(i).Item("ColorID")) & "'", "null") & ", " & _
                            " Width = " & IIf(IsWidth > 0 And Val(dtStockLevel.Rows(i).Item("Width")) > 0, Val(dtStockLevel.Rows(i).Item("Width")), "null") & ", " & _
                            " MinStock = " & Val(dtStockLevel.Rows(i).Item("MinStock")) & ", " & _
                            " recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtStockLevel.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Updation", "Stock Level") < 0 Then
                            ErrorCode2Msg("Could not update the Stock Level record!")
                            Return False
                        End If
                    Else                                                        ' Delete
                        strQry = "Delete MaterialStockTable " & _
                           " Where pRowID = '" & dtStockLevel.Rows(i).Item("pRowID") & "' "
                        If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Updation", "Stock Level") < 0 Then
                            ErrorCode2Msg("Could not delete the Stock Level record!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetStockLevel() As Boolean
            If IsRMStock < 1 OrElse Not blnEditStockLevel OrElse IsNothing(dtStockLevel) Then Return True
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer
            Dim blnDirty As Boolean
            If Trim(Request("hdStockLevel")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdStockLevel")), "~")
            If IsNothing(arrRowVal) Then Return False
            blnDirty = False
            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 5 Then ReDim Preserve arrVal(4)

                drDtl = dtStockLevel.Select("pRowID='" & Trim(arrVal(0)) & "' ")
                If drDtl.Length < 1 Then
                    drNewRow = dtStockLevel.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("ColorName") = Trim(arrVal(1))
                    drNewRow.Item("ColorID") = Trim(arrVal(2))
                    drNewRow.Item("Width") = Val(arrVal(3))
                    drNewRow.Item("MinStock") = Val(arrVal(4))
                    drNewRow.Item("recDirty") = 1
                    dtStockLevel.Rows.Add(drNewRow)
                    blnDirty = True
                Else
                    If drDtl(0).Item("ColorID") <> Trim(arrVal(2)) _
                            Or drDtl(0).Item("Width") <> Val(arrVal(3)) _
                            Or drDtl(0).Item("MinStock") <> Val(arrVal(4)) Then
                        drDtl(0).Item("ColorName") = Trim(arrVal(1))
                        drDtl(0).Item("ColorID") = Trim(arrVal(2))
                        drDtl(0).Item("Width") = Val(arrVal(3))
                        drDtl(0).Item("MinStock") = Val(arrVal(4))
                        drDtl(0).Item("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next
            Return blnDirty
        End Function

        Private Function SaveRateList(ByVal strCompanyID As String) As Boolean
            If IsRMStock < 1 OrElse Not blnEditRateList OrElse IsNothing(dtRateList) Then Return True
            Dim i As Integer
            Dim strQry, strNewRowID As String

            strNewRowID = ""
            For i = 0 To dtRateList.Rows.Count - 1
                If Trim(dtRateList.Rows(i).Item("pRowID")) = "" Or intMode = 1 Then
                    If Not IsDBNull(dtRateList.Rows(i).Item("EffectiveDate")) And Val(dtRateList.Rows(i).Item("Rate")) > 0 Then    ' Insert
                        strNewRowID = CommonFxn.GenerateNewID("RateList")
                        strQry = "Insert into RateList (pRowID, LocID, ItemID, MaterialID, OperationID, " & _
                            " AssoID, EffectiveDate, Rate, recEnable, recDirty, recUser) " & _
                            " Values ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " null, '" & strpRowID & "', null, " & _
                            " '" & Trim(dtRateList.Rows(i).Item("AssoID")) & "', " & _
                            " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtRateList.Rows(i).Item("EffectiveDate"), intDtFormat), intDtFormat) & ", " & _
                            " " & Val(dtRateList.Rows(i).Item("Rate")) & ", " & _
                            " 1, 1,'" & CommonFxn.User.ID & "') "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not insert the Rate List record!")
                            Return False
                        End If
                        dtRateList.Rows(i).Item("pRowID") = strNewRowID
                    End If
                Else
                    strNewRowID = dtRateList.Rows(i).Item("pRowID")
                    If Not IsDBNull(dtRateList.Rows(i).Item("EffectiveDate")) And Val(dtRateList.Rows(i).Item("Rate")) > 0 Then    ' Update
                        strQry = "Update RateList set " & _
                            " AssoID = '" & Trim(dtRateList.Rows(i).Item("AssoID")) & "', " & _
                            " EffectiveDate= " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtRateList.Rows(i).Item("EffectiveDate"), intDtFormat), intDtFormat) & ", " & _
                            " Rate = " & Val(dtRateList.Rows(i).Item("Rate")) & ", " & _
                            " recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & dtRateList.Rows(i).Item("pRowID") & "' And MaterialID = '" & strpRowID & "' "
                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update the Rate List record!")
                            Return False
                        End If
                    Else
                        If dtRateList.Rows(i).Item("pRowID") <> "" Then ' Delete
                            strQry = "Delete RateList " & _
                               " Where pRowID = '" & dtRateList.Rows(i).Item("pRowID") & "' And MaterialID = '" & strpRowID & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                ErrorCode2Msg("Could not delete the Rate List record!")
                                Return False
                            End If
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetRateList() As Boolean
            If IsRMStock < 1 OrElse Not blnEditRateList OrElse IsNothing(dtRateList) Then Return True

            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer
            Dim blnDirty As Boolean

            If Trim(Request("hdRateList")) = "" Then Return False

            arrRowVal = Split(Trim(Request("hdRateList")), "~")
            If IsNothing(arrRowVal) Then Return False
            blnDirty = False
            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 4 Then ReDim Preserve arrVal(3)

                drDtl = dtRateList.Select("pRowID='" & Trim(arrVal(0)) & "' ")
                If drDtl.Length < 1 Then
                    drNewRow = dtRateList.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("AssoID") = Trim(arrVal(1))
                    drNewRow.Item("EffectiveDate") = CommonFxn.DateCheck.GetStringToDate(arrVal(2), 0)
                    drNewRow.Item("Rate") = Trim(arrVal(3))
                    drNewRow.Item("recDirty") = 1
                    dtRateList.Rows.Add(drNewRow)
                    blnDirty = True
                Else
                    drDtl(0).Item("AssoID") = Trim(arrVal(1))
                    drDtl(0).Item("EffectiveDate") = CommonFxn.DateCheck.GetStringToDate(arrVal(2), 0)
                    drDtl(0).Item("Rate") = Trim(arrVal(3))
                    drDtl(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next
            Return blnDirty
        End Function
        Private Function SaveRawMaterialList() As Boolean
            Dim i As Integer
            Dim strQry As String

            For i = 0 To dtRawMaterialList.Rows.Count - 1
                If dtRawMaterialList.Rows(i).Item("recDirty") < 1 Then Continue For

                strQry = "Select RMaterialID From Material_RawMaterial " & _
                    " Where MaterialID = '" & strpRowID & "' " & _
                    "       And RMaterialID = '" & Trim(dtRawMaterialList.Rows(i).Item("RMaterialID")) & "' "
                ds = CommonFxn.GetData(strQry)

                If ds.Tables(0).Rows.Count < 1 Then
                    If dtRawMaterialList.Rows(i).Item("IsSelected") < 1 Then Continue For

                    strQry = "Insert into Material_RawMaterial (pRowID, LocID, MaterialID, RMaterialID, " & _
                        "  AddOnInfo, Rate,IsPercent,Qty, WastePage,NetQty, recDirty, recEnable, recAddDt, recUser, recDt, ediDt ) " & _
                        " Values( '" & CommonFxn.GenerateNewID("Material_RawMaterial") & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                        " '" & strpRowID & "'," & _
                        " '" & dtRawMaterialList.Rows(i).Item("RMaterialID") & "', " & _
                        " '" & dtRawMaterialList.Rows(i).Item("AddOnInfo") & "', " & _
                        " " & dtRawMaterialList.Rows(i).Item("Rate") & ", " & _
                        " '" & dtRawMaterialList.Rows(i).Item("IsPercent") & "', " & _
                        " '" & dtRawMaterialList.Rows(i).Item("Qty") & "', " & _
                        " " & dtRawMaterialList.Rows(i).Item("WastePage") & ", " & _
                        " " & dtRawMaterialList.Rows(i).Item("NetQty") & ", " & _
                        " 1, 1, getDate()," & _
                        " '" & CommonFxn.User.ID & "', getDate(), Null)"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Material Processes")
                        Return False
                    End If
                Else
                    If dtRawMaterialList.Rows(i).Item("IsSelected") = 1 Then
                        strQry = "Update Material_RawMaterial Set " & _
                            " RMaterialID = '" & dtRawMaterialList.Rows(i).Item("RMaterialID") & "', " & _
                            " AddOnInfo = '" & dtRawMaterialList.Rows(i).Item("AddOnInfo") & "', " & _
                            " Rate = " & dtRawMaterialList.Rows(i).Item("Rate") & ", " & _
                            " IsPercent = '" & dtRawMaterialList.Rows(i).Item("IsPercent") & "', " & _
                            " Qty = " & dtRawMaterialList.Rows(i).Item("Qty") & ", " & _
                            " WastePage = " & dtRawMaterialList.Rows(i).Item("WastePage") & ", " & _
                             " NetQty = " & dtRawMaterialList.Rows(i).Item("NetQty") & ", " & _
                            " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where MaterialID = '" & strpRowID & "'" & _
                            " And RMaterialID ='" & Trim(dtRawMaterialList.Rows(i).Item("RMaterialID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Raw Material ")
                            Return False
                        End If
                    Else
                        strQry = "Delete Material_RawMaterial " & _
                            " Where MaterialID = '" & strpRowID & "'" & _
                            " And RMaterialID ='" & Trim(dtRawMaterialList.Rows(i).Item("RMaterialID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete Raw Material")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetRawMaterialList() As Boolean
            Dim i As Integer
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean

            strTemp = Trim(Request("hdRawMaterial_Save"))
            If Trim(strTemp) = "" Then Return False

            arrTemp = Split(strTemp, "|~!")
            If IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "!~|")
                If Trim(arrVal(0)) = "" Then Continue For

                dr = dtRawMaterialList.Select("RMaterialID = '" & Trim(arrVal(0)) & "'")
                If dr.Length < 1 Then
                    Ndr = dtRawMaterialList.NewRow()
                    Ndr("RMaterialID") = Trim(arrVal(0))
                    Ndr("RawMaterialDescr") = Trim(arrVal(1))
                    Ndr("AddOnInfo") = Trim(arrVal(2))
                    Ndr("Rate") = Val(arrVal(3))
                    Ndr("IsPercent") = Val(arrVal(4))
                    Ndr("Qty") = Val(arrVal(5))
                    Ndr("WastePage") = Val(arrVal(6))
                    Ndr("IsSelected") = Val(arrVal(7))
                    Ndr("recDirty") = 1
                    Ndr("NetQty") = "0"
                    dtRawMaterialList.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("RMaterialID") = Trim(arrVal(0))
                    dr(0).Item("RawMaterialDescr") = Trim(arrVal(1))
                    dr(0).Item("AddOnInfo") = Trim(arrVal(2))
                    dr(0).Item("Rate") = Val(arrVal(3))
                    dr(0).Item("IsPercent") = Val(arrVal(4))
                    dr(0).Item("Qty") = Val(arrVal(5))
                    dr(0).Item("WastePage") = Val(arrVal(6))
                    dr(0).Item("IsSelected") = Val(arrVal(7))
                    dr(0).Item("recDirty") = 1
                    dr(0).Item("NetQty") = "0"
                    blnDirty = True
                End If
            Next
            Return blnDirty
        End Function

        Private Function SaveProcessList() As Boolean
            Dim i As Integer
            Dim strQry As String

            For i = 0 To dtProcessList.Rows.Count - 1
                If dtProcessList.Rows(i).Item("recDirty") < 1 Then Continue For

                strQry = "Select ProcessID From MaterialMstProcessDetail " & _
                    " Where MaterialID = '" & strpRowID & "' " & _
                    "       And ProcessID = '" & Trim(dtProcessList.Rows(i).Item("ProcessID")) & "' "
                ds = CommonFxn.GetData(strQry)

                If ds.Tables(0).Rows.Count < 1 Then
                    If dtProcessList.Rows(i).Item("IsSelected") < 1 Then Continue For

                    strQry = "Insert into MaterialMstProcessDetail (pRowID, LocID, MaterialID, SeqNo, " & _
                        " ProcessID, AddOnInfo, Rate, WastePage, recDirty, recEnable, recAddDt, recUser, recDt, ediDt ) " & _
                        " Values( '" & CommonFxn.GenerateNewID("MaterialMstProcessDetail") & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                        " '" & strpRowID & "'," & _
                        " " & dtProcessList.Rows(i).Item("SeqNo") & ", " & _
                        " '" & dtProcessList.Rows(i).Item("ProcessID") & "', " & _
                        " '" & dtProcessList.Rows(i).Item("AddOnInfo") & "', " & _
                        " " & dtProcessList.Rows(i).Item("Rate") & ", " & _
                        " " & dtProcessList.Rows(i).Item("WastePage") & ", " & _
                        " 1, 1, getDate()," & _
                        " '" & CommonFxn.User.ID & "', getDate(), Null)"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Material Processes")
                        Return False
                    End If
                Else
                    If dtProcessList.Rows(i).Item("IsSelected") = 1 Then
                        strQry = "Update MaterialMstProcessDetail Set " & _
                            " SeqNo = " & dtProcessList.Rows(i).Item("SeqNo") & ", " & _
                            " AddOnInfo = '" & dtProcessList.Rows(i).Item("AddOnInfo") & "', " & _
                            " Rate = " & dtProcessList.Rows(i).Item("Rate") & ", " & _
                            " WastePage = " & dtProcessList.Rows(i).Item("WastePage") & ", " & _
                            " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where MaterialID = '" & strpRowID & "'" & _
                            " And ProcessID ='" & Trim(dtProcessList.Rows(i).Item("ProcessID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Material Processes")
                            Return False
                        End If
                    Else
                        strQry = "Delete MaterialMstProcessDetail " & _
                            " Where MaterialID = '" & strpRowID & "'" & _
                            " And ProcessID ='" & Trim(dtProcessList.Rows(i).Item("ProcessID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete Material Process")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetProcessList() As Boolean
            Dim i As Integer
            Dim strTemp, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean

            strTemp = Trim(Request("hdMaterialProcess_Save"))
            If Trim(strTemp) = "" Then Return False

            arrTemp = Split(strTemp, "|~!")
            If IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "!~|")
                If Trim(arrVal(0)) = "" Then Continue For

                dr = dtProcessList.Select("ProcessID = '" & Trim(arrVal(0)) & "'")
                If dr.Length < 1 Then
                    Ndr = dtProcessList.NewRow()
                    Ndr("SeqNo") = i + 1
                    Ndr("ProcessID") = Trim(arrVal(0))
                    Ndr("ProcessDescr") = Trim(arrVal(1))
                    Ndr("AddOnInfo") = Trim(arrVal(2))
                    Ndr("Rate") = Val(arrVal(3))
                    Ndr("WastePage") = Val(arrVal(4))
                    Ndr("IsSelected") = Val(arrVal(5))
                    Ndr("recDirty") = 1
                    dtProcessList.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("SeqNo") = i + 1
                    dr(0).Item("ProcessID") = Trim(arrVal(0))
                    dr(0).Item("ProcessDescr") = Trim(arrVal(1))
                    dr(0).Item("AddOnInfo") = Trim(arrVal(2))
                    dr(0).Item("Rate") = Val(arrVal(3))
                    dr(0).Item("WastePage") = Val(arrVal(4))
                    dr(0).Item("IsSelected") = Val(arrVal(5))
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next
            Return blnDirty
        End Function
       
#End Region

#Region "Client Side Script"
        Protected Function BuildClientSideScript_RateList() As String
            If IsRMStock < 1 OrElse IsNothing(dtRateList) Then Return ""
            Dim strSomeScript, strPRowID, strAssoID, strAssoName, strEffectiveDate, strRate As String
            Dim intCount As Integer
            strSomeScript = "" : strPRowID = "" : strAssoID = "" : strEffectiveDate = "" : strRate = "" : strAssoName = ""

            '' ---------- Initialize JS --------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("RateListJS", "Scripts/RateList.js")
            strSomeScript &= "RateList_setVars(" & IIf(blnEditRateList, 2, 0) & ", " & CommonFxn.User.ScreenType & "," & IsRMStock & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Add Items ------------------------------------------------------------------------

            For intCount = 0 To dtRateList.Rows.Count - 1
                strPRowID = Trim(dtRateList.Rows(intCount).Item("pRowID"))
                strAssoID = Trim(dtRateList.Rows(intCount).Item("AssoID"))
                strAssoName = IIf(Not IsDBNull(Trim(dtRateList.Rows(intCount).Item("AssoName"))), dtRateList.Rows(intCount).Item("AssoName"), " ")
                strEffectiveDate = CommonFxn.DateCheck.DateToString(dtRateList.Rows(intCount).Item("EffectiveDate"), 0)
                strRate = Format(dtRateList.Rows(intCount).Item("Rate"), "###0.00")

                strSomeScript &= "RateList_addItem('" & strPRowID & "','" & strAssoID & "' , '" & strEffectiveDate & "', '" & strRate & "' , '" & strAssoName & "');" & vbNewLine
            Next

            If intCount < 1 Then strSomeScript &= "RateList_Add();" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "RateList_SetIndex(RateList_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_StockLevel() As String
            If IsRMStock < 1 OrElse IsNothing(dtStockLevel) Then Return ""
            Dim strSomeScript, strPRowID, strColorID, strColorName, strWidth, strMinStock As String
            Dim intCount As Integer
            strSomeScript = "" : strPRowID = "" : strColorID = "" : strColorName = "" : strWidth = "" : strMinStock = ""

            '' ---------- Initialize JS --------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("StockLevelJS", "Scripts/StockLevel.js")
            strSomeScript &= "StockLevel_setVars(" & IIf(blnEditStockLevel, 2, 0) & ", " & CommonFxn.User.ScreenType & ", " & _
                            "" & IsColor & "," & IsWidth & "," & CommonFxn.User.ContactType & "," & IsRMStock & ");" & vbNewLine
            '' --------------------------------------------------------------------------------------------- 

            '' ---------- Add Items ------------------------------------------------------------------------
            For intCount = 0 To dtStockLevel.Rows.Count - 1
                strPRowID = Trim(dtStockLevel.Rows(intCount).Item("pRowID"))
                strColorID = Trim(dtStockLevel.Rows(intCount).Item("ColorID"))
                strColorName = Replace(Trim(dtStockLevel.Rows(intCount).Item("ColorName")), "'", "&#39;")
                strWidth = Format(dtStockLevel.Rows(intCount).Item("Width"), "0.####")
                strMinStock = Format(dtStockLevel.Rows(intCount).Item("MinStock"), "0.####")
                strSomeScript &= "StockLevel_addItem('" & strPRowID & "','" & strColorID & "','" & strColorName & "','" & strWidth & "','" & strMinStock & "');" & vbNewLine
            Next
            If intCount < 1 Then strSomeScript &= "StockLevel_Add();" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            '' ---------- Set Index ------------------------------------------------------------------------
            strSomeScript &= "StockLevel_SetIndex(StockLevel_Heading_Rows);" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_RawMaterial() As String
            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("RawMaterialJS", "Scripts/RawMaterialDetails.js")
            strSomeScript &= "RawMaterial_setVars(2, " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------            
            For iLoop = 0 To dtRawMaterialList.Rows.Count - 1

                strSomeScript &= "RawMaterial_addItem( " _
                    & " '" & Trim(dtRawMaterialList.Rows(iLoop).Item("RMaterialID")) & "', " _
                    & " '" & Replace(Trim(dtRawMaterialList.Rows(iLoop).Item("RawMaterialDescr")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtRawMaterialList.Rows(iLoop).Item("AddOnInfo")), "'", "&#39;") & "', " _
                    & " " & Trim(dtRawMaterialList.Rows(iLoop).Item("Rate")) & ", " _
                    & " " & Val(dtRawMaterialList.Rows(iLoop).Item("IsPercent")) & ", " _
                    & " " & Trim(dtRawMaterialList.Rows(iLoop).Item("Qty")) & ", " _
                    & " " & Trim(dtRawMaterialList.Rows(iLoop).Item("WastePage")) & ", " _
                     & " " & Trim(dtRawMaterialList.Rows(iLoop).Item("NetQty")) & ", " _
                    & " 1);" & vbNewLine
            Next
            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "RawMaterial_SetIndex(RawMaterial_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
        Protected Function BuildClientSideScript_MaterialProcess() As String
            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("MaterialProcessJS", "Scripts/MaterialProcess.js")
            strSomeScript &= "MaterialProcess_setVars(2, " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data ---------------------------------------------------------------------------------            
            For iLoop = 0 To dtProcessList.Rows.Count - 1

                strSomeScript &= "MaterialProcess_addItem( " _
                    & " '" & Trim(dtProcessList.Rows(iLoop).Item("ProcessID")) & "', " _
                    & " '" & Replace(Trim(dtProcessList.Rows(iLoop).Item("ProcessDescr")), "'", "&#39;") & "', " _
                    & " '" & Replace(Trim(dtProcessList.Rows(iLoop).Item("AddOnInfo")), "'", "&#39;") & "', " _
                    & " " & Trim(dtProcessList.Rows(iLoop).Item("Rate")) & ", " _
                    & " " & Trim(dtProcessList.Rows(iLoop).Item("WastePage")) & ", " _
                    & " 1);" & vbNewLine
            Next
            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "MaterialProcess_SetIndex(MaterialProcess_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.MaterialEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('MATERIALENTRY', MaterialEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ----- Load Combo Arrays -----------------------------------------
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("050"), "Unit", False))

            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            If IsRMStock > 0 Then
                '' ---- Currency Conversion ---------------------------------------------
                sbScript.Append(BuildClientSideScript_RateList())
                '' ----------------------------------------------------------------------

                '' ---- Stock Level -----------------------------------------------------
                sbScript.Append(BuildClientSideScript_StockLevel())
                '' ----------------------------------------------------------------------
            End If

            '' ---- Raw Material List -------------------------------------
            sbScript.Append(BuildClientSideScript_RawMaterial())
            '' ----------------------------------------------------------------------
            '' ---- Material Process -------------------------------------
            sbScript.Append(BuildClientSideScript_MaterialProcess())
            '' ----------------------------------------------------------------------

            '' ---- Call Submit -----------------------------------------------------
            sbScript.Append(" function callsubmit() { " & vbNewLine)
            sbScript.Append("   if(GetObjectByID('hdpRowID') == null) return false;" & vbNewLine)
            sbScript.Append("   var str='', i; " & vbNewLine)
            sbScript.Append("   for(i=1;i<=50;i++) { " & vbNewLine)
            sbScript.Append("       str = str + GetValueByID('txtLevel' + i);" & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('At Least Define One Description !'); " & vbNewLine)
            sbScript.Append("       return false; " & vbNewLine)
            sbScript.Append("   } " & vbNewLine)
            If IsRMStock > 0 Then
                If IsColor + IsWidth > 0 Then
                    sbScript.Append("   if(!StockLevel_Save()) return false; " & vbNewLine)
                End If
                sbScript.Append("   if(!RateList_SaveCurrency()) return false; " & vbNewLine)
            End If
            sbScript.Append("   if(!RawMaterial_Save()) return false; " & vbNewLine)
            sbScript.Append("   return true; " & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Edit General Definition -----------------------------------------
            sbScript.Append("function EditGenDef(jGenID) {" & vbNewLine)

            If CommonFxn.User.ContactType > 0 Then sbScript.Append("return;" & vbNewLine)

            sbScript.Append("   switch (jGenID) {" & vbNewLine)
            sbScript.Append("       case 'TA' :     // T n A Master" & vbNewLine)
            sbScript.Append("           window.open(" & Chr(39) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Tna/TnaNav.aspx?OptionID=301064000&ActivityCalendarType=05&intmode=2" & Chr(39) & ");" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("       default :" & vbNewLine)
            sbScript.Append("           jsCallMasterForm(jGenID);" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            '' ---- Call Vendor -----------------------------------------------------
            sbScript.Append("function CallVendor(jGenID, jRowID, jType) {" & vbNewLine)
            sbScript.Append("   switch(jGenID) {" & vbNewLine)
            sbScript.Append("       case 'ASSONAV':" & vbNewLine)
            sbScript.Append("           jsCallMasterForm('ASSR', jType);" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("       case 'ASSOENTRY':" & vbNewLine)
            sbScript.Append("           if (IsBlank(jRowID)) jRowID = GetValueByID('hdVendorID');" & vbNewLine)
            sbScript.Append("           if (IsBlank(jRowID)) return;" & vbNewLine)
            sbScript.Append("           jsCallMasterForm('VEN', jRowID);" & vbNewLine)
            sbScript.Append("           break;" & vbNewLine)
            sbScript.Append("   }" & vbNewLine)
            sbScript.Append("} " & vbNewLine)
            '' ----------------------------------------------------------------------

            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intAction = 1 Then
                sbScript.Append("   SetParentValueByID('hdMatID', '', '" & strpRowID & "');" & vbNewLine)
                sbScript.Append("   if (GetParentObjectByID('btnPageGo') != null) " & vbNewLine)
                sbScript.Append("       SetParentAttributeByID('btnPageGo', '', 'click', '');" & vbNewLine)
                sbScript.Append("   else SetParentAttributeByID('btnSearchGo', '', 'click', '');" & vbNewLine)
                sbScript.Append("   CloseME();" & vbNewLine)
            End If
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(900, screen.availHeight-20, true);" & vbNewLine)
            End If
           sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" FillComboFromArray('cboUnit', UnitArray, 'hdUnitID',''); " & vbNewLine)
            sbScript.Append(" FillComboFromArray('cboPurchaseUnit', UnitArray, 'hdPurchaseUnitID','-Same as Unit-'); " & vbNewLine)
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub

#End Region
    End Class

End Namespace
