Imports System.IO

Namespace BuyerEaseBH

    Partial Class CatalogItemEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public intExShowNoShow As FrontCommon.FormContentShow
        Public ds, dsAsso As DataSet
        Public dtHdr, dtMatrix, dtSetSizes, dtItemSizes, dtStockLevel, dtRateList, dtCostsheet, dtFormConfig As DataTable

        Public strProdID, strpRowID, strOptionID, strImageFileName, strSizeID, strParam, strReturnField, arr(), strAuditLog, strSizeCombo As String
        Public intDtFormat, intMode, intSaveSuccess, IsSet, IsColor, IsSize, IsFGStock As Integer
        Public blnEditItem, blnEditStockLevel, blnViewStockLevel, blnEditRateList, blnViewRateList, blnEditCostsheet, blnViewCostsheet As Boolean
        Dim blnCanApprove, blnColorChanged, blnVendorsOverhead As Boolean
        Dim path As String

        '--------------------------------------------------------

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

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(CatalogItemEntry))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)
            '--------------------------------------------------------

            strOptionID = Trim(Request("OptionID"))
            strpRowID = Trim(Request("pRowID"))
            intMode = Val(Request("intMode"))
            strProdID = Trim(Request("ProdID"))
            strParam = Trim(Request("Param"))
            strReturnField = Trim(Request("ReturnField"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            If Trim(Request("hdStyleRowID")) <> "" Then strpRowID = Trim(Request("hdStyleRowID"))

            If Not LoadData() Then Response.Redirect(CommonFxn.GErrorPage)

            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")

            btnRemove.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the selected item(s) ') ")
            Me.Title = "Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadData() As Boolean
            Dim strQry As String
            'Dim strQry1 As String
            Dim drStyle As DataRow
            Dim intLoop As Integer

            IsFGStock = 1
            '------- Check If FG Inventory is applicable -------------------
            intLoop = CommonFxn.GetValidationValue(45)
            IsFGStock = IIf(intLoop = 1 Or intLoop = 2, 1, 0)
            '---------------------------------------------------------------

            ' -- Load Style Header ------------------------------------------- 
            strQry = "Select Itm.pRowID, ISNULL(Itm.ItemNo,'') As ItemNo, " & _
                " ISNULL(Itm.ProdID, '') As ProdID, ISNULL(GenP.MainDescr,'') As ProdDescr, ISNULL(GenP.Abbrv,'__') As ProdAbbrv,  " & _
                " ISNULL(GenP.ChrVal3, '') As SubCatgID, ISNULL(GenSC.MainDescr,'') As SubCatgDescr, " & _
                " ISNULL(GenSC.ChrVal1,'') As CatgID, ISNULL(GenC.MainDescr,'') As CatgDescr, " & _
                " ISNULL(Itm.SourceType,'') As SourceType, ISNULL(Itm.SourceID, '') As SourceID, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Itm.ItemDate) ItemDate,ISNULL(Itm.ItemPrice,0) As ItemPrice, " & _
                " ISNULL(Itm.RetantionDays, 0) As RetentionDays, ISNULL(Itm.LeadDays, 0) As LeadDays, " & _
                " ISNULL(Itm.ItemDescr, '') As ItemDescr, ISNULL(Itm.Qty, 0) As Qty, " & _
                " ISNULL(Itm.BaseMatID,'') As BaseMatID,ISNULL(Itm.ItemRemarks,'') As ItemRemarks, " & _
                " ISNULL(mm.CategoryID,'') As BaseMat, ISNULL(mm.ItemDescr,'') As BaseMatDescr, " & _
                " ISNULL(Itm.ComposID,'') As ComposID, ISNULL(GenComp.MainDescr,'') As CompDescr, " & _
                " ISNULL(GenP.numVal3,0) As IsSize, Itm.Weight, Itm.cbm,Itm.weightunit, " & _
                " ISNULL(Itm.ImageName,'') as ImageName, ISNULL(ah.Name,'') As SourceName, " & _
                " ISNULL(Itm.ImageExtn,'') as ImageExtn, ISNULL((Select Top 1 ft.FileIcon From FileTypes ft Where ft.FileExtn = Upper(Itm.ImageExtn)),'') As FileIcon, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Itm.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Itm.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName, Itm.recDirty, Itm.recEnable, ISNULL(Itm.Status,0) As Status, " & _
                " ISNULL(GenP.NumVal2,0) As IsColor, ISNULL(Itm.UnitID,'') As UnitID, " & _
                " (Select count(*) from AssoColor where AssoID='" & strpRowID & "' And AssoType='11' ) as Count, " & _
                " ISNULL(GenP.NumVal2,0) As IsColor, ISNULL(GenP.NumVal3,0) As IsSize, IsNull(ah.AssoType,'') As  SourceAssoType " & _
                " From CatalogItemMst Itm " & _
                " Left outer join GenMst GenP On Genp.pGenRowID = Itm.ProdID And GenP.GenID ='035' " & _
                " Left outer join GenMst GenSC On GenSC.pGenRowID = GenP.ChrVal3 And GenSC.GenID ='020' " & _
                " Left outer join GenMst GenC On GenC.pGenRowID = GenSC.ChrVal1 And GenC.GenID ='015' " & _
                " Left outer join GenMst GenComp On GenComp.pGenRowID = Itm.ComposID " & _
                " Left outer join vwMaterialMst mm On mm.pRowID = Itm.BaseMatID " & _
                " Left outer join UserMaster um On um.pUserID = Itm.recUser " & _
                " Left outer join AssoHeader ah On ah.pRowID = Itm.SourceID " & _
                " Where Itm.pRowID = '" & strpRowID & "'"

            ds = CommonFxn.GetData(strQry)
            dtHdr = ds.Tables(0)

            If dtHdr.Rows.Count > 0 Then
                intMode = 0
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))

            Else
                ' -- Get Catg & SubCatg --------------------------------
                strQry = "Select ISNULL(gdC.pGenRowID,'') As CategoryID, ISNULL(gdC.MainDescr,'') As CategoryDescr, " & _
                    " ISNULL(gdS.pGenRowID,'') As SubCategoryID, ISNULL(gdS.MainDescr,'') As SubCategoryDescr, " & _
                    " gdP.pGenRowID As ProductID, gdP.MainDescr As ProductDescr, gdP.NumVal1 As SetNo, ISNULL(gdP.Abbrv,'__') As ProdAbbrv, " & _
                    " gdP.NumVal2 As IsColor, gdP.NumVal3 As IsSize, ISNULL(gdP.chrVal1,'') As UnitID " & _
                    " From GenMst gdP " & _
                    " Left Join GenMst gdS on gdS.GenID ='020' and gdS.pGenRowID = gdP.chrVal3 " & _
                    " Left Join GenMst gdC on gdC.GenID ='015' and gdC.pGenRowID = gdS.chrVal1 " & _
                    " Where gdP.GenID ='035' and gdP.pGenRowID = '" & strProdID & "' "
                ds = CommonFxn.GetData(strQry)
                If ds.Tables(0).Rows.Count < 1 Then Return False
                ' ------------------------------------------------------

                intMode = 1
                strpRowID = ""
                drStyle = dtHdr.NewRow()
                drStyle("pRowID") = ""
                drStyle("ItemNo") = ""
                drStyle("BaseMatID") = ""
                drStyle("BaseMat") = ""
                drStyle("BaseMatDescr") = ""
                drStyle("ComposID") = ""
                drStyle("CompDescr") = ""
                drStyle("SourceID") = ""
                drStyle("SourceType") = 1
                drStyle("SourceName") = ""
                drStyle("ItemDate") = Now.Date
                drStyle("ItemPrice") = 0
                drStyle("RetentionDays") = 0
                drStyle("LeadDays") = 0
                drStyle("ItemRemarks") = ""
                drStyle("IsColor") = 0
                drStyle("UnitID") = ds.Tables(0).Rows(0).Item("UnitID")
                drStyle("ItemDescr") = ""
                drStyle("ImageName") = ""
                drStyle("ProdID") = strProdID
                drStyle("SubCatgID") = Trim(ds.Tables(0).Rows(0).Item("SubCategoryID"))
                drStyle("CatgID") = Trim(ds.Tables(0).Rows(0).Item("CategoryID"))
                drStyle("ProdDescr") = Trim(ds.Tables(0).Rows(0).Item("ProductDescr"))
                drStyle("SubCatgDescr") = Trim(ds.Tables(0).Rows(0).Item("SubCategoryDescr"))
                drStyle("CatgDescr") = Trim(ds.Tables(0).Rows(0).Item("CategoryDescr"))
                drStyle("ProdAbbrv") = Trim(ds.Tables(0).Rows(0).Item("ProdAbbrv"))
                drStyle("IsColor") = Val(ds.Tables(0).Rows(0).Item("IsColor"))
                drStyle("IsSize") = Val(ds.Tables(0).Rows(0).Item("IsSize"))
                drStyle("Qty") = 0
                drStyle("Status") = 0
                drStyle("Weight") = 0
                drStyle("CBM") = 0
                drStyle("WeightUnit") = 0
                drStyle("recDt") = Now.Date
                drStyle("recAddDt") = Now.Date
                drStyle("recUserName") = CommonFxn.User.Name
                drStyle("Count") = 0

                ' ---- Populate Descr ----------------------------------
                Dim arrParam() As String
                arrParam = Split(strParam, "!~|")
                drStyle("SourceID") = arrParam(0)
                If arrParam.Length > 1 Then drStyle("ItemDescr") = Replace(Replace(Replace(Replace(arrParam(1), "_", " "), Chr(251), Chr(34)), "$!", "&"), "~$", "?")
                ' ------------------------------------------------------
                dtHdr.Rows.Add(drStyle)
            End If
            ' ===========================================================================================================
            IsColor = Val(dtHdr.Rows(0).Item("IsColor"))
            If strProdID = "" Then strProdID = dtHdr.Rows(0).Item("ProdID")

            If Not Page.IsPostBack Then
                FrontObject.FillGenDef(cboUnit, "050", "", "")
                FrontObject.FindDropDown(cboUnit, dtHdr.Rows(0).Item("UnitID"))
            End If
            ' ===========================================================================================================

            Dim strFileName, strFilePath As String
            strFileName = Trim(dtHdr.Rows(0).Item("ImageName"))
            strFilePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) _
             & "CatalogImages\" & strFileName
            If Trim(strFileName) <> "" And UCase(Dir(strFilePath)) = UCase(strFileName) Then
                strImageFileName = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                 & "CatalogImages/" & strFileName
            End If



            ' ===== If Set, Load Sub Item Details =======================================================================
            'LoadItemMatrix()
            ' ===========================================================================================================

            ' ===== If Stock, Load Stock Level Details ==================================================================
            LoadStockLevel()
            ' ===========================================================================================================

            ' ===== Load Style Costsheet Componenets ====================================================================
            '            LoadStyleCostsheet()
            ' ===========================================================================================================

            ' == Check User Rights ======================================================================================
            blnCanApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnEditItem = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")

            blnEditRateList = False : blnEditStockLevel = False : blnEditCostsheet = False
            blnViewRateList = False : blnViewStockLevel = False : blnViewCostsheet = False

            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001") Then Return False
                blnEditItem = True
            Else
                intMode = IIf(blnEditItem And dtHdr.Rows(0).Item("Status") <> 3, 2, 0)
                If dtHdr.Rows(0).Item("Status") <> 3 Then
                    blnEditRateList = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "013")
                    blnEditStockLevel = True     'CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "014")
                    blnEditCostsheet = True     ' CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "015")
                End If

                blnViewRateList = blnEditRateList Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "017")
                blnViewStockLevel = blnEditStockLevel Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "018")
                blnViewCostsheet = blnEditCostsheet Or CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "019")
            End If

            btnUpdate.Visible = intMode > 0 Or blnEditRateList Or blnEditStockLevel Or blnEditCostsheet
            btnCopy.Visible = intMode > 0 And Trim(strpRowID) <> ""
            btnApprove.Visible = dtHdr.Rows(0).Item("Status") <> 3 And blnCanApprove
            btnRework.Visible = dtHdr.Rows(0).Item("Status") = 3 And blnCanApprove
            btnRemImage.Visible = intMode > 0 And Trim(strpRowID) <> "" And Trim(strImageFileName) <> ""
            cboUnit.Enabled = intMode > 0 And cboUnit.Items.Count > 1
            ' ===========================================================================================================

            Return True
        End Function
   #End Region

#Region " Display Data "
#Region " Display Item Color "
        Public Sub DisplayItemColorHTC()
            If IsFGStock < 1 Or Not blnViewStockLevel Then Exit Sub

            If IsNothing(dtStockLevel) Then Exit Sub

            Dim intCount1 As Integer
            Dim strValue, strValue1, strValueimg, strPathFxn As String


            '' --- Put Heading ---------------------------
            strValue = "Sr. " _
                & IIf(IsColor >= 0, "|<a class=""AncHomePage XXSmall"" href=javascript:EditGenDef(""010"","""")>Color†</a>", "") _
                & "|Image | Remove"
            Response.Write("tblItemColor.heading = '" & strValue & "';" & vbNewLine)
            '' -------------------------------------------

            For intCount1 = 0 To dtStockLevel.Rows.Count - 1
                strValue1 = IIf(Trim(dtStockLevel.Rows(intCount1).Item("pRowID")) = "", "New " & intCount1, Trim(dtStockLevel.Rows(intCount1).Item("pRowID")))

                strValue = "&nbsp;" _
                    & "|" & dtStockLevel.Rows(intCount1).Item("ColorID") _
                    & "|" & Replace(Trim(dtStockLevel.Rows(intCount1).Item("ColorName")), "'", "&#39;")
                If dtStockLevel.Rows(intCount1).Item("ImageName") <> "" Then
                    strValueimg = Trim(dtStockLevel.Rows(intCount1).Item("ImageName"))
                    strPathFxn = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) & "CatalogImages/"
                End If
                Response.Write("tblItemColor.addItem('" & strValue & "', '" & strValue1 & "', '" & strValueimg & "','" & strPathFxn & "'," & IIf(blnEditStockLevel, 2, 0) & "," & IsColor & ");" & vbNewLine)
                'Response.Write("tblItemColor.addItem('" & strValue & "', '" & strValue1 & "', " & IIf(blnEditStockLevel, 2, 0) & "," & IsColor & ", " & IsSize & ", '" & Replace(strSizeCombo, "'", "&#39;") & "');" & vbNewLine)

            Next
            If dtStockLevel.Rows.Count < 0 Then
                Response.Write("AddStockLevel(0);" & vbNewLine)
            End If
        End Sub
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetColorID(ByVal strColorDescr As String) As String
            FrontObject = New FrontCommon(HttpContext.Current.Session("CommonFxn"))
            GetColorID = FrontObject.MapGenDef("010", strColorDescr)
        End Function
#End Region

#Region " Display Item Matrix "
        Public Sub DisplayItemMatrix()
            If IsSet = 0 Or Trim(strpRowID) = "" Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")
            ' ------- Item Matrix ------------------------------------
            Response.Write("<tr class='silver' height='22'>")
            Response.Write("<td nowrap class='BorderLeftSilver BorderTopSilver' colspan='5'>")
            Response.Write("&nbsp;<a name='Matrix' class='questions Bold SmallCaps'>Item Matrix</a>&nbsp;</td>")
            Response.Write("<td nowrap class='BorderRightSilver BorderTopSilver' align='right'>")
            If intMode <> 0 Then
                Response.Write("<input type='button' value='Add' class='InputTopButton AncHomePage' style='width: 60px;height: 20px' id='btnAddMatrix' name='btnAddMatrix' onclick='addMatrix()' />")
            End If
            Response.Write("&nbsp;</td>")
            Response.Write("</tr>")
            Response.Write("<tr>")
            Response.Write("<td colspan='6' nowrap class='BorderLeftSilver BorderRightSilver BorderBottomSilver silver'>")
            Response.Write("<table CLASS='MultiListBoxItemMatrix' name='tblItemMatrix' ID='tblItemMatrix' onload='LoadItemMatrix()' onSelect='SelectItemMatrix()' WIDTH='100%'  font='Arial' cellpadding='2' cellspacing='0' border='1' bordercolor='silver'></table>")
            Response.Write("</td>")
            Response.Write("</tr>")
            Response.Write("<tr><td nowrap colspan='6' class='FourPx'>&nbsp;</td></tr>")
            ' --------------------------------------------------------
            Response.Write("</table>")
        End Sub
        Public Sub DisplayItemMatrixHTC()
            Dim intRowLoop, intColLoop As Integer
            Dim strValueID, strValueDescr, strSizeString, strSizeComboString, strRowString As String
            Dim drSz() As DataRow

            If IsSet = 0 Or Trim(strpRowID) = "" Then Exit Sub

            ' ===== Put Heading =======================================================================================
            strValueDescr = "&nbsp;|Item No.|Category|Sub Category|Product|Quantity"
            For intColLoop = 0 To dtSetSizes.Rows.Count - 1
                strValueDescr &= "|" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeDescr")) _
                    & "<input type=hidden name=hdSetSizeID" & intColLoop & " id=hdSetSizeID" & intColLoop & " value=" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & ">"
            Next
            strValueDescr &= "|Remove"
            Response.Write("tblItemMatrix.heading = '" & strValueDescr & "';" & vbNewLine)
            ' ===== End - Put Heading =================================================================================

            ' ===== Put Details =======================================================================================
            For intRowLoop = 0 To dtMatrix.Rows.Count - 1

                strSizeComboString = FrontObject.GetSizesForAnItem(dtMatrix.Rows(intRowLoop).Item("ItemID"))

                strSizeString = ""
                For intColLoop = 0 To dtSetSizes.Rows.Count - 1
                    drSz = dtItemSizes.Select("ItemMatrixRowID = '" & Trim(dtMatrix.Rows(intRowLoop).Item("pRowID")) & "' " & _
                        " And SetSizeID = '" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID")) & "'")
                    If drSz.Length > 0 Then
                        strSizeString &= "|" & Trim(drSz(0).Item("ItemSizeID"))
                    ElseIf InStr(strSizeComboString, "~" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID"))) > 0 Then
                        strSizeString &= "|" & Trim(dtSetSizes.Rows(intColLoop).Item("SizeID"))
                    ElseIf InStr(strSizeComboString, "~" & Trim(dtMatrix.Rows(intRowLoop).Item("DefaultSizeID"))) > 0 Then
                        strSizeString &= "|" & Trim(dtMatrix.Rows(intRowLoop).Item("DefaultSizeID"))
                    Else
                        strSizeString &= "|"
                    End If
                Next

                strValueDescr = "|" & FrontObject.removeZeros(dtMatrix.Rows(intRowLoop).Item("ItemNo"), 2) _
                    & "|" & Replace(dtMatrix.Rows(intRowLoop).Item("CatgDescr"), "'", "&#39;") _
                    & "|" & Replace(dtMatrix.Rows(intRowLoop).Item("SubCategory"), "'", "&#39;") _
                    & "|" & Replace(dtMatrix.Rows(intRowLoop).Item("Product"), "'", "&#39;") _
                    & "|" & Format(dtMatrix.Rows(intRowLoop).Item("Qty"), 0) _
                    & strSizeString _
                    & "|" & dtMatrix.Rows(intRowLoop).Item("RemoveFlag")
                strValueID = IIf(Trim(dtMatrix.Rows(intRowLoop).Item("pRowID")) = "", "New " & intRowLoop, Trim(dtMatrix.Rows(intRowLoop).Item("pRowID")))

                strRowString = "'" & strValueDescr & "', " _
                    & "'" & dtMatrix.Rows(intRowLoop).Item("ItemID") & "',  " _
                    & "'" & strValueID & "',  " _
                    & "" & intMode & ",  " _
                    & "" & dtSetSizes.Rows.Count & ",  " _
                    & "'" & Replace(Replace(strSizeComboString, "|", "#%$"), "'", "&#39;") & "'"
                Response.Write("tblItemMatrix.addItem(" & strRowString & ");" & vbNewLine)
            Next
            ' ===== End - Put Details =================================================================================

            Response.Write("if(tblItemMatrix.records>0) tblItemMatrix.listIndex = 1;" & vbNewLine)
        End Sub
#End Region

#End Region

#Region " Save Data "
        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strItemNo As String
            Dim blnUniqueItemDs, blnHdrDirty, blnDtlDirty, blnStockLevelDirty, blnRateListDirty As Boolean

            blnUniqueItemDs = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~11~16")) > 0
            ' -- Get Form Values to Datatables --------------------------
            blnHdrDirty = False : blnDtlDirty = False : blnStockLevelDirty = False : blnRateListDirty = False
            If blnEditItem Or Trim(strpRowID) = "" Then
                blnHdrDirty = GetStyleHeader()
            End If
            If IsFGStock > 0 Then
                If blnEditStockLevel Then blnStockLevelDirty = GetStockLevel()
            End If
            ' ------------------------------------------------------------

            ' -- Server side validations --------------------------------
            If blnEditItem And Trim(dtHdr.Rows(0).Item("SourceID")) <> "" Then
                strQry = " Select pRowID From CatalogItemMst " & _
                    " Where pRowID <> '" & strpRowID & "' " & _
                    " And SourceID = '" & Replace(dtHdr.Rows(0).Item("SourceID"), "'", "''") & "' " & _
                    " And ItemDescr = '" & Replace(dtHdr.Rows(0).Item("ItemDescr"), "'", "''") & "' "
                ds = CommonFxn.GetData(strQry)

                If ds.Tables(0).Rows.Count > 0 Then
                    If blnUniqueItemDs Then
                        ErrorCode2Msg("Duplicate Item Description!")
                    Else
                        ErrorCode2Msg("Item Code already Exists!")
                    End If
                    Exit Sub
                End If
            End If
            ' ------------------------------------------------------------

            ' == Save DataTable to Database ===========================================================================
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' Save Header Information
            If strpRowID = "" Then
                strpRowID = CommonFxn.GenerateNewID("CatalogItemMst")
                strItemNo = CommonFxn.GenerateNewCode("CatalogItemMst", "ItemNo", Mid(UCase(Trim(dtHdr.Rows(0).Item("ProdAbbrv"))), 1, 2)) ''''Genrate ItemNo
                'Inserting the Data
                strQry = "Insert into CatalogItemMst  " & _
                    "  (pRowID, LocID, ItemNo, SourceID, SourceType, ItemDate, ItemPrice, RetantionDays, LeadDays, CatgID, SubCatgID, ProdID, " & _
                    " BaseMatID, ItemDescr,ItemRemarks,  ComposID,  weight, cbm, weightunit, UnitID, Status, recDirty, recEnable, recUser) " & _
                    " Values ( '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ItemNo")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ItemNo")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("SourceID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("SourceID")) & "'") & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("SourceType")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("SourceType")) & "'") & ",  " & _
                    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ItemDate"), intDtFormat), intDtFormat) & " , " & _
                    " " & dtHdr.Rows(0).Item("ItemPrice") & ", " & _
                    " " & dtHdr.Rows(0).Item("RetentionDays") & ", " & _
                    " " & dtHdr.Rows(0).Item("LeadDays") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("CatgID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("CatgID")) & "'") & ", " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("SubCatgID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("SubCatgID")) & "'") & ", " & _
                    " '" & Trim(strProdID) & "', " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("BaseMatID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("BaseMatID")) & "'") & ", " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("ItemDescr")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtHdr.Rows(0).Item("ItemRemarks")), "'", "''") & "', " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("ComposID")) = "", "NULL", "'" & Trim(dtHdr.Rows(0).Item("ComposID")) & "'") & ", " & _
                    " " & Val(dtHdr.Rows(0).Item("weight")) & ",  " & _
                    " " & Val(dtHdr.Rows(0).Item("cbm")) & ",  " & _
                    " " & Val(dtHdr.Rows(0).Item("weightunit")) & ",  " & _
                    " " & IIf(Trim(dtHdr.Rows(0).Item("UnitID")) = "", "null", "'" & dtHdr.Rows(0).Item("UnitID") & "'") & ", " & _
                    " 0, 1,1, '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion of Item Master", "CatalogItemMst") < 0 Then
                    strpRowID = ""
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not insert Catalog Item Master record!")
                    Exit Sub
                End If
            ElseIf blnHdrDirty Then
                strQry = "Update CatalogItemMst Set " & _
                    "  /*ItemNo = '" & Replace(Trim(dtHdr.Rows(0).Item("ItemNo")), "'", "''") & "', */ " & _
                    " ItemDescr = '" & Replace(Trim(dtHdr.Rows(0).Item("ItemDescr")), "'", "''") & "', " & _
                    " SourceType = " & dtHdr.Rows(0).Item("SourceType") & ", " & _
                    " SourceID = '" & Replace(Trim(dtHdr.Rows(0).Item("SourceID")), "'", "''") & "', " & _
                    " SubCatgID = " & IIf(Trim(dtHdr.Rows(0).Item("SubCatgID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("SubCatgID") & "'") & ", " & _
                    " CatgID= " & IIf(Trim(dtHdr.Rows(0).Item("CatgID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("CatgID") & "'") & ", " & _
                    " BaseMatID= " & IIf(Trim(dtHdr.Rows(0).Item("BaseMatID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("BaseMatID") & "'") & ", " & _
                    " ComposID = " & IIf(Trim(dtHdr.Rows(0).Item("ComposID")) = "", "NULL", "'" & dtHdr.Rows(0).Item("ComposID") & "'") & ", " & _
                    " weight = " & Val(dtHdr.Rows(0).Item("Weight")) & ",  " & _
                    " ItemDate = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("ItemDate"), intDtFormat), intDtFormat) & ", " & _
                    " ItemPrice = " & Val(dtHdr.Rows(0).Item("ItemPrice")) & ",  " & _
                    " RetantionDays = " & Val(dtHdr.Rows(0).Item("RetentionDays")) & ",  " & _
                    " LeadDays = " & Val(dtHdr.Rows(0).Item("LeadDays")) & ",  " & _
                    " ItemRemarks = '" & Replace(Trim(dtHdr.Rows(0).Item("ItemRemarks")), "'", "''") & "', " & _
                    " cbm = " & Val(dtHdr.Rows(0).Item("CBM")) & ",  " & _
                    " weightunit = " & Val(dtHdr.Rows(0).Item("WeightUnit")) & ",  " & _
                    " UnitID = " & IIf(Trim(dtHdr.Rows(0).Item("UnitID")) = "", "null", "'" & dtHdr.Rows(0).Item("UnitID") & "'") & ", " & _
                    " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "', " & _
                    " Status= " & IIf(Val(dtHdr.Rows(0).Item("Status")) = 2, 1, Val(dtHdr.Rows(0).Item("Status"))) & " " & _
                    " Where pRowID = '" & strpRowID & "'"
                If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Item Master", "ItemMaster") < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not update Catalog Item Master record!")
                    Exit Sub
                End If
            End If
            ' --------------------------------------------------------------------

            ' --- Save Stock Level -----------------------------------------------
            If blnStockLevelDirty And strpRowID <> "" Then
                If Not SaveStockLevel(strpRowID) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            '' --------------------------------------------------------------------
            ' --------------------------------------------------------------------
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ' ===========================================================================================================

            If blnEditItem Then
                If Not UpLoadImage() Then
                    ErrorCode2Msg("Could not upload the Image")
                    Exit Sub
                End If
            End If

            If Not LoadData() Then
                intSaveSuccess = 7
            Else
                intSaveSuccess = 1
            End If
            ErrorCode2Msg("")
        End Sub
        Private Sub BtnApprove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnApprove.ServerClick
            Dim intloop As Integer
            Dim strQry As String

            'GetIndentDetails(strpRowID)

            ' ---------------- Update Approve Status Requisition ---------------------------------
            If BtnApprove.Visible = True Then
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                    Exit Sub
                End If
                strQry = "UPDate CatalogItemMst Set " & _
                    "  Status = 3 Where pRowID = '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry, Trim(dtHdr.Rows(0).Item("pRowID")), "Catalouge Item Status Updation", "Catalouge Item Header") < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not update Catalouge Item Master Status!")
                    Exit Sub
                End If
            End If
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            intSaveSuccess = 1
            LoadData()
            'CommonFxn.getDatatoConsolidate("IN", strpRowID)
        End Sub
        Private Sub BtnRework_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRework.ServerClick
            Dim strQry As String

            If btnRework.Visible = True Then
                If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                    ErrorCode2Msg("DB connectivity failed!")
                    Exit Sub
                End If
                strQry = "UPDate CatalogItemMst Set " & _
                    " Status = 2 Where pRowID = '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "'"
                If CommonFxn.ExecuteQuery(strQry, Trim(dtHdr.Rows(0).Item("pRowID")), "Catalouge Item Status Updation", "Catalouge Item Header") < 0 Then
                    CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                    ErrorCode2Msg("Could not update Catalouge Item Master Status!")
                    Exit Sub
                End If
            End If
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            intSaveSuccess = 1
            LoadData()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Get Data "
        Private Function GetStyleHeader() As Boolean
            Dim blnDirty As Boolean

            ' -- Get Header Information ----------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemNo", Trim(Request("txtItemNo")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemDescr", Trim(Request("txtStyleDescr")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "SourceID", Trim(Request("txtSourceID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemPrice", Trim(Request("txtPRC")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "BaseMatID", Trim(Request("hdBMatID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemDate", Trim(Request("txtItemdate")), blnDirty, "D", intDtFormat)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "RetentionDays", Trim(Request("txtRet")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "LeadDays", Trim(Request("txtLdDays")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ComposID", Trim(Request("hdComposID")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "ItemRemarks", Trim(Request("txtItemRemarks")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "weightunit", Val(Request("weightunit")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "weight", Val(Request("txtweight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "cbm", Val(Request("txtCBM")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtHdr.Rows(0), "UnitID", cboUnit.SelectedItem.Value, blnDirty)
            Return blnDirty
            ' --------------------------------------------------------------------
        End Function
#End Region

#End Region

#Region " Upload & Remove Style Image "
        Private Function UpLoadImage() As Boolean
            Dim strFile, strFileName, xtr(), strQry, strFileExtn As String

            ' -- Get File Name -----------------------------------
            strFile = inpfileup.PostedFile.FileName
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then Return True

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            ' ----------------------------------------------------

            ' -- Upload File -------------------------------------
            strFileName = strpRowID & "." & strFileExtn
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "CatalogImages\" & Trim(strFileName)
            On Error GoTo errFlg
            inpfileup.PostedFile.SaveAs(strFile)
            On Error GoTo 0
            ' ----------------------------------------------------
            ' -- Save File Name ----------------------------------
            strQry = " Update CatalogItemMst Set " & _
                " ImageName = '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                " ImageExtn = '" & Replace(Trim(strFileExtn), "'", "''") & "',  " & _
                " ImageRecDate = getdate(), ImageRecUser='" & CommonFxn.User.ID & "',  " & _
                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strpRowID & "' "
            CommonFxn.ExecuteQuery(strQry)
            ' ----------------------------------------------------

            Return True
            Exit Function
errFlg:
            Return False
        End Function
        Protected Sub btnRemImage_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemImage.ServerClick
            Dim strQry As String

            strQry = " Update CatalogItemMst Set " & _
                  " ImageName = '', ImageExtn = '',  " & _
                  " ImageRecDate = Null, ImageRecUser = Null,  " & _
                  " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                  " Where pRowID = '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Item Master", "ItemMaster") < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Remove Catalog Item Image!")
                Exit Sub
            End If
            intSaveSuccess = 1
            LoadData()
        End Sub
#End Region

   
#Region " Get & Save Stock Level and Rate List "
        Private Function SaveStockLevel(ByVal strCompanyID As String) As Boolean
            Dim i As Integer
            Dim strQry, strNewRowID, strNewColorID As String
            Dim strFile, strFileName, xtr(), strFileExtn As String

            strNewRowID = ""
            For i = 0 To dtStockLevel.Rows.Count - 1
                If IsColor > 0 And Trim(dtStockLevel.Rows(i).Item("ColorID")) = "" And Trim(dtStockLevel.Rows(i).Item("ColorName")) <> "" Then
                    strNewColorID = ""
                    If Not FrontObject.SaveGenDef("010", "Color", Trim(dtStockLevel.Rows(i).Item("ColorName")), strNewColorID) Then Return False
                    dtStockLevel.Rows(i).Item("ColorID") = strNewColorID
                End If

                If Trim(dtStockLevel.Rows(i).Item("pRowID")) = "" Then

                    'If (dtStockLevel.Rows(i).Item("ColorID")) <> "" Then      ' Insert
                    strNewRowID = CommonFxn.GenerateNewID("CatalogItemColorMatrix")
                    ' -- Get File Name -----------------------------------
                    strFile = path
                    xtr = Split(strFile, "\")
                    strFileName = Trim(xtr(UBound(xtr)))
                    If Trim(strFileName) = "" Then Return True
                    xtr = Split(strFileName, ".")
                    strFileExtn = Trim(xtr(UBound(xtr)))
                    '' ----------------------------------------------------

                    If File.Exists(strFile) = True Then
                        strFileName = strNewRowID & "." & strFileExtn
                        File.Copy(strFile, CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "CatalogImages\" & Trim(strFileName), True)

                    End If
                    strQry = "Insert into CatalogItemColorMatrix " & _
                        " (pRowID, LocID,CatItemID, ColorID, ImageName, ImageExtn,ImageRecDate,ImageRecUser, recEnable, recDirty, recUser) " & _
                        " Values " & _
                        " ( '" & strNewRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " '" & strpRowID & "', " & _
                        " " & IIf(Trim(dtStockLevel.Rows(i).Item("ColorID")) <> "", "'" & Trim(dtStockLevel.Rows(i).Item("ColorID")) & "'", "null") & ", " & _
                        " '" & strFileName & "', '" & strFileExtn & "', getdate()  , " & _
                        " '" & CommonFxn.User.ID & "', " & _
                        " 1, 1,'" & CommonFxn.User.ID & "') "
                    If CommonFxn.ExecuteQuery(strQry, strNewRowID, "Insertion", "Stock Level") < 0 Then
                        ErrorCode2Msg("Could not insert the Stock Level record!")
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Return False
                    End If
                    ''-- Get File Name -----------------------------------
                Else
                    'Val(dtStockLevel.Rows(i).Item("ColorID")) > 0 Then

                    '        If Trim(dtStockLevel.Rows(i).Item("pRowID")) <> "" Then ' Update
                    strFile = path
                    xtr = Split(strFile, "\")
                    strFileName = Trim(xtr(UBound(xtr)))
                    If Trim(strFileName) = "" Then Return True
                    xtr = Split(strFileName, ".")
                    strFileExtn = Trim(xtr(UBound(xtr)))
                    '' ----------------------------------------------------


                    If File.Exists(strFile) = True Then
                        strFileName = Trim(dtStockLevel.Rows(i).Item("pRowID")) & "." & strFileExtn
                        File.Copy(strFile, CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationCommunityRoot) & "CatalogImages\" & Trim(strFileName), True)

                    End If

                    strQry = "Update CatalogItemColorMatrix Set " & _
                        " ColorID = " & IIf(IsColor >= 0 And Trim(dtStockLevel.Rows(i).Item("ColorID")) <> "", "'" & Trim(dtStockLevel.Rows(i).Item("ColorID")) & "'", "null") & ", " & _
                        " ImageName = '" & strFileName & "', " & _
                        " ImageExtn = ' " & strFileExtn & "', " & _
                        " ImageRecDate = getdate(), ImageRecUser='" & CommonFxn.User.ID & "',  " & _
                        " recDirty = 1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & dtStockLevel.Rows(i).Item("pRowID") & "' "
                    '" & IIf(IsSize > 0 And Trim(dtStockLevel.Rows(i).Item("ImageExtn")) <> "", "'" & Trim(dtStockLevel.Rows(i).Item("ImageExtn")) & "'", "null") & ", " & _
                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    'Else                                                        ' Delete
                End If
            Next
            Return True
        End Function
        Private Function GetStockLevel() As Boolean
            Dim drDtl(), drNewRow As DataRow
            Dim arrVal(), arrRowVal() As String
            Dim intCounter1 As Integer
            If Trim(Request("hdStockLevel")) = "" Then Return False
            arrRowVal = Split(Trim(Request("hdStockLevel")), "~")
            If IsNothing(arrRowVal) Then Return False

            For intCounter1 = 0 To arrRowVal.Length - 1
                arrVal = Split(arrRowVal(intCounter1), "|")
                If arrVal.Length < 5 Then ReDim Preserve arrVal(4)
                drDtl = dtStockLevel.Select("pRowID='" & Trim(arrVal(0)) & "' ")
                If drDtl.Length < 1 Then
                    drNewRow = dtStockLevel.NewRow()
                    drNewRow.Item("pRowID") = ""
                    drNewRow.Item("ColorName") = Trim(arrVal(1))
                    drNewRow.Item("ColorID") = Trim(arrVal(2))
                    path = Trim(arrVal(3))
                    drNewRow.Item("ImageName") = ""
                    drNewRow.Item("ImageExtn") = ""
                    drNewRow.Item("recDirty") = 1
                    dtStockLevel.Rows.Add(drNewRow)
                    GetStockLevel = True
                Else
                    If drDtl(0).Item("ColorID") <> Trim(arrVal(2)) _
                          Or drDtl(0).Item("ColorName") <> Trim(arrVal(1)) Then
                        drDtl(0).Item("ColorName") = Trim(arrVal(1))
                        drDtl(0).Item("ColorID") = Trim(arrVal(2))
                        path = Trim(arrVal(3))
                        drDtl(0).Item("ImageName") = ""
                        drDtl(0).Item("ImageExtn") = ""
                        drDtl(0).Item("recDirty") = 1
                        GetStockLevel = True
                    End If
                End If
            Next
            'errFlg:
        End Function

#Region " Load "
        Public Sub LoadStockLevel()
            Dim strSQL As String

            '-------- Load Stock Level -------------------------------------
            strSQL = " Select catlvl.pRowID, catlvl.CatItemID, " & _
              " ISNULL(catlvl.ColorID,'') As ColorID, ISNULL(gdColor.MainDescr,'') As ColorName, " & _
              " 0 As recDirty, " & _
              " ISNULL(catlvl.ImageName,'') as ImageName, " & _
              " ISNULL(catlvl.ImageExtn,'') as ImageExtn  " & _
              " From CatalogItemColorMatrix catlvl " & _
              " Left Join GenMst gdColor On gdColor.pGenRowID = catlvl.ColorID " & _
              " Where catlvl.CatItemID = '" & Trim(strpRowID) & "' " & _
                " Order by ColorName"
            ' ---------------------------------------------------------------
            ' ---------------------------------------------------------------
            ds = CommonFxn.GetData(strSQL)
            dtStockLevel = ds.Tables(0)

            ' ---------------------------------------------------------------
        End Sub
#End Region
        
#End Region

#Region " Delete HTC Data "
        Protected Sub btnRemove_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnRemove.ServerClick
            Dim strTemp, arrCheck(), arrchk() As String
            Dim i As Integer
            Dim blnError As Boolean
            strTemp = Request("chkItemRemove")
            If Trim(strTemp) = "" Then Exit Sub
            arrCheck = Split(strTemp, ",")
            For i = 0 To arrCheck.Length - 1
                arrchk = Split(arrCheck(i), "|")
                strTemp = RemoveColourItem(arrchk(0))
                If Not blnError Then blnError = Trim(strTemp) <> ""
            Next
            If blnError Then ErrorCode2Msg("Some of the item(s) could not be removed")
            LoadData()
        End Sub
        Public Function RemoveColourItem(ByVal strOfferItemHdrRowID As String) As String
            Dim strQry As String

            Dim intCanDelete As Int16
            intCanDelete = 0

            intCanDelete = CommonFxn.ExecuteQuery("Begin Tran")

            '---------------------- ColourItemDtl -------------------
            If intCanDelete >= 0 Then
                strQry = "Delete From CatalogItemColorMatrix Where pRowID = '" & strOfferItemHdrRowID & "' "
                intCanDelete = CommonFxn.ExecuteQuery(strQry)
            End If

            If intCanDelete < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                Return "Could not Delete this Item"
            Else
                CommonFxn.ExecuteQuery("Commit Tran")
                Return ""
            End If
        End Function

#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            sbScript.Append("<style type='text/css'>.MultiListBoxItemColor { BEHAVIOR: url(Addon/CatalogColormatrix.htc) }	</style>" & vbNewLine)

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('CATALOGITEMENTRY', CatalogItemEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace
