Imports System.Reflection
Namespace BuyerEaseBH

    Partial Class VPOItemEntry
        Inherits System.Web.UI.Page

        Public DataSet As DataSet
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtProcessList, dtFormConfig, dtDtl_Hdr, dtDtl_Dtl, dtDtl_MRPRef, dt_CSIDReturnProcess, dt_CSIDReturnMRP As DataTable
        Public strOptionID, strPOID, strPOTypeID, strPOTypeDescr, strCustID, strVRID, strQry, strsql, strCurrencyName, strRemoveStatus As String
        Public intDtFormat, intMode, intCloseMe, intIsColor, intIsSize, intShowBM, iVPOStatus As Integer
        Public strVPOID, strVPOCapID, strCostSheetID, strpRowID, strVPODescr, strpRowID_dtl As String

        'For Output Material
        Public strItemID, strItemName, strCatName, strCUnit, strPUnit, strPrice, strRemark, strOQty, strTAmount, strDelvPlaceName, strDelvPlaceID, strDelvDate, strColorName, strSizeName, strColorID, strSizeID, strBaseMaterial, strAddon As String

        Public sResturnCSID, sVendorID As String

        'For Input Material
        Public strpRowID_M, strMaterialID_M, strMaterialName_M, strCatName_M, strCUnit_M, strIssueQty_M, strIssueFromName_M, strIssueFromID_M, strIssueDate_M, strColorName_M, strSizeName_M, strColorID_M, strSizeID_M, strRawMaterial_M, strAddon_M As String
        Public intIsColor_M, intIsSize_M, iCSID_Block, iPLoad, iInsertMode As Integer

        Public intExShowNoShow As FrontCommon.FormContentShow
        Public blnRefresh, blnToolTip As Boolean
        Public isreadonly As PropertyInfo = GetType(System.Collections.Specialized.NameValueCollection).GetProperty("IsReadOnly", BindingFlags.Instance Or BindingFlags.NonPublic)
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


#Region "Page Load"

        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(VPOItemEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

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
            blnToolTip = Val(CommonFxn.User.UserPreferences.Item("ShowToolTip")) > 0
           

            '-----------Load Data By Deepak
            iInsertMode = 0
            strVPOID = Trim(Request("VPOID"))
            strVPOCapID = Trim(Request("VPOCapID"))
            strpRowID = Trim(Request("VPORowID"))
            strpRowID_dtl = ""
            If intMode = 2 Then strpRowID_dtl = Trim(Request("pRowDtlID"))

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            CheckMode()
            '-----------Load Data By Deepak

            If CommonFxn.User.ContactType > 0 Then
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
                Exit Sub
            End If

            strVPODescr = CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strVPOCapID & "~" & strVPOCapID & "") + " " & IIf(Trim(dtHdr.Rows(0).Item("IIVPONo")) <> "", Trim(dtHdr.Rows(0).Item("IIVPONo")), FrontObject.removeZeros(Trim(dtHdr.Rows(0).Item("pRowID")), 3)) & ""
            btnAddItem.Attributes.Add("onclick", "return CallSubmitButton('" & strVPOID & "')")
            btnSubmit.Attributes.Add("onclick", "return CallSubmitButton('" & strVPOID & "')")
            iPLoad = 0 : sResturnCSID = ""
            sResturnCSID = Trim(Request("CSID"))
            iPLoad = Val(Request("PLoad"))
            iCSID_Block = 0
            If sResturnCSID <> "" And strVPOID = "11" Then
                If Not LoadData_MRPRefData(sResturnCSID) Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            End If
           


            Me.Title = "Add Item to " & strVPODescr
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("VPOITEMENTRY")
            BuildClientSideScript()
        End Sub
#End Region

#Region "Check Mode"
        Private Sub CheckMode()
            Dim blnAdd, blnEdit, blnDelete As Boolean
            blnAdd = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "051") 'Add New
            blnEdit = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") 'Edit
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021") 'Edit
            btnAddItem.Visible = False : btnSubmit.Visible = False : btnDelete.Visible = False

            If intMode = 2 Then
                btnAddItem.Visible = False
                If blnAdd Then btnSubmit.Visible = True
                If blnDelete Then btnDelete.Visible = True
                If iVPOStatus <> 0 Then btnSubmit.Visible = False : btnDelete.Visible = False
            Else
                btnDelete.Visible = False
                If blnAdd Then btnAddItem.Visible = True
                btnSubmit.Visible = False
                If iVPOStatus <> 0 Then btnAddItem.Visible = False
            End If

        End Sub
#End Region

#Region "Load Common Data"
        Private Function LoadDataTables() As Boolean
            'Vendor Header Part By Dk
            If strpRowID = "" Then Return False
            strQry = "" : strItemID = "" : strItemName = "" : strCatName = "" : strCUnit = "" : strPUnit = "" : strPrice = "" : strRemark = "" : strOQty = "" : strTAmount = ""

            strQry = "Select ROW_NUMBER() OVER(ORDER BY VPO.pRowID DESC) AS RowNumber,VPO.pRowID,VPO.VPOTypeID,VPO.Status,VPO.IIVPONo,VPO.MRTeam,VPO.TeamID,VPO.recAddDt,VPO.CompanyID,VPO.VendorID," & _
            "Co.DisplayName As Company,VPODate,DelvDate,ISNULL(Curr.Abbrv,'') As CurrencyName ,DelvPlace,Isnull(DPlace.MainDescr,'') As DPlace,VendorContact,1 as EnclCount,ISNULL(Curr.Abbrv,'') As CurrencyName,  "

            strQry &= IIf(strVPOID = "36", "Ven.MainDescr As Vendor", "Ven.DisplayName As Vendor")

            strQry &= " from VPOHdr VPO Left JOIN AssoHeader Co On Co.pRowID = VPO.CompanyID"

            strQry &= " Left Join GenMst DPlace On DPlace.pGenRowID = VPo.DelvPlace And DPlace.GenID='445' "
            strQry &= " Left Join GenMst Curr on Curr.pGenRowID = VPO.CurrencyID "

            strQry &= IIf(strVPOID = "36", " Left JOIN GenMst Ven On Ven.pGenRowID = VPO.VendorID And Ven.GenID='445' And Ven.numVal3=1", " Left JOIN AssoHeader Ven On Ven.pRowID = VPO.VendorID")

            strQry &= " Where VPO.recEnable=1 And VPO.pRowID='" & strpRowID & "'"
            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Return False
            dtHdr = DataSet.Tables(0)
            If IsNothing(dtHdr) OrElse dtHdr.Rows.Count < 1 Then Return False
            'Vendor Header Part By Dk
            strCurrencyName = ""
            sVendorID = ""
            strCurrencyName = Trim(dtHdr.Rows(0).Item("CurrencyName"))
            sVendorID = Trim(dtHdr.Rows(0).Item("VendorID"))
            iVPOStatus = Val(dtHdr.Rows(0).Item("Status"))


            'Vendor Detail Part By DK
            If Not LoadData_Item() Then Return False
            'Vendor Detail Part By DK

            Return True
        End Function

        Public Function LoadData_Item() As Boolean
            strQry = "Select 'O' As Type,Dtl.pRowID,Dtl.VPOHdrID,Dtl.ItemID,Isnull(Dtl.VPOItemDtlID,'') As VPOItemDtlID,Dtl.Unit,Dtl.PurUnit,Dtl.QtySet,Dtl.ItemPrice,Dtl.OrderQty,Isnull(Dtl.IssueQty,0) As IssueQty,Dtl.Status,Dtl.recEnable,Dtl.Remarks,Dtl.recDirty,Dtl.recUser,Dtl.recAddDt,Dtl.recDt,Dtl.recAddUser,Isnull(Dtl.Addon,'') As Addon,Dtl.TAmount, " & _
                          "Mst.ItemNo,Mst.ItemDescr,Isnull(Mst.RMaterialID,'') As RMaterialID ,Isnull(GMst.MainDescr,'') As CUnit,Isnull(PGMst.MainDescr,'') As PUnit,Mst.CategoryDs,Mst.numVal1,Mst.numVal2, "
            strQry &= "Dtl.IssueFrom,Dtl.IssueDate,Isnull(Store.MainDescr,'') As IssuePlace,Isnull(DPlace.MainDescr,'') As DPlace,Isnull(Dtl.DelvPlace,'') As DelvPlace,Dtl.DelvDate, "
            strQry &= "Dtl.ColorID,Dtl.SizeID,Isnull(Color.MainDescr,'') As ColorName,Isnull(Size.MainDescr,'') As SizeName, "
            strQry &= "IsNull((Select Count(*) from VPOMRPRef Where Isnull(VPOItemdtlID,'')=Dtl.pRowID),0) As ISMRPRef,IsNull((Select Sum(Isnull(MaterialQTY,0)) from VPOMRPRef Where Isnull(VPOItemdtlID,'')=Dtl.pRowID ),0) As ISMRPQTY,IsNull((Select Sum(Isnull(RMaterialIssueQty,0)) from VPOMRPRef Where Isnull(VPOItemdtlID,'')=Dtl.pRowID),0 ) As ISMRPIssueQTY,IsNull((Select Max(Isnull(RMaterialIssueQty,0)) from VPOMRPRef Where Isnull(VPOItemdtlID,'')=Dtl.pRowID),0 ) As ISMRPRate "
            strQry &= " from VPOItemDtl Dtl "
            strQry &= " Left Join VwMaterialMst Mst on Mst.pRowID=Dtl.ItemID "
            'CUnit
            strQry &= " Left Join GenMst GMst On GMst.pGenRowID=Dtl.Unit And GMst.GenID='050'  "
            'Color
            strQry &= " Left Join GenMst Color On Color.pGenRowID=Dtl.ColorID And Color.GenID='010'  "
            'Color
            'Size
            strQry &= " Left Join GenMst Size On Size.pGenRowID=Dtl.ColorID And Size.GenID='025'  "
            'Size
            strQry &= " Left Join GenMst Store On Store.pGenRowID=Dtl.IssueFrom And Store.GenID='445'  "

            strQry &= " Left Join GenMst DPlace On DPlace.pGenRowID=Isnull(Dtl.DelvPlace,'') And DPlace.GenID='445'  "

            strQry &= " Left Join GenMst PGMst On PGMst.pGenRowID=Dtl.PurUnit And PGMst.GenID='050' "

            strQry &= "Where Dtl.recEnable=1 And Dtl.pRowID='" & strpRowID_dtl & "' And Isnull(Dtl.VPOItemDtlID,'')='' "

            'MRP Ref Table Start--------------By Deepak
            strQry &= "          " & Chr(253) & "            "
            strQry &= " Select Ref.pRowID,Isnull(Ref.VPOItemDtlID,'') As VPOItemDtlID,MRPCs.POMRPHDRID As MRPID,Ref.MRPCostSheetID,Isnull(Ref.AddOnInfo,'') As AddOnInfo,Isnull(Ref.SeqNo,0) As SeqNo,1 As IsSelected,Ref.recDirty, "
            strQry &= " Isnull(Ref.MaterialQty,0) As TotalConsumptionQty,Isnull(Ref.RMaterialIssueQty,0) As TotalRMaterialQty,MRPCs.recAddDt,   "
            strQry &= " IsNull(Ref.Rate,0) As Rate,Isnull(Ref.MaterialQty,0) As MaterialQty "
            strQry &= ""
            strQry &= ""
            strQry &= "  "
            strQry &= " from VPOMRPRef Ref "
            strQry &= " Inner Join VPOItemDtl Dtl on Isnull(Ref.VPOItemDtlID,'')=Dtl.pRowID "
            strQry &= " Left Join POMRPCostSheet MRPCs on MRPCs.pRowID=Isnull(Ref.MRPCostSheetID,'') "
            strQry &= " Where Dtl.recEnable=1 And Ref.recEnable=1  And Dtl.pRowID='" & strpRowID_dtl & "' Order By Isnull(Ref.SeqNo,0) "
            'MRP Ref Table End----------------By Deepak

            If ("_11_31_36_").IndexOf(strVPOID) > 0 Then

                strQry &= "          " & Chr(253) & "            "
                strQry &= "Select 'I' As Type,Dtl.pRowID,Dtl.VPOHdrID,Dtl.ItemID,Isnull(Dtl.VPOItemDtlID,'') As VPOItemDtlID,Dtl.Unit,Dtl.PurUnit,Dtl.QtySet,Dtl.ItemPrice,Dtl.OrderQty,Isnull(Dtl.IssueQty,0) As IssueQty,Dtl.Status,Dtl.recEnable,Dtl.Remarks,Dtl.recDirty,Dtl.recUser,Dtl.recAddDt,Dtl.recDt,Dtl.recAddUser,Isnull(Dtl.Addon,'') As Addon,Dtl.TAmount,  " & _
                  "Mst.ItemNo,Mst.ItemDescr,Isnull(Mst.RMaterialID,'') As RMaterialID,Isnull(GMst.MainDescr,'') As CUnit,Isnull(PGMst.MainDescr,'') As PUnit,Mst.CategoryDs,Mst.numVal1,Mst.numVal2, "
                strQry &= "Dtl.IssueFrom,Dtl.IssueDate,Isnull(Store.MainDescr,'') As IssuePlace,'' As DPlace,Isnull(Dtl.DelvPlace,'') As DelvPlace,Dtl.DelvDate, "
                strQry &= "Dtl.ColorID,Dtl.SizeID,Isnull(Color.MainDescr,'') As ColorName,Isnull(Size.MainDescr,'') As SizeName  "
                strQry &= " from VPOItemDtl Dtl "

                strQry &= " Left Join VwMaterialMst Mst on Mst.pRowID=Dtl.ItemID "
                'CUnit
                strQry &= " Left Join GenMst GMst On GMst.pGenRowID=Dtl.Unit And GMst.GenID='050'  "

                'Color
                strQry &= " Left Join GenMst Color On Color.pGenRowID=Dtl.ColorID And Color.GenID='010'  "
                'Color

                'Size
                strQry &= " Left Join GenMst Size On Size.pGenRowID=Dtl.SizeID And Size.GenID='025'  "
                'Size
                strQry &= " Left Join GenMst Store On Store.pGenRowID=Dtl.IssueFrom And Store.GenID='445'  "

                strQry &= " Left Join GenMst PGMst On PGMst.pGenRowID=Dtl.PurUnit And PGMst.GenID='050' "

                strQry &= "Where Dtl.recEnable=1 And Isnull(Dtl.VPOItemDtlID,'1')='" & strpRowID_dtl & "'  "

            End If

            DataSet = CommonFxn.GetData(strQry)

            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Return False
            dtDtl_Hdr = DataSet.Tables(0)

            If DataSet.Tables.Count > 1 Then
                dtDtl_MRPRef = DataSet.Tables(1)
            End If

            If ("_11_31_36_").IndexOf(strVPOID) > 0 Then
                strpRowID_M = "" : strMaterialID_M = "" : strMaterialName_M = "" : strCUnit_M = ""
                strIssueQty_M = "" : strIssueFromID_M = "" : strIssueFromName_M = "" : strColorID_M = ""
                strSizeID_M = "" : intIsColor_M = 0 : intIsSize_M = 0 : strColorName_M = "" : strSizeName_M = ""
                dtDtl_Dtl = DataSet.Tables(2)
                If dtDtl_Dtl.Rows.Count > 0 Then
                    strpRowID_M = Trim(dtDtl_Dtl.Rows(0).Item("pRowID"))
                    strMaterialID_M = Trim(dtDtl_Dtl.Rows(0).Item("ItemID"))
                    strCatName_M = Trim(dtDtl_Dtl.Rows(0).Item("CategoryDs"))
                    strMaterialName_M = Trim(dtDtl_Dtl.Rows(0).Item("ItemDescr"))
                    strCUnit_M = Trim(dtDtl_Dtl.Rows(0).Item("Unit"))
                    strIssueQty_M = Val(dtDtl_Dtl.Rows(0).Item("IssueQty"))
                    strIssueFromID_M = Trim(dtDtl_Dtl.Rows(0).Item("IssueFrom"))
                    strIssueFromName_M = Trim(dtDtl_Dtl.Rows(0).Item("IssuePlace"))
                    strIssueDate_M = CommonFxn.DateCheck.DateToString((dtDtl_Dtl.Rows(0).Item("IssueDate")))
                    strColorID_M = Trim(dtDtl_Dtl.Rows(0).Item("ColorID"))
                    strSizeID_M = Trim(dtDtl_Dtl.Rows(0).Item("SizeID"))
                    intIsColor_M = Val(dtDtl_Dtl.Rows(0).Item("numVal1"))
                    intIsSize_M = Val(dtDtl_Dtl.Rows(0).Item("numVal2"))
                    strColorName_M = IIf(Val(dtDtl_Dtl.Rows(0).Item("numVal1")) > 0, Trim(dtDtl_Dtl.Rows(0).Item("ColorName")), "Not Applicable")
                    strSizeName_M = IIf(Val(dtDtl_Dtl.Rows(0).Item("numVal2")) > 0, Trim(dtDtl_Dtl.Rows(0).Item("ColorName")), "Not Applicable")
                    strAddon_M = Trim(dtDtl_Dtl.Rows(0).Item("Addon"))
                Else
                    strRawMaterial_M = ""
                End If

            End If
            

            If IsNothing(dtDtl_Hdr) Then
                'Set Material Detail ID And IntMode=2 For Updation----------------------------By Deepak
                intMode = 2
                strpRowID_dtl = ""
                blnRefresh = True
                'Set Material Detail ID And IntMode=2 For Updation----------------------------By Deepak


                ' Make Query String Editable By ----------------------------------------------DK 13 Oct 2014
                isreadonly.SetValue(Me.Request.QueryString, False, Nothing)
                Request.QueryString.Set("Mode", 1)
                Request.QueryString.Set("pRowDtlID", "")
                isreadonly.SetValue(Request.QueryString, True, Nothing)
                ' Make Query String Editable By ----------------------------------------------DK 13 Oct 2014

                btnAddItem.Visible = True
                btnSubmit.Visible = False
                LoadDataTables()
                ErrorCode2Msg("")
            End If


            'Material Process
            If strVPOID = "11" Then LoadMaterialProcessList(strpRowID_dtl)
            'Material Process




            'Output Material Entry Base Material Entry
            If dtDtl_Hdr.Rows.Count > 0 Then
                strItemID = Trim(dtDtl_Hdr.Rows(0).Item("ItemID"))
                strCatName = Trim(dtDtl_Hdr.Rows(0).Item("CategoryDs"))
                strItemName = Trim(dtDtl_Hdr.Rows(0).Item("ItemDescr"))
                strPUnit = Trim(dtDtl_Hdr.Rows(0).Item("PurUnit"))
                strCUnit = Trim(dtDtl_Hdr.Rows(0).Item("Unit"))
                strPrice = Trim(dtDtl_Hdr.Rows(0).Item("ItemPrice"))
                strOQty = Trim(dtDtl_Hdr.Rows(0).Item("OrderQty"))
                strRemark = Trim(dtDtl_Hdr.Rows(0).Item("Remarks"))
                strTAmount = Trim(dtDtl_Hdr.Rows(0).Item("TAmount"))
                strDelvPlaceID = Trim(dtDtl_Hdr.Rows(0).Item("DelvPlace"))
                strDelvPlaceName = Trim(dtDtl_Hdr.Rows(0).Item("DPlace"))
                strDelvDate = CommonFxn.DateCheck.DateToString((dtDtl_Hdr.Rows(0).Item("DelvDate")))
                strColorID = Trim(dtDtl_Hdr.Rows(0).Item("ColorID"))
                strSizeID = Trim(dtDtl_Hdr.Rows(0).Item("SizeID"))
                intIsColor = Val(dtDtl_Hdr.Rows(0).Item("numVal1"))
                intIsSize = Val(dtDtl_Hdr.Rows(0).Item("numVal2"))
                strColorName = IIf(Val(dtDtl_Hdr.Rows(0).Item("numVal1")) > 0, Trim(dtDtl_Hdr.Rows(0).Item("ColorName")), "Not Applicable")
                strSizeName = IIf(Val(dtDtl_Hdr.Rows(0).Item("numVal2")) > 0, Trim(dtDtl_Hdr.Rows(0).Item("ColorName")), "Not Applicable")
                strAddon = Trim(dtDtl_Hdr.Rows(0).Item("Addon"))
            End If
            'Output Material Entry Base Material Entry




            Return True
        End Function

        Protected Sub LoadMaterialProcessList(ByVal strMaterialID As String)
            Dim strQry As String

            ' -- Load Process List --------------------------------------------- 
            strQry = " Select pRowID,VPOItemDtlID, SeqNo, ProcessID, ISNULL(gmProc.MainDescr,'') As ProcessDescr, AddOnInfo, Rate, WastePage, 1 As IsSelected, 0 As recDirty,'-none-' Ref, " & _
                     " ISNULL(MProc.MRPRefRate,0) As MRPRefRate,ISNULL(MProc.MRPRefWastePage,0) As MRPRefWastePage, " & _
                     " Isnull((Select Max(Isnull(M.Rate,0)) from POMRPProcActivity M Left Join VPOMRPRef Ref On Ref.MRPCostSheetID=M.POMRPCSID Where Ref.VPOItemDtlID=MProc.VPOItemDtlID And M.ProcessID=MProc.ProcessID),0) As Max_Rate " & _
                     " From VPOItemProcess MProc " & _
                     " Join GenMst gmProc On gmProc.pGenRowID = MProc.ProcessID And GenID = '045' And numVal3 = 8 " & _
                     " Where VPOItemDtlID = '" & strMaterialID & "' Order By SeqNo"
            ' ----------------------------------------------------------------
            DataSet = CommonFxn.GetData(strQry)
            dtProcessList = DataSet.Tables(0)
        End Sub

        Public Function LoadData_MRPRefData(ByVal sCSID As String) As Boolean
            strQry = "Select "
            strQry += "CS.POMRPHdrID As MRP_RowID,CS.pRowID As CS_CSID,CS.AddOnInfo As CS_AddOn,Isnull(CS.TotalConsumptionQty,0) As CS_MatQty,Isnull(CS.TotalRMaterialQTy,0) As CS_RMatQty,CS.recAddDt As CS_RecDT, "
            strQry += "CS.MaterialID As Mat_RowID,Isnull(Mat.ItemDescr,'') As Mat_Name,Isnull(CS.ColorID,'') As Mat_ColorID,Isnull(MatColor.MainDescr,'') As Mat_Color,Isnull(CS.MaterialWidth,'') As Mat_Width,Isnull(Mat.PurchUnitID,'') As Mat_CUnitID,Isnull(Mat.PurchUnitID2,'') As Mat_PUnitID,Isnull(MatCUnt.MainDescr,'') As Mat_CUnitName,Isnull(Mat.numval1,0) As Mat_Numval1,Isnull(Mat.numval2,0) As Mat_Numval2,Mat.numval4 As Mat_Numval4,Isnull(Mat.CategoryDs,'') As Mat_CategoryName, "
            strQry += "Isnull(CS.RMaterialID,'') As RMat_RowID,Isnull(RMat.ItemDescr,'') As RMat_Name,Isnull(CS.ColorID,'') As RMat_ColorID,Isnull(RMatColor.MainDescr,'') As RMat_Color,Isnull(CS.MaterialWidth,'') As RMat_Width,Isnull(RMat.PurchUnitID,'') As RMat_CUnitID,Isnull(RMatCUnt.MainDescr,'') As RMat_CUnitName,Isnull(RMat.numval1,0) As RMat_Numval1,Isnull(RMat.numval2,0) As RMat_Numval2,RMat.numval4 As RMat_Numval4,Isnull(RMat.CategoryDs,'') As RMat_CategoryName,Isnull(CS.TotalConsumptionQty,0) As MaterialQty,Isnull(CS.TotalRMaterialQty,0) As RMaterialIssueQty "
            strQry += "from POMRPCostSheet CS "
            strQry += "Left Join vwMaterialMst Mat on Mat.pRowID=CS.MaterialID "
            strQry += "Left Join vwMaterialMst RMat on RMat.pRowID=CS.RMaterialID "
            strQry += "Left Join GenMst MatColor On MatColor.pGenRowID=CS.ColorID And MatColor.GenID='010' "
            strQry += "Left Join GenMst RMatColor On RMatColor.pGenRowID=CS.ColorID And RMatColor.GenID='010' "
            strQry += "Left Join GenMst MatCUnt On MatCUnt.pGenRowID=Mat.PurchUnitID And MatCUnt.GenID='050' "
            strQry += "Left Join GenMst RMatCUnt On RMatCUnt.pGenRowID=Mat.PurchUnitID And RMatCUnt.GenID='050' "
            strQry += "Where CS.ComponentType=1 And CS.pRowID='" & sCSID & "'"

            strQry &= "          " & Chr(253) & "            "

            strQry += "Select MRPPR.pRowID As PR_RowID,MRPPR.SeqNo As PR_SeqNo,Isnull(MRPPR.AddOnInfo,'') As PR_AddOn, "
            strQry += "MRPPR.ProcessID As PR_ProcessID,ISNULL(Process.MainDescr,'') As PR_ProcessName,Isnull(MRPPR.TotalQty,0) As PR_TInputQty,Isnull(MRPPR.TotalOutQty,0) As PR_TOutQty,Isnull(MRPPR.Rate,0) As PR_Rate,Isnull(MRPPR.WastePage,0) As PR_Waste,Isnull(MRPPR.Rate,0) As MRPRefRate,Isnull(MRPPR.WastePage,0) As MRPRefWastePage "
            strQry += "from POMRPProcActivity  MRPPR "
            strQry += "Left Join GenMst Process On Process.pGenRowID = MRPPR.ProcessID And Process.GenID = '045' And Process.numVal3 = 8  "
            strQry += "Where POMRPCSID='" & sCSID & "' "
            strQry += "Order By MRPPR.SeqNo "

            DataSet = CommonFxn.GetData(strQry)
            If IsNothing(DataSet) OrElse DataSet.Tables.Count < 1 Then Return False



            If DataSet.Tables(0).Rows.Count > 0 Then
                'Output Material Material Entry on MRP Ref
                iCSID_Block = 1
                strItemID = Trim(DataSet.Tables(0).Rows(0).Item("Mat_RowID"))
                strCatName = Trim(DataSet.Tables(0).Rows(0).Item("Mat_CategoryName"))
                strItemName = Trim(DataSet.Tables(0).Rows(0).Item("Mat_Name"))

                strCUnit = Trim(DataSet.Tables(0).Rows(0).Item("Mat_CUnitID"))
                strPUnit = Trim(DataSet.Tables(0).Rows(0).Item("Mat_PUnitID"))
                strPUnit = IIf(strPUnit = "", strCUnit, strPUnit)
                'strPrice = Trim(DataSet.Tables(0).Rows(0).Item("ItemPrice"))
                strOQty = Val(DataSet.Tables(0).Rows(0).Item("CS_MatQty"))
                strRemark = ""
                strTAmount = 0
                If dtHdr.Rows.Count > 0 Then
                    strDelvPlaceID = Trim(dtHdr.Rows(0).Item("DelvPlace"))
                    strDelvPlaceName = Trim(dtHdr.Rows(0).Item("DPlace"))
                    strDelvDate = CommonFxn.DateCheck.DateToString((dtHdr.Rows(0).Item("DelvDate")))
                End If
                strColorID = Trim(DataSet.Tables(0).Rows(0).Item("Mat_ColorID"))
                strSizeID = Trim(DataSet.Tables(0).Rows(0).Item("Mat_Width"))
                intIsColor = Val(DataSet.Tables(0).Rows(0).Item("Mat_Numval1"))
                intIsSize = Val(DataSet.Tables(0).Rows(0).Item("Mat_Numval2"))
                strColorName = IIf(Val(DataSet.Tables(0).Rows(0).Item("Mat_Numval2")) > 0, Trim(DataSet.Tables(0).Rows(0).Item("Mat_Color")), "Not Applicable")
                strSizeName = IIf(Val(DataSet.Tables(0).Rows(0).Item("Mat_Numval2")) > 0, Trim(DataSet.Tables(0).Rows(0).Item("Mat_Width")), "Not Applicable")
                strAddon = Trim(DataSet.Tables(0).Rows(0).Item("CS_AddOn"))
                'Output Material Material Entry on MRP Ref

                strpRowID_M = "" : strMaterialID_M = "" : strMaterialName_M = "" : strCUnit_M = ""
                strIssueQty_M = "" : strIssueFromID_M = "" : strIssueFromName_M = "" : strColorID_M = ""
                strSizeID_M = "" : intIsColor_M = 0 : intIsSize_M = 0 : strColorName_M = "" : strSizeName_M = ""

                'If dtDtl_Dtl.Rows.Count > 0 Then
                strpRowID_M = "" 'Trim(DataSet.Tables(0).Rows(0).Item("pRowID"))
                strMaterialID_M = Trim(DataSet.Tables(0).Rows(0).Item("RMat_RowID"))
                strCatName_M = Trim(DataSet.Tables(0).Rows(0).Item("RMat_CategoryName"))
                strMaterialName_M = Trim(DataSet.Tables(0).Rows(0).Item("RMat_Name"))
                strCUnit_M = Trim(DataSet.Tables(0).Rows(0).Item("RMat_CUnitID"))
                strIssueQty_M = Val(DataSet.Tables(0).Rows(0).Item("CS_RMatQty"))
                'strIssueFromID_M = Trim(DataSet.Tables(0).Rows(0).Item("IssueFrom"))
                'strIssueFromName_M = Trim(DataSet.Tables(0).Rows(0).Item("IssuePlace"))
                'strIssueDate_M = CommonFxn.DateCheck.DateToString((dtDtl_Dtl.Rows(0).Item("IssueDate")))
                strColorID_M = Trim(DataSet.Tables(0).Rows(0).Item("RMat_ColorID"))
                strSizeID_M = Trim(DataSet.Tables(0).Rows(0).Item("RMat_Width"))
                intIsColor_M = Val(DataSet.Tables(0).Rows(0).Item("RMat_Numval2"))
                intIsSize_M = Val(DataSet.Tables(0).Rows(0).Item("RMat_Numval2"))
                strColorName_M = IIf(Val(DataSet.Tables(0).Rows(0).Item("RMat_Numval2")) > 0, Trim(DataSet.Tables(0).Rows(0).Item("RMat_Color")), "Not Applicable")
                strSizeName_M = IIf(Val(DataSet.Tables(0).Rows(0).Item("RMat_Numval2")) > 0, Trim(DataSet.Tables(0).Rows(0).Item("RMat_Width")), "Not Applicable")
                strAddon_M = Trim(DataSet.Tables(0).Rows(0).Item("CS_AddOn"))

                dt_CSIDReturnMRP = DataSet.Tables(0)
                dt_CSIDReturnProcess = DataSet.Tables(1)

            End If



            Return True
        End Function

#End Region


#Region "Ajax Method Get Details "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetStockAvailablity(ByVal iTemType As Integer, ByVal strCompanyID As String, ByVal MaterialID As String, ByVal ColorID As String, ByVal StoreID As String) As String
            Dim strQry, FINID, SizeID As String
            Dim ds As DataSet
            FINID = "" : SizeID = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQry = "Select [dbo].[StockInHand](" & iTemType & ",'" & strCompanyID & "','" & FINID & "','" & StoreID & "','" & MaterialID & "','" & ColorID & "','" & SizeID & "',GetDate())"

            ds = CommonFxn.GetData(strQry)
            If ds.Tables(0).Rows.Count < 1 Then Return "0"
            Return Val(ds.Tables(0).Rows(0).Item(0))
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetUnitConversion(ByVal sUnit1 As String, ByVal sUnit12 As String) As String
            Dim strQry, strValue As String
            Dim dsUnit As DataSet
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQry = ""
            strValue = ""

            If Trim(sUnit1) = "" And Trim(sUnit12) = "" Then Return ""

            strQry = "Select numval1 from GenDetailUnitConversion Where UnitID1='" & sUnit1 & "' And UnitID2='" & sUnit12 & "' "
            strQry &= "          " & Chr(253) & "            "
            strQry &= "Select numval1 from GenDetailUnitConversion Where UnitID1='" & sUnit12 & "' And UnitID2='" & sUnit1 & "' "

            dsUnit = CommonFxn.GetData(strQry)


            If dsUnit.Tables(0).Rows.Count > 0 Then
                strValue = "F"
                strValue &= "|" & Val(dsUnit.Tables(0).Rows(0).Item("numval1"))
                Return strValue
            End If

            If dsUnit.Tables(1).Rows.Count > 0 Then
                strValue = "L"
                strValue &= "|" & Val(dsUnit.Tables(1).Rows(0).Item("numval1"))
                Return strValue
            End If


            


           
            Return strValue
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetMRPRefDetails(ByVal strMRPRefID As String) As String
            Dim strQry, strValue As String
            Dim dsMRP As DataSet
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strQry = ""
            If Trim(strMRPRefID) = "" Then Return ""

            strQry = "Select MRPHDR.pRowID as MRPID,MRPCS.pRowID,MRPCS.AddOnInfo,Isnull(MRPCS.TotalConsumptionQty,0) As TotalConsumptionQty,Isnull(MRPCS.TotalRMaterialQty,0) As TotalRMaterialQty,MRPCS.recAddDt from POMRPCostSheet MRPCS " & _
                " Inner Join POMRPHDR MRPHDR on MRPHDR.pRowID=MRPCS.POMRPHdrID Where MRPCS.recEnable=1 And MRPHDR.recEnable=1 And MRPCS.pRowId = '" & strMRPRefID & "'"
            dsMRP = CommonFxn.GetData(strQry)
            If dsMRP.Tables(0).Rows.Count < 1 Then Return ""
            ' -------------------------------------------------------------------------  By Deepak
            strValue = Trim(dsMRP.Tables(0).Rows(0).Item("pRowID")) 'MRPCostSheetID
            strValue &= "|" & Trim(dsMRP.Tables(0).Rows(0).Item("MRPID")) 'MRPNo
            strValue &= "|" & Trim(dsMRP.Tables(0).Rows(0).Item("AddOnInfo")) 'MRP Add On Info
            strValue &= "|" & Val(dsMRP.Tables(0).Rows(0).Item("TotalConsumptionQty")) 'MRP Consumation Qty
            strValue &= "|" & Val(dsMRP.Tables(0).Rows(0).Item("TotalRMaterialQty")) 'MRP Consumation Qty
            strValue &= "|" & CommonFxn.DateCheck.DateToString(dsMRP.Tables(0).Rows(0).Item("recAddDt"), intDtFormat) 'MRP Add Date
            ' -------------------------------------------------------------------------  By Deepak
            Return strValue
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetMaterialDetail(ByVal strItemCode As String) As String
            Dim strItemString, strQry As String
            Dim dsItem As DataSet
            strQry = ""
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            If Trim(strItemCode) = "" Then Return ""

            strQry = "Select pRowID,CategoryID,CategoryDs,Isnull(PurchUnitID,'') As PurchUnitID,Isnull(PurchUnitID2,'') As PurchUnitID2,numVal1,numVal2,numVal3,numVal4,Isnull(RMaterialID,'') As RMaterialID,ItemDescr,Isnull((Select dbo.GetMaterialRate(pRowID,Getdate())),0) As Rate from vwMaterialMst "
            strQry &= " Where recEnable=1 And pRowID='" & strItemCode & "' "
            dsItem = CommonFxn.GetData(strQry)
            If IsNothing(dsItem) OrElse dsItem.Tables.Count < 1 Then Return ""

            strItemString = Trim(dsItem.Tables(0).Rows(0).Item("pRowID")) '0 Index For RowID
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("CategoryID")) '1 Index for Cat ID
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("CategoryDs")) '2 Index for CatName
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("PurchUnitID")) '3 Index for Consumation Unit
            strItemString &= "|" & IIf(Trim(dsItem.Tables(0).Rows(0).Item("PurchUnitID2")) <> "", Trim(dsItem.Tables(0).Rows(0).Item("PurchUnitID2")), Trim(dsItem.Tables(0).Rows(0).Item("PurchUnitID"))) '4 Index for Purchase Unit
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("numVal1")) '5 Index for Color Applicable
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("numVal2")) '6 Index for size Applicable
            strItemString &= "|" & Val(dsItem.Tables(0).Rows(0).Item("numVal4")) '7 Index form ExpireDate
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("RMaterialID")) '8 Index for Base Material
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("Rate")) '9 Index for Rate Price
            strItemString &= "|" & Trim(dsItem.Tables(0).Rows(0).Item("ItemDescr")) '10 Base Material Name

            Return strItemString
        End Function

#End Region


#Region " Form Config - Collapsible Pabel "
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function SaveFormConfig(ByVal str0FormID As String, ByVal str0ContectID As String, ByVal int0ShowNoShow As Int16) As Integer
            CommonFxn = HttpContext.Current.Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            FrontObject.SaveFormConfig(str0FormID, str0ContectID, int0ShowNoShow)
            SaveFormConfig = FrontObject.GetFormConfigHiddenCount(str0FormID)
        End Function
#End Region


#Region "New Item Addition"
        Private Sub btnAddItem_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnAddItem.ServerClick

            Dim strQuery, strRowIdDtl_Hdr, strRowIdDtl_Dtl, strQueryBM As String

            ' --- Connect to Database ---------------------------------------------By Deepak
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                CommonFxn.ExecuteQuery("Could not connect to database, please Contact Administrator !")
                Exit Sub
            End If
            ' --- Connect to Database ---------------------------------------------By Deepak

            ' --- Get Data --------------------------------------------------------By Deepak
            If Not GetInsertData() Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If

            '   If Not GetDtl_VPO() Then Exit Sub
            ' --- Get Data --------------------------------------------------------By Deepak



            '--- Insert VPO Material Detail Header---------------------------------------------By Deepak
            strRowIdDtl_Hdr = CommonFxn.GenerateNewID("VPOItemDtl")
            strQuery = "Insert Into VPOItemDtl(pRowID,LocID,VPOHdrID,ItemID,QtySet,ItemPrice,OrderQty,Status,Unit,PurUnit,TAmount,Remarks,recEnable,recDirty,recUser,recAddDt,recDt,recAddUser,ColorID,SizeID,DelvPlace,DelvDate,AddOn,IssueFrom) "
            strQuery &= "Values('" & strRowIdDtl_Hdr & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & strpRowID & "', "
            strQuery &= " '" & Trim(dtDtl_Hdr.Rows(0).Item("ItemID")) & "'," & Val(dtDtl_Hdr.Rows(0).Item("QtySet")) & ", " & Val(dtDtl_Hdr.Rows(0).Item("ItemPrice")) & ", "
            strQuery &= " '" & Trim(dtDtl_Hdr.Rows(0).Item("OrderQty")) & "','" & Trim(dtDtl_Hdr.Rows(0).Item("Status")) & "','" & Trim(dtDtl_Hdr.Rows(0).Item("Unit")) & "', "
            strQuery &= " '" & Trim(dtDtl_Hdr.Rows(0).Item("PurUnit")) & "'," & Val(dtDtl_Hdr.Rows(0).Item("TAmount")) & ",'" & Trim(dtDtl_Hdr.Rows(0).Item("Remarks")) & "', "
            strQuery &= " 1,1,'" & CommonFxn.User.ID & "',Getdate(),Getdate(),'" & CommonFxn.User.ID & "','" & Trim(dtDtl_Hdr.Rows(0).Item("ColorID")) & "','" & Trim(dtDtl_Hdr.Rows(0).Item("SizeID")) & "', "

            strQuery &= " '" & Trim(dtDtl_Hdr.Rows(0).Item("DelvPlace")) & "'," & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl_Hdr.Rows(0).Item("DelvDate"), intDtFormat), intDtFormat) & ",'" & Trim(dtDtl_Hdr.Rows(0).Item("AddOn")) & "','')"

            If CommonFxn.ExecuteQuery(strQuery, strRowIdDtl_Hdr, "Insertion", "VPOItemDtl") < 0 Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                ErrorCode2Msg("Could not Generate Vendor Purchase Order!!")
                Exit Sub
            End If
            '--- Insert VPO Material Detail Header--------------------------------------------------By Deepak


            If strVPOID = "11" Then
                '--- Insert Issue Material Detail Input---------------------------------------------By Deepak
                If (dtDtl_Dtl.Rows.Count < 1) Then
                    CommonFxn.ExecuteQuery("Commit Tran")
                    Exit Sub
                End If

                strRowIdDtl_Dtl = CommonFxn.GenerateNewID("VPOItemDtl")
                strQueryBM = "Insert Into VPOItemDtl(pRowID,LocID,VPOHdrID,ItemID,QtySet,ItemPrice,OrderQty,IssueQty,Status,Unit,PurUnit,TAmount,Remarks,recEnable,recDirty,recUser,recAddDt,recDt,recAddUser,ColorID,SizeID,IssueFrom,IssueDate,VPOItemDtlID,AddOn) "
                strQueryBM &= "Values('" & strRowIdDtl_Dtl & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & strpRowID & "', "
                strQueryBM &= " '" & Trim(dtDtl_Dtl.Rows(0).Item("ItemID")) & "'," & Val(dtDtl_Dtl.Rows(0).Item("QtySet")) & ", " & Val(dtDtl_Dtl.Rows(0).Item("ItemPrice")) & ",0,  "
                strQueryBM &= " '" & Val(dtDtl_Dtl.Rows(0).Item("IssueQty")) & "','" & Trim(dtDtl_Dtl.Rows(0).Item("Status")) & "','" & Trim(dtDtl_Dtl.Rows(0).Item("Unit")) & "', "
                strQueryBM &= " '" & Trim(dtDtl_Dtl.Rows(0).Item("PurUnit")) & "'," & Val(dtDtl_Dtl.Rows(0).Item("TAmount")) & ",'" & Trim(dtDtl_Dtl.Rows(0).Item("Remarks")) & "', "
                strQueryBM &= " 1,1,'" & CommonFxn.User.ID & "',Getdate(),Getdate(),'" & CommonFxn.User.ID & "','" & Trim(dtDtl_Dtl.Rows(0).Item("ColorID")) & "','" & Trim(dtDtl_Dtl.Rows(0).Item("SizeID")) & "', "
                strQueryBM &= " '" & Trim(dtDtl_Dtl.Rows(0).Item("IssueFrom")) & "'," & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl_Dtl.Rows(0).Item("IssueDate"), intDtFormat), intDtFormat) & ",'" & Trim(strRowIdDtl_Hdr) & "','" & Trim(dtDtl_Dtl.Rows(0).Item("AddOn")) & "')"
                If CommonFxn.ExecuteQuery(strQueryBM, strRowIdDtl_Dtl, "Insertion", "VPOItemDtl") < 0 Then
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    ErrorCode2Msg("Could not Insert Issue Material!!")
                    Exit Sub
                End If
                '--- Insert Issue Material Detail Input---------------------------------------------By Deepak


                ' Material Process Update And Insert------------------------------------------------By Deepak
                If Get_ProcessList() Then
                    If Trim(strRowIdDtl_Hdr) <> "" Then
                        If Not Save_Process(strRowIdDtl_Hdr) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update Material Process!")
                            Exit Sub
                        End If
                    End If
                End If
                ' Material Process Update And Insert------------------------------------------------By Deepak

                'MRP Ref Insert And Update--------------------------------------------------------------By Deepak
                If Get_VPOMRPRefList() Then
                    If Trim(strRowIdDtl_Hdr) <> "" Then
                        If Not Save_MRPRef(strRowIdDtl_Hdr) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Insert Update MRP Ref Detail!")
                            Exit Sub
                        End If
                    End If
                End If
                'MRP Ref Insert And Update--------------------------------------------------------------By Deepak


            End If




           


            '--- Commit Sql Tran ---------------------------------------------------------By Deepak
            CommonFxn.ExecuteQuery("Commit Tran")
            '--- Commit Sql Tran ---------------------------------------------------------By Deepak



            'Set Material Detail ID And IntMode=2 For Updation----------------------------By Deepak
            'intMode = 2
            'strpRowID_dtl = strRowIdDtl_Hdr
            'blnRefresh = True
            'Set Material Detail ID And IntMode=2 For Updation----------------------------By Deepak


            '' Make Query String Editable By ----------------------------------------------DK 13 Oct 2014
            'isreadonly.SetValue(Me.Request.QueryString, False, Nothing)
            'Request.QueryString.Set("Mode", 2)
            'Request.QueryString.Set("pRowDtlID", strRowIdDtl_Hdr)
            'isreadonly.SetValue(Request.QueryString, True, Nothing)
            '' Make Query String Editable By ----------------------------------------------DK 13 Oct 2014

            'ScriptManager.RegisterStartupScript(Me, Me.GetType(), "script", " VPO_AfterHeader('" & strRowIdDtl_Hdr & "','" & strOptionID & "','" & strVPOID & "','" & strVPOCapID & "','" & strpRowID & "'," & iPLoad & ",'" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');", True)
            strpRowID_dtl = strRowIdDtl_Hdr
            iInsertMode = 1
            blnRefresh = True
            'btnAddItem.Visible = False
            'btnSubmit.Visible = True
            'LoadDataTables()
            'ErrorCode2Msg("")

        End Sub
#End Region


#Region "Get Data"
        Private Function GetUpdateData() As Boolean
            Dim blnDirty As Boolean

            'OutPut Material Insert Start
            If (dtDtl_Hdr.Rows.Count > 0) Then

                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "ItemID", Trim(Request("hdMaterialID_O")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "ColorID", IIf(Val(Request("hdColor")) = 1, Trim(Request("hdColorID")), ""), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "SizeID", IIf(Val(Request("hdsize")) = 1, Trim(Request("hdSizetxt")), ""), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "Remarks", Trim(Request("txtVPOdtlRemarks")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "DelvPlace", IIf(Trim(Request("hdStoreID")) = "", Trim(dtHdr.Rows(0).Item("DelvPlace")), Trim(Request("hdStoreID"))), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "DelvDate", IIf(Trim(Request("hdIssueDate")) = "", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DelvDate")), Trim(Request("hdIssueDate"))), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "AddOn", Trim(Request("txtMaterialDescr")), blnDirty)
                If strVPOID = "01" Then
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "QtySet", Val(Request("hdPrice")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "ItemPrice", Val(Request("hdPrice")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "OrderQty", Val(Request("txtOrderQty")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "Unit", Trim(Request("hdUnitID")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "PurUnit", Trim(Request("hdPurchaseUnitID")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "TAmount", Val(Request("hdTAmt")), blnDirty)
                Else
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "OrderQty", Val(Request("txtOrderQty")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "PurUnit", Trim(Request("hdUnitID")), blnDirty)

                End If
            End If
            'OutPut Material Insert End

            If ("_11_31_36_").IndexOf(strVPOID) > 0 And strpRowID_M <> "" Then

                'Input Material Insert Start
                If (dtDtl_Dtl.Rows.Count > 0) Then
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "ItemID", Trim(Request("hdMaterialID")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "ColorID", IIf(Val(Request("hdColorMaterial")) = 1, Trim(Request("hdColorIDMaterial")), ""), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "SizeID", IIf(Val(Request("hdsizeMaterial")) = 1, Trim(Request("hdSizetxt_M")), ""), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "IssueFrom", Trim(Request("hdPlaceIDIssueMaterial")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "IssueDate", Trim(Request("hdIssueDateMaterial")), blnDirty, "D")
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "Unit", Trim(Request("hdUnitID_M")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "IssueQty", Val(Request("hdIssueQty_M")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "AddOn", Trim(Request("txtMaterialDescr_M")), blnDirty)
                End If
                'Input Material Insert End
            ElseIf strpRowID_M = "" And Trim(Request("hdMaterialID")) <> "" Then
                If (dtDtl_Dtl.Rows.Count < 1) Then AddMode(dtDtl_Dtl)
                'Input Material Insert Start
                If (dtDtl_Dtl.Rows.Count > 0) Then
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "ItemID", Trim(Request("hdMaterialID")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "ColorID", IIf(Val(Request("hdColorMaterial")) = 1, Trim(Request("hdColorIDMaterial")), ""), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "SizeID", IIf(Val(Request("hdsizeMaterial")) = 1, Trim(Request("hdSizetxt_M")), ""), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "IssueFrom", Trim(Request("hdPlaceIDIssueMaterial")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "IssueDate", Trim(Request("hdIssueDateMaterial")), blnDirty, "D")
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "Unit", Trim(Request("hdUnitID_M")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "IssueQty", Val(Request("hdIssueQty_M")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "AddOn", Trim(Request("txtMaterialDescr_M")), blnDirty)
                End If
                'Input Material Insert End

            End If


            If blnDirty Then Return True
            Return False
        End Function

        Private Function GetInsertData() As Boolean
            Dim blnDirty As Boolean
            'strsql = "Select * from VPOItemDtl Where pRowID=''   Select * from VPOItemDtl Where pRowID=''    Select * from VPOItemDtl Where pRowID=''"
            'DataSet = CommonFxn.GetData(strsql)
            'dtDtl_Hdr = DataSet.Tables(0)
            'dtDtl_Dtl = DataSet.Tables(1)
            'dtDtl_DtlRawM = DataSet.Tables(2)
            If (dtDtl_Hdr.Rows.Count < 1) Then AddMode(dtDtl_Hdr)



            'OutPut Material Insert Start
            If (dtDtl_Hdr.Rows.Count > 0) Then

                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "ItemID", Trim(Request("hdMaterialID_O")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "ColorID", IIf(Val(Request("hdColor")) = 1, Trim(Request("hdColorID")), ""), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "SizeID", IIf(Val(Request("hdsize")) = 1, Trim(Request("hdSizetxt")), ""), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "Remarks", Trim(Request("txtVPOdtlRemarks")), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "DelvPlace", IIf(Trim(Request("hdStoreID")) = "", Trim(strDelvPlaceID), Trim(Request("hdStoreID"))), blnDirty)
                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "DelvDate", IIf(Trim(Request("hdIssueDate")) = "", CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DelvDate")), Trim(Request("hdIssueDate"))), blnDirty, "D")
                blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "AddOn", Trim(Request("txtMaterialDescr")), blnDirty)
                If strVPOID = "01" Then
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "QtySet", Val(Request("hdPrice")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "ItemPrice", Val(Request("hdPrice")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "OrderQty", Val(Request("txtOrderQty")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "Unit", Trim(Request("hdUnitID")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "PurUnit", Trim(Request("hdPurchaseUnitID")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "TAmount", Val(Request("hdTAmt")), blnDirty)
                Else
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "OrderQty", Val(Request("txtOrderQty")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Hdr.Rows(0), "PurUnit", Trim(Request("hdUnitID")), blnDirty)
                End If
            End If
            'OutPut Material Insert End

            If ("_11_31_36_").IndexOf(strVPOID) > 0 Then
                If (dtDtl_Dtl.Rows.Count < 1) Then AddMode(dtDtl_Dtl)
                'Input Material Insert Start
                If (dtDtl_Dtl.Rows.Count > 0) Then
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "ItemID", Trim(Request("hdMaterialID")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "ColorID", IIf(Val(Request("hdColorMaterial")) = 1, Trim(Request("hdColorIDMaterial")), ""), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "SizeID", IIf(Val(Request("hdsizeMaterial")) = 1, Trim(Request("hdSizetxt_M")), ""), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "IssueFrom", Trim(Request("hdPlaceIDIssueMaterial")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "IssueDate", Trim(Request("hdIssueDateMaterial")), blnDirty, "D")
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "Unit", Trim(Request("hdUnitID_M")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "IssueQty", Val(Request("hdIssueQty_M")), blnDirty)
                    blnDirty = FrontObject.SetValueToDataRow(dtDtl_Dtl.Rows(0), "AddOn", Trim(Request("txtMaterialDescr_M")), blnDirty)
                End If
                'Input Material Insert End

            End If

            If blnDirty Then Return True
            Return blnDirty
        End Function

        Private Function Get_VPOMRPRefList() As Boolean
            Dim i As Integer
            Dim strMRPRefList, arrTemp(), arrVal() As String
            Dim dr(), Ndr As DataRow
            Dim blnDirty As Boolean
            strMRPRefList = Trim(Request("hdVPOMRPRef_Save"))

            If Trim(strMRPRefList) = "" Then Return False
            arrTemp = Split(strMRPRefList, "|~!")
            If IsNothing(arrTemp) Then Return False

            For i = 0 To arrTemp.Length - 1
                arrVal = Split(arrTemp(i), "!~|")
                If Trim(arrVal(0)) = "" Then Continue For
                dr = dtDtl_MRPRef.Select("MRPCostSheetID = '" & Trim(arrVal(0)) & "'")
                If dr.Length < 1 Then
                    Ndr = dtDtl_MRPRef.NewRow()
                    Ndr("SeqNo") = i + 1
                    Ndr("MRPCostSheetID") = Trim(arrVal(0))
                    Ndr("AddOnInfo") = Trim(arrVal(1))
                    Ndr("TotalConsumptionQty") = Trim(arrVal(2))

                    If strVPOID = "11" Then
                        Ndr("TotalRMaterialQty") = Trim(arrVal(3))
                        Ndr("Rate") = 0
                    Else
                        Ndr("Rate") = Trim(arrVal(3))
                        Ndr("TotalRMaterialQty") = 0
                    End If

                    Ndr("IsSelected") = Val(arrVal(4))
                    Ndr("recDirty") = 1
                    dtDtl_MRPRef.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    dr(0).Item("SeqNo") = i + 1
                    dr(0).Item("MRPCostSheetID") = Trim(arrVal(0))
                    dr(0).Item("AddOnInfo") = Trim(arrVal(1))
                    dr(0).Item("TotalConsumptionQty") = Trim(arrVal(2))
                    If strVPOID = "11" Then
                        dr(0).Item("TotalRMaterialQty") = Trim(arrVal(3))
                    Else
                        dr(0).Item("Rate") = Trim(arrVal(3))
                    End If

                    dr(0).Item("IsSelected") = Val(arrVal(4))
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next

            Return True
        End Function

        'Get And Material Process-----------------------By Deepak
        Private Function Get_ProcessList() As Boolean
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
                    Ndr("MRPRefRate") = Val(arrVal(5))
                    Ndr("MRPRefWastePage") = Val(arrVal(6))
                    Ndr("IsSelected") = Val(arrVal(7))
                    'Ndr("Ref") = Val(arrVal(6))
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
                    dr(0).Item("MRPRefRate") = Val(arrVal(5))
                    dr(0).Item("MRPRefWastePage") = Val(arrVal(6))
                    dr(0).Item("IsSelected") = Val(arrVal(7))
                    'dr(0).Item("Ref") = Val(arrVal(6))
                    dr(0).Item("recDirty") = 1
                    blnDirty = True
                End If
            Next
            Return blnDirty
        End Function
#End Region


#Region "SERVER BUTTON EVENT"

        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            strQry = ""
            ' --- Connect to Database ---------------------------------------------By Deepak
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            ' --- Connect to Database ---------------------------------------------By Deepak

            If strVPOID = "11" Then
                strQry = "Delete from VPOItemProcess  Where VPOItemDtlID='" & strpRowID_dtl & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Material Process!")
                    CommonFxn.ExecuteQuery("Rollback Tran")
                    Exit Sub
                End If
            End If

            strQry = "Delete from VPOMRPRef Where VPOItemDtlID='" & strpRowID_dtl & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Could not Delete MRP Ref!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If


            strQry = "Delete from VPOItemDtl Where VPOHdrId='" & strpRowID & "' And pRowID='" & strpRowID_dtl & "'"
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorCode2Msg("Could not Delete Material Detail!")
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If

            CommonFxn.ExecuteQuery("Commit Tran")
            blnRefresh = True
            intCloseMe = 1
        End Sub

        Private Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            strQry = ""


            ' --- Connect to Database ---------------------------------------------By Deepak
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            ' --- Connect to Database ---------------------------------------------By Deepak


            ' --- Get Data --------------------------------------------------------By Deepak
            If Not GetUpdateData() Then
                Exit Sub
            End If
            ' --- Get Data --------------------------------------------------------By Deepak


            ' --- Update Data -----------------------------------------------------By Deepak
            If Not Update_Dtl("") Then
                CommonFxn.ExecuteQuery("Rollback Tran")
                Exit Sub
            End If
            ' --- Update Data -----------------------------------------------------By Deepak

            CommonFxn.ExecuteQuery("Commit Tran")
            blnRefresh = True
            LoadDataTables()
            ErrorCode2Msg("")

        End Sub

        'Material Detial Insert Update------------------------------------------------By Deepak
        Private Function Update_Dtl(ByVal strPOStatus As String) As Boolean
            Dim iError As Integer
            iError = 0

            strQry = " Update VPOItemDtl set " & _
             " ItemPrice = " & Val(dtDtl_Hdr.Rows(0).Item("ItemPrice")) & ", "
            strQry &= " OrderQty = " & Val(dtDtl_Hdr.Rows(0).Item("OrderQty")) & ", "
            strQry &= " Unit = '" & Trim(dtDtl_Hdr.Rows(0).Item("Unit")) & "', "
            strQry &= " PurUnit = '" & Trim(dtDtl_Hdr.Rows(0).Item("PurUnit")) & "', "
            strQry &= " TAmount = " & Val(dtDtl_Hdr.Rows(0).Item("TAmount")) & ", "
            strQry &= " Remarks = '" & Replace(dtDtl_Hdr.Rows(0).Item("Remarks"), "'", "''") & "', "
            strQry &= " DelvPlace = '" & Trim(dtDtl_Hdr.Rows(0).Item("DelvPlace")) & "', "
            strQry &= " ColorID = '" & Trim(dtDtl_Hdr.Rows(0).Item("ColorID")) & "', "
            strQry &= " SizeID = '" & Trim(dtDtl_Hdr.Rows(0).Item("SizeID")) & "', "
            strQry &= " AddOn = '" & Trim(dtDtl_Hdr.Rows(0).Item("AddOn")) & "', "
            strQry &= " DelvDate= " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl_Hdr.Rows(0).Item("DelvDate"), intDtFormat), intDtFormat) & ", "
            strQry &= " recEnable=1, recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
          " Where pRowID = '" & strpRowID_dtl & "' "
            iError = CommonFxn.ExecuteQuery(strQry, strpRowID_dtl, "Updation", "VPOItemDtl")
            If iError < 0 Then
                strsql = "|" & CommonFxn.ErrObj.ErrorMessage & vbNewLine & strQry & "|"
                ErrorCode2Msg("Could not Update Material Detail!")
                Return False
            End If

            'Input Material Update And Insert-------------------------------------------------------By Deepak
            If ("_11_31_36_").IndexOf(strVPOID) > 0 Then


                If dtDtl_Dtl.Rows.Count > 0 And strpRowID_M <> "" Then
                    strQry = ""
                    strQry = " Update VPOItemDtl set ItemPrice = " & Val(dtDtl_Dtl.Rows(0).Item("ItemPrice")) & ", "
                    strQry &= " IssueQty = " & Val(dtDtl_Dtl.Rows(0).Item("IssueQty")) & ", "
                    strQry &= " Unit = '" & Trim(dtDtl_Dtl.Rows(0).Item("Unit")) & "', "
                    strQry &= " TAmount = " & Val(dtDtl_Dtl.Rows(0).Item("TAmount")) & ", "
                    strQry &= " Remarks = '" & Replace(dtDtl_Dtl.Rows(0).Item("Remarks"), "'", "''") & "', "
                    strQry &= " IssueFrom = '" & Trim(dtDtl_Dtl.Rows(0).Item("IssueFrom")) & "', "
                    strQry &= " ColorID = '" & Trim(dtDtl_Dtl.Rows(0).Item("ColorID")) & "', "
                    strQry &= " SizeID = '" & Trim(dtDtl_Dtl.Rows(0).Item("SizeID")) & "', "
                    strQry &= " AddOn = '" & Trim(dtDtl_Dtl.Rows(0).Item("AddOn")) & "', "
                    strQry &= " IssueDate= " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl_Dtl.Rows(0).Item("IssueDate"), intDtFormat), intDtFormat) & ", "
                    strQry &= " recEnable=1, recDirty=1, recUser='" & CommonFxn.User.ID & "', recDt=getdate() " & _
                  " Where pRowID = '" & strpRowID_M & "' "
                    iError = CommonFxn.ExecuteQuery(strQry, strpRowID_M, "Updation", "VPOItemDtl")
                    If iError < 0 Then
                        strsql = "|" & CommonFxn.ErrObj.ErrorMessage & vbNewLine & strQry & "|"
                        ErrorCode2Msg("Could not Input Material Detail!")
                        Return False
                    End If
                ElseIf strpRowID_M = "" And dtDtl_Dtl.Rows.Count > 0 Then
                    Dim strRowIdDtl_Dtl As String
                    strRowIdDtl_Dtl = CommonFxn.GenerateNewID("VPOItemDtl")
                    strQry = "Insert Into VPOItemDtl(pRowID,LocID,VPOHdrID,ItemID,QtySet,ItemPrice,OrderQty,IssueQty,Status,Unit,PurUnit,TAmount,Remarks,recEnable,recDirty,recUser,recAddDt,recDt,recAddUser,ColorID,SizeID,IssueFrom,IssueDate,VPOItemDtlID) "
                    strQry &= "Values('" & strRowIdDtl_Dtl & "','" & CommonFxn.ApplicationValues.Item("Location") & "','" & strpRowID & "', "
                    strQry &= " '" & Trim(dtDtl_Dtl.Rows(0).Item("ItemID")) & "'," & Val(dtDtl_Dtl.Rows(0).Item("QtySet")) & ", " & Val(dtDtl_Dtl.Rows(0).Item("ItemPrice")) & ",0,  "
                    strQry &= " '" & Val(dtDtl_Dtl.Rows(0).Item("IssueQty")) & "','" & Trim(dtDtl_Dtl.Rows(0).Item("Status")) & "','" & Trim(dtDtl_Dtl.Rows(0).Item("Unit")) & "', "
                    strQry &= " '" & Trim(dtDtl_Dtl.Rows(0).Item("PurUnit")) & "'," & Val(dtDtl_Dtl.Rows(0).Item("TAmount")) & ",'" & Trim(dtDtl_Dtl.Rows(0).Item("Remarks")) & "', "
                    strQry &= " 1,1,'" & CommonFxn.User.ID & "',Getdate(),Getdate(),'" & CommonFxn.User.ID & "','" & Trim(dtDtl_Dtl.Rows(0).Item("ColorID")) & "','" & Trim(dtDtl_Dtl.Rows(0).Item("SizeID")) & "', "
                    strQry &= " '" & Trim(dtDtl_Dtl.Rows(0).Item("IssueFrom")) & "'," & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtDtl_Dtl.Rows(0).Item("IssueDate"), intDtFormat), intDtFormat) & ",'" & Trim(strpRowID_dtl) & "')"
                    If CommonFxn.ExecuteQuery(strQry, strRowIdDtl_Dtl, "Insertion", "VPOItemDtl") < 0 Then
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        ErrorCode2Msg("Could not Insert Issue Material!!")
                        Return False
                    End If
                End If

            End If
            'Input Material Update And Insert-------------------------------------------------------By Deepak

            'MRP Ref Insert And Update--------------------------------------------------------------By Deepak
            If Get_VPOMRPRefList() Then
                If Trim(strpRowID_dtl) <> "" Then
                    If Not Save_MRPRef(strpRowID_dtl) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not Update MRP Ref Detail!")
                        Return False
                    End If
                End If
            End If
            'MRP Ref Insert And Update--------------------------------------------------------------By Deepak






            ' Material Process Update And Insert----------------------------------------------------By Deepak
            If strVPOID = "11" Then
                If Get_ProcessList() Then
                    ' --- Save Process List--------------------------------------------------
                    If Trim(strpRowID_dtl) <> "" Then
                        If Not Save_Process(strpRowID_dtl) Then
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            ErrorCode2Msg("Could not Update Process Detail!")
                            Return False
                        End If
                    End If
                End If
            End If
            ' Material Process Update And Insert----------------------------------------------------By Deepak

            Return True
        End Function
        'Material Detial Insert Update------------------------------------------------By Deepak

        'MRP Ref Insert Update--------------------------------------------------------By Deepak
        Private Function Save_MRPRef(ByVal strpRowDtl_pRoWID As String) As Boolean
            Dim i As Integer
            Dim strQry As String

            For i = 0 To dtDtl_MRPRef.Rows.Count - 1
                If dtDtl_MRPRef.Rows(i).Item("recDirty") < 1 Then Continue For
                strQry = "Select MRPCostSheetID From VPOMRPRef " & _
                    " Where Isnull(VPOItemDtlID,'') = '" & strpRowDtl_pRoWID & "' " & _
                    "       And MRPCostSheetID = '" & Trim(dtDtl_MRPRef.Rows(i).Item("MRPCostSheetID")) & "' "
                DataSet = CommonFxn.GetData(strQry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    If dtDtl_MRPRef.Rows(i).Item("IsSelected") < 1 Then Continue For

                    strQry = "Insert into VPOMRPRef (pRowID, LocID, VPOItemDtlID, SeqNo, " & _
                        " MRPCostSheetID, AddOnInfo,MaterialQty,RMaterialIssueQty,Rate,ComponentType, recDirty, recEnable, recAddDt, recUser, recAddUser,recDt) " & _
                        " Values( '" & CommonFxn.GenerateNewID("VPOMRPRef") & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                        " '" & strpRowDtl_pRoWID & "'," & _
                        " " & dtDtl_MRPRef.Rows(i).Item("SeqNo") & ", " & _
                        " '" & dtDtl_MRPRef.Rows(i).Item("MRPCostSheetID") & "', " & _
                        " '" & dtDtl_MRPRef.Rows(i).Item("AddOnInfo") & "', " & _
                        " " & Val(dtDtl_MRPRef.Rows(i).Item("TotalConsumptionQty")) & ", " & _
                        " " & Val(dtDtl_MRPRef.Rows(i).Item("TotalRMaterialQty")) & ", " & _
                        " " & Val(dtDtl_MRPRef.Rows(i).Item("Rate")) & ", " & _
                        " 1,1, 1, getDate()," & _
                        " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate())"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert MRP Ref!")
                        Return False
                    End If
                Else
                    If dtDtl_MRPRef.Rows(i).Item("IsSelected") = 1 Then
                        strQry = "Update VPOMRPRef Set " & _
                            " SeqNo = " & dtDtl_MRPRef.Rows(i).Item("SeqNo") & ", " & _
                            " AddOnInfo = '" & dtDtl_MRPRef.Rows(i).Item("AddOnInfo") & "', " & _
                            " MaterialQty = " & Val(dtDtl_MRPRef.Rows(i).Item("TotalConsumptionQty")) & ", " & _
                            " RMaterialIssueQty = " & Val(dtDtl_MRPRef.Rows(i).Item("TotalRMaterialQty")) & ", " & _
                            " Rate = " & Val(dtDtl_MRPRef.Rows(i).Item("Rate")) & ", " & _
                            " recEnable=1, recDirty=1,ComponentType=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where Isnull(VPOItemDtlID,'') = '" & strpRowDtl_pRoWID & "'" & _
                            " And MRPCostSheetID ='" & Trim(dtDtl_MRPRef.Rows(i).Item("MRPCostSheetID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update MRP Ref!")
                            Return False
                        End If
                    Else
                        strQry = "Delete VPOMRPRef " & _
                            " Where Isnull(VPOItemDtlID,'') = '" & strpRowDtl_pRoWID & "'" & _
                            " And MRPCostSheetID ='" & Trim(dtDtl_MRPRef.Rows(i).Item("MRPCostSheetID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not delete MRP Ref!")
                            Return False
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        'MRP Ref Insert Update--------------------------------------------------------By Deepak

        'Material Process Insert Update-----------------------------------------------By Deepak
        Private Function Save_Process(ByVal strpRowDtl As String) As Boolean
            Dim i As Integer
            Dim strQry As String

            For i = 0 To dtProcessList.Rows.Count - 1
                If dtProcessList.Rows(i).Item("recDirty") < 1 Then Continue For

                strQry = "Select ProcessID From VPOItemProcess " & _
                    " Where VPOItemDtlID = '" & strpRowDtl & "' " & _
                    "       And ProcessID = '" & Trim(dtProcessList.Rows(i).Item("ProcessID")) & "' "
                DataSet = CommonFxn.GetData(strQry)

                If DataSet.Tables(0).Rows.Count < 1 Then
                    If dtProcessList.Rows(i).Item("IsSelected") < 1 Then Continue For

                    strQry = "Insert into VPOItemProcess (pRowID, LocID, VPOItemDtlID, SeqNo, " & _
                        " ProcessID, AddOnInfo, Rate, WastePage,MRPRefRate,MRPRefWastePage, recDirty, recEnable, recAddDt, recUser, recAddUser,recDt, ediDt ,Remarks) " & _
                        " Values( '" & CommonFxn.GenerateNewID("VPOItemProcess") & "', " & _
                        " '" & CommonFxn.ApplicationValues.Item("Location") & "'," & _
                        " '" & strpRowDtl & "'," & _
                        " " & dtProcessList.Rows(i).Item("SeqNo") & ", " & _
                        " '" & dtProcessList.Rows(i).Item("ProcessID") & "', " & _
                        " '" & dtProcessList.Rows(i).Item("AddOnInfo") & "', " & _
                        " " & Val(dtProcessList.Rows(i).Item("Rate")) & ", " & _
                        " " & Val(dtProcessList.Rows(i).Item("WastePage")) & ", " & _
                        " " & Val(dtProcessList.Rows(i).Item("MRPRefRate")) & ", " & _
                        " " & Val(dtProcessList.Rows(i).Item("MRPRefWastePage")) & ", " & _
                        " 1, 1, getDate()," & _
                        " '" & CommonFxn.User.ID & "','" & CommonFxn.User.ID & "', getDate(), Null,'')"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        ErrorCode2Msg("Could not insert Material Processes")
                        Return False
                    End If
                Else
                    If dtProcessList.Rows(i).Item("IsSelected") = 1 Then
                        strQry = "Update VPOItemProcess Set " & _
                            " SeqNo = " & dtProcessList.Rows(i).Item("SeqNo") & ", " & _
                            " AddOnInfo = '" & dtProcessList.Rows(i).Item("AddOnInfo") & "', " & _
                            " Rate = " & Val(dtProcessList.Rows(i).Item("Rate")) & ", " & _
                            " WastePage = " & Val(dtProcessList.Rows(i).Item("WastePage")) & ", " & _
                            " MRPRefRate = " & Val(dtProcessList.Rows(i).Item("MRPRefRate")) & ", " & _
                            " MRPRefWastePage = " & Val(dtProcessList.Rows(i).Item("MRPRefWastePage")) & ", " & _
                            " recEnable=1, recDirty=1, recDt=getdate(), recUser='" & CommonFxn.User.ID & "' " & _
                            " Where VPOItemDtlID = '" & strpRowDtl & "'" & _
                            " And ProcessID ='" & Trim(dtProcessList.Rows(i).Item("ProcessID")) & "' "

                        If CommonFxn.ExecuteQuery(strQry) < 0 Then
                            ErrorCode2Msg("Could not update Material Processes")
                            Return False
                        End If
                    Else
                        strQry = "Delete VPOItemProcess " & _
                            " Where VPOItemDtlID = '" & strpRowDtl & "'" & _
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
        'Material Process Insert Update-----------------------------------------------By Deepak
#End Region


#Region "Common Funtion"
        'Add Row In Table-----------------------By Deepak
        Public Sub AddMode(ByVal Dt As DataTable)
            Dim dRow As DataRow
            dRow = Dt.NewRow()
            dRow.Item("pRowID") = ""
            dRow.Item("VPOHdrID") = strpRowID
            dRow.Item("ItemID") = ""
            dRow.Item("QtySet") = 0
            dRow.Item("ItemPrice") = 0
            dRow.Item("OrderQty") = 0
            dRow.Item("IssueQty") = 0
            dRow.Item("Status") = "00"
            dRow.Item("recEnable") = 0
            dRow.Item("recDirty") = 0
            dRow.Item("recUser") = CommonFxn.User.Name
            dRow.Item("recAddDt") = Format(Now, "dd/MMM/yyyy")
            dRow.Item("recDt") = Format(Now, "dd/MMM/yyyy")
            dRow.Item("recAddUser") = CommonFxn.User.Name
            dRow.Item("Remarks") = ""
            dRow.Item("Unit") = "" : dRow.Item("PurUnit") = ""
            dRow.Item("TAmount") = 0
            dRow.Item("IssueFrom") = ""
            dRow.Item("ColorID") = ""
            dRow.Item("SizeID") = ""
            dRow.Item("AddOn") = ""
            dRow.Item("DelvPlace") = ""
            dRow.Item("DelvDate") = Format(Now, "dd/MMM/yyyy")
            dRow.Item("IssueDate") = Format(Now, "dd/MMM/yyyy")
            'For  Base Material Issue By DK 16 Oct 2014
            dRow.Item("VPOItemDtlID") = ""
            'For  Base Material Issue By DK 16 Oct 2014
            Dt.Rows.Add(dRow)
        End Sub

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = IIf(Trim(str0ErrCode) = "", False, True)
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub




#End Region


#Region "HTML Data"
        'Common Material Detail Display in HTML Form By Deepak 20 Oct,2014
        Protected Sub VPO_MaterialDtl()
            Response.Write("<tr style='height:22px'>")
            Response.Write("<td nowrap width='2%' valign='middle' class='BorderLeftSilver BorderRight BorderBottom BorderTop'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "035" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>Material</a>&nbsp;</td>")
            Response.Write("<td width='30%' class='BorderBottom BorderTop' colspan='4'>")
            Response.Write("<input type='text' id='hdMaterialtxt_O' name='hdMaterialtxt_O' value='" & Trim(strItemName) & "' readonly class='InputNoBorder' onfocus='ItemSelected(" & Val(strVPOID) & ")' style='width:100%' TabIndex='71' />")
            Response.Write("<input type='hidden' id='hdMaterialID_O' name='hdMaterialID_O' value='" & Trim(strItemID) & "' />")
            Response.Write("<input type='hidden' id='hdColor' name='hdColor' value='" & Trim(intIsColor) & "' />")
            Response.Write("<input type='hidden' id='hdsize' name='hdsize' value='" & Trim(intIsSize) & "' />")
            Response.Write("<input type='hidden' id='hdBaseMaterial' name='hdBaseMaterial' value='" & Trim(strBaseMaterial) & "' />")

            Response.Write("<input type='text' id='hdMaterialID_O2' name='hdMaterialID_O2' value='' style='width:0px; height: 0px'  TabIndex='72' />")
            Response.Write(" </td>")
            Response.Write(" <td width='2%' class='BorderBottom BorderRightSilver BorderTop' >")
            If intMode = 1 And iCSID_Block = 0 Then
                Response.Write("<img style='CURSOR: pointer' onclick='OpenMaterialHelp( " & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & "hdMaterialtxt_O" & Chr(34) & ", " & Chr(34) & "hdMaterialID_O2" & Chr(34) & ")' alt='Select Material' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Material") & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
            End If
            Response.Write(" </td >	")

            Response.Write("<td nowrap width='2%' class='BorderRight BorderTop BorderBottom questext' valign='middle'>&nbsp;Company&nbsp;</td>")
            Response.Write("<td width='15%' class='BorderRight BorderBottom BorderTop questext'>&nbsp;" & Trim(dtHdr.Rows(0)("Company")) & "&nbsp;<input type='hidden' id='hdCompanyID' name='hdCompanyID' value='" & Trim(dtHdr.Rows(0)("CompanyID")) & "' /></td>")
            Response.Write("<td nowrap width='2%' class='BorderRight BorderBottom BorderTop questext' valign='middle' nowrap>&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("72~" & strVPOCapID & "~" & strVPOCapID & "") & "&nbsp;</td>")
            Response.Write("<td width='10%' class='BorderRight BorderBottom BorderTop questext'>&nbsp;" & IIf(Trim(dtHdr.Rows(0)("IIVPONo")) <> "", Trim(dtHdr.Rows(0)("IIVPONo")), FrontObject.removeZeros(Trim(dtHdr.Rows(0).Item("pRowID")), 3)) & "&nbsp;</td>")


            Response.Write("</tr>")

            'Category
            Response.Write(" <tr>")
            Response.Write(" <td nowrap width='5%' valign='middle' class='BorderLeftSilver BorderRight BorderBottom'>")
            Response.Write("&nbsp;<a href='javascript:jsCallMasterForm(" & Chr(34) & "035" & Chr(34) & ", " & Chr(34) & Chr(34) & ", " & Chr(34) & Chr(34) & ")' class='questions'>Category </a>&nbsp;</td>")
            Response.Write(" <td  class='BorderBottom BorderRightSilver' colspan='5'>")
            Response.Write("<input type='text' id='hdItemcat' name='hdItemcat' value='" & Trim(strCatName) & "' readonly class='InputNoBorder'  style='width:100%' TabIndex='31' />")
            Response.Write("<input type='hidden' id='hdItemcatID' name='hdItemcatID' value='' />")
            Response.Write(" </td >	")

            Response.Write(" <td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle'>&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCapID & "~02") & "&nbsp;</td>")
            Response.Write("<td  class='BorderRight BorderBottom questext'>&nbsp;" & Trim(dtHdr.Rows(0)("Vendor")) & "&nbsp;</td>")
            Response.Write(" <td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCapID & "~20") & "&nbsp;</td>")
            Response.Write("<td  class='BorderRight BorderBottom questext'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("VPODate"), intDtFormat) & "&nbsp;</td>")

            Response.Write("</tr>")
            'Category

            'Color & Width 'DPlace & Hdr
            Response.Write(" <tr height='24'>")
            Response.Write("<td nowrap width='5%' valign='middle' class='BorderLeftSilver BorderRight BorderBottom'>")
            Response.Write("&nbsp;<a href='javascript:CallForms(7)' class='questions'>Color</a>&nbsp;</td>")
            Response.Write("<td  class='BorderBottom' colspan='1'>")
            Response.Write("<input type='text' id='hdColortxt' name='hdColortxt' value='" & Trim(strColorName) & "' readonly class='questext InputNoBorder' style='width:100%' TabIndex='71' />")
            Response.Write("<input type='hidden' id='hdColorID' name='hdColorID' value='" & Trim(strColorID) & "' />")
            Response.Write("</td>")

            Response.Write("<td  class='BorderBottom'>")
            Response.Write("<img id='ImgColor' style='visibility:" & IIf(intMode = 2 And intIsColor > 0, "visible", "hidden") & ";CURSOR: pointer' onclick='jsOpenHelp(" & Chr(34) & "252" & Chr(34) & "," & Chr(34) & "hdColortxt" & Chr(34) & ", " & Chr(34) & "hdColorID" & Chr(34) & ")' alt='Select Color' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Color") & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
            Response.Write("</td >")

            Response.Write("<td nowrap width='5%' valign='middle' class='BorderLeftSilver BorderRight BorderBottom questext'>")
            Response.Write("&nbsp;Width&nbsp;</td>")
            Response.Write("<td  class='BorderBottom' colspan='1'>")
            Response.Write("<input type='text' id='hdSizetxt' width='90%' name='hdSizetxt' value='" & Trim(strSizeName) & "' " & IIf(intIsSize > 0, "", "readonly") & " class='questext " & IIf(intIsSize > 0, "InputBorder", "InputNoBorder") & "' style='width:100%' TabIndex='71' />")
            Response.Write("</td>")
            Response.Write("<td  class='BorderBottom BorderRightSilver'>")
            ' Response.Write("<img id='ImgSize' style=' visibility:" & IIf(intMode = 2 And intIsSize > 0, "visible", "hidden") & "; CURSOR: pointer' onclick='OpenHelp( 206," & Chr(34) & "hdSizetxt" & Chr(34) & ", " & Chr(34) & "hdSizeID" & Chr(34) & ")' alt='Select Product' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
            Response.Write("</td >	")


            Response.Write(" <td nowrap width='2%' class='BorderRight BorderBottom questext' valign='middle'>&nbsp;Delivery Place&nbsp;</td>")
            Response.Write("<td  class='BorderRight BorderBottom questext'>&nbsp;" & Trim(dtHdr.Rows(0)("DPlace")) & "&nbsp;</td>")
            Response.Write(" <td nowrap width='2%' class='BorderLeft BorderRight BorderBottom questext' valign='middle'>&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCapID & "~21") & "&nbsp;</td>")
            Response.Write("<td  class='BorderRight BorderBottom questext'>&nbsp;" & CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("DelvDate"), intDtFormat) & "&nbsp;</td>")
            Response.Write("</tr>")
            'Color & Width 'DPlace & Hdr

            'DelvPlace & DelvDate
            Response.Write(" <tr>")
            Response.Write(" <td nowrap width='5%' valign='middle' class='BorderLeftSilver BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCapID & "~04") & "&nbsp;</td>")
            Response.Write(" <td  class='BorderBottom' colspan='1'>")
            Response.Write("<input type='text' id='hdStore' name='hdStore' value='" & Trim(strDelvPlaceName) & "' readonly class='InputNoBorder' style='width:100%' TabIndex='71' />")
            Response.Write("<input type='hidden' id='hdStoreID' name='hdStoreID' value='" & Trim(strDelvPlaceID) & "' />")
            Response.Write(" </td >	")
            Response.Write(" <td  class='BorderBottom' >")

            Response.Write("<img style='CURSOR: pointer' onclick='jsOpenHelp( " & Chr(34) & "793" & Chr(34) & "," & Chr(34) & "hdStore" & Chr(34) & ", " & Chr(34) & "hdStoreID" & Chr(34) & ")' alt='Select Delivery Place' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCapID & "~04", "Select") & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")

            Response.Write(" </td >	")
            Response.Write(" <td nowrap width='5%' valign='middle' class='BorderLeftSilver BorderRight BorderBottom questext2'>")
            Response.Write("&nbsp;" & CommonFxn.CodeGenerationLogic.GetFieldCaption("76~" & strVPOCapID & "~21") & "&nbsp;</td>")
            Response.Write(" <td  class='BorderBottom BorderRightSilver' colspan='2'>")

            If dtDtl_Hdr.Rows.Count > 0 And intMode = 2 Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtIssueDate", "hdIssueDate", strDelvDate, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCapID & "~21", "Select"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCapID & "~21", "")))
            Else
                Response.Write(FrontObject.GetC1DateTextHTML("txtIssueDate", "hdIssueDate", strDelvDate, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCapID & "~21", "Select"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(1, "76~" & strVPOCapID & "~21", "")))
            End If
            Response.Write(" </td >	")
            Response.Write(" <td nowrap width='2%' rowspan='2'class='BorderRight BorderBottom questext' valign='top'>&nbsp;Material</Br>&nbsp; Descripation&nbsp;</td>")
            Response.Write(" <td nowrap width='2%' rowspan='2' colspan='3' class='BorderRight BorderBottom questext' valign='top'></Br>")
            Response.Write("<textarea id='txtMaterialDescr' name='txtMaterialDescr' TabIndex='13' rows='6' readonly class='inputNoBorder questext2' style='width:99%' onblur='javascript:CheckTextAreaLength(this,2000)'>" & strAddon & "</textarea>")
            Response.Write("</td >	")

            Response.Write("</tr>")



            VPO_Qty()



        End Sub

        Public Sub VPO_Qty()





            If strVPOID = "01" Then
                'New Entry
                Response.Write("<tr>")
                Response.Write(" <td nowrap  colspan='6' valign='Top' align='Left' class='BorderRightSilver BorderBottom'>")
                Response.Write("<table width='100%' cellspacing='0' cellpadding='2' border='0'><tr class='silver'>")
                Response.Write("<tr class='silver' height='22px'>")
                Response.Write("<td nowrap align='Left' valign='middle' colspan='6'  class='BorderLeftSilver BorderRightSilver BorderTopSilver BorderBottom'>&nbsp;")
                Response.Write("Quantity Detail")
                Response.Write("</td>")
                Response.Write("</tr>")
                Response.Write("<tr height='22px'>")
                Response.Write("<td  width='55%' nowrap align='Left' valign='middle'  class='BorderLeftSilver BorderTopSilver BorderBottom BorderRight'>&nbsp;Ordered Quantity&nbsp;</td>")
                Response.Write(" <td  width='30%' class='BorderBottom BorderTopSilver' colspan='3'>")
                Dim strChangePUnit As String
                strChangePUnit = "SetComboBoxByID(" & Chr(34) & "cboPurchaseUnit" & Chr(34) & ", " & Chr(34) & "hdPurchaseUnitID" & Chr(34) & ", " & Chr(34) & Chr(34) & "); UnitConversion(0);"
                Response.Write(" <select id='cboPurchaseUnit" & "' name='cboPurchaseUnit" & "' " & _
                 " " & IIf(intMode > 0, " onchange='" & strChangePUnit & "' ", " disabled ") & " class='InputBorder questext2' style='width:80%;font-size:x-small;height:22px;' ></select>")
                Response.Write(" <input type='hidden' id='hdPurchaseUnitID" & "' name='hdPurchaseUnitID" & "' value='" & Trim(strPUnit) & "'  />")
                Response.Write("</td>")
                Response.Write("<td nowrap  align='Left' valign='middle'  class='BorderTopSilver BorderBottom BorderRightSilver' colspan='2'>&nbsp;")
                Response.Write("<input type='text' id='txtOrderQty' PlaceHolder='Enter Qty' name='txtOrderQty' onblur='UnitConversion(0)' onchange='UnitConversion(0)' value='" & Trim(strOQty) & "' class='InputBorder questext2'  style='width:80%;' TabIndex='31' />")
                Response.Write("</td>")
                Response.Write("</tr>")


                Response.Write("<tr height='22px'>")
                Response.Write("<td nowrap align='Left' valign='middle'  class='BorderLeftSilver BorderBottom BorderRight'>&nbsp;Consumption Quantity&nbsp;</td>")
                Response.Write(" <td  class='BorderBottom' colspan='3'>")
                Dim strOnChange1 As String
                strOnChange1 = "SetComboBoxByID(" & Chr(34) & "cboUnit" & Chr(34) & ", " & Chr(34) & "hdUnitID" & Chr(34) & ", " & Chr(34) & Chr(34) & ")"
                Response.Write(" <select id='cboUnit" & "' name='cboUnit" & "' " & _
                " " & IIf(intMode > 0, " onchange='" & strOnChange1 & "' ", " disabled ") & "  class='InputBorder questext2'  style='width:80%;font-size:x-small;height:22px;' disabled></select>")
                Response.Write(" <input type='hidden' id='hdUnitID" & "' name='hdUnitID" & "' value='" & Trim(strCUnit) & "'  />")
                Response.Write(" </td >	")
                Response.Write("<td nowrap align='Left' valign='middle'  class='BorderBottom BorderRightSilver' colspan='2'>&nbsp;")
                Response.Write("<input type='text' id='hdCosumQty' name='hdCosumQty' value='' readonly class='InputNoBorder questext2' style='width:80%;' TabIndex='900' />")
                Response.Write("<a id='UnitAnchor' name='UnitAnchor'>")
                Response.Write("<img id='UnitImg' name='UnitImg' title='' />")
                Response.Write("</a>")
                Response.Write("</td>")

                Response.Write("</tr>")

                Response.Write("<tr height='22px'>")
                Response.Write("<td nowrap align='Left' valign='middle'  class='BorderLeftSilver BorderBottom BorderRight'>&nbsp;Price&nbsp;</td>")
                Response.Write(" <td  class='BorderBottom ' colspan='3'>")
                Response.Write(" <input type='text' id='hdCurrName1' name='hdCurrName1' readonly class='InputNoBorder questext2' value='" & Trim(strCurrencyName) & "'  />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='Left' valign='middle'  class='BorderBottom BorderRightSilver' colspan='2'>&nbsp;")
                Response.Write("<input type='text' id='hdPrice' PlaceHolder='Enter Price' onchange='CalAmount()' name='hdPrice' value='" & Trim(strPrice) & "' class='InputBorder questext2'  style='width:80%;' TabIndex='31' />")
                Response.Write("</td>")
                Response.Write("</tr>")


                Response.Write("<tr height='22px'>")
                Response.Write("<td nowrap align='Left' valign='middle'  class='BorderLeftSilver BorderBottom BorderRight'>&nbsp;Total Amount&nbsp;</td>")
                Response.Write(" <td  class='BorderBottom' colspan='3'>")
                Response.Write(" <input type='text' id='hdCurrName2' name='hdCurrName2' readonly class='InputNoBorder questext2' value='" & Trim(strCurrencyName) & "'  />")
                Response.Write("</td>")
                Response.Write("<td nowrap align='Left' valign='middle'  class='BorderBottom BorderRightSilver' colspan='2'>&nbsp;")
                Response.Write("<input type='text' id='hdTAmt' name='hdTAmt'  value='" & strTAmount & "' readonly class='InputNoBorder questext2'  style='width:80%;' TabIndex='31' />")
                Response.Write("</td>")
                Response.Write("</tr>")


                Response.Write("<tr height='22px' style='display:none;'>")
                Response.Write(" <td nowrap width='5%' valign='middle' class='BorderRight BorderBottom'> &nbsp;Qty Per Set&nbsp;</td>")
                Response.Write("<td  class='BorderBottom BorderRight' colspan='5'>")
                Response.Write("<input type='text' id='hdQtyPSet' name='hdQtyPSet'  value='1' readonly class='InputNoBorder'  style='width:35%;' TabIndex='31' />")
                Response.Write("</td>")
                Response.Write("</tr>")
                Response.Write("</table>")
                Response.Write(" </td >	")
                Response.Write("</tr>")
                'New Entry
            Else
                Response.Write("<tr>")
                Response.Write("<td  width='1%' nowrap align='Left' valign='middle'  class='BorderLeftSilver BorderBottom BorderRight'>&nbsp;Unit&nbsp;</td>")
                Response.Write(" <td class='BorderBottom' colspan='2'>")
                Dim strOnChange1 As String
                strOnChange1 = "SetComboBoxByID(" & Chr(34) & "cboUnit" & Chr(34) & ", " & Chr(34) & "hdUnitID" & Chr(34) & ", " & Chr(34) & Chr(34) & ")"
                Response.Write(" <select id='cboUnit" & "' name='cboUnit" & "' " & _
                " " & IIf(intMode > 0, " onchange='" & strOnChange1 & "' ", " disabled ") & "  class='InputBorder questext2'  style='width:80%;font-size:x-small;height:22px;'></select>")
                Response.Write(" <input type='hidden' id='hdUnitID" & "' name='hdUnitID" & "' value='" & Trim(strPUnit) & "'  />")
                Response.Write(" </td >	")
                Response.Write("<td  width='1%' nowrap align='Left' valign='middle'  class='BorderLeftSilver BorderBottom BorderRight'>&nbsp;Ordered Qty&nbsp;</td>")
                Response.Write("<td nowrap  align='Left' valign='middle'  class='BorderBottom BorderRightSilver' colspan='2'>")
                Response.Write("<input type='text' id='txtOrderQty' PlaceHolder='Enter Qty' name='txtOrderQty' onblur='checkMoney(this, 0)' onchange='CalculateIssueQty()' value='" & Val(strOQty) & "' class='InputBorder questext2'  style='width:100px;' TabIndex='31' />")
                Response.Write("</td>")
                Response.Write("</tr>")

            End If



        End Sub
        'Common Material Detail Display in HTML Form By Deepak 20 Oct,2014


        'Matrial Process Part in HTML Form By Deepak 20 Oct,2014
        Protected Sub MaterialProcess()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "VPOItemProcess")

            Response.Write("<table name='exHdrProcessList' id='exHdrProcessList' " _
                          & " style='display:" & IIf((intMode = 2 Or iCSID_Block = 1) And strVPOID = "11", "block", "none") & ";' " _
                          & " cellspacing='0' cellpadding='1' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='24'>")
            '1
            Response.Write("<td nowrap width='1%' align='Left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                            " onclick='ShowTree(" & Chr(34) & "VPOItemProcess" & Chr(34) & ",true)' " & _
                            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                    & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                            " name='exImgVPOItemProcess' id='exImgVPOItemProcess' />")
            Response.Write("&nbsp;<a id='ProcessList' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VPOItemProcess" & Chr(34) & ",true)'>")
            Response.Write("Process List</a></td>")
            Response.Write("<td align='right' class='BorderTopSilver '>&nbsp;</td>")

            Response.Write("<td id='exVPOItemProcessNot' colpsan='1' name='exVPOItemProcessNot' " _
                             & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'" _
                             & " align='right' class='BorderTopSilver '>&nbsp;</td>")
            '3
            Response.Write("<td nowrap id='exVPOItemProcess' name='exVPOItemProcess' align='right' colpsan='1' valign='middle' class='BorderTopSilver'" & _
                           " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:MaterialProcess_OpenActivityHelp()'>Add New Process</a>")
            Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;")
            Response.Write("<input type='button' name='btnMaterialProcess_AddRow' id='btnMaterialProcess_AddRow' onclick='MaterialProcess_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdMaterialProcess_AddRowDs' id='hdMaterialProcess_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdMaterialProcess_AddRowID' id='hdMaterialProcess_AddRowID' />")
            Response.Write("<input type='hidden' name='hdMaterialProcess_Save' id='hdMaterialProcess_Save' />")
            Response.Write("</td>")
            '4
            Response.Write("<td width='1%' nowrap align='right'  valign='middle' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")

            Response.Write("</tr>")

            Response.Write("<tr id='exVPOItemProcess' name='exVPOItemProcess' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td width='85%'  colspan='1' valign='top' class='BorderTopSilver BorderLeftSilver BorderRightSilver'>")
            Response.Write("<table name='MaterialProcess_Table' id='MaterialProcess_Table'  width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")
            Response.Write("</table>")
            Response.Write("</td>")

            Response.Write("<td colspan='2' width='14%' align='center' class='BorderTopSilver'>")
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
            Response.Write("<td colspan='1' width='1%' class='BorderTopSilver BorderRightSilver'></td>")
            Response.Write("</td>")

            Response.Write("</tr>")
            Response.Write("<tr><td colspan='3' class='FourPX BorderTopSilver'>&nbsp;</td><td colspan='1' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
        'Matrial Process Part in HTML Form By Deepak 20 Oct,2014


        'MRP Ref Part in HTML Form By Deepak 27 Oct,2014
        Protected Sub MRPRef()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "VPOMRPRef")

            Response.Write("<table name='exVPOMRPRefTable' id='exVPOMRPRefTable' " _
                          & " style='display:" & IIf((intMode = 2 Or iCSID_Block = 1) And ("_01_11_").IndexOf(strVPOID) > 0, "block", "none") & ";' " _
                          & " cellspacing='0' cellpadding='1' width='100%' border='0'>")

            Response.Write("<tr class='silver' height='24'>")
            '1
            Response.Write("<td nowrap width='1%' align='Left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                            " onclick='ShowTree(" & Chr(34) & "VPOMRPRef" & Chr(34) & ",true)' " & _
                            " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                                    & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                            " name='exImgVPOMRPRef' id='exImgVPOMRPRef' />")
            Response.Write("&nbsp;<a id='AnchorVPOMRPRef' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VPOMRPRef" & Chr(34) & ",true)'>")
            Response.Write("MRP Ref.</a></td>")
            Response.Write("<td class='BorderTopSilver '>&nbsp;</td>")
            '2
            Response.Write("<td id='exVPOMRPRefNot' width='1%' name='exVPOMRPRefNot' " _
                             & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "none", "") & "'" _
                             & " align='right' class='BorderTopSilver '>&nbsp;</td>")
            '3
            Response.Write("<td nowrap id='exVPOMRPRef'  width='1%' name='exVPOMRPRef' align='right' valign='middle' class='BorderTopSilver'" & _
                           " style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='javascript:VPO_MRPRefHelp(" & Chr(34) & strVPOID & Chr(34) & "," & Chr(34) & sVendorID & Chr(34) & ")'>Add MRP Ref</a>")
            Response.Write("&nbsp;&nbsp;<span class='AncHomePage XXSmall'>|</span>&nbsp;")

            'Html Control
            Response.Write("<input type='button' name='btnMaterialMRPRef_AddRow' id='btnMaterialMRPRef_AddRow' onclick='MaterialMRPRef_HelpSelected()' style='width:0px;height:0px;visibility:hidden' />")
            Response.Write("<input type='hidden' name='hdMaterialMRPRef_AddRowDs' id='hdMaterialMRPRef_AddRowDs' />")
            Response.Write("<input type='hidden' name='hdMaterialMRPRef_AddRowID' id='hdMaterialMRPRef_AddRowID' />")
            Response.Write("<input type='hidden' name='hdVPOMRPRef_Save' id='hdVPOMRPRef_Save' />")
            'Html Control

            Response.Write("</td>")
            '4
            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")
            'Entry
            Response.Write("<tr id='exVPOMRPRef' name='exVPOMRPRef' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td width='85%'  colspan='3' valign='top' class='BorderTopSilver BorderLeftSilver BorderRightSilver'>")
            'MRP Ref Table Start

            Response.Write("<table name='MaterialMRPRef_Table' id='MaterialMRPRef_Table'  width='100%' cellpadding='2' cellspacing='0' border='0' bordercolor='silver'>")
            Response.Write("</table>")

            'MRP Ref Table Start
            Response.Write("</td>")

            Response.Write("<td colspan='1' width='1%' align='center' class='BorderTopSilver BorderRightSilver'></td>")
            Response.Write("</tr>")
            'Entry
            Response.Write("<tr><td colspan='3' class='FourPX BorderTopSilver'>&nbsp;</td><td colspan='1' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
        'MRP Ref Part in HTML Form By Deepak 27 Oct,2014

        'Issue Material Part in HTML Form By Deepak 20 Oct,2014
        Protected Sub IssueMaterial()
            'New Change
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "VPOItemRawMaterial")
            Response.Write("<table name='MaterialDtl' id='MaterialDtl' " _
                             & " style='display:" & IIf((intMode = 2 Or iCSID_Block = 1) And ("_11_").IndexOf(strVPOID) > 0, "block", "none") & ";' " _
                             & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")

            Response.Write("<td nowrap width='1%' align='left' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "VPOItemRawMaterial" & Chr(34) & ", true)' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgVPOItemRawMaterial' id='exImgVPOItemRawMaterial' />")
            Response.Write("&nbsp;<a id='IssueMaterial' class='questions Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VPOItemRawMaterial" & Chr(34) & ",true)'>")
            Response.Write("Issue Material</a></td>")



            Response.Write("<td colspan='11' " _
                            & " align='right'  class='BorderTopSilver '>&nbsp;</td>")
            Response.Write("</td>")




            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")


            Response.Write("</tr>")


            'Issue Material
            Response.Write("<tr  id='exVPOItemRawMaterial' name='exVPOItemRawMaterial' height='28' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")

            Response.Write("<td width='1%' nowrap align='left' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>&nbsp;Raw Material&nbsp;</td>")
            Response.Write("<td nowrap  width='16%' align='left' colspan='2' valign='middle' class='BorderTopSilver  BorderLeftWhite'>")
            Response.Write("<input type='text' id='hdMaterialtxt' name='hdMaterialtxt' value='" & strMaterialName_M & "' readonly class='InputNoBorder' onfocus='LoadMtrDtl(" & Val(strVPOID) & ")' style='width:100%' TabIndex='71' />")
            Response.Write("<input type='hidden' id='hdMaterialID' name='hdMaterialID' value='" & strMaterialID_M & "' />")
            Response.Write("<input type='hidden' id='hdMaterialID2' name='hdMaterialID2' value='' />")
            Response.Write("<input type='hidden' id='hdColorMaterial' name='hdColorMaterial' value='" & intIsColor_M & "' />")
            Response.Write("<input type='hidden' id='hdsizeMaterial' name='hdsizeMaterial' value='" & intIsSize_M & "' />")
            Response.Write("<input type='hidden' id='hdRawMaterialAvbl' name='hdRawMaterialAvbl' value='" & strRawMaterial_M & "' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left'  width='14%' valign='middle' colspan='3' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>")
            If (intMode = 1 Or strpRowID_M = "") And iCSID_Block = 0 Then
                Response.Write("<img style='CURSOR: pointer' onclick='OpenMaterialHelp( " & Chr(34) & strOptionID & Chr(34) & "," & Chr(34) & "hdMaterialtxt" & Chr(34) & ", " & Chr(34) & "hdMaterialID2" & Chr(34) & ")' alt='Select Raw Material' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Raw Material") & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
            End If
            Response.Write("</td>")


            Response.Write("<td width='1%' width='1%' nowrap align='left' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>&nbsp;Category&nbsp;</td>")
            Response.Write("<td nowrap align='left'  width='30%' colspan='5' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("<input type='text' id='hdCatMaterial' readonly class='questext InputNoBorder' name='hdCatMaterial' value='" & strCatName_M & "' />")
            Response.Write("<input type='hidden' id='hdCatMaterialID' name='hdCatMaterialID' value='' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='left' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'></td>")
            Response.Write("</tr>")



            Response.Write("<tr  id='exVPOItemRawMaterial' name='exVPOItemRawMaterial' height='28' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td width='1%' nowrap align='left' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>&nbsp;Color&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("<input type='text' id='hdColortxtMaterial1' name='hdColortxtMaterial1' value='" & strColorName_M & "' readonly class='questext InputNoBorder' style='width:100%' TabIndex='71' />")
            Response.Write("<input type='hidden' id='hdColorIDMaterial' name='hdColorIDMaterial' value='" & strColorID_M & "' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>")
            Response.Write("<img id='ImgColorMaterial' style='visibility:" & IIf(intIsColor_M > 0 And intMode = 2, "visible", "hidden") & ";CURSOR: pointer' onclick='jsOpenHelp(" & Chr(34) & "252" & Chr(34) & "," & Chr(34) & "hdColortxtMaterial1" & Chr(34) & ", " & Chr(34) & "hdColorIDMaterial" & Chr(34) & ")' alt='Select Color' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Color") & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='left' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>&nbsp;Width&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("<input type='text' id='hdSizetxt_M' name='hdSizetxt_M' value='" & Trim(strSizeName_M) & "' " & IIf(intIsSize_M > 0, "", "readonly") & " class='questext " & IIf(intIsSize_M > 0, "InputBorder", "InputNoBorder") & "' style='width:70%' TabIndex='71' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>")
            'Response.Write("<img id='ImgSizeMaterial' style='visibility:" & IIf(intIsSize_M > 0 And intMode = 2, "visible", "hidden") & ";CURSOR: pointer' onclick='OpenHelp(252," & Chr(34) & "hdSizetxtMaterial" & Chr(34) & ", " & Chr(34) & "hdSizeIDMaterial" & Chr(34) & ")' alt='Select Product' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
            Response.Write("</td>")

            Response.Write("<td width='1%' nowrap align='left'  rowspan='2' valign='top' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>&nbsp;Material</br>&nbsp;Descripation</td>")
            Response.Write("<td nowrap align='left' rowspan='2' colspan='5' valign='middle' class='BorderTopSilver  BorderLeftWhite'>")
            Response.Write("<textarea id='txtMaterialDescr_M' PlaceHolder='Material Descripation' name='txtMaterialDescr_M' TabIndex='13' rows='5' class='inputNoBorder questext2' style='width:99%' onblur='javascript:CheckTextAreaLength(this,2000)'>" & strAddon_M & "</textarea>")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='left' rowspan='3' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'></td>")
            Response.Write("</tr>")


            'Response.Write("<tr  id='exVPOItemRawMaterial' name='exVPOItemRawMaterial' height='28' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<tr  id='exVPOItemRawMaterial' name='exVPOItemRawMaterial' height='28' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td width='1%' nowrap align='left' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>&nbsp;Issue Place&nbsp;</td>")
            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver BorderLeftWhite'>")
            Response.Write("<input type='text' id='hdPlacetxtIssueMaterial' name='hdPlacetxtIssueMaterial' value='" & strIssueFromName_M & "' readonly class='questext InputNoBorder' style='width:100%' TabIndex='71' />")
            Response.Write("<input type='hidden' id='hdPlaceIDIssueMaterial' name='hdPlaceIDIssueMaterial' value='" & strIssueFromID_M & "' />")
            Response.Write("</td>")
            Response.Write("<td nowrap align='left' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>")
            Response.Write("<img style='CURSOR: pointer' onclick='jsOpenHelp( " & Chr(34) & "793" & Chr(34) & "," & Chr(34) & "hdPlacetxtIssueMaterial" & Chr(34) & ", " & Chr(34) & "hdPlaceIDIssueMaterial" & Chr(34) & ")' alt='Select Store Or Production Unit' " & CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Store Or Production Unit'") & " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/file.gif' name='imgHelp' TabIndex='92' />")
            Response.Write("</td>")
            Response.Write("<td width='1%' nowrap align='left' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>&nbsp;Issue Date&nbsp;</td>")
            Response.Write("<td nowrap align='left' colspan='2' valign='middle' class='BorderTopSilver BorderRightSilver BorderLeftWhite'>")
            If strIssueDate_M <> "" And intMode = 2 Then
                Response.Write(FrontObject.GetC1DateTextHTML("txtIssueDateMaterial", "hdIssueDateMaterial", strIssueDate_M, , True, False, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Issue Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Issue Date")))
            Else
                Response.Write(FrontObject.GetC1DateTextHTML("txtIssueDateMaterial", "hdIssueDateMaterial", "", , True, False, ImgTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Select Issue Date"), TxtTitle:=CommonFxn.CodeGenerationLogic.GetFieldToolTip(0, "Issue Date")))
            End If
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr  id='exVPOItemRawMaterial' name='exVPOItemRawMaterial' height='28px' style='display: " & IIf(intExShowNoShow = FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td  width='1%' nowrap align='Left' valign='middle'  class='BorderTopSilver BorderRightSilver BorderLeftWhite'>&nbsp;Issue Unit&nbsp;</td>")
            Response.Write(" </td >	")
            Response.Write(" <td  class='BorderTopSilver BorderRightSilver BorderLeftWhite' colspan='2'>")

            'CUnit
            Dim strOnChange_M As String
            strOnChange_M = "SetComboBoxByID(" & Chr(34) & "cboUnit_M" & Chr(34) & ", " & Chr(34) & "hdUnitID_M" & Chr(34) & ", " & Chr(34) & Chr(34) & ")"
            Response.Write(" <select id='cboUnit_M" & "' name='cboUnit_M" & "' " & _
                " " & IIf(intMode > 0, " onchange='" & strOnChange_M & "' ", " disabled ") & "  class='InputBorder questext2'  style='width:80%;font-size:x-small;height:22px;'></select>")
            Response.Write(" <input type='hidden' id='hdUnitID_M" & "' name='hdUnitID_M" & "' value='" & Trim(strCUnit_M) & "'  />")
            'CUnit

            Response.Write(" </td >	")
            Response.Write("<td  width='1%' nowrap align='Left' valign='middle'  class='BorderTopSilver BorderRightSilver BorderLeftWhite'>&nbsp;Issue Quantity&nbsp;</td>")
            Response.Write(" </td >	")
            Response.Write(" <td class='BorderTopSilver BorderRightSilver BorderLeftWhite' colspan='2'>")
            Response.Write("<input type='text' id='hdIssueQty_M' name='hdIssueQty_M' PlaceHolder='Enter Qty' readonly onblur='checkMoney(this, 0)' onchange='checkMoney(this, 0)' value='" & Trim(strIssueQty_M) & "' class='InputBorder questext2'  style='width:105px;' TabIndex='31' />")
            Response.Write("<br><div id='DivStockAval' name='DivStockAval'></div> </td >	")
            Response.Write(" </tr>")



            Response.Write("<tr><td colspan='13' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
            'New Change




        End Sub
        'Issue Material Part in HTML Form By Deepak 20 Oct,2014



        'Remark Part in HTML Form By Deepak 20 Oct,2014
        Public Sub DisplayRemarks()
            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "VPOItemRemark")
            Response.Write("<table name='exVPOItemRemarkTable' id='exVPOItemRemarkTable' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.NoShow, "none", "") & "' " _
                & " cellspacing='0' cellpadding='0' width='100%' border='0'>")
            Response.Write("<tr class='silver' height='24'>")
            Response.Write("<td nowrap width='1%' align='right' valign='middle' class='BorderTopSilver BorderLeftSilver'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                    " onclick='ShowTree(" & Chr(34) & "VPOItemRemark" & Chr(34) & ")' " & _
                    " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                            & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                    " name='exImgVPOItemRemark' id='exImgVPOItemRemark' />")
            Response.Write("</td>")
            Response.Write("<td nowrap colspan='4' align='left' valign='middle' class='BorderTopSilver'>")
            Response.Write("&nbsp;<a id='Items' name='Items' class='questext Bold SmallCaps' href='javascript:ShowTree(" & Chr(34) & "VPOItemRemark" & Chr(34) & ")'>")
            Response.Write("Remarks</a></td>")

            Response.Write("<td width='1%' nowrap align='right' valign='middle' class='BorderTopSilver BorderLeftWhite BorderRightSilver'>")
            Response.Write("&nbsp;<a class='AncHomePage XXSmall' href='#Top'>Top</a>&nbsp;")
            Response.Write("</td>")
            Response.Write("</tr>")

            Response.Write("<tr id='exVPOItemRemark' name='exVPOItemRemark' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td colspan='6' valign='top' class='BorderRightSilver silver'>")

            Response.Write("<textarea id='txtVPOdtlRemarks' PlaceHolder='Enter Remark' name='txtVPOdtlRemarks' TabIndex='189' rows='5' class='inputNoBorder questext2' style='width:97.7%' onblur='javascript:CheckTextAreaLength(this,2000)' " & IIf(intMode > 0, "", " readOnly ") & ">" & Replace(strRemark, "'", "&#039;") & "</textarea>")


            Response.Write("</td>")

            Response.Write("</tr>")
            Response.Write("<tr><td colspan='6' class='BorderTopSilver FourPX'>&nbsp;</td></tr>")
            Response.Write("</table>")
        End Sub
        'Remark Part in HTML Form By Deepak 20 Oct,2014
#End Region


#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../../ajax/BuyerEaseBH.VPOItemEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------

            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScripts", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("BoxOver_JS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/boxover.js")
            Page.ClientScript.RegisterClientScriptInclude("VPOMaterialEntry", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Vendor PO/Scripts/VPOMaterialEntry.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('VPOItemEntry', VPOItemEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------       
            sbScript.Append(FrontObject.JSComboArrayX(FrontObject.GetGenMstDataTable("050"), "Unit", False))

            sbScript.Append(" FillComboFromArray('cboUnit', UnitArray, 'hdUnitID','-Same as Unit-'); " & vbNewLine)
            sbScript.Append(" FillComboFromArray('cboPurchaseUnit', UnitArray, 'hdPurchaseUnitID','-Same as Unit-'); " & vbNewLine)


            sbScript.Append(" FillComboFromArray('cboUnit_M', UnitArray, 'hdUnitID_M','-Same as Unit-'); " & vbNewLine)





            ' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)



            If blnRefresh Then
                sbScript.Append("var oObj, oForm = GetParentObjectByID('Form1');" & vbNewLine)
                sbScript.Append("if(oForm != null) {" & vbNewLine)

                sbScript.Append("   oObj = GetParentObjectByID('btnRefresh');" & vbNewLine)

                sbScript.Append("   if(oObj != null) oObj.click();" & vbNewLine)
                sbScript.Append("}" & vbNewLine)
            End If

            If iInsertMode = 1 Then
                sbScript.Append("parent.location = 'VPOItemEntry.aspx?OptionID=" & strOptionID & "&mode=2&VPOID=" & strVPOID & "&VPOCapID=" & strVPOCapID & "&VPORowID=" & strpRowID & "&pRowDtlID=" & strpRowID_dtl & "&PLoad=" & iPLoad & "';" & vbNewLine)
                sbScript.Append("return;" & vbNewLine)
            End If

            ' ----------------------------------------------------------------------




            If intCloseMe = 1 Then sbScript.Append("CloseME();" & vbNewLine)
            If Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(900, screen.availHeight - 20, true);" & vbNewLine)
            End If

            If Trim(strVPOID) = "01" Then
                If intMode = 2 Then sbScript.Append("UnitConversion(0)")
            End If

            sbScript.Append("}" & vbNewLine)



            'If Trim(strVPOID) = "01" Then sbScript.Append("   jSearchOn = " & Chr(34) & "  MaterialID = '" & Chr(34) & " + jMaterial + " & Chr(34) & "' And Isnull(ComponentID,'')='1'  " & Chr(34) & ";" & vbNewLine)
            'If Trim(strVPOID) = "11" Then sbScript.Append("   jSearchOn = " & Chr(34) & "  Isnull(MaterialID,'')='" & Chr(34) & " + jMaterial + " & Chr(34) & "' And Isnull(ComponentID,'')='1'  " & Chr(34) & ";" & vbNewLine)



            '' ---- Material Process -------------------------------------
            sbScript.Append(BuildClientSideScript_MaterialProcess())
            '' ----------------------------------------------------------------------

            '' ---- MRP Ref -------------------------------------By Deepak
            sbScript.Append(BuildClientSideScript_MRPRef())
            '' ---- MRP Ref -------------------------------------By Deepak


            '' ---- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            '' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

        'Material Process Script Bind On Run Time--------------------By Deepak
        Protected Function BuildClientSideScript_MaterialProcess() As String
            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("MaterialProcess", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Vendor PO/Scripts/MaterialProcess.js")
            strSomeScript &= "MaterialProcess_setVars(2, " & CommonFxn.User.ScreenType & ");" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data --------------------------------------------------------------------------------- 
            If iCSID_Block = 1 And strVPOID = "11" Then
                If IsNothing(dt_CSIDReturnProcess) Then Return ""

                For iLoop = 0 To dt_CSIDReturnProcess.Rows.Count - 1

                    strSomeScript &= "MaterialProcess_addItem( " _
                        & " '" & Trim(dt_CSIDReturnProcess.Rows(iLoop).Item("PR_ProcessID")) & "', " _
                        & " '" & Replace(Trim(dt_CSIDReturnProcess.Rows(iLoop).Item("PR_ProcessName")), "'", "&#39;") & "', " _
                        & " '" & Replace(Trim(dt_CSIDReturnProcess.Rows(iLoop).Item("PR_AddOn")), "'", "&#39;") & "', " _
                        & " " & Val(dt_CSIDReturnProcess.Rows(iLoop).Item("PR_Rate")) & ", " _
                        & " " & Val(dt_CSIDReturnProcess.Rows(iLoop).Item("PR_Waste")) & ", " _
                        & " " & Val(dt_CSIDReturnProcess.Rows(iLoop).Item("MRPRefRate")) & ", " _
                        & " " & Val(dt_CSIDReturnProcess.Rows(iLoop).Item("MRPRefWastePage")) & ", " _
                        & " 1);" & vbNewLine
                Next


            Else


                If IsNothing(dtProcessList) Then Return ""

                For iLoop = 0 To dtProcessList.Rows.Count - 1

                    strSomeScript &= "MaterialProcess_addItem( " _
                        & " '" & Trim(dtProcessList.Rows(iLoop).Item("ProcessID")) & "', " _
                        & " '" & Replace(Trim(dtProcessList.Rows(iLoop).Item("ProcessDescr")), "'", "&#39;") & "', " _
                        & " '" & Replace(Trim(dtProcessList.Rows(iLoop).Item("AddOnInfo")), "'", "&#39;") & "', " _
                        & " " & Val(dtProcessList.Rows(iLoop).Item("Rate")) & ", " _
                        & " " & Val(dtProcessList.Rows(iLoop).Item("WastePage")) & ", " _
                        & " " & Val(dtProcessList.Rows(iLoop).Item("Max_Rate")) & ", " _
                        & " " & Val(dtProcessList.Rows(iLoop).Item("MRPRefWastePage")) & ", " _
                        & " 1);" & vbNewLine
                Next

            End If
            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "MaterialProcess_SetIndex(MaterialProcess_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function


        Protected Function BuildClientSideScript_MRPRef() As String
            Dim iLoop As Integer
            Dim strSomeScript As String

            strSomeScript = ""

            '' ---------- Initiate JS ----------------------------------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("MRPRefEntry", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Inventory/Vendor PO/Scripts/MRPRefEntry.js")
            strSomeScript &= "MaterialMRPRef_setVars(2, " & CommonFxn.User.ScreenType & ",'" & strVPOID & "');" & vbNewLine
            '' ---------------------------------------------------------------------------------------------

            ' --- Put Data --------------------------------------------------------------------------------- 
            If iCSID_Block = 1 And strVPOID = "11" Then
                If IsNothing(dt_CSIDReturnMRP) Then Return ""

                For iLoop = 0 To dt_CSIDReturnMRP.Rows.Count - 1

                    strSomeScript &= "VPOMRPRef_AddNew( " _
                        & " '" & Trim(dt_CSIDReturnMRP.Rows(iLoop).Item("CS_CSID")) & "', " _
                        & " '" & Trim(dt_CSIDReturnMRP.Rows(iLoop).Item("MRP_RowID")) & "', " _
                        & " '" & Trim(dt_CSIDReturnMRP.Rows(iLoop).Item("CS_AddOn")) & "', " _
                        & " " & Val(dt_CSIDReturnMRP.Rows(iLoop).Item("MaterialQty")) & ", " _
                        & " " & Val(dt_CSIDReturnMRP.Rows(iLoop).Item("RMaterialIssueQty")) & ", " _
                        & " '" & CommonFxn.DateCheck.DateToString(dt_CSIDReturnMRP.Rows(iLoop).Item("CS_RecDT")) & "', " _
                        & " 1);" & vbNewLine
                Next


            Else

                If IsNothing(dtDtl_MRPRef) Then Return ""

                For iLoop = 0 To dtDtl_MRPRef.Rows.Count - 1

                    strSomeScript &= "VPOMRPRef_AddNew( " _
                        & " '" & Trim(dtDtl_MRPRef.Rows(iLoop).Item("MRPCostSheetID")) & "', " _
                        & " '" & Trim(dtDtl_MRPRef.Rows(iLoop).Item("MRPID")) & "', " _
                        & " '" & Trim(dtDtl_MRPRef.Rows(iLoop).Item("AddOnInfo")) & "', " _
                        & " " & Val(dtDtl_MRPRef.Rows(iLoop).Item("MaterialQty")) & ", " _
                        & " " & IIf(strVPOID = "11", Val(dtDtl_MRPRef.Rows(iLoop).Item("TotalRMaterialQty")), Val(dtDtl_MRPRef.Rows(iLoop).Item("Rate"))) & ", " _
                        & " '" & CommonFxn.DateCheck.DateToString(dtDtl_MRPRef.Rows(iLoop).Item("recAddDt")) & "', " _
                        & " 1);" & vbNewLine
                Next

            End If

            ' ----------------------------------------------------------------------------------------------

            '' ------- Set Index ---------------------------------------------------------------------------
            strSomeScript &= "MRPRef_SetIndex(MaterialMRPRef_Heading_Rows);" & vbNewLine
            ' ----------------------------------------------------------------------------------------------
            Return strSomeScript
        End Function
        'Material Process Script Bind On Run Time--------------------By Deepak

#End Region

    End Class

End Namespace
