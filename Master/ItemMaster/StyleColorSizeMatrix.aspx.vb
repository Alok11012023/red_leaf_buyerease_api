Namespace BuyerEaseBH

    Partial Class StyleColorSizeMatrix
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass

        Public Dataset As New DataSet
        Public dtFormConfig, dtHdr, dtColor, dtSize, dtSizePackHdr, dtSizePackDtl As DataTable
        Public IsSet As Integer
        Public strOptionID, strItemID, strSizePackRowID, strSizeGroupID, strAuditLog, strFormCaption, strValue As String
        Public intOpenMode, intMode, intDtFormat, intRefreshParent, intCloseMe As Int16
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

#Region " Load Form "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(StyleColorSizeMatrix))
            'Put user code to initialize the page here
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strItemID = Trim(Request("ItemID"))
            strSizePackRowID = Trim(Request("SizePackRowID"))
            intMode = Request("Mode")

            If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Trim(Request("hdSizePackRowID")) <> "" Then strSizePackRowID = Trim(Request("hdSizePackRowID"))

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")
            btnDelete.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to DELETE the Size Pack and Its breakup?') ")
            Me.Title = strFormCaption
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            dtFormConfig = FrontObject.GetFormConfig("STYLEPACKENTRY")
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
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            If intCloseMe > 0 Then Return True
            Dim strQry As String

            ' ======= Load Header ======================================================================================
            ' -- Load Header --------------------------------
            strQry = "Select Itm.pRowID, ISNULL(Itm.ItemNo,'') As ItemNo, Itm.Status, " & _
                 " ISNULL(Itm.ProdID, '') As ProdID, ISNULL(GenP.MainDescr,'') As ProdDescr, ISNULL(GenP.Abbrv,'__') As ProdAbbrv,  " & _
                 " ISNULL(GenP.NumVal2,0) As IsColor, ISNULL(GenP.NumVal3,0) As IsSize, " & _
                 " " & _
                 " ISNULL(Itm.SeasonID,'') As SeasonID, ISNULL(GenSeason.MainDescr,'') As SeasonDescr, " & _
                 " ISNULL(Itm.ThemeID,'') As ThemeID, ISNULL(GenTheme.MainDescr,'') As ThemeDescr, " & _
                 " ISNULL(Itm.ClassificationID,'') As ClassificationID, ISNULL(GenClass.MainDescr,'') As ClassificationDescr, " & _
                 " ISNULL(Itm.BrandID,'') As BrandID, ISNULL(GenBrand.MainDescr,'') As BrandDescr, " & _
                 " ISNULL(Itm.VendorID,'') as VendorID, ISNULL(ven.DisplayName,'') as Vendor, " & _
                 " ISNULL(Itm.CustomerID,'') As CustomerID, ISNULL(Cust.DisplayName,'') as Customer, " & _
                 " ISNULL(Itm.SizeGroupID, '') As SizeGroupID, ISNULL(gdSzGrp.MainDescr,'') As SizeDescr, " & _
                 " " & _
                 " ISNULL(Itm.Introby,0) As Introby, ISNULL(Itm.IntroCode, '') As IntroCode, ISNULL(Itm.IntroCode2, '') As IntroCode2, " & _
                 " ISNULL(Itm.ItemDescr, '') As ItemDescr, ISNULL(Itm.ItemBriefDescr,'') as ItemBriefDescr " & _
                 " " & _
                 " From ItemMst Itm " & _
                 " Left outer join GenMst GenP On Genp.pGenRowID = Itm.ProdID And GenP.GenID ='035' " & _
                 " Left outer join GenMst gdSzGrp On gdSzGrp.pGenRowID = Itm.SizeGroupID " & _
                 " Left outer join GenMst GenTheme On GenTheme.pGenRowID = Itm.ThemeID " & _
                 " Left outer join GenMst GenClass On GenClass.pGenRowID = Itm.ClassificationID " & _
                 " Left outer join GenMst GenBrand On GenBrand.pGenRowID = Itm.BrandID " & _
                 " Left outer join GenMst GenSeason On GenSeason.pGenRowID = Itm.SeasonID " & _
                 " Left Join AssoHeader ven on ven.pRowID = itm.VendorID " & _
                 " Left outer join AssoHeader Cust On Cust.pRowID = Itm.CustomerID " & _
                 " Where Itm.pRowID = '" & Trim(strItemID) & "'"
            ' -----------------------------------------------------
            Dataset = CommonFxn.GetData(strQry)
            dtHdr = Dataset.Tables(0)
            If IsNothing(dtHdr) Then Return False
            If dtHdr.Rows.Count < 1 Then Return False
            If Val(dtHdr.Rows(0).Item("IsColor")) < 1 Or Val(dtHdr.Rows(0).Item("IsSize")) < 1 Then Return False
            strSizeGroupID = FrontObject.RetrieveInfo("ItemMstSizePackDetails ItmSzDtl, GenSizeGroupMst gmSz", "ItmSzDtl.SizeID = gmSz.pRowID And ISNULL(ItmSzDtl.SizeID,'')<>'' AND ItmSzDtl.ItemSizePackID = '" & Trim(strSizePackRowID) & "'  ", "ISNULL(gmSz.GenRowID,'')", True)
            If Trim(strSizeGroupID) = "" Then strSizeGroupID = Trim(dtHdr.Rows(0).Item("SizeGroupID"))

            ' ==========================================================================================================

            ' ======= Load Color & Sizes as applicable =================================================================
            ' --- Get Item Color ----------------------------------
            strQry = "Select v.ColorID, v.ColorDescr, Min(v.RecType) As RecType, Min(v.pRowID) As pRowID " & _
                " FROM ( " & _
                "       Select ItmCol.ColorID, ItmCol.pRowID, ISNULL(gdColor.MainDescr,'') as ColorDescr, 1 As RecType " & _
                "       From ItemMstColor ItmCol " & _
                "       Inner Join GenMst gdColor on gdColor.pGenRowID = ItmCol.ColorID " & _
                "       Where ItmCol.ItemID = '" & Trim(strItemID) & "' " & _
                "           UNION            " & _
                "       Select ItmSzDtl.ColorID, ItmSzDtl.pRowID, ISNULL(gdColor.MainDescr,'') as ColorDescr, 0 As RecType " & _
                "       From ItemMstSizePackDetails ItmSzDtl " & _
                "       Inner Join GenMst gdColor on gdColor.pGenRowID = ItmSzDtl.ColorID " & _
                "       Where ItmSzDtl.ItemSizePackID = '" & Trim(strSizePackRowID) & "' " & _
                "   ) v " & _
                " Group By v.ColorID, v.ColorDescr " & _
                " Order by RecType, pRowID, ColorID "
            ' -----------------------------------------------------

            ' --- Get Item Sizes ----------------------------------
            strQry &= "      " & Chr(253) & "            " & _
                " Select gdSz.pRowID As SizeID, gdSz.SizeGroupDescr As SizeDescr " & _
                " From GenSizeGroupMst gdSz " & _
                " Where gdSz.GenRowID = '" & Trim(strSizeGroupID) & "' " & _
                " Order by gdSz.SeqNo "
            ' -----------------------------------------------------
            Dataset = CommonFxn.GetData(strQry)
            dtColor = Dataset.Tables(0)
            dtSize = Dataset.Tables(1)
            'If dtColor.Rows.Count < 1 Then Return False
            If dtSize.Rows.Count < 1 Then Return False
            ' ==========================================================================================================

            ' ======= Load Size Pack Details ===========================================================================
            ' --- Load Size Pack Header ---------------------------
            strQry = " Select ISNULL(ItmSz.pRowID,'') As pRowID, ISNULL(ItmSz.IntroCode,'') As IntroCode, ISNULL(ItmSz.MasterBarCode,'') As MasterBarCode, " & _
                " ISNULL(ItmSz.IsStandard,0) As IsStandard, ISNULL(ItmSz.GrossWeight,0) As GrossWeight, ISNULL(ItmSz.NetWeight,0) As NetWeight, " & _
                " ISNULL(ItmSz.Width,0) As Width, ISNULL(ItmSz.Length,0) As Length, ISNULL(ItmSz.Height,0) As Height, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ItmSz.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",ItmSz.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName " & _
                " From ItemMst Itm " & _
                " Left outer join ItemMstSizePack ItmSz On ItmSz.ItemID = Itm.pRowID AND ItmSz.prowID = '" & Trim(strSizePackRowID) & "' " & _
                " Left outer join UserMaster um On um.pUserID = ItmSz.recUser " & _
                " Where Itm.pRowID = '" & Trim(strItemID) & "' " & _
                " Order by ItmSz.pRowID "
            ' -----------------------------------------------------

            ' --- Load Size Pack Breakup --------------------------
            strQry &= "      " & Chr(253) & "            " & _
                " Select ItmSzDtl.pRowID, ISNULL(ItmSzDtl.IntroCode,'') As IntroCode, ISNULL(ItmSzDtl.SKUBarCode,'') As SKUBarCode, " & _
                " ISNULL(ItmSzDtl.ColorID,'') As ColorID, ISNULL(ItmSzDtl.SizeID,'') As SizeID, ISNULL(ItmSzDtl.Quantity,0) As Quantity, " & _
                " 0 As recDirty, 0 As RemoveFlag " & _
                " From ItemMstSizePackDetails ItmSzDtl " & _
                " Where ItmSzDtl.ItemSizePackID = '" & Trim(strSizePackRowID) & "' " & _
                " Order by ColorID, SizeID "
            ' -----------------------------------------------------
            Dataset = CommonFxn.GetData(strQry)
            dtSizePackHdr = Dataset.Tables(0)
            dtSizePackDtl = Dataset.Tables(1)
            ' ==========================================================================================================

            '--- Set Mode -----------------------------------------
            strValue = Trim(dtHdr.Rows(0).Item("IntroCode"))
            If Trim(strValue) = "" Then
                If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                    strValue = Trim(dtHdr.Rows(0).Item("ItemNo"))
                Else
                    strValue = FrontObject.removeZeros(Trim(dtHdr.Rows(0).Item("ItemNo")), 2)
                End If
            End If
            strFormCaption = "Item: " & strValue & ""

            strValue = Trim(dtSizePackHdr.Rows(0).Item("IntroCode"))
            If Trim(strValue) = "" Then strValue = Trim(dtSizePackHdr.Rows(0).Item("MasterBarCode"))
            If Trim(strValue) = "" Then strValue = FrontObject.removeZeros(Trim(dtSizePackHdr.Rows(0).Item("pRowID")), 2)
            If Trim(strValue) = "" Then strValue = "NEW"
            strFormCaption &= " - Size Pack: " & strValue & " "
            ' -----------------------------------------------------

            '--- Set Mode -----------------------------------------
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011") And Val(dtHdr.Rows(0).Item("Status")) <> 3, 2, 0)
            ' -----------------------------------------------------

            '--- Set Variables / Audit Trail ----------------------
            If Trim(dtSizePackHdr.Rows(0).Item("pRowID")) <> "" Then
                ' Audit Trail
                strAuditLog = "Created on " & Format(dtSizePackHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtSizePackHdr.Rows(0).Item("recAddDt") < dtSizePackHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtSizePackHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtSizePackHdr.Rows(0).Item("recUserName"))
            Else
                If intMode < 1 Then Return False
            End If
            ' -----------------------------------------------------

            '--- Set Objects --------------------------------------
            btnUpdate.Visible = intMode <> 0
            btnDelete.Visible = intMode <> 0 And Trim(strSizePackRowID) <> ""
            ' -----------------------------------------------------

            Return True
        End Function
#End Region

#Region " Display Data "
        Public Sub DisplayItemHeader()
            If intCloseMe > 0 Then Exit Sub
            If IsNothing(dtHdr) Then Exit Sub
            If dtHdr.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            intExShowNoShow = FrontObject.GetFormConfig(dtFormConfig, "ItemDescription")
            ' --- Item Code, Intro Code, Article No. --------------------------
            Response.Write("<tr height='22px'>")
            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderLeft BorderTop BorderRight questions'>")
            Response.Write("&nbsp;<img style='cursor: pointer' " & _
                " onclick='ShowTree(" & Chr(34) & "ItemDescription" & Chr(34) & ")' " & _
                " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                        & "/sysImages/" & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "minus.gif", "plus.gif") & "' " & _
                " name='exImgItemDescription' id='exImgItemDescription' />")
            Response.Write("&nbsp;<a class='questions' href='javascript:ShowTree(" & Chr(34) & "ItemDescription" & Chr(34) & ")'/>")
            Response.Write("Code</a>&nbsp;</td>")
            Response.Write("<td noWrap width='28%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            If CommonFxn.CodeGenerationLogic.IsFeedable("92") Then
                Response.Write("" & Trim(dtHdr.Rows(0).Item("ItemNo")) & "&nbsp;</td>")
            Else
                Response.Write("" & FrontObject.removeZeros(dtHdr.Rows(0).Item("ItemNo")) & "&nbsp;</td>")
            End If
            strValue = IIf(dtHdr.Rows(0).Item("Introby") = 2, "Vendor", IIf(dtHdr.Rows(0).Item("Introby") = 1, "Customer", "Ref"))
            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questions'>&nbsp;" & strValue & " Code&nbsp;</td>")
            Response.Write("<td noWrap width='28%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("IntroCode")) & "&nbsp;</td>")

            strValue = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~21")
            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questions'>&nbsp;" & strValue & "&nbsp;</td>")
            Response.Write("<td noWrap width='38%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("IntroCode2")) & "&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' --- Description, Brief Description ------------------------------
            Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderLeft BorderTop BorderRight questions'>&nbsp;Description&nbsp;</td>")
            Response.Write("<td noWrap width='58%' colspan='3' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("ItemDescr")) & "&nbsp;</td>")

            strValue = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~22")
            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questions'>&nbsp;" & strValue & "&nbsp;</td>")
            Response.Write("<td noWrap width='38%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("ItemBriefDescr")) & "&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' --- Theme, Product, & Season ------------------------------------
            Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            strValue = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~25")
            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderLeft BorderTop BorderRight questions'>&nbsp;" & strValue & "&nbsp;</td>")
            Response.Write("<td noWrap width='28%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("ThemeDescr")) & "&nbsp;</td>")

            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questions'>&nbsp;Product&nbsp;</td>")
            Response.Write("<td noWrap width='28%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("ProdDescr")) & "&nbsp;</td>")

            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questions'>&nbsp;Season&nbsp;</td>")
            Response.Write("<td noWrap width='38%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("SeasonDescr")) & "&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' --- Vendor, Classification, & Customer --------------------------
            Response.Write("<tr height='20' id='exItemDescription' name='exItemDescription' " _
                & " style='display: " & IIf(intExShowNoShow = BuyerEaseBH.FrontCommon.FormContentShow.Expand, "", "none") & "'>")
            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderLeft BorderTop BorderRight questions'>&nbsp;Vendor&nbsp;</td>")
            Response.Write("<td noWrap width='28%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("Vendor")) & "&nbsp;</td>")

            strValue = CommonFxn.CodeGenerationLogic.GetFieldCaption("76~11~26")
            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questions'>&nbsp;" & strValue & "&nbsp;</td>")
            Response.Write("<td noWrap width='28%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("ClassificationDescr")) & "&nbsp;</td>")

            Response.Write("<td noWrap width='2%' align='left' valign='middle' class='BorderRight BorderTop questions'>&nbsp;Customer&nbsp;</td>")
            Response.Write("<td noWrap width='38%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("" & Trim(dtHdr.Rows(0).Item("Customer")) & "&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            Response.Write("<tr><td colspan='6' class='FourPX BorderTop'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
        Public Sub DisplaySizePackHeader()
            If intCloseMe > 0 Then Exit Sub
            If IsNothing(dtSizePackHdr) Then Exit Sub
            If dtSizePackHdr.Rows.Count < 1 Then Exit Sub

            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            ' --- Caption -----------------------------------------------------
            Response.Write("<tr height='20'>")
            Response.Write("<td noWrap colspan='12' align='left' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightSilver questions SmallCaps Bold'>&nbsp;Master Details&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' --- Intro Code, Weight, & Dimension -----------------------------
            Response.Write("<tr height='20'>")
            Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeftSilver BorderTop BorderRight questions'>&nbsp;Ref Code&nbsp;</td>")
            Response.Write("<td noWrap width='28%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("<input id='txtSizePack_IntroCode' name='txtSizePack_IntroCode' type='text' maxLength='100' value='" & Replace(dtSizePackHdr.Rows(0).Item("IntroCode"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questions' style='width:100%' TabIndex='16' />")
            Response.Write("</td>")

            Response.Write("<td noWrap width='30%' colspan='4' align='left' valign='middle' class='BorderRight BorderTop questions Bold'>&nbsp;Weight&nbsp;</td>")
            Response.Write("<td noWrap width='30%' colspan='4' align='left' valign='middle' class='BorderRightSilver BorderTop questions Bold'>&nbsp;Dimension&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' --- Bar-Code, Gross, & Width ------------------------------------
            Response.Write("<tr height='20'>")
            Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeftSilver BorderTop BorderRight questions'>&nbsp;Bar Code&nbsp;</td>")
            Response.Write("<td noWrap width='28%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("<input id='txtSizePack_MasterBarCode' name='txtSizePack_MasterBarCode' type='text' maxLength='100' value='" & Replace(dtSizePackHdr.Rows(0).Item("MasterBarCode"), "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questions' style='width:100%' TabIndex='16' />")
            Response.Write("</td>")

            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderTop questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questions'>&nbsp;Gross&nbsp;</td>")
            Response.Write("<td noWrap width='28%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("<input id='txtSizePack_GrossWeight' name='txtSizePack_GrossWeight' type='text' maxLength='10' " _
                & " value='" & Format(dtSizePackHdr.Rows(0).Item("GrossWeight"), "0.####") & "' " _
                & " " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", " readonly ") & " " _
                    & " class='InputBorder questions' style='width:100px; Text-Align: right' />&nbsp;Kgs")
            Response.Write("</td>")

            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderTop questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questions'>&nbsp;Width&nbsp;</td>")
            Response.Write("<td noWrap width='28%' colspan='2' align='left' valign='middle' class='BorderRightSilver BorderTop questions'>")
            Response.Write("<input id='txtSizePack_Width' name='txtSizePack_Width' type='text' maxLength='10' " _
                & " value='" & Format(dtSizePackHdr.Rows(0).Item("Width"), "0.##") & "' " _
                & " " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", " readonly ") & " " _
                    & " class='InputBorder questions' style='width:100px; Text-Align: right' />&nbsp;cm")
            Response.Write("</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' --- Is Standard, Net, & Length ----------------------------------
            Response.Write("<tr height='20'>")
            Response.Write("<td noWrap width='2%' colspan='2' align='left' valign='middle' class='BorderLeftSilver BorderTop BorderRight questions'>&nbsp;</td>")
            Response.Write("<td noWrap width='28%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("<input type='checkbox' name='chkSizePack_IsStandard' id='chkSizePack_IsStandard' value='1' " & IIf(dtSizePackHdr.Rows(0).Item("IsStandard") > 0, " checked ", "") & " " & IIf(intMode > 0, "", " disabled ") & " />")
            Response.Write("&nbsp;<a class='questext' " & IIf(intMode > 0, "href='javascript:SetCheckBox(document.Form1.chkSizePack_IsStandard)'", "") & ">Is Standard?</a>")
            Response.Write("</td>")

            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderTop questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questions'>&nbsp;Net&nbsp;</td>")
            Response.Write("<td noWrap width='28%' colspan='2' align='left' valign='middle' class='BorderRight BorderTop questions'>")
            Response.Write("<input id='txtSizePack_NetWeight' name='txtSizePack_NetWeight' type='text' maxLength='10' " _
                & " value='" & Format(dtSizePackHdr.Rows(0).Item("NetWeight"), "0.####") & "' " _
                & " " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", " readonly ") & " " _
                    & " class='InputBorder questions' style='width:100px; Text-Align: right' />&nbsp;Kgs")
            Response.Write("</td>")

            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderTop questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questions'>&nbsp;Length&nbsp;</td>")
            Response.Write("<td noWrap width='28%' colspan='2' align='left' valign='middle' class='BorderRightSilver BorderTop questions'>")
            Response.Write("<input id='txtSizePack_Length' name='txtSizePack_Length' type='text' maxLength='10' " _
                & " value='" & Format(dtSizePackHdr.Rows(0).Item("Length"), "0.##") & "' " _
                & " " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", " readonly ") & " " _
                    & " class='InputBorder questions' style='width:100px; Text-Align: right' />&nbsp;cm")
            Response.Write("</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            ' --- EMPTY, EMPTY, & Height --------------------------------------
            Response.Write("<tr height='20'>")
            Response.Write("<td noWrap width='30%' colspan='4' align='left' valign='middle' class='BorderLeftSilver BorderTop BorderRight questions'>&nbsp;</td>")

            Response.Write("<td noWrap width='30%' colspan='4' align='left' valign='middle' class='BorderTop BorderRight questions'>&nbsp;</td>")

            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderTop questions Bold'>&nbsp;&nbsp;&nbsp;</td>")
            Response.Write("<td noWrap width='1%' align='left' valign='middle' class='BorderRight BorderTop questions'>&nbsp;Height&nbsp;</td>")
            Response.Write("<td noWrap width='28%' colspan='2' align='left' valign='middle' class='BorderRightSilver BorderTop questions'>")
            Response.Write("<input id='txtSizePack_Height' name='txtSizePack_Height' type='text' maxLength='10' " _
                & " value='" & Format(dtSizePackHdr.Rows(0).Item("Height"), "0.##") & "' " _
                & " " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", " readonly ") & " " _
                    & " class='InputBorder questions' style='width:100px; Text-Align: right' />&nbsp;cm")
            Response.Write("</td>")

            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            Response.Write("<tr><td colspan='12' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")


        End Sub
        Public Sub DisplaySizePackMatrix()
            If intCloseMe > 0 Then Exit Sub
            If IsNothing(dtSize) Then Exit Sub
            If dtSize.Rows.Count < 1 Then Exit Sub

            Dim intColorRow, intSzCol, intTotalColumn As Integer
            Dim strRow2, strColorID, strSizeID As String
            Dim drSzDtl() As DataRow

            ' --- Initialize Variables ----------------------------------------
            intTotalColumn = 1 + dtColor.Rows.Count + (dtSize.Rows.Count * 3)
            '' IIf(dtColor.Rows.Count > 0, dtColor.Rows.Count, 0)
            ' -----------------------------------------------------------------

            Response.Write("<table cellspacing='0' cellpadding='2' width='100%' border='0'>")

            ' --- Caption -----------------------------------------------------
            Response.Write("<tr height='20'>")
            Response.Write("<td noWrap colspan='" & intTotalColumn & "' align='left' valign='middle' class='silver BorderLeftSilver BorderTopSilver BorderRightSilver questions SmallCaps Bold'>")
            Response.Write("&nbsp;" & IIf(dtColor.Rows.Count > 0, "Color & ", "") & "Size Break-up&nbsp;</td>")
            Response.Write("</tr>")
            ' -----------------------------------------------------------------

            '================= Print Column Heading =========================================
            Response.Write("<tr height='24'>")
            Response.Write("<td width='2%' nowrap rowspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite Bold XXSmall'>Sr.<br />No.</td>")
            If dtColor.Rows.Count > 0 Then Response.Write("<td width='10%' rowspan='2' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite Bold XSmall'>Color</td>")
            strRow2 = ""
            For intSzCol = 0 To dtSize.Rows.Count - 1
                Response.Write("<td width='3%' colspan='3' align='center' valign='middle' class='silver " & IIf(intSzCol < dtSize.Rows.Count - 1, "BorderRightWhite", "BorderRightSilver") & " BorderTopWhite Bold XSmall'>&nbsp;" & Trim(dtSize.Rows(intSzCol).Item("SizeDescr")) & "&nbsp;</td>")
                strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite Bold XXSmall'>Ref Code</td>"
                strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver BorderRightWhite BorderTopWhite Bold XXSmall'>Bar-Code</td>"
                strRow2 &= "<td nowrap width='1%' align='center' valign='middle' class='silver " & IIf(intSzCol < dtSize.Rows.Count - 1, "BorderRightWhite", "BorderRightSilver") & " BorderTopWhite Bold XXSmall'>Qty</td>"
            Next
            Response.Write("</tr>")
            Response.Write("<tr height='24'>" & strRow2 & "</tr>")
            '================================================================================

            '================= Print Color & Size Break-up ==================================
            For intColorRow = 0 To IIf(dtColor.Rows.Count > 0, dtColor.Rows.Count, 1) - 1

                Response.Write("<tr>")
                Response.Write("<td width='2%' nowrap align='right' valign='middle' class='BorderRight BorderTop questions'>&nbsp;" & (intColorRow + 1) & ".</td>")

                strColorID = "" : strSizeID = ""
                ' Color
                If dtColor.Rows.Count > 0 Then
                    strColorID = Trim(dtColor.Rows(intColorRow).Item("ColorID"))
                    Response.Write("<td width='10%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
                    Response.Write("" & Trim(dtColor.Rows(intColorRow).Item("ColorDescr")) & "&nbsp;")
                    Response.Write("</td>")
                End If

                For intSzCol = 0 To dtSize.Rows.Count - 1

                    strSizeID = Trim(dtSize.Rows(intSzCol).Item("SizeID"))
                    strValue = "SizeID = '" & strSizeID & "' "
                    If Trim(strColorID) <> "" Then strValue &= " And ColorID = '" & Trim(strColorID) & "' "
                    drSzDtl = dtSizePackDtl.Select(strValue)

                    strValue = ""
                    If drSzDtl.Length > 0 Then strValue = Trim(drSzDtl(0).Item("IntroCode"))
                    Response.Write("<td width='1%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
                    Response.Write("<input id='txtPack_IntroCode' name='txtPack_IntroCode' type='text' maxLength='100' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questions' style='width:100%' />")
                    Response.Write("</td>")

                    strValue = ""
                    If drSzDtl.Length > 0 Then strValue = Trim(drSzDtl(0).Item("SKUBarCode"))
                    Response.Write("<td width='1%' align='left' valign='middle' class='BorderRight BorderTop questions'>")
                    Response.Write("<input id='txtPack_SKUBarCode' name='txtPack_SKUBarCode' type='text' maxLength='100' value='" & Replace(strValue, "'", "&#39;") & "' " & IIf(intMode > 0, "", " readonly ") & " class='InputBorder questions' style='width:100%' />")
                    Response.Write("</td>")

                    strValue = ""
                    If drSzDtl.Length > 0 Then strValue = Format(Val(drSzDtl(0).Item("Quantity")), "0")
                    Response.Write("<td width='1%' align='center' valign='middle' class='" & IIf(intSzCol < dtSize.Rows.Count - 1, "BorderRight", "BorderRightSilver") & " BorderTop questions'>")
                    Response.Write("<input id='txtPack_Quantity' name='txtPack_Quantity' type='text' maxLength='10' " _
                        & " value='" & strValue & "' " & IIf(intMode > 0, " onblur='checkNumeric(this,0)' ", " readonly ") & " " _
                        & " class='InputBorder questions' style='width:40px; Text-Align: right' />")
                    Response.Write("<input id='hdPack_ColorID' name='hdPack_ColorID' type='hidden' value='" & Trim(strColorID) & "' />")
                    Response.Write("<input id='hdPack_SizeID' name='hdPack_SizeID' type='hidden' value='" & Trim(strSizeID) & "' />")
                    Response.Write("</td>")
                Next
                Response.Write("</tr>")
            Next
            '================================================================================

            Response.Write("<tr><td colspan='" & intTotalColumn & "' class='FourPX BorderTopSilver'>&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry As String
            Dim blnHdrDirty, blnDtlDirty As Boolean

            ' -- Get Form Values ---------------------------------------------------
            blnHdrDirty = GetSizePackHeader()
            blnDtlDirty = GetSizePackBreakup()
            ' ----------------------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' --- Save Size Pack Header -------------------------------------------------------------------------------
            If Trim(strSizePackRowID) = "" Then    ' Insert
                strSizePackRowID = CommonFxn.GenerateNewID("ItemMstSizePack")
                strQry = "Insert Into ItemMstSizePack ( pRowID, LocID, ItemID, IntroCode, MasterBarCode, " & _
                    " IsStandard, GrossWeight, NetWeight, Width, Length, Height, recAddUser, recUser) " & _
                    " values ( '" & strSizePackRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strItemID & "', '" & Replace(Trim(dtSizePackHdr.Rows(0).Item("IntroCode")), "'", "''") & "', " & _
                    " '" & Replace(Trim(dtSizePackHdr.Rows(0).Item("MasterBarCode")), "'", "''") & "', " & _
                    " " & Val(dtSizePackHdr.Rows(0).Item("IsStandard")) & ",  " & _
                    " " & Val(dtSizePackHdr.Rows(0).Item("GrossWeight")) & ",  " & _
                    " " & Val(dtSizePackHdr.Rows(0).Item("NetWeight")) & ",  " & _
                    " " & Val(dtSizePackHdr.Rows(0).Item("Width")) & ",  " & _
                    " " & Val(dtSizePackHdr.Rows(0).Item("Length")) & ",  " & _
                    " " & Val(dtSizePackHdr.Rows(0).Item("Height")) & ",  " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    strSizePackRowID = ""
                    ErrorCode2Msg("Could not insert the Master Pack record!")
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            ElseIf blnHdrDirty Then                 ' Update
                strQry = "Update ItemMstSizePack set " & _
                    " IntroCode = '" & Replace(Trim(dtSizePackHdr.Rows(0).Item("IntroCode")), "'", "''") & "', " & _
                    " MasterBarCode = '" & Replace(Trim(dtSizePackHdr.Rows(0).Item("MasterBarCode")), "'", "''") & "', " & _
                    " IsStandard = " & Val(dtSizePackHdr.Rows(0).Item("IsStandard")) & ", " & _
                    " GrossWeight = " & Val(dtSizePackHdr.Rows(0).Item("GrossWeight")) & ", " & _
                    " NetWeight = " & Val(dtSizePackHdr.Rows(0).Item("NetWeight")) & ", " & _
                    " Width = " & Val(dtSizePackHdr.Rows(0).Item("Width")) & ", " & _
                    " Length = " & Val(dtSizePackHdr.Rows(0).Item("Length")) & ", " & _
                    " Height = " & Val(dtSizePackHdr.Rows(0).Item("Height")) & ", " & _
                    " recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & strSizePackRowID & "' And ItemID = '" & strItemID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Update the Master Pack record!")
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            ' ---------------------------------------------------------------------------------------------------------

            ' --- Save Size Pack Breakup ------------------------------------------------------------------------------
            If blnDtlDirty Then
                If Not SaveSizePackBreakup() Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorCode2Msg("Could not Save Size Pack Breakup.")
                    Exit Sub
                End If
            End If
            ' ---------------------------------------------------------------------------------------------------------
            ' ===========================================================================================================================

            CommonFxn.ExecuteQuery("Commit Tran")

            intRefreshParent = 1
            LoadDataTables()
            ErrorCode2Msg()
        End Sub
        Private Function GetSizePackHeader() As Boolean
            Dim blnDirty As Boolean

            ' -- Get Header Information ----------------------------------
            blnDirty = FrontObject.SetValueToDataRow(dtSizePackHdr.Rows(0), "IntroCode", Trim(Request("txtSizePack_IntroCode")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtSizePackHdr.Rows(0), "MasterBarCode", Trim(Request("txtSizePack_MasterBarCode")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtSizePackHdr.Rows(0), "IsStandard", Val(Request("chkSizePack_IsStandard")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtSizePackHdr.Rows(0), "GrossWeight", Val(Request("txtSizePack_GrossWeight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtSizePackHdr.Rows(0), "NetWeight", Val(Request("txtSizePack_NetWeight")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtSizePackHdr.Rows(0), "Width", Val(Request("txtSizePack_Width")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtSizePackHdr.Rows(0), "Length", Val(Request("txtSizePack_Length")), blnDirty)
            blnDirty = FrontObject.SetValueToDataRow(dtSizePackHdr.Rows(0), "Height", Val(Request("txtSizePack_Height")), blnDirty)
            '--------------------------------------------------------------
            Return blnDirty
        End Function
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

#Region " Size Pack Break-up "
        Private Function SaveSizePackBreakup() As Boolean
            If IsNothing(dtSizePackDtl) Then Return True

            Dim i As Integer
            Dim strQry, strDtlID As String


            For i = 0 To dtSizePackDtl.Rows.Count - 1

                If Val(dtSizePackDtl.Rows(i).Item("recDirty")) = 1 Then
                    strDtlID = ""
                    strQry = "Select pRowID FROM ItemMstSizePackDetails " & _
                        " Where ItemID = '" & Trim(strItemID) & "' AND ItemSizePackID = '" & Trim(strSizePackRowID) & "' " & _
                        "       And ISNULL(ColorID,'') = '" & Trim(dtSizePackDtl.Rows(i).Item("ColorID")) & "' " & _
                        "       And SizeID = '" & Trim(dtSizePackDtl.Rows(i).Item("SizeID")) & "' "
                    Dataset = CommonFxn.GetData(strQry)
                    If Dataset.Tables(0).Rows.Count > 0 Then strDtlID = Trim(Dataset.Tables(0).Rows(0).Item("pRowID"))


                    If Trim(strDtlID) = "" Then
                        If Trim(dtSizePackDtl.Rows(i).Item("IntroCode")) <> "" Or Trim(dtSizePackDtl.Rows(i).Item("SKUBarCode")) <> "" Or Val(dtSizePackDtl.Rows(i).Item("Quantity")) > 0 Then
                            strDtlID = CommonFxn.GenerateNewID("ItemMstSizePackDetails")
                            strQry = "Insert into ItemMstSizePackDetails (pRowID, LocID, ItemID, ItemSizePackID, ColorID, SizeID, " & _
                                " IntroCode, SKUBarCode, Quantity, recEnable, recDirty, recAddUser, recUser ) " & _
                                " Values( '" & Trim(strDtlID) & "', '" & Trim(CommonFxn.ApplicationValues.Item("Location")) & "', " & _
                                " '" & Trim(strItemID) & "', '" & Trim(strSizePackRowID) & "', " & _
                                " " & IIf(Trim(dtSizePackDtl.Rows(i).Item("ColorID")) = "", "Null", "'" & Trim(dtSizePackDtl.Rows(i).Item("ColorID")) & "'") & ", " & _
                                " " & IIf(Trim(dtSizePackDtl.Rows(i).Item("SizeID")) = "", "Null", "'" & Trim(dtSizePackDtl.Rows(i).Item("SizeID")) & "'") & ", " & _
                                " '" & Replace(dtSizePackDtl.Rows(i).Item("IntroCode"), "'", "''") & "', " & _
                                " '" & Replace(dtSizePackDtl.Rows(i).Item("SKUBarCode"), "'", "''") & "', " & _
                                " " & Val(dtSizePackDtl.Rows(i).Item("Quantity")) & ", " & _
                                " 1, 1, '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "') "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not insert the Color & Size Breakup")
                                Return False
                            End If
                        End If
                    Else
                        If Trim(dtSizePackDtl.Rows(i).Item("IntroCode")) <> "" Or Trim(dtSizePackDtl.Rows(i).Item("SKUBarCode")) <> "" Or Val(dtSizePackDtl.Rows(i).Item("Quantity")) > 0 Then
                            strQry = " Update ItemMstSizePackDetails Set" & _
                                " IntroCode = '" & Replace(dtSizePackDtl.Rows(i).Item("IntroCode"), "'", "''") & "', " & _
                                " SKUBarCode = '" & Replace(dtSizePackDtl.Rows(i).Item("SKUBarCode"), "'", "''") & "', " & _
                                " Quantity = " & Val(dtSizePackDtl.Rows(i).Item("Quantity")) & ", " & _
                                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                                " Where pRowID = '" & Trim(strDtlID) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not Update the Color & Size Breakup")
                                Return False
                            End If
                        Else
                            strQry = " DELETE ItemMstSizePackDetails " & _
                                " Where pRowID = '" & Trim(strDtlID) & "' "
                            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                                CommonFxn.ExecuteQuery("Rollback Tran")
                                ErrorCode2Msg("Could not Delete the Color & Size Breakup")
                                Return False
                            End If
                        End If
                    End If
                End If
            Next
            Return True
        End Function
        Private Function GetSizePackBreakup() As Boolean
            Dim i As Integer
            Dim blnDirty As Boolean
            Dim dr(), Ndr As DataRow
            Dim arrColorID(), arrSizeID(), arrIntroCode(), arrSKUBarCode(), arrQuantity() As String

            arrColorID = Request.Form.GetValues("hdPack_ColorID")
            arrSizeID = Request.Form.GetValues("hdPack_SizeID")
            arrIntroCode = Request.Form.GetValues("txtPack_IntroCode")
            arrSKUBarCode = Request.Form.GetValues("txtPack_SKUBarCode")
            arrQuantity = Request.Form.GetValues("txtPack_Quantity")
            blnDirty = False

            For i = 0 To arrSizeID.Length - 1

                strValue = "SizeID = '" & Trim(arrSizeID(i)) & "' "
                If Trim(arrColorID(i)) <> "" Then strValue &= " And ColorID = '" & Trim(arrColorID(i)) & "' "
                dr = dtSizePackDtl.Select(strValue)

                If dr.Length = 0 Then
                    Ndr = dtSizePackDtl.NewRow()
                    Ndr("pRowID") = ""
                    Ndr("ColorID") = Trim(arrColorID(i))
                    Ndr("SizeID") = Trim(arrSizeID(i))
                    Ndr("IntroCode") = Trim(arrIntroCode(i))
                    Ndr("SKUBarCode") = Trim(arrSKUBarCode(i))
                    Ndr("Quantity") = Val(arrQuantity(i))
                    Ndr("RemoveFlag") = 0
                    Ndr("recDirty") = 1
                    dtSizePackDtl.Rows.Add(Ndr)
                    blnDirty = True
                Else
                    If Trim(dr(0)("IntroCode")) <> Trim(arrIntroCode(i)) _
                            Or Trim(dr(0)("SKUBarCode")) <> Trim(arrSKUBarCode(i)) _
                            Or Val(dr(0)("Quantity")) <> Val(arrQuantity(i)) Then

                        dr(0)("IntroCode") = Trim(arrIntroCode(i))
                        dr(0)("SKUBarCode") = Trim(arrSKUBarCode(i))
                        dr(0)("Quantity") = Val(arrQuantity(i))
                        dr(0)("RemoveFlag") = 0
                        dr(0)("recDirty") = 1
                        blnDirty = True
                    End If
                End If
            Next

            Return blnDirty
        End Function
#End Region


#Region " Delete Data "
        Private Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strTemp As String

            strTemp = POFxn.RemoveItemSizePack(strSizePackRowID)
            ErrorCode2Msg(strTemp)
            intCloseMe = IIf(Trim(strTemp) <> "", 0, 1)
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
            sbScript.Append(" InitJS('STYLECOLORSIZEMATRIX', StyleColorSizeMatrix, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
