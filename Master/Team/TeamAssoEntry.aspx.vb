Namespace BuyerEaseBH

    Partial Class TeamAssoEntry
        Inherits System.Web.UI.Page
#Region " Class level variables "

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public ds, dsTemp, dsContact As DataSet
        Public dtAsso, dtTeamProduct, dtSubTeam As DataTable
        Public dr() As DataRow

        Public strOptionID, strAssoID, strAssoType, strDeptID, strpRowID As String
        Public strRemoveStatus, strAuditLog, strSubTeam, strProductID, _
        strALLProductTeamID As String
        Public intDtFormat, intMode, intAction, intSaveSuccess, intDeleteSuccess, intErrorCode, intDelete, intChk As Int16
        Public blnDtlDirty, blnHdrDirty, blnIsAllProduct As Boolean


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

#End Region

#Region " Page Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            'Put user code to initialize the page here

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strAssoID = Trim(Request("AssoID"))
            strAssoType = Trim(Request("AssoType"))
            intMode = Val(Request("Mode"))
            strDeptID = IIf(strAssoType = "01", Trim(Request("DeptID")), "")

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If

            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return Save()")
            Me.Title = dtAsso.Rows(0).Item("MainDescr") & "Team Details"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#End Region

#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            Dim strQry, strSelect, strJoin As String

            ' -- Load Asso Name & Dept--------------------------
            If Trim(strDeptID) = "" Then
                strSelect = " '' As AssoDeptID, '' As DeptDescr "
                strJoin = ""
            Else
                strSelect = " Dept.DeptID As AssoDeptID, " & _
                    " GM.MainDescr As DeptDescr "
                strJoin = " Inner Join AssoDepartment Dept on Dept.AssoID = Hdr.pRowID " & _
                    "           And Dept.pRowID = '" & strDeptID & "' " & _
                    " Inner Join GenMst GM on GM.GenID = '315' And GM.pGenRowID = Dept.DeptID "
            End If

            strQry = " Select sys.SubDescr As MainDescr, Hdr.DisplayName, " & _
                " " & strSelect & " " & _
                " From AssoHeader Hdr " & _
                " Inner Join sysData22 sys on sys.GenID = '31' And sys.SubID = Hdr.AssociateTypeID " & _
                " " & strJoin & " " & _
                " Where Hdr.AssociateTypeID = '" & strAssoType & "' " & _
                "       And Hdr.pRowID = '" & strAssoID & "' "
            '-- Load Product------------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select Distinct ISNULL(Prd.pRowID,'') as AssoProductID, " & _
                " ISNULL(Prd.CategoryID,'') as CategoryID, " & _
                " ISNULL(GMCate.MainDescr,'') as Category, " & _
                " ISNULL(Prd.SubCategoryID,'') as SubCategoryID, " & _
                " ISNULL(GMSubCate.MainDescr,'') as SubCategory, " & _
                " ISNULL(GMPrd.MainDescr,'') as Product, ISNULL(Prd.ProductID,'') as PrdID, " & _
                " ISNULL(AssoTeam.SubTeamID,'') as SubTeamID, ISNULL(AssoTeam.AssProdRowID,'') as AssProdRowID," & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",AssoTeam.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",AssoTeam.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName " & _
                " from AssoProduct Prd  " & _
                " Left Join GenMst GMCate on GMCate.pGenRowID = Prd.CategoryID " & _
                "         And GMCate.GenID = '015' " & _
                " Left Join GenMst GMSubCate on GMSubCate.pGenRowID = Prd.SubCategoryID " & _
                "         And GMSubCate.GenID = '020' " & _
                " Left Join GenMst GMPrd on GMPrd.pGenRowID = Prd.ProductID " & _
                "         And GMPrd.GenID = '035' " & _
                " Left Join TeamAssociate AssoTeam on AssoTeam.AssProdRowID = Prd.pRowID " & _
                "       And AssoTeam.DeptID " & IIf(Trim(strDeptID) = "", " is null ", " = '" & strDeptID & "' ") & " " & _
                " Left outer join UserMaster um On um.pUserID = AssoTeam.recUser " & _
                " Where Prd.AssoMainID = '" & strAssoType & "' And Prd.AssoID = '" & strAssoID & "' " & _
                " Order by CategoryID, SubCategoryID, PrdID "

            '-- Load if All Products ---------------------------
            strQry &= "            " & Chr(253) & "            " & _
               " Select SubTeamID from TeamAssociate " & _
               " Where AssoMainID = '" & strAssoType & "' And AssoID = '" & strAssoID & "' " & _
               "    And DeptID " & IIf(Trim(strDeptID) = "", " is null ", " = '" & strDeptID & "' ") & " "

            '-- Load Sub Teams ---------------------------------
            strQry &= "            " & Chr(253) & "            " & _
                " Select '' As SubTeamID,'[Not Selected]' As SubTeamName, 0 As recType " & _
                "                  Union                                  " & _
               " Select st.pRowID As SubTeamID, um.UserName As SubTeamName, 1 As recType " & _
                " From SubTeamHdr st " & _
                " inner join UserMaster um on um.pUserID = st.HeadUserID " & _
                " Where st.recEnable=1 " & _
                "       And st.UserType = '" & IIf(strAssoType = "02", "03", "01") & "' " & _
                " Order by recType, SubTeamName "

            ds = CommonFxn.GetData(strQry)
            'If ds.Tables(2).Rows.Count < 1 Then Return False

            dtAsso = ds.Tables(0)
            dtTeamProduct = ds.Tables(1)
            blnIsAllProduct = ds.Tables(2).Rows.Count < 1
            If ds.Tables(2).Rows.Count > 0 Then
                strALLProductTeamID = ds.Tables(2).Rows(0).Item("SubTeamID")
            ElseIf dtTeamProduct.Rows.Count > 0 Then
                strALLProductTeamID = dtTeamProduct.Rows(0).Item("SubTeamID")
            Else
                strALLProductTeamID = ""
            End If
            dtSubTeam = ds.Tables(3)

            ''SetMode
            If intMode = 1 Then
                If CommonFxn.User.ContactType > 0 Then Return False
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001", strAssoType) Then Return False
            Else
                If CommonFxn.User.ContactType > 0 Then
                    intMode = 0
                Else
                    intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011", strAssoType), 2, 0)
                End If
            End If

            Return True
        End Function
#End Region

#Region " Display Data "
        Public Function ComputeDataTableUniqueValues(ByVal dtSome As DataTable, ByVal FieldName As String, ByVal Filter As String, ByRef strSomeReturn As String) As Double
            Dim intSome, intSomeCount As Integer
            Dim strSome As String
            Dim drSome() As DataRow

            drSome = dtSome.Select(Filter, FieldName)

            intSome = 0 : intSomeCount = 0 : strSomeReturn = ""
            While intSome < drSome.Length
                strSome = drSome(intSome).Item(FieldName)
                If Trim(strSomeReturn) = "" And Trim(strSome) <> "" Then strSomeReturn = strSome
                intSomeCount += 1
                Do While intSome < drSome.Length
                    If strSome <> drSome(intSome).Item(FieldName) Then Exit Do
                    intSome += 1
                Loop
            End While
            Return intSomeCount
        End Function
        Public Sub DisplayProductTree()

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' ----- All Product Row ----------------------------------
            Response.Write("<tr class='silver AncHomePage' height='22'>")
            Response.Write("<td colspan='2' valign='middle' class='BorderLeft BorderBottom'>&nbsp;Product(s)</td>")
            Response.Write("<td valign='middle' class='BorderBottom'>")
            Response.Write("<input type='checkbox' id='ChkAll' name='ChkAll' " & IIf(dtTeamProduct.Rows.Count < 1, "Checked", "") & " " & IIf(dtTeamProduct.Rows.Count < 1, "disabled", "") & " " & IIf(intMode = 0, "disabled", "") & " value='1' onclick ='CheckClick()' />ALL")
            Response.Write("</td>")
            Response.Write("<td align='right' valign='top' class='BorderBottom'>")
            Response.Write("&nbsp;<select name='cboST' id='cboST' " & IIf(intMode = 0, "disabled", "") & " style='width:150px; height:18' class='XXSmall silver' onchange='CboChange(null,0)'></select>")
            Response.Write("<input type='hidden' id='hdCategory' name='hdCategory' type='hidden' value=''>")
            Response.Write("<input type='hidden' id='hdSubCategory' name='hdSubCategory' value=''>")
            Response.Write("<input type='hidden' id='hdProduct' name='hdProduct' value=''>")
            Response.Write("<input type='hidden' id='hdAssoProduct' name='hdAssoProduct' value=''>")
            Response.Write("<input type='hidden' id='hdSubTeamID' name='hdSubTeamID' value='" & strALLProductTeamID & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            Dim intLoop, intCboCount As Integer
            Dim strCategoryID, strSubCategoryID, strSubTeamID As String
            Dim blnExpand As Boolean
            intLoop = 0 : intCboCount = 1
            While intLoop < dtTeamProduct.Rows.Count        ' Main Loop
                strCategoryID = dtTeamProduct.Rows(intLoop).Item("CategoryID") : strSubTeamID = ""
                blnExpand = ComputeDataTableUniqueValues(dtTeamProduct, "SubTeamID", "CategoryID = '" & Trim(dtTeamProduct.Rows(intLoop).Item("CategoryID")) & "'", strSubTeamID) > 1

                ' ----- Product Category ---------------------------------
                Response.Write("<tr height='22' class='bg1'>")
                Response.Write("<td width='1%' align='right' valign='top' class='BorderBottomWhite'>")
                Response.Write("&nbsp;&nbsp;<img style='cursor: pointer' alt='' " & _
                    " onclick='ShowTree1(trCatg" & Trim(strCategoryID) & ", imgCatg" & Trim(strCategoryID) & ")' " & _
                    " src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/" & IIf(blnExpand, "minus.gif", "plus.gif") & "' " & _
                    " name='imgCatg" & Trim(strCategoryID) & "' id='imgCatg" & Trim(strCategoryID) & "' />")
                Response.Write("</td>")
                Response.Write("<td colspan='2' align='left' valign='top' class='BorderBottomWhite'>")
                Response.Write("&nbsp;<a class='questions' href='javascript:ShowTree1(trCatg" & Trim(strCategoryID) & ", document.all.imgCatg" & Trim(strCategoryID) & ")'>" & _
                    "" & dtTeamProduct.Rows(intLoop).Item("Category") & "</a>")
                Response.Write("<input type='hidden' id='hdCategory' name='hdCategory' type='hidden' value='" & Trim(strCategoryID) & "' />")
                Response.Write("<input type='hidden' id='hdSubCategory' name='hdSubCategory' value='' />")
                Response.Write("<input type='hidden' id='hdProduct' name='hdProduct' value='' />")
                Response.Write("<input type='hidden' id='hdAssoProduct' name='hdAssoProduct' value='' />")
                Response.Write("</td>")
                Response.Write("<td align='right' valign='top' class='BorderBottomWhite'>")
                Response.Write("&nbsp;&nbsp;&nbsp;<select name='cboST' id='cboST' " & IIf(intMode = 0, "disabled", "") & " style='width:150px; height:18' class='XXSmall bg1' onchange='CboChange(document.Form1.hdCategory," & intCboCount & ")'></select>")
                Response.Write("<input type='hidden' id='hdSubTeamID' name='hdSubTeamID' value='" & Trim(strSubTeamID) & "' />")
                intCboCount += 1
                Response.Write(Replace(Space(5), " ", "&nbsp;"))
                Response.Write("</td>")
                Response.Write("</tr>")
                ' --------------------------------------------------------

                Response.Write("<tr id='trCatg" & Trim(strCategoryID) & "' name='trCatg" & Trim(strCategoryID) & "' style='display: " & IIf(blnExpand, "", "none") & "'>")
                Response.Write("<td width='1%' align='right' valign='top' class='bg4'>&nbsp;</td>")
                Response.Write("<td colspan='3'><table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                While intLoop < dtTeamProduct.Rows.Count     ' One Category And All SubCategory
                    If strCategoryID <> dtTeamProduct.Rows(intLoop).Item("CategoryID") Then Exit While
                    strSubCategoryID = dtTeamProduct.Rows(intLoop).Item("SubCategoryID") : strSubTeamID = ""
                    blnExpand = ComputeDataTableUniqueValues(dtTeamProduct, "SubTeamID", "SubCategoryID = '" & Trim(dtTeamProduct.Rows(intLoop).Item("SubCategoryID")) & "'", strSubTeamID) > 1

                    ' ----- Product Sub Category -----------------------------
                    Response.Write("<tr height='22' class='bg4'>")
                    Response.Write("<td width='1%' align='right' valign='top' class='BorderBottomWhite'>")
                    Response.Write("&nbsp;&nbsp;<img style='cursor: pointer' " & _
                        " onclick='ShowTree1(trSubCatg" & Trim(strSubCategoryID) & ", imgSubCatg" & Trim(strSubCategoryID) & ")' " & _
                        " alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/" & IIf(blnExpand, "minus.gif", "plus.gif") & "' " & _
                        " name='imgSubCatg" & Trim(strSubCategoryID) & "' id='imgSubCatg" & Trim(strSubCategoryID) & "' />")
                    Response.Write("</td>")
                    Response.Write("<td align='left' valign='top' class='BorderBottomWhite'>")
                    Response.Write("&nbsp;&nbsp;<a class='questions' href='javascript:ShowTree1(trSubCatg" & Trim(strSubCategoryID) & ", document.all.imgSubCatg" & Trim(strSubCategoryID) & ")'>" & _
                        "" & dtTeamProduct.Rows(intLoop).Item("SubCategory") & "</a>")
                    Response.Write("<input type='hidden' id='hdCategory' name='hdCategory' type='hidden' value='" & dtTeamProduct.Rows(intLoop).Item("CategoryID") & "' />")
                    Response.Write("<input type='hidden' id='hdSubCategory' name='hdSubCategory' value='" & dtTeamProduct.Rows(intLoop).Item("SubCategoryID") & "' />")
                    Response.Write("<input type='hidden' id='hdProduct' name='hdProduct' value='' />")
                    Response.Write("<input type='hidden' id='hdAssoProduct' name='hdAssoProduct' value='' />")
                    Response.Write("</td>")
                    Response.Write("<td align='right' valign='top' class='BorderBottomWhite'>")
                    Response.Write("&nbsp;&nbsp;&nbsp;<select name='cboST' id='cboST' " & IIf(intMode = 0, "disabled", "") & " style='width:150px; height:18' class='XXSmall bg4' onchange='CboChange(document.Form1.hdSubCategory," & intCboCount & ")'></select>")
                    Response.Write("<input type='hidden' id='hdSubTeamID' name='hdSubTeamID' value='" & Trim(strSubTeamID) & "' />")
                    intCboCount += 1
                    Response.Write(Replace(Space(10), " ", "&nbsp;"))
                    Response.Write("</td>")
                    Response.Write("</tr>")
                    ' --------------------------------------------------------

                    Response.Write("<tr id='trSubCatg" & Trim(strSubCategoryID) & "' name='trSubCatg" & Trim(strSubCategoryID) & "' style='display: " & IIf(blnExpand, "", "none") & "'>")
                    Response.Write("<td width='1%' align='right' valign='top'>&nbsp;</td>")
                    Response.Write("<td colspan='2'><table cellspacing='0' cellpadding='0' width='100%' border='0'>")
                    While intLoop < dtTeamProduct.Rows.Count         ' One Category / One SubCategory And All Products
                        If strCategoryID <> dtTeamProduct.Rows(intLoop).Item("CategoryID") _
                                Or strSubCategoryID <> dtTeamProduct.Rows(intLoop).Item("SubCategoryID") Then Exit While

                        ' ----- Product ------------------------------------------
                        Response.Write("<tr height='22' class='white'>")
                        Response.Write("<td width='1%' align='right' valign='top'>")
                        Response.Write("&nbsp;&nbsp;<img alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysImages/minus.gif' />")
                        Response.Write("</td>")
                        Response.Write("<td align='left' valign='top' class='BorderBottom'>")
                        Response.Write("&nbsp;&nbsp;<a class='questions'>" & dtTeamProduct.Rows(intLoop).Item("Product") & "</a>")
                        Response.Write("<input type='hidden' id='hdCategory' name='hdCategory' type='hidden' value='" & dtTeamProduct.Rows(intLoop).Item("CategoryID") & "' />")
                        Response.Write("<input type='hidden' id='hdSubCategory' name='hdSubCategory' value='" & dtTeamProduct.Rows(intLoop).Item("SubCategoryID") & "' />")
                        Response.Write("<input type='hidden' id='hdProduct' name='hdProduct' value='" & dtTeamProduct.Rows(intLoop).Item("PrdID") & "' />")
                        Response.Write("<input type='hidden' id='hdAssoProduct' name='hdAssoProduct' value='" & dtTeamProduct.Rows(intLoop).Item("AssoProductID") & "' />")
                        Response.Write("</td>")
                        Response.Write("<td align='right' valign='top' class='BorderBottom'>")
                        Response.Write("&nbsp;&nbsp;<select name='cboST' id='cboST' " & IIf(intMode = 0, "disabled", "") & " style='width:150px; height:18' class='XXSmall white' onchange='CboChange(document.Form1.hdProduct," & intCboCount & ")'></select>")
                        Response.Write("<input type='hidden' id='hdSubTeamID' name='hdSubTeamID' value='" & dtTeamProduct.Rows(intLoop).Item("SubTeamID") & "' />")
                        intCboCount += 1
                        Response.Write(Replace(Space(20), " ", "&nbsp;"))
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        ' --------------------------------------------------------
                        intLoop += 1
                    End While
                    Response.Write("</table></td></tr>")
                End While
                Response.Write("</table></td></tr>")
            End While
            Response.Write("<tr><td colspan='4' class='BorderTop FourPX'>&nbsp;</td></tr>")
            Response.Write("<tr><td colspan='4'>&nbsp;")
            Response.Write("<a class='questions' href='javascript:openTeam()'>Click here to define the Teams.</a>&nbsp;</td></tr>	")
            Response.Write("<tr><td colspan='4' class='FourPX'>&nbsp;</td></tr>")
            Response.Write("<tr><td colspan='4' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
        Public Sub DisplayProductTreeV1()

            Response.Write("<table cellspacing='0' cellpadding='0' width='100%' border='0'>")

            ' ----- All Product Row ----------------------------------
            Response.Write("<tr class='silver AncHomePage' height='22'>")
            Response.Write("<td valign='middle' class='BorderLeft BorderBottom'>&nbsp;Product(s)</td>")
            Response.Write("<td valign='middle' class='BorderBottom'>")

            Response.Write("<input type='checkbox' id='ChkAll' " & IIf(dtTeamProduct.Rows.Count < 1, "Checked", "") & " " & IIf(dtTeamProduct.Rows.Count < 1, "disabled", "") & " " & IIf(intMode = 0, "disabled", "") & " value='1' onclick ='CheckClick()' />ALL")
            Response.Write("</td>")
            Response.Write("<td valign='middle' valign='top' class='BorderBottom'>")
            Response.Write("&nbsp;<select name='cboST' id='cboST' " & IIf(intMode = 0, "disabled", "") & " style='width:150px; height:18' class='XXSmall silver' onchange='CboChange(null,0)'></select>")
            Response.Write("<input type='hidden' id='hdCategory' name='hdCategory' type='hidden' value=''>")
            Response.Write("<input type='hidden' id='hdSubCategory' name='hdSubCategory' value=''>")
            Response.Write("<input type='hidden' id='hdProduct' name='hdProduct' value=''>")
            Response.Write("<input type='hidden' id='hdAssoProduct' name='hdAssoProduct' value=''>")
            Response.Write("<input type='hidden' id='hdSubTeamID' name='hdSubTeamID' value='" & strALLProductTeamID & "' />")
            Response.Write("</td>")
            Response.Write("</tr>")
            ' --------------------------------------------------------

            Dim intLoop, intCboCount As Integer
            Dim strCategoryID, strSubCategoryID As String
            intLoop = 0 : intCboCount = 1
            While intLoop < dtTeamProduct.Rows.Count        ' Main Loop
                strCategoryID = dtTeamProduct.Rows(intLoop).Item("CategoryID")

                ' ----- Product Category ---------------------------------
                Response.Write("<tr height='22'>")
                Response.Write("<td colspan='2' class='bg1'>")
                Response.Write(Replace(Space(5), " ", "&nbsp;"))
                Response.Write("" & dtTeamProduct.Rows(intLoop).Item("Category") & "")
                Response.Write("<input type='hidden' id='hdCategory' name='hdCategory' type='hidden' value='" & dtTeamProduct.Rows(intLoop).Item("CategoryID") & "' />")
                Response.Write("<input type='hidden' id='hdSubCategory' name='hdSubCategory' value='' />")
                Response.Write("<input type='hidden' id='hdProduct' name='hdProduct' value='' />")
                Response.Write("<input type='hidden' id='hdAssoProduct' name='hdAssoProduct' value='' />")
                Response.Write("</td>")

                Response.Write("<td class='bg1'>")
                Response.Write(Replace(Space(5), " ", "&nbsp;"))
                Response.Write("&nbsp;<select name='cboST' id='cboST' " & IIf(intMode = 0, "disabled", "") & " style='width:150px; height:18' class='XXSmall bg1' onchange='CboChange(document.Form1.hdCategory," & intCboCount & ")'></select>")
                Response.Write("<input type='hidden' id='hdSubTeamID' name='hdSubTeamID' value='" & dtTeamProduct.Rows(intLoop).Item("SubTeamID") & "' />")
                intCboCount += 1
                Response.Write("</td>")
                Response.Write("</tr>")
                ' --------------------------------------------------------

                While intLoop < dtTeamProduct.Rows.Count     ' One Category And All SubCategory
                    If strCategoryID <> dtTeamProduct.Rows(intLoop).Item("CategoryID") Then Exit While
                    strSubCategoryID = dtTeamProduct.Rows(intLoop).Item("SubCategoryID")

                    ' ----- Product Sub Category -----------------------------
                    Response.Write("<tr height='22'>")
                    Response.Write("<td colspan='2' class='bg4'>")
                    Response.Write(Replace(Space(10), " ", "&nbsp;"))
                    Response.Write("" & dtTeamProduct.Rows(intLoop).Item("SubCategory") & "")
                    Response.Write("<input type='hidden' id='hdCategory' name='hdCategory' type='hidden' value='" & dtTeamProduct.Rows(intLoop).Item("CategoryID") & "' />")
                    Response.Write("<input type='hidden' id='hdSubCategory' name='hdSubCategory' value='" & dtTeamProduct.Rows(intLoop).Item("SubCategoryID") & "' />")
                    Response.Write("<input type='hidden' id='hdProduct' name='hdProduct' value='' />")
                    Response.Write("<input type='hidden' id='hdAssoProduct' name='hdAssoProduct' value='' />")
                    Response.Write("</td>")
                    Response.Write("<td class='bg4'>")
                    Response.Write(Replace(Space(10), " ", "&nbsp;"))
                    Response.Write("&nbsp;<select name='cboST' id='cboST' " & IIf(intMode = 0, "disabled", "") & " style='width:150px; height:18' class='XXSmall bg4' onchange='CboChange(document.Form1.hdSubCategory," & intCboCount & ")'></select>")
                    Response.Write("<input type='hidden' id='hdSubTeamID' name='hdSubTeamID' value='" & dtTeamProduct.Rows(intLoop).Item("SubTeamID") & "' />")
                    intCboCount += 1
                    Response.Write("</td>")
                    Response.Write("</tr>")
                    ' --------------------------------------------------------

                    While intLoop < dtTeamProduct.Rows.Count         ' One Category / One SubCategory And All Products
                        If strCategoryID <> dtTeamProduct.Rows(intLoop).Item("CategoryID") _
                                Or strSubCategoryID <> dtTeamProduct.Rows(intLoop).Item("SubCategoryID") Then Exit While

                        ' ----- Product ------------------------------------------
                        Response.Write("<tr height='22'>")
                        Response.Write("<td colspan='2' class='white'>")
                        Response.Write(Replace(Space(20), " ", "&nbsp;"))
                        Response.Write("" & dtTeamProduct.Rows(intLoop).Item("Product") & "")
                        Response.Write("<input type='hidden' id='hdCategory' name='hdCategory' type='hidden' value='" & dtTeamProduct.Rows(intLoop).Item("CategoryID") & "' />")
                        Response.Write("<input type='hidden' id='hdSubCategory' name='hdSubCategory' value='" & dtTeamProduct.Rows(intLoop).Item("SubCategoryID") & "' />")
                        Response.Write("<input type='hidden' id='hdProduct' name='hdProduct' value='" & dtTeamProduct.Rows(intLoop).Item("PrdID") & "' />")
                        Response.Write("<input type='hidden' id='hdAssoProduct' name='hdAssoProduct' value='" & dtTeamProduct.Rows(intLoop).Item("AssoProductID") & "' />")
                        Response.Write("</td>")
                        Response.Write("<td class='white'>")
                        Response.Write(Replace(Space(20), " ", "&nbsp;"))
                        Response.Write("&nbsp;<select name='cboST' id='cboST' " & IIf(intMode = 0, "disabled", "") & " style='width:150px; height:18' class='XXSmall white' onchange='CboChange(document.Form1.hdProduct," & intCboCount & ")'></select>")
                        Response.Write("<input type='hidden' id='hdSubTeamID' name='hdSubTeamID' value='" & dtTeamProduct.Rows(intLoop).Item("SubTeamID") & "' />")
                        intCboCount += 1
                        Response.Write("</td>")
                        Response.Write("</tr>")
                        ' --------------------------------------------------------

                        intLoop += 1
                    End While
                End While
            End While
            Response.Write("<tr><td colspan='4' class='BorderTop FourPX'>&nbsp;</td></tr>")
            Response.Write("<tr><td colspan='4'>&nbsp;")
            Response.Write("<a class='questions' href='javascript:openTeam()'>Click here to define the Teams.</a>&nbsp;</td></tr>	")
            Response.Write("<tr><td colspan='4' class='FourPX'>&nbsp;</td></tr>")
            Response.Write("<tr><td colspan='4' class='BorderPageBottom silver XXSmall Italic' height='20'>&nbsp;" & strAuditLog & "&nbsp;</td></tr>")
            Response.Write("</table>")

        End Sub
#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim Qry, strLocID, strUserID As String
            Dim intDeleteStatus, i As Integer

            If Not GetTeamAssoDtl() Then Exit Sub

            strLocID = CommonFxn.ApplicationValues.Item("Location")
            strUserID = CommonFxn.User.ID

            ' Begin Trans
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            '--Delete-----------------------
            Qry = " Delete from TeamAssociate " & _
                  " Where AssoID = '" & strAssoID & "' And AssoMainID = '" & strAssoType & "' " & _
                  " And DeptID " & IIf(Trim(strDeptID) = "", " is null ", " = '" & strDeptID & "' ") & " "
            intDeleteStatus = CommonFxn.ExecuteQuery(Qry, strAssoID, "Delete ", "TeamAssociate")

            '-- Save -----------------------
            For i = 0 To dtTeamProduct.Rows.Count - 1
                If Trim(dtTeamProduct.Rows(i).Item("SubTeamID")) <> "" Then
                    strpRowID = CommonFxn.GenerateNewID("TeamAssociate")
                    Qry = "Insert into TeamAssociate ( pRowID, LocID, AssoID, AssoMainID, " & _
                        " DeptID, AssProdRowID, SubTeamID, recDirty, recEnable, recUser ) " & _
                        " Values ( '" & Trim(strpRowID) & "', '" & Trim(strLocID) & "', " & _
                        " '" & Trim(strAssoID) & "', '" & Trim(strAssoType) & "', " & _
                        " " & IIf(strDeptID = "", "Null", "'" & Trim(strDeptID) & "'") & ", " & _
                        " " & IIf(dtTeamProduct.Rows(i).Item("AssProdRowID") = "", "Null", "'" & Trim(dtTeamProduct.Rows(i).Item("AssProdRowID")) & "'") & ", " & _
                        " '" & Trim(dtTeamProduct.Rows(i).Item("SubTeamID")) & "', " & _
                        " 1, 1, '" & strUserID & "') "
                    If CommonFxn.ExecuteQuery(Qry, strpRowID, "Insertion", "Team Dtl") < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert the Record!")
                        Exit Sub
                    End If
                End If
            Next
            CommonFxn.ExecuteQuery("Commit Tran")

            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()
        End Sub
        Private Function GetTeamAssoDtl() As Boolean
            Dim intLoop As Integer
            Dim arrAssoProductID(), arrSubTeamID(), strAssoProductID, strCboSubTeamID As String
            Dim drTeamDetail(), drTeamNew As DataRow

            'arrAssoProductID = Request.Form.GetValues("hdAssoProduct")
            strAssoProductID = Request("hdReturnPrd")
            arrAssoProductID = strAssoProductID.Split("|")

            strCboSubTeamID = Request("hdReturnCbo")
            arrSubTeamID = strCboSubTeamID.Split("|")
            'arrSubTeamID = Request.Form.GetValues("cboST")

            blnIsAllProduct = IIf(Val(Request("hdChk")) = 1, True, False)
            If blnIsAllProduct Then
                For intLoop = 0 To arrAssoProductID.Length - 1
                    If Trim(arrAssoProductID(intLoop)) <> "" Then
                        drTeamDetail = dtTeamProduct.Select("AssoProductID='" & Trim(arrAssoProductID(intLoop)) & "'")
                        dtTeamProduct.Rows.Remove(drTeamDetail(0))
                    End If
                Next
                'drTeamDetail = dtTeamProduct.Select("AssProdRowID='" & Trim(arrAssoProductID(0)) & "'")
                If dtTeamProduct.Rows.Count = 0 Then
                    drTeamNew = dtTeamProduct.NewRow()
                    drTeamNew.Item("AssProdRowID") = ""
                    drTeamNew.Item("SubTeamID") = Trim(arrSubTeamID(0))
                    dtTeamProduct.Rows.Add(drTeamNew)
                Else
                    drTeamNew = dtTeamProduct.NewRow()
                    drTeamNew.Item("AssProdRowID") = ""
                    drTeamNew.Item("SubTeamID") = Trim(arrSubTeamID(1))
                    dtTeamProduct.Rows.Add(drTeamNew)

                    Return True
                End If
            End If

            If IsNothing(arrAssoProductID) Or IsNothing(arrSubTeamID) Then
                Return False
            End If

            For intLoop = 0 To arrAssoProductID.Length - 1
                If Trim(arrAssoProductID(intLoop)) <> "" Then
                    drTeamDetail = dtTeamProduct.Select("AssoProductID='" & Trim(arrAssoProductID(intLoop)) & "'")
                    If drTeamDetail.Length > 0 Then
                        drTeamDetail(0).Item("AssProdRowID") = Trim(arrAssoProductID(intLoop))
                        drTeamDetail(0).Item("SubTeamID") = Trim(arrSubTeamID(intLoop))
                    End If
                End If
            Next
            Return True
        End Function

#End Region

        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) & Trim(strRemoveStatus) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode) _
                & IIf(Trim(str0ErrCode) <> "" And Trim(strRemoveStatus) <> "", " PLUS ", "") _
                & IIf(Trim(strRemoveStatus) <> "", "Some of the Address(es) could not be removed", "")
        End Sub

        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strSql As String

            If Not blnIsAllProduct Then
                '--Delete-----------------------
                strSql = " Delete from TeamAssociate " & _
                      " Where AssoID = '" & strAssoID & "' And AssoMainID = '" & strAssoType & "' " & _
                      " And DeptID " & IIf(Trim(strDeptID) = "", " is null ", " = '" & strDeptID & "' ") & " "

                intDelete = CommonFxn.ExecuteQuery(strSql, strAssoID, "Delete ", "TeamAssociate")

            End If
            intDeleteSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()
        End Sub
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
            sbScript.Append(" InitJS('TEAMASSOENTRY', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
