Namespace BuyerEaseBH

    Partial Class Commision
        Inherits System.Web.UI.Page
#Region " Class level variables "

        Public CommonFxn As CommonLayer.Common
        Dim FrontObject As FrontCommon
        Public ds, dsTemp, dsContact As DataSet
        Public dtAsso, dtcommissionProduct As DataTable
        Public dr() As DataRow

        Public strOptionID, strAssoID, strAssoType, strDeptID, strpRowID As String
        Public strRemoveStatus, strProductID As String
        Public intcommissionValue As Double
        Public intLeadDays, intDtFormat, intMode, intAction, intSaveSuccess, _
                intDeleteSuccess, intErrorCode, intDelete, intChk As Int16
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
            Me.Title = dtAsso.Rows(0).Item("MainDescr") & "Commission Details"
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
                " ISNULL(Assocommission.AssProdRowID,'') as AssProdRowID," & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Assocommission.recDt) recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",Assocommission.recAddDt) recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName,Isnull(Assocommission.commissions,0) as commission, " & _
                " ISNULL(Assocommission.LeadTime,0) As LeadTime " & _
                " from AssoProduct Prd  " & _
                " Left Join GenMst GMCate on GMCate.pGenRowID = Prd.CategoryID " & _
                "         And GMCate.GenID = '015' " & _
                " Left Join GenMst GMSubCate on GMSubCate.pGenRowID = Prd.SubCategoryID " & _
                "         And GMSubCate.GenID = '020' " & _
                " Left Join GenMst GMPrd on GMPrd.pGenRowID = Prd.ProductID " & _
                "         And GMPrd.GenID = '035' " & _
                " Left Join CommissionsAssociate Assocommission on Assocommission.AssProdRowID = Prd.pRowID " & _
                "       And Assocommission.DeptID " & IIf(Trim(strDeptID) = "", " is null ", " = '" & strDeptID & "' ") & " " & _
                " Left outer join UserMaster um On um.pUserID = Assocommission.recUser " & _
                " Where Prd.AssoMainID = '" & strAssoType & "' And Prd.AssoID = '" & strAssoID & "' " & _
                " Order by CategoryID, SubCategoryID, PrdID "

            '-- Load if All Products ---------------------------
            strQry &= "            " & Chr(253) & "            " & _
               " Select commissions ,LeadTime from CommissionsAssociate " & _
               " Where AssoMainID = '" & strAssoType & "' And AssoID = '" & strAssoID & "' " & _
               "    And DeptID " & IIf(Trim(strDeptID) = "", " is null ", " = '" & strDeptID & "' ") & " "

            ds = CommonFxn.GetData(strQry)
            'If ds.Tables(2).Rows.Count < 1 Then Return False

            dtAsso = ds.Tables(0)
            dtcommissionProduct = ds.Tables(1)
            blnIsAllProduct = ds.Tables(2).Rows.Count < 1
            If ds.Tables(2).Rows.Count > 0 Then
                intcommissionValue = ds.Tables(2).Rows(0).Item("commissions")
                intLeadDays = ds.Tables(2).Rows(0).Item("LeadTime")
            ElseIf dtcommissionProduct.Rows.Count > 0 Then
                intcommissionValue = dtcommissionProduct.Rows(0).Item("commission")
                intLeadDays = dtcommissionProduct.Rows(0).Item("LeadTime")
            Else
                intcommissionValue = 0
                intLeadDays = 0
            End If
            'dtSubTeam = ds.Tables(3)

            ''SetMode
            If intMode = 1 Then
                If CommonFxn.User.ContactType > 0 Then Return False
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "035", strAssoType) Then Return False
            Else
                If CommonFxn.User.ContactType > 1 Then
                    intMode = 0
                Else
                    intMode = IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "036", strAssoType), 2, 0)
                End If
            End If

            Return True
        End Function
#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim Qry, strLocID, strUserID As String
            Dim intDeleteStatus, i As Integer
            strLocID = CommonFxn.ApplicationValues.Item("Location")
            strUserID = CommonFxn.User.ID

            ' Begin Trans
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            '--Delete-----------------------
            Qry = " Delete from commissionsAssociate " & _
                  " Where AssoID = '" & strAssoID & "' And AssoMainID = '" & strAssoType & "' " & _
                  " And DeptID " & IIf(Trim(strDeptID) = "", " is null ", " = '" & strDeptID & "' ") & " "

            intDeleteStatus = CommonFxn.ExecuteQuery(Qry, strAssoID, "Delete ", "commissionsAssociate")

            ' --Get Values------------------
            If GetTeamAssoDtl() Then

                '-- Save -----------------------
                'pRowID, LocID, AssoID, AssoMainID, DeptID, AssProdRowID, SubTeamID, recDirty, recEnable, recUser
                For i = 0 To dtcommissionProduct.Rows.Count - 1
                    If Trim(strAssoID) = "" Then Exit Sub

                    strpRowID = CommonFxn.GenerateNewID("commissionsAssociate")
                    Qry = "Insert into commissionsAssociate ( pRowID, LocID, AssoID, AssoMainID, " & _
                            " DeptID, AssProdRowID, Commissions,LeadTime, recDirty, recEnable, recUser ) " & _
                            " Values ( '" & Trim(strpRowID) & "', '" & Trim(strLocID) & "', " & _
                            " '" & Trim(strAssoID) & "', '" & Trim(strAssoType) & "', " & _
                            " " & IIf(strDeptID = "", "Null", "'" & Trim(strDeptID) & "'") & ", " & _
                            " " & IIf(dtcommissionProduct.Rows(i).Item("AssProdRowID") = "", "Null", "'" & Trim(dtcommissionProduct.Rows(i).Item("AssProdRowID")) & "'") & ", " & _
                            " " & Val(dtcommissionProduct.Rows(i).Item("commission")) & ", " & _
                             " " & Val(dtcommissionProduct.Rows(i).Item("LeadTime")) & ", " & _
                            " 1, 1, '" & strUserID & "') "

                    If CommonFxn.ExecuteQuery(Qry, strpRowID, "Insertion", "Commission and Lead Time") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorCode2Msg("Could not insert the Record!")

                    End If

                Next
                CommonFxn.ExecuteQuery("Commit Tran")
            End If

            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()

        End Sub
        Private Function GetTeamAssoDtl() As Boolean
            Dim intLoop As Integer
            Dim arrAssoProductID(), arrCommissionValue(), arrLeadDays(), strAssoProductID As String
            Dim strcommissionvalue As String
            Dim strLeadDays As String

            strcommissionvalue = "" : strLeadDays = ""

            Dim drTeamDetail(), drTeamNew As DataRow

            'arrAssoProductID = Request.Form.GetValues("hdAssoProduct")
            strAssoProductID = Request("hdReturnPrd")
            arrAssoProductID = strAssoProductID.Split("|")

            strcommissionvalue = Request("hdReturnTextC")
            arrCommissionValue = strcommissionvalue.Split("|")
            'arrSubTeamID = Request.Form.GetValues("cboST")

            'Lead Days
            strLeadDays = Request("hdReturnTextLD")
            arrLeadDays = strLeadDays.Split("|")


            blnIsAllProduct = IIf(Val(Request("hdChk")) = 1, True, False)
            If blnIsAllProduct Then
                'drTeamDetail = dtcommissionProduct.Select("AssProdRowID='" & Trim(arrAssoProductID(0)) & "'")

                If dtcommissionProduct.Rows.Count = 0 Then
                    drTeamNew = dtcommissionProduct.NewRow()
                    drTeamNew.Item("AssProdRowID") = ""
                    drTeamNew.Item("commission") = Val(arrCommissionValue(0))
                    drTeamNew.Item("LeadTime") = Val(arrLeadDays(0))
                    dtcommissionProduct.Rows.Add(drTeamNew)
                Else
                    For intLoop = 0 To arrAssoProductID.Length - 1
                        If Trim(arrAssoProductID(intLoop)) <> "" Then
                            drTeamDetail = dtcommissionProduct.Select("AssoProductID='" & Trim(arrAssoProductID(intLoop)) & "'")
                            dtcommissionProduct.Rows.Remove(drTeamDetail(0))
                        End If
                    Next
                    drTeamNew = dtcommissionProduct.NewRow()
                    drTeamNew.Item("AssProdRowID") = ""
                    drTeamNew.Item("commission") = Val(arrCommissionValue(1))
                    drTeamNew.Item("LeadTime") = Val(arrLeadDays(1))
                    dtcommissionProduct.Rows.Add(drTeamNew)

                    Return True
                End If
            End If

            If IsNothing(arrAssoProductID) Or IsNothing(arrCommissionValue) Or IsNothing(arrLeadDays) Then
                Return False
            End If

            For intLoop = 0 To arrAssoProductID.Length - 1
                If Trim(arrAssoProductID(intLoop)) <> "" Then
                    drTeamDetail = dtcommissionProduct.Select("AssoProductID='" & Trim(arrAssoProductID(intLoop)) & "'")
                    If drTeamDetail.Length > 0 Then
                        drTeamDetail(0).Item("AssProdRowID") = Trim(arrAssoProductID(intLoop))
                        drTeamDetail(0).Item("commission") = Val(arrCommissionValue(intLoop))
                        drTeamDetail(0).Item("LeadTime") = Val(arrLeadDays(intLoop))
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
                & IIf(Trim(strRemoveStatus) <> "", "Could Not Update the Information", "")
        End Sub

        Protected Sub btnDelete_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnDelete.ServerClick
            Dim strSql As String

            If Not blnIsAllProduct Then
                '--Delete-----------------------
                strSql = " Delete from commissionsAssociate " & _
                      " Where AssoID = '" & strAssoID & "' And AssoMainID = '" & strAssoType & "' " & _
                      " And DeptID " & IIf(Trim(strDeptID) = "", " is null ", " = '" & strDeptID & "' ") & " "

                intDelete = CommonFxn.ExecuteQuery(strSql, strAssoID, "Delete ", "commissionsAssociate")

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
            sbScript.Append(" InitJS('COMMISION', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
