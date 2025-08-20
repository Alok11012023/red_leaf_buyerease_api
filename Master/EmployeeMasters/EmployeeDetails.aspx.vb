Namespace BuyerEaseBH

    Partial Class EmployeeDetails
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public Dataset As New DataSet()
        Public EmployeeTable, dtEntitle, dtPerks, dtFamilyDtl, dtSalary, dtESalary, dtDSalary, dtLeave As DataTable
        Public strEmpType, strOptionID, strpRowID, strfpRowID, strPerkspRowID, strImgID, strSearch, strSearchCombo, strRefURL, str2view As String
        Public intMode, intAction, intDtFormat As Int16
        Public BlnDuplicate, BlnHdrDirty As Boolean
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
            Ajax.Utility.RegisterTypeForAjax(GetType(EmployeeDetails))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            strOptionID = Request("OptionID")

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            'strUserID = Trim(Request("UserID"))
            strEmpType = Request("EmpType")
            strpRowID = Request("pRowId")
            strSearch = Request("Search")
            strSearchCombo = Request("SearchCombo")

            If Trim(Request("hdpRowID")) <> "" Then strpRowID = Trim(Request("hdpRowID"))
            strOptionID = IIf(Request("OptionID") = "", "301003000", Request("OptionID"))
          
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)

            FillEmpLoyeeDtl()
            If Not Page.IsPostBack Then
                ' ----- Set Combo --------------------------------------------------
                FrontObject.FindDropDown(cboCategory, EmployeeTable.Rows(0).Item("CatgID"))
                FrontObject.FindDropDown(cboLeave, EmployeeTable.Rows(0).Item("LeavesID"))
            End If

            BtnUpdate.Attributes.Add("onClick", "return callSubmit()")
            Me.Title = IIf(Trim(EmployeeTable.Rows(0).Item("EmpName")) <> "", Replace(EmployeeTable.Rows(0).Item("EmpName"), "'", "&#39;"), "Employee") & "Details"

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region "UserRights"
        Private Sub GetUserRights()
            If intMode = 1 Then
                If Not CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "001", strEmpType) Then
                    Response.Redirect(CommonFxn.GErrorPage)
                End If
            Else
                intMode = 2 'IIf(CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            End If
        End Sub
#End Region

#Region "FillEmployeeDtl"
        Private Sub FillEmpLoyeeDtl()
            Dim Qrys As String
            Dim Drow As DataRow

            Qrys = " Select Emp.pRowID,Emp.EmpNo,Emp.tinPF,Emp.tinEmpContri,Emp.tinESIApplicable, ISNULL(Emp.DeptID,'') As DeptID, ISNULL(Gend.MainDescr,'') As DeptName," & _
                   " Emp.tinPayMode,Emp.tinIncomeTaxable,Emp.tinOtApplicable, ISNULL(Emp.OtApplicableValue,0.00)as OtApplicableValue," & _
                   " Emp.BAccount,Emp.LeavesID,ISNULL(GenLeaves.MainDescr,'') As LeavesName, Emp.tinWorkCatg,Emp.PANo,Emp.InsPolicy, " & _
                   " Emp.DoPF,Emp.DoEPS,Emp.DoFirst,Emp.DoFPS,Emp.ESINo,Emp.PfEsiNo,Emp.percentVPF," & _
                   " ISNULL(Emp.CompID,'') As CompID," & _
                   " ISNULL(Emp.CatgID,'') As CatgID, ISNULL(Sal.MainDescr,'') As CategoryName," & _
                   " ISNULL(Emp.DispensaryID,'') As DispensaryID, ISNULL(GenDispensary.MainDescr,'') As DispensaryName, " & _
                   " ISNULL(Emp.ShiftID,'') As ShiftID, ISNULL(GenShift.MainDescr,'') As ShiftName, " & _
                   " ISNULL(Emp.DivID,'') As DivID, IsNull(Emp.DesgID,'') As DesgID, IsNull(Gendesg.MainDescr,'') As DesgName," & _
                   " Emp.CardNo,Emp.EmpName,Emp.Sex,Emp.Add1,Emp.Add2,Emp.City,Emp.Zip," & _
                   " Emp.Exprn,Emp.PhoneNo1,Emp.PhoneNo2,Emp.PhoneNo3,Emp.FhName,Emp.Qual1," & _
                   " Emp.DOConf,Emp.DOBirth,Emp.DOJoin,Emp.DOLvng,Emp.recEnable,Emp.recDirty,Emp.recUser," & _
                   " ISNULL(SC.MainDescr,'') as Divison, IsNull(Emp.EmpImg,'') as ImgName, " & _
                   " ISNULL(Ass.DisplayName,'') as Comp_name, " & _
                   " ISNULL(UserM.pUserId,'') as UserId,isnull(UserM.LoginName,';;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;;') as UserLogin  " & _
                   " From Empmst Emp" & _
                   " Left Outer Join GenMst Gend on Emp.DeptID=Gend.PGenRowID and Gend.GenID='405'" & _
                   " Left Outer Join GenMst Gendesg on Emp.DesgID=Gendesg.PGenRowID And Gendesg.GenID='410'" & _
                   " Left Outer Join GenMst GenShift on Emp.ShiftID=GenShift.PGenRowID And GenShift.GenID='430' " & _
                   " Left Outer Join GenMst GenDispensary on Emp.DispensaryID=GenDispensary.PGenRowID And GenDispensary.GenID='415' " & _
                   " Left Outer Join GenMst GenLeaves on Emp.LeavesID=GenLeaves.PGenRowID And GenLeaves.GenID='435'   " & _
                   " Left Outer Join GenMSt Sal on Emp.CatgID=Sal.pGenRowID" & _
                   " Left Outer Join Sysdata22 SC on SC.GenID='01' And Emp.DivID=Sc.MainId" & _
                   " Left Outer Join Assoheader Ass On Emp.CompID=Ass.pRowID " & _
                   " Left Outer Join Usermaster UserM On UserM.fcontactId=Emp.pRowID " & _
                   " Left Outer Join EmployeeImages Img " & _
                   "        On Img.fRowID='" & Trim(strpRowID) & "' " & _
                   " Where Emp.pRowID ='" & Trim(strpRowID) & "'" & _
                   "                " & Chr(253) & "                " & _
                   " Select isnull(pRowID,'')as pRowID, isnull(LocID,'')as LocID,isnull(PerkID,'')as PerkID, " & _
                   " isnull(EmpHdrID,'')as EmpHdrID,Ammount,Calculate,Period,recDirty,recEnable,recUser,recDt " & _
                   " From EmpPerks " & _
                   " Where EmpHdrID = '" & Trim(strpRowID) & "'" & _
                   "                " & Chr(253) & "                " & _
                   " Select*From GenMst " & _
                   " Where GenID='420' " & _
                   "                " & Chr(253) & "                " & _
                   " Select isnull(pRowID,'')as pRowID, isnull(LocID,'')as LocID,isnull(EmpHdrID,'')as EmpHdrID, " & _
                   " isnull(Relation,'')as Relation,isnull(Name,'')as Name,0 as RemoveFlag,DoB,Sex,nominee,recDirty,recEnable,recUser,recDt " & _
                   " From EmpRelation " & _
                   " Where EmpHdrID = '" & Trim(strpRowID) & "'" & _
                   "                " & Chr(253) & "                " & _
                   " Select ISNULL(pRowID,'')pRowID,ISNULL(LocID,'')LocID,ISNULL(EmpHdrID,'')EmpHdrID, " & _
                   " ISNULL(SalpRowID,'')SalpRowID,SalPosition,Fld_Name,Ammount,recDirty,recEnable," & _
                   " recUser,recAddDt,recDt,ediDt " & _
                   " From EmpSalary " & _
                   " Where EmpHdrID = '" & Trim(strpRowID) & "' " & _
                   "                " & Chr(253) & "                " & _
                   " Select ISNULL(pRowID,'')pRowID,ISNULL(LocID,'')LocID,ISNULL(EmpHdrID,'')EmpHdrID, " & _
                   " ISNULL(SalpRowID,'')SalpRowID,SalPosition,Fld_Name,Ammount,recDirty,recEnable," & _
                   " recUser,recAddDt,recDt,ediDt " & _
                   " From EmpSalary " & _
                   " Where EmpHdrID = '" & Trim(strpRowID) & "' " & _
                   " And Fld_Name like 'E%' " & _
                   " Order By Fld_Name " & _
                   "                " & Chr(253) & "                " & _
                   " Select ISNULL(pRowID,'')pRowID,ISNULL(LocID,'')LocID,ISNULL(EmpHdrID,'')EmpHdrID, " & _
                   " ISNULL(SalpRowID,'')SalpRowID,SalPosition,Fld_Name,Ammount,recDirty,recEnable," & _
                   " recUser,recAddDt,recDt,ediDt " & _
                   " From EmpSalary " & _
                   " Where EmpHdrID = '" & Trim(strpRowID) & "' " & _
                   " And Fld_Name like 'D%' " & _
                   " Order By Fld_Name " & _
                   "                " & Chr(253) & "                " & _
                   " Select ISNULL(pRowID,'')pRowID,ISNULL(LocID,'')LocID, " & _
                   " ISNULL(EmpHdrID,'')EmpHdrID,ISNULL(LeavepRowID,'')LeavepRowID,CF,YTD, " & _
                   " recDirty,recEnable,recUser,recAddDt,recDt,ediDt " & _
                   " From EmpLeave " & _
                   " Where EmpHdrID = '" & Trim(strpRowID) & "' "


            Dataset = CommonFxn.GetData(Qrys)
            EmployeeTable = Dataset.Tables(0)
            dtPerks = Dataset.Tables(1)
            dtEntitle = Dataset.Tables(2)
            dtFamilyDtl = Dataset.Tables(3)
            dtSalary = Dataset.Tables(4)
            dtESalary = Dataset.Tables(5)
            dtDSalary = Dataset.Tables(6)
            dtLeave = Dataset.Tables(7)



            If EmployeeTable.Rows.Count = 0 Then
                strpRowID = ""
                intMode = 1
                Drow = EmployeeTable.NewRow()
                Drow.Item("pRowID") = ""
                Drow.Item("EmpNo") = ""
                Drow.Item("tinPF") = 0
                Drow.Item("tinEmpContri") = 0
                Drow.Item("DeptID") = ""
                Drow.Item("DeptName") = ""
                Drow.Item("DispensaryID") = ""
                Drow.Item("DispensaryName") = ""
                Drow.Item("tinPayMode") = 0
                Drow.Item("tinESIApplicable") = 0

                Drow.Item("tinPayMode") = 0
                Drow.Item("tinIncomeTaxable") = 0
                Drow.Item("tinOtApplicable") = 0
                Drow.Item("OtApplicableValue") = 0
                Drow.Item("BAccount") = ""
                Drow.Item("LeavesID") = ""
                Drow.Item("LeavesName") = ""
                Drow.Item("tinWorkCatg") = 0
                Drow.Item("PANo") = ""
                Drow.Item("InsPolicy") = ""
                Drow.Item("PfEsiNo") = ""
                Drow.Item("ESINo") = ""
                Drow.Item("percentVPF") = 0
                Drow.Item("CompID") = ""
                Drow.Item("CatgID") = ""
                Drow.Item("CategoryName") = ""
                Drow.Item("ShiftID") = ""
                Drow.Item("ShiftName") = ""
                Drow.Item("DivID") = ""
                Drow.Item("DesgID") = ""
                Drow.Item("DesgName") = ""
                Drow.Item("CardNo") = ""
                Drow.Item("EmpName") = ""
                Drow.Item("Sex") = 0
                Drow.Item("Add1") = ""
                Drow.Item("Add2") = ""
                Drow.Item("City") = ""
                Drow.Item("Zip") = ""
                Drow.Item("Exprn") = 0
                Drow.Item("PhoneNo1") = ""
                Drow.Item("PhoneNo2") = ""
                Drow.Item("PhoneNo3") = ""
                Drow.Item("Fhname") = ""
                Drow.Item("Qual1") = ""
                Drow.Item("recEnable") = 1
                Drow.Item("recDirty") = 1
                Drow.Item("recUser") = ""
                Drow.Item("Divison") = ""
                Drow.Item("ImgName") = ""
                Drow.Item("Comp_name") = ""

                Drow.Item("UserId") = ""
                Drow.Item("UserLogin") = Replace(Space(50), " ", ";")
                EmployeeTable.Rows.Add(Drow)
            Else
                'strEmpType = EmployeeTable.Rows(0).Item("ContactType")
            End If
            FrontObject.FillDropDown(CboSex, "Male~0|Female~1")
            FrontObject.FillDropDown(cboPF, "Not Applicable~0|Applicable for PF Only~1|Applicable for PF/VPF~2")
            FrontObject.FillDropDown(cboEmp, "Employee's Contribution in PF/Pension~0|Employee's Contribution in PF only~1")
            LoadCategory()
            LoadLeaves()
            GetUserRights()
        End Sub
#End Region

#Region "Load Category,Leaves"
        Public Sub LoadCategory()
            Dim intLoop As Integer
            Dim strQry As String

            strQry = " Select pGenRowID As CategoryID, MainDescr as Category " & _
                "   From GenMst Where GenID = '440' And recEnable = 1 " & _
                "             UNION           " & _
                " Select '' As CategoryID, '[Not Selected]' As Category " & _
                " Order By Category "
            Dataset = CommonFxn.GetData(strQry)

            cboCategory.Items.Clear()
            For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                FrontObject.Add2DropDown(cboCategory, Dataset.Tables(0).Rows(intLoop).Item(1), Dataset.Tables(0).Rows(intLoop).Item(0))
            Next
        End Sub

        Public Sub LoadLeaves()
            Dim intLoop As Integer
            Dim strQry As String

            strQry = " Select pGenRowID As LeaveID, MainDescr as Leave " & _
                "   From GenMst Where GenId = '435' And recEnable = 1 " & _
                "             UNION           " & _
                " Select '' As LeaveID, '[Not Selected]' As Leave " & _
                " Order By Leave "
            Dataset = CommonFxn.GetData(strQry)

            cboLeave.Items.Clear()
            For intLoop = 0 To Dataset.Tables(0).Rows.Count - 1
                FrontObject.Add2DropDown(cboLeave, Dataset.Tables(0).Rows(intLoop).Item(1), Dataset.Tables(0).Rows(intLoop).Item(0))
            Next
        End Sub
#End Region

#Region "Use of Ajax"
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetEarnings(ByVal strSalId As String) As String
            Dim strQry As String
            Dim dsTemp As DataSet
            Dim dtEarnings As DataTable
            Dim strTotal As String
            Dim intCount As Integer
            strTotal = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")

            strQry = " Select pRowID,SalPosition,ISNULL(Fld_Name,'')Fld_Name,ISNULL(Head_Name,'')Head_Name " & _
                    " From GenSalaryHead " & _
                    " Where GenSalaryID='" & strSalId & "' and Fld_Name like 'E%' "

            dsTemp = CommonFxn.GetData(strQry)
            dtEarnings = dsTemp.Tables(0)

            If dsTemp.Tables(0).Rows.Count < 1 Then
                strTotal = "0|0|0|0"
            Else
                For intCount = 0 To dtEarnings.Rows.Count - 1
                    strTotal = strTotal & dtEarnings.Rows(intCount).Item("pRowID") & "|" & dtEarnings.Rows(intCount).Item("SalPosition") & "|" & dtEarnings.Rows(intCount).Item("Fld_Name") & "|" & dtEarnings.Rows(intCount).Item("Head_Name") & "~"
                Next

            End If
            Return strTotal
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetDeductions(ByVal strSalId As String) As String
            Dim strQry As String
            Dim dsTemp As DataSet
            Dim dtDeductions As DataTable
            Dim strTotal As String
            Dim intCount As Integer
            strTotal = ""

            CommonFxn = HttpContext.Current.Session("CommonFxn")

            strQry = " Select pRowID,SalPosition,ISNULL(Fld_Name,'')Fld_Name,ISNULL(Head_Name,'')Head_Name " & _
                    " From GenSalaryHead " & _
                    " Where GenSalaryID='" & strSalId & "' and Fld_Name like 'D%' "
            dsTemp = CommonFxn.GetData(strQry)
            dtDeductions = dsTemp.Tables(0)

            If dsTemp.Tables(0).Rows.Count < 1 Then
                strTotal = "0|0|0|0"
            Else
                For intCount = 0 To dtDeductions.Rows.Count - 1
                    strTotal = strTotal & dtDeductions.Rows(intCount).Item("pRowID") & "|" & dtDeductions.Rows(intCount).Item("SalPosition") & "|" & dtDeductions.Rows(intCount).Item("Fld_Name") & "|" & dtDeductions.Rows(intCount).Item("Head_Name") & "~"
                Next
            End If
            Return strTotal
        End Function
        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function GetTotalLeaves(ByVal strLeaveId As String) As String
            Dim strQry As String
            Dim strTotalLeave As String
            Dim i As Integer
            Dim dsTemp As DataSet
            i = 0
            CommonFxn = HttpContext.Current.Session("CommonFxn")

            strQry = " Select pRowID,ISNULL(LName1,'')LName1,ISNULL(LName2,'')LName2, " & _
                     " ISNULL(LName3,'')LName3,ISNULL(LName4,'')LName4,ISNULL(LName5,'')LName5 " & _
                     " From GenLeave " & _
                     " Where GenRowID = '" & strLeaveId & "' "

            dsTemp = CommonFxn.GetData(strQry)

            If dsTemp.Tables(0).Rows.Count < 1 Then
                strTotalLeave = "0|0|0|0|0"
            Else
                'If dtLeave.Rows.Count > 0 Then
                '    If dtLeave.Rows(0).Item("LeavepRowID") <> strLeaveId Then
                '        i = 1
                '    Else
                '        i = 0
                '    End If
                'End If
                'strTotalLeave = dsTemp.Tables(0).Rows(0).Item("LName1") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPYear1"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPMonth1"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LType1"), "0.###") & "~" & _
                '                dsTemp.Tables(0).Rows(0).Item("LName2") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPYear2"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPMonth2"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LType2"), "0.###") & "~" & _
                '                dsTemp.Tables(0).Rows(0).Item("LName3") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPYear3"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPMonth3"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LType3"), "0.###") & "~" & _
                '                dsTemp.Tables(0).Rows(0).Item("LName4") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPYear4"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPMonth4"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LType4"), "0.###") & "~" & _
                '                dsTemp.Tables(0).Rows(0).Item("LName5") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPYear5"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LPMonth5"), "0.###") & "|" & Format(dsTemp.Tables(0).Rows(0).Item("LType5"), "0.###")
                strTotalLeave = dsTemp.Tables(0).Rows(0).Item("pRowID") & "|" & _
                                dsTemp.Tables(0).Rows(0).Item("LName1") & "|" & _
                                dsTemp.Tables(0).Rows(0).Item("LName2") & "|" & _
                                dsTemp.Tables(0).Rows(0).Item("LName3") & "|" & _
                                dsTemp.Tables(0).Rows(0).Item("LName4") & "|" & _
                                dsTemp.Tables(0).Rows(0).Item("LName5")
                End If
                Return strTotalLeave
        End Function
#End Region

#Region "SaveData"
        Private Sub BtnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles BtnUpdate.ServerClick
            Dim strQry, strProwNo, strlocation, strNewDtlRowID, strOldDtlRowID As String

            Dim strFile, strFileName, xtr() As String
            Dim blnImageDirty As Boolean
            Dim blnPerksDtlDirty, blnFamilyDtlDirty, blnErSalaryDirty, blnDeSalaryDirty, blnLeaveDirty As Boolean


            ' -- Get File Name -----------------------------------
            strFile = EmpImg.PostedFile.FileName
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))
            If Trim(strFileName) = "" Then
                blnImageDirty = False
            Else : blnImageDirty = True
            End If

            GetFormValuesToDataTables()
            '--Get Data for EmpPerks-------------
            blnPerksDtlDirty = GetEntitlemetPerksDetails()
            '--Get Data for EmpRelation-------------
            blnFamilyDtlDirty = GetFamilyDetails()
            '--Get Data for Earnings for EmpSalary
            blnErSalaryDirty = GetEarningDetails()
            '--Get Data for Deductions for EmpSalary
            GetDeductionDetails()
            '--Get Data For EmpLeave
            blnLeaveDirty = GetLeaveDetail()
            '----------------------

            strlocation = CommonFxn.ApplicationValues.Item("Location")
            If Trim(EmployeeTable.Rows(0).Item("CardNo")) <> "" Then
                strQry = "Select EmpName +' ('+ EmpNo +')' as EmpName " & _
                        " From EmpMst " & _
                        " Where CardNo = '" & Replace(Trim(EmployeeTable.Rows(0).Item("CardNo")), "'", "''") & "' And pRowID <> '" & strpRowID & "' "
                Dataset = CommonFxn.GetData(strQry)
                If Dataset.Tables(0).Rows.Count > 0 Then
                    ErrorCode2Msg("Card number is already alloted to " & Dataset.Tables(0).Rows(0).Item("EmpName"))
                    Exit Sub
                End If
            End If

            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            If BlnHdrDirty Or intMode = 1 Then
                If strpRowID = "" Then
                    strQry = "Select ISNULL(Max(pRowID),'') as pRowID,ISNULL(Max(EmpNo),'') as EmpNo  " & _
                            " From EmpMSt Where LocID = '" & strlocation & "'"
                    Dataset = CommonFxn.GetData(strQry)
                    strpRowID = strlocation & Format(Val(Mid(Dataset.Tables(0).Rows(0).Item("pRowID"), 4)) + 1, "0000000")

                    'strQry = "Select ISNULL(Max(Convert(int,EmpNo)),0) as EmpNo from EmpMst"
                    'Dataset = CommonFxn.GetData(strQry)
                    strProwNo = strlocation & Format(Val(Mid(Dataset.Tables(0).Rows(0).Item("EmpNo"), 4)) + 1, "")

                    strQry = " Insert into Empmst(pRowID, LocID, EmpNo, tinPF, tinESIApplicable, tinEmpContri, tinPayMode, " & _
                         " tinIncomeTaxable, tinOtApplicable, OtApplicableValue, BAccount, LeavesID, tinWorkCatg, PANo, InsPolicy, " & _
                         " DeptID, DispensaryID, CompID, CatgID, ShiftID, DivID, DesgID, CardNo, EmpName, Sex, Add1, " & _
                         " Add2, City, Zip, PhoneNo1, PhoneNo2, PhoneNo3, DoPF, DoEPS, DoFirst, " & _
                         " DoFPS, ESINo, PfEsiNo, percentVPF, FhName, Qual1, DOConf, " & _
                         " DOBirth, DoJoin, DoLvng, Exprn, recEnable, recDirty, recuser ) " & _
                         " Values ('" & strpRowID & "','" & strlocation & "','" & strProwNo & "','" & EmployeeTable.Rows(0).Item("tinPF") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("tinESIApplicable") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("tinEmpContri") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("tinPayMode") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("tinIncomeTaxable") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("tinOtApplicable") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("OtApplicableValue") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("BAccount") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("LeavesID") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("tinWorkCatg") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("PANo") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("InsPolicy") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("DeptID") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("DispensaryID") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("CompID") & "', " & _
                         "'" & EmployeeTable.Rows(0).Item("CatgID") & "', " & _
                         "'" & EmployeeTable.Rows(0).Item("ShiftID") & "', " & _
                         "'" & EmployeeTable.Rows(0).Item("DivID") & "', " & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("DesgID"), "'", "''") & "', " & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("CardNo"), "'", "''") & "', " & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("EmpName"), "'", "''") & "'," & _
                         " " & EmployeeTable.Rows(0).Item("Sex") & "," & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("Add1"), "'", "''") & "'," & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("Add2"), "'", "''") & "'," & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("City"), "'", "''") & "'," & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("Zip"), "'", "''") & "'," & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("PhoneNo1"), "'", "''") & "'," & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("PhoneNo2"), "'", "''") & "'," & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("PhoneNo3"), "'", "''") & "'," & _
                         "" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoPF"), intDtFormat), intDtFormat) & " , " & _
                         "" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoEPS"), intDtFormat), intDtFormat) & " , " & _
                         "" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoFirst"), intDtFormat), intDtFormat) & " , " & _
                         "" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoFPS"), intDtFormat), intDtFormat) & " , " & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("ESINo"), "'", "''") & "'," & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("PfEsiNo"), "'", "''") & "'," & _
                         "'" & EmployeeTable.Rows(0).Item("percentVPF") & "'," & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("FhName"), "'", "''") & "'," & _
                         "'" & Replace(EmployeeTable.Rows(0).Item("Qual1"), "'", "''") & "'," & _
                         "" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoConf"), intDtFormat), intDtFormat) & " , " & _
                         "" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoBirth"), intDtFormat), intDtFormat) & " , " & _
                         "" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoJoin"), intDtFormat), intDtFormat) & " , " & _
                         "" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoLvng"), intDtFormat), intDtFormat) & " , " & _
                         "" & EmployeeTable.Rows(0).Item("Exprn") & ",1,1,'" & CommonFxn.User.ID & "')"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "Employee Master") < 0 Then
                        strpRowID = ""
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not insert Employee details")
                        Exit Sub
                    End If
                Else
                    strOldDtlRowID = EmployeeTable.Rows(0).Item("prowid")
                    strQry = "Update Empmst Set EmpName= '" & Replace(EmployeeTable.Rows(0).Item("EmpName"), "'", "''") & "'," & _
                        " CardNo='" & Replace(EmployeeTable.Rows(0).Item("CardNo"), "'", "''") & "'," & _
                        " DesgID='" & Replace(EmployeeTable.Rows(0).Item("DesgID"), "'", "''") & "'," & _
                        " DispensaryID='" & Replace(EmployeeTable.Rows(0).Item("DispensaryID"), "'", "''") & "'," & _
                        " Sex = " & EmployeeTable.Rows(0).Item("Sex") & "," & _
                        " tinPF = " & EmployeeTable.Rows(0).Item("tinPF") & "," & _
                        " tinESIApplicable = " & EmployeeTable.Rows(0).Item("tinESIApplicable") & "," & _
                        " tinEmpContri = " & EmployeeTable.Rows(0).Item("tinEmpContri") & "," & _
                        " tinPayMode = " & EmployeeTable.Rows(0).Item("tinPayMode") & "," & _
                        " tinIncomeTaxable = " & EmployeeTable.Rows(0).Item("tinIncomeTaxable") & "," & _
                        " tinOtApplicable = " & EmployeeTable.Rows(0).Item("tinOtApplicable") & "," & _
                        " OtApplicableValue = " & EmployeeTable.Rows(0).Item("OtApplicableValue") & "," & _
                        " BAccount = '" & EmployeeTable.Rows(0).Item("BAccount") & "'," & _
                        " LeavesID = '" & EmployeeTable.Rows(0).Item("LeavesID") & "'," & _
                        " tinWorkCatg = " & EmployeeTable.Rows(0).Item("tinWorkCatg") & "," & _
                        " PANo = '" & EmployeeTable.Rows(0).Item("PANo") & "'," & _
                        " InsPolicy = '" & EmployeeTable.Rows(0).Item("InsPolicy") & "'," & _
                        " DeptID='" & EmployeeTable.Rows(0).Item("DeptID") & "',CatgID='" & EmployeeTable.Rows(0).Item("CatgID") & "'," & _
                        " DivID='" & EmployeeTable.Rows(0).Item("DivID") & "',ShiftID='" & EmployeeTable.Rows(0).Item("ShiftID") & "'," & _
                        " DoPF= " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoPF"), intDtFormat), intDtFormat) & "," & _
                        " DoEPS=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoEPS"), intDtFormat), intDtFormat) & "," & _
                        " DoFirst=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoFirst"), intDtFormat), intDtFormat) & "," & _
                        " DoFPS=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoFPS"), intDtFormat), intDtFormat) & "," & _
                        " DoJoin= " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoJoin"), intDtFormat), intDtFormat) & "," & _
                        " DOConf=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoConf"), intDtFormat), intDtFormat) & "," & _
                        " DoBirth=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoBirth"), intDtFormat), intDtFormat) & "," & _
                        " DoLvng=" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(EmployeeTable.Rows(0).Item("DoLvng"), intDtFormat), intDtFormat) & "," & _
                        " FHName='" & Replace(EmployeeTable.Rows(0).Item("FHname"), "'", "''") & "'," & _
                        " ESINo='" & Replace(EmployeeTable.Rows(0).Item("ESINo"), "'", "''") & "'," & _
                        " PfEsiNo='" & Replace(EmployeeTable.Rows(0).Item("PfEsiNo"), "'", "''") & "'," & _
                        " percentVPF = " & EmployeeTable.Rows(0).Item("percentVPF") & "," & _
                        " Qual1='" & Replace(EmployeeTable.Rows(0).Item("Qual1"), "'", "''") & "'," & _
                        " Exprn= " & Replace(EmployeeTable.Rows(0).Item("Exprn"), "'", "''") & "," & _
                        " Add1='" & Replace(EmployeeTable.Rows(0).Item("Add1"), "'", "''") & "'," & _
                        " Add2='" & Replace(EmployeeTable.Rows(0).Item("Add2"), "'", "''") & "'," & _
                        " City='" & Replace(EmployeeTable.Rows(0).Item("City"), "'", "''") & "'," & _
                        " Zip='" & Replace(EmployeeTable.Rows(0).Item("Zip"), "'", "''") & "'," & _
                        " PhoneNo1='" & Replace(EmployeeTable.Rows(0).Item("PhoneNo1"), "'", "''") & "'," & _
                        " PhoneNo2='" & Replace(EmployeeTable.Rows(0).Item("PhoneNo2"), "'", "''") & "'," & _
                        " PhoneNo3= '" & Replace(EmployeeTable.Rows(0).Item("PhoneNo3"), "'", "''") & "'," & _
                        " recUser= '" & CommonFxn.User.ID & "', recDt=getDate(),  " & _
                        " recDirty= 1 ," & _
                        " recEnable= " & EmployeeTable.Rows(0).Item("recEnable") & "  where pRowID='" & strpRowID & "'"
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "Employee Master") < 0 Then
                        CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                        ErrorCode2Msg("Could not update Employee details")
                        Exit Sub
                    End If
                End If
            End If

            '-------------------------For EmpPerk Saving--------------------
            Dim i As Int16
            Dim strDtlProwID As String
            If blnPerksDtlDirty Then
                For i = 0 To dtPerks.Rows.Count - 1
                    If Trim(dtPerks.Rows(i).Item("EmpHdrID")) <> strpRowID Then
                        strDtlProwID = CommonFxn.GenerateNewID("EmpPerks")
                        strQry = " Insert into EmpPerks (pRowID, LocID, EmpHdrID, PerkID, Ammount, " & _
                             " Calculate, Period, recEnable, recDirty, recUser, recDt)" & _
                             " Values('" & Trim(strDtlProwID) & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                             " '" & Trim(strpRowID) & "' ,'" & Trim(dtPerks.Rows(i).Item("PerkID")) & "', " & _
                             " " & Val(dtPerks.Rows(i).Item("Ammount")) & "," & Val(dtPerks.Rows(i).Item("Calculate")) & ", " & _
                             " '" & Val(dtPerks.Rows(i).Item("Period")) & "', " & _
                             " 1,1,'" & CommonFxn.User.ID & "',getDate() " & _
                             "       ) "
                        If CommonFxn.ExecuteQuery(strQry, strDtlProwID, "Perks Detail Insterted", "EmpPerks") < 0 Then
                            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                            ErrorCode2Msg("Could not Insert Perks Detail Note")
                            'strpRowID = ""
                        End If
                    Else
                        strQry = " Update EmpPerks set Ammount =" & Val(dtPerks.Rows(i).Item("Ammount")) & " ," & _
                                 " Calculate=" & Val(dtPerks.Rows(i).Item("Calculate")) & ", " & _
                                 " Period = " & Val(dtPerks.Rows(i).Item("Period")) & "," & _
                                 " recDt=getDate(),recUser= '" & CommonFxn.User.ID & "' " & _
                                 " where PerkID='" & Trim(dtPerks.Rows(i).Item("PerkID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry, Trim(dtPerks.Rows(i).Item("PerkID")), "Perks Detail Updated", "EmpPerks") < 0 Then
                            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                            ErrorCode2Msg("Could not Update EmpPerks Note")
                        End If
                    End If
                Next
            End If
            '------------------------------------------------------------------

            '-------------------------For EmpRelation Saving--------------------
            Dim icount As Int16
            Dim strfDtlProwID As String
            If blnFamilyDtlDirty Then
                For icount = 0 To dtFamilyDtl.Rows.Count - 1
                    If Trim(dtFamilyDtl.Rows(icount).Item("pRowID")) = "" Then
                        strfDtlProwID = CommonFxn.GenerateNewID("EmpRelation")
                        strQry = " Insert into EmpRelation (pRowID, LocID, EmpHdrID, Relation, Name, DoB, Sex, nominee, " & _
                             " recEnable, recDirty, recUser, recDt)" & _
                             " Values('" & Trim(strfDtlProwID) & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                             " '" & Trim(strpRowID) & "' ,'" & Trim(dtFamilyDtl.Rows(icount).Item("Relation")) & "', " & _
                             " '" & Trim(dtFamilyDtl.Rows(icount).Item("Name")) & "', " & _
                             "" & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtFamilyDtl.Rows(icount).Item("DoB"), intDtFormat), intDtFormat) & " , " & _
                             " '" & Val(dtFamilyDtl.Rows(icount).Item("Sex")) & "','" & Val(dtFamilyDtl.Rows(icount).Item("nominee")) & "', " & _
                             " 1,1,'" & CommonFxn.User.ID & "',getDate() " & _
                             "       ) "
                        If CommonFxn.ExecuteQuery(strQry, strfDtlProwID, "Family Detail Insterted", "EmpRelation") < 0 Then
                            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                            ErrorCode2Msg("Could not Insert Family Detail ")
                            'strpRowID = ""
                        End If
                    ElseIf dtFamilyDtl.Rows(icount).Item("RemoveFlag") <> "1" Then
                        strQry = " Update EmpRelation set Relation ='" & Trim(dtFamilyDtl.Rows(icount).Item("Relation")) & "' ," & _
                                 " Name='" & Trim(dtFamilyDtl.Rows(icount).Item("Name")) & "', " & _
                                 " DoB = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtFamilyDtl.Rows(icount).Item("DoB"), intDtFormat), intDtFormat) & "," & _
                                 " Sex = '" & Val(dtFamilyDtl.Rows(icount).Item("Sex")) & "'," & _
                                 " nominee = '" & Val(dtFamilyDtl.Rows(icount).Item("nominee")) & "'," & _
                                 " recDt=getDate(),recUser= '" & CommonFxn.User.ID & "' " & _
                                 " where pRowID='" & Trim(dtFamilyDtl.Rows(icount).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry, Trim(dtFamilyDtl.Rows(icount).Item("pRowID")), "Family Detail Updated", "EmpRelation") < 0 Then
                            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                            ErrorCode2Msg("Could not Update EmpPerks Note")
                        End If
                    Else
                        strQry = " Delete From EmpRelation " & _
                                " where pRowID='" & Trim(dtFamilyDtl.Rows(icount).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry, Trim(dtFamilyDtl.Rows(icount).Item("pRowID")), "Family Detail Deleted", "EmpRelation") < 0 Then
                            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                            ErrorCode2Msg("Could not Delete EmpPerks Note")
                        End If
                    End If
                Next
            End If
            '------------------------------------------------------------------

            '-------------------------For EmpSalary Saving--------------------
            'Dim icount As Int16
            Dim strErSalaryProwID As String
            If blnErSalaryDirty Then
                For icount = 0 To dtSalary.Rows.Count - 1
                    If Trim(dtSalary.Rows(icount).Item("pRowID")) = "" Then
                        strErSalaryProwID = CommonFxn.GenerateNewID("EmpSalary")
                        strQry = " Insert into EmpSalary (pRowID, LocID, EmpHdrID, SalpRowID, Ammount, " & _
                             " SalPosition,Fld_Name,recEnable, recDirty, recUser, recDt)" & _
                             " Values('" & Trim(strErSalaryProwID) & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                             " '" & Trim(strpRowID) & "' ,'" & Trim(dtSalary.Rows(icount).Item("SalpRowID")) & "', " & _
                             " '" & Trim(dtSalary.Rows(icount).Item("Ammount")) & "', " & _
                             " '" & Trim(dtSalary.Rows(icount).Item("SalPosition")) & "', " & _
                             " '" & Trim(dtSalary.Rows(icount).Item("Fld_Name")) & "', " & _
                             " 1,1,'" & CommonFxn.User.ID & "',getDate() " & _
                             "       ) "
                        If CommonFxn.ExecuteQuery(strQry, strErSalaryProwID, "Salary Details Insterted", "EmpSalary") < 0 Then
                            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                            ErrorCode2Msg("Could not Insert Salary Detail ")
                            'strpRowID = ""
                        End If
                    Else
                        strQry = " Update EmpSalary set Ammount ='" & Trim(dtSalary.Rows(icount).Item("Ammount")) & "' ," & _
                                 " recDt=getDate(),recUser= '" & CommonFxn.User.ID & "' " & _
                                 " where pRowID='" & Trim(dtSalary.Rows(icount).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry, Trim(dtSalary.Rows(icount).Item("pRowID")), "Salary Detail Updated", "EmpSalary") < 0 Then
                            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                            ErrorCode2Msg("Could not Update EmpSalary ")
                        End If
                    End If
                Next
            End If
            '------------------------------------------------------------------

            '-------------------------For EmpLeave Saving--------------------
            'Dim icount As Int16
            Dim strLeavepRowID As String
            If blnLeaveDirty Then
                For icount = 0 To dtLeave.Rows.Count - 1
                    If Trim(dtLeave.Rows(icount).Item("pRowID")) = "" Then
                        strLeavepRowID = CommonFxn.GenerateNewID("EmpLeave")
                        strQry = " Insert into EmpLeave (pRowID, LocID, EmpHdrID, LeavepRowID, CF, " & _
                             " YTD,recEnable, recDirty, recUser, recDt)" & _
                             " Values('" & Trim(strLeavepRowID) & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                             " '" & Trim(strpRowID) & "' ,'" & Trim(dtLeave.Rows(icount).Item("LeavepRowID")) & "', " & _
                             " '" & Trim(dtLeave.Rows(icount).Item("CF")) & "', " & _
                             " '" & Trim(dtLeave.Rows(icount).Item("YTD")) & "', " & _
                             " 1,1,'" & CommonFxn.User.ID & "',getDate() " & _
                             "       ) "
                        If CommonFxn.ExecuteQuery(strQry, strLeavepRowID, "Leave Details Insterted", "EmpLeave") < 0 Then
                            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                            ErrorCode2Msg("Could not Insert Leave Detail ")
                            'strpRowID = ""
                        End If
                    Else
                        strQry = " Update EmpLeave set CF ='" & Trim(dtLeave.Rows(icount).Item("CF")) & "' ," & _
                                 " YTD ='" & Trim(dtLeave.Rows(icount).Item("YTD")) & "' ," & _
                                 " recDt=getDate(),recUser= '" & CommonFxn.User.ID & "' " & _
                                 " where pRowID='" & Trim(dtLeave.Rows(icount).Item("pRowID")) & "' "
                        If CommonFxn.ExecuteQuery(strQry, Trim(dtLeave.Rows(icount).Item("pRowID")), "Leave Detail Updated", "EmpLeave") < 0 Then
                            CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                            ErrorCode2Msg("Could not Update EmpLeave ")
                        End If
                    End If
                Next
            End If
            '------------------------------------------------------------------

            If blnImageDirty And Trim(strpRowID) <> "" Then
                UpLoadImage()
            End If


            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ErrorCode2Msg("")
            intAction = 1
            ' Reload Employee data & mode
            FillEmpLoyeeDtl()
            GetUserRights()
        End Sub

        Private Function UpLoadImage() As Boolean
            Dim strFile, strFileName, xtr(), strQry, strFileExtn As String


            ' -- Get File Name -----------------------------------
            strFile = EmpImg.PostedFile.FileName
            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then Return True

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            ' ----------------------------------------------------
            If Not IO.Directory.Exists(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "UserProfile") Then
                IO.Directory.CreateDirectory(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "UserProfile")
            End If

            ' -- Upload File -------------------------------------
            strFileName = strpRowID & "." & strFileExtn
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "UserProfile\" & Trim(strFileName)
            On Error GoTo errFlg
            EmpImg.PostedFile.SaveAs(strFile)
            On Error GoTo 0
            ' ----------------------------------------------------

            ' -- Save File Name ----------------------------------
            strQry = " Update EmpMst Set EmpImg = '" & Replace(Trim(strFileName), "'", "''") & "', " & _
                " recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                " Where pRowID = '" & strpRowID & "' "
            If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation of Image", "UserProfile") < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not update Image!")
                Exit Function
            End If
            ' ----------------------------------------------------

            Return True
            Exit Function
errFlg:
            Return False
        End Function

#End Region

#Region "GetData"
        Private Function GetFamilyDetails() As Boolean
            Dim drFamilyDetail(), drFDtlNew As DataRow
            Dim arrFDtl(), arrRowFDtl() As String
            Dim intCount As Integer

            If Trim(Request("hdfamily")) = "" Then Return False
            arrRowFDtl = Split(Trim(Request("hdfamily")), "~")
            If IsNothing(arrRowFDtl) Then Return False

            For intCount = 0 To arrRowFDtl.Length - 1
                arrFDtl = Split(arrRowFDtl(intCount), "|")
                If Trim(arrFDtl(0)) = "" Or Trim(arrFDtl(1)) = "" Then Exit For
                If arrFDtl.Length < 7 Then ReDim Preserve arrRowFDtl(6)
                drFamilyDetail = dtFamilyDtl.Select("pRowID='" & Trim(arrFDtl(5)) & "'")

                If drFamilyDetail.Length = 0 Then
                    drFDtlNew = dtFamilyDtl.NewRow()
                    drFDtlNew.Item("pRowID") = ""
                    drFDtlNew.Item("Relation") = arrFDtl(0)
                    drFDtlNew.Item("Name") = arrFDtl(1)
                    drFDtlNew.Item("DoB") = CommonFxn.DateCheck.GetNearestDate(arrFDtl(2), intDtFormat)
                    drFDtlNew.Item("Sex") = Val(arrFDtl(3))
                    drFDtlNew.Item("nominee") = Val(arrFDtl(4))
                    drFDtlNew.Item("RemoveFlag") = Val(arrFDtl(6))
                    dtFamilyDtl.Rows.Add(drFDtlNew)
                    GetFamilyDetails = True
                Else
                    If drFamilyDetail(0).Item("Relation") <> Trim(arrFDtl(0)) _
                            Or drFamilyDetail(0).Item("Name") <> Trim(arrFDtl(1)) _
                            Or drFamilyDetail(0).Item("DoB") <> CommonFxn.DateCheck.GetNearestDate(arrFDtl(2), intDtFormat) _
                            Or drFamilyDetail(0).Item("Sex") <> Val(arrFDtl(3)) _
                            Or drFamilyDetail(0).Item("nominee") <> Val(arrFDtl(4)) _
                            Or drFamilyDetail(0).Item("RemoveFlag") <> Val(arrFDtl(6)) Then
                        drFamilyDetail(0).Item("Relation") = arrFDtl(0)
                        drFamilyDetail(0).Item("Name") = arrFDtl(1)
                        drFamilyDetail(0).Item("DoB") = arrFDtl(2)
                        drFamilyDetail(0).Item("Sex") = Val(arrFDtl(3))
                        drFamilyDetail(0).Item("nominee") = Val(arrFDtl(4))
                        drFamilyDetail(0).Item("RemoveFlag") = Val(arrFDtl(6))
                        ' dtFamilyDtl.Rows.Add(drFamilyDetail)
                        GetFamilyDetails = True
                    End If
                End If
            Next
        End Function
        Private Function GetEntitlemetPerksDetails() As Boolean
            Dim drPerksDetail(), drPerksNew As DataRow
            Dim arrPerks(), arrRowPerks() As String
            Dim intCount As Integer

            If Trim(Request("HdSave")) = "" Then Return False
            arrRowPerks = Split(Trim(Request("HdSave")), "~")
            If IsNothing(arrRowPerks) Then Return False

            For intCount = 0 To arrRowPerks.Length - 1
                arrPerks = Split(arrRowPerks(intCount), "|")
                If arrPerks.Length < 10 Then ReDim Preserve arrRowPerks(9)
                drPerksDetail = dtPerks.Select("PerkID='" & Trim(arrPerks(0)) & "'")

                If drPerksDetail.Length = 0 Then
                    drPerksNew = dtPerks.NewRow()
                    drPerksNew.Item("PerkID") = arrPerks(0)
                    drPerksNew.Item("EmpHdrID") = arrPerks(1)
                    drPerksNew.Item("Ammount") = Val(arrPerks(2))
                    drPerksNew.Item("Calculate") = Val(arrPerks(3))
                    drPerksNew.Item("Period") = Val(arrPerks(4))
                    dtPerks.Rows.Add(drPerksNew)
                    GetEntitlemetPerksDetails = True
                Else
                    If drPerksDetail(0).Item("PerkID") <> arrPerks(0) _
                            Or drPerksDetail(0).Item("Ammount") <> Val(arrPerks(1)) _
                            Or drPerksDetail(0).Item("Calculate") <> Val(arrPerks(2)) _
                            Or drPerksDetail(0).Item("Period") <> Val(arrPerks(3)) Then
                        drPerksDetail(0).Item("PerkID") = arrPerks(0)
                        drPerksDetail(0).Item("EmpHdrID") = arrPerks(1)
                        drPerksDetail(0).Item("Ammount") = Val(arrPerks(2))
                        drPerksDetail(0).Item("Calculate") = Trim(arrPerks(3))
                        drPerksDetail(0).Item("Period") = Val(arrPerks(4))
                        GetEntitlemetPerksDetails = True
                    End If
                End If
            Next
        End Function
        Private Function GetEarningDetails() As Boolean
            Dim drEarningDetail(), drEarningsNew As DataRow
            Dim arrEarnings(), arrRowEarnings() As String
            Dim intCount As Integer

            If Trim(Request("hdErSal")) = "" Then Return False
            arrRowEarnings = Split(Trim(Request("hdErSal")), "~")
            If IsNothing(arrRowEarnings) Then Return False

            For intCount = 0 To arrRowEarnings.Length - 1
                arrEarnings = Split(arrRowEarnings(intCount), "|")
                'If arrEarnings.Length < 10 Then ReDim Preserve arrRowEarnings(9)
                drEarningDetail = dtSalary.Select("pRowID='" & Trim(arrEarnings(5)) & "'")

                If drEarningDetail.Length = 0 Or arrEarnings(5) = "" Then
                    drEarningsNew = dtSalary.NewRow()
                    drEarningsNew.Item("pRowID") = ""
                    drEarningsNew.Item("EmpHdrID") = EmployeeTable.Rows(0).Item("pRowID")
                    drEarningsNew.Item("SalpRowID") = arrEarnings(0)
                    drEarningsNew.Item("SalPosition") = arrEarnings(3)
                    drEarningsNew.Item("Fld_Name") = arrEarnings(4)
                    drEarningsNew.Item("Ammount") = Val(arrEarnings(2))
                    dtSalary.Rows.Add(drEarningsNew)
                    GetEarningDetails = True
                Else
                    If drEarningDetail(0).Item("SalpRowID") <> arrEarnings(0) _
                            Or drEarningDetail(0).Item("Ammount") <> Val(arrEarnings(2)) Then
                        drEarningDetail(0).Item("SalpRowID") = arrEarnings(0)
                        drEarningDetail(0).Item("Ammount") = Val(arrEarnings(2))
                        GetEarningDetails = True
                    End If
                End If
            Next
        End Function
        Private Sub GetDeductionDetails()
            Dim drDeductionDetail(), drDeductionsNew As DataRow
            Dim arrDeductions(), arrRowDeductions() As String
            Dim intCount As Integer

            'If Trim(Request("hdDeSal")) = "" Then Return False
            arrRowDeductions = Split(Trim(Request("hdDeSal")), "~")
            'If IsNothing(arrRowDeductions) Then Return False

            For intCount = 0 To arrRowDeductions.Length - 1
                arrDeductions = Split(arrRowDeductions(intCount), "|")
                'If arrDeductions.Length < 10 Then ReDim Preserve arrRowDeductions(9)
                drDeductionDetail = dtSalary.Select("pRowID='" & Trim(arrDeductions(5)) & "'")

                If drDeductionDetail.Length = 0 Or arrDeductions(5) = "" Then
                    drDeductionsNew = dtSalary.NewRow()
                    drDeductionsNew.Item("pRowID") = ""
                    drDeductionsNew.Item("EmpHdrID") = EmployeeTable.Rows(0).Item("pRowID")
                    drDeductionsNew.Item("SalpRowID") = arrDeductions(0)
                    drDeductionsNew.Item("SalPosition") = arrDeductions(3)
                    drDeductionsNew.Item("Fld_Name") = arrDeductions(4)
                    drDeductionsNew.Item("Ammount") = Val(arrDeductions(2))
                    dtSalary.Rows.Add(drDeductionsNew)
                    'GetDeductionDetails = True
                Else
                    If drDeductionDetail(0).Item("SalpRowID") <> arrDeductions(0) _
                            Or drDeductionDetail(0).Item("Ammount") <> Val(arrDeductions(2)) Then
                        drDeductionDetail(0).Item("SalpRowID") = arrDeductions(0)
                        drDeductionDetail(0).Item("Ammount") = Val(arrDeductions(2))
                        'GetDeductionDetails = True
                    End If
                End If
            Next
        End Sub
        Private Function GetLeaveDetail() As Boolean
            Dim drLeaveDetail(), drLeavesNew As DataRow
            Dim arrLeaves(), arrRowLeaves() As String
            Dim intCount As Integer

            If Trim(Request("hdLeave")) = "" Then Return False
            arrRowLeaves = Split(Trim(Request("hdLeave")), "~")
            If IsNothing(arrRowLeaves) Then Return False

            For intCount = 0 To arrRowLeaves.Length - 1
                arrLeaves = Split(arrRowLeaves(intCount), "|")
                drLeaveDetail = dtLeave.Select("pRowID='" & Trim(arrLeaves(4)) & "'")

                If drLeaveDetail.Length = 0 Or arrLeaves(4) = "" Then
                    drLeavesNew = dtLeave.NewRow()
                    drLeavesNew.Item("pRowID") = ""
                    drLeavesNew.Item("EmpHdrID") = EmployeeTable.Rows(0).Item("pRowID")
                    drLeavesNew.Item("LeavepRowID") = arrLeaves(0)
                    drLeavesNew.Item("CF") = arrLeaves(2)
                    drLeavesNew.Item("YTD") = arrLeaves(3)
                    dtLeave.Rows.Add(drLeavesNew)
                    GetLeaveDetail = True
                Else
                    If drLeaveDetail(0).Item("LeavepRowID") <> arrLeaves(0) _
                            Or drLeaveDetail(0).Item("CF") <> Val(arrLeaves(2)) _
                            Or drLeaveDetail(0).Item("YTD") <> Val(arrLeaves(3)) Then
                        drLeaveDetail(0).Item("LeavepRowID") = arrLeaves(0)
                        drLeaveDetail(0).Item("CF") = Val(arrLeaves(2))
                        drLeaveDetail(0).Item("YTD") = Val(arrLeaves(3))
                        GetLeaveDetail = True
                    End If
                End If
            Next
        End Function

        Private Sub GetFormValuesToDataTables()

            BlnHdrDirty = GetOneValuesToOneField("EmpName", Request("EmpName"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("CardNo", Request("CardNo"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("FHName", Request("txtFHName"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("ESINo", Trim(Request("txtEsiNo")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("PfEsiNo", Trim(Request("txtNo")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("percentVPF", Val(Request("txtVPF")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("Qual1", Request("Qual1"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("Sex", Val(Request("CboSex")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("tinPF", Val(Request("cboPF")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("tinESIApplicable", Val(Request("chkEsiApplicable")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("tinEmpContri", Val(Request("cboEmp")), BlnHdrDirty)

            BlnHdrDirty = GetOneValuesToOneField("tinPayMode", Val(Request("cboPayMode")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("tinIncomeTaxable", Val(Request("chkTaxable")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("tinOtApplicable", Val(Request("chkApplicable")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("OtApplicableValue", Val(Request("txtApplicable")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("BAccount", Request("txtBAccount"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("tinWorkCatg", Val(Request("cboWorkCatg")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("PANo", Request("txtPaNo"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("InsPolicy", Request("txtPolicy"), BlnHdrDirty)

            BlnHdrDirty = GetOneValuesToOneField("Exprn", Val(Request("Exprn")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("Add1", Trim(Request("Add1")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("Add2", Request("Add2"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("City", Request("City"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("Zip", Request("Zip"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("PhoneNo1", Request("PhoneNo1"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("PhoneNo2", Request("PhoneNo2"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("PhoneNo3", Request("PhoneNo3"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("DoPF", Request("DoPF"), BlnHdrDirty, "D")
            BlnHdrDirty = GetOneValuesToOneField("DoEPS", Request("DoEPS"), BlnHdrDirty, "D")
            BlnHdrDirty = GetOneValuesToOneField("DoFirst", Request("DoFirst"), BlnHdrDirty, "D")
            BlnHdrDirty = GetOneValuesToOneField("DoFPS", Request("DoFPS"), BlnHdrDirty, "D")
            BlnHdrDirty = GetOneValuesToOneField("DOConf", Request("DOConf"), BlnHdrDirty, "D")
            BlnHdrDirty = GetOneValuesToOneField("DoBirth", Request("DoBirth"), BlnHdrDirty, "D")
            BlnHdrDirty = GetOneValuesToOneField("DoJoin", Request("DoJoin"), BlnHdrDirty, "D")
            BlnHdrDirty = GetOneValuesToOneField("DoLvng", Request("DoLvng"), BlnHdrDirty, "D")

            BlnHdrDirty = GetOneValuesToOneField("CatgID", Trim(Request("cboCategory")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("ShiftID", Request("hdShiftID"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("LeavesID", Trim(Request("cboLeave")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("DeptID", Request("hdDepartmentID"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("DispensaryID", Trim(Request("hdDispensaryID")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("DesgID", Request("hdDesignationID"), BlnHdrDirty)

            BlnHdrDirty = GetOneValuesToOneField("CategoryName", Trim(Request("hdCatgName")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("ShiftName", Request("hdShiftName"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("LeavesName", Trim(Request("hdLeaves")), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("DeptName", Request("hdDepartment"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("DispensaryName", Request("hdDispensary"), BlnHdrDirty)
            BlnHdrDirty = GetOneValuesToOneField("DesgName", Request("hdDesignation"), BlnHdrDirty)
        End Sub

        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strobjVal As String
                strobjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(EmployeeTable.Rows(0).Item(strFieldName)) And strobjVal = "Null" Then
                    EmployeeTable.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(EmployeeTable.Rows(0).Item(strFieldName)) And strobjVal <> "Null" Then
                    EmployeeTable.Rows(0).Item(strFieldName) = strobjVal
                    Return True
                ElseIf Not IsDBNull(EmployeeTable.Rows(0).Item(strFieldName)) And strobjVal <> "Null" Then
                    If EmployeeTable.Rows(0).Item(strFieldName) <> strobjVal Then
                        EmployeeTable.Rows(0).Item(strFieldName) = strobjVal
                        Return True
                    End If
                End If
            Else
                If EmployeeTable.Rows(0).Item(strFieldName) <> strObjectValue Then
                    EmployeeTable.Rows(0).Item(strFieldName) = strObjectValue
                    GetOneValuesToOneField = True
                    Exit Function
                End If
            End If
            Return blnDirty
        End Function

        Private Sub ErrorCode2Msg(ByVal str0ErrMsg As String)
            lblErrorMsg.Text = Trim(str0ErrMsg)
            lblErrorMsg.Visible = Trim(str0ErrMsg) <> ""
        End Sub
#End Region
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            sbScript.Append("<style type='text/css'>.MultiListfamily { BEHAVIOR: url(Relation.htc) }	</style>" & vbNewLine)

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('EMPLOYEEDETAILS', EmployeeDetails, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class

End Namespace
