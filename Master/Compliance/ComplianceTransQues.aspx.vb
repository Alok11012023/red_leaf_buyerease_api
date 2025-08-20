Namespace BuyerEaseBH

    Partial Class ComplianceTransQues
        Inherits System.Web.UI.Page

        ' ---------------------------------------------------------
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon

        Public Dataset As New DataSet
        Public dtHdr, dtDtl, dtQues As DataTable
        Public strOptionID, strpRowID, strHdrID, strComHdrID, strSectionID, strHeading, strTitle, strAuditLog As String
        Public intOpenMode, intMode, intDtFormat, intSaveSuccess As Int16
        Public bUseRating As Boolean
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
            'Put user code to initialize the page here
            Ajax.Utility.RegisterTypeForAjax(GetType(ComplianceTransQues))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strHdrID = Trim(Request("HdrID"))
            strComHdrID = Trim(Request("ComHdrID"))
            strSectionID = Trim(Request("SectionID"))
            intMode = Request("Mode")

            If Not CommonFxn.CheckUserState(Request.RawUrl, Mid(strOptionID, 1, 6)) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("dateformat")) = 2, 2, 1)
            bUseRating = Val(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~72~07")) < 1

            If Trim(Request("hdSectionID")) <> "" Then strSectionID = Trim(Request("hdSectionID"))

            If Not LoadDataTables() Then Response.Redirect(CommonFxn.GErrorPage)
            ErrorCode2Msg()

            btnUpdate.Attributes.Add("onclick", "return CallSubmit()")

            Me.Title = strTitle

        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
        Private Function LoadDataTables() As Boolean
            Dim strQry As String

            ' -- Load Audit Header --------------------------------
            strQry = "Select ISNULL(ACHdr.pRowID,'') as pRowID, " & _
                " ISNULL(ACHdr.VendorID,'') as VendorID, ISNULL(Vendor.DisplayName,'') as VendorName, " & _
                " ISNULL(ACHdr.ComplianceID,'') as ComplianceID, ISNULL(cHdr.Descr,'') as ComplianceDescr, " & _
                " ISNULL(ACHdr.AuditorID,'') As AuditorID, ISNULL(Auditor.UserName,'') as AuditorName, " & _
                " ISNULL(ACHdr.LocationID,'') as LocationID, ISNULL(vAddr.DisplayName,'') as LocName, " & _
                " ISNULL(ACHdr.CustomerID,'') as CustomerID, ISNULL(Cust.DisplayName,'') as CustomerName, " & _
                " ACHdr.AuditDate, ISNULL(ACHdr.Status,0) as Status " & _
                " From AssoComplianceHeader ACHdr " & _
                " Inner Join AssoHeader Vendor on Vendor.pRowID = ACHdr.VendorID " & _
                " Inner Join ComplianceHeader CHdr on CHdr.pRowID = ACHdr.ComplianceID " & _
                " Left Join AssoAddress vAddr on vAddr.pRowID = ACHdr.LocationID " & _
                " Left Join AssoHeader Cust on Cust.pRowID = ACHdr.CustomerID " & _
                " Left Join UserMaster Auditor on Auditor.pUserID = ACHdr.AuditorID " & _
                " Left outer join UserMaster um On um.pUserID = ACHdr.recUser " & _
                " Left outer join UserMaster umAdd On umAdd.pUserID = ACHdr.recAddUser " & _
                " Where ACHdr.pRowID = '" & strHdrID & "' "
            ' -----------------------------------------------------
            Dataset = CommonFxn.GetData(strQry)
            dtHdr = Dataset.Tables(0)
            If dtHdr.Rows.Count < 1 Then Return False

            '--- Set Mode -----------------------------------------
            intMode = IIf(dtHdr.Rows(0).Item("Status") <> 1 And CommonFxn.GetOption(Mid(strOptionID, 1, 6) & "011"), 2, 0)
            btnUpdate.Visible = intMode <> 0
            ' -----------------------------------------------------

            ' --- Get Compliance Section Record -------------------
            strQry = " Select ch0.pRowID As ComplianceRowID, ch0.Descr, " & _
                " ISNULL(ch0.ParentID,'') As ParentID, ISNULL(ch1.ParentID,'') As GParentID, ISNULL(ch1.Descr,'') as ParentDescr, " & _
                " ch0.SeqNo, ch0.Rating, ch0.Caption1, ch0.Caption2, " & _
                " " & IIf(intMode = 0, "ISNULL(acDtl.MaxRating,0)", "ch0.MaxRating") & " As MaxRating, " & _
                " ISNULL(acDtl.pRowID,'') As pRowID, ISNULL(acDtl0.pRowID,'') As  SectionParentID, " & _
                " ISNULL(acDtl.ActualRating,0) As ActualRating, " & _
                " ISNULL(acDtl.TotalInfo1,0) As TotalInfo1, ISNULL(acDtl.TotalInfo2,0) As TotalInfo2, " & _
                " ISNULL(acDtl.TotalMaxMarks,0) As TotalMaxMarks, ISNULL(acDtl.TotalObtMarks,0) As TotalObtMarks, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",acDtl.recDt) As recDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ",acDtl.recAddDt) As recAddDt, " & _
                " ISNULL(um.UserName,'') As recUserName,  " & _
                " ISNULL(umAdd.UserName,'') As recAddUserName " & _
                " From ComplianceHeader ch0 " & _
                " Left join ComplianceHeader ch1 on ch1.pRowID = ch0.ParentID " & _
                " " & IIf(intMode = 0, " Inner ", " Left ") & " join AssoComplianceDetail acDtl " & _
                "           On acDtl.ComplianceRowID = ch0.pRowID And acDtl.pRowID = '" & strSectionID & "' " & _
                " Left  join AssoComplianceDetail acDtl0 On acDtl0.ComplianceRowID = ch1.pRowID And acDtl0.HdrID = acDtl.HdrID " & _
                " Left outer join UserMaster um On um.pUserID = acDtl.recUser " & _
                " Left outer join UserMaster umAdd On umAdd.pUserID = acDtl.recAddUser " & _
                " Where ch0.pRowID = '" & strComHdrID & "' "
            ' -----------------------------------------------------
            ' --- Get Compliance Section questions ----------------
            strQry &= "         " & Chr(253) & "            " & _
                " Select cQues.pRowID As QuesRowID, cQues.QuesDescr, cQues.SeqNo, " & _
                " " & IIf(intMode = 0, "ISNULL(acQues.Critical,0)", "cQues.Critical") & " As Critical, " & _
                " " & IIf(intMode = 0, "ISNULL(acQues.MaxMarks,0)", "cQues.MaxMarks") & " As MaxMarks, " & _
                " ISNULL(acQues.pRowID,'') as pRowID, ISNULL(acQues.SectionID,'') as SectionID, " & _
                " ISNULL(acQues.ObtainedMarks,0) as ObtainedMarks, ISNULL(acQues.Applicable,2) as Applicable, " & _
                " ISNULL(acQues.Info1,0) as Info1, ISNULL(acQues.Info2,0) as Info2, " & _
                " ISNULL(acQues.Comments,'') as Comments, ISNULL(acQues.Remarks,'') as Remarks " & _
                " From ComplianceQuestion cQues " & _
                " " & IIf(intMode = 0, " Inner ", " Left ") & " Join AssoComplianceQues acQues " & _
                "           On acQues.QuesID = cQues.pRowID " & _
                "           And acQues.HdrID = '" & strHdrID & "' " & _
                "           And acQues.SectionID = '" & strSectionID & "' " & _
                " Where cQues.HdrID = '" & strComHdrID & "' " & _
                " Order by cQues.SeqNo, cQues.pRowID "
            ' -----------------------------------------------------
            Dataset = CommonFxn.GetData(strQry)
            dtDtl = Dataset.Tables(0)
            dtQues = Dataset.Tables(1)
            If dtDtl.Rows.Count < 1 Or dtQues.Rows.Count < 1 Then Return False

            strSectionID = dtDtl.Rows(0).Item("pRowID")
            If Not IsDBNull(dtDtl.Rows(0).Item("recAddDt")) Then            ' Audit Trail
                strAuditLog = "Created on " & Format(dtDtl.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                strAuditLog &= " by " & Trim(dtDtl.Rows(0).Item("recAddUserName"))
                If dtDtl.Rows(0).Item("recAddDt") < dtDtl.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtDtl.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                    strAuditLog &= " by " & Trim(dtDtl.Rows(0).Item("recUserName"))
                End If
            End If
            ' -----------------------------------------------------

            ' --- Build Heading -----------------------------------
            strTitle = Trim(dtHdr.Rows(0).Item("ComplianceDescr")) & " -> "
            strHeading = "<a class='AncHomePage' href='javascript:OpenDetails(" & Chr(34) & "COM" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("ComplianceID") & Chr(34) & ")'>" & Trim(dtHdr.Rows(0).Item("ComplianceDescr")) & "</a>" _
                & "<span class='questions XXSmall'>&nbsp;-&gt;&nbsp;</span>"
            If Trim(dtDtl.Rows(0).Item("ParentID")) <> "" And Trim(dtDtl.Rows(0).Item("GParentID")) <> "" Then
                strTitle &= Trim(dtDtl.Rows(0).Item("ParentDescr")) & " -> "
                strHeading &= "<a class='AncHomePage' href='javascript:OpenDetails(" & Chr(34) & "COM" & Chr(34) & ", " & Chr(34) & dtDtl.Rows(0).Item("ParentID") & Chr(34) & ")'>" & Trim(dtDtl.Rows(0).Item("ParentDescr")) & "</a>" _
                    & "<span class='questions XXSmall'>&nbsp;-&gt;&nbsp;</span>"
            End If
            strTitle &= Trim(dtDtl.Rows(0).Item("Descr")) & " for "
            strHeading &= "<a class='AncHomePage' href='javascript:OpenDetails(" & Chr(34) & "COM" & Chr(34) & ", " & Chr(34) & dtDtl.Rows(0).Item("ComplianceRowID") & Chr(34) & ")'>" & Trim(dtDtl.Rows(0).Item("Descr")) & "</a>" _
                & "<span class='questions XXSmall'>&nbsp;for&nbsp;</span>"

            strTitle &= Trim(dtHdr.Rows(0).Item("VendorName"))
            strHeading &= "<a class='AncHomePage' href='javascript:OpenDetails(" & Chr(34) & "VEN" & Chr(34) & ", " & Chr(34) & dtHdr.Rows(0).Item("VendorID") & Chr(34) & ")'>" & Trim(dtHdr.Rows(0).Item("VendorName")) & "</a>"
            ' -----------------------------------------------------

            Return True
        End Function

#End Region

#Region " Save Data "
        Protected Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim strQry, strNewID, strComplianceGradeID As String
            Dim intLoop, intActualRating As Integer
            Dim blnHdrDirty, blnDtlDirty As Boolean

            ' -- Get Form Values ---------------------------------------------------
            blnHdrDirty = GetSectionDetails()
            blnDtlDirty = GetQuestionDetails()
            ' ----------------------------------------------------------------------

            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Exit Sub
            End If

            ' -- Insert SubSection's Parent in Compliance Detail ------------------------------------------------------
            If Trim(dtDtl.Rows(0).Item("SectionParentID")) = "" And Trim(dtDtl.Rows(0).Item("ParentID")) <> "" And Trim(dtDtl.Rows(0).Item("GParentID")) <> "" Then
                strQry = "Select acd.pRowID As SectionParentID FROM AssoComplianceDetail acd " & _
                    " INNER JOIN ComplianceHeader ch ON ch.pRowID = '" & Trim(strComHdrID) & "' and ch.ParentID = acd.ComplianceRowID " & _
                    " WHERE acd.HdrID = '" & strHdrID & "' "
                Dataset = CommonFxn.GetData(strQry)
                If Dataset.Tables(0).Rows.Count > 0 AndAlso Trim(Dataset.Tables(0).Rows(0).Item("SectionParentID")) <> "" Then
                    dtDtl.Rows(0).Item("SectionParentID") = Trim(Dataset.Tables(0).Rows(0).Item("SectionParentID"))
                End If
            End If
            If Trim(dtDtl.Rows(0).Item("SectionParentID")) = "" And Trim(dtDtl.Rows(0).Item("ParentID")) <> "" And Trim(dtDtl.Rows(0).Item("GParentID")) <> "" Then
                strNewID = CommonFxn.GenerateNewID("AssoComplianceDetail")
                strQry = "Insert Into AssoComplianceDetail ( pRowID, LocID, " & _
                    " HdrID, ComplianceRowID, recAddUser, recUser) " & _
                    " values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strHdrID & "', '" & Trim(dtDtl.Rows(0).Item("ParentID")) & "', " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry, strNewID, "Insertion", "AssoCompliance Detail") < 0 Then
                    ErrorCode2Msg("Could not insert the Section record!")
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
                dtDtl.Rows(0).Item("SectionParentID") = strNewID
            End If
            ' ---------------------------------------------------------------------------------------------------------

            ' -- Update Vendor Compliance Detail ----------------------------------------------------------------------
            If dtDtl.Rows(0).Item("TotalObtMarks") > 0 And dtDtl.Rows(0).Item("TotalMaxMarks") > 0 Then
                intActualRating = (dtDtl.Rows(0).Item("TotalObtMarks") * dtDtl.Rows(0).Item("MaxRating")) / dtDtl.Rows(0).Item("TotalMaxMarks")
            Else
                intActualRating = 0
            End If

            If Trim(strSectionID) = "" Then
                strQry = "Select acd.pRowID As SectionID FROM AssoComplianceDetail acd " & _
                    " WHERE acd.HdrID = '" & strHdrID & "' AND acd.ComplianceRowID = '" & Trim(strComHdrID) & "' "
                Dataset = CommonFxn.GetData(strQry)
                If Dataset.Tables(0).Rows.Count > 0 AndAlso Trim(Dataset.Tables(0).Rows(0).Item("SectionID")) <> "" Then
                    strSectionID = Trim(Dataset.Tables(0).Rows(0).Item("SectionID"))
                End If
            End If

            If Trim(strSectionID) = "" Then    ' Insert
                strSectionID = CommonFxn.GenerateNewID("AssoComplianceDetail")
                strQry = "Insert Into AssoComplianceDetail ( pRowID, LocID, " & _
                    " HdrID, ComplianceRowID, MaxRating, ActualRating, " & _
                    " TotalInfo1, TotalInfo2, TotalMaxMarks, TotalObtMarks, recAddUser, recUser) " & _
                    " values ( '" & strSectionID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    " '" & strHdrID & "', '" & strComHdrID & "', " & _
                    " " & dtDtl.Rows(0).Item("MaxRating") & ", " & _
                    " " & intActualRating & ", " & _
                    " " & dtDtl.Rows(0).Item("TotalInfo1") & ", " & _
                    " " & dtDtl.Rows(0).Item("TotalInfo2") & ", " & _
                    " " & dtDtl.Rows(0).Item("TotalMaxMarks") & ", " & _
                    " " & dtDtl.Rows(0).Item("TotalObtMarks") & ", " & _
                    " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                If CommonFxn.ExecuteQuery(strQry, strSectionID, "Insertion", "AssoCompliance Detail") < 0 Then
                    strSectionID = ""
                    ErrorCode2Msg("Could not insert the Section record!")
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            ElseIf blnHdrDirty Then                 ' Update
                strQry = "Update AssoComplianceDetail set " & _
                    " MaxRating = " & dtDtl.Rows(0).Item("MaxRating") & ", " & _
                    " ActualRating = " & intActualRating & ", " & _
                    " TotalInfo1 = " & dtDtl.Rows(0).Item("TotalInfo1") & ", " & _
                    " TotalInfo2 = " & dtDtl.Rows(0).Item("TotalInfo2") & ", " & _
                    " TotalMaxMarks = " & dtDtl.Rows(0).Item("TotalMaxMarks") & ", " & _
                    " TotalObtMarks = " & dtDtl.Rows(0).Item("TotalObtMarks") & ", " & _
                    " recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & strSectionID & "' "
                If CommonFxn.ExecuteQuery(strQry, strSectionID, "Updation", "AssoCompliance Detail") < 0 Then
                    ErrorCode2Msg("Could not Update the Section record!")
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            ' ---------------------------------------------------------------------------------------------------------

            ' -- Update Vendor Compliance Detail ----------------------------------------------------------------------
            If blnDtlDirty Then
                For intLoop = 0 To dtQues.Rows.Count - 1
                    strNewID = Trim(dtQues.Rows(intLoop).Item("pRowID"))
                    If Trim(strNewID) = "" Then
                        strQry = "Select acq.pRowID FROM AssoComplianceQues acq " & _
                            " WHERE acq.HdrID = '" & strHdrID & "' AND acq.SectionID = '" & Trim(strSectionID) & "' " & _
                            "       AND acq.QuesID = '" & Trim(dtQues.Rows(intLoop).Item("QuesRowID")) & "' "
                        Dataset = CommonFxn.GetData(strQry)
                        If Dataset.Tables(0).Rows.Count > 0 AndAlso Trim(Dataset.Tables(0).Rows(0).Item("pRowID")) <> "" Then
                            strNewID = Trim(Dataset.Tables(0).Rows(0).Item("pRowID"))
                        End If
                    End If

                    If Trim(strNewID) = "" Then    ' Insert
                        strNewID = CommonFxn.GenerateNewID("AssoComplianceQues")
                        strQry = "Insert Into AssoComplianceQues ( pRowID, LocID, " & _
                            " SectionID, HdrID, QuesID, Critical, MaxMarks, ObtainedMarks, " & _
                            " Applicable, Info1, Info2, Comments, Remarks, recAddUser, recUser) " & _
                            " values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & strSectionID & "', '" & strHdrID & "', '" & dtQues.Rows(intLoop).Item("QuesRowID") & "', " & _
                            " " & dtQues.Rows(intLoop).Item("Critical") & ", " & _
                            " " & dtQues.Rows(intLoop).Item("MaxMarks") & ", " & _
                            " " & dtQues.Rows(intLoop).Item("ObtainedMarks") & ", " & _
                            " " & dtQues.Rows(intLoop).Item("Applicable") & ", " & _
                            " " & dtQues.Rows(intLoop).Item("Info1") & ", " & _
                            " " & dtQues.Rows(intLoop).Item("Info2") & ", " & _
                            " '" & Replace(dtQues.Rows(intLoop).Item("Comments"), "'", "''") & "', " & _
                            " '" & Replace(dtQues.Rows(intLoop).Item("Remarks"), "'", "''") & "', " & _
                            " '" & CommonFxn.User.ID & "', '" & CommonFxn.User.ID & "')"
                        If CommonFxn.ExecuteQuery(strQry, strNewID, "Insertion", "AssoCompliance questions") < 0 Then
                            ErrorCode2Msg("Could not insert the particulars!")
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            Exit Sub
                        End If
                    ElseIf blnDtlDirty Then                 ' Update
                        strQry = "Update AssoComplianceQues set " & _
                            " Critical = " & dtQues.Rows(intLoop).Item("Critical") & ", " & _
                            " MaxMarks = " & dtQues.Rows(intLoop).Item("MaxMarks") & ", " & _
                            " ObtainedMarks = " & dtQues.Rows(intLoop).Item("ObtainedMarks") & ", " & _
                            " Applicable = " & dtQues.Rows(intLoop).Item("Applicable") & ", " & _
                            " Info1 = " & dtQues.Rows(intLoop).Item("Info1") & ", " & _
                            " Info2 = " & dtQues.Rows(intLoop).Item("Info2") & ", " & _
                            " Comments = '" & Replace(dtQues.Rows(intLoop).Item("Comments"), "'", "''") & "', " & _
                            " Remarks = '" & Replace(dtQues.Rows(intLoop).Item("Remarks"), "'", "''") & "', " & _
                            " recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                            " Where pRowID = '" & Trim(strNewID) & "' "
                        If CommonFxn.ExecuteQuery(strQry, dtQues.Rows(intLoop).Item("pRowID"), "Updation", "AssoCompliance questions") < 0 Then
                            ErrorCode2Msg("Could not Update the particulars!")
                            CommonFxn.ExecuteQuery("RollBack Tran")
                            Exit Sub
                        End If
                    End If
                Next
            End If
            ' ---------------------------------------------------------------------------------------------------------

            ' ============= UPDATE Ratings up in the Tree ===============================================================================
            ' -- Update Section Rating From SubSections ---------------------------------------------------------------
            If Trim(dtDtl.Rows(0).Item("SectionParentID")) <> "" And Trim(dtDtl.Rows(0).Item("ParentID")) <> "" And Trim(dtDtl.Rows(0).Item("GParentID")) <> "" Then
                strQry = " SELECT tbl.MaxRating, MAX(tbl.CriticalFailed) As CriticalFailed, " & _
                    "   SUM(tbl.TotalObtMarks) As TotalObtMarks, SUM(tbl.TotalMaxMarks) As TotalMaxMarks " & _
                    " FROM ( Select ch1.MaxRating, " & _
                    "           SUM(" & IIf(bUseRating, "acDtl.ActualRating", "acDtl.TotalObtMarks") & ") As TotalObtMarks, " & _
                    "           SUM(" & IIf(bUseRating, "acDtl.MaxRating", "acDtl.TotalMaxMarks") & ") As TotalMaxMarks, " & _
                    "           /* Sum(acDtl.ActualRating) As TotalObtMarks, SUM(acDtl.MaxRating) As TotalMaxMarks, */ " & _
                    "           CriticalFailed = ISNULL((Select Max(Critical) From AssoComplianceQues acQues " & _
                    "                                       Where acQues.HdrID = acDtl.HdrID And acQues.SectionID = acDtl.pRowID " & _
                    "                                           And Applicable=1),0) " & _
                    "       From ComplianceHeader ch1 " & _
                    "       Inner Join ComplianceHeader ch2 on ch2.ParentID = ch1.pRowID " & _
                    "       Inner  join AssoComplianceDetail acDtl On acDtl.ComplianceRowID = ch2.pRowID And acDtl.HdrID = '" & Trim(strHdrID) & "' " & _
                    "       Where ch1.pRowID = '" & Trim(dtDtl.Rows(0).Item("ParentID")) & "' " & _
                    "       Group By ch1.MaxRating, acDtl.HdrID, acDtl.pRowID " & _
                    "     ) tbl " & _
                    " Group by tbl.MaxRating "
                Dataset = CommonFxn.GetData(strQry)
                If Dataset.Tables(0).Rows.Count > 0 Then
                    If Dataset.Tables(0).Rows(0).Item("CriticalFailed") > 0 Then Dataset.Tables(0).Rows(0).Item("TotalObtMarks") = 0
                    If Dataset.Tables(0).Rows(0).Item("TotalObtMarks") > 0 And Dataset.Tables(0).Rows(0).Item("TotalMaxMarks") > 0 Then
                        intActualRating = (Dataset.Tables(0).Rows(0).Item("TotalObtMarks") * Dataset.Tables(0).Rows(0).Item("MaxRating")) / Dataset.Tables(0).Rows(0).Item("TotalMaxMarks")
                    Else
                        intActualRating = 0
                    End If
                    strQry = "Update AssoComplianceDetail set " & _
                        " MaxRating = " & Dataset.Tables(0).Rows(0).Item("MaxRating") & ", " & _
                        " ActualRating = " & intActualRating & ", " & _
                        " TotalMaxMarks = " & Dataset.Tables(0).Rows(0).Item("TotalMaxMarks") & ", " & _
                        " TotalObtMarks = " & Dataset.Tables(0).Rows(0).Item("TotalObtMarks") & ", " & _
                        " recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                        " Where pRowID = '" & Trim(dtDtl.Rows(0).Item("SectionParentID")) & "' "
                    If CommonFxn.ExecuteQuery(strQry, Trim(dtDtl.Rows(0).Item("SectionParentID")), "Updation", "AssoCompliance Detail") < 0 Then
                        ErrorCode2Msg("Could not Update the Section record!")
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        Exit Sub
                    End If
                End If
            End If
            ' ---------------------------------------------------------------------------------------------------------

            ' -- Update AuditReport Grade From Sections ---------------------------------------------------------------
            strQry = " Select 100 As MaxRating, " & _
                "   SUM(" & IIf(bUseRating, "acDtl.ActualRating", "acDtl.TotalObtMarks") & ") As TotalObtMarks, " & _
                "   SUM(" & IIf(bUseRating, "acDtl.MaxRating", "acDtl.TotalMaxMarks") & ") As TotalMaxMarks, " & _
                "   ISNULL((Select Max(Critical) From AssoComplianceQues acQues " & _
                "           Where acQues.HdrID = acDtl.HdrID And Applicable=1),0) As CriticalFailed " & _
                " FROM ComplianceHeader ch0 " & _
                " Inner Join ComplianceHeader ch1 on ch1.ParentID = ch0.pRowID " & _
                " Inner  join AssoComplianceDetail acDtl On acDtl.ComplianceRowID = ch1.pRowID And acDtl.HdrID = '" & Trim(strHdrID) & "' " & _
                " Where ch0.pRowID = '" & dtHdr.Rows(0).Item("ComplianceID") & "' " & _
                " Group By acDtl.HdrID "
            Dataset = CommonFxn.GetData(strQry)
            If Dataset.Tables(0).Rows.Count > 0 Then
                If Dataset.Tables(0).Rows(0).Item("CriticalFailed") > 0 Then Dataset.Tables(0).Rows(0).Item("TotalObtMarks") = 0
                If Dataset.Tables(0).Rows(0).Item("TotalObtMarks") > 0 And Dataset.Tables(0).Rows(0).Item("TotalMaxMarks") > 0 Then
                    intActualRating = (Dataset.Tables(0).Rows(0).Item("TotalObtMarks") * Dataset.Tables(0).Rows(0).Item("MaxRating")) / Dataset.Tables(0).Rows(0).Item("TotalMaxMarks")
                Else
                    intActualRating = 0
                End If

                ' -- Get Grade RowID ----------------------
                strQry = " Select Top 1 pRowID, CriteriaDescr, SignDescr, Marks " & _
                    " From ComplianceCriteria " & _
                    " Where HdrID = '" & dtHdr.Rows(0).Item("ComplianceID") & "' And SignDescr = '>=' And Marks <= " & intActualRating & " " & _
                    "                   Union                       " & _
                    " Select pRowID, CriteriaDescr, SignDescr, Marks " & _
                    " From ComplianceCriteria " & _
                    " Where HdrID = '" & dtHdr.Rows(0).Item("ComplianceID") & "' And SignDescr = '<' " & _
                    " Order by SignDescr Desc, Marks Desc "
                Dataset = CommonFxn.GetData(strQry)
                ' -----------------------------------------
                If Dataset.Tables(0).Rows.Count > 0 Then
                    strComplianceGradeID = Dataset.Tables(0).Rows(0).Item("pRowID")
                Else
                    strComplianceGradeID = ""
                End If

                strQry = "Update AssoComplianceHeader set MarksObtained = " & intActualRating & ", " & _
                    " ComplianceCriteriaID = " & IIf(Trim(strComplianceGradeID) = "", "null", "'" & Trim(strComplianceGradeID) & "'") & ", " & _
                    " recDirty = 1, recDt = getdate(), recUser = '" & CommonFxn.User.ID & "' " & _
                    " Where pRowID = '" & strHdrID & "' "
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    ErrorCode2Msg("Could not Update the Audit Report Grade!")
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    Exit Sub
                End If
            End If
            ' ---------------------------------------------------------------------------------------------------------

            ' ===========================================================================================================================

            CommonFxn.ExecuteQuery("Commit Tran")

            intSaveSuccess = 1
            LoadDataTables()
            ErrorCode2Msg()
        End Sub
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub

#Region " Get Data "
        Private Function GetSectionDetails() As Boolean
            Dim blnDirty As Boolean
            ' -- Get Header Information ----------------------------------
            blnDirty = GetOneValuesToOneField("TotalMaxMarks", Val(Request("txtTotalMaxMarks")), blnDirty)
            blnDirty = GetOneValuesToOneField("TotalObtMarks", Val(Request("txtTotalObtMarks")), blnDirty)
            blnDirty = GetOneValuesToOneField("TotalInfo1", Val(Request("txtTotalInfo1")), blnDirty)
            blnDirty = GetOneValuesToOneField("TotalInfo2", Val(Request("txtTotalInfo2")), blnDirty)
            '--------------------------------------------------------------
            Return blnDirty
        End Function
        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dtDtl.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtDtl.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtDtl.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtDtl.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtDtl.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtDtl.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtDtl.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If dtDtl.Rows(0).Item(strFieldName) <> strObjectValue Then
                    dtDtl.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function

        Private Function GetQuestionDetails() As Boolean
            Dim drDetail() As DataRow
            Dim arr(), arrRow() As String
            Dim intCounter As Integer

            If Trim(Request("hdFormValues")) = "" Then Return False

            arrRow = Split(Request("hdFormValues"), "|~!")
            If IsNothing(arrRow) Then Return False

            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "!~|")
                If arr.Length < 8 Then ReDim Preserve arr(7)
                drDetail = dtQues.Select("QuesRowID='" & Trim(arr(1)) & "' ")

                If drDetail.Length > 0 Then
                    If drDetail(0).Item("pRowID") <> Trim(arr(0)) _
                    Or drDetail(0).Item("Comments") <> Trim(arr(2)) _
                    Or drDetail(0).Item("Remarks") <> Trim(arr(3)) _
                    Or drDetail(0).Item("Applicable") <> Val(arr(4)) _
                    Or drDetail(0).Item("ObtainedMarks") <> Val(arr(5)) _
                    Or drDetail(0).Item("Info1") <> Val(arr(6)) _
                    Or drDetail(0).Item("Info2") <> Val(arr(7)) Then

                        drDetail(0).Item("pRowID") = Trim(arr(0))
                        drDetail(0).Item("Comments") = Trim(arr(2))
                        drDetail(0).Item("Remarks") = Trim(arr(3))
                        drDetail(0).Item("Applicable") = Val(arr(4))
                        drDetail(0).Item("ObtainedMarks") = Val(arr(5))
                        drDetail(0).Item("Info1") = Val(arr(6))
                        drDetail(0).Item("Info2") = Val(arr(7))

                        GetQuestionDetails = True
                    End If
                End If
            Next
        End Function
#End Region

#End Region
#Region " Client Side Script "
        
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ComplianceTransQues,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------
            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            '' ----------------------------------------------------------------------

            '' ---- Initiate JS -----------------------------------------------------
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append("InitJS('COMPLIANCETRANSQUES', 'ComplianceTransQues', '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            '' ----------------------------------------------------------------------

            

            '' ---- On Page Load ----------------------------------------------------
            sbScript.Append("function pload() {" & vbNewLine)
            If intSaveSuccess = 1 Then
                sbScript.Append("   if (GetParentObjectByID('btnUpdate') != null) " & vbNewLine)
                sbScript.Append("       SetParentAttributeByID('btnUpdate', '', 'click', '');" & vbNewLine)
            End If
            If intOpenMode <> 1 And Not Page.IsPostBack Then
                sbScript.Append("   jsSetWindowPosition(800, screen.availHeight - 40, true);" & vbNewLine)
            End If

            sbScript.Append("}" & vbNewLine)
            '' ----------------------------------------------------------------------

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
