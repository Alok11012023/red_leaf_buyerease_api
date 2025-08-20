Imports System.IO
Namespace BuyerEaseBH

    Partial Class TnAPending
        Inherits System.Web.UI.Page
        Protected CommonFxn As CommonLayer.Common
        Protected FrontObject As BuyerEaseBH.FrontCommon
        Protected dt As DataTable
        Protected intPageSize, intSelectedPage, intTotalPages, IntDtFormat, OpenMode, GroupNo As Integer
        Protected strQry, sValue, strOptionID, strRemoveStatus, strRefURL, filePath, fileName, strParamString, strParamText, arrParamString(), strStyleID, _
            arrSubAct(), ErrMsg, strTempHdrID As String
        Public strETDScript As String
        Protected blnShowCommercialInfo, IsQR, IsMR, IsValidationFailed, blnProcessed, blnProcessRight, IsResposiblePerson, blnRefreshParentPage, blnLoadUserSelection, blnNotApplicable As Boolean
        Protected ds, dsTemp As DataSet
        Private fw1 As System.IO.StreamWriter
        Private errTargetDtValidation As New Collection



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

#Region " Form Load "
        Private Sub Page_Load(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles MyBase.Load
            ' ----- Initialize Form Variables ----------------------------------
            Ajax.Utility.RegisterTypeForAjax(GetType(TnAPending))

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Request("OptionID")
            strTempHdrID = Request("TempHdrID")
            OpenMode = Val(Request("OpenMode"))
            strParamString = FrontObject.FixURL(Trim(Request("ParamInfo")))
            strParamText = FrontObject.FixURL(Trim(Request("ParamText")))
            If Not Page.IsPostBack Then txtSearch.Value = FrontObject.FixURL(Trim(Request("QuickSearchValue")))
            blnLoadUserSelection = OpenMode > 0 AndAlso Val(Request("LoadUserSelection")) > 0

            blnProcessRight = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011")
            blnNotApplicable = CommonFxn.GetOption("301016063")
            MakeFileInitate(OpenMode)

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            ' ------------------------------------------------------------------
            IntDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)

            ' -- Advance Search String -----------------------------------------
            If blnLoadUserSelection Then strParamString = FrontObject.LoadUserSelection("TnAPending", strParamText)
            strStyleID = Trim(Request("hdStyleID"))

            If Trim(hdParam.Value) = "" Then
                If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            Else : strParamString = Trim(Replace(hdParam.Value, "$", "'"))
            End If
            If Trim(hdParamText.Value) = "" Then
                If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            Else : strParamText = Trim(hdParamText.Value)
            End If

            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 120 Then ReDim Preserve arrParamString(119)

            For intLoop = 81 To 119
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' ------------------------------------------------------------------

            ' ----- Work on Paging ---------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))

            If intPageSize < 1 Then intPageSize = 300

            If OpenMode > 0 Then
                intPageSize = 20000     ' for Download only, all records should be downloaded in excel, it is assumed that record will be less than 20,000
            End If
            ' ------------------------------------------------------------------

            If Not IsPostBack Then
                intSelectedPage = 0
                FillData()
            End If

            Me.Title = "TnA Pending Activities"

        End Sub

        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub

        Private Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick, btnRefresh.ServerClick, btnPageReload.ServerClick
            If UCase(sender.id) = "BTNSEARCHGO" Then intSelectedPage = 0
            FillData()
        End Sub
#End Region

#Region " Load Data "
        Private Sub FillData()
            Dim strSql, strValue, strAddonColumns As String
            Dim intExceptionType As Integer

            ' -- Check if Records Processed -----------------------
            blnProcessed = IsProcessed()
            ' -----------------------------------------------------

            strSql = "Select Convert(int,UserType) As UserType From SubTeamHeader Where HeadUserID = '" & CommonFxn.User.ID & "' And recEnable = 1"
            ds = CommonFxn.GetData(strSql)
            For i = 0 To ds.Tables(0).Rows.Count - 1
                If Val(ds.Tables(0).Rows(i).Item("UserType")) = 1 Then
                    IsMR = True
                    Exit For
                ElseIf Val(ds.Tables(0).Rows(i).Item("UserType")) = 3 Then
                    IsQR = True
                End If
            Next

            blnShowCommercialInfo = CommonFxn.GetOption("301015011") Or Not CommonFxn.GetOption("301015044")


            ' -- Set Role --------------------------------------------
            intExceptionType = Val(arrParamString(26))
            'strActivityID = Replace(Trim(arrParamString(103)), "'", "")
            arrSubAct = Trim(Replace(arrParamString(105), "'", "")).Split("~")
            ' -- End - Set Role -------------------------------------- 

            strAddonColumns = ""
            strSql = ""

            If errTargetDtValidation.Count > 0 Then
                sValue = ""
                For i = 1 To errTargetDtValidation.Count
                    sValue &= IIf(Trim(sValue) <> "", ",", "") & errTargetDtValidation.Item(i)
                Next
            End If

            ' == Base Query ================================================================================
            'If blnProcessRight Then
            strSql = " Select Dense_Rank() OVER( Order By "
            If IsQR Then
                strSql &= "ISNULL(Ven.DisplayName,''), ISNULL(Cust.DisplayName,''), ISNULL(gdDept.MainDescr,''), "
            Else : strSql &= "ISNULL(Cust.DisplayName,''), ISNULL(gdDept.MainDescr,''), ISNULL(Ven.DisplayName,''), "
            End If
            strSql &= "POItemHdr.ExFactory, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt), /*ISNULL(tmpDtl.ETD,ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))),*/ " & _
                " POHdr.pRowID Desc, (Case POHdr.OrderType When 1 Then 'Repeat'  when '2' then 'Promotional' Else 'Initial' End), POTnA.EstimatedDt Asc, " & _
                " tmpDtl.CompletionDt Desc, POTnA.ActivityID, (Case When DateDiff(day, POTnA.EstimatedDt, getdate()) >= 0 Then 'Overdue' Else 'Upcoming' End) " & ") AS RowNumber, "
            'End If

            strSql &= IIf(Trim(strSql) <> "", "", "Select") & " POTnA.pRowID As TnAID, ISNULL(tmpDtl.IsProcessed,0) As IsRecordProcessed, " & _
             " Activity = lTrim(rTrim(gdActivity.MainDescr)) + (Case ISNULL(gdSubAct.SubDescr,'') When '' Then '' Else ' - '+ISNULL(gdSubAct.SubDescr,'') End), " & _
             " POTnA.EstimatedDt As Target_Date, POTnA.StartEstimatedDt As Start_Target_Date, " & _
             " TargetDt_NextActivity = ISNULL((Select Top 1 p.EstimatedDt From POTnA p Where p.POItemDtlRowID = POTnA.POItemDtlRowID " & _
             "      And ISNULL(StartEstimatedDt, EstimatedDt) > POTnA.EstimatedDt And p.pRowID <> POTnA.pRowID Order by ISNULL(p.StartEstimatedDt, p.EstimatedDt), p.pRowID ), Convert(DateTime,NULL)), " & _
             " IsTargetValidationFailed = (Case When CHARINDEX(POTnA.pRowID,'" & sValue & "') > 0 Then 1 Else 0 End), " & _
             " Status = (Case When DateDiff(day, POTnA.EstimatedDt, getdate()) >= 0 Then 'Overdue' Else 'Upcoming' End), " & _
             " Order_Type = (Case POHdr.OrderType When 1 Then 'Repeat'  when '2' then 'Promotional' Else 'Initial' End), " & _
             " ISNULL(POHdr.POType,'') As POType, "
            strSql &= " POItemHdr.CustomerItemRef, POItemHdr.VendorItemRef, ISNULL(I2.ItemDescr,'') As Item_Description, "

            strSql &= " ISNULL(Ven.DisplayName,'') as Vendor, " & _
                " case ISNULL(POHdr.BuyerPONo,'') when '' then ISNULL(POHdr.IIPONo,'') Else ISNULL(POHdr.BuyerPONo,'') end + (CASE ISNULL(POHdr.RevisionNumber,'') WHEN '' THEN '' ELSE ' Rev. ' + ISNULL(POHdr.RevisionNumber,'') END) AS Buyer_PO_No, " & _
                " ISNULL(Cust.DisplayName,'') as Customer, ISNULL(gdDept.MainDescr,'') as Buyer_Department, "

            strSql &= " Item_Description1 = (Case When ISNULL(I1.ItemNo,'') = '' Then ISNULL(POItemHdr.ItemSet,'') Else ISNULL(I1.ItemDescr,'') End), " & _
                " POItemHdr.ExFactory  as Ex_Factory_Date, POItemHdr.ExtendedDt As Extended_Date, "

            If blnShowCommercialInfo Then
                strSql &= " POItemHdr.DeliveryDt as Delivery_Date, POItemHdr.ConfirmDelDt as Confirm_Delivery_Date, "
                strSql &= " ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) as Latest_Delivery_Date, "
                'strSql &= " ISNULL(tmpDtl.ETD,ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))) as ETD, "
                strSql &= " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) as ETD, "
            Else
                strSql &= " Convert(datetime, null) As Delivery_Date, Convert(datetime, null) As Confirm_Delivery_Date, "
                strSql &= " ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)) as Latest_Delivery_Date ,"
                'strSql &= " ISNULL(tmpDtl.ETD,ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))) as ETD, "
                strSql &= " ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))) as ETD, "
            End If
            strSql &= " EnclCount = ISNULL((Select Count(*) from Enclosures e1 Where e1.ContextType in ('99','41') And e1.ContextID = POTnA.pRowID),0), "
            strSql &= "  POHdr.POType As _h_POTypeID, POTnA.ActivityID, ISNULL(tmpDtl.pRowID,'') As TempPRowID, " & _
                " ISNULL(tmpDtl.IsActual,0) As IsActual, ISNULL(POTnA.Remarks,'') As Remarks, tmpDtl.CompletionDt As Completion_Date, " & _
                " POTnA.POItemDtlRowID, POHdr.pRowID As POID, POItemHdr.pRowID As POItemHdrID, " & _
                " IsTestReport = (Case When ISNULL(gdActivity.numVal3,0) in (1,7) Then 1 Else 0 End)," & _
                " TempRemarks =  ISNULL(Stuff( (Select '|~!' + t1.pRowID + '~' + t1.Remarks + '~' + Cast(t1.IsSelected As char(1)) + '~' + t1.recUser + '~' + (Select UserName From UserMaster Where pUserID = t1.recUser)" & _
                "                       From TnAPendingTempRemarks t1 Where t1.TnAPendingTempID = tmpDtl.pRowID Order by t1.pRowID" & _
                "                       For xml path('')),1,3,''), '~' + ISNULL(POTnA.Remarks,'') + '~1~' + ISNULL((Select HeadUserID From SubTeamHeader Where pRowID = POTnA.SubTeamID),POTnA.recUser) + '~' + ISNULL((Select UserName From SubTeamHeader Where pRowID = POTnA.SubTeamID),(Select UserName From UserMaster Where pUserID = POTnA.recUser)))," & _
                " ISNULL(umQPA.HeadUserID,'') As QPAID, ISNULL(umMR.HeadUserID,'') As MRID, ISNULL(umQR.HeadUserID,'') As QRID, respUser.HeadUserID As ResponsibleUserID, " & _
                " ISNULL(umQR.UserName,'') As QR, CanEdit = ISNULL((Select 1 From UserTeams Where SubTeamID = POTnA.SubTeamID And UserID = '" & CommonFxn.User.ID & "' And HasTnAAlertTempRight = 1),0), " & _
                " IsTwoDateFormat = (Case ISNULL(gdActivity.numVal3,0) When 2 Then 1 Else 0 End), " & _
                " tmpDtl.StartCompletionDt As StartCompletion_Date, POItemDtl.EndDt, Convert(int, POHdr.POType) As POTypeID, " & _
                " ISNULL((Select Top 1 gtHdr.pRowID " & _
                "       From POITemHdr POIH " & _
                "       Inner Join POItemDtl POID On POID.POItemHDrID = POIH.pRowID " & _
                "       Inner Join GroupTestingItemHdr gtItm On gtItm.POItemDtlID = POID.pRowID " & _
                "       Inner Join GroupTestingHdr gtHdr On gtHdr.pRowID = gtItm.GroupID " & _
                "       Inner Join GroupTestingLog gtLog On gtLog.GroupID = gtHdr.pRowID And gtLog.ActivityID = POTnA.ActivityID And gtLog.ActualDt IS NULL	And gtLog.recEnable = 1 " & _
                "       Where POIH.POID = POHdr.pRowID " & _
                "       ),'') As GroupTestingID, " & _
                " ISNULL(gdPOLevel.numVal1,0) As IsImportant " & _
                " From TnAAlertTempDtl tmpDtl " & _
                " Inner Join POTnA On POTnA.pRowID = tmpDtl.TnAID And POTnA.ActualDt Is Null And POTnA.recEnable = 1 " & _
                " Inner Join GenMst gdActivity On gdActivity.GenID = '045' And gdActivity.pGenRowID = POTnA.ActivityID " & _
                " Inner Join POItemDtl On POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                " Inner Join POItemHdr On POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                " Inner Join POHdr On POHdr.pRowID = POItemHdr.POID " & _
                " Inner Join AssoHeader Cust On Cust.pRowID = POHdr.CustomerID " & _
                " Inner Join AssoHeader Ven On Ven.pRowID = POHdr.VendorID " & _
                " Left join sysData22 gdSubAct On gdSubAct.GenID = '46' And Convert(int,gdSubAct.MainID) = gdActivity.numVal3 And gdSubAct.SubID = POTnA.SubActDueID " & _
                " Left Join AssoContact AssoBuy On AssoBuy.pRowID = POHdr.BuyerID " & _
                " Left Join AssoDepartment AssoDept on AssoDept.AssoID = Cust.pRowID and AssoDept.pRowID = POHdr.DeptID " & _
                " Left Join GenMst gdDept On gdDept.pGenRowID = AssoDept.DeptID  " & _
                " Left Join TeamHdr Team On Team.pRowID = POHdr.TeamID " & _
                " Left Join UserMaster teamCo On teamCo.pUserID = team.COUserID " & _
                " Left Join SubTeamHeader umMR On umMR.pRowID = POHdr.MRTeam " & _
                " Left Join SubTeamHeader umQR On umQR.pRowID = POHdr.QRID " & _
                " Left Join SubTeamHeader umQPA On umQPA.pRowID = POHdr.QPAID " & _
                " Left Join SubTeamHeader umLR On umLR.pRowID = POHdr.LRID " & _
                " Left Join SubTeamHeader respUser On respUser.pRowID = POTnA.SubTeamID " & _
                " Left Join ItemMst I2 On I2.pRowID = POItemDtl.ItemID " & _
                " Left Join ItemMst I1 On I1.pRowID = POItemHdr.ItemID " & _
                " Left Join GenMst gdPOLevel On gdPOLevel.pGenRowID = POHdr.POLevelID " & _
                " Where tmpDtl.TnAAlertHdrID = '" & strTempHdrID & "' "
            If Val(hdCboFilter.Value) > 0 Then
                strSql &= " And tmpDtl.IsProcessed = " & Val(hdCboFilter.Value) - 1
            End If
            If Not blnProcessRight Then
                strSql &= " And "
                ' Self
                strSql &= " ( POTnA.SubTeamID in (Select sd.pRowID From SubTeamHdr sd where sd.pRowID = POTnA.SubTeamID And sd.HeadUserID = '" & CommonFxn.User.ID & "') "
                ' Sr. Manager
                strSql &= "       Or '" & CommonFxn.User.ID & "' in (Select sd.UserID From UserTeams sd where sd.UserType = '05' And sd.UserID = '" & CommonFxn.User.ID & "') "
                ' Admin
                strSql &= " " & IIf(CommonFxn.User.IsAdmin, " Or POTnA.SubTeamID not in (Select sd.SubTeamHdrID From SubTeamDtl sd where sd.SubTeamHdrID = POTnA.SubTeamID And sd.UserID = '" & CommonFxn.User.ID & "')", "")
                ' Team
                strSql &= " 	Or POHdr.MRTeam in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '01' And sd.SubTeamID = POHdr.MRTeam And sd.HasTnAAlertTempRight = 1 And sd.UserID = '" & CommonFxn.User.ID & "') " & _
                                "	Or POTnA.SubTeamID in (Select sd.SubTeamID From UserTeams sd Inner Join SubTeamHdr hd On hd.pRowID = sd.SubTeamID where sd.UserType = '03' And sd.SubTeamID = POTnA.SubTeamID And sd.HasTnAAlertTempRight = 1 And sd.UserID = '" & CommonFxn.User.ID & "') " & _
                                "	/*Or POHdr.LRID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '02' And sd.SubTeamID = POHdr.LRID And  sd.HasTnAAlertTempRight = 1 And sd.UserID = '" & CommonFxn.User.ID & "')*/ " & _
                                "	/*Or POHdr.QPAID in (Select sd.SubTeamID From UserTeams sd where sd.UserType = '04' And sd.SubTeamID = POHdr.QPAID And sd.HasTnAAlertTempRight = 1 And sd.UserID = '" & CommonFxn.User.ID & "')*/ " & _
                                ""
                strSql &= " ) "
            End If

            'If Trim(strActivityID) <> "" Then strSql &= " And POTnA.ActivityID = '" & strActivityID & "' "
            'If intExceptionType < 9 Then strSql &= " And tbl.ExceptionType = " & intExceptionType & " "
            If arrSubAct.Length > 1 Then
                'If Trim(arrSubAct(1)) <> "" Then strSql &= " And Convert(int,gdSubAct.MainID) = " & Val(arrSubAct(0)) & " And tbl.SubActivityID = '" & Trim(arrSubAct(1)) & "' "
            End If
            ' ==============================================================================================

            ' == Advance Search ============================================================================
            ' -- PO Types --------------------------------------------
            If Val(arrParamString(22)) > 0 Then
                If Val(arrParamString(22)) < 20 Then
                    strSql &= " And Convert(int, POHdr.POType) < 20 "
                Else
                    strSql &= " And Convert(int, POHdr.POType) = " & Val(arrParamString(22)) & " "
                End If
            End If
            strValue = ""
            If Trim(CommonFxn.User.UserPreferences.Item("SOTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("SOTypes"))
            If Trim(strValue) <> "" And Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= ", "
            If Trim(CommonFxn.User.UserPreferences.Item("POTypes")) <> "" Then strValue &= Trim(CommonFxn.User.UserPreferences.Item("POTypes"))
            If Trim(strValue) <> "" Then strSql &= " And Convert(int, POHdr.POType) in (" & Trim(strValue) & ") "
            ' -- End - PO Types --------------------------------------

            ' -- Period ----------------------------------------------
            Select Case Val(arrParamString(24))
                Case 1, 2, 98, 99           ' 1 - Receiving Period; 2 - Buyer PO Date; 98 - Date of Modified; 99 - Date of Creation
                    strValue = IIf(Val(arrParamString(24)) = 99, "recAddDt", IIf(Val(arrParamString(24)) = 98, "recDt", IIf(Val(arrParamString(24)) = 2, "BuyerPODt", "ReciptDate")))
                    strSql &= " And POHdr." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        " And DateAdd(d, -1, POHdr." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "

                Case 6, 7                   ' 6 - TnA Start Date; 7 - TnA End Date
                    strValue = IIf(Val(arrParamString(7)) = 14, "EndDt", "StartDt")
                    strSql &= " And POItemDtl." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, POItemDtl." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "

                Case 11, 12, 13, 14, 15, 17, 18, 19
                    If Val(arrParamString(24)) = 19 Then        ' 19 - Ship Date
                        strValue = "POItemHdr.ShipDt"
                    ElseIf Val(arrParamString(24)) = 18 Then    ' 18 - Shipment Target Date
                        strValue = "ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)"
                    ElseIf Val(arrParamString(24)) = 17 Then    ' 17 - ETD
                        If blnShowCommercialInfo Then
                            strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt))"
                        Else
                            strValue = "ISNULL(POItemHdr.ETD,ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt)))"
                        End If
                    ElseIf Val(arrParamString(24)) = 15 Then    ' 15 - Latest Delivery Date
                        If blnShowCommercialInfo Then
                            strValue = "ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)"
                        Else
                            strValue = "ISNULL(POItemHdr.ExtendedDt,ISNULL(POItemHdr.ShipTargetDt,POItemHdr.ConfirmDelDt))"
                        End If
                    ElseIf Val(arrParamString(24)) = 14 Then    ' 14 - Ext. Delivery Date
                        strValue = "POItemHdr.ExtendedDt"
                    ElseIf Val(arrParamString(24)) = 13 Then    ' 13 - Ex-Factory
                        strValue = "POItemHdr.ExFactory"
                    ElseIf Val(arrParamString(24)) = 12 Then    ' 12 - Confirmed for
                        strValue = "POItemHdr.ConfirmDelDt"
                    Else                                        ' 11 - Delivery Date
                        strValue = "POItemHdr.DeliveryDt"
                    End If
                    strSql &= " And " & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, " & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "

                Case 21, 22                   ' 21 - Activity Target Date; 22 - Activity Completion Date
                    strValue = IIf(Val(arrParamString(24)) = 22, "ActualDt", "EstimatedDt")
                    strSql &= " And POTnA." & strValue & " >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, POTnA." & strValue & ") < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "

                Case 67                       ' 67-Latest Delivery Date
                    strSql &= " And ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt) >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, ISNULL(POItemHdr.ExtendedDt,POItemHdr.ConfirmDelDt)) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " "
                Case 16                     ' 16 - Shipment Planned for
                    strSql &= " And POItemHdr.pRowID in (Select vslItm.POItemHdrRowID From VesselPOItemDtl vslItm " & _
                        "   Inner Join VesselHeader vsl on vsl.pRowID = vslItm.VesselHdrID " & _
                        "   Where vslItm.POItemHdrRowID = POItemHdr.pRowID " & _
                        "       And vsl.ETD >= " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(2), IntDtFormat) & " " & _
                        "       And DateAdd(d, -1, vsl.ETD) < " & CommonFxn.DateCheck.GetStr2DateToSave(arrParamString(3), IntDtFormat) & " " & _
                        "   ) "
                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Period ----------------------------------------

            ' -- Order Type ------------------------------------------
            If Val(arrParamString(25)) > 0 Then strSql &= " and POHdr.OrderType = " & (Val(arrParamString(25)) - 1) & " "
            ' -- End - Order Type ------------------------------------

            ' -- Order Status ----------------------------------------
            Select Case Val(arrParamString(27))
                Case 0                  ' 0 - Open
                    'strSql &= " And ( POHdr.Status in ('00','20') And ISNULL(POItemHdr.Status,0) in (0,20) ) "
                    strSql &= " And Convert(int,POHdr.Status) in (0,20,70) And Convert(int,POItemHdr.Status) in (0,20)  "

                Case 20                 'Hold
                    strSql &= " And ( (Convert(int,POHdr.Status) = 20 And ISNULL(POItemHdr.Status,0) in (0,20) ) Or (Convert(int,POHdr.Status) in (0,20,70) And ISNULL(POItemHdr.Status,0) = 20) ) "
                    ' strSql &= " And ((Convert(int,POHdr.Status) in (0,20,70)  or Convert(int,POItemHdr.Status) = 20))  "

                Case 50                  ' 50 - Cancelled
                    strSql &= " And ((Convert(int,POHdr.Status) = 50 And ISNULL(POItemHdr.Status,0) <> 65) Or ISNULL(POItemHdr.Status,0) = 50) "

                Case 65                  ' 65 - Closed
                    strSql &= " And ( (Convert(int,POHdr.Status) = 65 And ISNULL(POItemHdr.Status,0) <> 50) Or ISNULL(POItemHdr.Status,0) = 65) "

                Case Else       ' ALL
                    ' DO Nothing
            End Select
            ' -- End - Order Status ----------------------------------

            ' -- PO Level --------------------------------------------
            If Trim(arrParamString(28)) <> "" Then
                strSql &= " And POHdr.POLevelID = '" & Trim(arrParamString(28)) & "' "
            End If
            ' -- End - PO Level --------------------------------------


            ' -- Color Code ------------------------------------------
            If Val(arrParamString(29)) > 0 Then
                strSql &= " And POHdr.ColorID = " & (Val(arrParamString(29)) - 1) & " "
            End If
            ' -- End - Color Code ------------------------------------

            ' -- Search ----------------------------------------------
            If Trim(arrParamString(46)) <> "" OrElse Trim(txtSearch.Value) <> "" Then
                strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(46)))
                Select Case Val(arrParamString(30))
                    Case 11             ' 11 - PO
                        strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            "   ) "

                    Case 12             ' 12 - Customer
                        strSql &= " And (ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDept.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 13             ' 13 - Vendor
                        strSql &= " And (ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(Mer.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 14             ' 14 - Team
                        strSql &= " And (ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case 21             ' 21 - Item
                        strSql &= " And ( POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(I1.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(I1.ItemNo,'') like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            " Or ISNULL(I1.ItemDescr,'') like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            " Or I2.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or I2.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            " Or I2.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "

                    Case Else           ' ALL
                        strSql &= " And (POHdr.BuyerPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(POHdr.FileNumber,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.IIPONo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POHdr.pRowID like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 3), "'", "''") & "%' " & _
                            " " & _
                            " Or ISNULL(Cust.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(AssoBuy.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(gdDept.MainDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " " & _
                            " Or ISNULL(Ven.DisplayName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " " & _
                            " Or ISNULL(Team.TeamDescr,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(teamCo.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umMR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umLR.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(umQPA.UserName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " " & _
                            " Or POItemHdr.ItemSet like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemRef2 like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.VendorItemRef like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.UPCNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or POItemHdr.CustomerItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(I1.ItemNo,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or ISNULL(I1.ItemNo,'') like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            " Or ISNULL(I1.ItemDescr,'') like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            " Or I2.ItemNo like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or I2.ItemNo like '%" & Replace(FrontObject.PadZeros(Trim(strValue), 2), "'", "''") & "%' " & _
                            " Or I2.ItemDescr like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " " & _
                            " Or POItemHdr.Destination like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            "   ) "
                End Select
            End If
            ' -- End - Search ----------------------------------------

            ' -- Selection Criteria ----------------------------------
            ' Customer; Buyer; Department; Customer Country
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CustomerID", Trim(arrParamString(81)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.BuyerID", Trim(arrParamString(83)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.DeptID", Trim(arrParamString(84)))
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(85)), "POHdr.CustomerID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.CustomerID And aAddr.AddrType = '01'  ##WHERE## )")

            ' Vendor; Vendor Contact; Vendor Country
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.VendorID", Trim(arrParamString(82)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.MerchID", Trim(arrParamString(86)))
            strSql &= FrontObject.GetMultiSelectionHelp("aAddr.CountryID", Trim(arrParamString(87)), "POHdr.VendorID in (Select aAddr.AssoID From AssoAddress aAddr " & _
                " Where aAddr.AssoID = POHdr.VendorID And aAddr.AddrType = '01' ##WHERE## )")

            ' Product
            strSql &= FrontObject.GetMultiSelectionHelp("I2.ProdID", Trim(arrParamString(89)))

            ' Team; MR; QR; LR; QPA
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.TeamID", Trim(arrParamString(90)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.MRTeam", Trim(arrParamString(91)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.QRID", Trim(arrParamString(92)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.LRID", Trim(arrParamString(93)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.QPAID", Trim(arrParamString(94)))

            ' Season; Currency; Price Term; Payment Term; Shipment Term
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.SeasonID", Trim(arrParamString(95)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.CurrencyID", Trim(arrParamString(96)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.PriceTermID", Trim(arrParamString(97)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.PaymentID", Trim(arrParamString(98)))
            strSql &= FrontObject.GetMultiSelectionHelp("POHdr.ShipmentTerms", Trim(arrParamString(99)))

            ' Ship Via, ActivityID
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.ShipModeID", Trim(arrParamString(100)))
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfLoadingID", Trim(arrParamString(101)))
            strSql &= FrontObject.GetMultiSelectionHelp("POItemHdr.PortOfDischargeID", Trim(arrParamString(102)))
            strSql &= FrontObject.GetMultiSelectionHelp("POTnA.ActivityID", Trim(arrParamString(103)))
            ' -- End - Selection Criteria ----------------------------
            ' == End - Advance Search ======================================================================


            ''Order By
            'If Not blnProcessRight Then
            '    strSql &= "Order By "
            '    If IsQR Then
            '        strSql &= "Vendor, Customer, Buyer_Department, "
            '    Else : strSql &= "Customer, Buyer_Department, Vendor, "
            '    End If
            '    strSql &= "Ex_Factory_Date, Latest_Delivery_Date, /*ETD,*/ POHdr.pRowID Desc, Order_Type, Target_Date Desc, Completion_Date Desc, ActivityID, Status, TempPRowID "
            'End If

            'If blnProcessRight Then
            strSql = " WITH ROW_TABLE AS (" & strSql & ") " & _
               "   SELECT *, (SELECT Max(RowNumber) FROM ROW_TABLE) As TotalRecords " & _
               "   FROM ROW_TABLE " & _
               "   WHERE RowNumber > " & (intSelectedPage * intPageSize) & " " & _
               "       AND RowNumber <= " & ((intSelectedPage + 1) * intPageSize) & " " & _
               "   ORDER BY RowNumber, TempPRowID "
            'End If

            ' --- Load Data ------------------------------------------
            ds = CommonFxn.GetData(strSql)
            dt = ds.Tables(0)
            ' --------------------------------------------------------

            ' --- Compute Total Number of Pages ----------------------
            'If blnProcessRight Then
            Dim intRemainder As Integer
            intRemainder = 0 : intTotalPages = 1
            If ds.Tables(0).Rows.Count > 0 Then intTotalPages = Val(ds.Tables(0).Rows(0)("TotalRecords"))
            intTotalPages = System.Math.DivRem(intTotalPages, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            'End If

        End Sub

        Private Function IsProcessed() As Boolean
            strQry = "If Exists(Select 'true' From TnAAlertTempHdr Where pRowID = '" & strTempHdrID & "' And ProcessedDt is not null) " & _
                " Select 1 As IsProcessed Else Select 0 As IsProcessed "
            dsTemp = CommonFxn.GetData(strQry)
            If dsTemp.Tables(0).Rows(0).Item("IsProcessed") = 1 Then Return True
            Return False
        End Function

        <Ajax.AjaxMethod(Ajax.HttpSessionStateRequirement.Read)> _
        Public Function LoadSKUDetails(ByVal sTnAIDs As String) As String
            Dim strSql, sVal2, sLink As String
            Dim dsTemp As DataSet

            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            strSql = "Select POTnA.pRowID As TnAID, POItemHdr.CustomerItemRef, POItemHdr.VendorItemRef, ISNULL(I2.ItemDescr,'') As Item_Description, " & _
                           " POTnA.ActivityID, POTnA.POItemDtlRowID, ISNULL(POHdr.POType,'') As POType, " & _
                           " Item_Description1 = (Case When ISNULL(I1.ItemNo,'') = '' Then ISNULL(POItemHdr.ItemSet,'') Else ISNULL(I1.ItemDescr,'') End), " & _
                           " POItemHdr.DeliveryDt, POItemHdr.ConfirmDelDt, POItemHdr.ExtendedDt, POItemDtl.EndDt as EndDt,  " & _
                           " IsTestReport = ISNULL((Select Top 1 1 From POTnA p Inner Join GenMst g On g.GenID='045' And g.pGenRowID = p.ActivityID " & _
                           "                Where p.POItemDtlRowID = POTnA.POItemDtlRowID And ISNULL(g.numVal3,0) in (1,7) Order by p.pRowID),0)," & _
                           " TestValidUpto =  ISNULL((Select Max(ValidUpto) " & _
                           "                            From POTnATesting TR1 " & _
                           "                            Inner Join POTnA POTnA1 on POTnA1.pRowID = TR1.POTnARowID " & _
                           "                            Inner Join POItemDtl Dtl1 on Dtl1.pRowID = POTnA1.POItemDtlRowID " & _
                           "                            Inner Join POItemHdr Hdr1 on Hdr1.pRowID = Dtl1.PoItemHdrID " & _
                           "                            Inner Join POHdr PO1 on PO1.pRowID = Hdr1.POID " & _
                           "                            Where PO1.CustomerID = POHdr.CustomerID " & _
                           "    " & IIf(CommonFxn.CodeGenerationLogic.GetRulesNPolicies("79~21~82") > 0, " And ISNULL(PO1.VendorID,'') = ISNULL(POHdr.VendorID,'') ", "") & _
                           "                                And TR1.TestStatus <> 1 And Dtl1.ItemID = POItemDtl.ItemID " & _
                           "                                And PoTnA1.ActivityID = (Select Top 1 g.pGenRowID From POTnA p " & _
                           "												            Inner Join GenMst g On g.GenID='045' And g.pGenRowID = p.ActivityID " & _
                           "                                                            Where p.POItemDtlRowID = POTnA.POItemDtlRowID " & _
                           "												            And ISNULL(g.numVal3,0) in (1,7) Order by p.pRowID)), " & _
                           "                    Convert(datetime,null)), " & _
                           " ISNULL(gtHdr.pRowID,'') As GroupTestingID " & _
                           " From POTnA " & _
                           " Inner Join GenMst gdActivity on gdActivity.GenID = '045' And gdActivity.pGenRowID = POTnA.ActivityID " & _
                           " Inner Join POItemDtl on POItemDtl.pRowID = POTnA.POItemDtlRowID " & _
                           " Inner Join POItemHdr on POItemHdr.pRowID = POItemDtl.POItemHdrID " & _
                           " Inner Join POHdr on POHdr.pRowID = POItemHdr.POID " & _
                           " Left Join ItemMst I2 on I2.prowId = POItemDtl.ItemID " & _
                           " Left Join ItemMst I1 on I1.prowId = POItemHdr.ItemID " & _
                           " Left Join GroupTestingItemHdr gtItm On gtItm.POItemDtlID = POItemDtl.pRowID " & _
                           " Left Join GroupTestingHdr gtHdr On gtHdr.pRowID = gtItm.GroupID " & _
                           " Where POTnA.pRowID in (SELECT DATA FROM [dbo].Split('" & sTnAIDs & "',',')) "
            dsTemp = CommonFxn.GetData(strSql)
            If dsTemp Is Nothing OrElse dsTemp.Tables.Count < 1 OrElse dsTemp.Tables(0).Rows.Count < 1 Then Return ""
            dt = dsTemp.Tables(0)


            strSql = "<table cellspacing=0 cellpadding=2 width='100%'>" & _
                "<tr style='height:24px;'>" & _
                "<td align='center' style='color:#333;width:15%;' class='BorderRight BorderTop BorderLeft questext2 Bold'>Sr. No.</td>" & _
                "<td  style='color:#333;width:45%;' class='BorderRight BorderTop questext2 Bold'>&nbsp;Item Description</td>" & _
                "<td  style='color:#333;width:20%;' align='center' class='BorderRight BorderTop questext2 Bold'>&nbsp;Test Report</td>" & _
                "<td  style='color:#333;width:20%;' align='center' class='BorderRight BorderTop questext2 Bold'>&nbsp;Group Testing</td>" & _
                "</tr>"
            For i = 0 To dsTemp.Tables(0).Rows.Count - 1

                Dim intTestValid As Integer
                ' -- Check Test Report Status -----------------------------------
                If Not IsDBNull(dt.Rows(i).Item("ExtendedDt")) Then
                    intTestValid = CommonFxn.DateCheck.GetDatesDifference(dt.Rows(i).Item("TestValidUpto"), dt.Rows(i).Item("ExtendedDt"))
                ElseIf Not IsDBNull(dt.Rows(i).Item("DeliveryDt")) Then
                    intTestValid = CommonFxn.DateCheck.GetDatesDifference(dt.Rows(i).Item("TestValidUpto"), dt.Rows(i).Item("DeliveryDt"))
                ElseIf Not IsDBNull(dt.Rows(i).Item("ConfirmDelDt")) Then
                    intTestValid = CommonFxn.DateCheck.GetDatesDifference(dt.Rows(i).Item("TestValidUpto"), dt.Rows(i).Item("ConfirmDelDt"))
                ElseIf Not IsDBNull(dt.Rows(i).Item("EndDt")) Then
                    intTestValid = CommonFxn.DateCheck.GetDatesDifference(dt.Rows(i).Item("TestValidUpto"), dt.Rows(i).Item("EndDt"))
                Else : intTestValid = 1
                End If
                intTestValid = IIf(intTestValid > 0, -1, IIf(intTestValid < 0, 1, 0))
                ' ---------------------------------------------------------------

                sVal2 = "javascript:jsCallMasterForm('CAL','" & Trim(dt.Rows(i).Item("POItemDtlRowID")) & "','301016000','','" & Trim(dt.Rows(i).Item("TnAID")) & "','','" & Trim(dt.Rows(i).Item("ActivityID")) & "') "
                sLink = "<a class='questions' href = " & sVal2 & ">"

                strSql &= "<tr>"
                strSql &= "<td align='center' class='BorderTop BorderRight BorderLeft questext2'>" & i + 1
                strSql &= "</td>"
                strSql &= "<td class='BorderTop BorderRight questext2'>&nbsp;"
                strSql &= sLink & IIf(InStr("__71__76__", "_" & Format(Val(dt.Rows(i).Item("POType")), "00") & "_") > 0, dt.Rows(i).Item("VendorItemRef"), dt.Rows(i).Item("CustomerItemRef")) & " - " & Trim(dt.Rows(i).Item("Item_Description1")) & "</a>"
                strSql &= "&nbsp;</td>"
                strSql &= "<td align='center' class='BorderTop BorderRight questext2' style='" & IIf(intTestValid < 0 AndAlso Val(dt.Rows(i).Item("IsTestReport")) = 1, "color:Red", "") & "' >&nbsp;"
                strSql &= IIf(Val(dt.Rows(i).Item("IsTestReport")) < 1, "N/A", IIf(Trim(CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("TestValidUpto"))) = "", "None", CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("TestValidUpto"))))
                strSql &= "&nbsp;</td>"

                sVal2 = "javascript:jsCallMasterForm('GTEnt','" & Trim(dt.Rows(i).Item("GroupTestingID")) & "','','','','','') "
                sLink = "<a class='questions' href = " & sVal2 & ">"

                strSql &= "<td align='center' class='BorderTop BorderRight questext2' >&nbsp;" & _
                    IIf(Trim(dt.Rows(i).Item("GroupTestingID")) <> "", sLink & FrontObject.removeZeros(Trim(dt.Rows(i).Item("GroupTestingID")), 3) & "</a>", "")
                strSql &= "&nbsp;</td>"
                strSql &= "</tr>"
            Next
            strSql &= "<tr><td colspan='4' class='BorderTop'>&nbsp;</td></tr>"
            strSql &= "</table>"

            Return strSql
        End Function
#End Region

#Region " Display Data "
        Public Sub FillGrid()
            If IsNothing(dt) Then Exit Sub
            Dim iEnclCount As Int16
            GroupNo = -1
            Dim sVal, sVal2, sTnALink, sPOItemLink, sPOLink, strCust, strDep, strVen, strCompare, strExF, strLDel, strBPO, strOType, strTDate, strAct, strStatus, _
                RowType, sTnAIDs, sTempIDs, sPOItemHdrIDs, sPOItemDtlIDs, sNxATargetDt, strETDScriptTemp, strETD As String
            Dim isSame, isPOSame, blnShowETD, isRowSame, blnRecordProcessed As Boolean
            Dim maxETD As Object = Nothing

            strCust = "" : strDep = "" : strVen = "" : strCompare = "" : strExF = "" : strLDel = "" : strBPO = "" : RowType = "" : sPOItemHdrIDs = "" : sPOItemDtlIDs = ""
            strOType = "" : strTDate = "" : sPOItemLink = "" : sTnALink = "" : sPOLink = "" : strAct = "" : strStatus = "" : sTnAIDs = "" : sTempIDs = "" : sNxATargetDt = ""
            strETDScriptTemp = "" : strETD = ""

            PutValue(OpenMode, "<table id='tblHeader' class='tblHeader' cellspacing='0' cellpadding='1' width='100%' border='" & IIf(OpenMode = 0, "0", "1") & "'>")

            ' ---------------- Heading -----------------------------------------------------------------
            PutValue(OpenMode, "<tr style='height:32px;'>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class='FirstHeaderCell silver Bold XXSmall BorderBottomSilver BorderLeftSilver BorderTopSilver'>Sr. No.</td>")
            If OpenMode = 0 Then PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class='FirstHeaderCell silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'></td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;" & IIf(IsQR, "Vendor", "Customer") & "&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;" & IIf(IsQR, "Customer", "Buyer Department") & "&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle'  style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;" & IIf(IsQR, "Buyer Department", "Vendor") & "&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Ex-Factory /</br> Start Date&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Latest <br/> Delivery Date&nbsp;</td>")

            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Expected <br/> Delivery Date&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;No of Days&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Customer Po No.&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Order Type&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;QR&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Target Date&nbsp;</td>")

            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Revise Target&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Is Actual&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Group Testing&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Activity&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Status&nbsp;</td>")
            PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Remarks&nbsp;</td>")
            If OpenMode = 0 Then    ' This section is Only for Print, not for download
                PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;SKU </br> Count&nbsp;</td>")
                PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;</td>")
                PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;</td>")
                If Not blnProcessed AndAlso blnProcessRight Then PutValue(OpenMode, "<td align='center' valign='middle' style='text-align:center; vertical-align:middle;' class=' Header silver Bold XXSmall BorderBottomSilver BorderRightSilver BorderTopSilver'>&nbsp;Select&nbsp;</td>")
            End If
            PutValue(OpenMode, "</tr>")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Details -----------------------------------------------------------------

            For i = 0 To dt.Rows.Count - 1

                If CommonFxn.User.IsAdmin OrElse blnProcessRight Then
                    IsResposiblePerson = True
                Else
                    IsResposiblePerson = (CommonFxn.User.ID = Trim(dt.Rows(i).Item("ResponsibleUserID")))
                End If

                iEnclCount = dt.Rows(i).Item("EnclCount")

                ' ----- Check if Data is same as Previous Row ------------------------------------------
                If strCust = Trim(dt.Rows(i).Item("Customer")) And strVen = Trim(dt.Rows(i).Item("Vendor")) And strDep = Trim(CStr(dt.Rows(i).Item("Buyer_Department"))) _
                    And strExF = Trim(CStr(IIf(IsDBNull(dt.Rows(i).Item("Ex_Factory_Date")), "", dt.Rows(i).Item("Ex_Factory_Date")))) And strLDel = Trim(CStr(dt.Rows(i).Item("Latest_Delivery_Date"))) _
                    And strBPO = Trim(dt.Rows(i).Item("POID")) And strOType = Trim(CStr(dt.Rows(i).Item("Order_Type"))) _
                    And strTDate = Trim(CStr(dt.Rows(i).Item("Target_Date"))) And strAct = Trim(CStr(dt.Rows(i).Item("ActivityID"))) And strStatus = _
                    Trim(CStr(dt.Rows(i).Item("Status"))) Then
                    isRowSame = True
                    RowType = ""

                    ' No need to create row for same PO, just Bind the TnAID in hidden Field
                    sTnAIDs &= IIf(Trim(sTnAIDs) <> "", ",", "") & Trim(dt.Rows(i).Item("TnAID"))
                    sTempIDs &= IIf(Trim(sTempIDs) <> "", ",", "") & Trim(dt.Rows(i).Item("TempPRowID"))
                    sPOItemHdrIDs &= IIf(Trim(sPOItemHdrIDs) <> "", ",", "") & Trim(dt.Rows(i).Item("POItemHdrID"))
                    sPOItemDtlIDs &= IIf(Trim(sPOItemDtlIDs) <> "", ",", "") & Trim(dt.Rows(i).Item("POItemDtlRowID"))
                    sNxATargetDt &= IIf(Trim(sNxATargetDt) <> "", ",", "") & Trim(IIf(IsDBNull(dt.Rows(i).Item("TargetDt_NextActivity")), "", CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("TargetDt_NextActivity"))))

                    If CommonFxn.DateCheck.GetDatesDifference(dt.Rows(i).Item("Latest_Delivery_Date"), dt.Rows(i).Item("ETD")) > 0 AndAlso CommonFxn.DateCheck.GetDatesDifference(maxETD, dt.Rows(i).Item("ETD")) > 0 Then
                        maxETD = dt.Rows(i).Item("ETD")
                        'strETDScriptTemp = " SetValueByID('txtExpectedDate_" & GroupNo & "','','" & CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("ETD")) & "'); "
                        'strETDScriptTemp &= " SetValueByID('hdExpectedDate_" & GroupNo & "','','" & CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("ETD")) & "'); "
                    End If
                    Continue For
                Else
                    isRowSame = False
                    GroupNo = GroupNo + 1
                    RowType = ""
                    If OpenMode = 0 Then
                        PutValue(OpenMode, "<input type='hidden' id='hdTnAIDList_" & (GroupNo - 1) & "' name='hdTnAIDList_" & (GroupNo - 1) & "' value='" & sTnAIDs & "' " & " />")
                        PutValue(OpenMode, "<input type='hidden' id='hdTempIDList_" & (GroupNo - 1) & "' name='hdTempIDList_" & (GroupNo - 1) & "' value='" & sTempIDs & "' " & " />")
                        PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_POItemHdrIDList_" & (GroupNo - 1) & "' name='hdTnAPending_POItemHdrIDList_" & (GroupNo - 1) & "' value='" & sPOItemHdrIDs & "' " & " />")
                        PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_POItemDtlIDList_" & (GroupNo - 1) & "' name='hdTnAPending_POItemDtlIDList_" & (GroupNo - 1) & "' value='" & sPOItemDtlIDs & "' " & " />")
                        PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_NxATargetDt_List_" & (GroupNo - 1) & "' name='hdTnAPending_NxATargetDt_List_" & (GroupNo - 1) & "' value='" & sNxATargetDt & "' " & " />")
                    End If
                    sTnAIDs = Trim(dt.Rows(i).Item("TnAID"))
                    sTempIDs = Trim(dt.Rows(i).Item("TempPRowID"))
                    sPOItemHdrIDs = Trim(dt.Rows(i).Item("POItemHdrID"))
                    sPOItemDtlIDs = Trim(dt.Rows(i).Item("POItemDtlRowID"))
                    sNxATargetDt = Trim(IIf(IsDBNull(dt.Rows(i).Item("TargetDt_NextActivity")), "", CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("TargetDt_NextActivity"))))
                    blnRecordProcessed = IIf(Val(dt.Rows(i).Item("IsRecordProcessed")) > 0, True, False)

                    maxETD = dt.Rows(i).Item("ETD")
                    'If Trim(strETDScriptTemp) <> "" Then
                    '    strETDScript &= strETDScriptTemp
                    '    strETDScriptTemp = ""
                    'End If

                End If
                ' --------------------------------------------------------------------------------------

                If OpenMode = 0 Then
                    sVal2 = "javascript:jsCallMasterForm('CAL','" & Trim(dt.Rows(i).Item("POItemDtlRowID")) & "','301016000','','" & Trim(dt.Rows(i).Item("TnAID")) & "','','" & Trim(dt.Rows(i).Item("ActivityID")) & "') "
                    sTnALink = "<a class='questions' href = " & sVal2 & ">"

                    sVal2 = "javascript:jsCallMasterForm('POI_CALENDAR','" & Trim(dt.Rows(i).Item("POID")) & "','" & Trim(dt.Rows(i).Item("POItemHdrID")) & "','301015000','2') "
                    sPOItemLink = "<a class='questions' style='display:" & IIf(isRowSame, "none", "") & "' href = " & sVal2 & ">"

                    sVal2 = "javascript:jsCallMasterForm('PO_CALENDAR','" & Trim(dt.Rows(i).Item("POID")) & "','301015000') "
                    sPOLink = "<a class='questions" & IIf(Val(dt.Rows(i).Item("IsImportant")) > 0, " Bold", "") & "' style='display:" & IIf(isRowSame, "none", "") & "' href = " & sVal2 & ">"
                End If
                isPOSame = IIf(strBPO = Trim(dt.Rows(i).Item("POID")), True, False)
                'blnShowETD = CommonFxn.DateCheck.GetDatesDifference(dt.Rows(i).Item("Latest_Delivery_Date"), dt.Rows(i).Item("ETD")) > 0 AndAlso strETD <> Trim(CStr(dt.Rows(i).Item("ETD")))
                blnShowETD = CommonFxn.DateCheck.GetDatesDifference(dt.Rows(i).Item("Latest_Delivery_Date"), dt.Rows(i).Item("ETD")) > 0 AndAlso (Not isPOSame OrElse strETD <> Trim(CStr(dt.Rows(i).Item("ETD"))))

                ' Row start
                PutValue(OpenMode, "<tr id='trTnAPendingRow_" & RowType & GroupNo & "' name='trTnAPendingRow_" & RowType & GroupNo & "' style='height:22px; background-color:" & IIf(isRowSame, "#FFFFE0", "") & "; display:" & IIf(isRowSame, "", "") & "'>")

                ' Sr. No.
                PutValue(OpenMode, "<td align='middle' valign='middle' onclick='ExpandRow(" & GroupNo & ")' class='" & IIf(isRowSame, "", "BorderTopSilver") & " questext2' style=' background-color:white;'>" & IIf(isRowSame, "", GroupNo + 1) & "</td>")
                If OpenMode = 0 Then
                    PutValue(OpenMode, "<input type='hidden' id='hdTnAID_" & RowType & GroupNo & "' name='hdTnAID_" & RowType & GroupNo & "' value='" & dt.Rows(i).Item("TnAID") & "' " & " />")
                    PutValue(OpenMode, "<input type='hidden' id='hdTempID_" & RowType & GroupNo & "' name='hdTempID_" & RowType & GroupNo & "' value='" & dt.Rows(i).Item("TempPRowID") & "' " & " />")
                    PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_RowGroupNo_" & RowType & GroupNo & "' name='hdTnAPending_RowGroupNo_" & RowType & GroupNo & "' value=" & GroupNo & " />")
                    PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_RowExpandStatus_" & RowType & GroupNo & "' name='hdTnAPending_RowExpandStatus_" & RowType & GroupNo & "' value=0 />")
                    PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_PoItemDtlRowID_" & RowType & GroupNo & "' name='hdTnAPending_PoItemDtlRowID_" & RowType & GroupNo & "' value='" & dt.Rows(i).Item("POItemDtlRowID") & "' />")
                    PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_ActivityID_" & RowType & GroupNo & "' name='hdTnAPending_ActivityID_" & RowType & GroupNo & "' value='" & dt.Rows(i).Item("ActivityID") & "' />")
                    PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_IsTestReport_" & RowType & GroupNo & "' name='hdTnAPending_IsTestReport_" & RowType & GroupNo & "' value=" & dt.Rows(i).Item("IsTestReport") & " />")
                    PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_POItemHdrID_" & RowType & GroupNo & "' name='hdTnAPending_POItemHdrID_" & RowType & GroupNo & "' value=" & dt.Rows(i).Item("POItemHdrID") & " />")
                End If

                ' Expand Image
                If OpenMode = 0 Then
                    PutValue(OpenMode, "<td valign='middle' align='center' class='BorderRightSilver " & IIf(isRowSame, "", "BorderTopSilver") & " questext2' style=' background-color:white;'>&nbsp;")
                    PutValue(OpenMode, "<img id='imgTnAPending_Expand_" & RowType & GroupNo & "' name='imgTnAPending_Expand_" & RowType & GroupNo & "' alt='' src='" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) _
                    & "/sysImages/RightArrow.gif' style='display:none;cursor: pointer;' onclick='ExpandRow(" & GroupNo & ")' />")
                    PutValue(OpenMode, "&nbsp;</td>")
                End If

                ' If row is same as previous row then show item descr
                If isRowSame Then
                    'PutValue(OpenMode, "<td valign='middle' align='center' colspan='5' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")
                    'PutValue(OpenMode, sTnALink & IIf(InStr("__71__76__", "_" & Format(Val(dt.Rows(i).Item("POType")), "00") & "_") > 0, dt.Rows(i).Item("VendorItemRef"), dt.Rows(i).Item("CustomerItemRef")) & " - " & Trim(dt.Rows(i).Item("Item_Description1")) & "</a>")
                    'PutValue(OpenMode, "&nbsp;</td>")
                Else
                    ' Vendor / Customer
                    strCompare = IIf(IsQR, strVen, strCust)
                    isSame = IIf(strCompare = Trim(dt.Rows(i).Item(IIf(IsQR, "Vendor", "Customer"))), True, False)
                    PutValue(OpenMode, "<td valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")
                    If Not isSame Then PutValue(OpenMode, Trim(dt.Rows(i).Item(IIf(IsQR, "Vendor", "Customer"))))
                    PutValue(OpenMode, "&nbsp;</td>")

                    ' Customer / Buyer Department
                    strCompare = IIf(IsQR, strCust, strDep)
                    isSame = IIf(strCompare = Trim(dt.Rows(i).Item(IIf(IsQR, "Customer", "Buyer_Department"))), True, False)
                    PutValue(OpenMode, "<td valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")
                    If Not isSame Then PutValue(OpenMode, Trim(dt.Rows(i).Item(IIf(IsQR, "Customer", "Buyer_Department"))))
                    PutValue(OpenMode, "&nbsp;</td>")

                    ' Buyer Department / Vendor
                    strCompare = IIf(IsQR, strDep, strVen)
                    isSame = IIf(strCompare = Trim(dt.Rows(i).Item(IIf(IsQR, "Buyer_Department", "Vendor"))), True, False)
                    PutValue(OpenMode, "<td valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")
                    If Not isSame Then PutValue(OpenMode, Trim(dt.Rows(i).Item(IIf(IsQR, "Buyer_Department", "Vendor"))))
                    PutValue(OpenMode, "&nbsp;</td>")

                    ' Ex-Factory / Start Date
                    isSame = IIf(strExF = Trim(CStr(IIf(IsDBNull(dt.Rows(i).Item("Ex_Factory_Date")), "", dt.Rows(i).Item("Ex_Factory_Date")))) AndAlso isPOSame, True, False)
                    PutValue(OpenMode, "<td nowrap align='left' valign='middle' style='color:" & IIf(dt.Rows(i).Item("Ex_Factory_Date") < DateTime.Now, "red", "black") & "' class='" & IIf(isRowSame, "", "BorderRightSilver") & "  BorderTopSilver questext2'>&nbsp;")
                    If Not isSame Then PutValue(OpenMode, CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("Ex_Factory_Date")))
                    PutValue(OpenMode, "&nbsp;</td>")

                    ' Latest Delivery Date
                    isSame = IIf(strLDel = Trim(CStr(dt.Rows(i).Item("Latest_Delivery_Date"))) AndAlso isPOSame, True, False)
                    PutValue(OpenMode, "<td nowrap align='left' valign='middle' style='color:" & IIf(dt.Rows(i).Item("Latest_Delivery_Date") < DateTime.Now, "red", "black") & "' class='" & IIf(isRowSame, "", "BorderRightSilver") & "  BorderTopSilver questext2'>&nbsp;")
                    If Not isSame Then PutValue(OpenMode, CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("Latest_Delivery_Date")))
                    If Not isSame AndAlso OpenMode = 0 Then PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_LDelDt_" & RowType & GroupNo & "' name='hdTnAPending_LDelDt_" & RowType & GroupNo & "' value='" & CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("Latest_Delivery_Date")) & "' />")
                    PutValue(OpenMode, "&nbsp;</td>")

                    ' Expected Delivery Date
                    PutValue(OpenMode, "<td nowrap align='left' valign='middle' width='110px' class='" & IIf(isRowSame, "", "BorderRightSilver") & " BorderTopSilver questext2'>")
                    If Not isPOSame Then
                        PutValue(OpenMode, GetETD(dt.Rows(i).Item("POID")))
                    End If
                    PutValue(OpenMode, "</td>")

                End If


                '' Expected Delivery Date
                'PutValue(OpenMode, "<td nowrap align='left' valign='middle' width='110px' class='" & IIf(isRowSame, "", "BorderRightSilver") & " BorderTopSilver questext2'>")
                'If Not isRowSame Then
                '    If OpenMode = 0 AndAlso Not blnProcessed AndAlso Not blnRecordProcessed Then
                '        PutValue(OpenMode, IIf(blnShowETD, CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("ETD")), ""))
                '        'PutValue(OpenMode, FrontObject.GetC1DateTextHTML("txtExpectedDate_" & RowType & CStr(GroupNo), "hdExpectedDate_" & RowType & CStr(GroupNo), IIf(blnShowETD, CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("ETD")), ""), , (IsResposiblePerson OrElse Val(dt.Rows(i).Item("CanEdit")) > 0), False, , , "onChangeFxn(6," & GroupNo & ")", BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver))
                '    Else : PutValue(OpenMode, IIf(blnShowETD, CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("ETD")), ""))
                '    End If
                'End If

                'PutValue(OpenMode, "</td>")

                ' No of Days
                isSame = IIf(strBPO = Trim(dt.Rows(i).Item("POID")), True, False)
                PutValue(OpenMode, "<td align='Left' valign='middle' class='" & IIf(isRowSame, "", "BorderRightSilver") & " BorderTopSilver questext2'>&nbsp;")
                If Not isSame Then PutValue(OpenMode, sPOLink & CommonFxn.DateCheck.GetDatesDifference(DateTime.Now, dt.Rows(i).Item("Latest_Delivery_Date")) + 1 & "</a>")
                PutValue(OpenMode, "&nbsp;</td>")

                ' Customer Po No.
                isSame = IIf(strBPO = Trim(dt.Rows(i).Item("POID")), True, False)
                PutValue(OpenMode, "<td align='Left' valign='middle' class='" & IIf(isRowSame, "", "BorderRightSilver") & " BorderTopSilver questext2'>&nbsp;")
                If Not isSame Then
                    PutValue(OpenMode, sPOLink & Trim(dt.Rows(i).Item("Buyer_PO_No")) & "</a>")
                End If
                PutValue(OpenMode, "&nbsp;</td>")

                ' Order Type
                isSame = IIf(strOType = Trim(dt.Rows(i).Item("Order_Type")), True AndAlso isSame, False)
                PutValue(OpenMode, "<td align='center' valign='middle' class='" & IIf(isRowSame, "", "BorderRightSilver") & " BorderTopSilver questext2'>")
                If Not isSame Then PutValue(OpenMode, sPOLink & Trim(dt.Rows(i).Item("Order_Type")) & "</a>")
                PutValue(OpenMode, "</td>")

                ' QR
                isSame = IIf(strBPO = Trim(dt.Rows(i).Item("POID")), True, False)
                PutValue(OpenMode, "<td align='Left' valign='middle' class='" & IIf(isRowSame, "", "BorderRightSilver") & " BorderTopSilver questext2'>&nbsp;")
                If Not isSame Then PutValue(OpenMode, sPOLink & Trim(dt.Rows(i).Item("QR")) & "</a>")
                PutValue(OpenMode, "&nbsp;</td>")

                ' Target Date
                isSame = IIf(strTDate = Trim(CStr(dt.Rows(i).Item("Target_Date"))), True AndAlso isSame, False)
                PutValue(OpenMode, "<td nowrap align='left' valign='middle' style='color:" & IIf(dt.Rows(i).Item("Target_Date") < DateTime.Now, "red", "black") & "' " & IIf(Val(dt.Rows(i).Item("IsTwoDateFormat")) = 1, "title='Submission Date&#13;Approval Date'", "") & " class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")
                If Not isSame AndAlso Val(dt.Rows(i).Item("IsTwoDateFormat")) = 1 Then PutValue(OpenMode, CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("Start_Target_Date")))
                If Not isSame Then PutValue(OpenMode, "</br>&nbsp;" & CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("Target_Date")))
                PutValue(OpenMode, "&nbsp;</td>")

                ' Revise Target
                PutValue(OpenMode, "<td nowrap align='left' width='110px' valign='middle' class='" & IIf(isRowSame, "", "BorderRightSilver") & " BorderTopSilver questext2'>")
                If OpenMode = 0 AndAlso Not blnProcessed Then
                    If Val(dt.Rows(i).Item("IsTwoDateFormat")) = 1 Then PutValue(OpenMode, FrontObject.GetC1DateTextHTML("txtCompleteDate0_" & RowType & CStr(GroupNo), "hdCompleteDate0_" & RowType & CStr(GroupNo), CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("StartCompletion_Date")), , (IsResposiblePerson OrElse Val(dt.Rows(i).Item("CanEdit")) > 0), False, , , "onDateChange0(" & GroupNo & ")", BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , , IIf(Val(dt.Rows(i).Item("IsTargetValidationFailed")) > 0, "color:red", ""), IIf(Val(dt.Rows(i).Item("IsTargetValidationFailed")) > 0, " title='Revise Target Date is greater than Target Date of Next TnA Activity!'", "")))
                    PutValue(OpenMode, FrontObject.GetC1DateTextHTML("txtCompleteDate_" & RowType & CStr(GroupNo), "hdCompleteDate_" & RowType & CStr(GroupNo), CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("Completion_Date")), , (IsResposiblePerson OrElse Val(dt.Rows(i).Item("CanEdit")) > 0), False, , , "onDateChange(" & GroupNo & ")", BuyerEaseBH.FrontCommon.ShowMode.OnMouseOver, , , , IIf(Val(dt.Rows(i).Item("IsTargetValidationFailed")) > 0, "color:red", ""), IIf(Val(dt.Rows(i).Item("IsTargetValidationFailed")) > 0, " title='Revise Target Date is greater than Target Date of Next TnA Activity!'", "")))
                Else
                    If Val(dt.Rows(i).Item("IsTwoDateFormat")) = 1 Then PutValue(OpenMode, CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("StartCompletion_Date")))
                    PutValue(OpenMode, CommonFxn.DateCheck.DateToString(dt.Rows(i).Item("Completion_Date")))
                End If
                PutValue(OpenMode, "</td>")

                ' Is Actual
                PutValue(OpenMode, "<td nowrap align='center' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>")
                If OpenMode = 0 Then PutValue(OpenMode, "<input type='checkBox' id='chkCompleteDate_" & RowType & CStr(GroupNo) & "' " & IIf(blnProcessed OrElse (Not IsResposiblePerson AndAlso Val(dt.Rows(i).Item("CanEdit")) < 1) OrElse InStr(dt.Rows(i).Item("ActivityID").ToUpper(), "SYS"), "disabled", "") & " onchange='OnActualBoxChange(" & CStr(GroupNo) & "," & Val(dt.Rows(i).Item("IsTwoDateFormat")) & ")" & "' title='Select to mark as Actual Date' name='chkCompleteDate_" & RowType & CStr(GroupNo) & "' " & IIf(Val(dt.Rows(i).Item("IsActual")) = 1, "checked", "") & " value=1 />")
                PutValue(OpenMode, "</td>")

                ' Group Testing
                PutValue(OpenMode, "<td nowrap align='center' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")
                If Not isRowSame Then PutValue(OpenMode, "<a class='questions' target='_blank' href='" & IIf(Trim(dt.Rows(i).Item("GroupTestingID")) <> "", "../PO/GroupTesting.aspx?OptionID=301019000&pRowID=" & Trim(dt.Rows(i).Item("GroupTestingID")), "") & "'>" & FrontObject.removeZeros(Trim(dt.Rows(i).Item("GroupTestingID")), 3) & "</a>")
                PutValue(OpenMode, "</td>")

                ' Activity
                PutValue(OpenMode, "<td align='Left' valign='middle' class='" & IIf(isRowSame, "", "BorderRightSilver") & " BorderTopSilver questext2'>&nbsp;")
                If Not isRowSame Then PutValue(OpenMode, Trim(dt.Rows(i).Item("Activity")) & "</a>")
                PutValue(OpenMode, "&nbsp;</td>")

                ' Status
                PutValue(OpenMode, "<td align='center' valign='middle' style='color:" & IIf(Trim(dt.Rows(i).Item("Status")).ToUpper() = "OVERDUE", "red", "black") & " ' class='BorderRightSilver BorderTopSilver questext2'>")
                If Not isRowSame Then PutValue(OpenMode, Trim(dt.Rows(i).Item("Status")))
                PutValue(OpenMode, "</td>")

                ' Remarks
                Dim onMouse = "javascript:SetAttributeByID(" & Chr(34) & "ancTnAPanding_" & RowType & GroupNo & Chr(34) & "," & Chr(34) & Chr(34) & "," & Chr(34) & "display" & Chr(34) & "," & Chr(34) & "none" & Chr(34) & " );"
                PutValue(OpenMode, "<td nowrap align='right' valign='middle' onmouseover='" & Replace(onMouse, "none", "") & "' onmouseout='" & onMouse & "' class='" & IIf(isRowSame, "", "BorderRightSilver") & " BorderTopSilver questext2'>")
                If OpenMode = 0 AndAlso Not blnProcessed Then PutValue(OpenMode, "<a id='ancTnAPanding_" & RowType & GroupNo & "' style='display:none;' class='questions' href='javascript:" & "AddNewRemark(" & GroupNo & ",1)" & "'>Add</a>&nbsp;")
                PutValue(OpenMode, "<table style='margin:0' id='tblRemarks" & RowType & GroupNo & "' name='tblRemarks" & RowType & GroupNo & "' border='" & IIf(OpenMode = 0, "0", "1") & "'>")

                GenerateRemarksHTML(GroupNo, IIf(IsDBNull(dt.Rows(i).Item("TempRemarks")), "", dt.Rows(i).Item("TempRemarks")), Trim(dt.Rows(i).Item("QPAID")), Val(dt.Rows(i).Item("IsTestReport")) = 1, isRowSame, blnRecordProcessed)

                PutValue(OpenMode, "</table>")
                PutValue(OpenMode, "</td>")

                If OpenMode = 0 Then
                    ' Total
                    PutValue(OpenMode, "<td nowrap id='tdTnAPendingSKU_" & RowType & GroupNo & "' name='tdTnAPendingSKU_" & RowType & GroupNo & "' align='center' style='cursor:pointer;' onclick='ExpandRow(" & GroupNo & ")' valign='middle' class='" & IIf(isRowSame, "", "BorderRightSilver") & " BorderTopSilver questext2'>&nbsp;")
                    PutValue(OpenMode, "&nbsp;</td>")

                    ' Enclosures
                    PutValue(OpenMode, "<td nowrap align='center' valign='middle' class='" & IIf(isRowSame, "", "BorderRightSilver") & " BorderTopSilver questext2'>")
                    sVal = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) + "/sysImages/" + IIf(iEnclCount < 1, "icon_saveallempty.gif", "icon_saveall.gif")
                    sVal2 = "javascript:jsCallMasterForm('ENCLOSURES','" & Trim(dt.Rows(i).Item("TnAID")) & "'," & IIf(blnProcessed, "'41'", "'99'") & ",'','301016000') "
                    If Not isRowSame Then PutValue(OpenMode, "<img style='cursor: " & IIf(Val(dt.Rows(i).Item("CanEdit")) > 0, "pointer", "arrow") & "' title='Add Enclosure' alt='" + CStr(iEnclCount) + " Enclosures" + "' " & IIf(Val(dt.Rows(i).Item("CanEdit")) > 0, " onclick=" + sVal2, "") + " src='" + sVal + "' />")
                    PutValue(OpenMode, "</td>")

                    ' POTnA Wizard Link
                    PutValue(OpenMode, "<td nowrap align='center' valign='middle' class='" & IIf(isRowSame, "", "BorderRightSilver") & " BorderTopSilver questext2'>")
                    If Not IsDBNull(dt.Rows(i).Item("EndDt")) And CommonFxn.User.ContactType < 1 Then
                        sVal2 = "javascript:CallForm(" & Chr(34) & "POTnAWIZ" & Chr(34) & "," & Chr(34) & Trim(dt.Rows(i).Item("POItemDtlRowID")) & Chr(34) & ", " & Chr(34) & IIf(Val(dt.Rows(i).Item("POTypeID")) > 50, "302016000", "301016000") & Chr(34) & "," & Chr(34) & Trim(dt.Rows(i).Item("TnAID")) & Chr(34) & ")"
                        sVal = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/sysimages/wizard.gif"
                        PutValue(OpenMode, "<img style='cursor: pointer' alt='PO TnA Wizard...' title='PO TnA Wizard...' src='" & sVal & "' onclick='" & Trim(sVal2) & "' />")
                    Else : PutValue(OpenMode, "&nbsp;")
                    End If
                    PutValue(OpenMode, "</td>")

                    ' Select
                    If Not blnProcessed AndAlso blnProcessRight Then
                        PutValue(OpenMode, "<td nowrap align='center' valign='middle' class='BorderRightSilver BorderTopSilver questext2'>&nbsp;")
                        PutValue(OpenMode, "<input type='checkBox' id='chkSelect_" & RowType & CStr(GroupNo) & "' name='chkSelect_" & RowType & CStr(GroupNo) & "' " & " style='display:" & IIf(isRowSame, "none", "") & "' value=1 />")
                        'If blnRecordProcessed Then
                        '    sVal = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) + "/sysImages/"
                        '    PutValue(OpenMode, "<img alt='Record Processed' title='Record Processed' src='" & sVal & "accept.gif" & "' />")
                        'End If

                        PutValue(OpenMode, "&nbsp;</td>")
                    End If
                End If
                PutValue(OpenMode, "</tr>")

                ' Assign values for comparison in next loop
                strCust = Trim(dt.Rows(i).Item("Customer"))
                strVen = Trim(dt.Rows(i).Item("Vendor"))
                strDep = Trim(dt.Rows(i).Item("Buyer_Department"))
                strExF = Trim(CStr(dt.Rows(i).Item("Ex_Factory_Date")))
                strLDel = Trim(CStr(dt.Rows(i).Item("Latest_Delivery_Date")))
                strBPO = Trim(dt.Rows(i).Item("POID"))
                strOType = Trim(CStr(dt.Rows(i).Item("Order_Type")))
                strTDate = Trim(CStr(dt.Rows(i).Item("Target_Date")))
                strAct = Trim(CStr(dt.Rows(i).Item("ActivityID")))
                strStatus = Trim(CStr(dt.Rows(i).Item("Status")))
                strETD = Trim(CStr(dt.Rows(i).Item("ETD")))

            Next
            'TnAIDs List for Last Row
            PutValue(OpenMode, "<input type='hidden' id='hdTnAIDList_" & GroupNo & "' name='hdTnAIDList_" & GroupNo & "' value='" & sTnAIDs & "' " & " />")
            PutValue(OpenMode, "<input type='hidden' id='hdTempIDList_" & GroupNo & "' name='hdTempIDList_" & GroupNo & "' value='" & sTempIDs & "' " & " />")
            PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_POItemHdrIDList_" & GroupNo & "' name='hdTnAPending_POItemHdrIDList_" & GroupNo & "' value='" & sPOItemHdrIDs & "' " & " />")
            PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_POItemDtlIDList_" & GroupNo & "' name='hdTnAPending_POItemDtlIDList_" & GroupNo & "' value='" & sPOItemDtlIDs & "' " & " />")
            PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_NxATargetDt_List_" & (GroupNo - 1) & "' name='hdTnAPending_NxATargetDt_List_" & (GroupNo - 1) & "' value='" & sNxATargetDt & "' " & " />")
            'hdTnAPending_RowsCount.Value = GroupNo + 1
            PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_RowsCount' name='hdTnAPending_RowsCount' value='" & GroupNo + 1 & "' " & " />")
            ' ------------------------------------------------------------------------------------------

            ' ---------------- Footer ------------------------------------------------------------------
            If OpenMode = 0 Then
                PutValue(OpenMode, "<tr>")
                PutValue(OpenMode, "<td nowrap colspan=" & 22 + IIf(Not blnProcessed AndAlso blnProcessRight, 1, 0) & " align='right' valign='middle' class='BorderTopSilver questext2'>")
                PutValue(OpenMode, "&nbsp;</td>")
                PutValue(OpenMode, "</tr>")
                'Extra row with display none for Header Freeze to work properly, do not delete following <tr> tag
                PutValue(OpenMode, "<tr style='display:none;'>")
                PutValue(OpenMode, "<td nowrap colspan=" & 22 + IIf(Not blnProcessed AndAlso blnProcessRight, 1, 0) & ">")
                PutValue(OpenMode, "&nbsp;</td>")
                PutValue(OpenMode, "</tr>")
            End If
            PutValue(OpenMode, "</table>")
            ' ------------------------------------------------------------------------------------------

            ' ----- Download File ----------------------------------------------------------------------
            If OpenMode > 0 Then
                fw1.Close()
                With Response
                    .AddHeader("Content-disposition", "inline;filename=" & Path.GetFileName(filePath))
                    .ContentType = "application/vnd.ms-excel"
                End With
                filePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Temp/" & fileName
                Response.Redirect(filePath)
            End If
            ' ------------------------------------------------------------------------------------------

        End Sub

        Function GetETD(ByVal POID As String) As String
            Dim sETD, sVal6 As String
            Dim dr() As DataRow
            sETD = ""
            dr = dt.Select("ETD > Latest_Delivery_Date And POID = '" + POID + "' And ETD IS NOT NULL")
            For k = 0 To dr.Length - 1
                sVal6 = Convert.ToDateTime(dr(k)("ETD")).ToString("dd-MMM-yyyy")
                If (Not sETD.Contains(sVal6)) Then
                    sETD = sETD & IIf(Not String.IsNullOrEmpty(sETD), "<br/>", "") & sVal6
                End If
            Next
            Return sETD
        End Function

        Private Sub PutValue(ByVal Mode As Int16, ByVal Value As String)
            If Mode = 0 Then
                Response.Write(Value)
            Else : fw1.WriteLine(Value)
            End If
        End Sub

        Private Sub MakeFileInitate(ByVal intMode As Integer)
            If intMode < 1 Then Exit Sub
            filePath = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationPath) & "Temp\"
            fileName &= "TnA_PendingActivities_" & Format(Now, "yyyyMMddhhmmss") & ".xls"
            fw1 = System.IO.File.CreateText(filePath & fileName) '' XLS Object
        End Sub

        Private Function GenerateRemarksHTML(ByVal iRow As Integer, ByVal RemarkString As String, ByVal QPAID As String, ByVal IsTestReport As Boolean, ByVal isRowSame As Boolean, ByVal blnRProcessed As Boolean) As String
            Dim arr(), arr1(), sVal As String
            sVal = ""
            If Trim(RemarkString) = "" Then Return ""
            arr = Split(RemarkString, "|~!")
            For j = 0 To arr.Length - 1
                arr1 = Split(arr(j), "~")

                If OpenMode = 1 Then 'if for download only

                    If Val(arr1(2)) = 1 Then 'if selected
                        PutValue(OpenMode, "<tr>")
                        PutValue(OpenMode, "<td>")
                        'PutValue(OpenMode, arr1(1) & IIf(Trim(arr1(1)) <> "" AndAlso Trim(arr1(4)) <> "", " <sub>- By " & Trim(arr1(4)) & "</sub>", ""))
                        PutValue(OpenMode, arr1(1))
                        PutValue(OpenMode, "</td>")
                        PutValue(OpenMode, "</tr>")
                    End If

                Else

                    If OpenMode = 0 Then
                        PutValue(OpenMode, "<tr>")
                        PutValue(OpenMode, "<td>")
                        PutValue(OpenMode, "<input type='radio' id = 'rdTnAPending_Remarks_" & iRow & "_" & j & "' name='rdTnAPending_Remarks_" & iRow & "' title='Select to update this remark in TnA' " & IIf(Val(arr1(2)) = 1, "checked", "") & " />")
                        PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_Remarks_pRowID_" & iRow & "_" & j & "' name='hdTnAPending_Remarks_pRowID_" & iRow & "_" & j & "' value='" & arr1(0) & "'/>")
                        PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_Remarks_UserID_" & iRow & "_" & j & "' name='hdTnAPending_Remarks_UserID_" & iRow & "_" & j & "' value='" & IIf(Trim(arr1(0)) = "", CommonFxn.User.ID, arr1(3)) & "'/>")
                        PutValue(OpenMode, "<input type='hidden' id='hdTnAPending_Remarks_" & iRow & "_" & j & "' name='hdTnAPending_Remarks_" & iRow & "_" & j & "' value='" & Trim(arr1(1)) & "'/>")
                        PutValue(OpenMode, "</td>")
                    End If
                    PutValue(OpenMode, "<td>")
                    If OpenMode = 0 Then PutValue(OpenMode, "<textArea class='questext2' id = 'txtTnAPending_Remarks_" & iRow & "_" & j & "' " & IIf((blnProcessed OrElse (IsTestReport AndAlso CommonFxn.User.ID <> QPAID)), "readonly", "") & IIf(Trim(arr1(1)) <> "", " title='" & IIf(Trim(arr1(4)) <> "", " By " & Trim(arr1(4)) & "'", ""), "") & " name='txtTnAPending_Remarks_" & iRow & "_" & j & "' >")
                    PutValue(OpenMode, Trim(arr1(1)))
                    If OpenMode = 0 Then PutValue(OpenMode, "</textArea>")
                    PutValue(OpenMode, "</td></tr>")
                End If

            Next
            Return sVal
        End Function
#End Region

#Region " Save Data "

        Protected Sub btnProcess_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnProcess.ServerClick
            Dim sVal, arr(), arrVal(), arrVal1(), arrVal2(), arrVal3(), arrVal4() As String
            sVal = Request("hdTnAPending_Save")
            If sVal = "" Then Exit Sub

            arr = Split(sVal, "|~!")
            If arr.Length < 1 Then Exit Sub
            ErrorMsg("")
            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then
                ErrorMsg("DB Connectivity Failed.")
                Exit Sub
            End If

            ' == Save Data ==============================================================================================
            For i = 0 To arr.Length - 1
                arrVal = arr(i).Split("~")
                arrVal1 = Split(Trim(arrVal(0)), ",")   ' TnAID
                arrVal2 = Split(Trim(arrVal(9)), ",")   ' POItemHdrID
                arrVal4 = Split(Trim(arrVal(6)), ",")   ' POItemDtlID
                arrVal3 = Split(Trim(arrVal(1)), ",")   ' TempDtlID

                ' Applicable only for Inspection Activities
                If Trim(arrVal(7)).ToUpper().StartsWith("SYS") Then
                    If Not TargetDateValidation(arrVal) Then
                        ErrorMsg("Could Not Update Some Records! Revise Target Date is greater than Target Date of Next TnA Activity!")
                        Continue For
                    End If
                End If

                For j = 0 To arrVal1.Length - 1

                    ' ----- Update TnAAlertTempDtl ---------------------------------
                    strQry = "Update TnAAlertTempDtl Set " & _
                        " IsProcessed = 1," & _
                        " IsActual = " & Val(arrVal(2)) & "," & _
                        " CompletionDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(3)))) & ", "
                    If Trim(arrVal(11)) <> "" Then
                        strQry &= " StartCompletionDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(11)))) & ", "
                    End If
                    ' strQry &= " ETD = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(5)))) & ", " & _
                    '    " ProcessDt = getDate(), " & _
                    '    " recDt = getDate(), " & _
                    '    " recUser = '" & CommonFxn.User.ID & "'" & _
                    '    " Where pRowID = '" & Trim(arrVal3(j)) & "'"

                    strQry &= " ProcessDt = getDate(), " & _
                       " recDt = getDate(), " & _
                       " recUser = '" & CommonFxn.User.ID & "'" & _
                       " Where pRowID = '" & Trim(arrVal3(j)) & "'"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorMsg("Could Not Update Temp Record!")
                        Exit Sub
                    End If
                    ' --------------------------------------------------------------
                    ' ----- Save Multiple Remarks ------------------------------------                
                    If Not SaveRemarks(Split(arrVal(4), "###")(0), Trim(arrVal(1))) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorMsg("Could Not Update Remarks!")
                        Exit Sub
                    End If
                    ' ----------------------------------------------------------------

                    '' If activity is (Inspection Activity) but Inspection is not done
                    'If (Trim(arrVal(7)).Substring(0, 3).ToUpper() = "SYS" AndAlso Not IsInspectionDone(Trim(arrVal(7)), Trim(arrVal1(j)))) Then Continue For

                    strQry = "If Exists(Select ActualDt From POTnA Where pRowID = '" & Trim(arrVal1(j)) & "' And ActualDt is null)  " & _
                        " Begin " & _
                        " Update POTnA Set " & _
                        " ActualDt = " & IIf(Val(arrVal(2)) = 1 AndAlso Trim(arrVal(7)).Substring(0, 3).ToUpper() <> "SYS", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(3)))), "ActualDt") & ", " & _
                        " StartActualDt = " & IIf(Val(arrVal(2)) = 1 AndAlso Trim(arrVal(7)).Substring(0, 3).ToUpper() <> "SYS" AndAlso Trim(arrVal(11)) <> "", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(11)))), "StartActualDt") & ", " & _
                        " Remarks = '" & Replace(Split(Trim(arrVal(4)), "###")(1), "'", "''") & "'," & _
                        " EstimatedDt = " & IIf(Val(arrVal(2)) = 0 AndAlso Trim(arrVal(3)) <> "", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(3)))), "EstimatedDt") & ", " & _
                        " StartEstimatedDt = " & IIf(Val(arrVal(2)) = 0 AndAlso Trim(arrVal(11)) <> "", CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(11)))), "StartEstimatedDt") & ", " & _
                        " recUser = '" & CommonFxn.User.ID & "'," & _
                        " recDt = getDate() " & _
                        " From POTnA " & _
                        " Where pRowID = '" & Trim(arrVal1(j)) & "'" & _
                        " End "

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorMsg("Could Not Update POTnA!")
                        Exit Sub
                    End If

                    ' Do not save ETD logic change on 11-Jun-2020 on request of Bharat Sir (Indian Inc)
                    '' ----- Update Expected Delivery Date - PO ETD -----------------
                    'If Trim(arrVal(5)) <> "" Then
                    '    strQry = "Update POItemHdr Set " & _
                    '        " ETD = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(5)))) & "," & _
                    '        " recDt = getDate(), recUser = '" & CommonFxn.User.ID & "' " & _
                    '        " Where pRowID = '" & Trim(arrVal2(j)) & "'"

                    '    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    '        CommonFxn.ExecuteQuery("RollBack Tran")
                    '        ErrorMsg("Could Not Update ETD!")
                    '        Exit Sub
                    '    End If
                    'End If
                    '' --------------------------------------------------------------

                    ' Update End Date of POTnA
                    If Not UpdatePOItemDtl(Trim(arrVal4(j)), Split(Trim(arrVal(4)), "###")(1)) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorMsg("Could Not Update POTnA End Date!")
                        Exit Sub
                    End If

                    ' ----- Copy Enclosure -------------------------------------------
                    'If (iRowGroupNo = Val(arrVal(10))) Then ' Item from same rowgroup
                    If Not CopyEnclosures(Trim(arrVal(0))) Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorMsg("Could Not Copy Enclosures!")
                        Exit Sub
                    End If

                    ' ----- Update Enclosures --------------------------------------
                    strQry = "Update Enclosures Set " & _
                        " ContextType = '41'," & _
                        " recDt = getDate(), " & _
                        " recUser = '" & CommonFxn.User.ID & "'" & _
                        " From Enclosures " & _
                        " Where ContextID = '" & Trim(arrVal1(j)) & "' And ContextType = '99'"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then
                        CommonFxn.ExecuteQuery("RollBack Tran")
                        ErrorMsg("Could Not Update Enclosures!")
                        Exit Sub
                    End If
                    ' --------------------------------------------------------------

                Next
            Next

            '' ----- Update Temp Header -----------------------------------------
            'strQry = "Update TnAAlertTempHdr Set " & _
            '    " ProcessedDt = getDate(), " & _
            '    " ProcessedBy = '" & CommonFxn.User.ID & "', " & _
            '    " Status = '01'" & _
            '    " Where pRowID = '" & strTempHdrID & "'"

            'If CommonFxn.ExecuteQuery(strQry) < 0 Then
            '    CommonFxn.ExecuteQuery("RollBack Tran")
            '    ErrorMsg("Could Not Update Records!")
            '    Exit Sub
            'End If
            '' ------------------------------------------------------------------

            CommonFxn.ExecuteQuery("Commit Tran")
            'ErrorMsg("")
            FillData()
        End Sub

        Private Sub btnUpdate_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpdate.ServerClick
            Dim sVal, arr(), arrVal(), strPRowID, sTnAID As String
            sTnAID = ""
            ErrorMsg("")
            Dim iRowGroupNo As Integer = 0
            sVal = Request("hdTnAPending_Save")
            If sVal = "" Then Exit Sub

            arr = Split(sVal, "|~!")
            If arr.Length < 1 Then Exit Sub

            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then
                ErrorMsg("DB Connectivity Failed.")
                Exit Sub
            End If

            ' == Save Data ==============================================================================================
            For i = 0 To arr.Length - 1
                arrVal = arr(i).Split("~")

                'If Not TargetDateValidation(arrVal) Then
                '    ErrorMsg("Could Not Update Some Records!")
                '    Exit For
                'End If

                strPRowID = Trim(arrVal(1))

                strQry = " Update TnAAlertTempDtl Set " & _
                    " IsActual = " & Val(arrVal(2)) & "," & _
                    " CompletionDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(3)))) & ", "
                If Trim(arrVal(11)) <> "" Then
                    strQry &= " StartCompletionDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(11)))) & ", "
                End If
                strQry &= " /*ETD = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(CommonFxn.DateCheck.GetStringToDate(arrVal(5)))) & ",*/ " & _
                    " recUser = '" & CommonFxn.User.ID & "'," & _
                    " recDt = getDate() " & _
                    " Where pRowID in (SELECT DATA FROM [dbo].Split('" & strPRowID & "',',')) And IsProcessed = 0 "

                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorMsg("Could Not Update Records!")
                    Exit For
                End If


                ' ----- Save Multiple Remarks ------------------------------------                
                If Not SaveRemarks(Split(arrVal(4), "###")(0), strPRowID) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorMsg("Could Not Update Records!")
                    Exit For
                End If
                ' ----------------------------------------------------------------

                ' ----- Copy Enclosure -------------------------------------------
                'If (iRowGroupNo = Val(arrVal(10))) Then ' Item from same rowgroup
                If Not CopyEnclosures(Trim(arrVal(0))) Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorMsg("Could Not Update Records!")
                    Exit For
                End If
                'Else
                'sTnAID = Trim(arrVal(0))
                'iRowGroupNo = Val(arrVal(10))
                'End If
                ' ----------------------------------------------------------------

            Next

            If Not lblMsg.Visible Then
                CommonFxn.ExecuteQuery("Commit Tran")
                ErrorMsg("")
            End If

            btnProcess_ServerClick(sender, e)   ' Perform Process. line added on request of Mr. Bharat Jain on 29-Sep-2020

            'FillData()

        End Sub

        Protected Sub btnClose_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnClose.ServerClick

            ' ----- Update Temp Header -----------------------------------------
            strQry = "Update TnAAlertTempHdr Set " & _
                " ProcessedDt = getDate(), " & _
                " ProcessedBy = '" & CommonFxn.User.ID & "', " & _
                " Status = '01'" & _
                " Where pRowID = '" & strTempHdrID & "'"

            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                ErrorMsg("Could Not Close Records!")
                Exit Sub
            End If
            ' ------------------------------------------------------------------

            ErrorMsg("")
            FillData()
            blnRefreshParentPage = True
        End Sub

        Protected Sub btnNotApplicable_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnNotApplicable.ServerClick
            Dim strQry As String
            Dim i As Integer
            Dim sVal, arr(), arrVal() As String
            ErrorMsg("")
            sVal = Request("hdTnAPending_Save")
            If sVal = "" Then Exit Sub

            arr = Split(sVal, "|~!")
            If arr.Length < 1 Then Exit Sub

            If CommonFxn.ExecuteQuery("BEGIN TRAN") < 0 Then
                ErrorMsg("DB Connectivity Failed.")
                Exit Sub
            End If

            For i = 0 To arr.Length - 1
                arrVal = arr(i).Split("~")

                ' Not Applicable PO TnA Activity
                strQry = " Update POTnA set recEnable=0,Remarks='" & Trim(arrVal(1)) & "' Where pRowID in (select DATA from dbo.[Split]('" & Trim(arrVal(0)) & "',','))"
                If CommonFxn.ExecuteQuery(strQry) < 0 Then
                    CommonFxn.ExecuteQuery("RollBack Tran")
                    ErrorMsg("Could Not Update Records!")
                    Exit For
                End If
            Next
            CommonFxn.ExecuteQuery("Commit Tran")
            ErrorMsg("")
            FillData()
            blnRefreshParentPage = True
        End Sub

        Private Function SaveRemarks(ByVal arrStr As String, ByVal TempID As String) As Boolean
            Dim arrVal1(), arrVal2(), arrVal() As String
            strQry = ""
            arrVal = Split(arrStr, "!|!")
            ' Remark loop
            For j = 0 To arrVal.Length - 1
                arrVal1 = Split(arrVal(j), "|")
                If arrVal1.Length < 3 Then Continue For

                If Trim(arrVal1(0)) = "" AndAlso Trim(arrVal1(2)) <> "" Then ' if no pRowID
                    arrVal2 = Split(TempID, ",")
                    ' Item Loop
                    For i = 0 To arrVal2.Length - 1
                        strQry = "If Not Exists(Select 'true' From TnAPendingTempRemarks Where TnAPendingTempID = '" & Trim(arrVal2(i)) & "' And Rtrim(ltrim(Remarks)) = '" & Replace(Trim(arrVal1(2)), "'", "''") & "' ) " & _
                            " Begin Insert Into TnAPendingTempRemarks (pRowID, LocID, TnAPendingTempID, Remarks, IsSelected, recUser, recAddUser ) " & _
                            " Values ( '" & CommonFxn.GenerateNewID("TnAPendingTempRemarks") & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                            " '" & arrVal2(i) & "', " & _
                            " '" & Replace(Trim(arrVal1(2)), "'", "''") & "', " & _
                            " " & Val(arrVal1(1)) & "," & _
                            " '" & Trim(arrVal1(3)) & "','" & Trim(arrVal1(3)) & "') end "

                        If Trim(strQry) <> "" AndAlso CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                    Next
                ElseIf Trim(arrVal1(0)) <> "" Then
                    If Trim(arrVal1(2)) <> "" Then
                        strQry = " Update TnAPendingTempRemarks Set " & _
                            " Remarks = '" & Replace(Trim(arrVal1(2)), "'", "''") & "'," & _
                            " IsSelected = " & Val(arrVal1(1)) & "," & _
                            " " & IIf(Trim(arrVal1(4)) <> Trim(arrVal1(2)), "recUser = '" & CommonFxn.User.ID & "',", "") & _
                            " recDt = getDate() " & _
                            " Where pRowID = '" & Trim(arrVal1(0)) & "'"
                    Else
                        strQry = " Delete TnAPendingTempRemarks Where pRowID = '" & Trim(arrVal1(0)) & "'"
                    End If
                    If Trim(strQry) <> "" AndAlso CommonFxn.ExecuteQuery(strQry) < 0 Then Return False
                End If

            Next
            Return True
        End Function

        Private Function UpdatePOItemDtl(ByVal strPOItemRowID As String, ByVal TnARemarks As String) As Boolean
            Dim strQry As String

            strQry = "SELECT Max(POTnA.EstimatedDt) as EndDt FROM POTnA " & _
                " INNER Join GenMst gd on gd.GenID = '045' And gd.pGenRowID = POTnA.ActivityID " & _
                " WHERE POTnA.POItemDtlRowID = '" & Trim(strPOItemRowID) & "' AND ISNULL(gd.numVal6,0) < 5 And POTnA.recEnable = 1 "
            dsTemp = CommonFxn.GetData(strQry)

            strQry = " Update POItemDtl set TnARemarks = '" & Replace(TnARemarks, "'", "''") & "', recDt = getDate() "
            If dsTemp.Tables(0).Rows.Count > 0 Then
                strQry &= ", EndDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dsTemp.Tables(0).Rows(0).Item("EndDt"))) & " "
            End If
            strQry &= " Where pRowID = '" & Trim(strPOItemRowID) & "' "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

            Return True
        End Function

        Private Function CopyEnclosures(ByVal TnAIDs As String) As Boolean
            Dim strFilePath, sImgName, strPRowID, arr() As String

            arr = Split(TnAIDs, ",")
            ' If only one item
            If arr.Length < 2 Then Return True

            strQry = "Select * From Enclosures Where ContextID = '" & Trim(arr(0)) & "' And ContextType = '99'"
            dsTemp = CommonFxn.GetData(strQry)

            'If no enclosure uploaded for first item
            If dsTemp Is Nothing OrElse dsTemp.Tables.Count < 1 OrElse dsTemp.Tables(0).Rows.Count < 1 Then Return True

            For i = 1 To arr.Length - 1
                strQry = "Select * From Enclosures Where ContextID = '" & arr(i) & "' And ContextType = '99'"
                dsTemp = CommonFxn.GetData(strQry)

                ' Do not copy enclosures if already uploaded
                If Not dsTemp Is Nothing AndAlso dsTemp.Tables.Count > 0 AndAlso dsTemp.Tables(0).Rows.Count > 0 Then Return True

                ' Load enclosure Details of first item
                strQry = "Select * From Enclosures Where ContextID = '" & Trim(arr(0)) & "' And ContextType = '99'"
                dsTemp = CommonFxn.GetData(strQry)

                For k = 0 To dsTemp.Tables(0).Rows.Count - 1
                    ' -- Insert Enclosure Detail ------------------------------
                    strPRowID = CommonFxn.GenerateNewID("Enclosures") : sImgName = Trim(strPRowID) & "." & Trim(dsTemp.Tables(0).Rows(k).Item("ImageExtn"))
                    strQry = " Insert Into Enclosures ( pRowID, LocID, ContextID, ContextType, EnclType, " & _
                        " Title, FileName, ImageName, ImageExtn, numVal1, IsMandatory, recUser, ImagePathID ) " & _
                        "   VALUES ('" & strPRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        "       '" & Trim(arr(i)) & "', '99', '" & Trim(dsTemp.Tables(0).Rows(k).Item("EnclType")) & "', " & _
                        "       '" & Replace(Trim(dsTemp.Tables(0).Rows(k).Item("Title")), "'", "''") & "', '" & Replace(Trim(dsTemp.Tables(0).Rows(k).Item("FileName")), "'", "''") & "', " & _
                        "       '" & Replace(Trim(sImgName), "'", "''") & "', '" & Replace(Trim(dsTemp.Tables(0).Rows(k).Item("ImageExtn")), "'", "''") & "', " & _
                        "       0, " & dsTemp.Tables(0).Rows(k).Item("IsMandatory") & ", '" & CommonFxn.User.ID & "'," & IIf(Trim(CommonFxn.AlternateFilePathToken) = "", "NULL", "'" & Trim(CommonFxn.AlternateFilePathToken) & "'") & ")"

                    If CommonFxn.ExecuteQuery(strQry) < 0 Then Return False

                    ' Copy File
                    strFilePath = CommonFxn.GetAlternateFilePath(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput, Trim(CommonFxn.AlternateFilePathToken)) & "Enclousers\"
                    File.Copy(strFilePath & Trim(dsTemp.Tables(0).Rows(k).Item("ImageName")), strFilePath & sImgName, True)
                    ' --------------------------------------------------------------------
                Next
            Next

            Return True
        End Function

        Function IsInspectionDone(ByVal ActivityID As String, ByVal TnAID As String) As Boolean
            Dim dsTemp As DataSet
            Dim sQry = "Select 'true' " & _
                " From QRPOItemDtl Dtl" & _
                " Inner Join QRPOItemHdr Hdr On Hdr.pRowID = Dtl.QRPOItemHdrID" & _
                " Inner Join QRFeedBackHdr fHdr On fHdr.pRowID = Hdr.QRHdrID" & _
                " Where Dtl.POItemDtlRowID in (Select POItemDtlRowID From POTnA Where pRowID = '" & TnAID & "') And fHdr.ActivityID = '" & ActivityID & "'"

            dsTemp = CommonFxn.GetData(sQry)
            If dsTemp Is Nothing OrElse dsTemp.Tables.Count < 1 OrElse dsTemp.Tables(0).Rows.Count < 1 Then Return False
            Return True
        End Function

        Function TargetDateValidation(ByVal arrVal() As String) As Boolean
            ' ----- Next Activity Validation -------------------------------
            Dim arr(), arr1() As String
            Dim NextActivityNo As Integer
            NextActivityNo = Int32.Parse(Regex.Replace(Trim(arrVal(7)), "\D", ""))
            arr = Split(arrVal(0), ",")     ' TnAID 
            arr1 = Split(arrVal(6), ",")    ' POItemDtlID
            IsValidationFailed = False
            For i = 0 To arr.Length - 1

                'strQry = "If Exists(Select 'true' from (Select Top 1 p.EstimatedDt From POTnA p Where p.POItemDtlRowID = '" & Trim(arrVal(6)) & "' " & _
                '    "           And ISNULL(p.StartEstimatedDt, p.EstimatedDt) > (Select p1.EstimatedDt From POTnA p1 Where p1.pRowID = '" & Trim(arr(i)) & "') " & _
                '    "     Order by ISNULL(p.StartEstimatedDt, p.EstimatedDt), p.pRowID) t Where t.EstimatedDt < " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrVal(3))) & ") " & _
                '    "  Select 1 As Val Else Select 0 As Val "

                strQry = "If Exists(Select 'true' from (Select Top 1 ISNULL(tmp.CompletionDt,p.EstimatedDt) As EstimatedDt " & _
                   "                                   From POTnA p " & _
                   "                                   Left Join TnAAlertTempDtl tmp On tmp.TnAID = p.pRowID And TnAAlertHdrID = '" & strTempHdrID & "' " & _
                   "                                   Where p.POItemDtlRowID = '" & Trim(arr1(i)) & "' And CharIndex('SYS',Left(p.ActivityID,3)) > 0 " & _
                   "                                    And p.ActivityID <> '" & Trim(arrVal(7)) & "' And Convert(int,Right(p.ActivityID,7)) > " & NextActivityNo & " " & _
                   "                                   And p.EstimatedDt > (Select p1.EstimatedDt From POTnA p1 Where p1.pRowID = '" & Trim(arr(i)) & "') " & _
                   "                                    And ISNULL(tmp.IsProcessed,0) = 0 And p.recEnable = 1 " & _
                   "                                   Order by p.EstimatedDt, p.pRowID" & _
                   "                                   ) t " & _
                   "               Where t.EstimatedDt < " & CommonFxn.DateCheck.GetStr2DateToSave(Trim(arrVal(3))) & ") " & _
                   "  Select 1 As Val Else Select 0 As Val "

                dsTemp = CommonFxn.GetData(strQry)
                If dsTemp.Tables(0).Rows.Count > 0 AndAlso dsTemp.Tables(0).Rows(0).Item("Val") > 0 Then
                    IsValidationFailed = True
                    errTargetDtValidation.Add(Trim(arrVal(0)))
                    'ErrMsg = "Could not update some records! " & "Completion date is greater than Target Date of Next TnA Activity!"
                    Exit For
                End If
            Next
            Return Not IsValidationFailed
        End Function

        Private Sub ErrorMsg(ByVal msg As String)
            lblMsg.InnerText = msg
            lblMsg.Visible = Trim(msg) <> ""
        End Sub
#End Region

#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX ---------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.TnAPending,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ----- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            Page.ClientScript.RegisterClientScriptInclude("TableLock", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/TableLock.js")
            ' -----------------------------------------------------------------------

            ' ----- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('TNAPENDING', TnAPending, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ----- Global Variable Intialization for C1 Wondow Object --------------
            sbScript.Append(" _gsC1Win = '" & C1Window1.ClientID & "';" & vbNewLine)
            ' -----------------------------------------------------------------------

            ' ----- C1 Calendar -----------------------------------------------------
            sbScript.Append(FrontObject.GetC1DateClientSideScript(c1DatePickerControl.ClientID))
            ' -----------------------------------------------------------------------

            sbScript.Append("function pLoad(){" & vbNewLine)
            sbScript.Append("   document.scrollingElement.scrollTop = " & IIf(Trim(Request("hdTnAPending_ScrollPosY")) = "", 0, Trim(Request("hdTnAPending_ScrollPosY"))) & "; " & vbNewLine)
            sbScript.Append("   document.scrollingElement.scrollLeft = " & IIf(Trim(Request("hdTnAPending_ScrollPosX")) = "", 0, Trim(Request("hdTnAPending_ScrollPosX"))) & "; " & vbNewLine)
            sbScript.Append("   SetValueByID('cboFilter','',GetValueByID('hdCboFilter'));" & vbNewLine)
            sbScript.Append("   TableLock('tblHeader', 'lockCell', 'Header', 'FirstHeaderCell');" & vbNewLine)
            sbScript.Append("   //FillETD(); " & vbNewLine)
            sbScript.Append("   FillTotalSKUCount();" & vbNewLine)
            If IsPostBack AndAlso blnRefreshParentPage Then
                sbScript.Append("   oObj = GetParentObjectByID('btnPageReload');" & vbNewLine)
                sbScript.Append("   if(oObj != null) oObj.click();" & vbNewLine)
            End If
            'If IsValidationFailed Then sbScript.Append("   alert('" & ErrMsg & "');" & vbNewLine)
            sbScript.Append("}" & vbNewLine)

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
#End Region
    End Class

End Namespace
