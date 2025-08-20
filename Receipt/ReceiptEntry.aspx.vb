Namespace BuyerEaseBH

    Partial Class ReceiptEntry
        Inherits System.Web.UI.Page

        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public dtHdr, dtInvDtl, dtWaiveReason As DataTable
        Public DataSet, DatasetInv As DataSet
        Public Ndr As DataRow
        Public strOptionID, strCurrConValue, strQry, strRemoveStatus As String
        Public strpRowID, strAssoType, strAssoId, strAuditLog As String
        Public intDtFormat, intMode, intCloseMe As Integer
        Public blnRefresh As Boolean

        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Ajax.Utility.RegisterTypeForAjax(GetType(ReceiptEntry))
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)

            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strpRowID = IIf(Trim(Request("hdHdrRowID")) = "", Trim(Request("pRowID")), Trim(Request("hdHdrRowID")))
            strAssoType = Trim(Request("AssoType"))
            strAssoId = Trim(Request("AssoID"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, "") Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(Val(CommonFxn.User.UserPreferences.Item("DateFormat")) = 2, 2, 1)
            If Not LoadDataTables() Then Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebError))
            ErrorCode2Msg("")
            btnSubmit.Attributes.Add("onclick", "return callSubmit()")
            btnSubmit.Visible = True
            Me.Title = "Reciept Note"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
            BuildClientSideScript()
        End Sub
#Region " Load Data "
        Private Function LoadDataTables() As Boolean
            strQry = "Select Hdr.pRowID,Hdr.AssociateTypeID,AssoID,RcptDt,RcptAmount," & _
                " UnadjustedAmount,RcptRemarks,Hdr.Status, " & _
                " ISNULL(Asso.Name,'') as Name," & _
                " rtrim(ltrim(ISNULL(Hdr.CurrencyID,''))) as CurrencyID, " & _
                " Genmst.abbrv as Currency ," & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", Hdr.recAddDt) recAddDt, " & _
                " DateAdd(ss," & CommonFxn.User.TimeDiff & ", Hdr.recDt) recDt, " & _
                " ISNULL(um.UserName,'') As recUserName " & _
                " From DNRcptHdr Hdr " & _
                " Left Join AssoHeader Asso On Asso.pRowID = Hdr.AssoId  " & _
                " Left Join UserMaster um On um.pUserID = Hdr.recUser " & _
                " Left Join GenMSt on GenMst.pGenRowID=Hdr.CurrencyID " & _
                " Where Hdr.pRowID = '" & strpRowID & "' "

            DataSet = CommonFxn.GetData(strQry)
            dtHdr = DataSet.Tables(0)

            If dtHdr.Rows.Count = 0 Then
                '--------------Load Currency And AssoNAme For Add Mode----------------
                strQry = "Select DisplayName As Associate,AssoCiateTypeID as AssoType, " & _
                     " IsNull(Ass.CurrencyID,'') As CurrencyID,ISnull(ISNull(GenMSt.abbrv,Genmst.Maindescr),'') As Currency  " & _
                     " From AssoHeader  Ass " & _
                     " Left Join Genmst on Genmst.pGenRowID=Ass.CurrencyID " & _
                     " Where  assoType='" & strAssoType & "' and pRowID='" & strAssoId & "'"
                DataSet = CommonFxn.GetData(strQry)
                intMode = 1
                Ndr = dtHdr.NewRow()
                Ndr.Item("pRowID") = ""
                Ndr.Item("AssoID") = strAssoId
                Ndr.Item("AssociateTypeID") = strAssoType
                Ndr.Item("CurrencyID") = Trim(DataSet.Tables(0).Rows(0).Item("CurrencyID"))
                Ndr.Item("Currency") = Trim(DataSet.Tables(0).Rows(0).Item("Currency"))
                Ndr.Item("Name") = Trim(DataSet.Tables(0).Rows(0).Item("Associate"))
                Ndr.Item("RcptDt") = System.DateTime.Now
                Ndr.Item("RcptRemarks") = ""
                Ndr.Item("RcptAmount") = 0
                Ndr.Item("UnadjustedAmount") = 0
                Ndr.Item("Status") = 0
                dtHdr.Rows.Add(Ndr)
            Else
                intMode = 0
                strAssoType = Trim(dtHdr.Rows(0).Item("AssociateTypeID"))
                strAssoId = Trim(dtHdr.Rows(0).Item("AssoID"))
                '----- Audit Log --------------------------------------------------
                strAuditLog = "Created on " & Format(dtHdr.Rows(0).Item("recAddDt"), "MMM d, yyyy hh:mm tt") & " [Local Time]"
                If dtHdr.Rows(0).Item("recAddDt") < dtHdr.Rows(0).Item("recDt") Then
                    strAuditLog &= ", last modified on " & Format(dtHdr.Rows(0).Item("recDt"), "MMM d, yyyy hh:mm tt")
                End If
                strAuditLog &= " by " & Trim(dtHdr.Rows(0).Item("recUserName"))
                '------------------------------------------------------------------
            End If
            If InStr("_1_2_", Format(Val(strAssoType), "0")) < 1 Or Trim(strAssoId) = "" Then Return False

            '----- Load  And Set Combo--------------------------
            If Not IsPostBack Then FillPageCombos()
            '---------------------------------------------------

            If intMode = 1 Then     ' Add Mode
                If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001") Then Return False
            ElseIf Val(dtHdr.Rows(0).Item("Status")) < 20 Then
                intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, 0)
                If intMode = 0 Then If Not CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "016") Then Return False
            End If
            ''----- Check Mode -------------------------------------------------
            checkMode()
            '------------------------------------------------------------------

            '--------- Load Debit Note Details ------------------------------
            strQry = " Select DNHdr.pRowID as DnHdrID,DNDtl.InvHdrID As InvHdrID," & _
                " DnDtl.pRowID As DnDtlID,isnull(DNRcptDtl.pRowId,'') as dnRcptID," & _
                " DNHdr.CurrencyID,Genmst.Abbrv As Currency, " & _
                " InvoiceHDr.InvDt,0 as RecDirty," & _
                " InvoiceHdr.Invno , " & _
                " Vwb.AwbNo,vwb.AwbDate,DNHdr.DNNo, DNHdr.DNDt, DNHdr.AssoID, a.DisplayName, " & _
                " DNHdr.CurrencyID, DNDtl.DNAmount,ISNULL(DNRcptDtl.Remarks,'') As Remarks,  " & _
                " ISNULL((Select SUM(DNRcptDtl1.RcptAmount+DNRcptDtl1.WaivedAmount) From DNRcptDtl DNRcptDtl1 " & _
                " 	Inner Join DNRcptHdr DNRcptHdr1 on DNRcptHdr1.pRowID = DNRcptDtl1.RcptHdrID And DNRcptHdr1.Status <> 50 " & _
                " 	Where DNRcptDtl1.DNDtlID = DNDtl.pRowID And DNRcptDtl1.RcptHdrID <> '" & dtHdr.Rows(0).Item("pRowID") & "' ),0) As RecdTD,  " & _
                " ISNULL(DNRcptDtl.RcptAmount,0) As RcptAmount, ISNULL(DNRcptDtl.WaivedAmount,0) As WaivedAmount, " & _
                " ISNULL(DNRcptDtl.WaiveReasonID,'') As WaiveReasonID,a1.DisplayName as PartyName, " & _
                " ISNULL((Select SUM(iDtl.NetValue)                                                " & _
                "           From InvoicePODtl iDtl                                                 " & _
                "           where iDtl.InvHdrID=Invoicehdr.pRowID),0) As InvoiceAmount             " & _
                " From DNHdr " & _
                " Inner Join DNDtl on DNDtl.DNHdrID = DNHdr.pRowID " & _
                " Inner Join AssoHeader a on a.pRowID = DNHdr.AssoID " & _
                " Inner Join InvoiceHDr On InvoiceHDr.pRowID=DNDtl.InvHdrId " & _
                " Left Join Genmst on Genmst.pGenRowID =DNhdr.CurrencyID " & _
                " Left Join VesselAwbDtl Vwb on Vwb.pRowID=Invoicehdr.AwbNo " & _
                " Left Join Assoheader a1 on a1.pRowID =case DnHdr.AssociateTypeID  " & _
                "                                       when '01' then Invoicehdr.VendorID " & _
                "                                       else Invoicehdr.CustomerID  end " & _
                " Left Join DNRcptDtl on DNRcptDtl.DNDtlID = DNDtl.pRowID And DNRcptDtl.RcptHdrID = '" & dtHdr.Rows(0).Item("pRowID") & "' " & _
                " Where DNHdr.AssociateTypeID = '" & dtHdr.Rows(0).Item("AssociateTypeID") & "' AND DNHdr.AssoID = '" & dtHdr.Rows(0).Item("AssoID") & "' "
            '--Load Waive Reason From genmst------------------
            strQry &= "            " & Chr(253) & "            " & _
              " Select '' As WaiveReasonID, '[not selected]' As WaiveReason, 0 as recType " & _
              "                     UNION                                                 " & _
              " Select GM.pGenRowID As WaiveReasonID, GM.Maindescr As WaiveReason, 1 as recType " & _
              " From Genmst GM  Where GM.recEnable = 1 And GM.GenID = '355' " & _
              " Order by recType, WaiveReason "

            DataSet = CommonFxn.GetData(strQry)
            '----------------------------------------------------------------
            dtInvDtl = DataSet.Tables(0)
            dtWaiveReason = DataSet.Tables(1)
            If Not Page.IsPostBack Then FillPageCombos()
            '------------------------------------------------------------------
            If intMode > 0 And dtInvDtl.Rows.Count <> 0 Then
                'cboCustomer.Enabled = False  'Commented by ankit_15_12_2008
            Else
                'cboCustomer.Enabled = True  'Commented by ankit_15_12_2008
            End If
            If dtHdr.Rows(0).Item("AssociateTypeID") = "01" Then
                If intMode > 0 And dtInvDtl.Rows.Count <> 0 Then
                End If
            End If
            btnSubmit.Visible = intMode > 0
            Return True
        End Function
        Private Sub FillPageCombos()
            '    '----- Load Combo -------------------------------------------------
            FrontObject.FillGenDef(cboCurrency, "180", "Abbrv")
            FrontObject.FindDropDown(cboCurrency, Trim(dtHdr.Rows(0).Item("CurrencyID")))

        End Sub
        Public Sub JSComboArray(ByVal dtCbo As DataTable, ByVal strName As String)
            Dim iCboLoop As Integer

            Response.Write("function " & strName & "Record(id, ds)" & vbNewLine)
            Response.Write("{" & vbNewLine)
            Response.Write("this.id = id;" & vbNewLine)
            Response.Write("this.ds = ds;" & vbNewLine)
            Response.Write("}" & vbNewLine)

            Response.Write("" & strName & "Array = new Array(")
            If Not IsNothing(dtCbo) Then
                For iCboLoop = 0 To dtCbo.Rows.Count - 1
                    Response.Write("new " & strName & "Record(" & Chr(34) & dtCbo.Rows(iCboLoop).Item(0) & Chr(34) & "," _
                        & Chr(34) & Replace(dtCbo.Rows(iCboLoop).Item(1), "'", "&#39;") & Chr(34) & ")" _
                        & IIf(iCboLoop <> dtCbo.Rows.Count - 1, ", ", ""))
                Next
            End If
            Response.Write(");" & vbNewLine)

        End Sub
        Private Sub CheckMode()
            Dim blnApprove, blnClose, blnDelete As Boolean

            ' --------------------------------------------------------------------------------
            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            ' --------------------------------------------------------------------------------

            ' ---- Set Header Level Buttons --------------------------------------------------
            btnSubmit.Visible = intMode > 0
            'btnDelete.Visible = intMode > 0 And blnDelete And strpRowID <> ""

            '-----Status to be asked from Umang Sir---------------------

            'btnCancel.Visible = intMode > 0 And blnApprove And dtHdr.Rows(0).Item("DnAmount") = 0 And strpRowID <> ""
            'btnClose.Visible = intMode > 0 And blnApprove _
            '    And dtHdr.Rows(0).Item("DnAmount") > 0 And strpRowID <> ""
            'btnHold.Visible = Val(dtHdr.Rows(0).Item("Status")) < 20 And blnApprove And strpRowID <> ""
            'btnRework.Visible = Val(dtHdr.Rows(0).Item("Status")) >= 20 And blnApprove And strpRowID <> ""
            ' --------------------------------------------------------------------------------


            ' --------------------------------------------------------------------------------

        End Sub
#End Region
#Region " Form Support Functions "
        Public Function FillWaiveReasonCombo(ByVal strSelectedWaiveReason As String) As String
            'Dim intloop As Integer

            'If dtWaiveReason.Rows.Count < 1 Then Return "&nbsp;"

            'FillWaiveReasonCombo = "<Select name='cboWR' id='cboWR' " & IIf(intMode = 0, "disabled", "") & " style='width:150px; height:18' class='XXSmall " & strStyleClass & "' " & strCboChange & ">"
            'For intloop = 0 To dtSubTeam.Rows.Count - 1
            '    FillSubTeam &= "<option value='" & dtSubTeam.Rows(intloop).Item("SubTeamID") & "' " & _
            '        " " & IIf(dtSubTeam.Rows(intloop).Item("SubTeamID") = strSelectedTeam, " selected ", "") & " " & _
            '        " > " & _
            '        " " & dtSubTeam.Rows(intloop).Item("SubTeamName") & "</option>"
            'Next
            'FillSubTeam &= "</select>"
        End Function
#End Region
#Region " Client side Functions - called via AJAX "
#End Region
#Region " Save Data "
        Protected Sub btnSubmit_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSubmit.ServerClick
            Dim blnHdrDirty As Boolean
            Dim blnReciepDtlDirty As Boolean

            ' -- Get Data from Forms to DataTables ------------------------------------
            blnHdrDirty = GetFormValuesToDataTable()
            blnReciepDtlDirty = GetRecieptDetails()
            '' -- Save Data ------------------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("Could not connect to Database, Contact Administrator!!!")
                Exit Sub
            End If
            If blnHdrDirty Then
                If Trim(strpRowID) = "" Then
                    strpRowID = CommonFxn.GenerateNewID("DNRcptHdr")
                    'strQry = "Insert into DNRcptHdr (pRowID, LocID,RcptDt,AssociateTypeID, " & _
                    '    "AssoID, CurrencyID, RcptAmount, UnadjustedAmount, RcptRemarks, " & _
                    '    " recEnable,recDirty,recAddUser,recAddDt,recUser, " & _
                    '    " recDt)values(" & _
                    '    " '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                    '    " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RcptDt"), intDtFormat), intDtFormat) & ", " & _
                    '    " '" & Trim(dtHdr.Rows(0).Item("AssociateTypeID")) & "', " & _
                    '    " '" & Trim(dtHdr.Rows(0).Item("AssoID")) & "', " & _
                    '    " '" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "'," & _
                    '    " " & Val(dtHdr.Rows(0).Item("RcptAmount")) & ", " & _
                    '     " " & Val(dtHdr.Rows(0).Item("UnadjustedAmount")) & ", " & _
                    '     " '" & Replace(dtHdr.Rows(0).Item("RcptRemarks"), "'", "''") & "', " & _
                    '     " 1,1,'" & CommonFxn.User.ID & "',getDate(),'" & CommonFxn.User.ID & "',getDate()) "
                    strQry = "Insert into DNRcptHdr (pRowID, LocID,RcptDt,AssociateTypeID, " & _
                        "AssoID, CurrencyID, RcptAmount, UnadjustedAmount, RcptRemarks, " & _
                        " recEnable,recDirty,recAddUser,recAddDt,recUser, " & _
                        " recDt)values(" & _
                        " '" & strpRowID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                        " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RcptDt"), intDtFormat), intDtFormat) & ", " & _
                        " '" & Trim(strAssoType) & "', " & _
                        " '" & Trim(strAssoId) & "', " & _
                        " '" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "'," & _
                        " " & Val(dtHdr.Rows(0).Item("RcptAmount")) & ", " & _
                         " " & Val(dtHdr.Rows(0).Item("UnadjustedAmount")) & ", " & _
                         " '" & Replace(dtHdr.Rows(0).Item("RcptRemarks"), "'", "''") & "', " & _
                         " 1,1,'" & CommonFxn.User.ID & "',getDate(),'" & CommonFxn.User.ID & "',getDate()) "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Insertion", "DNRcptHdr") < 0 Then
                        ErrorCode2Msg("Could not Insert the  Header Information !!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        strpRowID = ""
                        Exit Sub
                    End If
                Else
                    '-------------Commented By ankit_16_12_2008---------------
                    strQry = " Update DNRcptHdr set " & _
                        " RcptDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RcptDt"), intDtFormat), intDtFormat) & ", " & _
                        " AssociateTypeID='" & Trim(dtHdr.Rows(0).Item("AssociateTypeID")) & "', " & _
                        " AssoID='" & Trim(dtHdr.Rows(0).Item("AssoID")) & "', " & _
                        " CurrencyID = " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "'") & ", " & _
                        " RcptAmount = " & Val(dtHdr.Rows(0).Item("RcptAmount")) & ", " & _
                        " UnadjustedAmount = " & Val(dtHdr.Rows(0).Item("UnadjustedAmount")) & ", " & _
                        " RcptRemarks = '" & Replace(dtHdr.Rows(0).Item("RcptRemarks"), "'", "''") & "', "
                    strQry &= "recUser='" & Trim(CommonFxn.User.ID) & "',recdt=getDate()" & _
                        " Where pRowID = '" & Trim(strpRowID) & "' "
                    If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "DNRcptHdr") < 0 Then
                        ErrorCode2Msg("Could not Update Header Information !!")
                        CommonFxn.ExecuteQuery("Rollback Tran")
                        Exit Sub
                    End If
                    '----------------End_16_12_2008------------------------
                    '        strQry = " Update DNRcptHdr set " & _
                    '            " RcptDt = " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtHdr.Rows(0).Item("RcptDt"), intDtFormat), intDtFormat) & ", " & _
                    '            " AssociateTypeID='" & Trim(strAssoType) & "', " & _
                    '            " AssoID='" & Trim(strAssoId) & "', " & _
                    '            " CurrencyID = " & IIf(Trim(dtHdr.Rows(0).Item("CurrencyID")) = "", "Null", "'" & Trim(dtHdr.Rows(0).Item("CurrencyID")) & "'") & ", " & _
                    '            " RcptAmount = " & Val(dtHdr.Rows(0).Item("RcptAmount")) & ", " & _
                    '            " UnadjustedAmount = " & Val(dtHdr.Rows(0).Item("UnadjustedAmount")) & ", " & _
                    '            " RcptRemarks = '" & Replace(dtHdr.Rows(0).Item("RcptRemarks"), "'", "''") & "', "
                    '        strQry &= "recUser='" & Trim(CommonFxn.User.ID) & "',recdt=getDate()" & _
                    '            " Where pRowID = '" & Trim(strpRowID) & "' "
                    '        If CommonFxn.ExecuteQuery(strQry, strpRowID, "Updation", "DNRcptHdr") < 0 Then
                    '            ErrorCode2Msg("Could not Update Header Information !!")
                    '            CommonFxn.ExecuteQuery("Rollback Tran")
                    '            Exit Sub
                    '        End If
                End If
            End If
                '----------------update detail-------------------------------------
            Dim i As Int16
            Dim strDtlProwID As String
            If blnReciepDtlDirty Then
                For i = 0 To dtInvDtl.Rows.Count - 1
                    If dtInvDtl.Rows(i).Item("recDirty") = 1 Then
                        If Trim(dtInvDtl.Rows(i).Item("dnRcptID")) = "" Then
                            strDtlProwID = CommonFxn.GenerateNewID("DNRcptDtl")
                            strQry = " Insert into DNRcptDtl (pRowID,LocID,RcptHdrID,DNDtlID,RcptAmount," & _
                              "WaivedAmount,WaiveReasonID,Remarks," & _
                                  " recEnable,recDirty,recUser, " & _
                                  " recDt)" & _
                                 " Values('" & Trim(strDtlProwID) & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                 " '" & Trim(strpRowID) & "' ,'" & Trim(dtInvDtl.Rows(i).Item("DnDtlID")) & "', " & _
                                 " " & Val(dtInvDtl.Rows(i).Item("RcptAmount")) & "," & Val(dtInvDtl.Rows(i).Item("WaivedAmount")) & ", " & _
                                 " " & IIf(Trim(dtInvDtl.Rows(i).Item("WaiveReasonID")) = "", "null", "'" & Trim(dtInvDtl.Rows(i).Item("WaiveReasonID")) & "'") & " ,'" & Trim(dtInvDtl.Rows(i).Item("Remarks")) & "', " & _
                                 " 1,1,'" & CommonFxn.User.ID & "',getDate() " & _
                                 "       ) "
                            If CommonFxn.ExecuteQuery(strQry, strDtlProwID, "Reciept Detail Insterted", "DNRcptDtl") < 0 Then
                                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                                ErrorCode2Msg("Could not Insert RecieptDetail Note")
                                'strpRowID = ""
                            End If
                        Else
                            strQry = " Update DNRcptDtl set RcptAmount =" & Val(dtInvDtl.Rows(i).Item("RcptAmount")) & " ," & _
                                     " WaivedAmount=" & Val(dtInvDtl.Rows(i).Item("WaivedAmount")) & ", " & _
                                     " WaiveReasonID = " & IIf(dtInvDtl.Rows(i).Item("WaiveReasonID") = "", "null", "'" & Trim(dtInvDtl.Rows(i).Item("WaiveReasonID")) & "'") & "" & _
                                     " recDt=getDate(),recUser= '" & CommonFxn.User.ID & "' " & _
                                     " where pRowID='" & Trim(dtInvDtl.Rows(i).Item("dnRcptID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry, Trim(dtInvDtl.Rows(i).Item("dnRcptID")), "Reciept Detail Updated", "DNRcptDtl") < 0 Then
                                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                                ErrorCode2Msg("Could not Update DNRcptDtl Note")
                            End If
                        End If
                    End If
                Next
            End If
                '------------------------------------------------------------------
            CommonFxn.ExecuteQuery("Commit Tran")
                ErrorCode2Msg("")
                LoadDataTables()
                FillPageCombos()
                blnRefresh = True
        End Sub
        Private Sub ErrorCode2Msg(ByVal str0ErrCode As String)
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub


#Region " Get Data "
        Private Function GetFormValuesToDataTable() As Boolean
            Dim blnDirty As Boolean
            'blnDirty = GetOneValuesToOneField("AssociateTypeID", cboCustomer.SelectedValue, blnDirty)   'Commented by ankit_15_12_2008
            'blnDirty = GetOneValuesToOneField("AssoID", Request("hdAssociateID"), blnDirty)    'Commented By Ankit_16_12_2008
            blnDirty = GetOneValuesToOneField("RcptDt", Request("txtRcptDate"), blnDirty, "D")
            'blnDirty = GetOneValuesToOneField("RcptAmount", Request("txtRecieptAmount"), blnDirty)  'Commented By Ankit_16_12_2008
            'blnDirty = GetOneValuesToOneField("RcptAmount", Request("txtWaiveAmount"), blnDirty)   'Ankit_16_12_2008
            'blnDirty = GetOneValuesToOneField("UnadjustedAmount", Request("txtBalance"), blnDirty)
            'blnDirty = GetOneValuesToOneField("RcptRemarks", Request("txtRemark"), blnDirty)
            blnDirty = GetOneValuesToOneField("CurrencyID", Trim(cboCurrency.SelectedValue), blnDirty)
            GetFormValuesToDataTable = blnDirty
        End Function
        Private Function GetOneValuesToOneField(ByVal strFieldName As String, ByVal strObjectValue As Object, ByVal blnDirty As Boolean, Optional ByVal strDataType As String = "") As Boolean
            If strDataType = "D" Then
                Dim strObjVal As String
                strObjVal = CommonFxn.DateCheck.GetNearestDate(strObjectValue, intDtFormat)
                If Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal = "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = DBNull.Value
                    Return True
                ElseIf IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjVal
                    Return True
                ElseIf Not IsDBNull(dtHdr.Rows(0).Item(strFieldName)) And strObjVal <> "Null" Then
                    If dtHdr.Rows(0).Item(strFieldName) <> strObjVal Then
                        dtHdr.Rows(0).Item(strFieldName) = strObjVal
                        Return True
                    End If
                End If
            Else
                If dtHdr.Rows(0).Item(strFieldName) <> strObjectValue Then
                    dtHdr.Rows(0).Item(strFieldName) = strObjectValue
                    Return True
                End If
            End If
            Return blnDirty
        End Function
        Private Function GetRecieptDetails() As Boolean
            'Dim drRecieptDetail(), drRecieptNew As DataRow
            Dim dtRecieptDtl As DataTable
            dtRecieptDtl = Nothing
            Dim arr(), arrRow() As String
            Dim intCounter As Integer

            If Trim(Request("HdSave")) = "" Then Return False
            arrRow = Split(Trim(Request("HdSave")), "~")

            If IsNothing(arrRow) Then Return False
            For intCounter = 0 To arrRow.Length - 1
                arr = Split(arrRow(intCounter), "|")
                If arr.Length < 8 Then ReDim Preserve arrRow(7)
                'If Trim(arr(0)) = "" Then
                dtInvDtl.Rows(intCounter).Item("dnRcptID") = Trim(arr(0))
                dtInvDtl.Rows(intCounter).Item("WaivedAmount") = Val(arr(2))
                dtInvDtl.Rows(intCounter).Item("RcptAmount") = Val(arr(3))
                dtInvDtl.Rows(intCounter).Item("RecDirty") = 1
                dtInvDtl.Rows(intCounter).Item("WaiveReasonID") = arr(5)
                dtInvDtl.Rows(intCounter).Item("Remarks") = arr(6)
                GetRecieptDetails = True
                'Else
                'If Val(dtInvDtl.Rows(intCounter).Item("CurrConv")) <> Val(arr(2)) Then
                'dtInvDtl.Rows(intCounter).Item("InvHDrID") = Trim(arr(1))
                'dtInvDtl.Rows(intCounter).Item("CurrConv") = Val(arr(2))
                'dtInvDtl.Rows(intCounter).Item("DNAmount") = Val(arr(3))
                'dtInvDtl.Rows(intCounter).Item("RecDirty") = IIf(Val(arr(4)) = 1, 1, 0)
                'GetRecieptDetails = True
                'End If
                'End If
            Next

        End Function




#End Region

#End Region
        Private Sub UpdateDNDetails()
            Dim blnReciepDtlDirty As Boolean
            Dim i As Int16
            Dim strDtlProwID As String
            If blnReciepDtlDirty Then
                For i = 0 To dtInvDtl.Rows.Count - 1
                    If dtInvDtl.Rows(i).Item("recDirty") = 1 Then
                        If Trim(dtInvDtl.Rows(i).Item("pRowID")) = "" Then
                            strDtlProwID = CommonFxn.GenerateNewID("DNRcptDtl")
                            strQry = " Insert into DNRcptDtl ((pRowID,LocID,DNDtlID,RcptAmount," & _
                              "WaivedAmount,WaiveReasonID,Remarks," & _
                                  " recEnable,recDirty,recAddUser,recAddDt,recUser, " & _
                                  " recDt)" & _
                                 " Values('" & Trim(strDtlProwID) & "','" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                                 " '" & Trim(dtHdr.Rows(0).Item("pRowID")) & "' ,'" & Trim(dtInvDtl.Rows(i).Item("DNDtlID")) & "', " & _
                                 " " & Val(dtInvDtl.Rows(0).Item("RcptAmount")) & "," & Val(dtInvDtl.Rows(0).Item("WaivedAmount")) & ", " & _
                                 " '" & Trim(dtHdr.Rows(0).Item("WaiveReasonID")) & "' ,'" & Trim(dtInvDtl.Rows(i).Item("Remarks")) & "', " & _
                                 " 1,1,'" & CommonFxn.User.ID & "',getDate() " & _
                                 "       ) "
                            If CommonFxn.ExecuteQuery(strQry, strDtlProwID, "Reciept Detail Insterted", "DNRcptDtl") < 0 Then
                                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                                ErrorCode2Msg("Could not Insert RecieptDetail Note")
                            End If
                        Else
                            strQry = " Update DNDtl set RcptAmount =" & Val(dtInvDtl.Rows(i).Item("RcptAmount")) & " ," & _
                                     " WaivedAmount=" & Val(dtInvDtl.Rows(i).Item("WaivedAmount")) & ", " & _
                                     " recDt=getDate(),recUser= '" & CommonFxn.User.ID & "' " & _
                                     " where pRowID='" & Trim(dtInvDtl.Rows(i).Item("pRowID")) & "' "
                            If CommonFxn.ExecuteQuery(strQry, Trim(dtInvDtl.Rows(i).Item("pRowID")), "Reciept Detail Updated", "DNRcptDtl") < 0 Then
                                CommonFxn.ExecuteQuery("ROLLBACK TRAN")
                                ErrorCode2Msg("Could not Update DNRcptDtl Note")
                            End If
                        End If
                    End If
                Next
            End If
        End Sub
#Region " Client Side Script "
        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ----- Register AJAX --------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/common.ashx'></script>" & vbNewLine)
            sbScript.Append("<script type='text/javascript' language='javascript' src='../ajax/BuyerEaseBH.ReceiptEntry,BuyerEaseBH.ashx'></script>" & vbNewLine)
            ' ----------------------------------------------------------

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            ' ----------------------------------------------------------------------

            ' ---- Initiate JS -----------------------------------------------------
            sbScript.Append("<script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('RECEIPTENTRY', ReceiptEntry, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)
            ' ----------------------------------------------------------------------            

            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)

        End Sub

#End Region
    End Class
End Namespace