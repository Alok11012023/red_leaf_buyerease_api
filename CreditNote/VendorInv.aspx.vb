Imports C1.Web.UI.Controls.C1Menu
Namespace BuyerEaseBH

    Partial Class VendorInv
        Inherits System.Web.UI.Page
        Public CommonFxn As CommonLayer.Common
        Public FrontObject As FrontCommon
        Public POFxn As POClass
        Public Dataset As New DataSet
        Public dtDtl, DtHdr As DataTable

        Public strOptionID, strRemoveStatus, strParamString, strParamText, arrParamString(), strValue, strProfileFileExtn, strProfileFileType As String
        Public intDtFormat, intMode As Integer
        Public intPageSize, intSelectedPage, intTotalPages, intCanDelete, ExpenceType As Integer

#Region " Page Load "
        Protected Sub Page_Load(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.Load
            Dim intLoop As Integer
            CommonFxn = Session("CommonFxn")
            FrontObject = New FrontCommon(CommonFxn)
            POFxn = New POClass(CommonFxn)
            cssLink.Attributes.Add("href", CommonFxn.User.CommunityStyleSheet)

            strOptionID = Trim(Request("OptionID"))
            strParamString = Trim(Request("ParamInfo"))

            If Not CommonFxn.CheckUserState(Request.RawUrl, strOptionID) Then
                Session("CommonFxn") = CommonFxn
                Response.Redirect(CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebLogin))
            End If
            intDtFormat = IIf(CommonFxn.User.UserPreferences.Item("DateFormat") = 2, 2, 1)
            intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")

            '' -- Advance Search String -------------------------------------
            If Trim(Replace(Request("hdParam"), "$", "'")) <> "" Then strParamString = Trim(Replace(Request("hdParam"), "$", "'"))
            If Trim(Trim(Request("hdParamText"))) <> "" Then strParamText = Trim(Request("hdParamText"))
            arrParamString = strParamString.Split("|")
            If arrParamString.Length < 100 Then ReDim Preserve arrParamString(101)
            For intLoop = 81 To 99
                If Trim(arrParamString(intLoop)) <> "" And InStr(Trim(arrParamString(intLoop)), "'") < 1 Then
                    arrParamString(intLoop) = "'" & Replace(arrParamString(intLoop), ",", "','") & "'"
                End If
            Next
            ' ---------------------------------------------------------------

            ' ----- Work on Paging ------------------------------------------
            intSelectedPage = Val(Request("hdSelectedPage"))
            intPageSize = Val(Request("hdPageSize"))
            If intPageSize < 1 Then intPageSize = CommonFxn.User.UserPreferences.Item("PageSize")
            ' ---------------------------------------------------------------

            If Not Page.IsPostBack Then
                btnSearchGo_ServerClick(sender, e)
            End If
            DtHdr = FillData()
            intMode = IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "011"), 2, IIf(CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "001"), 1, 0))

            '  btnHold.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to HOLD the selected Commission Note(s)?') ")
            '  btnCancel.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to CANCEL the selected Commission Note(s)?') ")
            ' btnClose.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to CLOSE the selected Commission Note(s)?')")
            ' btnRework.Attributes.Add("onclick", "return ConfirmMessage('Are you sure to REWORK the selected Commission Note(s)');")
            'btnRemove.Attributes.Add("onclick", "return CheckItemSelection('Are you sure to DELETE the selected Commission Note(s)?')")
            ErrorCode2Msg()
           
            Me.Title = "Commission Note(s)"
        End Sub
        Protected Sub Page_PreRender(ByVal sender As Object, ByVal e As System.EventArgs) Handles Me.PreRender
           
            BuildClientSideScript()

        End Sub
        Protected Sub btnSearchGo_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnSearchGo.ServerClick, buttLookup.ServerClick
            intSelectedPage = 0
        End Sub
#End Region

#Region " Fill Data "
        Private Function FillData(Optional ByVal strList As String = "") As DataTable
            Dim strSql, strValue As String
            strSql = " Select pRowID,vLog.LocId,Isnull(FileName,'') as FileName,Isnull(FileExtn,'') as FileExtn, " & _
                      "  FileCreationDate,Isnull(FileSize,0) as FileSizem,Isnull(Ur.userName,'') as userName from VendorInvFileLog vLog " & _
                      " Inner join Usermaster Ur on Ur.pUserID=vLog.recUser where 1=1 "
                    ' -- Quick Search ----------------------------------------
                    If Trim(txtSearch.Value) <> "" Or Trim(arrParamString(47)) <> "" Then
                        strValue = IIf(Trim(txtSearch.Value) <> "", Trim(txtSearch.Value), Trim(arrParamString(47)))
                strSql &= " And ( Isnull(FileName,'') like '%" & Replace(Trim(strValue), "'", "''") & "%' " & _
                            " Or Isnull(Ur.userName,'') Like '%" & Replace(Trim(strValue), "'", "''") & "%' )"

            End If
            If Val(CommonFxn.User.ContactType) <> 0 Then
                strSql &= " and vLog.recUser='" & CommonFxn.User.ID & "'"
            End If
            strSql &= " Order By pRowID Desc"
            Dataset = CommonFxn.GetData(strSql)
            If Dataset Is Nothing Then
                FillData = Nothing
                Return FillData
            End If

            FillData = Dataset.Tables(0)

            ' --- To Compute Total Number of Pages --------------------
            Dim intRemainder As Integer
            intRemainder = 0
            intTotalPages = System.Math.DivRem(Dataset.Tables(0).Rows.Count, intPageSize, intRemainder)
            If intRemainder > 0 Then intTotalPages += 1
            intSelectedPage = System.Math.Max(0, System.Math.Min(intSelectedPage, intTotalPages - 1))
            ' ----------------------------------------------------------
        End Function
        Public Sub FillGrid()


            If IsNothing(DtHdr) Then Exit Sub
            If DtHdr.Rows.Count < 1 Then Exit Sub

            Dim strAnchorCNEntry, strCNRowID As String
            Dim intStartRow, j, k As Integer
            Dim blnApprove, blnDelete, blnCNRepeat As Boolean

            blnApprove = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "020")
            blnDelete = CommonFxn.GetOption(Trim(Mid(strOptionID, 1, 6)) & "021")

            Response.Write("<table cellspacing='0' cellpadding='1' width='100%' border='0'>")


            '===========Expense Details===================================
            Response.Write("<td align='center' valign='middle' class='silver BorderLeftSilver BorderRightWhite'>&nbsp;</td>")

            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Date</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightSilver Bold XXSmall'>Uploaded By</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>File Type</td>")
            Response.Write("<td nowrap align='center' valign='middle' class='silver BorderRightWhite Bold XXSmall'>File Name</td>")
            If (blnApprove Or blnDelete) And DtHdr.Rows.Count > 0 Then
                Response.Write("<td  valign='middle' align='center' class='silver BorderRightSilver BorderTopSilver Bold XXSmall'>Select")
                Response.Write("<br /><input type='checkbox' id='chkAll' name='chkAll' value='1' onclick=SetArrayNValueByID('chkRemAdd','chk',this.checked,'hdCheckBoxCount',true) />")
                Response.Write("</td>")
            End If
            Response.Write("</tr>")
            '========================================================
            ' ----------------------------Column Value--------------------------------------------------------------
            strCNRowID = ""
            intStartRow = (intSelectedPage * intPageSize)
            For j = intStartRow To DtHdr.Rows.Count - 1
                If j = 0 Then blnCNRepeat = True
                blnCNRepeat = DtHdr.Rows(j).Item("pRowID") = Trim(strCNRowID)

                If j >= ((intSelectedPage + 1) * intPageSize) Then Exit For
                
                Dim fileName As String = Trim(DtHdr.Rows(j).Item("FileName"))
                strAnchorCNEntry = "javascript:ViewFile(" & Chr(34) & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/OutPut/VendorInv/" & fileName & "" & Chr(34) & ")"

                ' ------------------------------------------------------------------
                Response.Write("<tr>")

                ' Empty
                'strValue = FrontObject.PurchaseOrderStatus(Val(DtHdr.Rows(j).Item("Status")), FrontCommon.StatusType.Caption)
                Response.Write("<td nowrap   align='center' valign='top' class='BorderLeftSilver BorderRight BorderTopSilver XXSmall'>")
                Response.Write("</td>")

                ' Date
                Response.Write("<td nowrap  align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & CommonFxn.DateCheck.DateToString(DtHdr.Rows(j).Item("FileCreationDate"), intDtFormat, True, False) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Uploaded By
                Response.Write("<td nowrap  align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(DtHdr.Rows(j).Item("userName")) & "</a>")
                Response.Write("&nbsp;</td>")
                'Community/images/Excel.gif
                strValue = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebCommunityRoot) _
                                & "images/Excel.gif"
                ' File Type
                Response.Write("<td nowrap  align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<img style='cursor: pointer' alt='View EDI File' src='" & strValue & "' onclick='" & strAnchorCNEntry & "' />")
                Response.Write("&nbsp;</td>")

                ' File Name
               Response.Write("<td nowrap  align='left' valign='top' class='BorderRight BorderTopSilver XXSmall'>")
                Response.Write("<a class='questions' href='" & strAnchorCNEntry & "'>" & Trim(DtHdr.Rows(j).Item("FileName")) & "</a>")
                Response.Write("&nbsp;</td>")

                ' Remove Checkbox
                If Not blnCNRepeat And k = 0 Then
                    If (blnApprove Or blnDelete) Then
                        Response.Write("<td nowrap  align='center' valign='top' class='BorderRightSilver BorderTopSilver XXSmall'>")
                        Response.Write("<input type='checkbox' id='chkRemAdd_" & j & "' name='chkRemAdd_" & j & "' value='" & DtHdr.Rows(j).Item("pRowId") & "' />")
                        Response.Write("</td></tr>")
                    End If

                End If
                Response.Write("</tr>")

                strCNRowID = Trim(DtHdr.Rows(j).Item("pRowID"))
                'If Trim(DtHdr.Rows(j).Item("Status")) > 0 Then intRework += 1
            Next
            Response.Write("<tr><td class='FourPX BorderTopSilver' colspan='" & (22 + 0 + IIf(blnApprove Or blnDelete, 1, 0)) & "'>")
            Response.Write("<input type='hidden' id='hdCheckBoxCount' name='hdCheckBoxCount' value='" & DtHdr.Rows.Count & "' /></td></tr>")
            Response.Write("</table>")

            Response.Write(" <table cellspacing='0' cellpadding='1' width='100%' border='0'>")
            Response.Write("<td nowrap align='left' class='questext2'>")
            
            Response.Write("</td>")
            Response.Write("<td align='right' valign='top'>")

            If blnDelete Then
                Response.Write("<input type='button' id='btnRemove' name='btnRemove' value='Remove' class='InputButtonBorder XXSmall' style='width:70px;height: 20px' onclick='javascript:BulkAction(7," & Chr(34) & "Remove" & Chr(34) & ");' />&nbsp;")
            End If


            Response.Write("&nbsp;")
            Response.Write("</td")
            Response.Write("</tr>")
            Response.Write(" </table>")


        End Sub
#End Region
#Region " Upload File "
        Protected Sub btnUpload_ServerClick(ByVal sender As Object, ByVal e As System.EventArgs) Handles btnUpload.ServerClick
            Dim strQry, strNewID, strFile, strFileName, strFileExtn, xtr() As String
            Dim dblFileSize As Double
            Dim dtCreation, dtModified As Date
            Dim dtExcel As DataTable
            ' -- Get File Details ------------------------------------------------
            strFile = inpfileup.PostedFile.FileName
            strProfileFileExtn = "xls"
            strProfileFileType = "Excel"
            dtCreation = IO.File.GetCreationTime(strFile)
            If IO.File.GetCreationTime(strFile) < "1-1-1900" Then
                dtCreation = Now.Date()
            Else
                dtCreation = IO.File.GetCreationTime(strFile)
            End If

            If IO.File.GetLastWriteTime(strFile) < "1-1-1900" Then
                dtModified = Now.Date()
            Else
                dtModified = IO.File.GetLastWriteTime(strFile)
            End If

            dblFileSize = inpfileup.PostedFile.ContentLength / 1024

            xtr = Split(strFile, "\")
            strFileName = Trim(xtr(UBound(xtr)))

            If Trim(strFileName) = "" Then
                ErrorCode2Msg("Please specify the file to upload!")
                Exit Sub
            End If

            xtr = Split(strFileName, ".")
            strFileExtn = Trim(xtr(UBound(xtr)))
            If InStr("__" & Trim(LCase(strProfileFileExtn)) & "__" & Trim(LCase(strProfileFileExtn)) & "x__", "_" & Trim(LCase(strFileExtn)) & "_") < 1 Then ' Trim(LCase(strFileExtn)) <> Trim(LCase(strProfileFileExtn)) Then
                ErrorCode2Msg("Please specify " & strProfileFileType & " file having '" & strProfileFileExtn & "' extension.")
                Exit Sub
            End If
            If Not SaveLog(strFileName, strFileExtn, dblFileSize, dtCreation, dtModified) Then
                ErrorCode2Msg("Could not Update File Log")
                Exit Sub
            End If
            DtHdr = FillData()
        End Sub
        Public Function SaveLog(ByVal strFileName As String, ByVal strFileExt As String, ByVal dblFileSize As Double, ByVal dtCreation As Date, ByVal dtModified As Date) As Boolean
            Dim strNewID, strQry, strFile, StrNewFileName As String
            ' -- Save File Log ---------------------------------------------------
            If CommonFxn.ExecuteQuery("Begin Tran") < 0 Then
                ErrorCode2Msg("DB connectivity failed!")
                Return False

            End If
            strNewID = CommonFxn.GenerateNewID("VendorInvFileLog")
            StrNewFileName = strNewID & "." & strFileExt
            '---------------------Upload File On Server--------------------------
            strFile = CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathApplicationOutput) & "VendorInv\" & Trim(StrNewFileName)
            Try
                System.IO.File.Delete(strFile)
                inpfileup.PostedFile.SaveAs(strFile)
            Catch ex As Exception
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg(ex.Message)
                Return False
            End Try
            ' --------------------------------------------------------------------

            strQry = " INSERT INTO VendorInvFileLog (pRowID,LocID,FileName,FileExtn,FileSize,FileCreationDate,  " & _
           " ImportDt ,recDirty ,recEnable,recUser ,recDt) " & _
                " Values ( '" & strNewID & "', '" & CommonFxn.ApplicationValues.Item("Location") & "', " & _
                "  '" & Trim(Replace(Trim(StrNewFileName), "'", "''")) & "', " & _
                " '" & Trim(Replace(Trim(strFileExt), "'", "''")) & "', " & dblFileSize & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtCreation, intDtFormat), intDtFormat) & ", " & _
                " " & CommonFxn.DateCheck.GetStr2DateToSave(CommonFxn.DateCheck.DateToString(dtModified, intDtFormat), intDtFormat) & ", " & _
                "  1, 1, '" & CommonFxn.User.ID & "', getdate() ) "
            If CommonFxn.ExecuteQuery(strQry) < 0 Then
                CommonFxn.ExecuteQuery("RollBack Tran")
                ErrorCode2Msg("Could not Update File Log")
                Return False
            End If
            CommonFxn.ExecuteQuery("COMMIT TRAN")
            ErrorCode2Msg("")
            Return True
        End Function
#End Region


#Region " Delete, Cancel, Close, Rework "
        Private Sub btnBulkUpdate_ServerClick(ByVal sender As System.Object, ByVal e As System.EventArgs) Handles btnBulkUpdate.ServerClick
            Dim i, iAction As Int16
            Dim strQry, arrCheck(), arrChk() As String
            strQry = ""
            If Trim(Request("hdBulkActionParameter")) = "" Then Exit Sub
            iAction = Val(Request("hdBulkActionType"))

            arrCheck = Split(Trim(Request("hdBulkActionParameter")), "~")

            For i = 0 To arrCheck.Length - 1
                arrChk = Split(arrCheck(i), "|")
                If Trim(arrChk(0)) = "" Then Continue For
                If iAction = 7 Then
                    strQry = POFxn.RemoveVendorInvLog(arrCheck(i))
                ElseIf iAction = 20 Or iAction = 0 Or iAction = 50 Or iAction = 65 Then
                    strQry = POFxn.SaveVendoDebitNoteStatus(arrCheck(i), iAction)
                End If

                strRemoveStatus &= IIf(strRemoveStatus <> "", "|", "") _
                   & IIf(Trim(strQry) <> "", 0, 1) & "`" & FrontObject.removeZeros(arrCheck(i), 3)


            Next
            DtHdr = FillData()
        End Sub
 
        Private Sub ErrorCode2Msg(Optional ByVal str0ErrCode As String = "")
            lblErrorMsg.Visible = Trim(str0ErrCode) <> ""
            lblErrorMsg.Text = Trim(str0ErrCode)
        End Sub
#End Region

        Protected Sub BuildClientSideScript()
            Dim sbScript As System.Text.StringBuilder
            sbScript = New System.Text.StringBuilder

            ' ---- Include Script Files --------------------------------------------
            Page.ClientScript.RegisterClientScriptInclude("ProductJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/ProductJS.js")
            Page.ClientScript.RegisterClientScriptInclude("JavaScriptsJS", "" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "/Scripts/JavaScripts.js")
            sbScript.Append(" <script type='text/javascript' language='javascript'> " & vbNewLine)
            sbScript.Append(" InitJS('VendorInv', null, '" & CommonFxn.ProjectDetails(CommonLayer.Common.ProjectInfoTypeEnum.pathWebPath) & "');" & vbNewLine)

            '----- Global Variable Intialization for C1 Wondow Object ---------------
            sbScript.Append(" _gsC1Win = '" & c1WinControl.ClientID & "';" & vbNewLine)
            '------------------------------------------------------------------------

            '----- Page Load ---------------------------------------------------------
            sbScript.Append("function pload()" & vbNewLine)
            sbScript.Append(" {" & vbNewLine)
            If Trim(strRemoveStatus) <> "" Then
                sbScript.Append("   setTimeout('jsShowRemoveList(" & Chr(34) & FrontObject.FixURL(Trim(strRemoveStatus), False) & Chr(34) & ")', 500);" & vbNewLine)
            End If
            sbScript.Append(" }" & vbNewLine)
            '-----------------------------------------------------------------------

            ' ---- Save Values -----------------------------------------------------
            sbScript.Append("function BulkAction(iAction, sAction) {" & vbNewLine)
            sbScript.Append("   var iLen, str = '';" & vbNewLine)
            sbScript.Append("   iLen = getInteger(GetValueByID('hdCheckBoxCount'));" & vbNewLine)

            sbScript.Append("   for( i = 0; i < iLen; i++) {" & vbNewLine)
            sbScript.Append("       if(GetValueByID('chkRemAdd_' + i, 'chk')){" & vbNewLine)
            sbScript.Append("           str += (IsBlank(str) ? '' : '~') + GetValueByID('chkRemAdd_' + i);" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            sbScript.Append("   } // for " & vbNewLine)

            sbScript.Append("   if(IsBlank(str)) { " & vbNewLine)
            sbScript.Append("       alert('Please select at least one Expense.'); return; }" & vbNewLine)
            sbScript.Append("   if(!confirm('Are you sure to ' + sAction + ' the selected Invoice(s)?')) return;" & vbNewLine)

            sbScript.Append("   SetValueByID('hdBulkActionType', '', iAction);" & vbNewLine)
            sbScript.Append("   SetValueByID('hdBulkActionParameter', '', str);" & vbNewLine)
            sbScript.Append("   SetAttributeByID('" & btnBulkUpdate.ClientID & "', '', 'click', '');" & vbNewLine)
            sbScript.Append("   return;" & vbNewLine)
            sbScript.Append("}" & vbNewLine)
            ' ----------------------------------------------------------------------

            sbScript.Append(" function CallEntry()" & vbNewLine)
            sbScript.Append("       {" & vbNewLine)
            sbScript.Append("       if(IsBlank(GetValueByID('txtInvNO'))) return;" & vbNewLine)
            sbScript.Append("           SetValueByID('txtAssoName','','');" & vbNewLine)
            sbScript.Append("           var strAssoID=GetValueByID('hdInvID');" & vbNewLine)
            sbScript.Append("        javascript:jsCallMasterForm(" & Chr(34) & "AGENTPAYMENT_ENTRY" & Chr(34) & "," & Chr(34) & Chr(34) & "," & "strAssoID" & "," & Chr(34) & strOptionID & Chr(34) & ")" & vbNewLine)
            sbScript.Append("       return;" & vbNewLine)
            sbScript.Append("       }" & vbNewLine)
            ' ----------------------------------------------------------------------
            sbScript.Append(" </script> " & vbNewLine)

            ScriptManager.RegisterStartupScript(Me, Me.GetType(), "@JSScript" & Convert.ToString(Me.ClientID), sbScript.ToString(), False)
        End Sub
    End Class

End Namespace